import OpenAI from "openai";
import { AppError, errorCodes } from "../errors";
import { TaskLogger } from "../logger";
import {
  AiPagePlan,
  DocumentParseResult,
  GenerateRequest,
  SourceBlock,
  TemplateId,
  aiPagePlanSchema,
  templateIdSchema
} from "../types";
import { getModelProfile } from "./models";

const compactTemplateCandidates: TemplateId[] = [
  "titleThenBodyCompact",
  "titleThenTableCompact",
  "titleThenVisualCompact",
  "stackedReadingOrderCompact",
  "visualOnlyPage"
];

type ProviderName = "qwen" | "kimi" | "mock";

type ProviderConfig = {
  provider: ProviderName;
  baseURL?: string;
  apiKey?: string;
};

function normalizeEnvValue(value: string | undefined) {
  const trimmed = String(value ?? "").trim();
  if (!trimmed || trimmed === "undefined" || trimmed === "null") {
    return undefined;
  }
  return trimmed;
}

function resolveProviderConfig(model: string, providerCredentials?: GenerateRequest["providerCredentials"]): ProviderConfig {
  if (model === "mock" || process.env.AI_PROVIDER_MODE === "mock") {
    return { provider: "mock" };
  }

  if (/^(qwen|qvq)/i.test(model)) {
    return {
      provider: "qwen",
      baseURL: process.env.QWEN_BASE_URL ?? "https://dashscope.aliyuncs.com/compatible-mode/v1",
      apiKey: normalizeEnvValue(providerCredentials?.dashscopeApiKey) ?? normalizeEnvValue(process.env.DASHSCOPE_API_KEY)
    };
  }

  return {
    provider: "kimi",
    baseURL: process.env.KIMI_BASE_URL ?? "https://api.moonshot.cn/v1",
    apiKey: normalizeEnvValue(providerCredentials?.kimiApiKey) ?? normalizeEnvValue(process.env.KIMI_API_KEY)
  };
}

type TemplateSuggestionParams = {
  layoutModel: string;
  providerCredentials?: GenerateRequest["providerCredentials"];
  logger: TaskLogger;
  pageSummary: {
    title: string;
    textChars: number;
    hasTable: boolean;
    hasImage: boolean;
    hasBitmap: boolean;
    preserveReadingOrder?: boolean;
    candidateTemplates: TemplateId[];
  };
};

export async function chooseTemplateWithModel(params: TemplateSuggestionParams): Promise<TemplateId | null> {
  const provider = resolveProviderConfig(params.layoutModel, params.providerCredentials);
  const profile = getModelProfile(params.layoutModel);

  if (provider.provider === "mock") {
    return null;
  }

  if (!provider.apiKey) {
    params.logger.warn("layout-ai", "Missing API key for layout model; deterministic layout will be used.", {
      layoutModel: params.layoutModel
    });
    return null;
  }

  const client = new OpenAI({
    apiKey: provider.apiKey,
    baseURL: provider.baseURL
  });

  const systemPrompt =
    "You are a layout planner. Choose exactly one order-preserving template ID from the candidate list. Never change reading order. Do not rewrite any content. Return strict JSON with only {\"templateId\":\"...\"}.";
  const userPrompt = JSON.stringify(params.pageSummary);

  try {
    const response = await client.chat.completions.create({
      model: params.layoutModel,
      response_format: profile.supportsJsonObject ? { type: "json_object" } : undefined,
      messages: profile.supportsSystemPrompt
        ? [
            { role: "system", content: systemPrompt },
            { role: "user", content: userPrompt }
          ]
        : [{ role: "user", content: `[SYSTEM]\n${systemPrompt}\n[/SYSTEM]\n${userPrompt}` }]
    });

    const content = response.choices[0]?.message?.content ?? "";
    const parsed = JSON.parse(content) as { templateId?: string };
    if (!parsed.templateId) {
      return null;
    }
    return templateIdSchema.parse(parsed.templateId);
  } catch (error) {
    params.logger.warn("layout-ai", "Layout model did not return a valid template. Falling back to deterministic layout.", {
      layoutModel: params.layoutModel,
      error: error instanceof Error ? error.message : String(error)
    });
    return null;
  }
}

function blockPreview(block: SourceBlock) {
  const text = String(block.rawText ?? "").replace(/\s+/g, " ").trim();
  if (text.length <= 240) {
    return text;
  }
  return `${text.slice(0, 237)}...`;
}

function collectPagePlannerPayload(parseResult: DocumentParseResult) {
  return {
    documentTitle: parseResult.title,
    sourceType: parseResult.sourceType,
    constraints: {
      sourceOnly: true,
      doNotRewrite: true,
      outputOnlyBlockIds: true,
      keepOriginalOrderUnlessStrongSemanticReason: true,
      preserveReadingOrder: true,
      maxStudentBlocksPerSlide: 5,
      preferKeepingRelatedTextTableImageTogether: true
    },
    candidateTemplates: compactTemplateCandidates,
    blocks: parseResult.blocks.map((block) => ({
      id: block.id,
      sourcePage: block.sourcePage,
      order: block.order,
      blockKind: block.blockKind,
      editableLevel: block.editableLevel,
      visibility: block.visibility,
      groupHint: block.groupHint,
      semanticRole: block.semanticRole,
      topicStart: block.topicStart,
      taskLevel: block.taskLevel,
      visualWeight: block.visualWeight,
      clusterId: block.clusterId,
      headingLevel: block.headingLevel,
      pageBreakPolicy: block.pageBreakPolicy,
      sectionTitle: block.sectionTitle,
      parentSectionId: block.parentSectionId,
      canSplit: block.canSplit,
      textPreview: blockPreview(block),
      tableShape: block.table
        ? {
            columns: Math.max(block.table.headers.length, ...block.table.rows.map((row) => row.length), 0),
            rows: block.table.rows.length
          }
        : undefined,
      hasAsset: Boolean(block.assetId)
    }))
  };
}

function deterministicPagePlan(parseResult: DocumentParseResult): AiPagePlan {
  return {
    slides: parseResult.pages.map((page) => ({
      slideId: "",
      titleBlockId: page.blockIds.find((id) => parseResult.blocks.find((block) => block.id === id)?.blockKind === "title"),
      blockIds: page.blockIds.filter((id) => parseResult.blocks.find((block) => block.id === id)?.visibility === "student"),
      teacherNoteIds: page.blockIds.filter((id) => parseResult.blocks.find((block) => block.id === id)?.visibility === "teacherNote"),
      reason: "Deterministic fallback keeps original source page grouping."
    })).filter((slide) => slide.blockIds.length > 0),
    warnings: ["Used deterministic page grouping."]
  };
}

export async function planSlidesWithModel(params: {
  layoutModel: string;
  providerCredentials?: GenerateRequest["providerCredentials"];
  logger: TaskLogger;
  parseResult: DocumentParseResult;
}): Promise<{ pagePlan: AiPagePlan; usedModel: boolean; fallbackReason?: string }> {
  const provider = resolveProviderConfig(params.layoutModel, params.providerCredentials);
  const profile = getModelProfile(params.layoutModel);

  if (provider.provider === "mock") {
    return {
      pagePlan: deterministicPagePlan(params.parseResult),
      usedModel: false,
      fallbackReason: "mock_model"
    };
  }

  if (!provider.apiKey) {
    params.logger.warn("page-planner-ai", "Missing API key for page planner; deterministic source-page grouping will be used.", {
      layoutModel: params.layoutModel
    });
    return {
      pagePlan: deterministicPagePlan(params.parseResult),
      usedModel: false,
      fallbackReason: "missing_api_key"
    };
  }

  const client = new OpenAI({
    apiKey: provider.apiKey,
    baseURL: provider.baseURL
  });

  const systemPrompt = [
    "You are a PPT page planner for faithful document conversion.",
    "Your job is to group existing source block IDs into slides based on semantic relationship and classroom readability.",
    "Never write, rewrite, summarize, translate, or invent presentation content.",
    "Every block with visibility=student must appear exactly once in slide.blockIds.",
    "Blocks with visibility=teacherNote must not appear in slide.blockIds. Put related teacher-note IDs in slide.teacherNoteIds when useful.",
    "Blocks with visibility=ignore can be omitted.",
    "Use only IDs provided in the payload. Never invent IDs.",
    "Keep original order. Do not move a later visual block before earlier text blocks.",
    "If a slide contains both text and visual blocks, the visual order must match ascending block.order.",
    "Images, tables, diagrams, and their explanatory text should be grouped together when possible.",
    "Respect semanticRole: stageTitle is a hard teaching-stage boundary; topicTitle and summaryTitle normally start a new slide with following content; taskTitle can merge when short but should split when it has heavy visuals or long text.",
    "Do not leave a topicTitle at the bottom of a previous slide. Do not isolate a dense table from its immediately preceding task/topic title.",
    "Prefer a readable classroom slide: usually one title/section plus 1-4 related student blocks, fewer for tables/images.",
    "If content is too large, split into consecutive slides while preserving source order.",
    "Use the compact order-preserving template IDs when you provide templateId: titleThenBodyCompact, titleThenTableCompact, titleThenVisualCompact, stackedReadingOrderCompact, visualOnlyPage.",
    "Return strict JSON only with shape: {\"slides\":[{\"titleBlockId\":\"optional block id\",\"blockIds\":[\"student block ids\"],\"teacherNoteIds\":[\"teacher-note block ids\"],\"templateId\":\"optional candidate template id\",\"reason\":\"short grouping reason\"}],\"warnings\":[]}.",
    "The reason field is for audit only and must not be used as slide content."
  ].join("\n");
  const userPrompt = JSON.stringify(collectPagePlannerPayload(params.parseResult));

  try {
    const response = await client.chat.completions.create({
      model: params.layoutModel,
      response_format: profile.supportsJsonObject ? { type: "json_object" } : undefined,
      messages: profile.supportsSystemPrompt
        ? [
            { role: "system", content: systemPrompt },
            { role: "user", content: userPrompt }
          ]
        : [{ role: "user", content: `[SYSTEM]\n${systemPrompt}\n[/SYSTEM]\n${userPrompt}` }]
    });

    const content = response.choices[0]?.message?.content ?? "";
    const parsed = aiPagePlanSchema.parse(JSON.parse(content));
    return {
      pagePlan: parsed,
      usedModel: true
    };
  } catch (error) {
    params.logger.warn("page-planner-ai", "Page planner model failed; deterministic source-page grouping will be used.", {
      layoutModel: params.layoutModel,
      error: error instanceof Error ? error.message : String(error)
    });
    return {
      pagePlan: deterministicPagePlan(params.parseResult),
      usedModel: false,
      fallbackReason: "model_error"
    };
  }
}

export function ensureLocalEnvLoaded() {
  if ((globalThis as { __AIAIPPTPPT_ENV__?: boolean }).__AIAIPPTPPT_ENV__) {
    return;
  }
  (globalThis as { __AIAIPPTPPT_ENV__?: boolean }).__AIAIPPTPPT_ENV__ = true;
}

export function assertJson(value: string) {
  try {
    return JSON.parse(value);
  } catch (error) {
    throw new AppError(errorCodes.invalidModelJson, "Model returned invalid JSON.", 500, error);
  }
}
