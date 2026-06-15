import OpenAI from "openai";
import { z } from "zod";
import {
  DocumentOutlineItem,
  DocumentOutlineProfile,
  OutlineRole,
  buildDocumentOutlineProfile,
  outlineItemForBlock
} from "../document/outline";
import { AppError, errorCodes } from "../errors";
import { TaskLogger } from "../logger";
import {
  AiPagePlan,
  DocumentParseResult,
  GenerateRequest,
  SourceBlock,
  TemplateId,
  aiChunkPagePlanSchema,
  aiPagePlanSchema,
  templateIdSchema
} from "../types";
import { getModelProfile } from "./models";

type SemanticChunk = {
  id: string;
  startBlockId: string;
  endBlockId: string;
  blockIds: string[];
  titleBlockId?: string;
  sectionTitle?: string;
  semanticRole: string;
  groupHint: string;
  hasVisual: boolean;
  estimatedHeightUnits: number;
  textPreview: string;
};

type PagePlannerProfile = "default" | "chemistry" | "math" | "chinese" | "english";

function englishLessonTypeLabel(lessonType?: GenerateRequest["englishLessonType"]) {
  switch (lessonType) {
    case "vocabulary":
      return "vocabulary";
    case "extensive_reading":
      return "extensive_reading";
    case "intensive_reading":
      return "intensive_reading";
    default:
      return "general";
  }
}

const compactTemplateCandidates: TemplateId[] = [
  "titleThenBodyCompact",
  "titleThenTableCompact",
  "titleThenVisualCompact",
  "stackedReadingOrderCompact",
  "visualOnlyPage",
  "sectionCover",
  "objectiveCards",
  "twoColumnVisualFocus",
  "tableFocus",
  "practiceBoard",
  "summaryBoard"
];

type ProviderName = "qwen" | "gpt" | "gemini" | "volcengine" | "kimi" | "mock";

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

  const requestedProvider = providerCredentials?.provider;
  const requestedBaseUrl = normalizeEnvValue(providerCredentials?.baseUrl);
  const requestedApiKey = normalizeEnvValue(providerCredentials?.apiKey);

  if (requestedProvider === "gpt") {
    return {
      provider: "gpt",
      baseURL: requestedBaseUrl ?? process.env.OPENAI_BASE_URL ?? "https://api.openai.com/v1",
      apiKey: requestedApiKey ?? normalizeEnvValue(providerCredentials?.openaiApiKey) ?? normalizeEnvValue(process.env.OPENAI_API_KEY)
    };
  }

  if (requestedProvider === "gemini") {
    return {
      provider: "gemini",
      baseURL: requestedBaseUrl ?? process.env.GEMINI_BASE_URL ?? "https://generativelanguage.googleapis.com/v1beta/openai",
      apiKey: requestedApiKey ?? normalizeEnvValue(process.env.GEMINI_API_KEY)
    };
  }

  if (requestedProvider === "volcengine") {
    return {
      provider: "volcengine",
      baseURL: requestedBaseUrl ?? process.env.VOLCENGINE_BASE_URL ?? "https://api.vectorengine.cn/v1",
      apiKey: requestedApiKey ?? normalizeEnvValue(providerCredentials?.volcengineApiKey) ?? normalizeEnvValue(process.env.VOLCENGINE_API_KEY)
    };
  }

  if (requestedProvider === "qwen") {
    return {
      provider: "qwen",
      baseURL: requestedBaseUrl ?? process.env.QWEN_BASE_URL ?? "https://dashscope.aliyuncs.com/compatible-mode/v1",
      apiKey: requestedApiKey ?? normalizeEnvValue(providerCredentials?.dashscopeApiKey) ?? normalizeEnvValue(process.env.DASHSCOPE_API_KEY)
    };
  }

  if (/^(qwen|qvq)/i.test(model)) {
    return {
      provider: "qwen",
      baseURL: requestedBaseUrl ?? process.env.QWEN_BASE_URL ?? "https://dashscope.aliyuncs.com/compatible-mode/v1",
      apiKey: requestedApiKey ?? normalizeEnvValue(providerCredentials?.dashscopeApiKey) ?? normalizeEnvValue(process.env.DASHSCOPE_API_KEY)
    };
  }

  if (/^gpt/i.test(model)) {
    return {
      provider: "gpt",
      baseURL: requestedBaseUrl ?? process.env.OPENAI_BASE_URL ?? "https://api.openai.com/v1",
      apiKey: requestedApiKey ?? normalizeEnvValue(providerCredentials?.openaiApiKey) ?? normalizeEnvValue(process.env.OPENAI_API_KEY)
    };
  }

  if (/^gemini/i.test(model)) {
    return {
      provider: "gemini",
      baseURL: requestedBaseUrl ?? process.env.GEMINI_BASE_URL ?? "https://generativelanguage.googleapis.com/v1beta/openai",
      apiKey: requestedApiKey ?? normalizeEnvValue(process.env.GEMINI_API_KEY)
    };
  }

  if (/^(doubao|seed)/i.test(model)) {
    return {
      provider: "volcengine",
      baseURL: requestedBaseUrl ?? process.env.VOLCENGINE_BASE_URL ?? "https://api.vectorengine.cn/v1",
      apiKey: requestedApiKey ?? normalizeEnvValue(providerCredentials?.volcengineApiKey) ?? normalizeEnvValue(process.env.VOLCENGINE_API_KEY)
    };
  }

  return {
    provider: "kimi",
    baseURL: requestedBaseUrl ?? process.env.KIMI_BASE_URL ?? "https://api.moonshot.cn/v1",
    apiKey: requestedApiKey ?? normalizeEnvValue(providerCredentials?.kimiApiKey) ?? normalizeEnvValue(process.env.KIMI_API_KEY)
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

const AI_SLIDE_CAPACITY_UNITS = 100;

const aiOutlineRoleSchema = z.enum([
  "document_title",
  "module",
  "stage",
  "task",
  "knowledge",
  "summary",
  "example",
  "option",
  "operational_note",
  "teacher_note",
  "body"
]);

const aiOutlineItemSchema = z
  .object({
    blockId: z.string(),
    text: z.string().optional(),
    isHeading: z.boolean(),
    outlineLevel: z.union([z.literal(1), z.literal(2), z.literal(3)]).optional(),
    role: aiOutlineRoleSchema,
    confidence: z.number().min(0).max(1).default(0.7),
    keepWithNext: z.boolean().default(false),
    keepWithPrevious: z.boolean().default(false),
    mustNotStartSlide: z.boolean().default(false),
    reason: z.string().default("")
  })
  .strict();

const aiOutlineProfileSchema = z
  .object({
    items: z.array(aiOutlineItemSchema).default([]),
    warnings: z.array(z.string()).default([])
  })
  .strict();

function clampConfidence(value: number) {
  return Math.max(0, Math.min(1, value));
}

function mergeAiOutlineProfile(
  baseline: DocumentOutlineProfile,
  parseResult: DocumentParseResult,
  aiItems: z.infer<typeof aiOutlineItemSchema>[]
): DocumentOutlineProfile {
  const knownBlocks = new Map(parseResult.blocks.map((block) => [block.id, block]));
  const aiByBlockId = new Map(aiItems.filter((item) => knownBlocks.has(item.blockId)).map((item) => [item.blockId, item]));

  return {
    ...baseline,
    items: baseline.items.map((baseItem): DocumentOutlineItem => {
      const aiItem = aiByBlockId.get(baseItem.blockId);
      if (!aiItem) {
        return baseItem;
      }
      const isHeading = aiItem.isHeading;
      const outlineLevel = isHeading ? aiItem.outlineLevel : undefined;
      const role = aiItem.role as OutlineRole;
      return {
        ...baseItem,
        text: aiItem.text ?? baseItem.text,
        isHeading,
        outlineLevel,
        role,
        confidence: clampConfidence(aiItem.confidence),
        keepWithNext: aiItem.keepWithNext,
        keepWithPrevious: aiItem.keepWithPrevious || aiItem.mustNotStartSlide,
        mustNotStartSlide: aiItem.mustNotStartSlide,
        reason: aiItem.reason || baseItem.reason
      };
    })
  };
}

function collectOutlinePayload(parseResult: DocumentParseResult, baseline: DocumentOutlineProfile) {
  const orderedBlocks = parseResult.blocks.filter((block) => block.visibility === "student").sort((left, right) => left.order - right.order);
  return {
    documentTitle: parseResult.title,
    sourceType: parseResult.sourceType,
    task: "Infer a document-local outline profile. Judge every listed block, not just regex patterns.",
    outputShape: {
      items: [
        {
          blockId: "string",
          text: "original text",
          isHeading: true,
          outlineLevel: "1 | 2 | 3 when isHeading=true",
          role: "document_title | module | stage | task | knowledge | summary | example | option | operational_note | teacher_note | body",
          confidence: "0..1",
          keepWithNext: true,
          keepWithPrevious: false,
          mustNotStartSlide: false,
          reason: "short reason based on document-local structure"
        }
      ],
      warnings: []
    },
    principles: [
      "Infer levels from consistency inside this document, not from a fixed global regex.",
      "A line like （一） may be level 1 if it is the document's repeated top-level rhythm.",
      "A/B/C/D option lines must not be headings.",
      "目的：, 形式：, 前/后1分钟： and similar operation notes are not headings.",
      "Standalone （1）, （2） lines are not headings when they are problem subitems.",
      "Long sentence-like lines should be downgraded even if Word marked them as headings.",
      "Repeated same-shape headings across the whole document are stronger evidence than one title-looking line.",
      "Use keepWithNext for headings/cues that should stay with their following body.",
      "Use mustNotStartSlide for options, formula continuations, short operation notes, and problem continuations."
    ],
    baselinePatternSummary: baseline.patternSummary,
    blocks: orderedBlocks.map((block, index) => {
      const baselineItem = outlineItemForBlock(baseline, block);
      const previous = orderedBlocks[index - 1];
      const next = orderedBlocks[index + 1];
      return {
        blockId: block.id,
        order: block.order,
        text: block.rawText,
        blockKind: block.blockKind,
        semanticRole: block.semanticRole,
        headingLevel: block.headingLevel,
        topicStart: block.topicStart,
        groupHint: block.groupHint,
        pageBreakPolicy: block.pageBreakPolicy,
        textChars: String(block.rawText ?? "").trim().length,
        previousText: previous ? blockPreview(previous).slice(0, 120) : undefined,
        nextText: next ? blockPreview(next).slice(0, 120) : undefined,
        baselineOutline: baselineItem
          ? {
              isHeading: baselineItem.isHeading,
              outlineLevel: baselineItem.outlineLevel,
              role: baselineItem.role,
              keepWithNext: baselineItem.keepWithNext,
              mustNotStartSlide: baselineItem.mustNotStartSlide,
              reason: baselineItem.reason
            }
          : undefined
      };
    })
  };
}

export async function buildDocumentOutlineProfileWithModel(params: {
  layoutModel: string;
  providerCredentials?: GenerateRequest["providerCredentials"];
  logger: TaskLogger;
  parseResult: DocumentParseResult;
}): Promise<{ profile: DocumentOutlineProfile; usedModel: boolean; fallbackReason?: string }> {
  const baseline = buildDocumentOutlineProfile(params.parseResult);
  const provider = resolveProviderConfig(params.layoutModel, params.providerCredentials);
  const profile = getModelProfile(params.layoutModel);

  if (provider.provider === "mock") {
    return { profile: baseline, usedModel: false, fallbackReason: "mock_model" };
  }

  if (!provider.apiKey) {
    params.logger.warn("outline-ai", "Missing API key for outline model; deterministic outline profile will be used.", {
      layoutModel: params.layoutModel
    });
    return { profile: baseline, usedModel: false, fallbackReason: "missing_api_key" };
  }

  const client = new OpenAI({
    apiKey: provider.apiKey,
    baseURL: provider.baseURL
  });

  const systemPrompt = [
    "You infer document-local outline structure for faithful PPT pagination.",
    "Return strict JSON only with shape {\"items\":[...],\"warnings\":[]}.",
    "Judge each provided blockId independently, but use whole-document consistency to choose heading levels.",
    "Never rewrite content. Preserve block IDs exactly. Do not invent block IDs."
  ].join("\n");

  try {
    const response = await client.chat.completions.create({
      model: params.layoutModel,
      response_format: profile.supportsJsonObject ? { type: "json_object" } : undefined,
      messages: profile.supportsSystemPrompt
        ? [
            { role: "system", content: systemPrompt },
            { role: "user", content: JSON.stringify(collectOutlinePayload(params.parseResult, baseline)) }
          ]
        : [{ role: "user", content: `[SYSTEM]\n${systemPrompt}\n[/SYSTEM]\n${JSON.stringify(collectOutlinePayload(params.parseResult, baseline))}` }]
    });

    const content = response.choices[0]?.message?.content ?? "";
    const parsed = aiOutlineProfileSchema.parse(JSON.parse(content));
    return {
      profile: mergeAiOutlineProfile(baseline, params.parseResult, parsed.items),
      usedModel: true
    };
  } catch (error) {
    params.logger.warn("outline-ai", "Outline model failed; deterministic outline profile will be used.", {
      layoutModel: params.layoutModel,
      error: error instanceof Error ? error.message : String(error)
    });
    return { profile: baseline, usedModel: false, fallbackReason: "model_error" };
  }
}

function normalizePlannerText(text: string) {
  return String(text ?? "")
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'")
    .replace(/\s+/g, "")
    .trim();
}

function isMathFormulaLikeBlock(block: SourceBlock) {
  const text = normalizePlannerText(block.rawText);
  return Boolean(
    block.formula ||
      block.inlineSegments?.some((segment) => segment.kind === "formula") ||
      /[=⊥⟺θ∙·√∈<>]|cos|sin|tan|向量|坐标|模长|数量积|夹角|垂直|[xyabAB][₀-₉0-9]/i.test(text)
  );
}

function isMathTeachingStageTitle(block: SourceBlock) {
  if (block.visibility !== "student") {
    return false;
  }
  const text = normalizePlannerText(block.rawText);
  if (text.length > 24) {
    return false;
  }
  return /^(一[、.．]?)?["'“”]?导["'“”]?|^二[、.．]?["'“”]?思["'“”]?|^三[、.．]?["'“”]?议["'“”]?|^四?[、.．]?["'“”]?展["'“”]?|^五[、.．]?["'“”]?评["'“”]?|^六[、.．]?["'“”]?检["'“”]?|^七[、.．]?板书设计|^板书设计/.test(text);
}

function isMathFormulaHeading(block: SourceBlock) {
  const text = normalizePlannerText(block.rawText);
  return /数量积.*坐标表示|模长.*坐标表示|向量夹角.*坐标表示|垂直.*坐标表示|知识点|题型[一二三四五六七八九十\d]/.test(text);
}

function isMathProblemLikeBlock(block: SourceBlock) {
  const text = normalizePlannerText(block.rawText);
  return /^(已知|完成P?\d|A[.．、-]|[A-D][.．、-]|目的[:：]|形式[:：]|后\d?分钟[:：])/.test(text) || /[(（]\s*[A-D]\s*[)）.]/.test(text);
}

function isMathTinyOperationalNote(block: SourceBlock) {
  const text = normalizePlannerText(block.rawText);
  return text.length <= 24 && /红笔标记|有疑问|形式[:：]|目的[:：]|后\d?分钟[:：]|前\d?分钟[:：]|背记[:：]?/.test(text);
}

function estimatePlannerHeightUnitsForProfile(block: SourceBlock, profile: PagePlannerProfile) {
  const base = estimatePlannerHeightUnits(block);
  if ((profile !== "math" && profile !== "chinese") || block.visibility !== "student") {
    return base;
  }
  let multiplier = 1;
  if (profile === "math") {
    if (isMathFormulaLikeBlock(block)) {
      multiplier += 0.35;
    }
    if (isMathFormulaHeading(block)) {
      multiplier += 0.18;
    }
    if (isMathProblemLikeBlock(block)) {
      multiplier += 0.18;
    }
  } else {
    const text = normalizePlannerText(block.rawText);
    if (/^(?:[一二三四五六七八九十]+[、.．])?(?:导|思|议|展|评|检|用)(?:环节设计)?/.test(text)) {
      multiplier += 0.22;
    }
    if (/^(?:答案|解析|赏析|品析|归纳|总结|提示|说明|参考答案|答：|解析：)/.test(text)) {
      multiplier += 0.14;
    }
    if (/^(?:[一二三四五六七八九十]+[、.．]|\d+[.．、]|[A-D][.．、]|[（(]\d+[)）])/.test(text)) {
      multiplier += 0.16;
    }
  }
  return Math.min(78, Math.ceil(base * multiplier));
}

function isEnglishVocabularyInlineCueForPlanner(block: SourceBlock) {
  if (normalizePlannerText(block.rawText).length === 0 || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizePlannerText(block.rawText);
  if (text.length > 140) {
    return false;
  }
  return (
    /^(?:[①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}[.．、])/.test(text) ||
    /(?:答案|解析|翻译|句意|填空|选择|匹配|改写|用所给词|根据句意|_{2,})/.test(text) ||
    /^[A-Za-z][A-Za-z' -]{1,42}$/.test(text)
  );
}

function estimatePlannerLines(block: SourceBlock) {
  const text = String(block.rawText ?? "").replace(/\s+/g, " ").trim();
  if (!text) {
    return 1;
  }
  const charsPerLineBase = block.blockKind === "title" ? 18 : block.blockKind === "list" ? 22 : 28;
  const headingTightness = block.headingLevel > 0 ? Math.max(0.7, 1 - block.headingLevel * 0.08) : 1;
  const charsPerLine = Math.max(8, Math.floor(charsPerLineBase * headingTightness));
  return text
    .split(/\n+/)
    .filter(Boolean)
    .reduce((sum, line) => sum + Math.max(1, Math.ceil(line.length / charsPerLine)), 0);
}

function estimatePlannerHeightUnits(block: SourceBlock) {
  if (block.blockKind === "table") {
    const rowCount = (block.table?.headers.length ? 1 : 0) + (block.table?.rows.length ?? 0);
    const columnCount = Math.max(block.table?.headers.length ?? 0, ...(block.table?.rows ?? []).map((row) => row.length), 0);
    return Math.min(72, 18 + rowCount * 7 + columnCount * 2);
  }

  if (block.editableLevel === "bitmap" || block.blockKind === "image") {
    if (block.visualWeight === "heavy") return 52;
    if (block.visualWeight === "medium") return 40;
    return 28;
  }

  const lines = estimatePlannerLines(block);
  if (block.blockKind === "title") {
    return Math.min(32, 10 + lines * (block.headingLevel <= 1 ? 6 : 5));
  }

  if (block.blockKind === "list") {
    return Math.min(38, 10 + lines * 5);
  }

  return Math.min(42, 8 + lines * 4);
}

function estimatePlannerDensity(units: number) {
  if (units >= 48) return "heavy";
  if (units >= 30) return "medium";
  if (units >= 18) return "light";
  return "tiny";
}

function isHardSlideBoundary(block: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  const outline = outlineItemForBlock(outlineProfile, block);
  if (outline) {
    return block.visibility === "student" && outline.isHeading && outline.outlineLevel === 1 && !outline.mustNotStartSlide;
  }
  return block.visibility === "student" && block.blockKind === "title" && (block.pageBreakPolicy === "hard" || block.headingLevel === 1);
}

function isSoftSlideBoundary(block: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  const outline = outlineItemForBlock(outlineProfile, block);
  if (outline) {
    return block.visibility === "student" && outline.isHeading && (outline.outlineLevel === 2 || outline.outlineLevel === 3);
  }
  return (
    block.visibility === "student" &&
    block.blockKind === "title" &&
    (block.topicStart || block.semanticRole === "summaryTitle" || block.semanticRole === "topicTitle" || block.semanticRole === "taskTitle")
  );
}

function blockSectionKey(block: SourceBlock) {
  return block.parentSectionId ?? block.sectionTitle ?? block.clusterId ?? "";
}

function normalizeSemanticText(text: string) {
  return String(text ?? "")
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'")
    .replace(/\s+/g, "")
    .trim();
}

function isShortTeachingPromptBlock(block?: SourceBlock) {
  if (!block || block.blockKind !== "title") {
    return false;
  }
  const semantic = normalizeSemanticText(block.rawText);
  if (!semantic || semantic.length > 16) {
    return false;
  }
  if (block.semanticRole === "promptTitle") {
    return true;
  }
  return /^(品析|赏析|研读|字音识别|字形辨析|文常积累|课堂活动|合作探究|问题探究|学习活动|学习任务|展示任务|评价任务|笔记区|展示区|活动区|["']?展["']?["']?评["']?(笔记区|展示区|活动区)?)[:：]?$/.test(
    semantic
  );
}

function findSemanticUnitEndIndex(blocks: SourceBlock[], startIndex: number, outlineProfile?: DocumentOutlineProfile) {
  const anchor = blocks[startIndex];
  if (!anchor) {
    return startIndex;
  }
  let endIndex = startIndex;
  for (let index = startIndex + 1; index < blocks.length; index += 1) {
    const block = blocks[index];
    if (!block) {
      break;
    }
    const outline = outlineItemForBlock(outlineProfile, block);
    if (isHardSlideBoundary(block, outlineProfile)) {
      break;
    }
    if (outline?.isHeading || block.blockKind === "title") {
      break;
    }
    endIndex = index;
    if (block.blockKind === "table" || block.blockKind === "list" || block.editableLevel === "bitmap" || block.blockKind === "image") {
      break;
    }
  }
  return endIndex;
}

function semanticUnitSize(blocks: SourceBlock[], startIndex: number, outlineProfile?: DocumentOutlineProfile) {
  const endIndex = findSemanticUnitEndIndex(blocks, startIndex, outlineProfile);
  return Math.max(1, endIndex - startIndex + 1);
}

function shouldStartNewChunk(current: SourceBlock[], next: SourceBlock, profile: PagePlannerProfile = "default", outlineProfile?: DocumentOutlineProfile) {
  const previous = current[current.length - 1];
  if (!previous) {
    return false;
  }

  const nextOutline = outlineItemForBlock(outlineProfile, next);
  const previousOutline = outlineItemForBlock(outlineProfile, previous);
  if (nextOutline) {
    if (nextOutline.mustNotStartSlide) {
      return false;
    }
    if (nextOutline.isHeading && nextOutline.outlineLevel === 1 && current.some((block) => !outlineItemForBlock(outlineProfile, block)?.mustNotStartSlide)) {
      return true;
    }
    if (nextOutline.isHeading && nextOutline.outlineLevel === 2 && previousOutline?.role !== "operational_note" && current.some((block) => !outlineItemForBlock(outlineProfile, block)?.keepWithNext)) {
      return true;
    }
    if (previousOutline?.keepWithNext || nextOutline.keepWithPrevious) {
      return false;
    }
  } else if (profile === "math") {
    if (isMathTeachingStageTitle(next) && current.some((block) => !isMathTinyOperationalNote(block))) {
      return true;
    }
    if (isMathFormulaHeading(next) && current.some((block) => block.blockKind !== "title" || isMathFormulaLikeBlock(block))) {
      return true;
    }
    if (isMathTinyOperationalNote(previous) && !isMathTeachingStageTitle(next)) {
      return false;
    }
  } else if (profile === "chinese") {
    const nextText = normalizePlannerText(next.rawText);
    if (next.blockKind === "title" && (next.semanticRole === "stageTitle" || next.semanticRole === "summaryTitle")) {
      return true;
    }
    if (
      next.blockKind === "title" &&
      (next.semanticRole === "promptTitle" || next.semanticRole === "topicTitle" || next.semanticRole === "taskTitle")
    ) {
      return current.some((block) => block.blockKind !== "title");
    }
    if (/^(?:答案|解析|赏析|品析|归纳|总结|提示|说明|参考答案|答：|解析：)/.test(nextText) && current.some((block) => normalizePlannerText(block.rawText).length > 0)) {
      return true;
    }
    if (/^(?:导|思|议|展|评|检|用)(?:环节设计)?/.test(nextText) && current.some((block) => block.blockKind !== "title")) {
      return true;
    }
  } else if (profile === "english") {
    if (isEnglishVocabularyInlineCueForPlanner(next)) {
      return false;
    }
    if (isEnglishVocabularyInlineCueForPlanner(previous) && next.visibility === "student" && next.editableLevel === "text") {
      return false;
    }
    const nextText = normalizePlannerText(next.rawText);
    if (/^(?:[一二三四五六七八九十]+[、.．:：]?)?[“"']?[导思议展评检用][”"']?(?:环节|环节设计)|^(?:lead[- ]?in|warm[- ]?up|pre[- ]?reading|while[- ]?reading|post[- ]?reading|practice|summary|homework)$/i.test(nextText)) {
      return current.some((block) => !isEnglishVocabularyInlineCueForPlanner(block));
    }
  }

  if (isHardSlideBoundary(next, outlineProfile)) {
    return true;
  }

  if (next.blockKind === "title") {
    if (next.semanticRole === "stageTitle" || next.semanticRole === "summaryTitle") {
      return true;
    }
    if (next.topicStart && current.some((block) => block.blockKind !== "title")) {
      return true;
    }
    if (previous.blockKind !== "title" && next.semanticRole === "taskTitle") {
      return true;
    }
  }

  if (previous.editableLevel === "bitmap" && next.blockKind === "title") {
    return true;
  }

  const currentSection = blockSectionKey(previous);
  const nextSection = blockSectionKey(next);
  if (currentSection && nextSection && currentSection !== nextSection && next.blockKind === "title") {
    return true;
  }

  return false;
}

export function buildSemanticChunks(parseResult: DocumentParseResult, profile: PagePlannerProfile = "default", outlineProfile?: DocumentOutlineProfile): SemanticChunk[] {
  const orderedStudentBlocks = parseResult.blocks.filter((block) => block.visibility === "student").sort((left, right) => left.order - right.order);
  const chunks: SourceBlock[][] = [];
  let current: SourceBlock[] = [];

  for (const block of orderedStudentBlocks) {
    if (current.length === 0) {
      current = [block];
      continue;
    }

    if (shouldStartNewChunk(current, block, profile, outlineProfile)) {
      chunks.push(current);
      current = [block];
      continue;
    }

    current.push(block);
  }

  if (current.length > 0) {
    chunks.push(current);
  }

  return chunks.map((chunk, index) => {
    const ordered = [...chunk].sort((left, right) => left.order - right.order);
    const estimatedHeightUnits = ordered.reduce((sum, block) => sum + estimatePlannerHeightUnitsForProfile(block, profile), 0);
    const titleBlock = ordered.find((block) => outlineItemForBlock(outlineProfile, block)?.isHeading) ?? ordered.find((block) => block.blockKind === "title");
    const roleAnchor = titleBlock ?? ordered[0];
    const outlineAnchor = outlineItemForBlock(outlineProfile, roleAnchor);
    return {
      id: `chunk_${String(index + 1).padStart(3, "0")}`,
      startBlockId: ordered[0].id,
      endBlockId: ordered[ordered.length - 1].id,
      blockIds: ordered.map((block) => block.id),
      titleBlockId: titleBlock?.id,
      sectionTitle: ordered[0].sectionTitle,
      semanticRole: outlineAnchor?.role ?? roleAnchor?.semanticRole ?? "bodyText",
      groupHint: roleAnchor?.groupHint ?? "general",
      hasVisual: ordered.some((block) => block.blockKind === "image" || block.editableLevel === "bitmap" || block.blockKind === "table"),
      estimatedHeightUnits,
      textPreview: ordered
        .map((block) => blockPreview(block))
        .filter(Boolean)
        .join(" | ")
        .slice(0, 400)
    };
  });
}

export function collectPagePlannerPayload(
  parseResult: DocumentParseResult,
  subject: GenerateRequest["subject"] = "chemistry",
  outlineProfile?: DocumentOutlineProfile,
  englishLessonType?: GenerateRequest["englishLessonType"]
) {
  const orderedStudentBlocks = parseResult.blocks.filter((block) => block.visibility === "student").sort((left, right) => left.order - right.order);
  const orderedTeacherNotes = parseResult.blocks.filter((block) => block.visibility === "teacherNote").sort((left, right) => left.order - right.order);
  const profile: PagePlannerProfile =
    subject === "chemistry"
      ? "chemistry"
      : subject === "math"
          ? "math"
          : subject === "chinese"
            ? "chinese"
            : subject === "english"
              ? "english"
              : "default";
  const chunks = buildSemanticChunks(parseResult, profile, outlineProfile);

  return {
    documentTitle: parseResult.title,
    sourceType: parseResult.sourceType,
    subject,
    englishLessonType: subject === "english" ? englishLessonTypeLabel(englishLessonType) : undefined,
    plannerMode: outlineProfile
      ? "outline_profile_chunk_pagination_v1"
        : subject === "chemistry"
        ? "chemistry_classroom_pagination_v1"
        : subject === "biology"
          ? "biology_classroom_pagination_v1"
        : subject === "math"
        ? "math_classroom_rhythm_pagination_v1"
        : subject === "chinese"
          ? "chinese_classroom_pagination_v1"
          : subject === "english"
            ? `english_${englishLessonTypeLabel(englishLessonType)}_classroom_pagination_v1`
          : "semantic_chunk_pagination_v1",
    documentOutlineProfile: outlineProfile
      ? {
          patternSummary: outlineProfile.patternSummary,
          items: outlineProfile.items.map((item) => ({
            blockId: item.blockId,
            order: item.order,
            isHeading: item.isHeading,
            outlineLevel: item.outlineLevel,
            role: item.role,
            confidence: item.confidence,
            keepWithNext: item.keepWithNext,
            keepWithPrevious: item.keepWithPrevious,
            mustNotStartSlide: item.mustNotStartSlide,
            reason: item.reason,
            textPreview: item.text.slice(0, 120)
          }))
        }
      : undefined,
    constraints: {
      sourceOnly: true,
      doNotRewrite: true,
      outputOnlyChunkIds: true,
      preserveReadingOrder: true,
      neverReorderChunks: true,
      keepOriginalOrderUnlessGroupingAdjacentNeighbors: true,
      noEmptySlides: true,
      avoidHeadingOnlySlidesWhenPossible: true,
      keepAdjacentSubtitleWithOwnBodyWhenReasonable: true,
      preferBalancedSlidesOverMechanicalTitleSplits: true
    },
    slideCapacity: {
      units: AI_SLIDE_CAPACITY_UNITS,
      comfortableMin: subject === "math" ? 36 : subject === "chinese" ? 34 : 42,
      comfortableMax: subject === "math" ? 76 : subject === "chinese" ? 78 : subject === "english" ? 82 : 88,
      sparseBelow: subject === "math" ? 24 : subject === "chinese" ? 20 : subject === "english" ? 24 : 28,
      denseAbove: subject === "math" ? 82 : subject === "chinese" ? 84 : subject === "english" ? 86 : 92
    },
    ...(subject === "math"
      ? {
          subjectPaginationRules: [
            "Paginate for classroom teaching rhythm, not mechanical source paragraph structure.",
            "Treat 导/思/议/展/评/检/板书设计 as major teaching-stage rhythm boundaries.",
            "Keep theorem, formula heading, formula body, and immediate explanation together when possible.",
            "Keep problem stem, conditions, task directions, and A/B/C/D options together when possible.",
            "Do not leave tiny operational notes such as 红笔标记有疑问的地方, 形式, 目的, 前/后1分钟 alone on a slide.",
            "Do not mix a trailing 展 activity note with the start of 五评/知识点 unless both sides are only short transition cues.",
            "Math formulas and coordinate expressions are dense; prefer slightly sparser slides for readability."
          ]
        }
      : subject === "chinese"
        ? {
            subjectPaginationRules: [
              "Paginate for classroom teaching rhythm, not mechanical source paragraph structure.",
              "Treat 导/思/议/展/评/检/用 and similar teaching-stage labels as meaningful pagination boundaries.",
              "Keep question titles, subquestions, answer explanations, and immediately attached analysis together when possible.",
              "Do not split a short question title away from its first body unit when both fit on one slide.",
              "Do not leave sparse body fragments alone if they can be merged back without overflow.",
              "Prefer readable, slightly sparser slides over filling the slide to the maximum."
            ]
          }
        : {}),
    ...(subject === "english"
      ? {
          subjectPaginationRules: [
            "For English lessons, paginate by classroom skill rhythm rather than mechanical paragraph structure.",
            ...(englishLessonType === "vocabulary"
              ? [
                  "This is an English vocabulary lesson: preserve the classroom cycle of word list, learning goals, word-formation guidance, guided practice, usage-in-context practice, student questions, explanation/reveal, and quick check.",
                  "Vocabulary word-formation pages should be medium-dense row/table-like slides, not one giant blank worksheet item per slide.",
                  "Classify each short line by role from context before choosing a slide boundary: major stage title, task title, inline exercise cue, content, answer, or analysis.",
                  "Inline exercise cues such as circled-number items, translation labels, answer labels, vocabulary headwords, and short word/phrase labels must stay with their related item and must not become standalone title slides.",
                  "A line that looks like a title is not necessarily a slide title. If nearby lines are examples, blanks, answers, translations, or explanations, treat the line as an inline cue unless it clearly opens a new classroom stage."
                ]
              : englishLessonType === "extensive_reading"
                ? [
                    "This is an English extensive-reading lesson: prioritize prediction, skimming, main idea, structure, scanning tasks, and output discussion."
                  ]
                : englishLessonType === "intensive_reading"
                  ? [
                      "This is an English intensive-reading lesson: prioritize paragraph-by-paragraph reading, sentence analysis, language points, translation/paraphrase, and consolidation."
                    ]
                  : []),
            "Keep Lead-in/Warm-up, Pre-reading, While-reading, Post-reading, Listening, Speaking, Writing, Grammar, Vocabulary, Practice, Summary, and Homework as recognizable teaching units.",
            "Do not isolate a short skill heading such as Reading, Grammar, Vocabulary, Practice, or Summary when its first related instruction or example can fit.",
            "Use semantic role judgment rather than surface formatting alone: Word heading styles can be wrong. A short heading-like line inside exercises should be grouped with its local content.",
            "Keep exercise stems, blanks, A/B/C/D options, matching items, and answer prompts together whenever capacity allows.",
            "Keep vocabulary/phrase lists with their pronunciation, meaning, example sentence, or usage note when readable.",
            "Keep grammar explanations with the immediate example sentence and first practice item when capacity allows.",
            "Prefer readable medium-density slides for reading passages and exercises; split at skill or task boundaries when a passage becomes dense."
          ]
        }
      : subject === "biology"
        ? {
            subjectPaginationRules: [
              "For biology classroom and practice/check content, treat each multiple-choice question as one question unit whenever possible.",
              "A question unit includes the stem, any immediately following image/table/formula/diagram, and the A/B/C/D options.",
              "Question stems may begin with [典例], [典例1], [例题], [练习], may contain wording like 下列...的是( ) / 正确的是( ) / 错误的是( ), or may be followed immediately by A/B/C/D options.",
              "If the stem, support visual/table/formula, and A-D options can fit on one slide, they must stay on the same slide.",
              "Do not leave a stem on one slide and move only some options to the next slide if starting the whole question unit on a new slide would fit.",
              "答案 and 解析 are not part of the question unit and may go on later slides, but do not combine a previous answer/analysis with the next question stem in a way that forces the next question's options to split."
            ]
          }
      : {}),
    candidateTemplates: compactTemplateCandidates,
    chunks: chunks.map((chunk, index) => ({
      id: chunk.id,
      titleBlockId: chunk.titleBlockId,
      sectionTitle: chunk.sectionTitle,
      semanticRole: chunk.semanticRole,
      groupHint: chunk.groupHint,
      hasVisual: chunk.hasVisual,
      estimatedHeightUnits: chunk.estimatedHeightUnits,
      textPreview: chunk.textPreview,
      previousChunkId: index > 0 ? chunks[index - 1].id : undefined,
      nextChunkId: index < chunks.length - 1 ? chunks[index + 1].id : undefined
    })),
    sourcePages: parseResult.pages.map((page) => ({
      pageNumber: page.pageNumber,
      studentChunkIds: chunks
        .filter((chunk) => chunk.blockIds.some((id) => page.blockIds.includes(id)))
        .map((chunk) => chunk.id),
      teacherNoteIds: page.blockIds.filter((id) => parseResult.blocks.find((block) => block.id === id)?.visibility === "teacherNote")
    })),
    blockSummaries: orderedStudentBlocks.map((block, index) => {
      const previous = orderedStudentBlocks[index - 1];
      const next = orderedStudentBlocks[index + 1];
      const outline = outlineItemForBlock(outlineProfile, block);
      const nextOutline = outlineItemForBlock(outlineProfile, next);
      const previousOutline = outlineItemForBlock(outlineProfile, previous);
      const estimatedHeightUnits = estimatePlannerHeightUnitsForProfile(block, profile);
      const sectionKey = blockSectionKey(block);
      const nextSectionKey = next ? blockSectionKey(next) : "";
      const previousSectionKey = previous ? blockSectionKey(previous) : "";
      const semanticUnitBlockCount = (outline?.isHeading || block.blockKind === "title") ? semanticUnitSize(orderedStudentBlocks, index, outlineProfile) : 1;
      const keepWithNext =
        outline?.keepWithNext ??
        Boolean(
          next &&
            !isHardSlideBoundary(next, outlineProfile) &&
            ((block.blockKind === "title" && next.blockKind !== "title") ||
              (block.semanticRole === "promptTitle" && next.blockKind !== "title") ||
              (block.semanticRole === "taskTitle" && next.blockKind !== "title"))
        );
      const keepWithPrevious =
        outline?.keepWithPrevious ??
        Boolean(
          previous &&
            !isHardSlideBoundary(block, outlineProfile) &&
            ((block.blockKind !== "title" && previous.blockKind === "title") ||
              (block.semanticRole === "bodyText" && previous.semanticRole === "promptTitle"))
        );

      return {
        sourcePage: block.sourcePage,
        order: block.order,
        blockKind: block.blockKind,
        editableLevel: block.editableLevel,
        groupHint: block.groupHint,
        semanticRole: block.semanticRole,
        outline: outline
          ? {
              isHeading: outline.isHeading,
              outlineLevel: outline.outlineLevel,
              role: outline.role,
              confidence: outline.confidence,
              keepWithNext: outline.keepWithNext,
              keepWithPrevious: outline.keepWithPrevious,
              mustNotStartSlide: outline.mustNotStartSlide,
              reason: outline.reason
            }
          : undefined,
        headingLevel: block.headingLevel,
        topicStart: block.topicStart,
        taskLevel: block.taskLevel,
        visualWeight: block.visualWeight,
        pageBreakPolicy: block.pageBreakPolicy,
        canSplit: block.canSplit,
        sectionTitle: block.sectionTitle,
        parentSectionId: block.parentSectionId,
        clusterId: block.clusterId,
        textChars: String(block.rawText ?? "").trim().length,
        estimatedLines: estimatePlannerLines(block),
        estimatedHeightUnits,
        density: estimatePlannerDensity(estimatedHeightUnits),
        hardBoundaryBefore: isHardSlideBoundary(block, outlineProfile),
        softBoundaryBefore: isSoftSlideBoundary(block, outlineProfile),
        hardBoundaryAfter: next ? isHardSlideBoundary(next, outlineProfile) : false,
        softBoundaryAfter: next ? isSoftSlideBoundary(next, outlineProfile) : false,
        previousStudentBlockId: previous?.id,
        nextStudentBlockId: next?.id,
        sameSectionAsPrevious: Boolean(previous && sectionKey && sectionKey === previousSectionKey),
        sameSectionAsNext: Boolean(next && sectionKey && sectionKey === nextSectionKey),
        keepWithNext,
        keepWithPrevious,
        shortPromptTitle: isShortTeachingPromptBlock(block),
        mustKeepWithOwnBody: Boolean((outline?.isHeading || block.blockKind === "title") && keepWithNext && semanticUnitBlockCount > 1),
        semanticUnitBlockCount,
        titleLike: outline?.isHeading ?? block.blockKind === "title",
        visualLike: block.blockKind === "table" || block.blockKind === "image" || block.editableLevel === "bitmap",
        textPreview: blockPreview(block).slice(0, 120),
        tableShape: block.table
          ? {
              columns: Math.max(block.table.headers.length, ...block.table.rows.map((row) => row.length), 0),
              rows: block.table.rows.length
            }
          : undefined,
        hasAsset: Boolean(block.assetId),
        ...(subject === "math"
          ? {
              mathFormulaLike: isMathFormulaLikeBlock(block),
              mathTeachingStageTitle: outline ? outline.isHeading && outline.outlineLevel === 1 : isMathTeachingStageTitle(block),
              mathFormulaHeading: outline ? outline.role === "knowledge" : isMathFormulaHeading(block),
              mathProblemLike: outline ? outline.role === "example" || outline.role === "option" : isMathProblemLikeBlock(block),
              mathTinyOperationalNote: outline ? outline.role === "operational_note" : isMathTinyOperationalNote(block)
            }
          : {})
      };
    }),
    teacherNotes: orderedTeacherNotes.map((block) => ({
      order: block.order,
      sourcePage: block.sourcePage,
      parentSectionId: block.parentSectionId,
      sectionTitle: block.sectionTitle,
      textPreview: blockPreview(block)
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
  subject?: GenerateRequest["subject"];
  englishLessonType?: GenerateRequest["englishLessonType"];
  outlineProfile?: DocumentOutlineProfile;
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

  const subject = params.subject ?? "chemistry";
  const englishLessonType = subject === "english" ? params.englishLessonType : undefined;
  const subjectPromptRules =
    subject === "math"
      ? [
          "For math documents, paginate for classroom teaching rhythm.",
          "Major teaching stages such as 导, 思, 议, 展, 评, 检, and 板书设计 should usually start a new rhythm section.",
          "Keep theorem/formula headings, formulas, coordinate expressions, and immediate explanations together whenever capacity allows.",
          "Keep a problem stem, conditions, task instructions, and answer options together whenever capacity allows.",
          "Merge tiny operational notes into neighboring slides; never isolate notes like 红笔标记有疑问的地方, 形式, 目的, or 前/后1分钟.",
          "Do not mix a trailing 展 note with the start of 五评/知识点 unless there is no substantive content on either side.",
          "Math formulas are dense; prefer readable, slightly sparser slides over filling the slide to the maximum."
        ]
      : subject === "chinese"
        ? [
            "For Chinese documents, paginate for classroom teaching rhythm.",
            "Major teaching stages such as 导, 思, 议, 展, 评, 检, and 用 should usually start a new rhythm section.",
            "Keep question titles, numbered subquestions, answer explanations, and immediate analysis together whenever capacity allows.",
            "Do not leave a short title, prompt line, or question stem alone when its first body unit fits on the same slide.",
            "Do not split a short answer or analysis continuation away from its surrounding content unless overflow is unavoidable.",
            "Prefer readable, slightly sparser slides over filling the slide to the maximum."
          ]
        : subject === "english"
          ? [
              "For English lessons, paginate around skill stages: Lead-in/Warm-up, Pre-reading, While-reading, Post-reading, Listening, Speaking, Writing, Grammar, Vocabulary, Practice, Summary, and Homework.",
              ...(englishLessonType === "vocabulary"
                ? [
                    "This English lesson subtype is vocabulary. Preserve a vocabulary classroom cycle: word list, goals, method guidance, guided word-formation practice, context practice, question/confusion, reveal/explanation, and check.",
                    "Use medium-dense row-like grouping for vocabulary and word-formation items; avoid sparse one-item or two-item slides when several short rows fit.",
                    "Before treating a short line as a slide title, decide its role from context: major stage title, task title, inline exercise cue, content, answer, or analysis.",
                    "Circled-number cues, translation labels, answer labels, vocabulary headwords, and short word/phrase labels inside exercises are inline cues. They must stay with the related examples, blanks, answers, and explanations."
                  ]
                : englishLessonType === "extensive_reading"
                  ? ["This English lesson subtype is extensive reading. Preserve prediction/skimming/main idea/structure/scanning/output rhythm."]
                  : englishLessonType === "intensive_reading"
                    ? ["This English lesson subtype is intensive reading. Preserve close reading, sentence analysis, language points, translation/paraphrase, and consolidation rhythm."]
                    : []),
              "Keep reading/listening task instructions with the first related question or activity when capacity allows.",
              "Keep grammar or vocabulary headings with examples and the first practice item when readable.",
              "Keep exercise stems, blanks, matching items, and A/B/C/D options together whenever capacity allows.",
              "Avoid title-only slides for short headings like Reading, Grammar, Vocabulary, Practice, or Summary."
            ]
        : [];
  const systemPrompt = [
    "You are a PPT pagination editor for faithful document conversion.",
    "Your job is to paginate semantic chunks, not raw block lists.",
    "Never write, rewrite, summarize, translate, or invent presentation content.",
    "Every chunk in the payload must appear exactly once in slide.chunkIds.",
    "Chunk order must stay exactly the same as the payload order.",
    "Each slide.chunkIds must be a contiguous chunk range from the source order, never a scattered selection.",
    "Blocks with visibility=teacherNote must not appear in slide.chunkIds. Put related teacher-note IDs in slide.teacherNoteIds when useful.",
    "Blocks with visibility=ignore can be omitted.",
    "Use only chunk IDs provided in the payload. Never invent IDs.",
    "Keep original order exactly. You may only choose slide boundaries between adjacent chunks; never reorder chunks.",
    "Read the payload as a layout-context document. The chunks already preserve original content boundaries, and the raw content must stay unchanged.",
    "A good plan is globally balanced: avoid both title-only sparse slides and overstuffed slides.",
    "Use slideCapacity.units as the rough per-slide budget. Prefer slides around comfortableMin..comfortableMax when possible.",
    "If the current slide is already dense, move a short subtitle chunk together with its own body chunk to the next slide instead of leaving the subtitle alone.",
    "If there is still room and adjacent chunks belong to the same semantic unit, keep them together.",
    "If documentOutlineProfile is present, use it as the source of truth for heading levels, roles, keepWithNext, keepWithPrevious, and mustNotStartSlide.",
    "outlineLevel=1 chunks are strong rhythm boundaries. outlineLevel=2 chunks are subsection boundaries and should usually stay with their following body. outlineLevel=3 chunks are task/cue titles and must not be isolated.",
    "mustNotStartSlide chunks must not start a new slide unless no legal alternative exists.",
    "stageTitle-like chunks are hard boundaries only when the outline profile or block metadata marks them as top-level. topicTitle, summaryTitle, topicStart, and taskTitle chunks are softer boundaries that often start a new slide, but may stay with nearby related chunks if the result is more balanced.",
    "A boundary does not mean a standalone slide. Do not make a slide from only one short heading/cue/stage chunk unless it is a true document/major-section cover or the following related chunks cannot fit.",
    "When a short heading/cue/stage chunk is immediately followed by short body text, task directions, prompt text, or enumerated instruction chunks from the same semantic unit, group those chunks on the same slide whenever capacity allows.",
    "Use sectionCover sparingly. If you choose sectionCover for a short standalone transition, the reason must state why the next related content cannot share the slide within capacity.",
    "Long enumerated chunks or enumerated chunks containing sentence punctuation are usually body/task instructions, not topic headings; keep them with their leading cue/heading when they are adjacent.",
    "Images, tables, diagrams, and their explanatory text should stay together whenever possible.",
    "Do not leave a topic/subtopic chunk alone at the bottom of a previous slide without its own content unless it is a true standalone cover.",
    "Do not isolate a dense table or heavy visual chunk from its immediately preceding task/topic chunk.",
    ...subjectPromptRules,
    "Reading order is the top priority, but you should still optimize the whole deck for semantic coherence and page balance.",
    "Use the order-preserving template IDs when you provide templateId: titleThenBodyCompact, titleThenTableCompact, titleThenVisualCompact, stackedReadingOrderCompact, visualOnlyPage, sectionCover, objectiveCards, twoColumnVisualFocus, tableFocus, practiceBoard, summaryBoard.",
    "Return strict JSON only with shape: {\"slides\":[{\"titleBlockId\":\"optional block id\",\"chunkIds\":[\"semantic chunk ids\"],\"teacherNoteIds\":[\"teacher-note block ids\"],\"templateId\":\"optional candidate template id\",\"reason\":\"short grouping reason\"}],\"warnings\":[]}.",
    "The reason field is for audit only and must not be used as slide content."
  ].join("\n");
  const userPrompt = JSON.stringify(collectPagePlannerPayload(params.parseResult, subject, params.outlineProfile, englishLessonType));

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
    const parsed = aiChunkPagePlanSchema.parse(JSON.parse(content));
    return {
      pagePlan: {
        slides: parsed.slides.map((slide) => ({
          ...slide,
          blockIds: []
        })),
        warnings: parsed.warnings
      },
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
