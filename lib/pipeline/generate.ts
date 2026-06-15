import path from "node:path";
import { ensureLocalEnvLoaded } from "../ai/client";
import { parseDocument } from "../document/parse";
import { AppError, errorCodes } from "../errors";
import { buildLayoutPlan } from "../layout/plan";
import { TaskLogger } from "../logger";
import { exportLayoutPlanToPptx } from "../ppt/export";
import { ensureDir, getTaskDir, loadUploadedFile, saveJsonArtifact, saveLogs } from "../storage";
import { DocumentParseResult, GenerateRequest, GenerateResponse, generateRequestSchema } from "../types";
import { createTaskId } from "../utils";

function normalizeFormulaTypesForSubject(parseResult: DocumentParseResult, subject: GenerateRequest["subject"]) {
  if (subject !== "math") {
    return parseResult;
  }

  return {
    ...parseResult,
    blocks: parseResult.blocks.map((block) => ({
      ...block,
      formula: block.formula ? { ...block.formula, formulaType: "math" as const } : undefined,
      inlineSegments: block.inlineSegments?.map((segment) =>
        segment.kind === "formula"
          ? {
              ...segment,
              formula: { ...segment.formula, formulaType: "math" as const }
            }
          : segment
      )
    }))
  };
}

function normalizePhysicsText(text: string) {
  return String(text ?? "")
    .replace(/\s+/g, "")
    .trim();
}

function isPhysicsOptionText(text: string) {
  const normalized = normalizePhysicsText(text);
  return /^[A-D][.．、]/.test(normalized) || /[A-D][.．、]\S+.*[B-D][.．、]\S+/.test(normalized);
}

function isPhysicsQuestionPartText(text: string) {
  const normalized = normalizePhysicsText(text);
  if (!normalized) {
    return false;
  }
  return /^(?:[（(]\d+[)）]|\d+[)）]|[①②③④⑤⑥⑦⑧⑨])/.test(normalized);
}

function isPhysicsStageOrModuleText(text: string) {
  const normalized = normalizePhysicsText(text);
  return (
    /^【(?:课程标准|学习目标|重点难点|教学目标|核心素养|教材分析|学情分析|考情分析)】$/.test(normalized) ||
    /(?:导|思|议|展|评|检|用)环节设计/.test(normalized)
  );
}

function findMatchingParen(text: string, openIndex: number) {
  let depth = 0;
  for (let index = openIndex; index < text.length; index += 1) {
    if (text[index] === "(") {
      depth += 1;
    } else if (text[index] === ")") {
      depth -= 1;
      if (depth === 0) {
        return index;
      }
    }
  }
  return -1;
}

function splitTopLevelEqArgs(text: string) {
  let depth = 0;
  for (let index = 0; index < text.length; index += 1) {
    if (text[index] === "(") {
      depth += 1;
    } else if (text[index] === ")") {
      depth = Math.max(0, depth - 1);
    } else if (text[index] === "," && depth === 0) {
      return [text.slice(0, index), text.slice(index + 1)] as const;
    }
  }
  return undefined;
}

function unwrapEqCommand(text: string, command: string) {
  let output = text;
  let searchFrom = 0;
  const marker = `${command}(`;
  while (searchFrom < output.length) {
    const start = output.indexOf(marker, searchFrom);
    if (start < 0) break;
    const openIndex = start + marker.length - 1;
    const closeIndex = findMatchingParen(output, openIndex);
    if (closeIndex < 0) break;
    const inner = output.slice(openIndex + 1, closeIndex);
    output = `${output.slice(0, start)}${inner}${output.slice(closeIndex + 1)}`;
    searchFrom = start + inner.length;
  }
  return output;
}

function replaceEqFractions(text: string): string {
  let output = text;
  let searchFrom = 0;
  const marker = "\\f(";
  while (searchFrom < output.length) {
    const start = output.indexOf(marker, searchFrom);
    if (start < 0) break;
    const openIndex = start + marker.length - 1;
    const closeIndex = findMatchingParen(output, openIndex);
    if (closeIndex < 0) break;
    const inner = output.slice(openIndex + 1, closeIndex);
    const args = splitTopLevelEqArgs(inner);
    if (!args) {
      searchFrom = closeIndex + 1;
      continue;
    }
    const numerator = normalizePhysicsEqText(args[0]);
    const denominator = normalizePhysicsEqText(args[1]);
    const formatPart = (value: string) => (/^[A-Za-z0-9\u4e00-\u9fffλΔx]+$/.test(value) ? value : `(${value})`);
    const replacement = `${formatPart(numerator)}/${formatPart(denominator)}`;
    output = `${output.slice(0, start)}${replacement}${output.slice(closeIndex + 1)}`;
    searchFrom = start + replacement.length;
  }
  return output;
}

function replaceEqBrackets(text: string) {
  let output = text;
  let searchFrom = 0;
  const marker = "\\b\\lc\\|\\rc\\|(";
  while (searchFrom < output.length) {
    const start = output.indexOf(marker, searchFrom);
    if (start < 0) break;
    const openIndex = start + marker.length - 1;
    const closeIndex = findMatchingParen(output, openIndex);
    if (closeIndex < 0) break;
    const replacement = `|${normalizePhysicsEqText(output.slice(openIndex + 1, closeIndex))}|`;
    output = `${output.slice(0, start)}${replacement}${output.slice(closeIndex + 1)}`;
    searchFrom = start + replacement.length;
  }
  return output;
}

function normalizePhysicsEqText(text: string): string {
  let output = String(text ?? "");
  output = output.replace(/\beq\s+/gi, "");
  output = replaceEqBrackets(output);
  output = unwrapEqCommand(output, "\\a\\vs4\\al\\co1");
  output = unwrapEqCommand(output, "\\a\\al");
  output = replaceEqFractions(output);
  return output
    .replace(/\\[a-zA-Z]+(?:-?\d+)?/g, "")
    .replace(/\s+/g, " ")
    .replace(/\(\s+/g, "(")
    .replace(/\s+\)/g, ")")
    .trim();
}

function normalizePhysicsEqFieldsInText(text: string) {
  if (!/\\[a-zA-Z]+|\beq\s+\\/i.test(text)) {
    return text;
  }
  return normalizePhysicsEqText(text);
}

function normalizePhysicsQuestionBlocks(parseResult: DocumentParseResult, subject: GenerateRequest["subject"]) {
  if (subject !== "physics") {
    return parseResult;
  }

  return {
    ...parseResult,
    blocks: parseResult.blocks.map((block) => {
      const rawText = normalizePhysicsEqFieldsInText(block.rawText);
      const inlineSegments = block.inlineSegments?.map((segment) =>
        segment.kind === "text"
          ? {
              ...segment,
              text: normalizePhysicsEqFieldsInText(segment.text)
            }
          : segment
      );
      if (block.visibility !== "student" || block.blockKind !== "title" || isPhysicsStageOrModuleText(block.rawText)) {
        return {
          ...block,
          rawText,
          inlineSegments
        };
      }
      if (!isPhysicsOptionText(block.rawText) && !isPhysicsQuestionPartText(block.rawText)) {
        return {
          ...block,
          rawText,
          inlineSegments
        };
      }
      return {
        ...block,
        rawText,
        inlineSegments,
        blockKind: "paragraph" as const,
        headingLevel: 0,
        headingStrength: "none" as const,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        titleKind: undefined,
        taskLevel: 0
      };
    })
  };
}

function normalizeChineseText(text: string) {
  return String(text ?? "").replace(/\s+/g, "").trim();
}

function isChineseLongNumberedBodyTitle(block: { blockKind: string; visibility: string; rawText: string; semanticRole: string }) {
  if (block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  if (!["promptTitle", "taskTitle", "topicTitle"].includes(block.semanticRole)) {
    return false;
  }
  const text = normalizeChineseText(block.rawText);
  if (text.length < 20) {
    return false;
  }
  return /^(?:[①②③④⑤⑥⑦⑧⑨⑩\d]+[.、．。)]?|[一二三四五六七八九十]+[.、．。)]?)/.test(text) && /[。！？；，]/.test(text);
}

function isChineseLongPracticeQuestion(block: { rawText: string }) {
  const text = normalizeChineseText(block.rawText);
  return text.length >= 45 && /(?:___|____|______|“|”|《|》|：|:)/.test(text);
}

function normalizeChineseQuestionBlocks(parseResult: DocumentParseResult, subject: GenerateRequest["subject"]) {
  if (subject !== "chinese") {
    return parseResult;
  }

  return {
    ...parseResult,
    blocks: parseResult.blocks.map((block) => {
      if (isChineseLongNumberedBodyTitle(block) || (block.blockKind === "title" && isChineseLongPracticeQuestion(block))) {
        return {
          ...block,
          blockKind: "paragraph" as const,
          headingLevel: 0,
          headingStrength: "none" as const,
          semanticRole: "bodyText" as const,
          titleKind: undefined,
          topicStart: false,
          taskLevel: 0
        };
      }
      return block;
    })
  };
}

export const __pipelineTestUtils = {
  normalizeFormulaTypesForSubject,
  normalizePhysicsQuestionBlocks,
  normalizeChineseQuestionBlocks
};

function buildTeacherNotesArtifact(parseResult: Awaited<ReturnType<typeof parseDocument>>, plan: Awaited<ReturnType<typeof buildLayoutPlan>>["plan"]) {
  return {
    totalTeacherNoteBlocks: parseResult.blocks.filter((block) => block.visibility === "teacherNote").length,
    slides: plan.slides.map((slide) => ({
      slideId: slide.slideId,
      order: slide.order,
      title: slide.title,
      teacherNotes: slide.teacherNoteIds
        .map((id) => parseResult.blocks.find((block) => block.id === id))
        .filter((block): block is NonNullable<typeof block> => Boolean(block))
        .map((block) => ({
          blockId: block.id,
          rawText: block.rawText,
          sectionTitle: block.sectionTitle,
          sourcePage: block.sourcePage
        }))
    }))
  };
}

export async function runGeneration(requestInput: GenerateRequest): Promise<GenerateResponse> {
  ensureLocalEnvLoaded();
  const request = generateRequestSchema.parse(requestInput);
  const taskId = createTaskId();
  const taskDir = getTaskDir(taskId);
  const logger = new TaskLogger();

  try {
    await ensureDir(taskDir);
    const flushLogs = async () => {
      if (request.subject === "english") {
        await saveLogs(taskId, logger.toJSON());
      }
    };
    logger.info("request", "Received generation request", {
      fileId: request.fileId,
      layoutModel: request.layoutModel,
      subject: request.subject
    });
    await flushLogs();

    const uploaded = await loadUploadedFile(request.fileId);
    const fileName = request.fileId.replace(/^\d+_/, "");
    logger.info("upload", "Loaded uploaded document", { fileName });
    await flushLogs();

    const parsedDocument = await parseDocument({
      filePath: uploaded.targetPath,
      fileName,
      taskDir
    });
    const parseResult = normalizeChineseQuestionBlocks(
      normalizePhysicsQuestionBlocks(normalizeFormulaTypesForSubject(parsedDocument, request.subject), request.subject),
      request.subject
    );
    logger.info("parse", "Document parsed", {
      sourceType: parseResult.sourceType,
      pageCount: parseResult.pages.length,
      blockCount: parseResult.blocks.length,
      assetCount: parseResult.assets.length
    });
    await flushLogs();

    const { plan, layoutValidation, fidelityReport } = await buildLayoutPlan({
      parseResult,
      request,
      logger,
      flushLogs
    });
    logger.info("layout", "Layout plan built", {
      slideCount: plan.slides.length,
      valid: layoutValidation.valid,
      warnings: layoutValidation.warnings.length,
      errors: layoutValidation.errors.length
    });
    await flushLogs();

    if (!layoutValidation.valid) {
      throw new AppError(errorCodes.layoutFailed, "Layout validation failed.", 500, layoutValidation);
    }

    const pptxPath = path.join(taskDir, "result.pptx");
    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: plan,
      outputPath: pptxPath
    });
    logger.info("ppt", "PPT exported", { pptxPath });
    await flushLogs();

    await saveJsonArtifact(taskId, "parse-result.json", parseResult);
    await saveJsonArtifact(taskId, "layout-plan.json", plan);
    await saveJsonArtifact(taskId, "fidelity-report.json", fidelityReport);
    await saveJsonArtifact(taskId, "teacher-notes.json", buildTeacherNotesArtifact(parseResult, plan));
    await saveLogs(taskId, logger.toJSON());

    return {
      taskId,
      artifactUrls: {
        pptx: `/api/tasks/${taskId}/artifacts/result.pptx`,
        logs: `/api/tasks/${taskId}/artifacts/logs.ndjson`,
        parseResult: `/api/tasks/${taskId}/artifacts/parse-result.json`,
        layoutPlan: `/api/tasks/${taskId}/artifacts/layout-plan.json`,
        fidelityReport: `/api/tasks/${taskId}/artifacts/fidelity-report.json`,
        teacherNotes: `/api/tasks/${taskId}/artifacts/teacher-notes.json`
      },
      logs: logger.toJSON(),
      pagination: {
        source: plan.paginationSource,
        aiAccepted: plan.aiPaginationAccepted,
        ...(plan.aiPaginationFallbackReason ? { fallbackReason: plan.aiPaginationFallbackReason } : {})
      },
      fidelityReport,
      layoutValidation
    };
  } catch (error) {
    logger.error("request", "Generation failed", {
      error: error instanceof Error ? error.message : String(error)
    });
    await ensureDir(taskDir);
    await saveLogs(taskId, logger.toJSON());
    throw error;
  }
}
