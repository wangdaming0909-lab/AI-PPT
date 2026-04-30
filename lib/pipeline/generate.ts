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

export const __pipelineTestUtils = {
  normalizeFormulaTypesForSubject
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
    logger.info("request", "Received generation request", {
      fileId: request.fileId,
      layoutModel: request.layoutModel,
      subject: request.subject
    });

    const uploaded = await loadUploadedFile(request.fileId);
    const fileName = request.fileId.replace(/^\d+_/, "");
    logger.info("upload", "Loaded uploaded document", { fileName });

    const parsedDocument = await parseDocument({
      filePath: uploaded.targetPath,
      fileName,
      taskDir
    });
    const parseResult = normalizeFormulaTypesForSubject(parsedDocument, request.subject);
    logger.info("parse", "Document parsed", {
      sourceType: parseResult.sourceType,
      pageCount: parseResult.pages.length,
      blockCount: parseResult.blocks.length,
      assetCount: parseResult.assets.length
    });

    const { plan, layoutValidation, fidelityReport } = await buildLayoutPlan({
      parseResult,
      request,
      logger
    });
    logger.info("layout", "Layout plan built", {
      slideCount: plan.slides.length,
      valid: layoutValidation.valid,
      warnings: layoutValidation.warnings.length,
      errors: layoutValidation.errors.length
    });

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
