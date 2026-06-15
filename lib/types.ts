import { z } from "zod";

export const sourceTypeSchema = z.enum(["docx", "pdf", "html", "text"]);
export const editableLevelSchema = z.enum(["text", "table", "bitmap"]);
export const blockVisibilitySchema = z.enum(["student", "teacherNote", "ignore"]);
export const groupHintSchema = z.enum([
  "objective",
  "guide",
  "think",
  "discuss",
  "present",
  "evaluate",
  "check",
  "summary",
  "assessment",
  "visual",
  "teacherNote",
  "general"
]);
export const blockKindSchema = z.enum([
  "title",
  "paragraph",
  "list",
  "table",
  "image",
  "bitmapRegion",
  "pageSnapshot"
]);
export const semanticRoleSchema = z.enum([
  "stageTitle",
  "moduleTitle",
  "topicTitle",
  "taskTitle",
  "promptTitle",
  "summaryTitle",
  "bodyText",
  "list",
  "table",
  "visual",
  "teacherNote",
  "ignore",
  "general"
]);
export const visualWeightSchema = z.enum(["none", "light", "medium", "heavy"]);
export const titleKindSchema = z.enum(["structural", "cue"]);
export const templateIdSchema = z.enum([
  "titleThenBody",
  "titleThenTable",
  "titleThenVisual",
  "stackedReadingOrder",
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
]);

export const designProfileSchema = z.enum(["faithful", "classroom"]);
export const englishLessonTypeSchema = z.enum(["vocabulary", "extensive_reading", "intensive_reading"]);
export const aiProviderSchema = z.enum(["qwen", "gpt", "gemini", "volcengine", "kimi"]);
export const subjectSchema = z.enum([
  "chinese",
  "math",
  "english",
  "physics",
  "chemistry",
  "biology",
  "politics",
  "history",
  "geography"
]);

export const frameSchema = z.object({
  x: z.number().min(0).max(1),
  y: z.number().min(0).max(1),
  w: z.number().positive().max(1),
  h: z.number().positive().max(1)
});

export const documentAssetSchema = z.object({
  id: z.string(),
  kind: z.enum(["image", "bitmap"]),
  sourcePage: z.number().int().positive(),
  absolutePath: z.string().optional(),
  dataUri: z.string().optional(),
  mimeType: z.string().default("application/octet-stream"),
  width: z.number().positive().optional(),
  height: z.number().positive().optional(),
  title: z.string().default("")
});

export const tableContentSchema = z.object({
  headers: z.array(z.string()).default([]),
  rows: z.array(z.array(z.string())).default([])
});

export const formulaContentSchema = z.object({
  sourceFormat: z.enum(["omml"]),
  ommlXml: z.string(),
  textFallback: z.string().default(""),
  displayMode: z.enum(["inline", "block"]).default("block"),
  formulaType: z.enum(["math", "chemistry"]).default("math")
});

export const inlineFormulaSegmentSchema = z.object({
  kind: z.literal("formula"),
  text: z.string().default(""),
  formula: formulaContentSchema
});

export const inlineImageSegmentSchema = z.object({
  kind: z.literal("image"),
  text: z.string().default(""),
  assetId: z.string(),
  width: z.number().positive().optional(),
  height: z.number().positive().optional()
});

export const inlineTextSegmentSchema = z.object({
  kind: z.literal("text"),
  text: z.string().default(""),
  underline: z.boolean().optional(),
  blankLine: z.boolean().optional()
});

export const inlineSegmentSchema = z.union([inlineTextSegmentSchema, inlineFormulaSegmentSchema, inlineImageSegmentSchema]);

export const sourceBlockSchema = z.object({
  id: z.string(),
  sourcePage: z.number().int().positive(),
  order: z.number().int().positive(),
  blockKind: blockKindSchema,
  editableLevel: editableLevelSchema,
  canSplit: z.boolean().default(true),
  rawText: z.string().default(""),
  rawHtml: z.string().optional(),
  titleLevel: z.number().int().positive().optional(),
  headingStrength: z.enum(["none", "soft", "strong"]).default("none"),
  headingLevel: z.number().int().min(0).max(3).default(0),
  pageBreakPolicy: z.enum(["hard", "soft", "auto"]).default("auto"),
  sectionBoundary: z.boolean().default(false),
  semanticRole: semanticRoleSchema.default("general"),
  topicStart: z.boolean().default(false),
  taskLevel: z.number().int().min(0).max(3).default(0),
  visualWeight: visualWeightSchema.default("none"),
  titleKind: titleKindSchema.optional(),
  parentHeadingId: z.string().optional(),
  clusterId: z.string().optional(),
  visibility: blockVisibilitySchema.default("student"),
  groupHint: groupHintSchema.default("general"),
  sectionTitle: z.string().optional(),
  parentSectionId: z.string().optional(),
  assetId: z.string().optional(),
  table: tableContentSchema.optional(),
  formula: formulaContentSchema.optional(),
  inlineSegments: z.array(inlineSegmentSchema).optional()
});

export const parsedPageSchema = z.object({
  pageNumber: z.number().int().positive(),
  title: z.string().default(""),
  blockIds: z.array(z.string()).default([])
});

export const documentParseResultSchema = z.object({
  sourceType: sourceTypeSchema,
  fileName: z.string(),
  title: z.string().default("Untitled document"),
  pages: z.array(parsedPageSchema).default([]),
  blocks: z.array(sourceBlockSchema).default([]),
  assets: z.array(documentAssetSchema).default([]),
  warnings: z.array(z.string()).default([])
});

export const generationLogEntrySchema = z.object({
  id: z.string(),
  ts: z.string(),
  level: z.enum(["info", "warn", "error"]),
  stage: z.string(),
  message: z.string(),
  data: z.unknown().optional()
});

export const generateRequestSchema = z.object({
  fileId: z.string().min(1),
  subject: subjectSchema.default("chemistry"),
  englishLessonType: englishLessonTypeSchema.optional(),
  layoutModel: z.string().default("qwen-plus"),
  layoutMode: z.enum(["layout_only"]).default("layout_only"),
  designProfile: designProfileSchema.default("classroom"),
  preserveMode: z.enum(["strict"]).default("strict"),
  preserveReadingOrder: z.boolean().default(true),
  enforceGlobalBodyFont: z.boolean().default(true),
  bodyFontPt: z.number().min(10).max(24).default(12),
  mergePreference: z.enum(["balanced_visual_scaling"]).default("balanced_visual_scaling"),
  outputEditability: z.enum(["text_and_simple_table"]).default("text_and_simple_table"),
  providerCredentials: z
    .object({
      provider: aiProviderSchema.optional(),
      baseUrl: z.string().trim().url().optional(),
      apiKey: z.string().trim().min(1).optional(),
      dashscopeApiKey: z.string().trim().min(1).optional(),
      kimiApiKey: z.string().trim().min(1).optional(),
      openaiApiKey: z.string().trim().min(1).optional(),
      volcengineApiKey: z.string().trim().min(1).optional()
    })
    .optional()
});

export const placementSchema = z.object({
  blockId: z.string(),
  regionId: z.string(),
  renderAsBody: z.boolean().optional(),
  frame: frameSchema
});

export const aiPlannedSlideSchema = z.object({
  slideId: z.string().default(""),
  titleBlockId: z.string().optional(),
  blockIds: z.array(z.string()).default([]),
  chunkIds: z.array(z.string()).optional(),
  teacherNoteIds: z.array(z.string()).default([]),
  templateId: templateIdSchema.optional(),
  reason: z.string().default("")
});

export const aiPagePlanSchema = z.object({
  slides: z.array(aiPlannedSlideSchema).default([]),
  warnings: z.array(z.string()).default([])
});

export const aiChunkPlannedSlideSchema = z.object({
  slideId: z.string().default(""),
  titleBlockId: z.string().optional(),
  chunkIds: z.array(z.string()).default([]),
  teacherNoteIds: z.array(z.string()).default([]),
  templateId: templateIdSchema.optional(),
  reason: z.string().default("")
}).strict();

export const aiChunkPagePlanSchema = z.object({
  slides: z.array(aiChunkPlannedSlideSchema).default([]),
  warnings: z.array(z.string()).default([])
}).strict();

export const layoutSlideSchema = z.object({
  slideId: z.string(),
  order: z.number().int().positive(),
  sourcePage: z.number().int().positive(),
  title: z.string().default(""),
  templateId: templateIdSchema,
  designProfile: designProfileSchema.default("classroom"),
  placements: z.array(placementSchema).default([]),
  sourceSequence: z.array(z.string()).default([]),
  placementSequence: z.array(z.string()).default([]),
  preserveReadingOrderApplied: z.boolean().default(true),
  mergeAttempted: z.boolean().default(false),
  mergeSucceeded: z.boolean().default(false),
  splitReason: z.string().optional(),
  mergeReason: z.string().optional(),
  semanticRoles: z.array(semanticRoleSchema).default([]),
  bodyFontPt: z.number().min(10).max(24).default(12),
  visualScale: z.number().positive().default(1),
  fontConsistencyPreserved: z.boolean().default(true),
  teacherNoteIds: z.array(z.string()).default([]),
  warnings: z.array(z.string()).default([]),
  overflowHandled: z.boolean().default(false),
  fallbackUsed: z.boolean().default(false)
});

export const layoutPlanSchema = z.object({
  slides: z.array(layoutSlideSchema).default([]),
  subject: subjectSchema.default("chemistry"),
  englishLessonType: englishLessonTypeSchema.optional(),
  designProfile: designProfileSchema.default("classroom"),
  paginationSource: z.enum(["ai", "deterministic"]).default("deterministic"),
  aiPaginationAccepted: z.boolean().default(false),
  aiPaginationFallbackReason: z.string().optional(),
  typography: z.object({
    bodyFontPt: z.number().min(10).max(24).default(12),
    titleFontPt: z.number().min(14).max(32).default(22),
    tableFontPt: z.number().min(10).max(18).default(12),
    captionFontPt: z.number().min(9).max(16).default(11)
  }),
  mergeStats: z.object({
    attempted: z.number().int().min(0).default(0),
    succeeded: z.number().int().min(0).default(0),
    splitDueToFontFloor: z.number().int().min(0).default(0),
    splitDueToVisualMinSize: z.number().int().min(0).default(0),
    splitDueToTrueOverflow: z.number().int().min(0).default(0)
  }),
  warnings: z.array(z.string()).default([]),
  overflowHandled: z.boolean().default(false),
  fallbackUsed: z.boolean().default(false)
});

export const fidelitySlideReportSchema = z.object({
  slideId: z.string(),
  editableTextBlockIds: z.array(z.string()).default([]),
  editableTableBlockIds: z.array(z.string()).default([]),
  bitmapBlockIds: z.array(z.string()).default([]),
  teacherNoteBlockIds: z.array(z.string()).default([]),
  missingBlockIds: z.array(z.string()).default([]),
  duplicateBlockIds: z.array(z.string()).default([]),
  splitReason: z.string().optional(),
  mergeReason: z.string().optional(),
  semanticRoles: z.array(semanticRoleSchema).default([])
});

export const fidelityReportSchema = z.object({
  totalBlocks: z.number().int().min(0).default(0),
  totalStudentBlocks: z.number().int().min(0).default(0),
  totalTeacherNoteBlocks: z.number().int().min(0).default(0),
  readingOrderPreserved: z.boolean().default(true),
  fontConsistencyPreserved: z.boolean().default(true),
  orderViolations: z
    .array(
      z.object({
        slideId: z.string(),
        expected: z.array(z.string()).default([]),
        actual: z.array(z.string()).default([])
      })
    )
    .default([]),
  mergeStats: z.object({
    attempted: z.number().int().min(0).default(0),
    succeeded: z.number().int().min(0).default(0),
    splitDueToFontFloor: z.number().int().min(0).default(0),
    splitDueToVisualMinSize: z.number().int().min(0).default(0),
    splitDueToTrueOverflow: z.number().int().min(0).default(0)
  }),
  placedBlockIds: z.array(z.string()).default([]),
  studentPlacedBlockIds: z.array(z.string()).default([]),
  teacherNoteBlockIds: z.array(z.string()).default([]),
  ignoredBlockIds: z.array(z.string()).default([]),
  missingBlockIds: z.array(z.string()).default([]),
  duplicateBlockIds: z.array(z.string()).default([]),
  slides: z.array(fidelitySlideReportSchema).default([])
});

export const layoutValidationSchema = z.object({
  valid: z.boolean().default(false),
  warnings: z.array(z.string()).default([]),
  orderViolations: z.array(z.string()).default([]),
  fontConsistencyViolations: z.array(z.string()).default([]),
  paginationReasons: z.array(z.string()).default([]),
  errors: z.array(z.string()).default([])
});

export const generateResponseSchema = z.object({
  taskId: z.string(),
  artifactUrls: z.object({
    pptx: z.string(),
    logs: z.string(),
    parseResult: z.string(),
    layoutPlan: z.string(),
    fidelityReport: z.string(),
    teacherNotes: z.string()
  }),
  logs: z.array(generationLogEntrySchema).default([]),
  pagination: z.object({
    source: z.enum(["ai", "deterministic"]),
    aiAccepted: z.boolean().default(false),
    fallbackReason: z.string().optional()
  }),
  fidelityReport: fidelityReportSchema,
  layoutValidation: layoutValidationSchema
});

export const uploadDocumentResponseSchema = z.object({
  fileId: z.string(),
  fileName: z.string(),
  sourceType: sourceTypeSchema
});

export type SourceType = z.infer<typeof sourceTypeSchema>;
export type EditableLevel = z.infer<typeof editableLevelSchema>;
export type BlockVisibility = z.infer<typeof blockVisibilitySchema>;
export type GroupHint = z.infer<typeof groupHintSchema>;
export type BlockKind = z.infer<typeof blockKindSchema>;
export type SemanticRole = z.infer<typeof semanticRoleSchema>;
export type VisualWeight = z.infer<typeof visualWeightSchema>;
export type TemplateId = z.infer<typeof templateIdSchema>;
export type DesignProfile = z.infer<typeof designProfileSchema>;
export type Subject = z.infer<typeof subjectSchema>;
export type Frame = z.infer<typeof frameSchema>;
export type DocumentAsset = z.infer<typeof documentAssetSchema>;
export type SourceBlock = z.infer<typeof sourceBlockSchema>;
export type ParsedPage = z.infer<typeof parsedPageSchema>;
export type DocumentParseResult = z.infer<typeof documentParseResultSchema>;
export type GenerationLogEntry = z.infer<typeof generationLogEntrySchema>;
export type GenerateRequest = z.infer<typeof generateRequestSchema>;
export type EnglishLessonType = z.infer<typeof englishLessonTypeSchema>;
export type Placement = z.infer<typeof placementSchema>;
export type AiPlannedSlide = z.infer<typeof aiPlannedSlideSchema>;
export type AiPagePlan = z.infer<typeof aiPagePlanSchema>;
export type LayoutSlide = z.infer<typeof layoutSlideSchema>;
export type LayoutPlan = z.infer<typeof layoutPlanSchema>;
export type FidelityReport = z.infer<typeof fidelityReportSchema>;
export type LayoutValidation = z.infer<typeof layoutValidationSchema>;
export type GenerateResponse = z.infer<typeof generateResponseSchema>;
export type UploadDocumentResponse = z.infer<typeof uploadDocumentResponseSchema>;
