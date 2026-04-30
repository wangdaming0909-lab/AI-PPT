import { buildDocumentOutlineProfileWithModel, buildSemanticChunks, chooseTemplateWithModel, planSlidesWithModel } from "../ai/client";
import { DocumentOutlineProfile, applyDocumentOutlineProfile, outlineItemForBlock } from "../document/outline";
import { TaskLogger } from "../logger";
import {
  AiPagePlan,
  AiPlannedSlide,
  DesignProfile,
  DocumentParseResult,
  FidelityReport,
  GenerateRequest,
  LayoutPlan,
  LayoutSlide,
  LayoutValidation,
  Placement,
  SourceBlock,
  TemplateId
} from "../types";
import { clamp, createId } from "../utils";

type TypographyProfile = {
  bodyFontPt: number;
  titleFontPt: number;
  tableFontPt: number;
  captionFontPt: number;
};

type MergeStats = {
  attempted: number;
  succeeded: number;
  splitDueToFontFloor: number;
  splitDueToVisualMinSize: number;
  splitDueToTrueOverflow: number;
};

type PaginationReason = "merged_after_visual_scaling" | "merged_after_spacing_compaction" | "split_due_to_font_floor" | "split_due_to_visual_min_size" | "split_due_to_true_overflow";

type ResolvedSlideLayout = {
  templateId: TemplateId;
  placements: Placement[];
  mergeSucceeded: boolean;
  splitReason?: PaginationReason;
  bodyFontPt: number;
  visualScale: number;
};

type PaginationProfile = "default" | "math";

const TITLE_MAX_LINES = 2;
const BODY_LINE_HEIGHT_FACTOR = 1.35;
const TABLE_LINE_HEIGHT_FACTOR = 1.15;
const BODY_MARGIN = 0.025;
const TITLE_MARGIN = 0.02;
const VISUAL_MIN_HEIGHT = 0.24;
const VISUAL_TARGET_HEIGHT = 0.34;
const TABLE_MIN_HEIGHT = 0.20;
const TABLE_TARGET_HEIGHT = 0.28;
const STACK_Y_START = 0.07;
const STACK_Y_END = 0.93;
const STACK_X = 0.07;
const STACK_W = 0.86;
const TOP_BAND_Y = 0.10;
const TITLE_AREA_H = 0.13;
const CONTENT_TOP = 0.24;
const CONTENT_BOTTOM = 0.90;
const CONTENT_H = CONTENT_BOTTOM - CONTENT_TOP;
const LEFT_COL_X = 0.07;
const LEFT_COL_W = 0.42;
const RIGHT_COL_X = 0.54;
const RIGHT_COL_W = 0.39;
const CARD_GAP = 0.02;
const PAGE_FIT_TARGET_TOP = 0.07;
const PAGE_FIT_TARGET_BOTTOM = 0.91;
const PAGE_FIT_MAX_VISUAL_SHRINK = 0.82;
const PAGE_FIT_MIN_TEXT_HEIGHT = 0.045;
const PAGE_FIT_MIN_TITLE_HEIGHT = 0.068;
const PAGE_FIT_MIN_GAP = 0.006;

function buildTypographyProfile(request: GenerateRequest): TypographyProfile {
  const isClassroom = request.designProfile === "classroom";
  const bodyFontPt = request.enforceGlobalBodyFont ? (isClassroom ? Math.max(request.bodyFontPt, 18) : request.bodyFontPt) : isClassroom ? 18 : 12;
  return {
    bodyFontPt,
    titleFontPt: isClassroom ? Math.max(bodyFontPt + 12, 30) : Math.max(bodyFontPt + 10, 22),
    tableFontPt: isClassroom ? Math.max(bodyFontPt - 3, 15) : bodyFontPt,
    captionFontPt: isClassroom ? Math.max(bodyFontPt - 3, 12) : Math.max(bodyFontPt - 1, 11)
  };
}

function createMergeStats(): MergeStats {
  return {
    attempted: 0,
    succeeded: 0,
    splitDueToFontFloor: 0,
    splitDueToVisualMinSize: 0,
    splitDueToTrueOverflow: 0
  };
}

function sourceSequence(blocks: SourceBlock[]) {
  return [...blocks].sort((left, right) => left.order - right.order).map((block) => block.id);
}

function blocksByIds(parseResult: DocumentParseResult, blockIds: string[]) {
  return blockIds
    .map((id) => parseResult.blocks.find((block) => block.id === id))
    .filter((item): item is SourceBlock => Boolean(item))
    .sort((left, right) => left.order - right.order);
}

function blocksForPage(parseResult: DocumentParseResult, pageNumber: number) {
  const page = parseResult.pages.find((item) => item.pageNumber === pageNumber);
  if (!page) {
    return [];
  }
  return page.blockIds
    .map((id) => parseResult.blocks.find((block) => block.id === id))
    .filter((item): item is SourceBlock => Boolean(item));
}

function studentBlocks(blocks: SourceBlock[]) {
  return blocks.filter((block) => block.visibility === "student");
}

function teacherNoteBlocks(blocks: SourceBlock[]) {
  return blocks.filter((block) => block.visibility === "teacherNote");
}

function countTextLines(block: SourceBlock, fontPt: number, width: number, isTitle = false) {
  const text = String(block.rawText ?? "").trim();
  if (!text) {
    return 1;
  }
  const charsPerLineBase = isTitle ? 22 : 28;
  const widthFactor = Math.max(0.5, width / STACK_W);
  const fontFactor = Math.max(0.8, fontPt / 12);
  const inlineFormulaCount = block.inlineSegments?.filter((segment) => segment.kind === "formula").length ?? 0;
  const formulaPenalty = inlineFormulaCount > 0 ? Math.max(0.55, 1 - inlineFormulaCount * 0.08) : 1;
  const charsPerLine = Math.max(6, Math.floor((charsPerLineBase * widthFactor * formulaPenalty) / fontFactor));
  const explicitLines = text.split(/\n+/).filter(Boolean);
  let estimated = explicitLines.reduce((sum, line) => sum + Math.max(1, Math.ceil(line.length / charsPerLine)), 0);
  if (inlineFormulaCount > 0) {
    estimated += Math.min(2, Math.ceil(inlineFormulaCount / 3));
  }
  return isTitle ? Math.min(TITLE_MAX_LINES, estimated) : estimated;
}

function estimateTextHeight(block: SourceBlock, typography: TypographyProfile, width: number) {
  const isTitle = block.blockKind === "title";
  const titleFontPt = block.headingLevel >= 2 ? Math.max(typography.bodyFontPt + 4, 16) : typography.titleFontPt;
  const fontPt = isTitle ? titleFontPt : typography.bodyFontPt;
  const lines = countTextLines(block, fontPt, width, isTitle);
  const lineHeightFactor = isTitle ? 1.15 : BODY_LINE_HEIGHT_FACTOR;
  const margin = isTitle ? TITLE_MARGIN : BODY_MARGIN;
  const usableHeight = (fontPt / 72) / 7.5;
  const inlineFormulaCount = block.inlineSegments?.filter((segment) => segment.kind === "formula").length ?? 0;
  const formulaBuffer = inlineFormulaCount > 0 ? Math.min(0.04, 0.012 + inlineFormulaCount * 0.006) : 0;
  const computed = lines * usableHeight * lineHeightFactor + margin * 2 + formulaBuffer;
  return clamp(computed, isTitle ? 0.078 : inlineFormulaCount > 0 ? 0.068 : 0.055, isTitle ? 0.135 : 0.24);
}

function estimateTableHeight(block: SourceBlock, typography: TypographyProfile) {
  const rowCount = (block.table?.headers.length ? 1 : 0) + (block.table?.rows.length ?? 0);
  const lineHeight = (typography.tableFontPt / 72) / 7.5;
  const computed = rowCount * lineHeight * TABLE_LINE_HEIGHT_FACTOR + 0.05;
  return clamp(computed, TABLE_MIN_HEIGHT, 0.5);
}

function estimateVisualHeight(block: SourceBlock) {
  return block.blockKind === "image" ? VISUAL_TARGET_HEIGHT : Math.max(VISUAL_TARGET_HEIGHT, 0.38);
}

function isVisualHeavy(block: SourceBlock) {
  return block.visualWeight === "heavy" || block.visualWeight === "medium" || block.editableLevel === "bitmap" || block.blockKind === "table";
}

function isObjectiveGroup(blocks: SourceBlock[]) {
  return blocks.some((block) => block.groupHint === "objective");
}

function isSummaryGroup(blocks: SourceBlock[]) {
  return blocks.some((block) => block.groupHint === "summary" || block.semanticRole === "summaryTitle");
}

function isPracticeLikeGroup(blocks: SourceBlock[]) {
  return blocks.some(
    (block) =>
      ["discuss", "present", "evaluate", "check", "assessment"].includes(block.groupHint) ||
      /写出|完成下面|设计实验|总结：|①|②|③|④|____|＿|填空/.test(block.rawText)
  );
}

function isQuestionLikeTitle(block?: SourceBlock) {
  if (!block || block.blockKind !== "title" || block.visibility !== "student") {
    return false;
  }
  const semantic = normalizeSemanticText(block.rawText);
  if (!semantic) {
    return false;
  }
  return (
    block.semanticRole === "topicTitle" ||
    block.semanticRole === "promptTitle" ||
    block.groupHint === "check" ||
    block.groupHint === "assessment" ||
    /^\d+[.??]/.test(semantic) ||
    /^[A-Za-z][.??]/.test(semantic) ||
    /^[??????????]/.test(semantic)
  );
}

function buildQuestionUnits(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const titleBlock = orderedBlocks.find((block) => block.blockKind === "title");
  const remaining = titleBlock ? orderedBlocks.filter((block) => block.id !== titleBlock.id) : orderedBlocks;
  const units: SourceBlock[][] = [];
  let current: SourceBlock[] = [];

  for (const block of remaining) {
    if (isQuestionLikeTitle(block)) {
      if (current.length > 0) {
        units.push(current);
      }
      current = [block];
      continue;
    }
    if (current.length === 0) {
      current = [block];
      continue;
    }
    current.push(block);
  }

  if (current.length > 0) {
    units.push(current);
  }

  return {
    titleBlock,
    units: units.filter((unit) => unit.length > 0)
  };
}

function isSplittablePracticeQuestionGroup(blocks: SourceBlock[]) {
  if (!isPracticeLikeGroup(blocks)) {
    return false;
  }
  const { units } = buildQuestionUnits(blocks);
  return units.length >= 3;
}

function isSectionCoverGroup(blocks: SourceBlock[]) {
  if (!blocks.length) {
    return false;
  }
  const nonTitleBlocks = blocks.filter((block) => block.blockKind !== "title");
  const first = blocks[0];
  return first?.blockKind === "title" && (first.semanticRole === "stageTitle" || nonTitleBlocks.length <= 1);
}

function normalizeSemanticText(text: string) {
  return String(text ?? "")
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'")
    .replace(/\s+/g, "")
    .trim();
}

function isLikelySentenceLikeTitleText(text: string) {
  const semantic = normalizeSemanticText(text);
  return /[。！？；]/.test(semantic) || /[，,]/.test(semantic) || semantic.length >= 24;
}

function isMathProfileSubject(subject?: GenerateRequest["subject"]) {
  return subject === "math";
}

function isOutlineLevel1Title(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  const outline = outlineItemForBlock(outlineProfile, block);
  return Boolean(outline && outline.isHeading && outline.outlineLevel === 1 && !outline.mustNotStartSlide);
}

function isOutlineKnowledgeHeading(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  const outline = outlineItemForBlock(outlineProfile, block);
  return Boolean(outline && outline.isHeading && outline.role === "knowledge");
}

function isOutlineProblemLike(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  const outline = outlineItemForBlock(outlineProfile, block);
  return Boolean(outline && (outline.role === "example" || outline.role === "option" || outline.mustNotStartSlide));
}

function isOutlineTinyOperationalNote(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  const outline = outlineItemForBlock(outlineProfile, block);
  return Boolean(outline && outline.role === "operational_note");
}

function isMathTeachingStageTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (isOutlineLevel1Title(block, outlineProfile)) {
    return true;
  }
  if (!block || block.visibility !== "student") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (text.length > 24) {
    return false;
  }
  return /^(一[、.．]?)?["'“”]?导["'“”]?|^二[、.．]?["'“”]?思["'“”]?|^三[、.．]?["'“”]?议["'“”]?|^四?[、.．]?["'“”]?展["'“”]?|^五[、.．]?["'“”]?评["'“”]?|^六[、.．]?["'“”]?检["'“”]?|^七[、.．]?板书设计|^板书设计/.test(text);
}

function isMathEvaluationStageTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  return Boolean(block && isMathTeachingStageTitle(block, outlineProfile) && /评|知识点|题型/.test(normalizeSemanticText(block.rawText)));
}

function isMathBoardTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  return Boolean(block && isMathTeachingStageTitle(block, outlineProfile) && /板书设计/.test(normalizeSemanticText(block.rawText)));
}

function isMathFormulaLikeBlock(block?: SourceBlock) {
  if (!block) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return Boolean(
    block.formula ||
      block.inlineSegments?.some((segment) => segment.kind === "formula") ||
      /[=⊥⟺θ∙·√∈<>]|cos|sin|tan|向量|坐标|模长|数量积|夹角|垂直|[xyabAB][₀-₉0-9]/i.test(text)
  );
}

function isMathFormulaHeading(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (isOutlineKnowledgeHeading(block, outlineProfile)) {
    return true;
  }
  if (!block) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /数量积.*坐标表示|模长.*坐标表示|向量夹角.*坐标表示|垂直.*坐标表示|知识点|题型[一二三四五六七八九十\d]/.test(text);
}

function isMathProblemLikeBlock(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (isOutlineProblemLike(block, outlineProfile)) {
    return true;
  }
  if (!block) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^(已知|完成P?\d|A[.．、-]|[A-D][.．、-]|目的[:：]|形式[:：]|后\d?分钟[:：]|前\d?分钟[:：])/.test(text) || /[(（]\s*[A-D]\s*[)）.]/.test(text);
}

function isMathTinyOperationalNote(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (isOutlineTinyOperationalNote(block, outlineProfile)) {
    return true;
  }
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return text.length <= 24 && /红笔标记|有疑问|形式[:：]|目的[:：]|后\d?分钟[:：]|前\d?分钟[:：]|背记[:：]?/.test(text);
}

function isMathTransitionOnlyGroup(blocks: SourceBlock[]) {
  return blocks.length > 0 && blocks.every((block) => isMathTinyOperationalNote(block) || (block.blockKind === "title" && normalizeSemanticText(block.rawText).length <= 8));
}

function hasExplicitWeakTitleMarker(text: string) {
  const semantic = normalizeSemanticText(text);
  return (
    /[:：]$/.test(semantic) ||
    /^[（(]\d+[)）]/.test(semantic) ||
    /^\d+[.．、][^0-9]/.test(semantic) ||
    /^[a-zA-Z][.．、]/.test(semantic) ||
    /^[①②③④⑤⑥⑦⑧⑨⑩]/.test(semantic)
  );
}

function isWeakKeepWithNextTitle(block?: SourceBlock) {
  if (!block || block.blockKind !== "title" || block.visibility !== "student") {
    return false;
  }
  if (isStrongBoundary(block) || isStandaloneModuleTitle(block) || isTopicStartTitle(block)) {
    return false;
  }

  const semantic = normalizeSemanticText(block.rawText);
  if (!semantic || semantic.length > 20 || isLikelySentenceLikeTitleText(block.rawText)) {
    return false;
  }

  if (block.titleKind === "cue") {
    return true;
  }
  if (block.semanticRole !== "promptTitle") {
    return false;
  }

  return block.headingLevel >= 3 || hasExplicitWeakTitleMarker(block.rawText) || semantic.length <= 10;
}

function isShortPromptLikeTitle(block?: SourceBlock) {
  return isWeakKeepWithNextTitle(block);
}

function isShortChineseStudyText(block?: SourceBlock) {
  if (!block || block.blockKind === "title" || block.editableLevel !== "text") {
    return false;
  }
  const text = String(block.rawText ?? "").trim();
  if (!text || text.length > 28) {
    return false;
  }
  if (/\n/.test(text)) {
    return false;
  }
  return /[\u4e00-\u9fff]/.test(text);
}

function isCompactChineseStudyGroup(blocks: SourceBlock[]) {
  const textBlocks = blocks.filter((block) => block.editableLevel === "text" && block.blockKind !== "title");
  if (textBlocks.length < 3 || blocks.some((block) => isVisualHeavy(block) || block.blockKind === "table")) {
    return false;
  }
  const shortCount = textBlocks.filter((block) => isShortChineseStudyText(block)).length;
  const ratio = shortCount / textBlocks.length;
  const joined = blocks.map((block) => block.rawText).join(" ");
  return (
    ratio >= 0.6 &&
    /(字音|字形|词义|文常|积累|注音|解释|辨析|赏析|品析|术语|作者|作品|常识|识记)/.test(joined)
  );
}

function candidateTemplates(blocks: SourceBlock[], designProfile: DesignProfile = "classroom"): TemplateId[] {
  if (designProfile === "faithful") {
    const hasTable = blocks.some((block) => block.blockKind === "table");
    const hasVisual = blocks.some((block) => block.editableLevel === "bitmap");
    if (hasTable) {
      return ["titleThenTableCompact", "stackedReadingOrderCompact", "titleThenBodyCompact"];
    }
    if (hasVisual) {
      return ["titleThenVisualCompact", "stackedReadingOrderCompact", "titleThenBodyCompact"];
    }
    return ["titleThenBodyCompact", "stackedReadingOrderCompact"];
  }

  const hasTable = blocks.some((block) => block.blockKind === "table");
  const hasVisual = blocks.some((block) => block.editableLevel === "bitmap");
  const visualOnly = blocks.length > 0 && blocks.every((block) => isVisualHeavy(block));
  if (visualOnly) {
    return ["visualOnlyPage", "twoColumnVisualFocus"];
  }
  if (isObjectiveGroup(blocks)) {
    return ["objectiveCards", hasVisual ? "twoColumnVisualFocus" : "titleThenBodyCompact"];
  }
  if (isSummaryGroup(blocks)) {
    return [hasVisual ? "twoColumnVisualFocus" : "summaryBoard", "summaryBoard", "titleThenBodyCompact"];
  }
  if (isCompactChineseStudyGroup(blocks)) {
    return ["twoColumnVisualFocus", "titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  if (hasTable) {
    return ["tableFocus", "titleThenTableCompact", "practiceBoard"];
  }
  if (hasVisual) {
    return [isPracticeLikeGroup(blocks) ? "practiceBoard" : "twoColumnVisualFocus", "twoColumnVisualFocus", "titleThenVisualCompact"];
  }
  if (isPracticeLikeGroup(blocks)) {
    return ["practiceBoard", "titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  if (isSectionCoverGroup(blocks)) {
    return ["sectionCover", "titleThenBodyCompact"];
  }
  return ["titleThenBodyCompact", "objectiveCards", "stackedReadingOrderCompact"];
}

function deterministicTemplate(blocks: SourceBlock[], designProfile: DesignProfile = "classroom"): TemplateId {
  return candidateTemplates(blocks, designProfile)[0] ?? "stackedReadingOrderCompact";
}

function normalizeTemplateId(templateId?: TemplateId | null): TemplateId {
  if (templateId === "visualOnlyPage") return "visualOnlyPage";
  if (templateId === "titleThenTable") return "titleThenTableCompact";
  if (templateId === "titleThenVisual") return "titleThenVisualCompact";
  if (templateId === "titleThenBody") return "titleThenBodyCompact";
  if (templateId === "stackedReadingOrder") return "stackedReadingOrderCompact";
  return templateId ?? "stackedReadingOrderCompact";
}

function buildCompactPlacements(blocks: SourceBlock[], heights: number[], gap: number): Placement[] {
  let y = STACK_Y_START;
  return blocks.map((block, index) => {
    const placement: Placement = {
      blockId: block.id,
      regionId: `stack_${index + 1}`,
      frame: { x: STACK_X, y, w: STACK_W, h: heights[index] }
    };
    y += heights[index] + gap;
    return placement;
  });
}

function sanitizePlacements(placements: Placement[]) {
  return placements.map((placement) => {
    const x = clamp(placement.frame.x, 0, 0.96);
    const y = clamp(placement.frame.y, 0, 0.96);
    const maxW = Math.max(0.04, 1 - x);
    const maxH = Math.max(0.04, 1 - y);
    const w = clamp(placement.frame.w, 0.04, maxW);
    const h = clamp(placement.frame.h, 0.04, maxH);
    return {
      ...placement,
      frame: { x, y, w, h }
    };
  });
}

function visualFloorForBlock(block: SourceBlock) {
  if (block.blockKind === "table") {
    return TABLE_MIN_HEIGHT;
  }
  if (block.editableLevel === "bitmap" || block.blockKind === "image") {
    return VISUAL_MIN_HEIGHT;
  }
  return block.blockKind === "title" ? PAGE_FIT_MIN_TITLE_HEIGHT : PAGE_FIT_MIN_TEXT_HEIGHT;
}

function placementsBottom(placements: Placement[]) {
  return placements.reduce((max, placement) => Math.max(max, placement.frame.y + placement.frame.h), 0);
}

function placementsTop(placements: Placement[]) {
  return placements.reduce((min, placement) => Math.min(min, placement.frame.y), 1);
}

function translatePlacementsY(placements: Placement[], deltaY: number) {
  return placements.map((placement) => ({
    ...placement,
    frame: {
      ...placement.frame,
      y: placement.frame.y + deltaY
    }
  }));
}

function clonePlacements(placements: Placement[]) {
  return placements.map((placement) => ({
    ...placement,
    frame: { ...placement.frame }
  }));
}

function orderPlacementsByY(placements: Placement[]) {
  return [...placements].sort((left, right) => left.frame.y - right.frame.y);
}

function placementsFitPageWindow(placements: Placement[]) {
  if (!placements.length) {
    return true;
  }
  return placementsTop(placements) <= PAGE_FIT_TARGET_TOP + 0.001 && placementsBottom(placements) <= PAGE_FIT_TARGET_BOTTOM + 0.001;
}

function reflowPlacementStack(placements: Placement[], topY: number, gap: number) {
  const orderedPlacements = orderPlacementsByY(placements);
  let cursor = topY;
  return orderedPlacements.map((placement) => {
    const nextPlacement = {
      ...placement,
      frame: {
        ...placement.frame,
        y: cursor
      }
    };
    cursor += placement.frame.h + gap;
    return nextPlacement;
  });
}

function shrinkPriorityForBlock(block: SourceBlock) {
  if (block.blockKind === "title") {
    return block.headingLevel <= 1 ? 0.3 : 0.45;
  }
  if (block.blockKind === "table") {
    return 1.3;
  }
  if (block.editableLevel === "bitmap" || block.blockKind === "image") {
    return 1.45;
  }
  if (block.blockKind === "list") {
    return 1.05;
  }
  return 1.1;
}

function distributeShrinkAmounts(capacities: Array<{ index: number; capacity: number; weight: number }>, totalShrink: number) {
  const shrinkMap = new Map<number, number>();
  let remaining = totalShrink;
  let active = capacities.filter((item) => item.capacity > 0.0001 && item.weight > 0);

  while (remaining > 0.0001 && active.length > 0) {
    const totalWeight = active.reduce((sum, item) => sum + item.weight, 0);
    if (totalWeight <= 0) {
      break;
    }

    const nextActive: typeof active = [];
    for (const item of active) {
      const currentShrink = shrinkMap.get(item.index) ?? 0;
      const remainingCapacity = Math.max(0, item.capacity - currentShrink);
      if (remainingCapacity <= 0.0001) {
        continue;
      }

      const proposed = (remaining * item.weight) / totalWeight;
      const applied = Math.min(remainingCapacity, proposed);
      if (applied > 0) {
        shrinkMap.set(item.index, currentShrink + applied);
        remaining -= applied;
      }

      const leftoverCapacity = remainingCapacity - applied;
      if (leftoverCapacity > 0.0001) {
        nextActive.push(item);
      }
    }

    if (nextActive.length === active.length) {
      const strongest = nextActive.reduce((best, item) => ((best?.capacity ?? 0) < item.capacity ? item : best), nextActive[0]);
      if (!strongest) {
        break;
      }
      const currentShrink = shrinkMap.get(strongest.index) ?? 0;
      const remainingCapacity = Math.max(0, strongest.capacity - currentShrink);
      if (remainingCapacity <= 0.0001) {
        break;
      }
      const applied = Math.min(remainingCapacity, remaining);
      shrinkMap.set(strongest.index, currentShrink + applied);
      remaining -= applied;
      active = nextActive;
      continue;
    }

    active = nextActive;
  }

  return {
    shrinkMap,
    remaining
  };
}

function attemptElasticPageFit(placements: Placement[], blocks: SourceBlock[], minGap: number) {
  if (!placements.length) {
    return placements;
  }

  const blockMap = new Map(blocks.map((block) => [block.id, block]));
  const restacked = reflowPlacementStack(clonePlacements(placements), PAGE_FIT_TARGET_TOP, minGap);
  const overflow = placementsBottom(restacked) - PAGE_FIT_TARGET_BOTTOM;
  if (overflow <= 0.0001) {
    return restacked;
  }

  const shrinkable = restacked.map((placement, index) => {
    const block = blockMap.get(placement.blockId);
    if (!block) {
      return { index, capacity: 0, weight: 0 };
    }
    const minHeight = visualFloorForBlock(block);
    return {
      index,
      capacity: Math.max(0, placement.frame.h - minHeight),
      weight: shrinkPriorityForBlock(block)
    };
  });
  const totalCapacity = shrinkable.reduce((sum, item) => sum + item.capacity, 0);
  if (totalCapacity + 0.0001 < overflow) {
    return null;
  }

  const { shrinkMap, remaining } = distributeShrinkAmounts(shrinkable, overflow);
  if (remaining > 0.001) {
    return null;
  }

  const shrunk = restacked.map((placement, index) => {
    const shrink = shrinkMap.get(index) ?? 0;
    if (shrink <= 0) {
      return placement;
    }
    return {
      ...placement,
      frame: {
        ...placement.frame,
        h: Math.max(placement.frame.h - shrink, 0.01)
      }
    };
  });

  const normalized = reflowPlacementStack(shrunk, PAGE_FIT_TARGET_TOP, minGap);
  return placementsBottom(normalized) <= PAGE_FIT_TARGET_BOTTOM + 0.001 ? normalized : null;
}

function compactPlacementStack(placements: Placement[], blocks: SourceBlock[], gapScale: number) {
  if (placements.length <= 1) {
    return placements;
  }

  const blockMap = new Map(blocks.map((block) => [block.id, block]));
  const orderedPlacements = [...placements].sort((left, right) => left.frame.y - right.frame.y);
  const nextPlacements = orderedPlacements.map((placement) => ({
    ...placement,
    frame: { ...placement.frame }
  }));

  for (let index = 1; index < nextPlacements.length; index += 1) {
    const previous = nextPlacements[index - 1];
    const current = nextPlacements[index];
    const previousBottom = previous.frame.y + previous.frame.h;
    const currentGap = Math.max(0, current.frame.y - previousBottom);
    const reducedGap = currentGap * gapScale;
    current.frame.y = previousBottom + reducedGap;
  }

  return nextPlacements.map((placement) => {
    const block = blockMap.get(placement.blockId);
    if (!block) {
      return placement;
    }

    const isVisual = isVisualHeavy(block);
    if (!isVisual) {
      return placement;
    }

    const scale = Math.max(PAGE_FIT_MAX_VISUAL_SHRINK, gapScale);
    const nextHeight = clamp(placement.frame.h * scale, visualFloorForBlock(block), placement.frame.h);
    return {
      ...placement,
      frame: {
        ...placement.frame,
        h: nextHeight
      }
    };
  });
}

function tightenPlacementHeights(placements: Placement[], blocks: SourceBlock[], heightScale: number) {
  const blockMap = new Map(blocks.map((block) => [block.id, block]));
  return placements.map((placement) => {
    const block = blockMap.get(placement.blockId);
    if (!block) {
      return placement;
    }

    const minHeight = visualFloorForBlock(block);
    const scaledHeight = clamp(placement.frame.h * heightScale, minHeight, placement.frame.h);
    return {
      ...placement,
      frame: {
        ...placement.frame,
        h: scaledHeight
      }
    };
  });
}

function fitPlacementsWithinPage(placements: Placement[], blocks: SourceBlock[]) {
  if (!placements.length) {
    return placements;
  }

  const attempts = [
    { gapScale: 0.9, heightScale: 1, allowShift: true },
    { gapScale: 0.82, heightScale: 0.97, allowShift: true },
    { gapScale: 0.75, heightScale: 0.94, allowShift: true },
    { gapScale: 0.68, heightScale: 0.9, allowShift: true }
  ];

  const sorted = orderPlacementsByY(placements);
  const bottomLimit = PAGE_FIT_TARGET_BOTTOM;
  const topTarget = PAGE_FIT_TARGET_TOP;

  const tryNormalize = (candidate: Placement[]) => {
    let next = candidate.map((placement) => ({
      ...placement,
      frame: { ...placement.frame }
    }));

    const top = placementsTop(next);
    if (top > topTarget) {
      next = translatePlacementsY(next, topTarget - top);
    }

    const bottom = placementsBottom(next);
    if (bottom <= bottomLimit) {
      return next;
    }

    const overflow = bottom - bottomLimit;
    const currentTop = placementsTop(next);
    const availableUpwardShift = Math.max(0, currentTop - topTarget);
    if (availableUpwardShift > 0) {
      next = translatePlacementsY(next, -Math.min(overflow, availableUpwardShift));
    }

    return placementsBottom(next) <= bottomLimit ? next : null;
  };

  const normalizedOriginal = tryNormalize(sorted);
  if (normalizedOriginal) {
    return normalizedOriginal;
  }

  for (const attempt of attempts) {
    let candidate = compactPlacementStack(sorted, blocks, attempt.gapScale);
    candidate = tightenPlacementHeights(candidate, blocks, attempt.heightScale);
    candidate = compactPlacementStack(candidate, blocks, attempt.gapScale);
    const normalized = tryNormalize(candidate);
    if (normalized) {
      return normalized;
    }
  }

  const elasticAttempts = [0.012, 0.009, PAGE_FIT_MIN_GAP];
  for (const minGap of elasticAttempts) {
    const normalized = attemptElasticPageFit(sorted, blocks, minGap);
    if (normalized) {
      return normalized;
    }
  }

  return placements;
}

function chooseTemplate(blocks: SourceBlock[], designProfile: DesignProfile, suggested?: TemplateId | null) {
  const normalizedSuggested = normalizeTemplateId(suggested);
  const candidates = candidateTemplates(blocks, designProfile);
  if (candidates.includes(normalizedSuggested)) {
    return normalizedSuggested;
  }
  return normalizeTemplateId(deterministicTemplate(blocks, designProfile));
}

function textCharCount(blocks: SourceBlock[]) {
  return blocks
    .filter((block) => block.editableLevel === "text")
    .reduce((sum, block) => sum + block.rawText.trim().length, 0);
}

function visualCount(blocks: SourceBlock[]) {
  return blocks.filter((block) => isVisualHeavy(block)).length;
}

function shouldTryAggressiveClusterFit(blocks: SourceBlock[]) {
  const ordered = [...blocks].sort((left, right) => left.order - right.order);
  return (
    ordered.length <= 8 &&
    visualCount(ordered) <= 3 &&
    textCharCount(ordered) <= 760 &&
    ordered.some((block) => block.blockKind === "title") &&
    ordered.some((block) => isVisualHeavy(block))
  );
}

function buildCoverPlacements(blocks: SourceBlock[]): Placement[] {
  return blocks.map((block, index) => {
    if (index === 0) {
      return {
        blockId: block.id,
        regionId: "cover_title",
        frame: { x: 0.08, y: 0.20, w: 0.84, h: 0.2 }
      };
    }
    return {
      blockId: block.id,
      regionId: `cover_body_${index}`,
      frame: { x: 0.12, y: 0.50 + (index - 1) * 0.1, w: 0.76, h: 0.08 }
    };
  });
}

function buildObjectivePlacements(blocks: SourceBlock[]): Placement[] {
  const [titleBlock, ...contentBlocks] = blocks;
  const placements: Placement[] = [];
  if (titleBlock) {
    placements.push({
      blockId: titleBlock.id,
      regionId: "objective_title",
      frame: { x: 0.08, y: 0.10, w: 0.78, h: 0.11 }
    });
  }

  const rows = contentBlocks.slice(0, 6);
  if (!rows.length) {
    return placements;
  }

  const startY = 0.24;
  const availableHeight = 0.60;
  const gap = rows.length <= 3 ? 0.032 : rows.length === 4 ? 0.026 : 0.02;
  const rowHeight = Math.min(0.12, (availableHeight - gap * Math.max(0, rows.length - 1)) / rows.length);

  rows.forEach((block, index) => {
    const isAccentRow = index === 0;
    placements.push({
      blockId: block.id,
      regionId: `objective_row_${index + 1}`,
      frame: {
        x: 0.12,
        y: startY + index * (rowHeight + gap),
        w: 0.78,
        h: rowHeight + (isAccentRow ? 0.006 : 0)
      }
    });
  });

  return placements;
}

const typographyFromBlocksFallback: TypographyProfile = {
  bodyFontPt: 18,
  titleFontPt: 30,
  tableFontPt: 16,
  captionFontPt: 12
};

function buildTwoColumnPlacements(blocks: SourceBlock[], typography: TypographyProfile) {
  const orderedBlocks = [...blocks];
  const placements: Placement[] = [];
  const titleBlock = orderedBlocks.find((block) => block.blockKind === "title");
  const remaining = orderedBlocks.filter((block) => block.id !== titleBlock?.id);
  const visuals = remaining.filter((block) => isVisualHeavy(block));
  const texts = remaining.filter((block) => !isVisualHeavy(block));

  if (titleBlock) {
    placements.push({
      blockId: titleBlock.id,
      regionId: "two_col_title",
      frame: { x: LEFT_COL_X, y: TOP_BAND_Y, w: 0.78, h: TITLE_AREA_H }
    });
  }

  if (visuals.length === 0 && isCompactChineseStudyGroup(orderedBlocks)) {
    const compactTexts = texts;
    const compactPlacements: Placement[] = [...placements];
    const compactWidth = 0.38;
    const compactGapX = 0.06;
    const leftX = 0.09;
    const rightX = leftX + compactWidth + compactGapX;
    let y = CONTENT_TOP;
    let index = 0;

    while (index < compactTexts.length) {
      const first = compactTexts[index];
      const second = compactTexts[index + 1];
      const canPair =
        Boolean(second) &&
        isShortChineseStudyText(first) &&
        isShortChineseStudyText(second) &&
        first.rawText.length + second.rawText.length <= 30;

      if (canPair && second) {
        const rowHeight = clamp(
          Math.max(estimateTextHeight(first, typography, compactWidth), estimateTextHeight(second, typography, compactWidth)) * 0.9,
          0.055,
          0.085
        );
        compactPlacements.push({
          blockId: first.id,
          regionId: `compact_pair_left_${index + 1}`,
          frame: { x: leftX, y, w: compactWidth, h: rowHeight }
        });
        compactPlacements.push({
          blockId: second.id,
          regionId: `compact_pair_right_${index + 1}`,
          frame: { x: rightX, y, w: compactWidth, h: rowHeight }
        });
        y += rowHeight + 0.018;
        index += 2;
        continue;
      }

      const rowHeight = clamp(estimateTextHeight(first, typography, 0.82) * 0.88, 0.055, 0.095);
      compactPlacements.push({
        blockId: first.id,
        regionId: `compact_row_${index + 1}`,
        frame: { x: leftX, y, w: 0.82, h: rowHeight }
      });
      y += rowHeight + 0.016;
      index += 1;
    }

    return compactPlacements;
  }

  let leftY = CONTENT_TOP;
  texts.forEach((block, index) => {
    const h = clamp(estimateTextHeight(block, typography, LEFT_COL_W), 0.06, index === 0 ? 0.18 : 0.14);
    placements.push({
      blockId: block.id,
      regionId: `left_text_${index + 1}`,
      frame: { x: LEFT_COL_X, y: leftY, w: LEFT_COL_W, h }
    });
    leftY += h + CARD_GAP;
  });

  if (visuals.length === 0) {
    return buildCompactPlacements(orderedBlocks, orderedBlocks.map((block) => estimateTextHeight(block, typography, STACK_W)), 0.02);
  }

  if (visuals.length === 1) {
    placements.push({
      blockId: visuals[0].id,
      regionId: "hero_visual",
      frame: { x: RIGHT_COL_X, y: CONTENT_TOP, w: RIGHT_COL_W, h: CONTENT_H }
    });
    return placements;
  }

  const visualHeight = (CONTENT_H - CARD_GAP) / 2;
  visuals.slice(0, 2).forEach((block, index) => {
    placements.push({
      blockId: block.id,
      regionId: `visual_${index + 1}`,
      frame: { x: RIGHT_COL_X, y: CONTENT_TOP + index * (visualHeight + CARD_GAP), w: RIGHT_COL_W, h: visualHeight }
    });
  });

  visuals.slice(2).forEach((block, index) => {
    placements.push({
      blockId: block.id,
      regionId: `text_overflow_visual_${index + 3}`,
      frame: { x: LEFT_COL_X, y: leftY + index * 0.11, w: LEFT_COL_W, h: 0.10 }
    });
  });

  return placements;
}

function buildTableFocusPlacements(blocks: SourceBlock[], typography: TypographyProfile) {
  const placements: Placement[] = [];
  const titleBlock = blocks.find((block) => block.blockKind === "title");
  const tableBlock = blocks.find((block) => block.blockKind === "table");
  const rest = blocks.filter((block) => block.id !== titleBlock?.id && block.id !== tableBlock?.id);

  if (titleBlock) {
    placements.push({
      blockId: titleBlock.id,
      regionId: "table_title",
      frame: { x: LEFT_COL_X, y: TOP_BAND_Y, w: 0.80, h: TITLE_AREA_H }
    });
  }

  if (tableBlock) {
    placements.push({
      blockId: tableBlock.id,
      regionId: "table_focus",
      frame: { x: LEFT_COL_X, y: 0.26, w: 0.56, h: 0.56 }
    });
  }

  let sideY = 0.28;
  rest.forEach((block, index) => {
    const h = block.editableLevel === "bitmap" ? 0.18 : clamp(estimateTextHeight(block, typography, 0.27), 0.10, 0.16);
    placements.push({
      blockId: block.id,
      regionId: `table_side_${index + 1}`,
      frame: { x: 0.69, y: sideY, w: 0.24, h }
    });
    sideY += h + 0.03;
  });

  return placements;
}

function buildPracticePlacements(blocks: SourceBlock[], typography: TypographyProfile) {
  const placements: Placement[] = [];
  const titleBlock = blocks.find((block) => block.blockKind === "title");
  const remaining = blocks.filter((block) => block.id !== titleBlock?.id);
  const visuals = remaining.filter((block) => isVisualHeavy(block));
  const texts = remaining.filter((block) => !isVisualHeavy(block));
  const hasInlineFormulaText = texts.some((block) => (block.inlineSegments?.filter((segment) => segment.kind === "formula").length ?? 0) > 0);
  const promptWidth = hasInlineFormulaText ? 0.38 : 0.36;
  const promptX = hasInlineFormulaText ? 0.53 : 0.55;
  const visualHeight = hasInlineFormulaText ? 0.42 : 0.46;
  const answerStartY = hasInlineFormulaText ? 0.67 : 0.72;
  const promptGap = hasInlineFormulaText ? 0.03 : 0.025;
  const promptMaxHeight = hasInlineFormulaText ? 0.145 : 0.13;
  const tailMaxHeight = hasInlineFormulaText ? 0.11 : 0.1;

  if (titleBlock) {
    placements.push({
      blockId: titleBlock.id,
      regionId: "practice_title",
      frame: { x: LEFT_COL_X, y: TOP_BAND_Y, w: 0.80, h: TITLE_AREA_H }
    });
  }

  if (visuals[0]) {
    placements.push({
      blockId: visuals[0].id,
      regionId: "practice_visual",
      frame: { x: LEFT_COL_X, y: CONTENT_TOP, w: 0.44, h: visualHeight }
    });
  }

  let promptY = CONTENT_TOP;
  texts.slice(0, 3).forEach((block, index) => {
    const h = clamp(estimateTextHeight(block, typography, promptWidth - 0.02), 0.06, index === 0 ? promptMaxHeight : promptMaxHeight - 0.01);
    placements.push({
      blockId: block.id,
      regionId: `practice_prompt_${index + 1}`,
      frame: { x: promptX, y: promptY, w: promptWidth, h }
    });
    promptY += h + promptGap;
  });

  const tail = texts.slice(3).concat(visuals.slice(1));
  let answerY = answerStartY;
  tail.forEach((block, index) => {
    const h = isVisualHeavy(block) ? 0.12 : clamp(estimateTextHeight(block, typography, 0.84), 0.06, tailMaxHeight);
    placements.push({
      blockId: block.id,
      regionId: `practice_answer_${index + 1}`,
      frame: { x: LEFT_COL_X, y: answerY, w: 0.84, h }
    });
    answerY += h + 0.015;
  });

  return placements;
}

function buildSummaryPlacements(blocks: SourceBlock[], typography: TypographyProfile) {
  const placements: Placement[] = [];
  const titleBlock = blocks.find((block) => block.blockKind === "title");
  const remaining = blocks.filter((block) => block.id !== titleBlock?.id);
  const visuals = remaining.filter((block) => isVisualHeavy(block));
  const texts = remaining.filter((block) => !isVisualHeavy(block));

  if (titleBlock) {
    placements.push({
      blockId: titleBlock.id,
      regionId: "summary_title",
      frame: { x: LEFT_COL_X, y: TOP_BAND_Y, w: 0.80, h: TITLE_AREA_H }
    });
  }

  if (texts[0]) {
    placements.push({
      blockId: texts[0].id,
      regionId: "summary_highlight",
      frame: { x: LEFT_COL_X, y: 0.27, w: visuals.length ? 0.47 : 0.84, h: 0.14 }
    });
  }

  let listY = 0.48;
  texts.slice(1).forEach((block, index) => {
    const h = clamp(estimateTextHeight(block, typography, visuals.length ? 0.47 : 0.84), 0.06, 0.11);
    placements.push({
      blockId: block.id,
      regionId: `summary_item_${index + 1}`,
      frame: { x: LEFT_COL_X, y: listY, w: visuals.length ? 0.47 : 0.84, h }
    });
    listY += h + 0.02;
  });

  visuals.forEach((block, index) => {
    placements.push({
      blockId: block.id,
      regionId: `summary_visual_${index + 1}`,
      frame: { x: RIGHT_COL_X, y: 0.27 + index * 0.26, w: RIGHT_COL_W, h: 0.22 }
    });
  });

  return placements;
}

function buildTemplatePlacements(blocks: SourceBlock[], templateId: TemplateId, typography: TypographyProfile) {
  switch (templateId) {
    case "sectionCover":
      return buildCoverPlacements(blocks);
    case "objectiveCards":
      return buildObjectivePlacements(blocks);
    case "twoColumnVisualFocus":
      return buildTwoColumnPlacements(blocks, typography);
    case "tableFocus":
      return buildTableFocusPlacements(blocks, typography);
    case "practiceBoard":
      return buildPracticePlacements(blocks, typography);
    case "summaryBoard":
      return buildSummaryPlacements(blocks, typography);
    default:
      return null;
  }
}

function placementsFitBounds(placements: Placement[]) {
  return placements.every((placement) => {
    const { x, y, w, h } = placement.frame;
    return x >= 0 && y >= 0 && w > 0 && h > 0 && x + w <= 1 && y + h <= 1;
  });
}

function resolveSingleSlideLayout(
  blocks: SourceBlock[],
  templateId: TemplateId,
  typography: TypographyProfile,
  designProfile: DesignProfile
): ResolvedSlideLayout {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  if (designProfile === "classroom") {
    const templatePlacements = buildTemplatePlacements(orderedBlocks, templateId, typography);
    if (templatePlacements && templatePlacements.length === orderedBlocks.length && placementsFitBounds(templatePlacements)) {
      const fittedPlacements = fitPlacementsWithinPage(templatePlacements, orderedBlocks);
      if (placementsFitPageWindow(fittedPlacements)) {
        return {
          templateId,
          placements: fittedPlacements,
          mergeSucceeded: true,
          splitReason: undefined,
          bodyFontPt: typography.bodyFontPt,
          visualScale: 1
        };
      }
    }
  }
  const gapTight = 0.012;
  const gapCompact = 0.02;

  const naturalHeights = orderedBlocks.map((block) => {
    if (block.blockKind === "table") return estimateTableHeight(block, typography);
    if (block.editableLevel === "bitmap") return estimateVisualHeight(block);
    return estimateTextHeight(block, typography, STACK_W);
  });

  const availableHeight = STACK_Y_END - STACK_Y_START;
  const naturalTotal = naturalHeights.reduce((sum, value) => sum + value, 0) + Math.max(0, orderedBlocks.length - 1) * gapCompact;
  if (naturalTotal <= availableHeight) {
    const naturalPlacements = fitPlacementsWithinPage(buildCompactPlacements(orderedBlocks, naturalHeights, gapCompact), orderedBlocks);
    return {
      templateId,
      placements: naturalPlacements,
      mergeSucceeded: true,
      splitReason: undefined,
      bodyFontPt: typography.bodyFontPt,
      visualScale: 1
    };
  }

  const compactedTextHeights = orderedBlocks.map((block) => {
    if (block.blockKind === "table") return estimateTableHeight(block, typography);
    if (block.editableLevel === "bitmap") return estimateVisualHeight(block);
    const textHeight = estimateTextHeight(block, typography, STACK_W);
    return clamp(textHeight * 0.88, block.blockKind === "title" ? 0.074 : 0.05, 0.2);
  });
  const compactedTotal = compactedTextHeights.reduce((sum, value) => sum + value, 0) + Math.max(0, orderedBlocks.length - 1) * gapTight;
  if (compactedTotal <= availableHeight) {
    const compactPlacements = fitPlacementsWithinPage(buildCompactPlacements(orderedBlocks, compactedTextHeights, gapTight), orderedBlocks);
    return {
      templateId,
      placements: compactPlacements,
      mergeSucceeded: true,
      splitReason: "merged_after_spacing_compaction",
      bodyFontPt: typography.bodyFontPt,
      visualScale: 1
    };
  }

  const visualIndexes = orderedBlocks.map((block, index) => (isVisualHeavy(block) ? index : -1)).filter((value) => value >= 0);
  if (visualIndexes.length > 0) {
    const scaledHeights = compactedTextHeights.map((height, index) => {
      if (!visualIndexes.includes(index)) {
        return height;
      }
      const minHeight = orderedBlocks[index].blockKind === "table" ? TABLE_MIN_HEIGHT : VISUAL_MIN_HEIGHT;
      return clamp(height * 0.72, minHeight, height);
    });
    const scaledTotal = scaledHeights.reduce((sum, value) => sum + value, 0) + Math.max(0, orderedBlocks.length - 1) * gapTight;
    if (scaledTotal <= availableHeight) {
      const averageScale = visualIndexes.length
        ? visualIndexes.reduce((sum, index) => sum + scaledHeights[index] / compactedTextHeights[index], 0) / visualIndexes.length
        : 1;
      const scaledPlacements = fitPlacementsWithinPage(buildCompactPlacements(orderedBlocks, scaledHeights, gapTight), orderedBlocks);
      return {
        templateId,
        placements: scaledPlacements,
        mergeSucceeded: true,
        splitReason: "merged_after_visual_scaling",
        bodyFontPt: typography.bodyFontPt,
        visualScale: averageScale
      };
    }
  }

  const aggressiveVisualChain = visualIndexes.length > 0 && shouldTryAggressiveClusterFit(orderedBlocks);
  if (aggressiveVisualChain) {
    const gapUltraCompact = 0.009;
    const aggressiveHeights = compactedTextHeights.map((height, index) => {
      const block = orderedBlocks[index];
      if (block.blockKind === "title") {
        return clamp(height * 0.94, 0.068, 0.115);
      }
      if (visualIndexes.includes(index)) {
        const minHeight = block.blockKind === "table" ? 0.16 : 0.18;
        return clamp(height * 0.58, minHeight, height);
      }
      return clamp(height * 0.9, 0.048, 0.18);
    });
    const aggressiveTotal = aggressiveHeights.reduce((sum, value) => sum + value, 0) + Math.max(0, orderedBlocks.length - 1) * gapUltraCompact;
    if (aggressiveTotal <= availableHeight) {
      const averageScale = visualIndexes.reduce((sum, index) => sum + aggressiveHeights[index] / compactedTextHeights[index], 0) / visualIndexes.length;
      const aggressivePlacements = fitPlacementsWithinPage(buildCompactPlacements(orderedBlocks, aggressiveHeights, gapUltraCompact), orderedBlocks);
      return {
        templateId,
        placements: aggressivePlacements,
        mergeSucceeded: true,
        splitReason: "merged_after_visual_scaling",
        bodyFontPt: typography.bodyFontPt,
        visualScale: averageScale
      };
    }
  }

  return {
    templateId,
    placements: buildCompactPlacements(orderedBlocks, compactedTextHeights, gapTight),
    mergeSucceeded: false,
    splitReason: visualIndexes.length > 0 ? "split_due_to_visual_min_size" : "split_due_to_true_overflow",
    bodyFontPt: typography.bodyFontPt,
    visualScale: 1
  };
}

function isStrongBoundary(block: SourceBlock) {
  return block.visibility === "student" && block.blockKind === "title" && (block.pageBreakPolicy === "hard" || block.headingLevel === 1);
}

function isTaskBoundary(block: SourceBlock) {
  return block.visibility === "student" && block.semanticRole === "taskTitle";
}

function isStandaloneModuleTitle(block?: SourceBlock) {
  return Boolean(block && block.visibility === "student" && block.blockKind === "title" && block.semanticRole === "moduleTitle" && block.headingLevel === 1);
}

function isTopicStartTitle(block?: SourceBlock) {
  return Boolean(
    block &&
      block.visibility === "student" &&
      block.blockKind === "title" &&
      !isStandaloneModuleTitle(block) &&
      (block.topicStart || block.semanticRole === "summaryTitle" || (block.semanticRole === "topicTitle" && block.headingLevel <= 2))
  );
}

function isAlphabeticPromptTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  return /^[a-zA-Z][.．、]/.test(block.rawText.trim());
}

function isTeachingCuePromptTitle(block?: SourceBlock) {
  return Boolean(block && isWeakKeepWithNextTitle(block) && block.titleKind === "cue");
}

function keepsWithPreviousAlphabeticPrompt(previous?: SourceBlock, current?: SourceBlock) {
  return Boolean(isAlphabeticPromptTitle(previous) && isWeakKeepWithNextTitle(current));
}

function keepsCueWithParentStructuralTitle(previous?: SourceBlock, current?: SourceBlock) {
  if (!previous || !current) {
    return false;
  }
  if (keepsWithPreviousAlphabeticPrompt(previous, current)) {
    return true;
  }
  return Boolean(
    previous.blockKind === "title" &&
      previous.titleKind === "structural" &&
      current.blockKind === "title" &&
      current.titleKind === "cue" &&
      current.parentHeadingId &&
      current.parentHeadingId === previous.id
  );
}

function structuralAttachmentUnitId(block?: SourceBlock) {
  if (!block) {
    return undefined;
  }
  if (block.blockKind === "title" && block.titleKind === "structural") {
    return block.id;
  }
  return block.parentHeadingId;
}

function keepsStructuralAttachmentUnitTogether(previous?: SourceBlock, current?: SourceBlock) {
  const previousUnitId = structuralAttachmentUnitId(previous);
  const currentUnitId = structuralAttachmentUnitId(current);
  return Boolean(previousUnitId && currentUnitId && previousUnitId === currentUnitId);
}

function buildAttachedSemanticUnits(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const units: SourceBlock[][] = [];
  let current: SourceBlock[] = [];
  let currentKey: string | undefined;

  for (const block of orderedBlocks) {
    const attachedId = structuralAttachmentUnitId(block);
    const nextKey = attachedId ? `attached:${attachedId}` : `block:${block.id}`;
    if (current.length === 0 || currentKey === nextKey) {
      current.push(block);
      currentKey = nextKey;
      continue;
    }
    units.push(current);
    current = [block];
    currentKey = nextKey;
  }

  if (current.length > 0) {
    units.push(current);
  }

  return units;
}

function semanticSplitCandidates(blocks: SourceBlock[]) {
  const units = buildAttachedSemanticUnits(blocks);
  const candidates: number[] = [];
  let offset = 0;

  for (let index = 0; index < units.length - 1; index += 1) {
    offset += units[index].length;
    candidates.push(offset);
  }

  return candidates;
}

function nearestAllowedSplitIndex(target: number, candidates: number[]) {
  if (candidates.length === 0) {
    return target;
  }
  return candidates.reduce((best, candidate) => {
    const bestDistance = Math.abs(best - target);
    const candidateDistance = Math.abs(candidate - target);
    if (candidateDistance < bestDistance) {
      return candidate;
    }
    if (candidateDistance === bestDistance && candidate > best) {
      return candidate;
    }
    return best;
  }, candidates[0]);
}

function isPreferredSplitBefore(block: SourceBlock) {
  return (
    isStrongBoundary(block) ||
    isTopicStartTitle(block) ||
    isTaskBoundary(block) ||
    block.visualWeight === "heavy" ||
    block.groupHint === "summary" ||
    block.groupHint === "check"
  );
}

function isPreferredSplitBeforeForProfile(block: SourceBlock, profile: PaginationProfile) {
  if (profile === "math" && (isMathTeachingStageTitle(block) || isMathFormulaHeading(block))) {
    return true;
  }
  return isPreferredSplitBefore(block);
}

function clusterBlocks(blocks: SourceBlock[], profile: PaginationProfile = "default") {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const clusters: SourceBlock[][] = [];
  let current: SourceBlock[] = [];

  for (const block of orderedBlocks) {
    if ((isStrongBoundary(block) || (profile === "math" && isMathTeachingStageTitle(block))) && current.length > 0) {
      clusters.push(current);
      current = [block];
      continue;
    }
    current.push(block);
  }

  if (current.length > 0) {
    clusters.push(current);
  }

  return clusters;
}

function subclusterByTaskHeadings(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const clusters: SourceBlock[][] = [];
  let current: SourceBlock[] = [];

  for (const block of orderedBlocks) {
    if (isTaskBoundary(block) && current.length > 0) {
      clusters.push(current);
      current = [block];
      continue;
    }
    current.push(block);
  }

  if (current.length > 0) {
    clusters.push(current);
  }

  return clusters;
}

function mergeTaskSubclusters(subclusters: SourceBlock[][], typography: TypographyProfile, designProfile: DesignProfile) {
  if (subclusters.length <= 1) {
    return subclusters;
  }

  const merged: SourceBlock[][] = [];
  let current = [...subclusters[0]];

  for (let index = 1; index < subclusters.length; index += 1) {
    const nextFirst = subclusters[index][0];
    const currentIsTitleWrapperOnly = current.length > 0 && current.every((block) => block.blockKind === "title");
    if (isTopicStartTitle(nextFirst) && !currentIsTitleWrapperOnly) {
      merged.push(current);
      current = [...subclusters[index]];
      continue;
    }

    const candidate = [...current, ...subclusters[index]];
    const resolved = resolveSingleSlideLayout(candidate, chooseTemplate(candidate, designProfile), typography, designProfile);
    if (resolved.mergeSucceeded) {
      current = candidate;
      continue;
    }
    merged.push(current);
    current = [...subclusters[index]];
  }

  merged.push(current);
  return merged;
}

function isTitleOnlyGroup(blocks: SourceBlock[]) {
  return blocks.length > 0 && blocks.every((block) => block.blockKind === "title");
}

function isShortShellTextBlock(block?: SourceBlock) {
  return Boolean(
    block &&
      block.visibility === "student" &&
      block.editableLevel === "text" &&
      block.blockKind !== "table" &&
      block.blockKind !== "image" &&
      normalizeSemanticText(block.rawText).length <= 18
  );
}

function isSparseTitleShellGroup(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile) {
  if (blocks.length === 0 || blocks.length > 3) {
    return false;
  }

  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  if (orderedBlocks.length === 1 && (isStrongBoundary(orderedBlocks[0]) || orderedBlocks[0].semanticRole === "stageTitle")) {
    return false;
  }
  if (orderedBlocks.some((block) => block.visibility !== "student" || block.editableLevel !== "text")) {
    return false;
  }

  const last = orderedBlocks[orderedBlocks.length - 1];
  if (!last || isStandaloneModuleTitle(last)) {
    return false;
  }

  const hasStructuralShellTitle = orderedBlocks.some((block) => block.blockKind === "title" && (isStrongBoundary(block) || block.semanticRole === "stageTitle"));
  const shellLikeBlocks = orderedBlocks.every((block) => block.blockKind === "title" || isShortShellTextBlock(block));
  const hasAttachmentCue = orderedBlocks.some(
    (block, index) => index > 0 && (isShortPromptLikeTitle(block) || block.titleKind === "cue" || isShortShellTextBlock(block))
  );
  const allShort = orderedBlocks.every((block) => normalizeSemanticText(block.rawText).length <= 28);
  if (!shellLikeBlocks) {
    return false;
  }
  if (!hasAttachmentCue && !allShort) {
    return false;
  }
  if (!hasStructuralShellTitle && !isTitleOnlyGroup(orderedBlocks)) {
    return false;
  }

  return estimateGroupOccupancy(orderedBlocks, typography, designProfile) < 0.46;
}

function endsWithOrphanTitle(blocks: SourceBlock[]) {
  return blocks.length > 1 && blocks[blocks.length - 1]?.blockKind === "title" && blocks.some((block) => block.blockKind !== "title");
}

function estimateGroupOccupancy(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile) {
  if (blocks.length === 0) {
    return 0;
  }
  const resolved = resolveSingleSlideLayout(blocks, chooseTemplate(blocks, designProfile), typography, designProfile);
  const maxBottom = resolved.placements.reduce((max, placement) => Math.max(max, placement.frame.y + placement.frame.h), STACK_Y_START);
  return clamp((maxBottom - STACK_Y_START) / (STACK_Y_END - STACK_Y_START), 0, 1.5);
}

function groupBalancePenalty(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile) {
  if (blocks.length === 0) {
    return 200;
  }

  let penalty = 0;
  if (isTitleOnlyGroup(blocks)) {
    penalty += blocks.length <= 2 ? 120 : 80;
  }
  if (endsWithOrphanTitle(blocks)) {
    penalty += 90;
  }

  const occupancy = estimateGroupOccupancy(blocks, typography, designProfile);
  if (occupancy < 0.12) {
    penalty += 80;
  } else if (occupancy < 0.22) {
    penalty += Math.round((0.22 - occupancy) * 180);
  }

  return penalty;
}

function findSemanticSplitIndex(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile, profile: PaginationProfile = "default") {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const candidateIndexes = semanticSplitCandidates(orderedBlocks);
  const allowedIndexes =
    candidateIndexes.length > 0
      ? candidateIndexes
      : Array.from({ length: Math.max(0, orderedBlocks.length - 1) }, (_, index) => index + 1);
  let fallback = nearestAllowedSplitIndex(Math.max(1, Math.floor(orderedBlocks.length / 2)), allowedIndexes);
  let bestIndex = Math.min(orderedBlocks.length - 1, fallback);
  let bestScore = Number.POSITIVE_INFINITY;

  for (const index of allowedIndexes) {
    const left = orderedBlocks.slice(0, index);
    const right = orderedBlocks.slice(index);
    const leftLast = left[left.length - 1];
    const rightFirst = right[0];
    if (!leftLast || !rightFirst) {
      continue;
    }

    let score = 0;
    if (keepsCueWithParentStructuralTitle(leftLast, rightFirst)) {
      score += 220;
    }
    if (keepsStructuralAttachmentUnitTogether(leftLast, rightFirst)) {
      score += 260;
    }
    if (profile === "math") {
      if (isMathTinyOperationalNote(rightFirst)) {
        score += 180;
      }
      if (isMathTinyOperationalNote(leftLast) && right.length > 0) {
        score += 120;
      }
      if (isMathFormulaHeading(leftLast) && isMathFormulaLikeBlock(rightFirst)) {
        score += 260;
      }
      if (isMathFormulaLikeBlock(leftLast) && isMathFormulaLikeBlock(rightFirst) && left.length <= 2) {
        score += 80;
      }
      if (isMathProblemLikeBlock(leftLast) && isMathProblemLikeBlock(rightFirst)) {
        score += 160;
      }
      if (isMathTeachingStageTitle(rightFirst)) {
        score -= 90;
      }
      if (isMathEvaluationStageTitle(rightFirst) || isMathBoardTitle(rightFirst)) {
        score -= 130;
      }
    }
    if (leftLast.blockKind === "title" && rightFirst.blockKind !== "title") {
      score += 150;
    }
    if (isStrongBoundary(rightFirst) || isStandaloneModuleTitle(rightFirst)) {
      score -= 30;
    }
    if (isTopicStartTitle(rightFirst) || isTaskBoundary(rightFirst)) {
      score -= 20;
    }
    if (rightFirst.blockKind === "title") {
      score -= 10;
    }
    if (isPreferredSplitBeforeForProfile(rightFirst, profile)) {
      score -= 6;
    }

    const leftOccupancy = estimateGroupOccupancy(left, typography, designProfile);
    const rightOccupancy = estimateGroupOccupancy(right, typography, designProfile);
    score += groupBalancePenalty(left, typography, designProfile);
    score += groupBalancePenalty(right, typography, designProfile);
    score += Math.abs(leftOccupancy - rightOccupancy) * 15;

    if (score < bestScore) {
      bestScore = score;
      bestIndex = index;
    }
  }

  for (let index = allowedIndexes.length - 1; index >= 0; index -= 1) {
    const candidate = allowedIndexes[index];
    const block = orderedBlocks[candidate];
    if (block && isPreferredSplitBeforeForProfile(block, profile)) {
      fallback = candidate;
      break;
    }
  }

  if (orderedBlocks.length >= 3 && orderedBlocks[0].blockKind === "title") {
    fallback = nearestAllowedSplitIndex(Math.max(2, fallback), allowedIndexes);
  }

  if (!Number.isFinite(bestScore)) {
    return Math.min(orderedBlocks.length - 1, fallback);
  }

  return bestScore <= groupBalancePenalty(orderedBlocks, typography, designProfile) + 40 ? bestIndex : Math.min(orderedBlocks.length - 1, fallback);
}

function splitClusterBySemanticCapacity(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile, profile: PaginationProfile = "default"): SourceBlock[][] {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  if (orderedBlocks.length <= 1) {
    return [orderedBlocks];
  }

  const resolvedWhole = resolveSingleSlideLayout(orderedBlocks, chooseTemplate(orderedBlocks, designProfile), typography, designProfile);
  if (resolvedWhole.mergeSucceeded) {
    return [orderedBlocks];
  }

  const splitIndex = findSemanticSplitIndex(orderedBlocks, typography, designProfile, profile);
  const left = orderedBlocks.slice(0, splitIndex);
  const right = orderedBlocks.slice(splitIndex);
  if (!left.length || !right.length) {
    return [orderedBlocks];
  }

  return [...splitClusterBySemanticCapacity(left, typography, designProfile, profile), ...splitClusterBySemanticCapacity(right, typography, designProfile, profile)];
}

function splitGroupByHardSemanticStarts(blocks: SourceBlock[], profile: PaginationProfile = "default") {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const groups: SourceBlock[][] = [];
  let current: SourceBlock[] = [];

  for (const block of orderedBlocks) {
    const startsNewSemanticUnit =
      current.length > 0 &&
      (isStrongBoundary(block) ||
        isStandaloneModuleTitle(block) ||
        (isTopicStartTitle(block) && block.semanticRole !== "moduleTitle" && current.some((item) => item.blockKind !== "title")) ||
        (profile === "math" && isMathTeachingStageTitle(block)));
    if (startsNewSemanticUnit) {
      groups.push(current);
      current = [block];
      continue;
    }
    current.push(block);
  }

  if (current.length > 0) {
    groups.push(current);
  }

  return groups;
}

function splitGroupForLayout(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile, profile: PaginationProfile = "default") {
  return splitGroupByHardSemanticStarts(blocks, profile).flatMap((semanticGroup) => splitBlocksPreservingOrder(semanticGroup, typography, designProfile, profile));
}

function repairOrphanedTitleGroups(groups: SourceBlock[][], typography: TypographyProfile, designProfile: DesignProfile) {
  const repaired = groups.filter((group) => group.length > 0).map((group) => [...group]);

  for (let index = 0; index < repaired.length - 1; index += 1) {
    const current = repaired[index];
    const next = repaired[index + 1];

    while (current.length > 1 && current[current.length - 1]?.blockKind === "title" && next[0]?.blockKind !== "title") {
      const titleBlock = current[current.length - 1];
      if (!titleBlock) {
        break;
      }

      const nextCandidate = [titleBlock, ...next];
      const nextResolved = resolveSingleSlideLayout(nextCandidate, chooseTemplate(nextCandidate, designProfile), typography, designProfile);
      if (!nextResolved.mergeSucceeded) {
        break;
      }

      current.pop();
      next.unshift(titleBlock);
    }
  }

  return repaired.filter((group) => group.length > 0);
}

function rebalanceSplitGroups(groups: SourceBlock[][], typography: TypographyProfile, designProfile: DesignProfile) {
  const balanced = groups.filter((group) => group.length > 0).map((group) => [...group]);

  for (let index = 0; index < balanced.length - 1; index += 1) {
    const current = balanced[index];
    const next = balanced[index + 1];
    if (next.length === 0 || next[0].blockKind === "title") {
      continue;
    }

    while (next.length > 0) {
      const nextBlock = next[0];
      if (!nextBlock || nextBlock.blockKind === "title") {
        break;
      }

      const candidate = [...current, nextBlock];
      const resolved = resolveSingleSlideLayout(candidate, chooseTemplate(candidate, designProfile), typography, designProfile);
      if (!resolved.mergeSucceeded) {
        break;
      }
      current.push(next.shift() as SourceBlock);
    }
  }

  return balanced.filter((group) => group.length > 0);
}

function splitBlocksPreservingOrder(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile, profile: PaginationProfile = "default") {
  const groups = clusterBlocks(blocks, profile)
    .flatMap((cluster) => mergeTaskSubclusters(subclusterByTaskHeadings(cluster), typography, designProfile))
    .flatMap((cluster) => splitClusterBySemanticCapacity(cluster, typography, designProfile, profile));
  return repairOrphanedTitleGroups(rebalanceSplitGroups(repairOrphanedTitleGroups(groups, typography, designProfile), typography, designProfile), typography, designProfile);
}

function splitPracticeQuestionGroup(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile) {
  if (!isSplittablePracticeQuestionGroup(blocks)) {
    return null;
  }

  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const { titleBlock, units } = buildQuestionUnits(orderedBlocks);
  if (units.length < 2) {
    return null;
  }

  let bestSplitIndex = -1;
  let bestScore = Number.POSITIVE_INFINITY;
  for (let index = 1; index < units.length; index += 1) {
    const leftUnits = units.slice(0, index).flat();
    const rightUnits = units.slice(index).flat();
    const leftGroup = titleBlock ? [titleBlock, ...leftUnits] : leftUnits;
    const rightGroup = rightUnits;
    if (!leftGroup.length || !rightGroup.length) {
      continue;
    }

    const leftResolved = resolveSingleSlideLayout(leftGroup, chooseTemplate(leftGroup, designProfile, "practiceBoard"), typography, designProfile);
    const rightResolved = resolveSingleSlideLayout(rightGroup, chooseTemplate(rightGroup, designProfile, "practiceBoard"), typography, designProfile);
    const leftOverflowPenalty = leftResolved.mergeSucceeded ? 0 : 200;
    const rightOverflowPenalty = rightResolved.mergeSucceeded ? 0 : 200;
    const balancePenalty = Math.abs(leftUnits.length - rightUnits.length) * 25 + Math.abs(leftUnits.length - Math.ceil(units.length / 2)) * 8;
    const score = leftOverflowPenalty + rightOverflowPenalty + balancePenalty;

    if (score < bestScore) {
      bestScore = score;
      bestSplitIndex = index;
    }
  }

  if (bestSplitIndex < 1) {
    bestSplitIndex = Math.ceil(units.length / 2);
  }

  const leftUnits = units.slice(0, bestSplitIndex).flat();
  const rightUnits = units.slice(bestSplitIndex).flat();
  const leftGroup = titleBlock ? [titleBlock, ...leftUnits] : leftUnits;
  const rightGroup = rightUnits;
  if (!leftGroup.length || !rightGroup.length) {
    return null;
  }

  return [leftGroup, rightGroup];
}

function mergeTitleOnlyPlannedSlides(plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult) {
  const merged: AiPlannedSlide[] = [];

  for (let index = 0; index < plannedSlides.length; index += 1) {
    const current = plannedSlides[index];
    const currentBlocks = blocksByIds(parseResult, current.blockIds);
    const currentIsTitleOnly = currentBlocks.length === 1 && currentBlocks[0]?.blockKind === "title";

    if (!currentIsTitleOnly || index === plannedSlides.length - 1) {
      merged.push(current);
      continue;
    }

    const next = plannedSlides[index + 1];
    const nextBlocks = blocksByIds(parseResult, next.blockIds);
    const nextStartsWithTitle = nextBlocks[0]?.blockKind === "title";
    const canMergeIntoNextTitle =
      currentBlocks[0]?.semanticRole === "stageTitle" &&
      nextStartsWithTitle &&
      !isStrongBoundary(nextBlocks[0]) &&
      nextBlocks[0]?.semanticRole !== "moduleTitle";

    if (nextStartsWithTitle && !canMergeIntoNextTitle) {
      merged.push(current);
      continue;
    }

    merged.push({
      ...next,
      titleBlockId: current.titleBlockId ?? currentBlocks[0].id,
      blockIds: sourceSequence([...currentBlocks, ...nextBlocks]),
      teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
      reason: [current.reason, next.reason, "Merged a title-only planned slide with its following content."]
        .filter(Boolean)
        .join(" ")
    });
    index += 1;
  }

  return merged;
}

function tableShape(block: SourceBlock) {
  return {
    rows: (block.table?.headers.length ? 1 : 0) + (block.table?.rows.length ?? 0),
    columns: Math.max(block.table?.headers.length ?? 0, ...(block.table?.rows ?? []).map((row) => row.length), 0)
  };
}

function isDenseTable(block: SourceBlock) {
  if (block.blockKind !== "table") {
    return false;
  }
  if (block.visualWeight === "heavy") {
    return true;
  }
  const shape = tableShape(block);
  return shape.rows >= 4 || shape.columns >= 4 || block.rawText.length >= 220;
}

function isVisualOnlyGroup(blocks: SourceBlock[]) {
  return blocks.length > 0 && blocks.every((block) => isVisualHeavy(block));
}

function isTextOnlyGroup(blocks: SourceBlock[]) {
  return blocks.length > 0 && blocks.every((block) => block.editableLevel === "text");
}

function groupSectionKeys(blocks: SourceBlock[]) {
  return new Set(blocks.flatMap((block) => [block.clusterId, block.parentSectionId, block.sectionTitle, block.groupHint].filter(Boolean) as string[]));
}

function groupsShareSemanticContext(left: SourceBlock[], right: SourceBlock[]) {
  const leftKeys = groupSectionKeys(left);
  const rightKeys = groupSectionKeys(right);
  return Array.from(leftKeys).some((key) => rightKeys.has(key));
}

function groupsAreConsecutive(left: SourceBlock[], right: SourceBlock[], parseResult: DocumentParseResult) {
  const leftMax = Math.max(...left.map((block) => block.order));
  const rightMin = Math.min(...right.map((block) => block.order));
  if (leftMax >= rightMin) {
    return false;
  }

  const candidateIds = new Set([...left, ...right].map((block) => block.id));
  const missingBetween = parseResult.blocks
    .filter((block) => block.visibility === "student")
    .filter((block) => block.order > leftMax && block.order < rightMin)
    .filter((block) => !candidateIds.has(block.id));
  return missingBetween.length === 0;
}

function shouldMergeAdjacentPlannedSlides(params: {
  left: SourceBlock[];
  right: SourceBlock[];
  parseResult: DocumentParseResult;
  typography: TypographyProfile;
  designProfile: DesignProfile;
}) {
  const left = [...params.left].sort((a, b) => a.order - b.order);
  const right = [...params.right].sort((a, b) => a.order - b.order);
  const rightFirst = right[0];
  if (!left.length || !right.length || !rightFirst) {
    return false;
  }
  if (isStrongBoundary(rightFirst)) {
    return false;
  }
  if (isStandaloneModuleTitle(rightFirst)) {
    return false;
  }
  if (isTopicStartTitle(rightFirst)) {
    return false;
  }
  if (!groupsAreConsecutive(left, right, params.parseResult)) {
    return false;
  }

  const combined = [...left, ...right];
  const resolved = resolveSingleSlideLayout(combined, chooseTemplate(combined, params.designProfile), params.typography, params.designProfile);
  if (!resolved.mergeSucceeded) {
    return false;
  }

  const rightIsImageOnly = right.length > 0 && right.every((block) => block.blockKind === "image");
  const rightIsSmallVisualOnly = isVisualOnlyGroup(right) && !right.some(isDenseTable) && right.length <= 1;
  const rightIsShortTextContinuation = isTextOnlyGroup(right) && right.every((block) => block.blockKind !== "title" && block.rawText.length <= 160);
  const rightStartsTaskHeading = isTaskBoundary(rightFirst);
  const rightStartsPromptHeading = rightFirst.semanticRole === "promptTitle" && rightFirst.blockKind === "title";
  const sameContext = groupsShareSemanticContext(left, right);
  const leftHasText = left.some((block) => block.editableLevel === "text");
  const leftIsDenseVisualOnly = isVisualOnlyGroup(left) && left.some(isDenseTable);

  if ((rightIsImageOnly || rightIsSmallVisualOnly) && leftHasText) {
    return true;
  }
  if (rightIsShortTextContinuation && sameContext) {
    return true;
  }
  if (rightStartsTaskHeading && sameContext && isTextOnlyGroup(left) && isTextOnlyGroup(right) && textCharCount(combined) <= 520) {
    return true;
  }
  if (rightStartsPromptHeading && sameContext && isTextOnlyGroup(left) && isTextOnlyGroup(right) && textCharCount(combined) <= 620) {
    return true;
  }
  if (sameContext && isTextOnlyGroup(left) && isTextOnlyGroup(right) && combined.length <= 5 && textCharCount(combined) <= 620) {
    return true;
  }
  if (leftIsDenseVisualOnly && rightFirst.blockKind === "title") {
    return false;
  }

  return false;
}

function mergeAdjacentPlannedSlidesByCapacity(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile,
  profile: PaginationProfile = "default"
) {
  const merged: AiPlannedSlide[] = [];
  let index = 0;

  while (index < plannedSlides.length) {
    let current = {
      ...plannedSlides[index],
      blockIds: [...plannedSlides[index].blockIds],
      teacherNoteIds: [...plannedSlides[index].teacherNoteIds]
    };
    let currentBlocks = blocksByIds(parseResult, current.blockIds);
    let didMerge = false;

    while (index + 1 < plannedSlides.length) {
      const next = plannedSlides[index + 1];
      const nextBlocks = blocksByIds(parseResult, next.blockIds);
      if (profile === "math" && nextBlocks.some((block) => isMathTeachingStageTitle(block) || isMathFormulaHeading(block))) {
        break;
      }
      if (
        !shouldMergeAdjacentPlannedSlides({
          left: currentBlocks,
          right: nextBlocks,
          parseResult,
          typography,
          designProfile
        })
      ) {
        break;
      }

      current = {
        ...current,
        titleBlockId: current.titleBlockId ?? next.titleBlockId,
        blockIds: sourceSequence([...currentBlocks, ...nextBlocks]),
        teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
        templateId: undefined,
        reason: [current.reason, next.reason, "Merged adjacent AI-planned slides after compact capacity review."]
          .filter(Boolean)
          .join(" ")
      };
      currentBlocks = blocksByIds(parseResult, current.blockIds);
      didMerge = true;
      index += 1;
    }

    merged.push(didMerge ? current : plannedSlides[index]);
    index += 1;
  }

  return merged;
}

function plannedSlidesPenalty(slides: SourceBlock[][], typography: TypographyProfile, designProfile: DesignProfile) {
  return slides.reduce((sum, slide) => sum + groupBalancePenalty(slide, typography, designProfile), 0) + slides.length * 5;
}

function rebuildPlannedSlidesFromGroups(
  groups: SourceBlock[][],
  sourceWindow: AiPlannedSlide[],
  reason: string
): AiPlannedSlide[] {
  const teacherNoteIds = Array.from(new Set(sourceWindow.flatMap((slide) => slide.teacherNoteIds)));
  const sourceReasons = sourceWindow.map((slide) => slide.reason).filter(Boolean).join(" ");

  return groups.map((group) => ({
    slideId: "",
    titleBlockId: group.find((block) => block.blockKind === "title")?.id,
    blockIds: group.map((block) => block.id),
    teacherNoteIds,
    templateId: undefined,
    reason: [sourceReasons, reason].filter(Boolean).join(" ")
  }));
}

function clonePlannedSlide(slide: AiPlannedSlide): AiPlannedSlide {
  return {
    ...slide,
    blockIds: [...slide.blockIds],
    teacherNoteIds: [...slide.teacherNoteIds]
  };
}

function mergePlannedSlidePair(left: AiPlannedSlide, right: AiPlannedSlide, parseResult: DocumentParseResult, reason: string): AiPlannedSlide {
  const blocks = blocksByIds(parseResult, [...left.blockIds, ...right.blockIds]);
  return {
    ...left,
    titleBlockId: left.titleBlockId ?? right.titleBlockId ?? blocks.find((block) => block.blockKind === "title")?.id,
    blockIds: blocks.map((block) => block.id),
    teacherNoteIds: Array.from(new Set([...left.teacherNoteIds, ...right.teacherNoteIds])),
    templateId: undefined,
    reason: [left.reason, right.reason, reason].filter(Boolean).join(" ")
  };
}

function mathGroupCanFit(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile) {
  return resolveSingleSlideLayout(blocks, chooseTemplate(blocks, designProfile), typography, designProfile).mergeSucceeded;
}

function repairMathTinyOperationalSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const slides = plannedSlides.map(clonePlannedSlide);
  for (let index = 0; index < slides.length; index += 1) {
    const blocks = blocksByIds(parseResult, slides[index].blockIds);
    if (!blocks.length || !blocks.every(isMathTinyOperationalNote)) {
      continue;
    }

    const previous = index > 0 ? slides[index - 1] : undefined;
    const next = index + 1 < slides.length ? slides[index + 1] : undefined;
    const previousBlocks = previous ? blocksByIds(parseResult, previous.blockIds) : [];
    const nextBlocks = next ? blocksByIds(parseResult, next.blockIds) : [];
    const previousCandidate = previous ? [...previousBlocks, ...blocks] : [];
    const nextCandidate = next ? [...blocks, ...nextBlocks] : [];
    const canMergePrevious = previous && mathGroupCanFit(previousCandidate, typography, designProfile) && !nextBlocks.some(isMathTeachingStageTitle);
    const canMergeNext = next && mathGroupCanFit(nextCandidate, typography, designProfile);

    if (canMergePrevious) {
      slides[index - 1] = mergePlannedSlidePair(previous, slides[index], parseResult, "Merged isolated math operational note into previous teaching slide.");
      slides.splice(index, 1);
      index = Math.max(-1, index - 2);
      continue;
    }
    if (canMergeNext) {
      slides[index] = mergePlannedSlidePair(slides[index], next, parseResult, "Merged isolated math operational note into next teaching slide.");
      slides.splice(index + 1, 1);
      index = Math.max(-1, index - 1);
    }
  }
  return slides;
}

function splitMathMixedStageSlides(plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult) {
  return plannedSlides.flatMap((slide) => {
    const blocks = blocksByIds(parseResult, slide.blockIds);
    const splitIndex = blocks.findIndex((block, index) => index > 0 && (isMathEvaluationStageTitle(block) || isMathBoardTitle(block)));
    if (splitIndex <= 0) {
      return [slide];
    }

    const left = blocks.slice(0, splitIndex);
    const right = blocks.slice(splitIndex);
    if (isMathTransitionOnlyGroup(left) || !right.length) {
      return [slide];
    }

    return rebuildPlannedSlidesFromGroups([left, right], [slide], "Split math teaching stages so trailing activity notes do not mix with the next stage.");
  });
}

function repairMathTrailingFormulaFragments(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const slides = plannedSlides.map(clonePlannedSlide);
  for (let index = 1; index < slides.length; index += 1) {
    const blocks = blocksByIds(parseResult, slides[index].blockIds);
    if (blocks.length === 0 || blocks.length > 2 || !blocks.every((block) => isMathFormulaLikeBlock(block) || isMathTinyOperationalNote(block))) {
      continue;
    }
    const previous = slides[index - 1];
    const previousBlocks = blocksByIds(parseResult, previous.blockIds);
    if (!previousBlocks.some((block) => isMathFormulaLikeBlock(block) || isMathFormulaHeading(block))) {
      continue;
    }
    const candidate = [...previousBlocks, ...blocks];
    if (!mathGroupCanFit(candidate, typography, designProfile)) {
      continue;
    }
    slides[index - 1] = mergePlannedSlidePair(previous, slides[index], parseResult, "Merged trailing math formula fragment into previous formula slide.");
    slides.splice(index, 1);
    index -= 1;
  }
  return slides;
}

function repairMathClassroomRhythmSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  let repaired = splitMathMixedStageSlides(plannedSlides, parseResult);
  repaired = repairMathTinyOperationalSlides(repaired, parseResult, typography, designProfile);
  repaired = repairMathTrailingFormulaFragments(repaired, parseResult, typography, designProfile);
  repaired = splitMathMixedStageSlides(repaired, parseResult);
  return repaired;
}

function findLeadingTitleBodyBundleEnd(blocks: SourceBlock[]) {
  if (!blocks.length || !isShortPromptLikeTitle(blocks[0])) {
    return -1;
  }
  let sawBody = false;
  let endIndex = 0;
  for (let index = 1; index < blocks.length; index += 1) {
    const block = blocks[index];
    if (!block || isStrongBoundary(block) || block.blockKind === "title") {
      break;
    }
    endIndex = index;
    sawBody = true;
    if (block.blockKind === "list" || block.blockKind === "table" || block.editableLevel === "bitmap" || block.blockKind === "image") {
      break;
    }
  }
  return sawBody ? endIndex : -1;
}

function findLeadingBodyRunEnd(blocks: SourceBlock[]) {
  let sawBody = false;
  let endIndex = -1;
  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index];
    if (!block || isStrongBoundary(block)) {
      break;
    }
    if (
      block.blockKind === "title" &&
      (block.headingLevel <= 2 || block.topicStart || block.semanticRole === "summaryTitle" || block.semanticRole === "stageTitle")
    ) {
      break;
    }
    endIndex = index;
    sawBody = true;
    if (block.blockKind === "list" || block.blockKind === "table" || block.editableLevel === "bitmap" || block.blockKind === "image") {
      break;
    }
  }
  return sawBody ? endIndex : -1;
}

function repairSparseTitleShellSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = plannedSlides.map((slide) => ({
    ...slide,
    blockIds: [...slide.blockIds],
    teacherNoteIds: [...slide.teacherNoteIds]
  }));

  for (let index = 0; index < repaired.length - 1; index += 1) {
    const currentBlocks = blocksByIds(parseResult, repaired[index].blockIds);
    const nextBlocks = blocksByIds(parseResult, repaired[index + 1].blockIds);
    if (!isSparseTitleShellGroup(currentBlocks, typography, designProfile) || nextBlocks.length === 0) {
      continue;
    }

    const bodyRunEnd = findLeadingBodyRunEnd(nextBlocks);
    if (bodyRunEnd < 0) {
      continue;
    }

    const candidateBundle = [...currentBlocks, ...nextBlocks.slice(0, bodyRunEnd + 1)];
    const resolved = resolveSingleSlideLayout(candidateBundle, chooseTemplate(candidateBundle, designProfile), typography, designProfile);
    if (!resolved.mergeSucceeded) {
      continue;
    }

    repaired[index].blockIds = candidateBundle.map((block) => block.id);
    repaired[index].titleBlockId = currentBlocks.find((block) => block.blockKind === "title")?.id;
    repaired[index].templateId = undefined;
    repaired[index].reason = [repaired[index].reason, "Pulled the first body run into a sparse title shell."]
      .filter(Boolean)
      .join(" ");
    repaired[index].teacherNoteIds = Array.from(new Set([...repaired[index].teacherNoteIds, ...repaired[index + 1].teacherNoteIds]));

    repaired[index + 1].blockIds = nextBlocks.slice(bodyRunEnd + 1).map((block) => block.id);
    repaired[index + 1].titleBlockId = nextBlocks.slice(bodyRunEnd + 1).find((block) => block.blockKind === "title")?.id;
  }

  return repaired.filter((slide) => slide.blockIds.length > 0);
}

function repairLeadingOrphanPromptTitleSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = plannedSlides.map((slide) => ({
    ...slide,
    blockIds: [...slide.blockIds],
    teacherNoteIds: [...slide.teacherNoteIds]
  }));

  for (let index = 0; index < repaired.length - 1; index += 1) {
    const currentBlocks = blocksByIds(parseResult, repaired[index].blockIds);
    const nextBlocks = blocksByIds(parseResult, repaired[index + 1].blockIds);
    if (currentBlocks.length !== 1 || !isShortPromptLikeTitle(currentBlocks[0]) || nextBlocks.length === 0) {
      continue;
    }

    const bundleEnd = findLeadingTitleBodyBundleEnd(nextBlocks);
    if (bundleEnd < 0) {
      continue;
    }

    const candidateBundle = [currentBlocks[0], ...nextBlocks.slice(0, bundleEnd + 1)];
    const resolved = resolveSingleSlideLayout(candidateBundle, chooseTemplate(candidateBundle, designProfile), typography, designProfile);
    if (!resolved.mergeSucceeded) {
      continue;
    }

    repaired[index].blockIds = candidateBundle.map((block) => block.id);
    repaired[index].titleBlockId = currentBlocks[0].id;
    repaired[index].templateId = undefined;
    repaired[index].reason = [repaired[index].reason, "Merged leading prompt title with its own first body unit."]
      .filter(Boolean)
      .join(" ");
    repaired[index].teacherNoteIds = Array.from(new Set([...repaired[index].teacherNoteIds, ...repaired[index + 1].teacherNoteIds]));

    repaired[index + 1].blockIds = nextBlocks.slice(bundleEnd + 1).map((block) => block.id);
    repaired[index + 1].titleBlockId = nextBlocks.slice(bundleEnd + 1).find((block) => block.blockKind === "title")?.id;
  }

  return repaired.filter((slide) => slide.blockIds.length > 0);
}

function repairTrailingOrphanPromptTitleSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = plannedSlides.map((slide) => ({
    ...slide,
    blockIds: [...slide.blockIds],
    teacherNoteIds: [...slide.teacherNoteIds]
  }));

  for (let index = 0; index < repaired.length - 1; index += 1) {
    const currentBlocks = blocksByIds(parseResult, repaired[index].blockIds);
    const nextBlocks = blocksByIds(parseResult, repaired[index + 1].blockIds);
    const trailingTitle = currentBlocks[currentBlocks.length - 1];
    if (!trailingTitle || !isShortPromptLikeTitle(trailingTitle) || nextBlocks.length === 0) {
      continue;
    }
    const bundleEnd = findLeadingTitleBodyBundleEnd([trailingTitle, ...nextBlocks]);
    if (bundleEnd <= 0) {
      continue;
    }

    const movedBodyBlocks = nextBlocks.slice(0, bundleEnd);
    const candidateBundle = [trailingTitle, ...movedBodyBlocks];
    const resolved = resolveSingleSlideLayout(candidateBundle, chooseTemplate(candidateBundle, designProfile), typography, designProfile);
    if (!resolved.mergeSucceeded) {
      continue;
    }

    if (currentBlocks.length === 1) {
      repaired[index].blockIds = candidateBundle.map((block) => block.id);
      repaired[index].titleBlockId = trailingTitle.id;
      repaired[index].templateId = undefined;
      repaired[index].reason = [repaired[index].reason, "Pulled the first body unit back to keep a prompt title off a standalone slide."]
        .filter(Boolean)
        .join(" ");
      repaired[index + 1].blockIds = nextBlocks.slice(bundleEnd).map((block) => block.id);
      repaired[index + 1].titleBlockId = nextBlocks.slice(bundleEnd).find((block) => block.blockKind === "title")?.id;
    } else {
      repaired[index].blockIds = currentBlocks.slice(0, -1).map((block) => block.id);
      repaired[index + 1].blockIds = [...candidateBundle, ...nextBlocks.slice(bundleEnd)].map((block) => block.id);
      repaired[index + 1].titleBlockId = trailingTitle.id;
      repaired[index + 1].templateId = undefined;
      repaired[index + 1].reason = [repaired[index + 1].reason, "Moved orphan prompt title forward with its own first body unit."]
        .filter(Boolean)
        .join(" ");
      repaired[index + 1].teacherNoteIds = Array.from(new Set([...repaired[index].teacherNoteIds, ...repaired[index + 1].teacherNoteIds]));
    }
  }

  return repaired.filter((slide) => slide.blockIds.length > 0);
}

function rebalanceSparsePlannedSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile,
  titleShellOnly = false
) {
  const rebalanced: AiPlannedSlide[] = [];
  let index = 0;

  while (index < plannedSlides.length) {
    const current = plannedSlides[index];
    const currentBlocks = blocksByIds(parseResult, current.blockIds);
    const isSparseTitleShell = isSparseTitleShellGroup(currentBlocks, typography, designProfile);
    if (titleShellOnly && !isSparseTitleShell) {
      rebalanced.push(current);
      index += 1;
      continue;
    }
    if (
      (!isTitleOnlyGroup(currentBlocks) && !isSparseTitleShell) ||
      index >= plannedSlides.length - 1
    ) {
      rebalanced.push(current);
      index += 1;
      continue;
    }

    const windowSlides: AiPlannedSlide[] = [current];
    let endExclusive = index + 1;
    let sawContent = false;

    while (endExclusive < plannedSlides.length && windowSlides.length < 3) {
      const slide = plannedSlides[endExclusive];
      const blocks = blocksByIds(parseResult, slide.blockIds);
      windowSlides.push(slide);
      endExclusive += 1;
      if (blocks.some((block) => block.blockKind !== "title")) {
        sawContent = true;
        break;
      }
    }

    if (!sawContent) {
      rebalanced.push(current);
      index += 1;
      continue;
    }

    const originalGroups = windowSlides.map((slide) => blocksByIds(parseResult, slide.blockIds));
    const originalPenalty = plannedSlidesPenalty(originalGroups, typography, designProfile);
    const combinedBlocks = sourceSequence(originalGroups.flat()).map((id) => parseResult.blocks.find((block) => block.id === id)).filter((block): block is SourceBlock => Boolean(block));
    const reflowedGroups = splitBlocksPreservingOrder(combinedBlocks, typography, designProfile);
    const reflowedPenalty = plannedSlidesPenalty(reflowedGroups, typography, designProfile);

    if (reflowedGroups.length > 0 && reflowedPenalty + 15 < originalPenalty) {
      rebalanced.push(
        ...rebuildPlannedSlidesFromGroups(
          reflowedGroups,
          windowSlides,
          "Rebalanced sparse title/header slides with following content for denser, more coherent pagination."
        )
      );
      index = endExclusive;
      continue;
    }

    rebalanced.push(current);
    index += 1;
  }

  return rebalanced;
}

function finalizePlannedSlides(params: {
  plannedSlides: AiPlannedSlide[];
  parseResult: DocumentParseResult;
  typography: TypographyProfile;
  designProfile: DesignProfile;
  preserveAiBoundaries: boolean;
  profile?: PaginationProfile;
}) {
  const profile = params.profile ?? "default";
  if (params.preserveAiBoundaries) {
    let preserved = normalizePlannedSlides({ slides: params.plannedSlides, warnings: [] }, params.parseResult);
    preserved = repairSparseTitleShellSlides(preserved, params.parseResult, params.typography, params.designProfile);
    preserved = repairTrailingOrphanPromptTitleSlides(preserved, params.parseResult, params.typography, params.designProfile);
    preserved = repairLeadingOrphanPromptTitleSlides(preserved, params.parseResult, params.typography, params.designProfile);
    if (profile === "math") {
      preserved = repairMathClassroomRhythmSlides(preserved, params.parseResult, params.typography, params.designProfile);
    }
    return preserved;
  }

  let finalized = mergeTitleOnlyPlannedSlides(params.plannedSlides, params.parseResult);
  finalized = repairSparseTitleShellSlides(finalized, params.parseResult, params.typography, params.designProfile);
  finalized = repairTrailingOrphanPromptTitleSlides(finalized, params.parseResult, params.typography, params.designProfile);
  finalized = repairLeadingOrphanPromptTitleSlides(finalized, params.parseResult, params.typography, params.designProfile);
  finalized = rebalanceSparsePlannedSlides(finalized, params.parseResult, params.typography, params.designProfile);
  finalized = mergeAdjacentPlannedSlidesByCapacity(finalized, params.parseResult, params.typography, params.designProfile, profile);
  finalized = repairTrailingOrphanPromptTitleSlides(finalized, params.parseResult, params.typography, params.designProfile);
  finalized = repairLeadingOrphanPromptTitleSlides(finalized, params.parseResult, params.typography, params.designProfile);
  finalized = repairSparseTitleShellSlides(finalized, params.parseResult, params.typography, params.designProfile);
  finalized = rebalanceSparsePlannedSlides(
    finalized,
    params.parseResult,
    params.typography,
    params.designProfile
  );
  if (profile === "math") {
    finalized = repairMathClassroomRhythmSlides(finalized, params.parseResult, params.typography, params.designProfile);
  }
  return finalized;
}

function orderPlacementsBySource(placements: Placement[], blocks: SourceBlock[]) {
  const orderMap = new Map(blocks.map((block) => [block.id, block.order]));
  return [...placements].sort((left, right) => (orderMap.get(left.blockId) ?? 0) - (orderMap.get(right.blockId) ?? 0));
}

function deterministicGroupedSlides(parseResult: DocumentParseResult, typography: TypographyProfile, designProfile: DesignProfile, profile: PaginationProfile = "default"): AiPagePlan {
  return {
    slides: parseResult.pages.flatMap((page) => {
      const pageBlocks = blocksForPage(parseResult, page.pageNumber);
      const notes = teacherNoteBlocks(pageBlocks).map((block) => block.id);
      return splitBlocksPreservingOrder(studentBlocks(pageBlocks), typography, designProfile, profile).map((group) => ({
        slideId: "",
        titleBlockId: group.find((block) => block.blockKind === "title")?.id,
        blockIds: group.map((block) => block.id),
        teacherNoteIds: notes.filter((id) => {
          const note = pageBlocks.find((block) => block.id === id);
          const noteSection = note?.parentSectionId ?? note?.sectionTitle;
          const groupSectionIds = new Set(group.flatMap((block) => [block.id, block.parentSectionId, block.sectionTitle].filter(Boolean)));
          return !noteSection || groupSectionIds.has(noteSection);
        }),
        reason: "Semantic fallback keeps sections together and splits only after compact single-slide layout fails."
      }));
    }),
    warnings: ["Used semantic deterministic grouping."]
  };
}

function expandChunkSlidesToBlockSlides(
  pagePlan: AiPagePlan,
  parseResult: DocumentParseResult,
  profile: PaginationProfile = "default",
  outlineProfile?: DocumentOutlineProfile
): AiPagePlan {
  const chunks = buildSemanticChunks(parseResult, profile, outlineProfile);
  const chunkMap = new Map(chunks.map((chunk) => [chunk.id, chunk]));

  return {
    ...pagePlan,
    slides: pagePlan.slides.map((slide) => {
      if (!slide.chunkIds?.length) {
        return slide;
      }

      const chunkBlocks = slide.chunkIds.flatMap((chunkId) => chunkMap.get(chunkId)?.blockIds ?? []);
      const expandedBlockIds = Array.from(new Set(chunkBlocks));
      const titleBlockId =
        slide.titleBlockId ??
        slide.chunkIds
          .map((chunkId) => chunkMap.get(chunkId)?.titleBlockId)
          .find((value): value is string => Boolean(value));

      return {
        ...slide,
        titleBlockId,
        blockIds: expandedBlockIds
      };
    })
  };
}

function validateAiPagePlan(pagePlan: AiPagePlan, parseResult: DocumentParseResult) {
  const knownIds = new Set(parseResult.blocks.map((block) => block.id));
  const studentIds = parseResult.blocks.filter((block) => block.visibility === "student").map((block) => block.id);
  const bodyIds = pagePlan.slides.flatMap((slide) => slide.blockIds);
  const noteIds = pagePlan.slides.flatMap((slide) => slide.teacherNoteIds);
  const allIds = [...bodyIds, ...noteIds];
  const unknownIds = allIds.filter((id) => !knownIds.has(id));
  const duplicateIds = Array.from(new Set(bodyIds.filter((id, index) => bodyIds.indexOf(id) !== index)));
  const missingIds = studentIds.filter((id) => !bodyIds.includes(id));
  const teacherNotesInBody = bodyIds.filter((id) => parseResult.blocks.find((block) => block.id === id)?.visibility === "teacherNote");
  const emptySlides = pagePlan.slides.filter((slide) => slide.blockIds.length === 0).length;
  const outOfOrderSlides = pagePlan.slides.filter((slide) => {
    const orders = slide.blockIds
      .map((id) => parseResult.blocks.find((block) => block.id === id)?.order)
      .filter((value): value is number => typeof value === "number");
    return orders.some((value, index) => index > 0 && value < orders[index - 1]);
  });
  const bodyOrder = bodyIds
    .map((id) => parseResult.blocks.find((block) => block.id === id)?.order)
    .filter((value): value is number => typeof value === "number");
  const globalOutOfOrder = bodyOrder.some((value, index) => index > 0 && value < bodyOrder[index - 1]);

  return {
    valid:
      unknownIds.length === 0 &&
      duplicateIds.length === 0 &&
      missingIds.length === 0 &&
      teacherNotesInBody.length === 0 &&
      emptySlides === 0 &&
      outOfOrderSlides.length === 0 &&
      !globalOutOfOrder,
    unknownIds,
    duplicateIds,
    missingIds,
    teacherNotesInBody,
    emptySlides,
    outOfOrderSlides: outOfOrderSlides.map((slide) => slide.slideId || slide.blockIds.join(",")),
    globalOutOfOrder
  };
}

function sortBlockIdsBySourceOrder(blockIds: string[], parseResult: DocumentParseResult) {
  return [...blockIds].sort((left, right) => {
    const leftBlock = parseResult.blocks.find((block) => block.id === left);
    const rightBlock = parseResult.blocks.find((block) => block.id === right);
    return (leftBlock?.order ?? 0) - (rightBlock?.order ?? 0);
  });
}

function normalizeAndDeduplicateAiPagePlan(pagePlan: AiPagePlan, parseResult: DocumentParseResult) {
  const studentIds = new Set(parseResult.blocks.filter((block) => block.visibility === "student").map((block) => block.id));
  const seenBodyIds = new Set<string>();
  let duplicateRemovals = 0;
  let reorderedSlides = 0;
  let emptiedSlides = 0;
  const slides: AiPlannedSlide[] = [];

  for (const slide of pagePlan.slides) {
    const originalIds = slide.blockIds.filter((id) => studentIds.has(id));
    const orderedIds = sortBlockIdsBySourceOrder(originalIds, parseResult);
    const deduplicatedIds: string[] = [];

    for (const id of orderedIds) {
      if (seenBodyIds.has(id)) {
        duplicateRemovals += 1;
        continue;
      }
      seenBodyIds.add(id);
      deduplicatedIds.push(id);
    }

    const reordered =
      originalIds.length !== deduplicatedIds.length || originalIds.some((id, index) => deduplicatedIds[index] !== id);

    if (deduplicatedIds.length === 0) {
      emptiedSlides += 1;
      continue;
    }

    if (reordered) {
      reorderedSlides += 1;
    }

    const nextTitleBlockId =
      slide.titleBlockId && deduplicatedIds.includes(slide.titleBlockId)
        ? slide.titleBlockId
        : deduplicatedIds.find((id) => parseResult.blocks.find((block) => block.id === id)?.blockKind === "title");

    slides.push({
      ...slide,
      titleBlockId: nextTitleBlockId,
      blockIds: deduplicatedIds,
      teacherNoteIds: [...slide.teacherNoteIds]
    });
  }

  const warnings = [...pagePlan.warnings];
  if (duplicateRemovals > 0) {
    warnings.push(`Auto-repaired AI plan by removing ${duplicateRemovals} duplicate student block placements.`);
  }
  if (reorderedSlides > 0) {
    warnings.push(`Auto-repaired AI plan by restoring source order on ${reorderedSlides} slide(s).`);
  }
  if (emptiedSlides > 0) {
    warnings.push(`Auto-repaired AI plan by dropping ${emptiedSlides} empty slide(s) after deduplication.`);
  }

  return {
    slides,
    warnings
  };
}

function repairMissingAiPagePlan(pagePlan: AiPagePlan, parseResult: DocumentParseResult) {
  const studentSourceBlocks = parseResult.blocks.filter((block) => block.visibility === "student");
  const assignedIds = new Set(pagePlan.slides.flatMap((slide) => slide.blockIds));
  const missingBlocks = studentSourceBlocks.filter((block) => !assignedIds.has(block.id));
  if (missingBlocks.length === 0) {
    return pagePlan;
  }

  const repairedSlides = pagePlan.slides.map((slide) => ({
    ...slide,
    blockIds: [...slide.blockIds],
    teacherNoteIds: [...slide.teacherNoteIds]
  }));

  for (const missingBlock of missingBlocks) {
    const targetSlide =
      repairedSlides.find((slide) =>
        slide.blockIds.some((id) => {
          const placed = parseResult.blocks.find((block) => block.id === id);
          return placed?.sectionTitle && missingBlock.sectionTitle && placed.sectionTitle === missingBlock.sectionTitle;
        })
      ) ??
      repairedSlides.find((slide) =>
        slide.blockIds.some((id) => {
          const placed = parseResult.blocks.find((block) => block.id === id);
          return placed?.sourcePage === missingBlock.sourcePage;
        })
      ) ??
      repairedSlides[repairedSlides.length - 1];

    if (!targetSlide) {
      repairedSlides.push({
        slideId: "",
        titleBlockId: missingBlock.blockKind === "title" ? missingBlock.id : missingBlock.parentSectionId,
        blockIds: [missingBlock.id],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "Repaired AI plan by appending omitted student block."
      });
      continue;
    }

    targetSlide.blockIds.push(missingBlock.id);
    targetSlide.blockIds = sortBlockIdsBySourceOrder(targetSlide.blockIds, parseResult);
  }

  return {
    slides: repairedSlides,
    warnings: [...pagePlan.warnings, `Auto-repaired AI plan by reinserting ${missingBlocks.length} omitted student blocks.`]
  };
}

function repairAiPagePlan(pagePlan: AiPagePlan, parseResult: DocumentParseResult) {
  const normalizedPlan = normalizeAndDeduplicateAiPagePlan(pagePlan, parseResult);
  return repairMissingAiPagePlan(normalizedPlan, parseResult);
}

function normalizePlannedSlides(pagePlan: AiPagePlan, parseResult: DocumentParseResult): AiPlannedSlide[] {
  const knownStudentIds = new Set(parseResult.blocks.filter((block) => block.visibility === "student").map((block) => block.id));
  const knownTeacherNoteIds = new Set(parseResult.blocks.filter((block) => block.visibility === "teacherNote").map((block) => block.id));
  return pagePlan.slides
    .map((slide) => ({
      ...slide,
      chunkIds: slide.chunkIds ?? [],
      blockIds: slide.blockIds.filter((id) => knownStudentIds.has(id)),
      teacherNoteIds: slide.teacherNoteIds.filter((id) => knownTeacherNoteIds.has(id))
    }))
    .filter((slide) => slide.blockIds.length > 0);
}

function relatedTeacherNotesForGroup(parseResult: DocumentParseResult, plannedSlide: AiPlannedSlide, group: SourceBlock[]) {
  const explicit = plannedSlide.teacherNoteIds.filter((id) => parseResult.blocks.some((block) => block.id === id && block.visibility === "teacherNote"));
  const groupKeys = new Set(group.flatMap((block) => [block.id, block.parentSectionId, block.sectionTitle].filter(Boolean) as string[]));
  const inferred = parseResult.blocks
    .filter((block) => block.visibility === "teacherNote")
    .filter((block) => {
      const noteKeys = [block.parentSectionId, block.sectionTitle].filter(Boolean) as string[];
      return noteKeys.length > 0 && noteKeys.some((key) => groupKeys.has(key));
    })
    .map((block) => block.id);
  return Array.from(new Set([...explicit, ...inferred]));
}

function validatePlan(plan: LayoutPlan, parseResult: DocumentParseResult): LayoutValidation {
  const errors: string[] = [];
  const warnings: string[] = [];
  const orderViolations: string[] = [];
  const fontConsistencyViolations: string[] = [];
  const paginationReasons: string[] = [];
  const knownBlockIds = new Set(parseResult.blocks.map((block) => block.id));
  const expectedBodyFont = plan.typography.bodyFontPt;

  for (const slide of plan.slides) {
    const usedOnSlide = new Set<string>();
    for (const placement of slide.placements) {
      if (!knownBlockIds.has(placement.blockId)) {
        errors.push(`Unknown block in layout: ${placement.blockId}`);
      }
      if (usedOnSlide.has(placement.blockId)) {
        warnings.push(`Duplicate placement on slide ${slide.slideId}: ${placement.blockId}`);
      }
      usedOnSlide.add(placement.blockId);
      const { x, y, w, h } = placement.frame;
      if (x + w > 1.001 || y + h > 1.001) {
        errors.push(`Placement out of bounds on slide ${slide.slideId}: ${placement.blockId}`);
      }
    }

    if (slide.sourceSequence.join(",") !== slide.placementSequence.join(",")) {
      orderViolations.push(`Reading order mismatch on slide ${slide.slideId}`);
    }
    if (slide.bodyFontPt !== expectedBodyFont || !slide.fontConsistencyPreserved) {
      fontConsistencyViolations.push(`Font consistency mismatch on slide ${slide.slideId}`);
    }
    if (slide.splitReason) {
      paginationReasons.push(`${slide.slideId}:${slide.splitReason}`);
    }
  }

  return {
    valid: errors.length === 0,
    warnings,
    orderViolations,
    fontConsistencyViolations,
    paginationReasons,
    errors
  };
}

function buildFidelityReport(plan: LayoutPlan, parseResult: DocumentParseResult): FidelityReport {
  const placedBlockIds = plan.slides.flatMap((slide) => slide.placements.map((placement) => placement.blockId));
  const studentIds = parseResult.blocks.filter((block) => block.visibility === "student").map((block) => block.id);
  const teacherNoteIds = parseResult.blocks.filter((block) => block.visibility === "teacherNote").map((block) => block.id);
  const ignoredBlockIds = parseResult.blocks.filter((block) => block.visibility === "ignore").map((block) => block.id);
  const preservedTeacherNoteIds = Array.from(new Set(plan.slides.flatMap((slide) => slide.teacherNoteIds)));
  const duplicateBlockIds = Array.from(new Set(placedBlockIds.filter((id, index) => placedBlockIds.indexOf(id) !== index)));
  const missingBlockIds = studentIds.filter((id) => !placedBlockIds.includes(id));
  const orderViolations = plan.slides
    .filter((slide) => slide.sourceSequence.join(",") !== slide.placementSequence.join(","))
    .map((slide) => ({
      slideId: slide.slideId,
      expected: slide.sourceSequence,
      actual: slide.placementSequence
    }));

  return {
    totalBlocks: parseResult.blocks.length,
    totalStudentBlocks: studentIds.length,
    totalTeacherNoteBlocks: teacherNoteIds.length,
    readingOrderPreserved: orderViolations.length === 0,
    fontConsistencyPreserved: plan.slides.every((slide) => slide.fontConsistencyPreserved),
    orderViolations,
    mergeStats: plan.mergeStats,
    placedBlockIds,
    studentPlacedBlockIds: placedBlockIds.filter((id) => studentIds.includes(id)),
    teacherNoteBlockIds: preservedTeacherNoteIds,
    ignoredBlockIds,
    missingBlockIds,
    duplicateBlockIds,
    slides: plan.slides.map((slide) => {
      const slideBlockIds = slide.placements.map((placement) => placement.blockId);
      return {
        slideId: slide.slideId,
        editableTextBlockIds: slideBlockIds.filter((id) => parseResult.blocks.find((block) => block.id === id)?.editableLevel === "text"),
        editableTableBlockIds: slideBlockIds.filter((id) => parseResult.blocks.find((block) => block.id === id)?.editableLevel === "table"),
        bitmapBlockIds: slideBlockIds.filter((id) => parseResult.blocks.find((block) => block.id === id)?.editableLevel === "bitmap"),
        teacherNoteBlockIds: slide.teacherNoteIds,
        missingBlockIds: [],
        duplicateBlockIds: Array.from(new Set(slideBlockIds.filter((id, index) => slideBlockIds.indexOf(id) !== index))),
        splitReason: slide.splitReason,
        mergeReason: slide.mergeReason,
        semanticRoles: slide.semanticRoles
      };
    })
  };
}

export async function buildLayoutPlan(params: {
  parseResult: DocumentParseResult;
  request: GenerateRequest;
  logger: TaskLogger;
}) {
  const outlineResult = await buildDocumentOutlineProfileWithModel({
    layoutModel: params.request.layoutModel,
    providerCredentials: params.request.providerCredentials,
    logger: params.logger,
    parseResult: params.parseResult
  });
  const outlineProfile = outlineResult.profile;
  const parseResult = applyDocumentOutlineProfile(params.parseResult, outlineProfile);
  const slides: LayoutSlide[] = [];
  const typography = buildTypographyProfile(params.request);
  const mergeStats = createMergeStats();
  let overflowHandled = false;
  let fallbackUsed = false;
  let paginationSource: LayoutPlan["paginationSource"] = "deterministic";
  let aiPaginationAccepted = false;
  let aiPaginationFallbackReason: string | undefined;
  let order = 1;
  const paginationProfile: PaginationProfile = isMathProfileSubject(params.request.subject) ? "math" : "default";

  params.logger.info("page-planner", "Starting semantic page planning.", {
    blockCount: parseResult.blocks.length,
    layoutModel: params.request.layoutModel,
    outlineSource: outlineResult.usedModel ? "ai" : "deterministic",
    outlineFallbackReason: outlineResult.fallbackReason
  });

  const aiPlanResult = await planSlidesWithModel({
    layoutModel: params.request.layoutModel,
    providerCredentials: params.request.providerCredentials,
    logger: params.logger,
    parseResult,
    subject: params.request.subject,
    outlineProfile
  });
  const expandedAiPagePlan = expandChunkSlidesToBlockSlides(aiPlanResult.pagePlan, parseResult, paginationProfile, outlineProfile);
  let pagePlan = {
    ...expandedAiPagePlan,
    slides: normalizePlannedSlides(expandedAiPagePlan, parseResult)
  };
  let aiValidation = validateAiPagePlan(pagePlan, parseResult);
  const maxRepairableMissing = Math.max(8, Math.ceil(aiValidation.missingIds.length * 0.2));

  const canRepairAiPlan =
    aiValidation.unknownIds.length === 0 &&
    aiValidation.teacherNotesInBody.length === 0 &&
    (aiValidation.duplicateIds.length > 0 ||
      aiValidation.emptySlides > 0 ||
      aiValidation.outOfOrderSlides.length > 0 ||
      aiValidation.globalOutOfOrder ||
      (aiValidation.missingIds.length > 0 && aiValidation.missingIds.length <= maxRepairableMissing));

  if (canRepairAiPlan) {
    params.logger.warn("page-planner", "AI page plan drifted from source fidelity; attempting automatic repair.", {
      duplicateIds: aiValidation.duplicateIds,
      missingIds: aiValidation.missingIds
    });
    pagePlan = repairAiPagePlan(pagePlan, parseResult);
    aiValidation = validateAiPagePlan(pagePlan, parseResult);
  }

  if (!aiValidation.valid) {
    params.logger.warn("page-planner", "AI page plan failed source-fidelity validation; falling back to deterministic grouping.", {
      unknownIds: aiValidation.unknownIds,
      duplicateIds: aiValidation.duplicateIds,
      missingIds: aiValidation.missingIds,
      teacherNotesInBody: aiValidation.teacherNotesInBody,
      emptySlides: aiValidation.emptySlides,
      outOfOrderSlides: aiValidation.outOfOrderSlides,
      globalOutOfOrder: aiValidation.globalOutOfOrder
    });
    pagePlan = deterministicGroupedSlides(parseResult, typography, params.request.designProfile, paginationProfile);
    fallbackUsed = true;
    paginationSource = "deterministic";
    aiPaginationAccepted = false;
    aiPaginationFallbackReason = aiPlanResult.fallbackReason ?? "validation_failed";
  } else {
    params.logger.info("page-planner", aiPlanResult.usedModel ? "AI page plan accepted." : "Deterministic page plan selected.", {
      slideCount: pagePlan.slides.length,
      fallbackReason: aiPlanResult.fallbackReason
    });
    fallbackUsed = fallbackUsed || !aiPlanResult.usedModel;
    paginationSource = aiPlanResult.usedModel ? "ai" : "deterministic";
    aiPaginationAccepted = aiPlanResult.usedModel;
    aiPaginationFallbackReason = aiPlanResult.usedModel ? undefined : aiPlanResult.fallbackReason;
  }

  const plannedSlides = finalizePlannedSlides({
    plannedSlides: normalizePlannedSlides(pagePlan, parseResult),
    parseResult,
    typography,
    designProfile: params.request.designProfile,
    preserveAiBoundaries: aiPlanResult.usedModel && !fallbackUsed,
    profile: paginationProfile
  });
  for (const plannedSlide of plannedSlides) {
    const group = blocksByIds(parseResult, plannedSlide.blockIds);
    if (group.length === 0) {
      continue;
    }
    const plannedCandidates = candidateTemplates(group, params.request.designProfile);
    const plannedTemplate =
      plannedSlide.templateId && plannedCandidates.includes(normalizeTemplateId(plannedSlide.templateId))
        ? normalizeTemplateId(plannedSlide.templateId)
        : undefined;
    const mergeFirstTemplate = chooseTemplate(group, params.request.designProfile, plannedTemplate ?? deterministicTemplate(group, params.request.designProfile));
    const mergeFirstAttempt = resolveSingleSlideLayout(group, mergeFirstTemplate, typography, params.request.designProfile);
    const shouldPreserveAcceptedAiGroup = aiPlanResult.usedModel && !fallbackUsed && mergeFirstAttempt.mergeSucceeded;
    const candidateGroupPages =
      shouldPreserveAcceptedAiGroup ? [group] : splitGroupForLayout(group, typography, params.request.designProfile, paginationProfile);
    if (candidateGroupPages.length > 1) {
      overflowHandled = true;
    }

    mergeStats.attempted += 1;
    if (candidateGroupPages.length === 1 && mergeFirstAttempt.mergeSucceeded) {
      mergeStats.succeeded += 1;
    } else if (mergeFirstAttempt.splitReason === "split_due_to_font_floor") {
      mergeStats.splitDueToFontFloor += 1;
    } else if (mergeFirstAttempt.splitReason === "split_due_to_visual_min_size") {
      mergeStats.splitDueToVisualMinSize += 1;
    } else if (mergeFirstAttempt.splitReason === "split_due_to_true_overflow") {
      mergeStats.splitDueToTrueOverflow += 1;
    }

    for (const pageBlocks of candidateGroupPages) {
      const teacherNoteIds = relatedTeacherNotesForGroup(parseResult, plannedSlide, pageBlocks);
      const sourcePages = Array.from(new Set(pageBlocks.map((block) => block.sourcePage)));
      const candidates = candidateTemplates(pageBlocks, params.request.designProfile);
      const pagePlannedTemplate =
        plannedSlide.templateId && candidates.includes(normalizeTemplateId(plannedSlide.templateId))
          ? normalizeTemplateId(plannedSlide.templateId)
          : undefined;
      const modelTemplate = await chooseTemplateWithModel({
        layoutModel: params.request.layoutModel,
        providerCredentials: params.request.providerCredentials,
        logger: params.logger,
        pageSummary: {
          title: pageBlocks.find((block) => block.id === plannedSlide.titleBlockId)?.rawText ?? pageBlocks.find((block) => block.blockKind === "title")?.rawText ?? "",
          textChars: pageBlocks.filter((block) => block.editableLevel === "text").reduce((sum, block) => sum + block.rawText.length, 0),
          hasTable: pageBlocks.some((block) => block.blockKind === "table"),
          hasImage: pageBlocks.some((block) => block.blockKind === "image"),
          hasBitmap: pageBlocks.some((block) => block.editableLevel === "bitmap"),
          preserveReadingOrder: params.request.preserveReadingOrder,
          candidateTemplates: candidates
          }
      });

      const templateId = chooseTemplate(
        pageBlocks,
        params.request.designProfile,
        pagePlannedTemplate ?? modelTemplate ?? deterministicTemplate(pageBlocks, params.request.designProfile)
      );
      const resolved = resolveSingleSlideLayout(pageBlocks, templateId, typography, params.request.designProfile);
      const orderedPlacements = orderPlacementsBySource(resolved.placements, pageBlocks);

      const orderedSourceSequence = sourceSequence(pageBlocks);
      const placementSequence = orderedPlacements.map((placement) => placement.blockId);
      const wasSplit = candidateGroupPages.length > 1;
      const effectiveSplitReason = wasSplit ? mergeFirstAttempt.splitReason : resolved.splitReason;
      const semanticRoles = Array.from(new Set(pageBlocks.map((block) => block.semanticRole)));
      const mergeReason = resolved.splitReason?.startsWith("merged_") ? resolved.splitReason : undefined;
      const slide: LayoutSlide = {
        slideId: createId("slide"),
        order,
        sourcePage: sourcePages[0] ?? 1,
        title: pageBlocks.find((block) => block.id === plannedSlide.titleBlockId)?.rawText ?? pageBlocks.find((block) => block.blockKind === "title")?.rawText ?? "",
        templateId: resolved.templateId,
        designProfile: params.request.designProfile,
        placements: sanitizePlacements(orderedPlacements),
        sourceSequence: orderedSourceSequence,
        placementSequence,
        preserveReadingOrderApplied: params.request.preserveReadingOrder,
        mergeAttempted: true,
        mergeSucceeded: !wasSplit && resolved.mergeSucceeded,
        splitReason: effectiveSplitReason,
        mergeReason,
        semanticRoles,
        bodyFontPt: typography.bodyFontPt,
        visualScale: resolved.visualScale,
        fontConsistencyPreserved: params.request.enforceGlobalBodyFont,
        teacherNoteIds,
        warnings: [
          ...(sourcePages.length > 1 ? [`Merged content from source pages ${sourcePages.join(", ")}.`] : []),
          ...(plannedSlide.reason ? [`Planner reason: ${plannedSlide.reason}`] : []),
          ...(effectiveSplitReason ? [`Pagination reason: ${effectiveSplitReason}`] : [])
        ],
        overflowHandled: wasSplit,
        fallbackUsed: !pagePlannedTemplate && !modelTemplate && params.request.layoutModel !== "mock"
      };
      slides.push(slide);
      order += 1;
    }
  }

  const plan: LayoutPlan = {
    slides,
    subject: params.request.subject,
    designProfile: params.request.designProfile,
    paginationSource,
    aiPaginationAccepted,
    ...(aiPaginationFallbackReason ? { aiPaginationFallbackReason } : {}),
    typography,
    mergeStats,
    warnings: [
      ...pagePlan.warnings,
      `Document outline profile source: ${outlineResult.usedModel ? "ai" : "deterministic"}${outlineResult.fallbackReason ? ` (${outlineResult.fallbackReason})` : ""}.`,
      ...(aiPlanResult.usedModel ? ["AI page planner grouped source blocks by content."] : ["AI page planner fallback was used."])
    ],
    overflowHandled,
    fallbackUsed
  };

  const layoutValidation = validatePlan(plan, parseResult);
  const fidelityReport = buildFidelityReport(plan, parseResult);

  return {
    plan,
    layoutValidation,
    fidelityReport
  };
}

export const __planTestUtils = {
  finalizePlannedSlides,
  fitPlacementsWithinPage,
  expandChunkSlidesToBlockSlides,
  validateAiPagePlan,
  repairAiPagePlan,
  resolveSingleSlideLayout,
  splitGroupForLayout
};
