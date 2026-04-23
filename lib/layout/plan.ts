import { chooseTemplateWithModel, planSlidesWithModel } from "../ai/client";
import { TaskLogger } from "../logger";
import {
  AiPagePlan,
  AiPlannedSlide,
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

function buildTypographyProfile(request: GenerateRequest): TypographyProfile {
  const bodyFontPt = request.enforceGlobalBodyFont ? request.bodyFontPt : 12;
  return {
    bodyFontPt,
    titleFontPt: Math.max(bodyFontPt + 10, 22),
    tableFontPt: bodyFontPt,
    captionFontPt: Math.max(bodyFontPt - 1, 11)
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
  const charsPerLine = Math.max(8, Math.floor((charsPerLineBase * widthFactor) / fontFactor));
  const explicitLines = text.split(/\n+/).filter(Boolean);
  const estimated = explicitLines.reduce((sum, line) => sum + Math.max(1, Math.ceil(line.length / charsPerLine)), 0);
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
  const computed = lines * usableHeight * lineHeightFactor + margin * 2;
  return clamp(computed, isTitle ? 0.085 : 0.07, isTitle ? 0.14 : 0.26);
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

function candidateTemplates(blocks: SourceBlock[]): TemplateId[] {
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

function deterministicTemplate(blocks: SourceBlock[]): TemplateId {
  return candidateTemplates(blocks)[0] ?? "stackedReadingOrderCompact";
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

function chooseTemplate(blocks: SourceBlock[], suggested?: TemplateId | null) {
  const normalizedSuggested = normalizeTemplateId(suggested);
  const candidates = candidateTemplates(blocks);
  if (candidates.includes(normalizedSuggested)) {
    return normalizedSuggested;
  }
  return normalizeTemplateId(deterministicTemplate(blocks));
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

function resolveSingleSlideLayout(blocks: SourceBlock[], templateId: TemplateId, typography: TypographyProfile): ResolvedSlideLayout {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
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
    return {
      templateId,
      placements: buildCompactPlacements(orderedBlocks, naturalHeights, gapCompact),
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
    return clamp(textHeight * 0.88, block.blockKind === "title" ? 0.08 : 0.06, 0.24);
  });
  const compactedTotal = compactedTextHeights.reduce((sum, value) => sum + value, 0) + Math.max(0, orderedBlocks.length - 1) * gapTight;
  if (compactedTotal <= availableHeight) {
    return {
      templateId,
      placements: buildCompactPlacements(orderedBlocks, compactedTextHeights, gapTight),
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
      return {
        templateId,
        placements: buildCompactPlacements(orderedBlocks, scaledHeights, gapTight),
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
        return clamp(height * 0.94, 0.072, 0.12);
      }
      if (visualIndexes.includes(index)) {
        const minHeight = block.blockKind === "table" ? 0.16 : 0.18;
        return clamp(height * 0.58, minHeight, height);
      }
      return clamp(height * 0.9, 0.055, 0.22);
    });
    const aggressiveTotal = aggressiveHeights.reduce((sum, value) => sum + value, 0) + Math.max(0, orderedBlocks.length - 1) * gapUltraCompact;
    if (aggressiveTotal <= availableHeight) {
      const averageScale = visualIndexes.reduce((sum, index) => sum + aggressiveHeights[index] / compactedTextHeights[index], 0) / visualIndexes.length;
      return {
        templateId,
        placements: buildCompactPlacements(orderedBlocks, aggressiveHeights, gapUltraCompact),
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

function isTopicStartTitle(block?: SourceBlock) {
  return Boolean(
    block &&
      block.visibility === "student" &&
      block.blockKind === "title" &&
      (block.topicStart || block.semanticRole === "topicTitle" || block.semanticRole === "summaryTitle")
  );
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

function clusterBlocks(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const clusters: SourceBlock[][] = [];
  let current: SourceBlock[] = [];

  for (const block of orderedBlocks) {
    if (isStrongBoundary(block) && current.length > 0) {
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

function mergeTaskSubclusters(subclusters: SourceBlock[][], typography: TypographyProfile) {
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
    const resolved = resolveSingleSlideLayout(candidate, chooseTemplate(candidate), typography);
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

function findSemanticSplitIndex(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  let fallback = Math.max(1, Math.floor(orderedBlocks.length / 2));

  for (let index = orderedBlocks.length - 1; index >= 1; index -= 1) {
    const block = orderedBlocks[index];
    if (isPreferredSplitBefore(block)) {
      return index;
    }
  }

  if (orderedBlocks.length >= 3 && orderedBlocks[0].blockKind === "title") {
    fallback = Math.max(2, fallback);
  }

  return Math.min(orderedBlocks.length - 1, fallback);
}

function splitClusterBySemanticCapacity(blocks: SourceBlock[], typography: TypographyProfile): SourceBlock[][] {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  if (orderedBlocks.length <= 1) {
    return [orderedBlocks];
  }

  const resolvedWhole = resolveSingleSlideLayout(orderedBlocks, chooseTemplate(orderedBlocks), typography);
  if (resolvedWhole.mergeSucceeded) {
    return [orderedBlocks];
  }

  const splitIndex = findSemanticSplitIndex(orderedBlocks);
  const left = orderedBlocks.slice(0, splitIndex);
  const right = orderedBlocks.slice(splitIndex);
  if (!left.length || !right.length) {
    return [orderedBlocks];
  }

  return [...splitClusterBySemanticCapacity(left, typography), ...splitClusterBySemanticCapacity(right, typography)];
}

function splitGroupByHardSemanticStarts(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const groups: SourceBlock[][] = [];
  let current: SourceBlock[] = [];

  for (const block of orderedBlocks) {
    const startsNewSemanticUnit = current.length > 0 && (isStrongBoundary(block) || isTopicStartTitle(block));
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

function rebalanceSplitGroups(groups: SourceBlock[][], typography: TypographyProfile) {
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
      const resolved = resolveSingleSlideLayout(candidate, chooseTemplate(candidate), typography);
      if (!resolved.mergeSucceeded) {
        break;
      }
      current.push(next.shift() as SourceBlock);
    }
  }

  return balanced.filter((group) => group.length > 0);
}

function splitBlocksPreservingOrder(blocks: SourceBlock[], typography: TypographyProfile) {
  const groups = clusterBlocks(blocks)
    .flatMap((cluster) => mergeTaskSubclusters(subclusterByTaskHeadings(cluster), typography))
    .flatMap((cluster) => splitClusterBySemanticCapacity(cluster, typography));
  return rebalanceSplitGroups(groups, typography);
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
  if (isTopicStartTitle(rightFirst)) {
    return false;
  }
  if (!groupsAreConsecutive(left, right, params.parseResult)) {
    return false;
  }

  const combined = [...left, ...right];
  const resolved = resolveSingleSlideLayout(combined, chooseTemplate(combined), params.typography);
  if (!resolved.mergeSucceeded) {
    return false;
  }

  const rightIsImageOnly = right.length > 0 && right.every((block) => block.blockKind === "image");
  const rightIsSmallVisualOnly = isVisualOnlyGroup(right) && !right.some(isDenseTable) && right.length <= 1;
  const rightIsShortTextContinuation = isTextOnlyGroup(right) && right.every((block) => block.blockKind !== "title" && block.rawText.length <= 160);
  const rightStartsTaskHeading = isTaskBoundary(rightFirst);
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
  if (sameContext && isTextOnlyGroup(left) && isTextOnlyGroup(right) && combined.length <= 5 && textCharCount(combined) <= 620) {
    return true;
  }
  if (leftIsDenseVisualOnly && rightFirst.blockKind === "title") {
    return false;
  }

  return false;
}

function mergeAdjacentPlannedSlidesByCapacity(plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult, typography: TypographyProfile) {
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
      if (
        !shouldMergeAdjacentPlannedSlides({
          left: currentBlocks,
          right: nextBlocks,
          parseResult,
          typography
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

function deterministicGroupedSlides(parseResult: DocumentParseResult, typography: TypographyProfile): AiPagePlan {
  return {
    slides: parseResult.pages.flatMap((page) => {
      const pageBlocks = blocksForPage(parseResult, page.pageNumber);
      const notes = teacherNoteBlocks(pageBlocks).map((block) => block.id);
      return splitBlocksPreservingOrder(studentBlocks(pageBlocks), typography).map((group) => ({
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

  return {
    valid: unknownIds.length === 0 && duplicateIds.length === 0 && missingIds.length === 0 && teacherNotesInBody.length === 0 && emptySlides === 0,
    unknownIds,
    duplicateIds,
    missingIds,
    teacherNotesInBody,
    emptySlides
  };
}

function repairAiPagePlan(pagePlan: AiPagePlan, parseResult: DocumentParseResult) {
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
    targetSlide.blockIds.sort((left, right) => {
      const leftBlock = parseResult.blocks.find((block) => block.id === left);
      const rightBlock = parseResult.blocks.find((block) => block.id === right);
      return (leftBlock?.order ?? 0) - (rightBlock?.order ?? 0);
    });
  }

  return {
    slides: repairedSlides,
    warnings: [...pagePlan.warnings, `Auto-repaired AI plan by reinserting ${missingBlocks.length} omitted student blocks.`]
  };
}

function normalizePlannedSlides(pagePlan: AiPagePlan, parseResult: DocumentParseResult): AiPlannedSlide[] {
  const knownStudentIds = new Set(parseResult.blocks.filter((block) => block.visibility === "student").map((block) => block.id));
  const knownTeacherNoteIds = new Set(parseResult.blocks.filter((block) => block.visibility === "teacherNote").map((block) => block.id));
  return pagePlan.slides
    .map((slide) => ({
      ...slide,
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
  const slides: LayoutSlide[] = [];
  const typography = buildTypographyProfile(params.request);
  const mergeStats = createMergeStats();
  let overflowHandled = false;
  let fallbackUsed = false;
  let order = 1;

  params.logger.info("page-planner", "Starting semantic page planning.", {
    blockCount: params.parseResult.blocks.length,
    layoutModel: params.request.layoutModel
  });

  const aiPlanResult = await planSlidesWithModel({
    layoutModel: params.request.layoutModel,
    providerCredentials: params.request.providerCredentials,
    logger: params.logger,
    parseResult: params.parseResult
  });
  let pagePlan = aiPlanResult.pagePlan;
  let aiValidation = validateAiPagePlan(pagePlan, params.parseResult);

  const canRepairAiPlan =
    aiValidation.unknownIds.length === 0 &&
    aiValidation.duplicateIds.length === 0 &&
    aiValidation.teacherNotesInBody.length === 0 &&
    aiValidation.missingIds.length > 0 &&
    aiValidation.missingIds.length <= 3;

  if (canRepairAiPlan) {
    params.logger.warn("page-planner", "AI page plan omitted a few student blocks; attempting automatic repair.", {
      missingIds: aiValidation.missingIds
    });
    pagePlan = repairAiPagePlan(pagePlan, params.parseResult);
    aiValidation = validateAiPagePlan(pagePlan, params.parseResult);
  }

  if (!aiValidation.valid) {
    params.logger.warn("page-planner", "AI page plan failed source-fidelity validation; falling back to deterministic grouping.", {
      unknownIds: aiValidation.unknownIds,
      duplicateIds: aiValidation.duplicateIds,
      missingIds: aiValidation.missingIds,
      teacherNotesInBody: aiValidation.teacherNotesInBody,
      emptySlides: aiValidation.emptySlides
    });
    pagePlan = deterministicGroupedSlides(params.parseResult, typography);
    fallbackUsed = true;
  } else {
    params.logger.info("page-planner", aiPlanResult.usedModel ? "AI page plan accepted." : "Deterministic page plan selected.", {
      slideCount: pagePlan.slides.length,
      fallbackReason: aiPlanResult.fallbackReason
    });
    fallbackUsed = fallbackUsed || !aiPlanResult.usedModel;
  }

  const plannedSlides = mergeAdjacentPlannedSlidesByCapacity(
    mergeTitleOnlyPlannedSlides(normalizePlannedSlides(pagePlan, params.parseResult), params.parseResult),
    params.parseResult,
    typography
  );
  for (const plannedSlide of plannedSlides) {
    const group = blocksByIds(params.parseResult, plannedSlide.blockIds);
    const plannedCandidates = candidateTemplates(group);
    const plannedTemplate =
      plannedSlide.templateId && plannedCandidates.includes(normalizeTemplateId(plannedSlide.templateId))
        ? normalizeTemplateId(plannedSlide.templateId)
        : undefined;
    const mergeFirstTemplate = chooseTemplate(group, plannedTemplate ?? deterministicTemplate(group));
    const mergeFirstAttempt = resolveSingleSlideLayout(group, mergeFirstTemplate, typography);
    const candidateGroupPages = splitGroupByHardSemanticStarts(group).flatMap((semanticGroup) => splitBlocksPreservingOrder(semanticGroup, typography));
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
      const teacherNoteIds = relatedTeacherNotesForGroup(params.parseResult, plannedSlide, pageBlocks);
      const sourcePages = Array.from(new Set(pageBlocks.map((block) => block.sourcePage)));
      const candidates = candidateTemplates(pageBlocks);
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

      const templateId = chooseTemplate(pageBlocks, pagePlannedTemplate ?? modelTemplate ?? deterministicTemplate(pageBlocks));
      const resolved = resolveSingleSlideLayout(pageBlocks, templateId, typography);

      const orderedSourceSequence = sourceSequence(pageBlocks);
      const placementSequence = resolved.placements.map((placement) => placement.blockId);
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
        placements: resolved.placements,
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
    typography,
    mergeStats,
    warnings: [
      ...pagePlan.warnings,
      ...(aiPlanResult.usedModel ? ["AI page planner grouped source blocks by content."] : ["AI page planner fallback was used."])
    ],
    overflowHandled,
    fallbackUsed
  };

  const layoutValidation = validatePlan(plan, params.parseResult);
  const fidelityReport = buildFidelityReport(plan, params.parseResult);

  return {
    plan,
    layoutValidation,
    fidelityReport
  };
}
