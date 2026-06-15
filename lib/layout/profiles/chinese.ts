import { DesignProfile, DocumentParseResult, AiPlannedSlide, Placement, SourceBlock, TemplateId } from "../../types";
import { ResolvedSlideLayout, TypographyProfile } from "../core/types";
import { LayoutSubjectProfile } from "./types";

export type ChineseLayoutContext = {
  blocksByIds: (parseResult: DocumentParseResult, blockIds: string[]) => SourceBlock[];
  clonePlannedSlide: (slide: AiPlannedSlide) => AiPlannedSlide;
  mergePlannedSlidePair: (left: AiPlannedSlide, right: AiPlannedSlide, parseResult: DocumentParseResult, reason: string) => AiPlannedSlide;
  chooseTemplate: (blocks: SourceBlock[], designProfile: DesignProfile, suggested?: TemplateId | null) => TemplateId;
  resolveSingleSlideLayout: (
    blocks: SourceBlock[],
    templateId: TemplateId,
    typography: TypographyProfile,
    designProfile: DesignProfile
  ) => ResolvedSlideLayout;
  placementsBottom: (placements: Placement[]) => number;
  placementsTop: (placements: Placement[]) => number;
  translatePlacementsY: (placements: Placement[], deltaY: number) => Placement[];
  clonePlacements: (placements: Placement[]) => Placement[];
  isStrongBoundary: (block: SourceBlock) => boolean;
  isStandaloneModuleTitle: (block?: SourceBlock) => boolean;
};

export function normalizeChinesePaginationText(text: string) {
  return String(text ?? "").replace(/\s+/g, "").trim();
}

function normalizeChineseSemanticText(text: string) {
  return String(text ?? "").replace(/\s+/g, " ").trim();
}

function chineseTextCharCount(blocks: SourceBlock[]) {
  return blocks
    .filter((block) => block.editableLevel === "text")
    .reduce((sum, block) => sum + block.rawText.trim().length, 0);
}

function isChineseVisualHeavy(block: SourceBlock) {
  return block.visualWeight === "heavy" || block.visualWeight === "medium" || block.editableLevel === "bitmap" || block.blockKind === "table";
}

export function isShortChineseStudyText(block?: SourceBlock) {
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

export function isCompactChineseStudyGroup(blocks: SourceBlock[]) {
  const textBlocks = blocks.filter((block) => block.editableLevel === "text" && block.blockKind !== "title");
  if (textBlocks.length < 3 || blocks.some((block) => isChineseVisualHeavy(block) || block.blockKind === "table")) {
    return false;
  }
  const shortCount = textBlocks.filter((block) => isShortChineseStudyText(block)).length;
  const ratio = shortCount / textBlocks.length;
  const joined = blocks.map((block) => block.rawText).join(" ");
  return (
    ratio >= 0.6 &&
    /(?:字音|字形|词义|文常|积累|注音|解释|辨析|赏析|品析|术语|作者|作品|常识|识记)/.test(joined)
  );
}

export function isChineseLongPracticeGroup(blocks: SourceBlock[], isPracticeLikeGroup: (blocks: SourceBlock[]) => boolean) {
  const textBlocks = blocks.filter((block) => block.visibility === "student" && block.editableLevel === "text");
  if (textBlocks.length < 3) {
    return false;
  }
  const textChars = chineseTextCharCount(blocks);
  const longPromptCount = textBlocks.filter((block) => normalizeChineseSemanticText(block.rawText).length >= 40).length;
  return isPracticeLikeGroup(blocks) && (textChars >= 180 || longPromptCount >= 2);
}

export function hasChineseLongNumberedBodyTitle(blocks: SourceBlock[]) {
  return blocks.some((block) => {
    if (block.visibility !== "student" || block.blockKind !== "title") {
      return false;
    }
    if (!["promptTitle", "taskTitle", "topicTitle"].includes(block.semanticRole)) {
      return false;
    }
    const text = normalizeChineseSemanticText(block.rawText);
    return text.length >= 20 && /^(?:[①②③④⑤⑥⑦⑧⑨⑩\d]+[.、．]?|[一二三四五六七八九十]+[.、．]?)/.test(text) && /[。！？；，]/.test(text);
  });
}

export function isChineseSummaryBoardGroup(blocks: SourceBlock[]) {
  const textBlocks = blocks.filter((block) => block.visibility === "student" && block.editableLevel === "text");
  if (textBlocks.length === 0 || blocks.some((block) => isChineseVisualHeavy(block) || block.blockKind === "table")) {
    return false;
  }
  const textChars = chineseTextCharCount(blocks);
  const maxBlockChars = Math.max(0, ...textBlocks.map((block) => normalizeChineseSemanticText(block.rawText).length));
  const hasQuestionLikeTitle = blocks.some((block) => {
    const text = normalizeChineseSemanticText(block.rawText);
    return (
      block.blockKind === "title" &&
      (block.semanticRole === "promptTitle" || block.semanticRole === "taskTitle" || block.semanticRole === "topicTitle" || /^(?:[①②③④⑤⑥⑦⑧⑨⑩\d]+[.、．]?|[一二三四五六七八九十]+[.、．]?)/.test(text))
    );
  });
  const hasSummaryCue = blocks.some((block) => {
    const text = normalizeChineseSemanticText(block.rawText);
    return (
      block.groupHint === "summary" ||
      block.semanticRole === "summaryTitle" ||
      /(?:总结|小结|回顾|归纳|梳理|提炼|概括|反思|课堂小结|本课小结|单元小结|要点)/.test(text)
    );
  });
  const hasAnalysisSignals = blocks.some((block) => {
    const text = normalizeChineseSemanticText(block.rawText);
    return (
      block.semanticRole === "promptTitle" ||
      block.semanticRole === "taskTitle" ||
      block.semanticRole === "topicTitle" ||
      /^(?:[①②③④⑤⑥⑦⑧⑨⑩\d]+[.、．]?|[一二三四五六七八九十]+[.、．]?)/.test(text) && /[。！？；，]/.test(text) ||
      text.length >= 40
    );
  });
  return hasSummaryCue && !hasQuestionLikeTitle && textBlocks.length <= 3 && textChars <= 120 && maxBlockChars <= 70 && !hasAnalysisSignals;
}

export function chineseTemplateCandidates(
  blocks: SourceBlock[],
  candidates: TemplateId[],
  isPracticeLikeGroup: (blocks: SourceBlock[]) => boolean
) {
  const isChineseStageGroup = blocks.some((block) => block.semanticRole === "stageTitle" || isChineseStageTitle(block));
  const filtered = candidates.filter((template) => template !== "practiceBoard" && (!isChineseStageGroup || template !== "sectionCover"));
  if (isChineseLongPracticeGroup(blocks, isPracticeLikeGroup) || hasChineseLongNumberedBodyTitle(blocks)) {
    return filtered.filter((template) => template !== "summaryBoard").concat(["titleThenBodyCompact", "stackedReadingOrderCompact"]);
  }
  return filtered;
}

export function isChineseTeachingCue(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeChinesePaginationText(block.rawText);
  return (
    /^(?:[一二三四五六七八九十]+[、．])?(?:导|思|议|展|评|检|用)(?:环节设计)?/.test(text) ||
    /(?:课程标准|学习目标|教学目标|核心素养|重点难点|教材分析|学情分析|考情分析|板书设计)/.test(text)
  );
}

export function isChineseQuestionLike(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeChinesePaginationText(block.rawText);
  if (!text) {
    return false;
  }
  return (
    block.semanticRole === "topicTitle" ||
    block.semanticRole === "promptTitle" ||
    block.semanticRole === "taskTitle" ||
    /^[一二三四五六七八九十]+[、．]/.test(text) ||
    /^\d+[.．、]/.test(text) ||
    /^[A-D][.．、]/.test(text) ||
    /^（?\d+[)）]/.test(text) ||
    /(?:答案|解析|赏析|品析|思考|练习|检测|评价|探究|讨论)/.test(text)
  );
}

export function isChineseAnswerOrAnalysisContinuation(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeChinesePaginationText(block.rawText);
  return text.length > 0 && text.length <= 120 && /^(?:答案|解析|赏析|品析|归纳|总结|提示|说明|参考答案|答：|解析：)/.test(text);
}

export function isChineseStageTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeChinesePaginationText(block.rawText);
  return block.semanticRole === "stageTitle" || /(?:导|思|议|展|评|检|用)环节设计/.test(text);
}

export function isChinesePromptOrQuestionTitle(context: ChineseLayoutContext, block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  if (isChineseStageTitle(block) || context.isStrongBoundary(block) || context.isStandaloneModuleTitle(block)) {
    return false;
  }
  const text = normalizeChinesePaginationText(block.rawText);
  if (text.length >= 24 && /[。！？；，]/.test(text)) {
    return false;
  }
  return block.semanticRole === "promptTitle" || block.semanticRole === "topicTitle" || block.semanticRole === "taskTitle";
}

function isChineseFrontMatterTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeChinesePaginationText(block.rawText);
  return /^(?:【知识清单】|知识清单|学习目标|重点难点|教学目标|知识导图|教材分析|学情分析|考情分析|单元导学|一、|二、|三、|四、|五、|六、|七、|八、|九、|十、)/.test(text);
}

export function isRiskyChineseDenseSlide(
  context: ChineseLayoutContext,
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const textBlocks = blocks.filter((block) => block.editableLevel === "text");
  if (textBlocks.length < 3) {
    return false;
  }
  if (blocks.some((block) => block.editableLevel === "bitmap" || block.blockKind === "table")) {
    return false;
  }
  const chars = chineseTextCharCount(blocks);
  const maxBlockChars = Math.max(0, ...textBlocks.map((block) => normalizeChineseSemanticText(block.rawText).length));
  const resolved = context.resolveSingleSlideLayout(blocks, context.chooseTemplate(blocks, designProfile), typography, designProfile);
  return chars > 900 || maxBlockChars > 260 || !resolved.mergeSucceeded || context.placementsBottom(resolved.placements) > 0.88;
}

export function chineseGroupCanFit(
  context: ChineseLayoutContext,
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const resolved = context.resolveSingleSlideLayout(blocks, context.chooseTemplate(blocks, designProfile), typography, designProfile);
  return resolved.mergeSucceeded && context.placementsBottom(resolved.placements) <= 0.88 && !isRiskyChineseDenseSlide(context, blocks, typography, designProfile);
}

function repairChineseTitleOnlySlides(
  context: ChineseLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = plannedSlides.map(context.clonePlannedSlide);
  for (let index = 0; index < repaired.length - 1; index += 1) {
    const currentBlocks = context.blocksByIds(parseResult, repaired[index].blockIds);
    const nextBlocks = context.blocksByIds(parseResult, repaired[index + 1].blockIds);
    if (
      currentBlocks.length !== 1 ||
      currentBlocks[0]?.blockKind !== "title" ||
      (!isChinesePromptOrQuestionTitle(context, currentBlocks[0]) && !isChineseFrontMatterTitle(currentBlocks[0])) ||
      nextBlocks.length === 0 ||
      nextBlocks.some((block) => block.blockKind === "title")
    ) {
      continue;
    }
    const candidate = [...currentBlocks, ...nextBlocks];
    const resolved = context.resolveSingleSlideLayout(candidate, context.chooseTemplate(candidate, designProfile), typography, designProfile);
    if (!resolved.mergeSucceeded || context.placementsBottom(resolved.placements) > 0.88) {
      continue;
    }
    repaired[index] = context.mergePlannedSlidePair(repaired[index], repaired[index + 1], parseResult, "Merged Chinese title-only slide with following body.");
    repaired.splice(index + 1, 1);
    index = Math.max(-1, index - 1);
  }
  return repaired;
}

function repairChineseStageBoundarySlides(
  context: ChineseLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  return plannedSlides.map(context.clonePlannedSlide);
}

function repairChineseFinalOverflowSlides(
  context: ChineseLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = plannedSlides.map(context.clonePlannedSlide);
  for (let index = 0; index < repaired.length - 1; index += 1) {
    const currentBlocks = context.blocksByIds(parseResult, repaired[index].blockIds);
    const nextBlocks = context.blocksByIds(parseResult, repaired[index + 1].blockIds);
    if (currentBlocks.length === 0 || nextBlocks.length === 0 || nextBlocks.some((block) => block.blockKind === "title")) {
      continue;
    }
    const currentResolved = context.resolveSingleSlideLayout(currentBlocks, context.chooseTemplate(currentBlocks, designProfile), typography, designProfile);
    if (context.placementsBottom(currentResolved.placements) <= 0.88) {
      continue;
    }
    const candidate = [...currentBlocks, ...nextBlocks];
    const resolved = context.resolveSingleSlideLayout(candidate, context.chooseTemplate(candidate, designProfile), typography, designProfile);
    if (!resolved.mergeSucceeded || context.placementsBottom(resolved.placements) > 0.88 || isRiskyChineseDenseSlide(context, candidate, typography, designProfile)) {
      continue;
    }
    repaired[index] = context.mergePlannedSlidePair(repaired[index], repaired[index + 1], parseResult, "Merged Chinese overflow split back into previous slide.");
    repaired.splice(index + 1, 1);
    index = Math.max(-1, index - 1);
  }
  return repaired;
}

function repairChineseFinalSparseBodySlides(
  context: ChineseLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = plannedSlides.map(context.clonePlannedSlide);
  for (let index = 1; index < repaired.length; index += 1) {
    const previousBlocks = context.blocksByIds(parseResult, repaired[index - 1].blockIds);
    const currentBlocks = context.blocksByIds(parseResult, repaired[index].blockIds);
    if (
      currentBlocks.length === 0 ||
      currentBlocks.some((block) => block.blockKind === "title") ||
      previousBlocks.some((block) => block.blockKind === "title" && block.semanticRole === "stageTitle")
    ) {
      continue;
    }
    if (chineseTextCharCount([...previousBlocks, ...currentBlocks]) > 240) {
      continue;
    }
    const candidate = [...previousBlocks, ...currentBlocks];
    const resolved = context.resolveSingleSlideLayout(candidate, context.chooseTemplate(candidate, designProfile), typography, designProfile);
    if (!resolved.mergeSucceeded || context.placementsBottom(resolved.placements) > 0.88 || isRiskyChineseDenseSlide(context, candidate, typography, designProfile)) {
      continue;
    }
    repaired[index - 1] = context.mergePlannedSlidePair(repaired[index - 1], repaired[index], parseResult, "Merged sparse Chinese body slide back into previous content.");
    repaired.splice(index, 1);
    index = Math.max(0, index - 1);
  }
  return repaired;
}

function repairChineseDenseTitleSlides(
  context: ChineseLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired: AiPlannedSlide[] = [];

  for (let index = 0; index < plannedSlides.length; index += 1) {
    const current = plannedSlides[index];
    const blocks = context.blocksByIds(parseResult, current.blockIds);
    const titleBlocks = blocks.filter((block) => block.blockKind === "title");
    const bodyCharCount = chineseTextCharCount(blocks.filter((block) => block.blockKind !== "title"));
    const frontMatterTitleCount = titleBlocks.filter((block) => isChineseFrontMatterTitle(block) || block.semanticRole === "summaryTitle").length;
    const isSparseTitleShell =
      blocks.length <= 2 &&
      bodyCharCount === 0 &&
      titleBlocks.length >= 1 &&
      titleBlocks.every((block) => isChineseFrontMatterTitle(block) || block.semanticRole === "summaryTitle" || isChinesePromptOrQuestionTitle(context, block));

    if (isSparseTitleShell) {
      const next = plannedSlides[index + 1];
      if (next) {
        const mergedBlocks = context.blocksByIds(parseResult, [...current.blockIds, ...next.blockIds]);
        const resolved = context.resolveSingleSlideLayout(mergedBlocks, context.chooseTemplate(mergedBlocks, designProfile), typography, designProfile);
        if (resolved.mergeSucceeded && context.placementsBottom(resolved.placements) <= 0.92 && !isRiskyChineseDenseSlide(context, mergedBlocks, typography, designProfile)) {
          repaired.push(context.mergePlannedSlidePair(current, next, parseResult, "Merged a sparse Chinese title shell with following body content."));
          index += 1;
          continue;
        }
      }
    }

    if (
      (titleBlocks.length === 1 || frontMatterTitleCount >= 1) &&
      blocks.length <= 4 &&
      bodyCharCount <= 140 &&
      isRiskyChineseDenseSlide(context, blocks, typography, designProfile)
    ) {
      const next = plannedSlides[index + 1];
      if (next) {
        const mergedBlocks = context.blocksByIds(parseResult, [...current.blockIds, ...next.blockIds]);
        const resolved = context.resolveSingleSlideLayout(mergedBlocks, context.chooseTemplate(mergedBlocks, designProfile), typography, designProfile);
        if (resolved.mergeSucceeded && context.placementsBottom(resolved.placements) <= 0.92 && !isRiskyChineseDenseSlide(context, mergedBlocks, typography, designProfile)) {
          repaired.push(context.mergePlannedSlidePair(current, next, parseResult, "Merged an oversized Chinese title shell back into the following body slide."));
          index += 1;
          continue;
        }
      }
    }
    repaired.push(current);
  }

  return repaired;
}

function repairChineseTrailingTitleOnlySlides(
  context: ChineseLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = plannedSlides.map(context.clonePlannedSlide);
  for (let index = 1; index < repaired.length; index += 1) {
    const previousBlocks = context.blocksByIds(parseResult, repaired[index - 1].blockIds);
    const currentBlocks = context.blocksByIds(parseResult, repaired[index].blockIds);
    const currentTitle = currentBlocks[0];
    if (
      currentBlocks.length !== 1 ||
      !currentTitle ||
      currentTitle.blockKind !== "title" ||
      !(
        isChinesePromptOrQuestionTitle(context, currentTitle) ||
        isChineseFrontMatterTitle(currentTitle) ||
        currentTitle.semanticRole === "summaryTitle"
      ) ||
      previousBlocks.length === 0 ||
      previousBlocks.some((block) => block.blockKind === "title")
    ) {
      continue;
    }

    const candidate = [...previousBlocks, ...currentBlocks];
    const resolved = context.resolveSingleSlideLayout(candidate, context.chooseTemplate(candidate, designProfile), typography, designProfile);
    if (!resolved.mergeSucceeded || context.placementsBottom(resolved.placements) > 0.92 || isRiskyChineseDenseSlide(context, candidate, typography, designProfile)) {
      continue;
    }

    repaired[index - 1] = context.mergePlannedSlidePair(repaired[index - 1], repaired[index], parseResult, "Merged a trailing Chinese title-only slide back into the previous body slide.");
    repaired.splice(index, 1);
    index = Math.max(0, index - 1);
  }
  return repaired;
}

export function repairChinesePlannedSlides(
  context: ChineseLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  let repaired = repairChineseTitleOnlySlides(context, plannedSlides, parseResult, typography, designProfile);
  repaired = repairChineseDenseTitleSlides(context, repaired, parseResult, typography, designProfile);
  repaired = repairChineseTrailingTitleOnlySlides(context, repaired, parseResult, typography, designProfile);
  repaired = repairChineseStageBoundarySlides(context, repaired, parseResult, typography, designProfile);
  repaired = repairChineseFinalOverflowSlides(context, repaired, parseResult, typography, designProfile);
  repaired = repairChineseFinalSparseBodySlides(context, repaired, parseResult, typography, designProfile);
  return repaired;
}

export function applyChinesePlacementSafety(context: ChineseLayoutContext, placements: Placement[], blocks: SourceBlock[]) {
  if (!placements.length || !blocks.some((block) => /[\u4e00-\u9fff]/.test(block.rawText))) {
    return placements;
  }
  const minTop = 0.108;
  const maxBottom = 0.905;
  let next = context.clonePlacements(placements);
  const currentTop = context.placementsTop(next);
  const bottom = context.placementsBottom(next);
  const minShift = minTop - currentTop;
  const maxShift = maxBottom - bottom;
  if (minShift <= maxShift) {
    next = context.translatePlacementsY(next, minShift);
    return next;
  }
  if (currentTop < minTop && bottom <= maxBottom) {
    next = context.translatePlacementsY(next, Math.min(minShift, 0.03));
    return next;
  }
  if (maxShift < 0) {
    next = context.translatePlacementsY(next, maxShift);
  }
  return next;
}

export const chineseLayoutProfile: LayoutSubjectProfile = {
  id: "chinese",
  matches: (request) => request.subject === "chinese",
  resolve: () => "chinese"
};
