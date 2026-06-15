import { DesignProfile, DocumentParseResult, Placement, SourceBlock, TemplateId, AiPlannedSlide, LayoutSlide } from "../../types";
import { ResolvedSlideLayout, TypographyProfile } from "../core/types";
import { LayoutSubjectProfile } from "./types";

export type PhysicsLayoutContext = {
  blocksByIds: (parseResult: DocumentParseResult, blockIds: string[]) => SourceBlock[];
  clonePlannedSlide: (slide: AiPlannedSlide) => AiPlannedSlide;
  mergePlannedSlidePair: (left: AiPlannedSlide, right: AiPlannedSlide, parseResult: DocumentParseResult, reason: string) => AiPlannedSlide;
  rebuildPlannedSlidesFromGroups: (groups: SourceBlock[][], sourceWindow: AiPlannedSlide[], reason: string) => AiPlannedSlide[];
  chooseTemplate: (blocks: SourceBlock[], designProfile: DesignProfile, suggested?: TemplateId | null) => TemplateId;
  candidateTemplatesForProfile: (blocks: SourceBlock[], designProfile: DesignProfile, profile: "physics") => TemplateId[];
  resolveSingleSlideLayout: (
    blocks: SourceBlock[],
    templateId: TemplateId,
    typography: TypographyProfile,
    designProfile: DesignProfile
  ) => ResolvedSlideLayout;
  placementsFitBounds: (placements: Placement[]) => boolean;
  placementsFitPageWindow: (placements: Placement[]) => boolean;
  placementsBottom: (placements: Placement[]) => number;
  placementsTop: (placements: Placement[]) => number;
  textCharCount: (blocks: SourceBlock[]) => number;
  visualCount: (blocks: SourceBlock[]) => number;
  sourceSequence: (blocks: SourceBlock[]) => string[];
  sanitizePlacements: (placements: Placement[]) => Placement[];
  orderPlacementsBySource: (placements: Placement[], blocks: SourceBlock[]) => Placement[];
  isVisualHeavy: (block: SourceBlock) => boolean;
  estimateTextHeight: (block: SourceBlock, typography: TypographyProfile, width: number) => number;
  buildCompactPlacements: (blocks: SourceBlock[], heights: number[], gap: number) => Placement[];
  clamp: (value: number, min: number, max: number) => number;
  STACK_W: number;
  STACK_Y_END: number;
  CONTENT_TOP: number;
  CONTENT_BOTTOM: number;
  TOP_BAND_Y: number;
  LEFT_COL_X: number;
  LEFT_COL_W: number;
  RIGHT_COL_X: number;
  RIGHT_COL_W: number;
  CONTENT_H: number;
  CARD_GAP: number;
  isMathTeachingStageTitle: (block?: SourceBlock) => boolean;
  isMathFormulaHeading: (block?: SourceBlock) => boolean;
  isMathFormulaLikeBlock: (block?: SourceBlock) => boolean;
  semanticSplitCandidates: (blocks: SourceBlock[]) => number[];
};

function normalizeSemanticText(text: string) {
  return String(text ?? "").replace(/\s+/g, " ").trim();
}

function physicsTextHeight(context: PhysicsLayoutContext, block: SourceBlock, typography: TypographyProfile, width: number) {
  const estimated = context.estimateTextHeight(block, typography, width);
  const normalizedLength = normalizeSemanticText(block.rawText).length;
  const minForLongText = normalizedLength >= 120 ? 0.18 : normalizedLength >= 70 ? 0.13 : block.blockKind === "title" ? 0.09 : 0.065;
  const baseHeight = Math.max(estimated, minForLongText);
  if (block.blockKind !== "title" && block.editableLevel === "text") {
    if (normalizedLength <= 32) {
      return context.clamp(baseHeight * 0.68, 0.065, 0.105);
    }
    if (normalizedLength <= 52) {
      return context.clamp(baseHeight * 0.72, 0.075, 0.12);
    }
    if (normalizedLength <= 78) {
      return context.clamp(baseHeight * 0.78, 0.085, 0.145);
    }
  }
  return context.clamp(baseHeight, block.blockKind === "title" ? 0.078 : 0.058, 0.38);
}

export function physicsGroupCanFit(context: PhysicsLayoutContext, blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile) {
  return resolveBestPhysicsSlideLayout(context, blocks, typography, designProfile).mergeSucceeded;
}

function buildPhysicsStackPlacements(context: PhysicsLayoutContext, blocks: SourceBlock[], typography: TypographyProfile, gap = 0.018) {
  const heights = blocks.map((block) => physicsTextHeight(context, block, typography, context.STACK_W));
  return context.buildCompactPlacements(blocks, heights, gap);
}

function buildPhysicsCoverPlacements(blocks: SourceBlock[]) {
  return blocks.map((block, index) => ({
    blockId: block.id,
    regionId: index === 0 ? "physics_cover_title" : `physics_cover_body_${index}`,
    frame: index === 0 ? { x: 0.08, y: 0.28, w: 0.84, h: 0.22 } : { x: 0.12, y: 0.56 + (index - 1) * 0.1, w: 0.76, h: 0.08 }
  }));
}

function buildPhysicsContentPlacements(context: PhysicsLayoutContext, blocks: SourceBlock[], typography: TypographyProfile, gap = 0.018) {
  const placements = buildPhysicsStackPlacements(context, blocks, typography, gap);
  const desiredTop = blocks.some((block) => isPhysicsStageTitle(block))
    ? 0.102
    : blocks.some((block) => isPhysicsSectionSubTitle(block))
      ? 0.108
      : 0.145;
  const deltaY = Math.max(0, desiredTop - context.placementsTop(placements));
  return placements.map((placement) => ({
    ...placement,
    frame: {
      ...placement.frame,
      y: placement.frame.y + deltaY
    }
  }));
}

function buildPhysicsTwoColumnPlacements(context: PhysicsLayoutContext, blocks: SourceBlock[], typography: TypographyProfile): Placement[] | null {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const placements: Placement[] = [];
  const titleBlock = orderedBlocks.find((block) => block.blockKind === "title" && block.headingLevel <= 1);
  const remaining = orderedBlocks.filter((block) => block.id !== titleBlock?.id);
  const visuals = remaining.filter((block) => context.isVisualHeavy(block));
  const texts = remaining.filter((block) => !context.isVisualHeavy(block));
  if (visuals.length === 0) {
    return buildPhysicsContentPlacements(context, orderedBlocks, typography);
  }

  let leftY = context.CONTENT_TOP;
  if (titleBlock) {
    const titleH = physicsTextHeight(context, titleBlock, typography, 0.78);
    placements.push({ blockId: titleBlock.id, regionId: "two_col_title", frame: { x: context.LEFT_COL_X, y: context.TOP_BAND_Y, w: 0.78, h: titleH } });
    leftY = context.TOP_BAND_Y + titleH + 0.055;
  }

  const visualTop = Math.max(context.CONTENT_TOP, leftY);
  for (const [index, block] of texts.entries()) {
    const h = physicsTextHeight(context, block, typography, context.LEFT_COL_W);
    if (leftY + h > context.CONTENT_BOTTOM + 0.001) {
      return null;
    }
    placements.push({ blockId: block.id, regionId: `left_text_${index + 1}`, frame: { x: context.LEFT_COL_X, y: leftY, w: context.LEFT_COL_W, h } });
    leftY += h + 0.014;
  }

  if (visuals.length === 1) {
    placements.push({ blockId: visuals[0].id, regionId: "hero_visual", frame: { x: context.RIGHT_COL_X, y: visualTop, w: context.RIGHT_COL_W, h: context.CONTENT_BOTTOM - visualTop } });
    return placements;
  }

  const visualHeight = (context.CONTENT_BOTTOM - visualTop - context.CARD_GAP) / 2;
  visuals.slice(0, 2).forEach((block, index) => {
    placements.push({ blockId: block.id, regionId: `visual_${index + 1}`, frame: { x: context.RIGHT_COL_X, y: visualTop + index * (visualHeight + context.CARD_GAP), w: context.RIGHT_COL_W, h: visualHeight } });
  });
  return placements;
}

function buildPhysicsObjectivePlacements(context: PhysicsLayoutContext, blocks: SourceBlock[], typography: TypographyProfile): Placement[] | null {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const [titleBlock, ...contentBlocks] = orderedBlocks;
  const placements: Placement[] = [];
  if (titleBlock) {
    placements.push({
      blockId: titleBlock.id,
      regionId: "objective_title",
      frame: { x: 0.08, y: 0.13, w: 0.78, h: 0.095 }
    });
  }

  const rows = contentBlocks.slice(0, 6);
  if (!rows.length) {
    return placements;
  }

  const startY = 0.27;
  const availableHeight = 0.58;
  const gap = rows.length <= 3 ? 0.018 : rows.length === 4 ? 0.015 : 0.012;
  const rawHeights = rows.map((block) => context.clamp(physicsTextHeight(context, block, typography, 0.82) * 0.72, 0.075, 0.16));
  const total = rawHeights.reduce((sum, value) => sum + value, 0) + Math.max(0, rows.length - 1) * gap;
  const scale = total > availableHeight ? availableHeight / total : 1;

  let cursorY = startY;
  rows.forEach((block, index) => {
    const isAccentRow = index === 0;
    const h = context.clamp(rawHeights[index] * scale, 0.075, 0.16);
    placements.push({
      blockId: block.id,
      regionId: `objective_row_${index + 1}`,
      frame: {
        x: 0.12,
        y: cursorY,
        w: 0.78,
        h: h + (isAccentRow ? 0.004 : 0)
      }
    });
    cursorY += h + gap;
  });

  return context.placementsFitPageWindow(placements) ? placements : null;
}

export function resolveBestPhysicsSlideLayout(
  context: PhysicsLayoutContext,
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile
): ResolvedSlideLayout {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const physicsTemplates = context.candidateTemplatesForProfile(orderedBlocks, designProfile, "physics");
  for (const template of physicsTemplates) {
    const placements =
      template === "sectionCover"
        ? buildPhysicsCoverPlacements(orderedBlocks)
        : template === "twoColumnVisualFocus"
          ? buildPhysicsTwoColumnPlacements(context, orderedBlocks, typography)
          : template === "objectiveCards"
            ? buildPhysicsObjectivePlacements(context, orderedBlocks, typography)
            : null;
    if (placements && context.placementsFitBounds(placements) && (template === "sectionCover" || context.placementsFitPageWindow(placements))) {
      return { templateId: template, placements, mergeSucceeded: true, splitReason: undefined, bodyFontPt: typography.bodyFontPt, visualScale: 1 };
    }
  }
  if (orderedBlocks.length === 1 && isPhysicsFrontMatterTitle(orderedBlocks[0])) {
    const titleOnly = buildPhysicsContentPlacements(context, orderedBlocks, typography, 0.016);
    if (context.placementsFitBounds(titleOnly)) {
      return { templateId: "objectiveCards", placements: titleOnly, mergeSucceeded: true, splitReason: undefined, bodyFontPt: typography.bodyFontPt, visualScale: 1 };
    }
  }
  const templates = Array.from(new Set<TemplateId>(["titleThenBodyCompact", "stackedReadingOrderCompact"]));
  const physicsStackPlacements = buildPhysicsContentPlacements(context, orderedBlocks, typography, 0.018);
  if (context.placementsFitBounds(physicsStackPlacements) && context.placementsBottom(physicsStackPlacements) <= context.STACK_Y_END + 0.01) {
    return { templateId: templates[0], placements: physicsStackPlacements, mergeSucceeded: true, splitReason: undefined, bodyFontPt: typography.bodyFontPt, visualScale: 1 };
  }
  if (orderedBlocks.some((block) => isPhysicsStageTitle(block) || isPhysicsSectionSubTitle(block))) {
    const compactTopPlacements = buildPhysicsContentPlacements(context, orderedBlocks, typography, 0.014);
    if (context.placementsFitBounds(compactTopPlacements) && context.placementsBottom(compactTopPlacements) <= context.STACK_Y_END + 0.01) {
      return { templateId: templates[0], placements: compactTopPlacements, mergeSucceeded: true, splitReason: undefined, bodyFontPt: typography.bodyFontPt, visualScale: 1 };
    }
  }
  const attempts = templates.map((template) => context.resolveSingleSlideLayout(orderedBlocks, template, typography, designProfile));
  return attempts.find((attempt) => attempt.mergeSucceeded) ?? attempts[0] ?? context.resolveSingleSlideLayout(orderedBlocks, context.chooseTemplate(orderedBlocks, designProfile), typography, designProfile);
}

export function isPhysicsLessonTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^\d+(?:\.\d+)*\S{0,16}实验[:：]/.test(text);
}

export function isPhysicsFrontMatterTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^(?:课程标准|学习目标|重点难点|教学目标|核心素养|教材分析|学情分析|考情分析)/.test(text);
}

export function isPhysicsStageTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return block.semanticRole === "stageTitle" || /(?:导|思|议|展|评|检|用).*环节设计/.test(text);
}

export function isPhysicsFrontMatterBody(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text" || isPhysicsStageTitle(block) || isPhysicsFrontMatterTitle(block)) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^(?:重点|难点|考向)[:：]/.test(text);
}

export function isPhysicsSectionSubTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^[一二三四五六七八九十]+[、．.]/.test(text) || /^第[一二三四五六七八九十]+/.test(text);
}

function repairPhysicsFrontMatterSlides(context: PhysicsLayoutContext, plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult) {
  const repaired: AiPlannedSlide[] = [];
  for (const slide of plannedSlides) {
    const blocks = context.blocksByIds(parseResult, slide.blockIds);
    const firstFrontMatterIndex = blocks.findIndex((block) => isPhysicsFrontMatterTitle(block));
    if (firstFrontMatterIndex <= 0 || !blocks.slice(0, firstFrontMatterIndex).some((block) => isPhysicsLessonTitle(block))) {
      repaired.push(slide);
      continue;
    }
    const leading = blocks.slice(0, firstFrontMatterIndex);
    const rest = blocks.slice(firstFrontMatterIndex);
    repaired.push(...context.rebuildPlannedSlidesFromGroups([leading, rest], [slide], "Split physics lesson cover from front-matter section to match classroom rhythm."));
  }
  return repaired;
}

function splitPhysicsFrontMatterPairs(context: PhysicsLayoutContext, plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult) {
  const repaired: AiPlannedSlide[] = [];
  for (const slide of plannedSlides) {
    const blocks = context.blocksByIds(parseResult, slide.blockIds);
    const splitIndex = blocks.findIndex((block, index) => index > 0 && isPhysicsFrontMatterTitle(block));
    if (splitIndex <= 0) {
      repaired.push(slide);
      continue;
    }
    const left = blocks.slice(0, splitIndex);
    const right = blocks.slice(splitIndex);
    repaired.push(...context.rebuildPlannedSlidesFromGroups([left, right], [slide], "Split adjacent physics front-matter sections into separate slides."));
  }
  return repaired;
}

function repairPhysicsTitleShellSlides(context: PhysicsLayoutContext, plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult, typography: TypographyProfile, designProfile: DesignProfile) {
  const repaired: AiPlannedSlide[] = [];
  let index = 0;
  while (index < plannedSlides.length) {
    const current = plannedSlides[index];
    const currentBlocks = context.blocksByIds(parseResult, current.blockIds);
    const currentIsMergeableShell =
      currentBlocks.length > 0 &&
      currentBlocks.every((block) => block.blockKind === "title" && block.visibility === "student" && !isPhysicsFrontMatterTitle(block)) &&
      (isPhysicsStageTitle(currentBlocks[0]) || isPhysicsSectionSubTitle(currentBlocks[0]));
    if (!currentIsMergeableShell || index >= plannedSlides.length - 1) {
      repaired.push(current);
      index += 1;
      continue;
    }
    const next = plannedSlides[index + 1];
    const nextBlocks = context.blocksByIds(parseResult, next.blockIds);
    const candidate = [...currentBlocks, ...nextBlocks];
    const following = plannedSlides[index + 2];
    const followingBlocks = following ? context.blocksByIds(parseResult, following.blockIds) : [];
    const currentStartsStage = isPhysicsStageTitle(currentBlocks[0]);
    const currentStartsSection = isPhysicsSectionSubTitle(currentBlocks[0]);
    const titleShellWithBody =
      currentBlocks.length > 1 &&
      currentBlocks.every((block) => block.blockKind === "title") &&
      nextBlocks.some((block) => block.blockKind !== "title");
    const shouldForceShortTitleWithNext =
      nextBlocks.length > 0 &&
      currentStartsStage &&
      context.textCharCount(candidate) <= (titleShellWithBody ? 760 : 520) &&
      context.visualCount(candidate) <= 1;
    const shouldForceStageLeadWithNext =
      nextBlocks.length > 0 &&
      currentStartsStage &&
      currentBlocks.length <= 2 &&
      (currentBlocks.length === 1 || currentBlocks.slice(1).every((block) => isPhysicsLeadInTitle(block))) &&
      nextBlocks.length <= 6 &&
      context.visualCount(candidate) === 0 &&
      context.textCharCount(candidate) <= 860;
    const titleLeadOnlyCandidate =
      currentStartsStage &&
      candidate.length <= 2 &&
      candidate.every((block) => block.blockKind === "title") &&
      candidate.slice(1).every((block) => isPhysicsLeadInTitle(block));
    const extendedStageLeadCandidate = [...candidate, ...followingBlocks];
    const shouldForceStageLeadWithFollowing =
      titleLeadOnlyCandidate &&
      followingBlocks.length > 0 &&
      followingBlocks.length <= 6 &&
      !followingBlocks.some((block) => isPhysicsStageTitle(block) || isPhysicsFrontMatterTitle(block)) &&
      context.visualCount(extendedStageLeadCandidate) === 0 &&
      context.textCharCount(extendedStageLeadCandidate) <= 860;
    const shouldForceSectionTitleWithNext =
      nextBlocks.length > 0 &&
      currentStartsSection &&
      context.textCharCount(candidate) <= (titleShellWithBody ? 560 : 360) &&
      context.visualCount(candidate) === 0;
    if (shouldForceStageLeadWithFollowing) {
      repaired.push(...context.rebuildPlannedSlidesFromGroups([extendedStageLeadCandidate], [current, next, following], "Merged physics stage lead-in with following body content."));
      index += 3;
      continue;
    }
    if (nextBlocks.length > 0 && (physicsGroupCanFit(context, candidate, typography, designProfile) || shouldForceShortTitleWithNext || shouldForceStageLeadWithNext || shouldForceSectionTitleWithNext)) {
      repaired.push(context.mergePlannedSlidePair(current, next, parseResult, "Merged physics title shell with following content."));
      index += 2;
      continue;
    }
    repaired.push(current);
    index += 1;
  }
  return repaired;
}

function isPhysicsShortContinuationSlide(context: PhysicsLayoutContext, blocks: SourceBlock[]) {
  return (
    blocks.length > 0 &&
    blocks.length <= 2 &&
    blocks.every((block) => block.visibility === "student" && block.editableLevel === "text" && !isPhysicsStageTitle(block) && !isPhysicsFrontMatterTitle(block)) &&
    contextLikeTextCount(blocks) <= 120 &&
    context.visualCount(blocks) === 0
  );
}

function contextLikeTextCount(blocks: SourceBlock[]) {
  return blocks.filter((block) => block.editableLevel === "text").reduce((sum, block) => sum + block.rawText.trim().length, 0);
}

function isPhysicsOptionLikeBlock(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^[A-D][.．、]/.test(text) || /[A-D][.．、]\S+.*[B-D][.．、]\S+/.test(text);
}

function isPhysicsQuestionStemLikeBlock(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /(?:若想|下列|回答下列|该同学可|____|________|第\d+条|测得|求得|波长|条纹)/.test(text);
}

function isPhysicsQuestionStemOptionSplit(blocks: SourceBlock[], splitIndex: number) {
  const left = blocks[splitIndex - 1];
  const right = blocks[splitIndex];
  if (!left || !right) {
    return false;
  }
  return (isPhysicsQuestionStemLikeBlock(left) && isPhysicsOptionLikeBlock(right)) || (isPhysicsOptionLikeBlock(left) && isPhysicsOptionLikeBlock(right));
}

function isPhysicsLeadInTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^【?(?:课本导读|自主学习|自主阅读|阅读|思考|问题导学|导学案)】?$/.test(text);
}

function physicsResolvedLayoutIsSafe(context: PhysicsLayoutContext, resolved: ResolvedSlideLayout) {
  return resolved.mergeSucceeded && context.placementsFitBounds(resolved.placements) && context.placementsFitPageWindow(resolved.placements);
}

function resolvePhysicsTitleShellWithBody(
  context: PhysicsLayoutContext,
  titleBlocks: SourceBlock[],
  bodyBlocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile,
  maxBodyBlocks: number
) {
  const bodyLimit = Math.min(bodyBlocks.length, maxBodyBlocks);
  for (let take = bodyLimit; take >= 1; take -= 1) {
    const candidate = [...titleBlocks, ...bodyBlocks.slice(0, take)];
    const resolved = resolveBestPhysicsSlideLayout(context, candidate, typography, designProfile);
    if (physicsResolvedLayoutIsSafe(context, resolved)) {
      return {
        candidate,
        remainingBlocks: bodyBlocks.slice(take),
        resolved
      };
    }
  }
  return null;
}

function resolveForcedPhysicsTitleShellWithBody(
  context: PhysicsLayoutContext,
  titleBlocks: SourceBlock[],
  bodyBlocks: SourceBlock[],
  typography: TypographyProfile
): { candidate: SourceBlock[]; remainingBlocks: SourceBlock[]; resolved: ResolvedSlideLayout } | null {
  if (!titleBlocks.length || !bodyBlocks.length) {
    return null;
  }

  const candidate: SourceBlock[] = [];
  const placements: Placement[] = [
    {
      blockId: titleBlocks[0].id,
      regionId: "forced_stage_title",
      frame: { x: 0.08, y: 0.13, w: 0.82, h: 0.13 }
    }
  ];
  candidate.push(titleBlocks[0]);

  let cursorY = 0.29;
  if (titleBlocks[1]) {
    placements.push({
      blockId: titleBlocks[1].id,
      regionId: "forced_stage_lead",
      frame: { x: 0.10, y: cursorY, w: 0.78, h: 0.075 }
    });
    candidate.push(titleBlocks[1]);
    cursorY = 0.42;
  }

  let consumedBodyCount = 0;
  for (const [index, block] of bodyBlocks.entries()) {
    const height = physicsTextHeight(context, block, typography, 0.80);
    if (cursorY + height > 0.93) {
      break;
    }
    placements.push({
      blockId: block.id,
      regionId: `forced_stage_body_${index + 1}`,
      frame: { x: 0.10, y: cursorY, w: 0.80, h: height }
    });
    candidate.push(block);
    consumedBodyCount += 1;
    cursorY += height + 0.016;
  }

  if (!context.placementsFitBounds(placements)) {
    return null;
  }

  return {
    candidate,
    remainingBlocks: bodyBlocks.slice(consumedBodyCount),
    resolved: {
      templateId: "titleThenBodyCompact",
      placements,
      mergeSucceeded: true,
      splitReason: undefined,
      bodyFontPt: typography.bodyFontPt,
      visualScale: 1
    }
  };
}

function appendPhysicsOptionPlacements(context: PhysicsLayoutContext, current: LayoutSlide, optionBlocks: SourceBlock[]): Placement[] | null {
  const bottom = context.placementsBottom(current.placements);
  const optionHeight = optionBlocks.length <= 1 ? 0.11 : 0.09 * optionBlocks.length;
  const startY = Math.min(0.80, Math.max(bottom + 0.014, 0.66));
  if (startY + optionHeight > 0.93) {
    return null;
  }
  return [
    ...current.placements,
    ...optionBlocks.map((block, index) => ({
      blockId: block.id,
      regionId: `merged_option_${index + 1}`,
      frame: {
        x: 0.08,
        y: startY + index * 0.09,
        w: 0.84,
        h: 0.08
      }
    }))
  ];
}

function isPhysicsShortSectionContinuationSlide(context: PhysicsLayoutContext, blocks: SourceBlock[]) {
  return isPhysicsShortContinuationSlide(context, blocks) || (blocks.length === 1 && isPhysicsSectionSubTitle(blocks[0]) && contextLikeTextCount(blocks) <= 80);
}

function repairPhysicsShortContinuationSlides(context: PhysicsLayoutContext, plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult, typography: TypographyProfile, designProfile: DesignProfile) {
  const repaired: AiPlannedSlide[] = [];
  let index = 0;
  while (index < plannedSlides.length) {
    const current = plannedSlides[index];
    let currentBlocks = context.blocksByIds(parseResult, current.blockIds);
    if (!isPhysicsShortSectionContinuationSlide(context, currentBlocks) || index >= plannedSlides.length - 1) {
      repaired.push(current);
      index += 1;
      continue;
    }
    const windowSlides = [current];
    let combinedBlocks = [...currentBlocks];
    let endExclusive = index + 1;
    while (endExclusive < plannedSlides.length && windowSlides.length < 6) {
      const next = plannedSlides[endExclusive];
      const nextBlocks = context.blocksByIds(parseResult, next.blockIds);
      if (!isPhysicsShortSectionContinuationSlide(context, nextBlocks)) {
        break;
      }
      const candidate = [...combinedBlocks, ...nextBlocks];
      if (contextLikeTextCount(candidate) > 520) {
        break;
      }
      const shortTextOnlyCandidate = context.visualCount(candidate) === 0 && candidate.length <= 6 && contextLikeTextCount(candidate) <= 320;
      if (!shortTextOnlyCandidate && !physicsGroupCanFit(context, candidate, typography, designProfile)) {
        break;
      }
      windowSlides.push(next);
      combinedBlocks = candidate;
      endExclusive += 1;
    }
    if (windowSlides.length > 1) {
      repaired.push(...context.rebuildPlannedSlidesFromGroups([combinedBlocks], windowSlides, "Merged short physics continuation lines into a denser slide."));
      index = endExclusive;
      continue;
    }
    repaired.push(current);
    index += 1;
  }
  return repaired;
}

function compactPhysicsShortCandidateGroups(context: PhysicsLayoutContext, groups: SourceBlock[][], typography: TypographyProfile, designProfile: DesignProfile) {
  const compacted: SourceBlock[][] = [];
  let index = 0;
  while (index < groups.length) {
    let current = [...groups[index]];
    if (!isPhysicsShortSectionContinuationSlide(context, current)) {
      compacted.push(current);
      index += 1;
      continue;
    }
    let endExclusive = index + 1;
    while (endExclusive < groups.length) {
      const next = groups[endExclusive];
      if (!isPhysicsShortSectionContinuationSlide(context, next)) {
        break;
      }
      const candidate = [...current, ...next];
      if (contextLikeTextCount(candidate) > 520) {
        break;
      }
      const shortTextOnlyCandidate = context.visualCount(candidate) === 0 && candidate.length <= 6 && contextLikeTextCount(candidate) <= 320;
      if (!shortTextOnlyCandidate && !physicsGroupCanFit(context, candidate, typography, designProfile)) {
        break;
      }
      current = candidate;
      endExclusive += 1;
    }
    compacted.push(current);
    index = endExclusive;
  }
  return compacted;
}

export function compactPhysicsCandidateGroups(context: PhysicsLayoutContext, groups: SourceBlock[][], typography: TypographyProfile, designProfile: DesignProfile) {
  const shellCompacted: SourceBlock[][] = [];
  let index = 0;
  while (index < groups.length) {
    const current = groups[index];
    const next = groups[index + 1];
    const currentIsShell = current.length === 1 && (isPhysicsStageTitle(current[0]) || isPhysicsSectionSubTitle(current[0]));
    if (currentIsShell && next?.length) {
      const candidate = [...current, ...next];
      const shortEnough = contextLikeTextCount(candidate) <= 620 && context.visualCount(candidate) <= 1;
      if (shortEnough || physicsGroupCanFit(context, candidate, typography, designProfile)) {
        shellCompacted.push(candidate);
        index += 2;
        continue;
      }
    }
    shellCompacted.push(current);
    index += 1;
  }
  return compactPhysicsShortCandidateGroups(context, shellCompacted, typography, designProfile);
}

function choosePhysicsOverflowSplitIndex(context: PhysicsLayoutContext, blocks: SourceBlock[]) {
  const ordered = [...blocks].sort((left, right) => left.order - right.order);
  if (ordered.length <= 1) return 1;
  const midpoint = ordered.length / 2;
  const candidates = context.semanticSplitCandidates(ordered).filter((index) => index > 0 && index < ordered.length);
  const allowedCandidates = candidates.filter((index) => !isPhysicsQuestionStemOptionSplit(ordered, index));
  const visualBoundary = candidates
    .filter((index) => !isPhysicsQuestionStemOptionSplit(ordered, index) && (context.isVisualHeavy(ordered[index]) || context.isVisualHeavy(ordered[index - 1])))
    .sort((left, right) => Math.abs(left - midpoint) - Math.abs(right - midpoint))[0];
  if (visualBoundary) {
    return visualBoundary;
  }
  const nearestAllowed = allowedCandidates.sort((left, right) => Math.abs(left - midpoint) - Math.abs(right - midpoint))[0];
  if (nearestAllowed) {
    return nearestAllowed;
  }
  const fallback = Math.ceil(midpoint);
  if (!isPhysicsQuestionStemOptionSplit(ordered, fallback)) {
    return fallback;
  }
  for (let distance = 1; distance < ordered.length; distance += 1) {
    const left = fallback - distance;
    if (left > 0 && !isPhysicsQuestionStemOptionSplit(ordered, left)) {
      return left;
    }
    const right = fallback + distance;
    if (right < ordered.length && !isPhysicsQuestionStemOptionSplit(ordered, right)) {
      return right;
    }
  }
  return fallback;
}

export function splitPhysicsOverflowGroups(context: PhysicsLayoutContext, groups: SourceBlock[][], typography: TypographyProfile, designProfile: DesignProfile): SourceBlock[][] {
  const output: SourceBlock[][] = [];
  for (const group of groups) {
    const ordered = [...group].sort((left, right) => left.order - right.order);
    if (ordered.length <= 1 || physicsGroupCanFit(context, ordered, typography, designProfile)) {
      output.push(ordered);
      continue;
    }
    const splitIndex = choosePhysicsOverflowSplitIndex(context, ordered);
    const left = ordered.slice(0, splitIndex);
    const right = ordered.slice(splitIndex);
    if (!left.length || !right.length) {
      output.push(ordered);
      continue;
    }
    output.push(...splitPhysicsOverflowGroups(context, [left, right], typography, designProfile));
  }
  return output;
}

export function repairPhysicsClassroomRhythmSlides(context: PhysicsLayoutContext, plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult, typography: TypographyProfile, designProfile: DesignProfile) {
  let repaired = repairPhysicsFrontMatterSlides(context, plannedSlides, parseResult);
  repaired = splitPhysicsFrontMatterPairs(context, repaired, parseResult);
  repaired = repairPhysicsTitleShellSlides(context, repaired, parseResult, typography, designProfile);
  repaired = repairPhysicsShortContinuationSlides(context, repaired, parseResult, typography, designProfile);
  repaired = splitPhysicsFrontMatterPairs(context, repaired, parseResult);
  return repaired;
}

export function compactPhysicsShortLayoutSlides(context: PhysicsLayoutContext, slides: LayoutSlide[], parseResult: DocumentParseResult, typography: TypographyProfile, designProfile: DesignProfile) {
  const frontMatterCompacted: LayoutSlide[] = [];
  for (const current of slides) {
    const currentBlocks = context.blocksByIds(parseResult, current.placements.map((placement) => placement.blockId));
    const previous = frontMatterCompacted[frontMatterCompacted.length - 1];
    const previousBlocks = previous ? context.blocksByIds(parseResult, previous.placements.map((placement) => placement.blockId)) : [];
    const canMergeIntoPreviousFrontMatter =
      previous &&
      currentBlocks.length === 1 &&
      isPhysicsFrontMatterBody(currentBlocks[0]) &&
      previousBlocks.some((block) => isPhysicsFrontMatterTitle(block)) &&
      contextLikeTextCount([...previousBlocks, ...currentBlocks]) <= 520;
    if (!canMergeIntoPreviousFrontMatter) {
      frontMatterCompacted.push(current);
      continue;
    }
    const combinedBlocks = [...previousBlocks, ...currentBlocks];
    const resolved = resolveBestPhysicsSlideLayout(context, combinedBlocks, typography, designProfile);
    previous.templateId = resolved.templateId;
    previous.placements = context.sanitizePlacements(context.orderPlacementsBySource(resolved.placements, combinedBlocks));
    previous.sourceSequence = context.sourceSequence(combinedBlocks);
    previous.placementSequence = previous.placements.map((placement) => placement.blockId);
    previous.mergeSucceeded = true;
    previous.splitReason = undefined;
    previous.mergeReason = "Merged short physics front-matter line into parent slide.";
    previous.semanticRoles = Array.from(new Set(combinedBlocks.map((block) => block.semanticRole)));
    previous.overflowHandled = true;
    previous.warnings = [...previous.warnings.filter((warning) => !warning.startsWith("Pagination reason:")), "Merged short physics front-matter line into parent slide."];
  }
  const titleShellCompacted: LayoutSlide[] = [];
  let shellIndex = 0;
  while (shellIndex < frontMatterCompacted.length) {
    const current = frontMatterCompacted[shellIndex];
    const next = frontMatterCompacted[shellIndex + 1];
    const currentBlocks = context.blocksByIds(parseResult, current.placements.map((placement) => placement.blockId));
    const nextBlocks = next ? context.blocksByIds(parseResult, next.placements.map((placement) => placement.blockId)) : [];
    const currentIsTitleShell =
      currentBlocks.length > 0 &&
      currentBlocks.every((block) => block.blockKind === "title" && block.visibility === "student" && !isPhysicsFrontMatterTitle(block)) &&
      (isPhysicsStageTitle(currentBlocks[0]) || isPhysicsSectionSubTitle(currentBlocks[0]));
    const nextBodyBlocks = nextBlocks.filter((block) => block.blockKind !== "title" && block.visibility === "student");
    const nextIsBodyOnly = nextBlocks.length > 0 && nextBodyBlocks.length === nextBlocks.length;
    const forceCompactStageBody =
      currentIsTitleShell &&
      nextIsBodyOnly &&
      context.visualCount([...currentBlocks, ...nextBodyBlocks]) === 0 &&
      contextLikeTextCount([...currentBlocks, ...nextBodyBlocks]) <= 760;
    const compactedTitleShell =
      forceCompactStageBody
        ? resolvePhysicsTitleShellWithBody(context, currentBlocks, nextBodyBlocks, typography, designProfile, currentBlocks.length >= 2 ? 4 : 3)
        : null;
    const forcedResolved = forceCompactStageBody && !compactedTitleShell ? resolveForcedPhysicsTitleShellWithBody(context, currentBlocks, nextBodyBlocks, typography) : null;
    if (!next || (!compactedTitleShell && !forcedResolved)) {
      titleShellCompacted.push(current);
      shellIndex += 1;
      continue;
    }
    const candidate = compactedTitleShell
      ? compactedTitleShell.candidate
      : forcedResolved!.candidate;
    const remainingNextBlocks = compactedTitleShell ? compactedTitleShell.remainingBlocks : forcedResolved!.remainingBlocks;
    const resolved = compactedTitleShell ? compactedTitleShell.resolved : forcedResolved!.resolved;

    titleShellCompacted.push({
      ...current,
      templateId: resolved.templateId,
      placements: context.sanitizePlacements(context.orderPlacementsBySource(resolved.placements, candidate)),
      sourceSequence: context.sourceSequence(candidate),
      placementSequence: context.orderPlacementsBySource(resolved.placements, candidate).map((placement) => placement.blockId),
      mergeSucceeded: true,
      splitReason: undefined,
      mergeReason: "Merged physics title shell with following body content.",
      semanticRoles: Array.from(new Set(candidate.map((block) => block.semanticRole))),
      bodyFontPt: typography.bodyFontPt,
      visualScale: resolved.visualScale,
      teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
      warnings: [
        ...current.warnings.filter((warning) => !warning.startsWith("Pagination reason:")),
        "Merged physics title shell with following body content."
      ],
      overflowHandled: true
    });
    if (remainingNextBlocks.length > 0) {
      const remainingResolved = resolveBestPhysicsSlideLayout(context, remainingNextBlocks, typography, designProfile);
      titleShellCompacted.push({
        ...next,
        templateId: remainingResolved.templateId,
        placements: context.sanitizePlacements(context.orderPlacementsBySource(remainingResolved.placements, remainingNextBlocks)),
        sourceSequence: context.sourceSequence(remainingNextBlocks),
        placementSequence: context.orderPlacementsBySource(remainingResolved.placements, remainingNextBlocks).map((placement) => placement.blockId),
        mergeReason: undefined,
        splitReason: remainingResolved.splitReason,
        semanticRoles: Array.from(new Set(remainingNextBlocks.map((block) => block.semanticRole))),
        bodyFontPt: typography.bodyFontPt,
        visualScale: remainingResolved.visualScale
      });
    }
    shellIndex += 2;
  }

  const compacted: LayoutSlide[] = [];
  let index = 0;
  while (index < titleShellCompacted.length) {
    const current = titleShellCompacted[index];
    const currentBlocks = context.blocksByIds(parseResult, current.placements.map((placement) => placement.blockId));
    const next = titleShellCompacted[index + 1];
    const nextBlocks = next ? context.blocksByIds(parseResult, next.placements.map((placement) => placement.blockId)) : [];
    const leadingNextOptions: SourceBlock[] = [];
    for (const block of nextBlocks) {
      if (!isPhysicsOptionLikeBlock(block)) {
        break;
      }
      leadingNextOptions.push(block);
    }
    const currentEndsWithOptions = currentBlocks.some((block) => isPhysicsOptionLikeBlock(block));
    if (next && currentEndsWithOptions && leadingNextOptions.length > 0) {
      const candidate = [...currentBlocks, ...leadingNextOptions];
      const resolved = resolveBestPhysicsSlideLayout(context, candidate, typography, designProfile);
      const remainingNextBlocks = nextBlocks.slice(leadingNextOptions.length);
      const forcedOptionPlacements = physicsResolvedLayoutIsSafe(context, resolved) ? null : appendPhysicsOptionPlacements(context, current, leadingNextOptions);
      if ((physicsResolvedLayoutIsSafe(context, resolved) || forcedOptionPlacements) && remainingNextBlocks.length > 0) {
        const nextPlacements = forcedOptionPlacements ?? context.sanitizePlacements(context.orderPlacementsBySource(resolved.placements, candidate));
        compacted.push({
          ...current,
          templateId: forcedOptionPlacements ? current.templateId : resolved.templateId,
          placements: nextPlacements,
          sourceSequence: context.sourceSequence(candidate),
          placementSequence: nextPlacements.map((placement) => placement.blockId),
          mergeSucceeded: true,
          splitReason: undefined,
          mergeReason: "Merged physics answer options with their question stem.",
          semanticRoles: Array.from(new Set(candidate.map((block) => block.semanticRole))),
          bodyFontPt: typography.bodyFontPt,
          visualScale: forcedOptionPlacements ? current.visualScale : resolved.visualScale,
          teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
          warnings: [...current.warnings.filter((warning) => !warning.startsWith("Pagination reason:")), "Merged physics answer options with their question stem."],
          overflowHandled: true
        });
        const remainingResolved = resolveBestPhysicsSlideLayout(context, remainingNextBlocks, typography, designProfile);
        titleShellCompacted[index + 1] = {
          ...next,
          templateId: remainingResolved.templateId,
          placements: context.sanitizePlacements(context.orderPlacementsBySource(remainingResolved.placements, remainingNextBlocks)),
          sourceSequence: context.sourceSequence(remainingNextBlocks),
          placementSequence: context.orderPlacementsBySource(remainingResolved.placements, remainingNextBlocks).map((placement) => placement.blockId),
          splitReason: remainingResolved.splitReason,
          semanticRoles: Array.from(new Set(remainingNextBlocks.map((block) => block.semanticRole))),
          bodyFontPt: typography.bodyFontPt,
          visualScale: remainingResolved.visualScale
        };
        index += 1;
        continue;
      }
    }
    const currentIsShortBodyTail =
      currentBlocks.length === 1 &&
      currentBlocks[0].blockKind !== "title" &&
      currentBlocks[0].visibility === "student" &&
      contextLikeTextCount(currentBlocks) <= 80 &&
      context.visualCount(currentBlocks) === 0;
    const nextStartsHardBoundary =
      nextBlocks.length > 0 &&
      nextBlocks.some((block) => isPhysicsFrontMatterTitle(block));
    const nextCanReceiveShortTail =
      nextBlocks.length > 0 &&
      !nextStartsHardBoundary &&
      context.visualCount(nextBlocks) <= 1 &&
      contextLikeTextCount([...currentBlocks, ...nextBlocks]) <= 760;
    if (currentIsShortBodyTail && next && nextCanReceiveShortTail) {
      const candidate = [...currentBlocks, ...nextBlocks];
      const resolved = resolveBestPhysicsSlideLayout(context, candidate, typography, designProfile);
      if (physicsResolvedLayoutIsSafe(context, resolved)) {
        compacted.push({
          ...next,
          templateId: resolved.templateId,
          placements: context.sanitizePlacements(context.orderPlacementsBySource(resolved.placements, candidate)),
          sourceSequence: context.sourceSequence(candidate),
          placementSequence: context.orderPlacementsBySource(resolved.placements, candidate).map((placement) => placement.blockId),
          mergeSucceeded: true,
          splitReason: undefined,
          mergeReason: "Merged short physics body tail with following slide.",
          semanticRoles: Array.from(new Set(candidate.map((block) => block.semanticRole))),
          bodyFontPt: typography.bodyFontPt,
          visualScale: resolved.visualScale,
          teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
          warnings: [...next.warnings.filter((warning) => !warning.startsWith("Pagination reason:")), "Merged short physics body tail with following slide."],
          overflowHandled: true
        });
        index += 2;
        continue;
      }
    }
    if (!isPhysicsShortSectionContinuationSlide(context, currentBlocks)) {
      compacted.push(current);
      index += 1;
      continue;
    }
    const windowSlides = [current];
    let combinedBlocks = [...currentBlocks];
    let endExclusive = index + 1;
    while (endExclusive < titleShellCompacted.length && windowSlides.length < 6) {
      const next = titleShellCompacted[endExclusive];
      const nextBlocks = context.blocksByIds(parseResult, next.placements.map((placement) => placement.blockId));
      if (!isPhysicsShortSectionContinuationSlide(context, nextBlocks)) {
        break;
      }
      const candidate = [...combinedBlocks, ...nextBlocks];
      const shortTextOnlyCandidate = context.visualCount(candidate) === 0 && candidate.length <= 6 && contextLikeTextCount(candidate) <= 360;
      if (!shortTextOnlyCandidate && !physicsGroupCanFit(context, candidate, typography, designProfile)) {
        break;
      }
      combinedBlocks = candidate;
      windowSlides.push(next);
      endExclusive += 1;
    }
    if (windowSlides.length <= 1) {
      compacted.push(current);
      index += 1;
      continue;
    }
    const resolved = resolveBestPhysicsSlideLayout(context, combinedBlocks, typography, designProfile);
    const sourcePages = Array.from(new Set(combinedBlocks.map((block) => block.sourcePage)));
    const teacherNoteIds = Array.from(new Set(windowSlides.flatMap((slide) => slide.teacherNoteIds)));
    compacted.push({
      ...current,
      sourcePage: sourcePages[0] ?? current.sourcePage,
      title: combinedBlocks.find((block) => block.blockKind === "title")?.rawText ?? current.title,
      templateId: resolved.templateId,
      placements: context.sanitizePlacements(context.orderPlacementsBySource(resolved.placements, combinedBlocks)),
      sourceSequence: context.sourceSequence(combinedBlocks),
      placementSequence: context.orderPlacementsBySource(resolved.placements, combinedBlocks).map((placement) => placement.blockId),
      mergeSucceeded: true,
      splitReason: undefined,
      mergeReason: "Merged adjacent short physics continuation slides.",
      semanticRoles: Array.from(new Set(combinedBlocks.map((block) => block.semanticRole))),
      bodyFontPt: typography.bodyFontPt,
      visualScale: resolved.visualScale,
      teacherNoteIds,
      warnings: [...current.warnings.filter((warning) => !warning.startsWith("Pagination reason:")), "Merged adjacent short physics continuation slides."],
      overflowHandled: true
    });
    index = endExclusive;
  }
  return compacted.map((slide, slideIndex) => ({ ...slide, order: slideIndex + 1 }));
}

export const physicsLayoutProfile: LayoutSubjectProfile = {
  id: "physics",
  matches: (request) => request.subject === "physics",
  resolve: () => "physics"
};
