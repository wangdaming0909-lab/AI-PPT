import { DesignProfile, DocumentParseResult, GenerateRequest, LayoutSlide, Placement, SourceBlock, TemplateId } from "../../types";
import { ResolvedSlideLayout, TypographyProfile } from "../core/types";
import { LayoutSubjectProfile, PaginationProfile } from "./types";

type EnglishRegion = "general" | "vocabulary" | "practice";

function isEnglishNumberedListLikeText(text: string) {
  const normalized = String(text ?? "").trim();
  if (!normalized) {
    return false;
  }
  return /^(?:\(?\d{1,2}\)?[.\uff0e\u3001]?|[①②③④⑤⑥⑦⑧⑨⑩]|[IVXivx]+[.\uff0e\u3001])\s*\S+/.test(normalized);
}

function isEnglishLongExplanationText(text: string) {
  const normalized = String(text ?? "").replace(/\s+/g, " ").trim();
  if (!normalized) {
    return false;
  }
  const mixedLanguage = /[A-Za-z].*[\u4e00-\u9fff]|[\u4e00-\u9fff].*[A-Za-z]/.test(normalized);
  return normalized.length >= 150 || (mixedLanguage && normalized.length >= 110) || (/[;:,.?!，。；：]/.test(normalized) && normalized.length >= 90);
}

function isEnglishAiFirstBodyLikeText(text: string) {
  const normalized = String(text ?? "").replace(/\s+/g, " ").trim();
  if (!normalized) {
    return false;
  }
  return (
    isEnglishNumberedListLikeText(normalized) ||
    /^[A-Za-z][A-Za-z' -]{0,40}\s+(?:n|v|vi|vt|adj|adv|prep|conj|pron)\./i.test(normalized) ||
    /^[*•]?[A-Za-z][A-Za-z' -]{0,40}\s+(?:n|v|vi|vt|adj|adv|prep|conj|pron)\./i.test(normalized) ||
    /[\u4e00-\u9fff]/.test(normalized) && /(?:n|v|vi|vt|adj|adv|prep|conj|pron)\./i.test(normalized)
  );
}

export type EnglishLayoutContext = {
  clamp: (value: number, min: number, max: number) => number;
  isTextOnlyGroup: (blocks: SourceBlock[]) => boolean;
  attemptElasticPageFit: (placements: Placement[], blocks: SourceBlock[], minGap: number) => Placement[] | null;
  sanitizePlacements: (placements: Placement[]) => Placement[];
  placementsBottom: (placements: Placement[]) => number;
  placementsTop: (placements: Placement[]) => number;
  translatePlacementsY: (placements: Placement[], deltaY: number) => Placement[];
  chooseTemplateForProfile: (
    blocks: SourceBlock[],
    designProfile: DesignProfile,
    profile: PaginationProfile,
    suggested?: TemplateId | null
  ) => TemplateId;
  resolveSingleSlideLayout: (
    blocks: SourceBlock[],
    templateId: TemplateId,
    typography: TypographyProfile,
    designProfile: DesignProfile
  ) => ResolvedSlideLayout;
  pageFitMinGap: number;
  pageFitTargetBottom: number;
  englishContentSafeTop: number;
  blocksByIds: (parseResult: DocumentParseResult, blockIds: string[]) => SourceBlock[];
  groupsAreConsecutive: (left: SourceBlock[], right: SourceBlock[], parseResult: DocumentParseResult) => boolean;
  isStrongBoundary: (block: SourceBlock) => boolean;
  isEnglishTitleShellGroup: (blocks: SourceBlock[]) => boolean;
  isEnglishContentRichSlide: (slide: LayoutSlide, blocks: SourceBlock[]) => boolean;
  isEnglishShortStructuralHeadingBlock: (block?: SourceBlock) => boolean;
  isEnglishShortStructuralHeadingSlide: (slide: LayoutSlide, blocks: SourceBlock[]) => boolean;
  mergeEnglishTitleShellLayoutSlides: (left: LayoutSlide, right: LayoutSlide, leftBlocks: SourceBlock[], rightBlocks: SourceBlock[]) => LayoutSlide | null;
  tryAbsorbEnglishShellPrefix: (
    leftSlide: LayoutSlide,
    rightSlide: LayoutSlide,
    leftBlocks: SourceBlock[],
    rightBlocks: SourceBlock[]
  ) =>
    | {
        mergedLeft: LayoutSlide;
        mergedRight: LayoutSlide;
        prefixLength: number;
        score: number;
      }
    | null;
  shouldMergeEnglishSlides: (left: SourceBlock[], right: SourceBlock[], parseResult: DocumentParseResult) => boolean;
  rebuildEnglishSlideFromBlocks: (params: {
    sourceSlide: LayoutSlide;
    blocks: SourceBlock[];
    order: number;
    reason: string;
  }) => LayoutSlide | null;
};

export function normalizeEnglishSemanticText(text: string) {
  return String(text ?? "").toLowerCase().replace(/\s+/g, " ").trim();
}

export function isEnglishSkillStageTitle(block?: { visibility?: string; editableLevel?: string; rawText?: string }) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeEnglishSemanticText(block.rawText ?? "").replace(/[:\uff1a]$/, "");
  if (!text || text.length > 42) {
    return false;
  }
  return /^(lead[- ]?in|warm[- ]?up|pre[- ]?reading|while[- ]?reading|post[- ]?reading|reading|listening|speaking|writing|grammar|vocabulary|language points?|practice|summary|homework)$/.test(text);
}

export function isEnglishExerciseLikeBlock(block?: { visibility?: string; editableLevel?: string; rawText?: string }) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const raw = String(block.rawText ?? "").replace(/\s+/g, " ").trim();
  const text = normalizeEnglishSemanticText(raw);
  return (
    /^[a-d][.)\u3001\uff0e]/i.test(raw) ||
    /\b(fill in|complete|choose|answer|match|rewrite|translate|read and answer|true or false)\b/.test(text) ||
    /_{2,}/.test(raw)
  );
}

export function isEnglishLanguagePointBlock(block?: { visibility?: string; editableLevel?: string; rawText?: string }) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  return /\b(vocabulary|words?|phrases?|grammar|sentence pattern|language points?)\b/.test(normalizeEnglishSemanticText(block.rawText ?? ""));
}

export function isEnglishSectionOrTopicTitle(block?: { visibility?: string; editableLevel?: string; blockKind?: string; rawText?: string }) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  if (isEnglishSkillStageTitle(block)) {
    return true;
  }
  if (block.blockKind !== "title") {
    return false;
  }
  const text = String(block.rawText ?? "").replace(/\s+/g, " ").trim();
  return text.length <= 64 && (/^(?:Task\s*\d+|[IVX]+[.\uff0e\u3001]|Unit\s+\d+|Lesson\s+\d+)/i.test(text) || isEnglishLanguagePointBlock(block));
}

export function isEnglishVocabularyInlineCue(block?: { visibility?: string; editableLevel?: string; rawText?: string }) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = String(block.rawText ?? "").replace(/\s+/g, " ").trim();
  if (!text || text.length > 90) {
    return false;
  }
  if (
    /^(?:\d{1,2}[.\uff0e\u3001]?\s*)?(?:answer key|answers?|translation|translate)$/i.test(text) ||
    /^(?:[①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}[.\uff0e\u3001、])\s*(?:【?(?:答案|解析|翻译)】?)$/.test(text) ||
    /^(?:【?(?:答案|解析|翻译)】?|(?:答案|解析|翻译|句意)[:：])/.test(text)
  ) {
    return false;
  }
  return (
    /^(?:\d{1,2}[.\uff0e\u3001]?\s*)?(?:answer key|answers?|translation|translate|sentence completion|complete the sentences?)$/i.test(text) ||
    /^(?:[①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}[.\uff0e\u3001、])\s*(?:【?(?:答案|解析|翻译)】?|[A-Za-z][A-Za-z' -]{1,40}|.+_{2,}.+)$/.test(text) ||
    /^(?:【?(?:答案|解析|翻译)】?|(?:答案|解析|翻译|句意)[:：])/.test(text) ||
    /(?:_{2,}|\([^)]{0,24}(?:之后|之前|语态|形式|单数|复数|tense|form)[^)]{0,24}\))/.test(text) ||
    /\/[^/]{1,32}\//.test(text) ||
    /(?:^|\s)(?:n|v|vi|vt|adj|adv|prep|conj|pron)\./i.test(text)
  );
}

export function isEnglishVocabularyEntryBlock(block?: { visibility?: string; editableLevel?: string; rawText?: string }) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = String(block.rawText ?? "").replace(/\s+/g, " ").trim();
  if (!text || text.length > 140 || !/[\u4e00-\u9fff]/.test(text)) {
    return false;
  }
  const body = text
    .replace(/^(?:\(?\d{1,2}\)?[.\uff0e\u3001]?|[①②③④⑤⑥⑦⑧⑨⑩])\s*/, "")
    .replace(/^[*•]\s*/, "")
    .trim();
  const compactPosEntry =
    /^(?:[A-Za-z][A-Za-z'/-]*)(?:\s+[A-Za-z][A-Za-z'/-]*){0,5}(?:\s*)(?:n|v|vi|vt|vz|adj|adv|prep|conj|pron|num|art|int|aux)\.[\u4e00-\u9fff(（]/i;
  if (compactPosEntry.test(body)) {
    return true;
  }
  return /^(?:[A-Za-z][A-Za-z'/-]*)(?:\s+[A-Za-z][A-Za-z'/-]*){1,5}\s+[\u4e00-\u9fff(（]/.test(body);
}

export function isEnglishMajorSectionHeadingText(text: string) {
  const normalized = String(text ?? "").replace(/\s+/g, "");
  if (!normalized) {
    return false;
  }
  return /^(?:\u3010)?(?:\u8bfe\u7a0b\u6807\u51c6|\u5b66\u4e60\u76ee\u6807|\u6559\u5b66\u76ee\u6807|\u91cd\u96be\u70b9|\u91cd\u70b9\u96be\u70b9|\u77e5\u8bc6\u76ee\u6807|\u80fd\u529b\u76ee\u6807|\u60c5\u611f\u76ee\u6807|\u5b66\u4e60\u4efb\u52a1|\u6d3b\u52a8\u76ee\u6807|\u672c\u8bfe\u76ee\u6807|\u6838\u5fc3\u7d20\u517b|\u5bfc\u5b66\u6d41\u7a0b|\u57fa\u7840\u611f\u77e5)(?:\u3011)?$/.test(normalized);
}

export function isEnglishTrueTeachingStageText(text: string) {
  const normalized = String(text ?? "").replace(/\s+/g, "");
  if (!normalized) {
    return false;
  }
  return /(?:\u5bfc|\u601d|\u8bae|\u5c55|\u8bc4|\u68c0|\u7528)\u201d?\u73af\u8282\u8bbe\u8ba1|(?:\u5bfc|\u601d|\u8bae|\u5c55|\u8bc4|\u68c0|\u7528)\u73af\u8282\u8bbe\u8ba1|^(?:[\u4e00-\u9fff\d]+[.\uff0e\u3001\uff1a:])?(?:\u5bfc|\u601d|\u8bae|\u5c55|\u8bc4|\u68c0|\u7528)(?:\u5165|\u601d|[:\uff1a]|$)/.test(normalized);
}

function englishDisplayWidth(text: string) {
  return Array.from(String(text ?? "")).reduce((sum, char) => {
    if (/[\u4e00-\u9fff]/.test(char)) return sum + 1;
    if (/[A-Z]/.test(char)) return sum + 0.72;
    if (/[a-z0-9]/.test(char)) return sum + 0.58;
    if (/\s/.test(char)) return sum + 0.28;
    return sum + 0.5;
  }, 0);
}

function englishCompactUnitsPerLine(text: string, region: EnglishRegion) {
  const normalized = String(text ?? "").trim();
  if (region === "vocabulary") return 34;
  if (region === "practice") return 36;
  if (/^(?:\d+[.．、]|[①②③④⑤⑥⑦⑧⑨⑩])/.test(normalized) && /[\u4e00-\u9fffA-Za-z]/.test(normalized)) return 34;
  if (normalized.length > 220) return 24;
  if (normalized.length > 160) return 26;
  if (normalized.length > 120) return 28;
  if (/[A-Za-z].*[\u4e00-\u9fff]|[\u4e00-\u9fff].*[A-Za-z]/.test(normalized)) return 30;
  return 32;
}

function estimateEnglishDisplayLines(text: string, unitsPerLine: number) {
  const explicitLines = String(text ?? "").split(/\n+/).filter((line) => line.trim());
  if (!explicitLines.length) {
    return 1;
  }
  return explicitLines.reduce((sum, line) => sum + Math.max(1, Math.ceil(englishDisplayWidth(line) / unitsPerLine)), 0);
}

function englishCompactTextHeight(
  text: string,
  params: { isTitle?: boolean; isStageTitle?: boolean; region?: EnglishRegion },
  clamp: EnglishLayoutContext["clamp"]
) {
  const region = params.region ?? "general";
  const lineCount = estimateEnglishDisplayLines(text, englishCompactUnitsPerLine(text, region));
  const normalized = String(text ?? "").trim();
  const mixedLanguage = /[A-Za-z].*[\u4e00-\u9fff]|[\u4e00-\u9fff].*[A-Za-z]/.test(normalized);
  const densePunctuation = /[;:,.?!，。；：]/.test(normalized);
  if (params.isStageTitle) {
    return clamp(0.062 + lineCount * 0.031, 0.092, 0.13);
  }
  if (params.isTitle) {
    return clamp(0.035 + lineCount * 0.026, 0.055, 0.095);
  }
  const compactSingleLine = region !== "general" && lineCount <= 1 && String(text ?? "").length <= (region === "vocabulary" ? 90 : 120);
  if (compactSingleLine) {
    return mixedLanguage ? 0.066 : 0.062;
  }
  const complexityBuffer = (mixedLanguage ? 0.01 : 0) + (densePunctuation ? 0.006 : 0);
  if (isEnglishNumberedListLikeText(normalized) && !isEnglishLongExplanationText(normalized)) {
    return clamp(0.042 + lineCount * 0.061 + complexityBuffer, 0.088, 0.3);
  }
  return clamp(0.046 + lineCount * 0.068 + complexityBuffer, 0.092, 0.42);
}

function shouldUseEnglishCompactLayout(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const vocabularyEntryBlocks = orderedBlocks.filter((block) => isEnglishVocabularyEntryBlock(block)).length;
  const isVocabularyListGroup = vocabularyEntryBlocks >= Math.max(3, orderedBlocks.length - 2);
  if (orderedBlocks.length > (isVocabularyListGroup ? 12 : 7)) {
    return false;
  }

  let totalEstimatedLines = 0;
  let longGeneralBodyBlocks = 0;
  let numberedBodyBlocks = 0;
  for (const block of orderedBlocks) {
    const text = String(block.rawText ?? "").trim();
    const region =
      isEnglishVocabularyInlineCue(block) || isEnglishLanguagePointBlock(block) || isEnglishVocabularyEntryBlock(block)
        ? "vocabulary"
        : isEnglishExerciseLikeBlock(block)
          ? "practice"
          : "general";
    const estimatedLines = estimateEnglishDisplayLines(text, englishCompactUnitsPerLine(text, region));
    const mixedLanguage = /[A-Za-z].*[\u4e00-\u9fff]|[\u4e00-\u9fff].*[A-Za-z]/.test(text);
    const translationLike = /^(?:翻译|译文|句意|中文意思|参考译文)\s*[:：]?/.test(text);
    if (region === "general" && (estimatedLines >= 4 || (mixedLanguage && estimatedLines >= 3) || text.length >= 180)) {
      return false;
    }
    if (region === "general" && block.blockKind !== "title" && estimatedLines >= 3) {
      longGeneralBodyBlocks += 1;
    }
    if (block.blockKind !== "title" && isEnglishNumberedListLikeText(text) && !isEnglishLongExplanationText(text)) {
      numberedBodyBlocks += 1;
    }
    totalEstimatedLines += estimatedLines;
  }

  return totalEstimatedLines <= (isVocabularyListGroup ? 24 : numberedBodyBlocks >= 2 ? 17 : 16);
}

function englishCompactSafeTopForBlocks(blocks: SourceBlock[], fallbackTop: number) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const firstBlock = orderedBlocks[0];
  if (!firstBlock) {
    return fallbackTop;
  }
  const firstText = String(firstBlock.rawText ?? "").replace(/\s+/g, " ").trim();
  const startsWithHeading =
    firstBlock.blockKind === "title" ||
    firstBlock.semanticRole === "stageTitle" ||
    isEnglishSkillStageTitle(firstBlock) ||
    isEnglishMajorSectionHeadingText(firstText);
  return startsWithHeading ? Math.min(fallbackTop, 0.17) : Math.max(fallbackTop, 0.185);
}

function fitEnglishCandidatePlacements(context: EnglishLayoutContext, placements: Placement[], blocks: SourceBlock[], safeTop: number) {
  const fitted = context.attemptElasticPageFit(context.sanitizePlacements(placements), blocks, context.pageFitMinGap);
  if (!fitted || context.placementsBottom(fitted) > context.pageFitTargetBottom + 0.001) {
    return null;
  }
  const top = context.placementsTop(fitted);
  const safeFitted = top < safeTop ? context.translatePlacementsY(fitted, safeTop - top) : fitted;
  if (context.placementsBottom(safeFitted) > context.pageFitTargetBottom + 0.001 || context.placementsTop(safeFitted) < safeTop - 0.001) {
    return null;
  }
  return context.sanitizePlacements(safeFitted);
}

export function buildEnglishCompactPlacements(
  context: EnglishLayoutContext,
  blocks: SourceBlock[],
  options?: { aiFirst?: boolean }
) {
  if (!blocks.length || !context.isTextOnlyGroup(blocks) || !shouldUseEnglishCompactLayout(blocks)) {
    return null;
  }
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const placements: Placement[] = [];
  const x = 0.065;
  const w = 0.87;
  const safeTop = englishCompactSafeTopForBlocks(orderedBlocks, context.englishContentSafeTop);
  let y = safeTop;
  const gap = options?.aiFirst ? 0.014 : 0.018;

  for (const [index, block] of orderedBlocks.entries()) {
    const text = String(block.rawText ?? "");
    const treatAsBodyInAiFirst =
      Boolean(options?.aiFirst) &&
      isEnglishAiFirstBodyLikeText(text);
    const isTitle =
      block.blockKind === "title" &&
      !treatAsBodyInAiFirst &&
      !isEnglishLanguagePointBlock(block) &&
      !isEnglishVocabularyEntryBlock(block) &&
      !isEnglishVocabularyInlineCue(block) &&
      !isEnglishExerciseLikeBlock(block);
    const region =
      isEnglishVocabularyInlineCue(block) || isEnglishLanguagePointBlock(block) || isEnglishVocabularyEntryBlock(block)
        ? "vocabulary"
        : isEnglishExerciseLikeBlock(block)
          ? "practice"
          : "general";
    const isMajorSectionHeading = isEnglishMajorSectionHeadingText(text);
    const isStageTitle = (block.semanticRole === "stageTitle" || isEnglishSkillStageTitle(block)) && !isMajorSectionHeading;
    const h = isMajorSectionHeading && !treatAsBodyInAiFirst
      ? context.clamp(0.078 + estimateEnglishDisplayLines(text, englishCompactUnitsPerLine(text, region)) * 0.026, 0.104, 0.14)
      : englishCompactTextHeight(text, { isTitle, isStageTitle: treatAsBodyInAiFirst ? false : isStageTitle, region }, context.clamp);
    placements.push({
      blockId: block.id,
      regionId: isTitle ? `english_title_${index + 1}` : `english_row_${index + 1}`,
      frame: { x, y, w, h }
    });
    y += h + gap;
  }

  return fitEnglishCandidatePlacements(context, placements, orderedBlocks, safeTop);
}

export function resolveBestEnglishSlideLayout(
  context: EnglishLayoutContext,
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile,
  suggested?: TemplateId | null,
  options?: { aiFirst?: boolean }
): ResolvedSlideLayout {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const compact = buildEnglishCompactPlacements(context, orderedBlocks, options);
  if (compact) {
    return {
      templateId: "stackedReadingOrderCompact",
      placements: compact,
      mergeSucceeded: true,
      splitReason: undefined,
      bodyFontPt: typography.bodyFontPt,
      visualScale: 1
    };
  }
  const template = context.chooseTemplateForProfile(orderedBlocks, designProfile, "english", suggested);
  return context.resolveSingleSlideLayout(orderedBlocks, template, typography, designProfile);
}

export function repairEnglishFinalSlides(context: EnglishLayoutContext, layoutSlides: LayoutSlide[], parseResult: DocumentParseResult) {
  const repaired = layoutSlides.map((slide) => ({
    ...slide,
    placements: slide.placements.map((placement) => ({ ...placement, frame: { ...placement.frame } })),
    sourceSequence: [...slide.sourceSequence],
    placementSequence: [...slide.placementSequence],
    teacherNoteIds: [...slide.teacherNoteIds],
    warnings: [...slide.warnings]
  }));

  for (let index = 0; index < repaired.length; index += 1) {
    const blocks = context.blocksByIds(parseResult, repaired[index].sourceSequence);
    const rebuilt = context.rebuildEnglishSlideFromBlocks({
      sourceSlide: repaired[index],
      blocks,
      order: repaired[index].order,
      reason: "Final repair: applied English compact measured layout."
    });
    if (rebuilt) {
      repaired[index] = rebuilt;
    }
  }

  for (let index = 0; index < repaired.length - 1; index += 1) {
    const leftBlocks = context.blocksByIds(parseResult, repaired[index].sourceSequence);
    const rightBlocks = context.blocksByIds(parseResult, repaired[index + 1].sourceSequence);
    const leftShell = context.isEnglishTitleShellGroup(leftBlocks) || context.isEnglishShortStructuralHeadingSlide(repaired[index], leftBlocks);
    const rightShell = context.isEnglishTitleShellGroup(rightBlocks) || context.isEnglishShortStructuralHeadingSlide(repaired[index + 1], rightBlocks);
    if (!leftShell || !rightShell) {
      continue;
    }
    if (!context.groupsAreConsecutive(leftBlocks, rightBlocks, parseResult)) {
      continue;
    }
    const merged = context.mergeEnglishTitleShellLayoutSlides(repaired[index], repaired[index + 1], leftBlocks, rightBlocks);
    if (!merged) {
      continue;
    }
    repaired[index] = {
      ...merged,
      teacherNoteIds: Array.from(new Set([...repaired[index].teacherNoteIds, ...repaired[index + 1].teacherNoteIds])),
      warnings: [...merged.warnings, ...repaired[index + 1].warnings]
    };
    repaired.splice(index + 1, 1);
    index = Math.max(-1, index - 1);
  }

  for (let index = 0; index < repaired.length - 1; index += 1) {
    const leftBlocks = context.blocksByIds(parseResult, repaired[index].sourceSequence);
    const rightBlocks = context.blocksByIds(parseResult, repaired[index + 1].sourceSequence);
    const titleShell = context.isEnglishTitleShellGroup(leftBlocks) || context.isEnglishShortStructuralHeadingSlide(repaired[index], leftBlocks);
    const nextTitleShell = context.isEnglishTitleShellGroup(rightBlocks) || context.isEnglishShortStructuralHeadingSlide(repaired[index + 1], rightBlocks);
    const leftRich = context.isEnglishContentRichSlide(repaired[index], leftBlocks);
    const rightRich = context.isEnglishContentRichSlide(repaired[index + 1], rightBlocks);
    const absorbedPrefix = titleShell && rightRich ? context.tryAbsorbEnglishShellPrefix(repaired[index], repaired[index + 1], leftBlocks, rightBlocks) : null;
    if (absorbedPrefix) {
      repaired[index] = {
        ...absorbedPrefix.mergedLeft,
        teacherNoteIds: Array.from(new Set([...repaired[index].teacherNoteIds, ...repaired[index + 1].teacherNoteIds])),
        warnings: [...absorbedPrefix.mergedLeft.warnings, ...absorbedPrefix.mergedRight.warnings]
      };
      repaired[index + 1] = absorbedPrefix.mergedRight;
      continue;
    }
    const canMergeByStructure = (titleShell && rightRich) || (nextTitleShell && leftRich);
    if (!canMergeByStructure && !titleShell && !nextTitleShell && !context.shouldMergeEnglishSlides(leftBlocks, rightBlocks, parseResult)) {
      continue;
    }
    if ((titleShell || nextTitleShell || canMergeByStructure) && !context.groupsAreConsecutive(leftBlocks, rightBlocks, parseResult)) {
      continue;
    }
    const merged = context.rebuildEnglishSlideFromBlocks({
      sourceSlide: repaired[index],
      blocks: [...leftBlocks, ...rightBlocks],
      order: repaired[index].order,
      reason: "Final repair: merged sparse adjacent English slides when compact capacity allowed."
    });
    if (!merged) {
      continue;
    }
    repaired[index] = {
      ...merged,
      teacherNoteIds: Array.from(new Set([...repaired[index].teacherNoteIds, ...repaired[index + 1].teacherNoteIds])),
      warnings: [...merged.warnings, ...repaired[index + 1].warnings]
    };
    repaired.splice(index + 1, 1);
    index = Math.max(-1, index - 1);
  }

  for (let index = 1; index < repaired.length; index += 1) {
    const previousBlocks = context.blocksByIds(parseResult, repaired[index - 1].sourceSequence);
    const currentBlocks = context.blocksByIds(parseResult, repaired[index].sourceSequence);
    if (!previousBlocks.length || !currentBlocks.length) {
      continue;
    }
    const currentBodyBlocks = currentBlocks.filter((block) => block.blockKind !== "title");
    const hasStrongBoundary = currentBlocks.some(
      (block) =>
        context.isStrongBoundary(block) ||
        block.semanticRole === "stageTitle" ||
        Boolean(block.topicStart) ||
        (
          block.blockKind === "title" &&
          (block.headingLevel ?? 0) <= 2 &&
          !isEnglishVocabularyInlineCue(block) &&
          !isEnglishVocabularyEntryBlock(block) &&
          !isEnglishExerciseLikeBlock(block)
        )
    );
    if (hasStrongBoundary || currentBodyBlocks.length === 0 || currentBodyBlocks.length > 3) {
      continue;
    }
    if (!context.groupsAreConsecutive(previousBlocks, currentBlocks, parseResult)) {
      continue;
    }
    if (currentBlocks.reduce((sum, block) => sum + String(block.rawText ?? "").trim().length, 0) > Math.max(160, Math.floor(previousBlocks.reduce((sum, block) => sum + String(block.rawText ?? "").trim().length, 0) * 0.55))) {
      continue;
    }

    const merged = context.rebuildEnglishSlideFromBlocks({
      sourceSlide: repaired[index - 1],
      blocks: [...previousBlocks, ...currentBlocks],
      order: repaired[index - 1].order,
      reason: "Final repair: recovered a sparse English tail fragment into the previous slide."
    });
    if (merged) {
      repaired[index - 1] = {
        ...merged,
        teacherNoteIds: Array.from(new Set([...repaired[index - 1].teacherNoteIds, ...repaired[index].teacherNoteIds])),
        warnings: [...merged.warnings, ...repaired[index].warnings]
      };
      repaired.splice(index, 1);
      index = Math.max(0, index - 2);
      continue;
    }

    if (previousBlocks.length <= 2) {
      continue;
    }
    const rebalancePrefix = previousBlocks.slice(-1);
    const rebalancedPrevious = context.rebuildEnglishSlideFromBlocks({
      sourceSlide: repaired[index - 1],
      blocks: previousBlocks.slice(0, -1),
      order: repaired[index - 1].order,
      reason: "Final repair: rebalanced the previous English slide to reduce tail sparsity."
    });
    const rebalancedCurrent = context.rebuildEnglishSlideFromBlocks({
      sourceSlide: repaired[index],
      blocks: [...rebalancePrefix, ...currentBlocks],
      order: repaired[index].order,
      reason: "Final repair: rebalanced a sparse English tail slide."
    });
    if (rebalancedPrevious && rebalancedCurrent) {
      repaired[index - 1] = rebalancedPrevious;
      repaired[index] = rebalancedCurrent;
    }
  }

  return repaired.map((slide, index) => ({ ...slide, order: index + 1 }));
}

export function resolveEnglishPaginationProfile(request: GenerateRequest): PaginationProfile {
  if (request.subject !== "english") {
    return "default";
  }
  switch (request.englishLessonType) {
    case "vocabulary":
      return "english_vocabulary";
    case "extensive_reading":
      return "english_extensive_reading";
    case "intensive_reading":
      return "english_intensive_reading";
    default:
      return "english";
  }
}

export const englishLayoutProfile: LayoutSubjectProfile = {
  id: "english",
  matches: (request) => request.subject === "english",
  resolve: resolveEnglishPaginationProfile
};
