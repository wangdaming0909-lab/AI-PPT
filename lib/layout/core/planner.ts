import { buildDocumentOutlineProfileWithModel, buildSemanticChunks, chooseTemplateWithModel, planSlidesWithModel } from "../../ai/client";
import { DocumentOutlineProfile, applyDocumentOutlineProfile, buildDocumentOutlineProfile, outlineItemForBlock } from "../../document/outline";
import { TaskLogger } from "../../logger";
import { MergeStats, PaginationReason, ResolvedSlideLayout, TypographyProfile } from "./types";
import {
  PaginationProfile,
  isChineseProfileSubject,
  isEnglishPaginationProfile,
  isEnglishProfileSubject,
  isHumanitiesProfileSubject,
  isMathProfileSubject,
  isPhysicsProfileSubject,
  resolvePaginationProfile,
  semanticChunkProfile
} from "../profiles";
import {
  chemistryGroupCanFit as profileChemistryGroupCanFit,
  chemistryTemplateCandidates as profileChemistryTemplateCandidates,
  hasUnsafeChemistryPlacements as profileHasUnsafeChemistryPlacements,
  isChemistryFormulaLikeBlock as profileIsChemistryFormulaLikeBlock,
  isChemistryTopicOrStageTitle as profileIsChemistryTopicOrStageTitle
} from "../profiles/chemistry";
import {
  HumanitiesLayoutContext,
  isHumanitiesStageTitle as profileIsHumanitiesStageTitle,
  normalizeHumanitiesPlanningParseResult as normalizeProfileHumanitiesPlanningParseResult,
  repairHumanitiesPlannedSlides as profileRepairHumanitiesPlannedSlides
} from "../profiles/humanities";
import {
  isEnglishExerciseLikeBlock as profileIsEnglishExerciseLikeBlock,
  isEnglishLanguagePointBlock as profileIsEnglishLanguagePointBlock,
  isEnglishMajorSectionHeadingText as profileIsEnglishMajorSectionHeadingText,
  isEnglishSectionOrTopicTitle as profileIsEnglishSectionOrTopicTitle,
  isEnglishSkillStageTitle as profileIsEnglishSkillStageTitle,
  isEnglishTrueTeachingStageText as profileIsEnglishTrueTeachingStageText,
  isEnglishVocabularyEntryBlock as profileIsEnglishVocabularyEntryBlock,
  isEnglishVocabularyInlineCue as profileIsEnglishVocabularyInlineCue,
  normalizeEnglishSemanticText as profileNormalizeEnglishSemanticText,
  resolveBestEnglishSlideLayout as profileResolveBestEnglishSlideLayout,
  repairEnglishFinalSlides as profileRepairEnglishFinalSlides
} from "../profiles/english";
import {
  candidateMathTemplates as profileCandidateMathTemplates,
  isMathFrontMatterTitle as profileIsMathFrontMatterTitle,
  isMathLessonTitle as profileIsMathLessonTitle,
  isMathTeachingStageTitle as profileIsMathTeachingStageTitle,
  isMathTrueSectionCoverTitle as profileIsMathTrueSectionCoverTitle,
  injectMathDocumentCoverSlide as profileInjectMathDocumentCoverSlide,
  mathGroupCanFit as profileMathGroupCanFit,
  MathLayoutContext,
  repairMathFrontMatterSlides as profileRepairMathFrontMatterSlides,
  repairMathClassroomRhythmSlides as profileRepairMathClassroomRhythmSlides,
  repairMathTinyOperationalSlides as profileRepairMathTinyOperationalSlides,
  repairMathTrailingFormulaFragments as profileRepairMathTrailingFormulaFragments,
  splitMathMixedStageSlides as profileSplitMathMixedStageSlides,
  resolveBestMathSlideLayout as profileResolveBestMathSlideLayout
} from "../profiles/math";
import {
  ChineseLayoutContext as LayoutProfileContext,
  applyChinesePlacementSafety as applyProfilePlacementSafety,
  chineseGroupCanFit as groupCanFitProfile,
  hasChineseLongNumberedBodyTitle as hasLongNumberedBodyTitleProfile,
  isChineseAnswerOrAnalysisContinuation as isAnswerOrAnalysisContinuationProfile,
  isChineseLongPracticeGroup as isLongPracticeGroupProfile,
  isChinesePromptOrQuestionTitle as isPromptOrQuestionTitleProfile,
  isChineseQuestionLike as isQuestionLikeProfile,
  isChineseSummaryBoardGroup as isSummaryBoardGroupProfile,
  isChineseStageTitle as isStageTitleProfile,
  isChineseTeachingCue as isTeachingCueProfile,
  isCompactChineseStudyGroup as isCompactStudyGroupProfile,
  isRiskyChineseDenseSlide as isRiskyDenseSlideProfile,
  isShortChineseStudyText as isShortStudyTextProfile,
  normalizeChinesePaginationText as normalizePaginationTextProfile,
  chineseTemplateCandidates as chineseTemplateCandidatesProfile,
  repairChinesePlannedSlides as repairProfilePlannedSlides
} from "../profiles/chinese";
import {
  PhysicsLayoutContext,
  compactPhysicsCandidateGroups as profileCompactPhysicsCandidateGroups,
  compactPhysicsShortLayoutSlides as profileCompactPhysicsShortLayoutSlides,
  isPhysicsFrontMatterBody as profileIsPhysicsFrontMatterBody,
  isPhysicsFrontMatterTitle as profileIsPhysicsFrontMatterTitle,
  isPhysicsLessonTitle as profileIsPhysicsLessonTitle,
  isPhysicsSectionSubTitle as profileIsPhysicsSectionSubTitle,
  isPhysicsStageTitle as profileIsPhysicsStageTitle,
  physicsGroupCanFit as profilePhysicsGroupCanFit,
  repairPhysicsClassroomRhythmSlides as profileRepairPhysicsClassroomRhythmSlides,
  resolveBestPhysicsSlideLayout as profileResolveBestPhysicsSlideLayout,
  splitPhysicsOverflowGroups as profileSplitPhysicsOverflowGroups
} from "../profiles/physics";
import { repairChoiceQuestionIntegrityLayoutSlides } from "./choiceQuestion";

const normalizeEnglishSemanticText = profileNormalizeEnglishSemanticText;
const isEnglishSkillStageTitle = profileIsEnglishSkillStageTitle;
const isEnglishExerciseLikeBlock = profileIsEnglishExerciseLikeBlock;
const isEnglishLanguagePointBlock = profileIsEnglishLanguagePointBlock;
const isEnglishSectionOrTopicTitle = profileIsEnglishSectionOrTopicTitle;
const isEnglishVocabularyEntryBlock = profileIsEnglishVocabularyEntryBlock;
const isEnglishVocabularyInlineCue = profileIsEnglishVocabularyInlineCue;
const isEnglishMajorSectionHeadingText = profileIsEnglishMajorSectionHeadingText;
const isEnglishTrueTeachingStageText = profileIsEnglishTrueTeachingStageText;
const isProfileStageTitle = isStageTitleProfile;
const isProfilePromptOrQuestionTitle = (block?: SourceBlock) => isPromptOrQuestionTitleProfile(createLayoutProfileContext(), block);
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
} from "../../types";
import { clamp, createId } from "../../utils";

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
const CHINESE_TITLE_Y = 0.105;
const CHINESE_BODY_TOP = 0.255;
const CHINESE_CONTENT_BOTTOM = 0.92;
const LEFT_COL_X = 0.07;
const LEFT_COL_W = 0.42;
const RIGHT_COL_X = 0.54;
const RIGHT_COL_W = 0.39;
const CARD_GAP = 0.02;
const PAGE_FIT_TARGET_TOP = 0.07;
const PAGE_FIT_TARGET_BOTTOM = 0.91;
const PAGE_FIT_MAX_VISUAL_SHRINK = 0.82;
const MATH_STACK_Y_START = 0.16;
const PAGE_FIT_MIN_TEXT_HEIGHT = 0.045;
const PAGE_FIT_MIN_TITLE_HEIGHT = 0.068;
const PAGE_FIT_MIN_GAP = 0.006;
const ENGLISH_CONTENT_SAFE_TOP = 0.18;

function isChemistryLikeProfile(profile: PaginationProfile) {
  return profile === "chemistry" || profile === "biology";
}

function buildTypographyProfile(request: GenerateRequest): TypographyProfile {
  const isClassroom = request.designProfile === "classroom";
  const isPhysics = isPhysicsProfileSubject(request.subject);
  const isChinese = isChineseProfileSubject(request.subject);
  const isEnglish = isEnglishProfileSubject(request.subject);
  const classroomMinimumBodyFont = isPhysics || isChinese ? 24 : 18;
  const bodyFontPt = request.enforceGlobalBodyFont ? (isClassroom ? Math.max(request.bodyFontPt, classroomMinimumBodyFont) : request.bodyFontPt) : isClassroom ? classroomMinimumBodyFont : 12;
  return {
    bodyFontPt,
    titleFontPt: isClassroom
      ? isChinese
        ? Math.max(bodyFontPt + 4, 28)
        : isEnglish
          ? Math.max(bodyFontPt + 7, 25)
        : Math.max(bodyFontPt + 12, 30)
      : Math.max(bodyFontPt + 10, 22),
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
  const isDenseChineseText = fontPt >= 24 && /[\u4e00-\u9fff]/.test(text);
  const charsPerLineBase = isTitle ? 22 : isDenseChineseText ? 21 : 28;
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
  const isDenseChineseBody = !isTitle && fontPt >= 24 && /[\u4e00-\u9fff]/.test(block.rawText ?? "");
  const chineseSafetyBuffer = isDenseChineseBody ? Math.min(0.05, 0.012 * Math.max(0, lines - 1) + Math.min(0.022, (block.rawText?.length ?? 0) / 900)) : 0;
  const computed = lines * usableHeight * lineHeightFactor + margin * 2 + formulaBuffer + chineseSafetyBuffer;
  const denseText = fontPt >= 24;
  const isDenseChineseText = denseText && /[\u4e00-\u9fff]/.test(block.rawText);
  const bodyMax = isDenseChineseText ? 0.56 : denseText ? 0.38 : inlineFormulaCount > 0 ? 0.26 : 0.24;
  const bodyMin = isDenseChineseText && block.rawText.length <= 45 ? 0.055 : denseText ? 0.08 : inlineFormulaCount > 0 ? 0.068 : 0.055;
  const titleMax = denseText ? 0.18 : 0.135;
  const titleMin = denseText ? 0.088 : 0.078;
  return clamp(computed, isTitle ? titleMin : bodyMin, isTitle ? titleMax : bodyMax);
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
      /鍐欏嚭|瀹屾垚涓嬮潰|璁捐瀹為獙|鎬荤粨锛殀鈶爘鈶鈶鈶____|锛縷濉┖/.test(block.rawText)
  );
}

function isPhysicsLongVisualQuestionGroup(blocks: SourceBlock[]) {
  const ordered = [...blocks].sort((left, right) => left.order - right.order);
  const hasVisual = ordered.some((block) => isVisualHeavy(block));
  const textBlocks = ordered.filter((block) => block.editableLevel === "text");
  const hasLongPrompt = textBlocks.some((block) => normalizeSemanticText(block.rawText).length >= 42);
  const hasOptionLikeText = textBlocks.some(
    (block) =>
      /^[A-D][.．、)]/.test(normalizeSemanticText(block.rawText)) ||
      /A[.．、)].*B[.．、)]/i.test(normalizeSemanticText(block.rawText))
  );
  const hasQuestionPart = textBlocks.some((block) => /^(?:[（(]?\d+[)）]|[一二三四五六七八九十]+[、.．])/u.test(normalizeSemanticText(block.rawText)));
  return hasVisual && hasLongPrompt && (hasOptionLikeText || hasQuestionPart || textCharCount(textBlocks) >= 180);
}

function isQuestionLikeTitle(block?: SourceBlock) {
  if (!block || block.blockKind !== "title" || block.visibility !== "student") {
    return false;
  }
  const semantic = normalizeSemanticText(block.rawText);
  if (/^[A-D][.．、)]/.test(semantic)) {
    return true;
  }
  if (!semantic) {
    return false;
  }
  return (
    block.semanticRole === "topicTitle" ||
    block.semanticRole === "promptTitle" ||
    block.groupHint === "check" ||
    block.groupHint === "assessment" ||
    /^\d+[.．、)]/.test(semantic) ||
    /^[A-Za-z][.．、)]/.test(semantic) ||
    /^[（(][一二三四五六七八九十\d]+[）)]/.test(semantic)
  );
}

function isQuestionChoiceLine(block?: SourceBlock) {
  if (block && /^[A-D][.．、)]/.test(normalizeSemanticText(block.rawText))) {
    return true;
  }
  if (!block || block.visibility !== "student") {
    return false;
  }
  const semantic = normalizeSemanticText(block.rawText);
  return /^[A-D][.．、)]/.test(semantic) || /^[（(][A-D][)）]/.test(semantic);
}

function isQuestionStemOrChoiceBlock(block?: SourceBlock) {
  if (!block || block.visibility !== "student") {
    return false;
  }
  return block.blockKind !== "title" || isQuestionChoiceLine(block);
}

function hasQuestionChoiceLine(blocks: SourceBlock[]) {
  return blocks.some(isQuestionChoiceLine);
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
    if (current.length > 0 && isQuestionChoiceLine(block)) {
      current.push(block);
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

function buildBiologyQuestionUnits(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const units: SourceBlock[][] = [];
  let current: SourceBlock[] = [];

  for (const block of orderedBlocks) {
    const text = normalizeSemanticText(block.rawText);
    const isQuestionStem = block.blockKind === "title" && block.semanticRole === "topicTitle" && /^\d+[.銆侊紟]/.test(text);
    const isChoiceLine = isQuestionChoiceLine(block);

    if (isQuestionStem && current.length > 0) {
      units.push(current);
      current = [block];
      continue;
    }

    if (current.length === 0) {
      current = [block];
      continue;
    }

    if (isChoiceLine) {
      current.push(block);
      continue;
    }

    current.push(block);
  }

  if (current.length > 0) {
    units.push(current);
  }

  return units.filter((unit) => unit.length > 0);
}

function isBiologyQuestionStemBlock(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (!text) {
    return false;
  }
  if (/^\[(?:典例(?:\d+)?|例题|练习)\]/.test(text) || /^[【(（](?:典例(?:\d+)?|例题|练习)[】)）]/.test(text)) {
    return true;
  }
  if (block.blockKind === "title" && block.semanticRole === "topicTitle" && /^\d+[.．、)]/.test(text)) {
    return true;
  }
  if (/^(?:典例(?:\d+)?|例题|练习)[:：]?/.test(text)) {
    return true;
  }
  if (/(?:下列|关于).*(?:正确|错误|叙述错误|说法正确|说法错误|的是)\s*[（(]?\s*[A-D]?\s*[)）]?\s*$/.test(text)) {
    return true;
  }
  if (/[（(]\s*[)）]\s*$/.test(text)) {
    return true;
  }
  return false;
}

function isBiologyAnswerOrAnalysisBlock(block?: SourceBlock) {
  if (!block || block.visibility !== "student") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^(?:\[?答案\]?|答案[:：]|\[?解析\]?|解析[:：])/.test(text);
}

function isBiologyQuestionStemBlockV2(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (/^\[(?:典例(?:\d+)?|例题|练习)\]/.test(text)) {
    return true;
  }
  if (/(?:下列|关于).*(?:正确的是|错误的是|叙述错误的是|说法正确|说法错误|的是)\s*[（(]?\s*[A-D]?\s*[)）]?\s*$/.test(text)) {
    return true;
  }
  if (!text) {
    return false;
  }
  if (block.blockKind === "title" && block.semanticRole === "topicTitle" && /^\d+[.銆侊紟]/.test(text)) {
    return true;
  }
  if (/^\[(?:典例(?:\d+)?|例题|练习)\]/.test(text)) {
    return true;
  }
  if (/^(?:典例(?:\d+)?|例题|练习)[:：]/.test(text)) {
    return true;
  }
  if (/(?:下列|关于).*(?:正确的是|错误的是|叙述错误的是|说法正确的是|说法错误的是|的是)\s*[（(]?\s*[A-D]?\s*[)）]?\s*$/.test(text)) {
    return true;
  }
  if (/[（(]\s*[)）]\s*$/.test(text)) {
    return true;
  }
  return false;
}

function isBiologyAnswerOrAnalysisBlockV2(block?: SourceBlock) {
  if (block && /^(?:\[?答案\]?|答案[:：]|\[?解析\]?|解析[:：])/.test(normalizeSemanticText(block.rawText))) {
    return true;
  }
  if (!block || block.visibility !== "student") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^(?:\[?答案\]?|答案[:：]|\[?解析\]?|解析[:：])/.test(text);
}

function isBiologyQuestionSupportBlock(block?: SourceBlock) {
  if (!block || block.visibility !== "student") {
    return false;
  }
  return block.blockKind === "image" || block.blockKind === "table" || Boolean(block.formula) || (block.inlineSegments?.some((segment) => segment.kind === "formula") ?? false);
}

function buildBiologyChoiceQuestionUnits(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const units: SourceBlock[][] = [];
  let index = 0;

  while (index < orderedBlocks.length) {
    const current = orderedBlocks[index];
    if (!isBiologyQuestionStemBlock(current)) {
      index += 1;
      continue;
    }

    const unit: SourceBlock[] = [current];
    let probe = index + 1;
    let optionCount = 0;

    while (probe < orderedBlocks.length) {
      const block = orderedBlocks[probe];
      if (!block) {
        break;
      }
      if (isBiologyAnswerOrAnalysisBlock(block)) {
        break;
      }
      if (probe > index + 1 && isBiologyQuestionStemBlock(block)) {
        break;
      }
      if (isQuestionChoiceLine(block)) {
        unit.push(block);
        optionCount += 1;
        probe += 1;
        continue;
      }
      if (optionCount > 0) {
        break;
      }
      if (isBiologyQuestionSupportBlock(block) || block.blockKind === "paragraph" || (block.blockKind === "title" && block.semanticRole === "promptTitle")) {
        unit.push(block);
        probe += 1;
        continue;
      }
      break;
    }

    if (optionCount > 0) {
      units.push(unit);
      index = probe;
      continue;
    }

    index += 1;
  }

  return units;
}

function buildBiologyChoiceQuestionUnitsV2(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const units: SourceBlock[][] = [];
  let index = 0;

  while (index < orderedBlocks.length) {
    const current = orderedBlocks[index];
    if (!isBiologyQuestionStemBlockV2(current)) {
      index += 1;
      continue;
    }

    const unit: SourceBlock[] = [current];
    let probe = index + 1;
    let optionCount = 0;

    while (probe < orderedBlocks.length) {
      const block = orderedBlocks[probe];
      if (!block) {
        break;
      }
      if (isBiologyAnswerOrAnalysisBlockV2(block)) {
        break;
      }
      if (probe > index + 1 && isBiologyQuestionStemBlockV2(block)) {
        break;
      }
      if (isQuestionChoiceLine(block)) {
        unit.push(block);
        optionCount += 1;
        probe += 1;
        continue;
      }
      if (optionCount > 0) {
        break;
      }
      if (isBiologyQuestionSupportBlock(block) || block.blockKind === "paragraph" || (block.blockKind === "title" && block.semanticRole === "promptTitle")) {
        unit.push(block);
        probe += 1;
        continue;
      }
      break;
    }

    if (optionCount > 0) {
      units.push(unit);
      index = probe;
      continue;
    }

    index += 1;
  }

  return units;
}

function slideContainsBlockId(slide: LayoutSlide, blockId: string) {
  return slide.placementSequence.includes(blockId) || slide.sourceSequence.includes(blockId);
}

function blocksFitSingleSlideForProfile(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile, profile: PaginationProfile) {
  const candidates = candidateTemplatesForProfile(blocks, designProfile, profile);
  const orderedCandidates = Array.from(new Set(candidates.length ? candidates : [chooseTemplateForProfile(blocks, designProfile, profile)]));
  for (const template of orderedCandidates) {
    const resolved = resolveSingleSlideLayout(blocks, template, typography, designProfile);
    if (resolved.mergeSucceeded && placementsBottom(resolved.placements) <= 0.92) {
      return true;
    }
  }
  if (profile === "biology") {
    const isCompactQuestionUnit =
      blocks.some((block) => isBiologyQuestionStemBlockV2(block)) &&
      blocks.some((block) => isQuestionChoiceLine(block)) &&
      blocks.some((block) => isBiologyQuestionSupportBlock(block));
    if (isCompactQuestionUnit && blocks.length <= 7) {
      const heights = blocks.map((block, blockIndex) => {
        if (isVisualHeavy(block)) return 0.18;
        if (blockIndex === 0) return 0.12;
        if (isQuestionChoiceLine(block)) return 0.07;
        return 0.095;
      });
      return placementsBottom(buildCompactPlacements(blocks, heights, 0.012)) <= 0.92;
    }
  }
  return false;
}

function repairBiologyQuestionUnitIntegrityLayoutSlides(
  slides: LayoutSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  return repairChoiceQuestionIntegrityLayoutSlides(
    {
      blocksByIds,
      candidateTemplatesForProfile,
      chooseTemplateForProfile,
      resolveSingleSlideLayout,
      placementsBottom,
      buildCompactPlacements,
      sanitizePlacements,
      orderPlacementsBySource,
      sourceSequence,
      normalizeSemanticText,
      isQuestionChoiceLine,
      isVisualHeavy
    },
    slides,
    parseResult,
    typography,
    designProfile,
    { profile: "biology", preserveLegacyStemHeuristics: true }
  );
}

function splitBiologyQuestionGroup(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile) {
  const units = buildBiologyQuestionUnits(blocks);
  if (units.length < 2) {
    return null;
  }

  let bestSplitIndex = -1;
  let bestScore = Number.POSITIVE_INFINITY;

  for (let index = 1; index < units.length; index += 1) {
    const left = units.slice(0, index).flat();
    const right = units.slice(index).flat();
    if (!left.length || !right.length) {
      continue;
    }

    const leftResolved = resolveSingleSlideLayout(left, chooseTemplate(left, designProfile, "practiceBoard"), typography, designProfile);
    const rightResolved = resolveSingleSlideLayout(right, chooseTemplate(right, designProfile, "practiceBoard"), typography, designProfile);
    const leftPenalty = leftResolved.mergeSucceeded ? 0 : 200;
    const rightPenalty = rightResolved.mergeSucceeded ? 0 : 200;
    const balancePenalty = Math.abs(left.length - right.length) * 10 + Math.abs(index - Math.ceil(units.length / 2)) * 8;
    const score = leftPenalty + rightPenalty + balancePenalty;

    if (score < bestScore) {
      bestScore = score;
      bestSplitIndex = index;
    }
  }

  if (bestSplitIndex < 1) {
    bestSplitIndex = Math.ceil(units.length / 2);
  }

  const left = units.slice(0, bestSplitIndex).flat();
  const right = units.slice(bestSplitIndex).flat();
  return left.length > 0 && right.length > 0 ? [left, right] : null;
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
  return /[。！？；?]/.test(semantic) || semantic.length >= 24;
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
  if (profileIsMathTeachingStageTitle(block, outlineProfile)) {
    return true;
  }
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
  return /^(?:[（(]?[一二三四五六七八九十\d]+[)）]?)?[“"'‘’]?(导|思|议|展|评|检)[”"'‘’]?(?:环节|设计|讲评|分钟|min)?$/i.test(text) || /板书设计/.test(text);
}

function isMathEvaluationStageTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  return Boolean(block && isMathTeachingStageTitle(block, outlineProfile) && /璇剕鐭ヨ瘑鐐箌棰樺瀷/.test(normalizeSemanticText(block.rawText)));
}

function isMathBoardTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  return Boolean(block && isMathTeachingStageTitle(block, outlineProfile) && /鏉夸功璁捐/.test(normalizeSemanticText(block.rawText)));
}

function isMathFormulaLikeBlock(block?: SourceBlock) {
  if (!block) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return Boolean(block.formula || block.inlineSegments?.some((segment) => segment.kind === "formula") || /[=+\-*/^]|cos|sin|tan|log|ln|√|π|[xyabAB][+\-]?\d*/i.test(text));
}

function isMathFormulaHeading(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (isOutlineKnowledgeHeading(block, outlineProfile)) {
    return true;
  }
  if (!block) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /公式|定理|性质|法则|概念|证明|推导/.test(text);
}

function isMathProblemLikeBlock(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (isOutlineProblemLike(block, outlineProfile)) {
    return true;
  }
  if (!block) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^(已知|完成P?\d+|A[.．、)]|[A-D][.．、)]|目的[:：]|形式[:：]|后\d+分钟[:：]|前\d+分钟[:：])/.test(text) || /[（(]\s*[A-D]\s*[)）]/.test(text);
}

function isMathTinyOperationalNote(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (isOutlineTinyOperationalNote(block, outlineProfile)) {
    return true;
  }
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return text.length <= 24 && /红笔标记|有疑问|形式[:：]|目的[:：]|后\d+分钟[:：]|前\d+分钟[:：]|背诵[:：]?/.test(text);
}

function isMathTransitionOnlyGroup(blocks: SourceBlock[]) {
  return blocks.length > 0 && blocks.every((block) => isMathTinyOperationalNote(block) || (block.blockKind === "title" && normalizeSemanticText(block.rawText).length <= 8));
}

function isMathFrontMatterTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (profileIsMathFrontMatterTitle(block, outlineProfile)) {
    return true;
  }
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (isOutlineLevel1Title(block, outlineProfile) && /璇剧▼鏍囧噯|瀛︿範鐩爣|閲嶇偣闅剧偣|鏁欏鐩爣|鏍稿績绱犲吇|鏁欐潗鍒嗘瀽|瀛︽儏鍒嗘瀽|鑰冩儏鍒嗘瀽/.test(text)) {
    return true;
  }
  return /^锟?(璇剧▼鏍囧噯|瀛︿範鐩爣|閲嶇偣闅剧偣|鏁欏鐩爣|鏍稿績绱犲吇|鏁欐潗鍒嗘瀽|瀛︽儏鍒嗘瀽|鑰冩儏鍒嗘瀽)锟?$/.test(text);
}

function isMathLessonTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (profileIsMathLessonTitle(block, outlineProfile)) {
    return true;
  }
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  if (block.semanticRole === "moduleTitle") {
    return false;
  }
  if (isMathTeachingStageTitle(block, outlineProfile) || isMathFrontMatterTitle(block, outlineProfile)) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (!text || text.length > 28) {
    return false;
  }
  if (block.sourcePage !== 1) {
    return false;
  }
  const hasRealParentHeading = block.parentHeadingId && block.parentHeadingId !== block.id;
  const hasRealParentSection = block.parentSectionId && block.parentSectionId !== block.id;
  if (hasRealParentHeading || hasRealParentSection) {
    return false;
  }
  if (block.order > 3) {
    return false;
  }
  return block.blockKind === "title" || block.headingLevel >= 1 || block.semanticRole === "bodyText";
}

function isMathTrueSectionCoverTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (profileIsMathTrueSectionCoverTitle(block, outlineProfile)) {
    return true;
  }
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  if (isMathLessonTitle(block, outlineProfile)) {
    return true;
  }
  if (isMathTeachingStageTitle(block, outlineProfile) || isMathFrontMatterTitle(block, outlineProfile)) {
    return false;
  }
  if (block.blockKind !== "title" || block.sourcePage !== 1) {
    return false;
  }
  const hasRealParentHeading = block.parentHeadingId && block.parentHeadingId !== block.id;
  const hasRealParentSection = block.parentSectionId && block.parentSectionId !== block.id;
  if (hasRealParentHeading || hasRealParentSection || block.order > 3) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (!text || text.length > 32) {
    return false;
  }
  return /鎬濈淮瀵煎浘|鏉夸功璁捐|灏忕粨|鎬荤粨/.test(text);
}

function isMathSummaryTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /灏忕粨|鎬濈淮瀵煎浘|鏉夸功璁捐|鎬荤粨/.test(text);
}

function mathProblemLikeCount(blocks: SourceBlock[]) {
  return blocks.filter((block) => isMathProblemLikeBlock(block) || isMathFormulaLikeBlock(block)).length;
}

function isMathFrontMatterGroup(blocks: SourceBlock[], outlineProfile?: DocumentOutlineProfile) {
  return blocks.some((block) => isMathFrontMatterTitle(block, outlineProfile));
}

function isMathDocumentTitleBlock(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  if (isMathTeachingStageTitle(block, outlineProfile) || isMathFrontMatterTitle(block, outlineProfile)) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (!text || text.length > 30) {
    return false;
  }
  return block.sourcePage === 1 && block.blockKind !== "title";
}

function isMathWorkedExampleGroup(blocks: SourceBlock[]) {
  const hasVisual = blocks.some((block) => isVisualHeavy(block));
  const hasProblem = blocks.some((block) => isMathProblemLikeBlock(block));
  const hasFormula = blocks.some((block) => isMathFormulaLikeBlock(block));
  return (hasProblem && hasFormula) || (hasVisual && (hasProblem || hasFormula));
}

function isMathKnowledgeGroup(blocks: SourceBlock[], outlineProfile?: DocumentOutlineProfile) {
  return blocks.some((block) => isMathFormulaHeading(block, outlineProfile)) && blocks.some((block) => isMathFormulaLikeBlock(block));
}

function isMathCheckGroup(blocks: SourceBlock[], outlineProfile?: DocumentOutlineProfile) {
  return blocks.some((block) => isMathTeachingStageTitle(block, outlineProfile) && /妫€/.test(normalizeSemanticText(block.rawText))) || mathProblemLikeCount(blocks) >= 3;
}

function hasExplicitWeakTitleMarker(text: string) {
  const semantic = normalizeSemanticText(text);
  return (
    /[:：]$/.test(semantic) ||
    /^[（(]?\d+[)）]/.test(semantic) ||
    /^\d+[.．、)][^0-9]/.test(semantic) ||
    /^[a-zA-Z][.．、)]/.test(semantic) ||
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

const isShortStudyText = isShortStudyTextProfile;

const isCompactStudyGroup = isCompactStudyGroupProfile;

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
    const denseSummary = blocks.length > 4 || textCharCount(blocks) > 220;
    if (denseSummary) {
      return [hasVisual ? "twoColumnVisualFocus" : "titleThenBodyCompact", "titleThenBodyCompact", "summaryBoard"];
    }
    return [hasVisual ? "twoColumnVisualFocus" : "summaryBoard", "summaryBoard", "titleThenBodyCompact"];
  }
  if (isCompactStudyGroup(blocks)) {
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

const isLongPracticeGroup = (blocks: SourceBlock[]) => isLongPracticeGroupProfile(blocks, isPracticeLikeGroup);
const isSummaryBoardGroup = (blocks: SourceBlock[]) => isSummaryBoardGroupProfile(blocks);

const hasLongNumberedBodyTitle = hasLongNumberedBodyTitleProfile;

function deterministicTemplate(blocks: SourceBlock[], designProfile: DesignProfile = "classroom"): TemplateId {
  return candidateTemplates(blocks, designProfile)[0] ?? "stackedReadingOrderCompact";
}

function candidateTemplatesForProfile(blocks: SourceBlock[], designProfile: DesignProfile, profile: PaginationProfile = "default"): TemplateId[] {
  const candidates = candidateTemplates(blocks, designProfile);
  if (profile === "math") {
    return profileCandidateMathTemplates(blocks, candidates, designProfile);
  }
  if (profile === "biology") {
    const hasVisual = blocks.some((block) => block.editableLevel === "bitmap" || block.blockKind === "image" || block.blockKind === "table");
    return [hasVisual ? "practiceBoard" : "twoColumnVisualFocus", "twoColumnVisualFocus", "practiceBoard", "titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  if (isChemistryLikeProfile(profile)) {
    return profileChemistryTemplateCandidates(blocks, candidates);
  }
  if (isEnglishPaginationProfile(profile)) {
    if (isSectionCoverGroup(blocks)) {
      return ["sectionCover", "stackedReadingOrderCompact", "titleThenBodyCompact"];
    }
    if (blocks.some((block) => block.blockKind === "table")) {
      return ["titleThenTableCompact", "tableFocus", "stackedReadingOrderCompact"];
    }
    if (blocks.some((block) => block.editableLevel === "bitmap" || block.blockKind === "image")) {
      return ["titleThenVisualCompact", "twoColumnVisualFocus", "stackedReadingOrderCompact"];
    }
    return ["stackedReadingOrderCompact", "titleThenBodyCompact", "objectiveCards"];
  }
  if (profile === "chinese") {
    const isProfileStageGroup = blocks.some((block) => block.semanticRole === "stageTitle" || isProfileStageTitle(block));
    const filtered = candidates.filter((template) => template !== "practiceBoard" && (!isProfileStageGroup || template !== "sectionCover"));
    if (isLongPracticeGroup(blocks) || hasLongNumberedBodyTitle(blocks) || !isSummaryBoardGroup(blocks)) {
      return filtered.filter((template) => template !== "summaryBoard").concat(["titleThenBodyCompact", "stackedReadingOrderCompact"]);
    }
    return filtered;
  }
  if (profile === "humanities") {
    const filtered = candidates.filter((template) => template !== "sectionCover" && template !== "practiceBoard");
    return filtered.length > 0 ? filtered : ["titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  if (profile !== "physics") {
    return candidates;
  }
  if (blocks.length === 1 && isPhysicsLessonTitle(blocks[0])) {
    return ["sectionCover", "titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  const filtered = candidates.filter((template) => template !== "practiceBoard" && template !== "sectionCover");
  if (isPhysicsLongVisualQuestionGroup(blocks)) {
    return ["twoColumnVisualFocus", "titleThenVisualCompact", "titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  return filtered.length > 0 ? filtered : ["titleThenBodyCompact", "stackedReadingOrderCompact"];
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

function buildMathCompactPlacements(blocks: SourceBlock[], heights: number[], gap: number): Placement[] {
  let y = MATH_STACK_Y_START;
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

function buildCompactPlacementsForProfile(
  blocks: SourceBlock[],
  heights: number[],
  gap: number,
  profile: PaginationProfile = "default"
): Placement[] {
  return profile === "math" ? buildMathCompactPlacements(blocks, heights, gap) : buildCompactPlacements(blocks, heights, gap);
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

function createLayoutProfileContext(profile: PaginationProfile = "chinese"): LayoutProfileContext {
  return {
    blocksByIds,
    clonePlannedSlide,
    mergePlannedSlidePair,
    chooseTemplate: (blocks, designProfile, suggested) => chooseTemplateForProfile(blocks, designProfile, profile, suggested),
    resolveSingleSlideLayout,
    placementsBottom,
    placementsTop,
    translatePlacementsY,
    clonePlacements,
    isStrongBoundary,
    isStandaloneModuleTitle
  };
}

function createPhysicsLayoutContext(): PhysicsLayoutContext {
  return {
    blocksByIds,
    clonePlannedSlide,
    mergePlannedSlidePair,
    rebuildPlannedSlidesFromGroups,
    chooseTemplate: (blocks, designProfile, suggested) => chooseTemplateForProfile(blocks, designProfile, "physics", suggested),
    candidateTemplatesForProfile: (blocks, designProfile) => candidateTemplatesForProfile(blocks, designProfile, "physics"),
    resolveSingleSlideLayout,
    placementsFitBounds,
    placementsFitPageWindow,
    placementsBottom,
    placementsTop,
    textCharCount,
    visualCount,
    sourceSequence,
    sanitizePlacements,
    orderPlacementsBySource,
    isVisualHeavy,
    estimateTextHeight,
    buildCompactPlacements,
    clamp,
    STACK_W,
    STACK_Y_END,
    CONTENT_TOP,
    CONTENT_BOTTOM,
    TOP_BAND_Y,
    LEFT_COL_X,
    LEFT_COL_W,
    RIGHT_COL_X,
    RIGHT_COL_W,
    CONTENT_H,
    CARD_GAP,
    isMathTeachingStageTitle,
    isMathFormulaHeading,
    isMathFormulaLikeBlock,
    semanticSplitCandidates
  };
}

function createMathLayoutContext(): MathLayoutContext {
  return {
    blocksByIds,
    clonePlannedSlide,
    mergePlannedSlidePair,
    rebuildPlannedSlidesFromGroups,
    studentBlocks,
    blocksForPage,
    chooseTemplate: (blocks, designProfile, suggested) => chooseTemplateForProfile(blocks, designProfile, "math", suggested),
    resolveSingleSlideLayout
  };
}

function normalizeMathStageDetectionText(text: string) {
  return String(text ?? "")
    .replace(/\s+/g, "")
    .replace(/[“”"'‘’]/g, "")
    .replace(/[()（）]/g, "")
    .replace(/[【】\[\]]/g, "")
    .replace(/分钟/gi, "min")
    .trim();
}

function detectMathStageGroupHint(text: string): SourceBlock["groupHint"] | undefined {
  const normalized = normalizeMathStageDetectionText(text);
  if (!normalized || normalized.length > 28) {
    return undefined;
  }

  const stageRules: Array<{ groupHint: SourceBlock["groupHint"]; patterns: RegExp[] }> = [
    { groupHint: "guide", patterns: [/^(?:[一二三四五六七八九十\d]+[.．、]?)?(?:导|导学)(?:环节|环节设计|教学环节|课堂环节|活动设计|活动|任务|学习任务|导学设计|学案设计|设计)?(?:\d+min)?$/] },
    { groupHint: "think", patterns: [/^(?:[一二三四五六七八九十\d]+[.．、]?)?(?:思|思考)(?:环节|环节设计|教学环节|课堂环节|活动设计|活动|任务|学习任务|导学设计|学案设计|设计)?(?:\d+min)?$/] },
    { groupHint: "discuss", patterns: [/^(?:[一二三四五六七八九十\d]+[.．、]?)?(?:议|议学|讨论)(?:环节|环节设计|教学环节|课堂环节|活动设计|活动|任务|学习任务|导学设计|学案设计|设计)?(?:\d+min)?$/] },
    { groupHint: "present", patterns: [/^(?:[一二三四五六七八九十\d]+[.．、]?)?(?:展|展示)(?:环节|环节设计|教学环节|课堂环节|活动设计|活动|任务|学习任务|导学设计|学案设计|设计)?(?:\d+min)?$/] },
    { groupHint: "evaluate", patterns: [/^(?:[一二三四五六七八九十\d]+[.．、]?)?(?:评|评价|点评)(?:环节|环节设计|教学环节|课堂环节|活动设计|活动|任务|学习任务|导学设计|学案设计|设计)?(?:\d+min)?$/] },
    { groupHint: "check", patterns: [/^(?:[一二三四五六七八九十\d]+[.．、]?)?(?:检|检测|自检)(?:环节|环节设计|教学环节|课堂环节|活动设计|活动|任务|学习任务|导学设计|学案设计|设计)?(?:\d+min)?$/] },
    { groupHint: "assessment", patterns: [/^(?:[一二三四五六七八九十\d]+[.．、]?)?(?:用|应用|运用)(?:环节|环节设计|教学环节|课堂环节|活动设计|活动|任务|学习任务|导学设计|学案设计|设计)?(?:\d+min)?$/] }
  ];

  for (const rule of stageRules) {
    if (rule.patterns.some((pattern) => pattern.test(normalized))) {
      return rule.groupHint;
    }
  }
  return undefined;
}

function mathStageBadgeFromGroupHint(groupHint?: SourceBlock["groupHint"]) {
  switch (groupHint) {
    case "guide":
      return "导";
    case "think":
      return "思";
    case "discuss":
      return "议";
    case "present":
      return "展";
    case "evaluate":
      return "评";
    case "check":
      return "检";
    case "assessment":
      return "用";
    default:
      return undefined;
  }
}

function resolveMathStageBadge(blocks: SourceBlock[]) {
  for (const block of blocks) {
    if (block.visibility !== "student") {
      continue;
    }
    const fromHint = mathStageBadgeFromGroupHint(block.groupHint);
    if (fromHint) {
      return fromHint;
    }
    const inferredHint = detectMathStageGroupHint(block.rawText);
    const fromText = mathStageBadgeFromGroupHint(inferredHint);
    if (fromText) {
      return fromText;
    }
  }
  return undefined;
}

function applyMathStageSemanticOverrides(parseResult: DocumentParseResult): DocumentParseResult {
  const blocks = parseResult.blocks.map((block) => {
    const stageGroupHint = detectMathStageGroupHint(block.rawText);
    const hasRealParentHeading = block.parentHeadingId && block.parentHeadingId !== block.id;
    const hasRealParentSection = block.parentSectionId && block.parentSectionId !== block.id;
    if (!stageGroupHint || block.visibility !== "student" || block.blockKind !== "title" || hasRealParentHeading || hasRealParentSection) {
      return block;
    }
    return {
      ...block,
      semanticRole: "stageTitle" as const,
      groupHint: stageGroupHint,
      headingStrength: "strong" as const,
      headingLevel: 1,
      pageBreakPolicy: "hard" as const,
      sectionBoundary: true,
      topicStart: false,
      taskLevel: 1,
      titleKind: "structural" as const
    };
  });

  return {
    ...parseResult,
    blocks,
    pages: parseResult.pages.map((page) => ({
      ...page,
      blockIds: [...page.blockIds]
    }))
  };
}

function createHumanitiesLayoutContext(): HumanitiesLayoutContext {
  return {
    blocksByIds,
    clonePlannedSlide,
    mergePlannedSlidePair,
    chooseTemplate: (blocks, designProfile, suggested) => chooseTemplateForProfile(blocks, designProfile, "humanities", suggested),
    resolveSingleSlideLayout
  };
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
  const isChineseDensePage = blocks.some((block) => block.visibility === "student" && /[\u4e00-\u9fff]/.test(block.rawText)) && blocks.some((block) => block.rawText.length >= 20);
  const adjustedTopTarget = isChineseDensePage ? Math.max(topTarget, 0.14) : topTarget;

  const tryNormalize = (candidate: Placement[]) => {
    let next = candidate.map((placement) => ({
      ...placement,
      frame: { ...placement.frame }
    }));

    const top = placementsTop(next);
    if (top > adjustedTopTarget) {
      next = translatePlacementsY(next, adjustedTopTarget - top);
    }

    const bottom = placementsBottom(next);
    if (bottom <= bottomLimit) {
      return next;
    }

    const overflow = bottom - bottomLimit;
    const currentTop = placementsTop(next);
    const availableUpwardShift = Math.max(0, currentTop - adjustedTopTarget);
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
      return isChineseDensePage && placementsTop(normalized) < adjustedTopTarget
        ? translatePlacementsY(normalized, Math.min(adjustedTopTarget - placementsTop(normalized), Math.max(0, bottomLimit - placementsBottom(normalized))))
        : normalized;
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

function chooseTemplateForProfile(blocks: SourceBlock[], designProfile: DesignProfile, profile: PaginationProfile = "default", suggested?: TemplateId | null): TemplateId {
  const normalizedSuggested = normalizeTemplateId(suggested);
  const candidates = candidateTemplatesForProfile(blocks, designProfile, profile);
  if (candidates.includes(normalizedSuggested)) {
    return normalizedSuggested;
  }
  return normalizeTemplateId(candidates[0] ?? deterministicTemplate(blocks, designProfile));
}

function effectiveBlockKindForProfile(block: SourceBlock, profile: PaginationProfile = "default") {
  if (profile === "chinese" && hasLongNumberedBodyTitle([block])) {
    return "paragraph";
  }
  if (isEnglishPaginationProfile(profile) && (isEnglishVocabularyInlineCue(block) || isEnglishExerciseLikeBlock(block))) {
    return "paragraph";
  }
  return block.blockKind;
}

function effectiveBlocksForProfile(blocks: SourceBlock[], profile: PaginationProfile = "default") {
  if (profile !== "chinese" && !isEnglishPaginationProfile(profile)) {
    return blocks;
  }
  return blocks.map((block) =>
    profile === "chinese" && hasLongNumberedBodyTitle([block])
      ? {
          ...block,
          blockKind: "paragraph" as const,
          headingLevel: 0,
          semanticRole: "bodyText" as const,
          titleKind: undefined
        }
      : isEnglishPaginationProfile(profile) && (isEnglishVocabularyInlineCue(block) || isEnglishExerciseLikeBlock(block))
      ? {
          ...block,
          blockKind: "paragraph" as const,
          headingLevel: 0,
          semanticRole: "bodyText" as const,
          titleKind: undefined
        }
      : block
  );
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

  if (visuals.length === 0 && isCompactStudyGroup(orderedBlocks)) {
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
        isShortStudyText(first) &&
        isShortStudyText(second) &&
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
  const topBandY = CHINESE_TITLE_Y;
  const contentTop = CHINESE_BODY_TOP;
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
      frame: { x: LEFT_COL_X, y: topBandY + 0.02, w: 0.80, h: TITLE_AREA_H }
    });
  }

  if (visuals[0]) {
    placements.push({
      blockId: visuals[0].id,
      regionId: "practice_visual",
      frame: { x: LEFT_COL_X, y: contentTop, w: 0.44, h: visualHeight }
    });
  }

  let promptY = contentTop + 0.03;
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
  let answerY = answerStartY + 0.02;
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
  const topBandY = CHINESE_TITLE_Y;
  const contentTop = CHINESE_BODY_TOP;
  const placements: Placement[] = [];
  const titleBlock = blocks.find((block) => block.blockKind === "title");
  const remaining = blocks.filter((block) => block.id !== titleBlock?.id);
  const visuals = remaining.filter((block) => isVisualHeavy(block));
  const texts = remaining.filter((block) => !isVisualHeavy(block));

  if (titleBlock) {
    placements.push({
      blockId: titleBlock.id,
      regionId: "summary_title",
      frame: { x: LEFT_COL_X, y: topBandY + 0.02, w: 0.80, h: TITLE_AREA_H }
    });
  }

  if (texts[0]) {
    placements.push({
      blockId: texts[0].id,
      regionId: "summary_highlight",
      frame: { x: LEFT_COL_X, y: contentTop + 0.03, w: visuals.length ? 0.47 : 0.84, h: 0.14 }
    });
  }

  let listY = contentTop + 0.24;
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
      frame: { x: RIGHT_COL_X, y: contentTop + 0.00 + index * 0.26, w: RIGHT_COL_W, h: 0.22 }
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

function resolveBestEnglishSlideLayout(
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile,
  suggested?: TemplateId | null,
  options?: { aiFirst?: boolean }
): ResolvedSlideLayout {
  return profileResolveBestEnglishSlideLayout(
    {
      clamp,
      isTextOnlyGroup,
      attemptElasticPageFit,
      sanitizePlacements,
      placementsBottom,
      placementsTop,
      translatePlacementsY,
      chooseTemplateForProfile,
      resolveSingleSlideLayout,
      pageFitMinGap: PAGE_FIT_MIN_GAP,
      pageFitTargetBottom: PAGE_FIT_TARGET_BOTTOM,
      englishContentSafeTop: ENGLISH_CONTENT_SAFE_TOP,
      blocksByIds,
      groupsAreConsecutive,
      isStrongBoundary,
      isEnglishTitleShellGroup,
      isEnglishContentRichSlide,
      isEnglishShortStructuralHeadingBlock,
      isEnglishShortStructuralHeadingSlide,
      mergeEnglishTitleShellLayoutSlides,
      tryAbsorbEnglishShellPrefix,
      shouldMergeEnglishSlides,
      rebuildEnglishSlideFromBlocks
    },
    blocks,
    typography,
    designProfile,
    suggested,
    options
  );
}

function resolveBestChemistrySlideLayout(
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile,
  suggested?: TemplateId | null
): ResolvedSlideLayout {
  const hasVisual = blocks.some((block) => block.editableLevel === "bitmap" || block.blockKind === "image" || block.blockKind === "table");
  const textCharTotal = blocks.reduce((sum, block) => (block.editableLevel === "text" ? sum + block.rawText.trim().length : sum), 0);
  const profile: PaginationProfile = "chemistry";
  if (!hasVisual && textCharTotal > 900) {
    return {
      templateId: chooseTemplateForProfile(blocks, designProfile, profile, suggested),
      placements: [],
      mergeSucceeded: false,
      splitReason: "split_due_to_true_overflow",
      bodyFontPt: typography.bodyFontPt,
      visualScale: 1
    };
  }
  const candidates = candidateTemplatesForProfile(blocks, designProfile, profile);
  const orderedCandidates = Array.from(
    new Set([suggested, ...candidates, chooseTemplateForProfile(blocks, designProfile, profile, suggested)].filter(Boolean) as TemplateId[])
  );
  let firstAttempt: ResolvedSlideLayout | undefined;

  for (const template of orderedCandidates) {
    const resolved = resolveSingleSlideLayout(blocks, template, typography, designProfile);
    firstAttempt ??= resolved;
    if (
      resolved.mergeSucceeded &&
      placementsBottom(resolved.placements) <= 0.92 &&
      !profileHasUnsafeChemistryPlacements(resolved.placements, blocks)
    ) {
      return resolved;
    }
  }

  const fallback = firstAttempt ?? resolveSingleSlideLayout(blocks, chooseTemplateForProfile(blocks, designProfile, profile, suggested), typography, designProfile);
  if (fallback.mergeSucceeded) {
    return {
      ...fallback,
      mergeSucceeded: false,
      splitReason: profileHasUnsafeChemistryPlacements(fallback.placements, blocks) ? "split_due_to_font_floor" : "split_due_to_true_overflow"
    };
  }
  return fallback;
}

function resolveBestChemistrySlideLayoutForGroup(
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile,
  suggested?: TemplateId | null
) {
  return resolveBestChemistrySlideLayout(blocks, typography, designProfile, suggested);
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
  const layoutProfile: PaginationProfile =
    orderedBlocks.some(
      (block) =>
        isMathTeachingStageTitle(block) ||
        isMathFormulaHeading(block) ||
        isMathFormulaLikeBlock(block) ||
        isMathFrontMatterTitle(block)
    )
      ? "math"
      : "default";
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
    const naturalPlacements = fitPlacementsWithinPage(
      buildCompactPlacementsForProfile(orderedBlocks, naturalHeights, gapCompact, layoutProfile),
      orderedBlocks
    );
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
    const compactPlacements = fitPlacementsWithinPage(
      buildCompactPlacementsForProfile(orderedBlocks, compactedTextHeights, gapTight, layoutProfile),
      orderedBlocks
    );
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
      const scaledPlacements = fitPlacementsWithinPage(
        buildCompactPlacementsForProfile(orderedBlocks, scaledHeights, gapTight, layoutProfile),
        orderedBlocks
      );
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
      const aggressivePlacements = fitPlacementsWithinPage(
        buildCompactPlacementsForProfile(orderedBlocks, aggressiveHeights, gapUltraCompact, layoutProfile),
        orderedBlocks
      );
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
    placements: buildCompactPlacementsForProfile(orderedBlocks, compactedTextHeights, gapTight, layoutProfile),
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
  return /^[a-zA-Z][.．、)]/.test(block.rawText.trim());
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
    if (current.length > 0 && isQuestionChoiceLine(block)) {
      current.push(block);
      currentKey = nextKey;
      continue;
    }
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
  if (profile === "chinese" && (isProfileStageTitle(block) || isProfilePromptOrQuestionTitle(block))) {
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
    if (profile === "chinese" && (isProfileStageTitle(block) || isProfilePromptOrQuestionTitle(block)) && current.length > 0) {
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

  if (profile === "biology") {
    const biologySplit = splitBiologyQuestionGroup(orderedBlocks, typography, designProfile);
    if (biologySplit) {
      return biologySplit.flatMap((group) => splitClusterBySemanticCapacity(group, typography, designProfile, profile));
    }
  }

  if (groupCanFitForProfile(orderedBlocks, typography, designProfile, profile)) {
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

function physicsGroupCanFit(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile) {
  return profilePhysicsGroupCanFit(createPhysicsLayoutContext(), blocks, typography, designProfile);
}

function mathSlideKind(blocks: SourceBlock[], plannedTemplate?: TemplateId) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  if (
    orderedBlocks.length === 1 &&
    (isMathTrueSectionCoverTitle(orderedBlocks[0]) || isMathLessonTitle(orderedBlocks[0]))
  ) {
    return "cover";
  }
  if (orderedBlocks.some((block) => isMathFrontMatterTitle(block))) {
    return "front_matter";
  }
  if (orderedBlocks.some((block) => block.blockKind === "title" || isMathTeachingStageTitle(block))) {
    return "content";
  }
  return undefined;
}

function groupCanFitForProfile(blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile, profile: PaginationProfile = "default") {
  if (profile === "physics") {
    return physicsGroupCanFit(blocks, typography, designProfile);
  }
  if (profile === "math") {
    return mathGroupCanFit(blocks, typography, designProfile);
  }
  if (isChemistryLikeProfile(profile)) {
    return profileChemistryGroupCanFit(
      {
        chooseTemplate: (candidateBlocks, candidateDesignProfile) =>
          chooseTemplateForProfile(candidateBlocks, candidateDesignProfile, profile),
        resolveSingleSlideLayout: (candidateBlocks, templateId, candidateTypography, candidateDesignProfile) =>
          resolveBestChemistrySlideLayoutForGroup(candidateBlocks, candidateTypography, candidateDesignProfile, templateId),
        placementsBottom: (placements) => placements.reduce((max, placement) => Math.max(max, placement.frame.y + placement.frame.h), 0)
      },
      blocks,
      typography,
      designProfile
    );
  }
  if (isEnglishPaginationProfile(profile)) {
    return resolveBestEnglishSlideLayout(blocks, typography, designProfile).mergeSucceeded;
  }
  return resolveSingleSlideLayout(blocks, chooseTemplate(blocks, designProfile), typography, designProfile).mergeSucceeded;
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
    const keepChemistryStageTitlesInline =
      isChemistryLikeProfile(profile) &&
      profileIsChemistryTopicOrStageTitle(block) &&
      current.length > 0 &&
      current.every((item) => item.blockKind === "title") &&
      current[current.length - 1]?.semanticRole !== "moduleTitle";
    const shouldKeepEnglishVocabularyCueInline =
      isEnglishPaginationProfile(profile) &&
      (
        isEnglishVocabularyInlineCue(block) ||
        isEnglishVocabularyEntryBlock(block) ||
        isEnglishExerciseLikeBlock(block) ||
        isEnglishTitleShellGroup([block])
      );
    if (startsNewSemanticUnit && !shouldKeepEnglishVocabularyCueInline && !keepChemistryStageTitlesInline) {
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
  const groups = splitGroupByHardSemanticStarts(blocks, profile).flatMap((semanticGroup) =>
    splitBlocksPreservingOrder(semanticGroup, typography, designProfile, profile)
  );
  return isChemistryLikeProfile(profile) ? repairChemistryTitleShellGroups(groups, typography, designProfile) : groups;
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

      if (isBiologyTeachingStageTitleStrict(titleBlock)) {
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

function repairChemistryTitleShellGroups(
  groups: SourceBlock[][],
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = groups.filter((group) => group.length > 0).map((group) => [...group]);
  for (let index = 0; index < repaired.length - 1; index += 1) {
    const current = repaired[index];
    while (current.length > 0 && index < repaired.length - 1 && isChemistryTeachingStageShellGroup(current)) {
      const next = repaired[index + 1];
      const nextBlocks = next.filter(Boolean);
      if (nextBlocks.length === 0) {
        repaired.splice(index + 1, 1);
        continue;
      }
      if (isStrongBoundary(nextBlocks[0]) || isStandaloneModuleTitle(nextBlocks[0])) {
        break;
      }
      if (!isChemistryTeachingStageShellGroup(nextBlocks) && !nextBlocks.some((block) => block.blockKind !== "title")) {
        break;
      }

      const candidate = [...current, ...nextBlocks];
      const resolved = resolveBestChemistrySlideLayout(candidate, typography, designProfile, chooseTemplateForProfile(candidate, designProfile, "chemistry"));
      const absorbedBlocks = resolved.mergeSucceeded ? nextBlocks : chemistryAbsorbablePrefix(current, nextBlocks, typography, designProfile);
      if (!absorbedBlocks.length) {
        break;
      }

      current.push(...absorbedBlocks);
      if (absorbedBlocks.length === nextBlocks.length) {
        repaired.splice(index + 1, 1);
      } else {
        next.splice(0, absorbedBlocks.length);
      }
      if (current.some((block) => block.blockKind !== "title")) {
        break;
      }
    }
  }
  return repaired.filter((group) => group.length > 0);
}

function chemistryAbsorbablePrefix(
  current: SourceBlock[],
  nextBlocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const prefix: SourceBlock[] = [];
  for (const block of nextBlocks) {
    prefix.push(block);
    if (block.blockKind !== "title") {
      break;
    }
  }
  if (!prefix.some((block) => block.blockKind !== "title")) {
    return [];
  }
  const candidate = [...current, ...prefix];
  const resolved = resolveBestChemistrySlideLayout(candidate, typography, designProfile, chooseTemplateForProfile(candidate, designProfile, "chemistry"));
  return resolved.mergeSucceeded ? prefix : [];
}

function isChemistryRealContentBlock(block: SourceBlock) {
  return block.blockKind !== "title" && !isShortShellTextBlock(block);
}

function isChemistryTeachingStageShellTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  const teachingStageHints = new Set(["guide", "think", "discuss", "present", "evaluate", "check", "assessment"]);
  const hasReadableChineseStageCue =
    /[导思议展评检用].*(环节|设计|讲评|分钟|min)/i.test(text) ||
    /^(?:[（(]?[一二三四五六七八九十\d]+[)）]?)?[“"'‘’]?[导思议展评检用][”"'‘’]?(?:$|环节|设计|[:：]|\d|min|分钟)/i.test(text) ||
    /^课\d+/.test(text);
  return (
    /[导思议展评检用].*(环节|设计|讲评|分钟|min)/i.test(text) ||
    /^(?:[（(]?[一二三四五六七八九十\d]+[)）]?)?[“"'‘’]?[导思议展评检用][”"'‘’]?(?:环节|$)/i.test(text) ||
    block.semanticRole === "stageTitle" &&
    (teachingStageHints.has(block.groupHint) ||
      hasReadableChineseStageCue ||
      /[导思议展评检用].*(环节|设计|讲评|分钟|min)/i.test(text) ||
      /^(?:[一二三四五六七八九十\d]+)?[“"'‘’]?[导思议展评检用][”"'‘’]?(?:$|环节|设计|[:：]|\d|min|分钟)/i.test(text) ||
      /^课\d+/.test(text))
  );
}

function isChemistryTeachingStageShellGroup(blocks: SourceBlock[]) {
  if (blocks.length === 0 || blocks.length > 3 || !blocks.some(isChemistryTeachingStageShellTitle)) {
    return false;
  }
  return blocks.every(
    (block) =>
      block.visibility === "student" &&
      block.editableLevel === "text" &&
      (block.blockKind === "title" || isShortShellTextBlock(block))
  );
}

function isChemistryEvaluateStageBoundary(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return block.groupHint === "evaluate" || /讲评|评\d+|[“"'‘’]?评[”"'‘’]?(?:环节|设计|[:：]|\d|min|分钟|$)/i.test(text);
}

function isChemistryLooseTitleShellGroup(blocks: SourceBlock[]) {
  if (blocks.length === 0 || blocks.length > 3) {
    return false;
  }
  if (blocks.some((block) => block.visibility !== "student" || block.editableLevel !== "text")) {
    return false;
  }
  const hasAnyTitle = blocks.some((block) => block.blockKind === "title");
  const hasOnlyShellLikeText = blocks.every((block) => block.blockKind === "title" || isShortShellTextBlock(block));
  const hasChemistrySemanticCue = blocks.some(
    (block) =>
      block.semanticRole === "topicTitle" ||
      block.semanticRole === "summaryTitle" ||
      block.semanticRole === "promptTitle" ||
      block.semanticRole === "stageTitle"
  );
  if (blocks.some((block) => isChemistryEvaluateStageBoundary(block))) {
    return false;
  }
  return hasAnyTitle && hasOnlyShellLikeText && hasChemistrySemanticCue;
}

function repairChemistryTeachingStageShellSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile,
  profile: PaginationProfile = "chemistry"
) {
  const repaired: AiPlannedSlide[] = [];
  let index = 0;

  while (index < plannedSlides.length) {
    let current = clonePlannedSlide(plannedSlides[index]);
    let currentBlocks = blocksByIds(parseResult, current.blockIds);
    let nextIndex = index + 1;
    let merged = false;

    while (
      nextIndex < plannedSlides.length &&
      (isChemistryTeachingStageShellGroup(currentBlocks) ) &&
      !currentBlocks.some((block) => block.blockKind !== "title" && !isShortShellTextBlock(block))
    ) {
      const next = plannedSlides[nextIndex];
      const nextBlocks = blocksByIds(parseResult, next.blockIds);
      const currentHasEvaluateBoundary = currentBlocks.some((block) => isChemistryEvaluateStageBoundary(block));
      const nextHasEvaluateBoundary = nextBlocks.some((block) => isChemistryEvaluateStageBoundary(block));
      const biologyCurrentHasStageBoundary =
        profile === "biology" && currentBlocks.some((block) => isBiologyTrueStageBoundaryBlock(block));
      const biologyNextHasStageBoundary =
        profile === "biology" && nextBlocks.some((block) => isBiologyTrueStageBoundaryBlock(block));
      if (profile === "chemistry" && nextHasEvaluateBoundary && !currentHasEvaluateBoundary) {
        break;
      }
      if (biologyNextHasStageBoundary && !biologyCurrentHasStageBoundary) {
        break;
      }
      const nextIsTitleShell = isChemistryTeachingStageShellGroup(nextBlocks)  || isSparseTitleShellGroup(nextBlocks, typography, designProfile);
      if (
        nextBlocks.length === 0 ||
        (isStrongBoundary(nextBlocks[0]) && !nextIsTitleShell && !nextBlocks.some((block) => block.blockKind !== "title")) ||
        isStandaloneModuleTitle(nextBlocks[0]) ||
        !groupsAreConsecutive(currentBlocks, nextBlocks, parseResult)
      ) {
        break;
      }
      const nextHasContent = nextBlocks.some((block) => block.blockKind !== "title");
      if (!nextIsTitleShell && !nextHasContent) {
        break;
      }

      const candidateBlocks = [...currentBlocks, ...nextBlocks];
      const resolved = resolveBestChemistrySlideLayout(candidateBlocks, typography, designProfile, chooseTemplateForProfile(candidateBlocks, designProfile, "chemistry"));
      const absorbedBlocks = resolved.mergeSucceeded ? nextBlocks : chemistryAbsorbablePrefix(currentBlocks, nextBlocks, typography, designProfile);
      if (!absorbedBlocks.length) {
        break;
      }

      const remainingNextBlockIds = nextBlocks.slice(absorbedBlocks.length).map((block) => block.id);
      current = {
        ...next,
        titleBlockId: current.titleBlockId ?? currentBlocks.find((block) => block.blockKind === "title")?.id ?? next.titleBlockId,
        blockIds: sourceSequence([...currentBlocks, ...absorbedBlocks]),
        teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
        templateId: undefined,
        reason: [current.reason, next.reason, "Merged chemistry teaching-stage shell with following content until it was no longer title-only."]
          .filter(Boolean)
          .join(" ")
      };
      currentBlocks = blocksByIds(parseResult, current.blockIds);
      merged = true;
      if (remainingNextBlockIds.length > 0) {
        plannedSlides[nextIndex] = {
          ...next,
          blockIds: remainingNextBlockIds,
          titleBlockId: remainingNextBlockIds.includes(next.titleBlockId ?? "") ? next.titleBlockId : remainingNextBlockIds[0],
          reason: [next.reason, "Remaining chemistry content after shell prefix absorption."].filter(Boolean).join(" ")
        };
      } else {
        nextIndex += 1;
      }
      if (currentBlocks.some((block) => block.blockKind !== "title")) {
        break;
      }
    }

    repaired.push(merged ? current : plannedSlides[index]);
    index = merged ? nextIndex : index + 1;
  }

  return repaired;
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

function mergeTitleOnlyPlannedSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile,
  profile: PaginationProfile = "default"
) {
  const merged: AiPlannedSlide[] = [];

  for (let index = 0; index < plannedSlides.length; index += 1) {
    const current = plannedSlides[index];
    const currentBlocks = blocksByIds(parseResult, current.blockIds);
    const currentIsChemistryShell =
      isChemistryLikeProfile(profile) &&
      currentBlocks.length <= 3 &&
      currentBlocks.every((block) => block.blockKind === "title") &&
      (isSparseTitleShellGroup(currentBlocks, typography, designProfile) || isChemistryLooseTitleShellGroup(currentBlocks));
    const currentIsTitleOnly = currentBlocks.length === 1 && currentBlocks[0]?.blockKind === "title";
    const currentIsMergeableTitleShell = currentIsTitleOnly || currentIsChemistryShell;

    if (!currentIsMergeableTitleShell || index === plannedSlides.length - 1) {
      merged.push(current);
      continue;
    }

    const next = plannedSlides[index + 1];
    const nextBlocks = blocksByIds(parseResult, next.blockIds);
    const nextStartsWithTitle = nextBlocks[0]?.blockKind === "title";
    const canMergeEnglishTitleShell =
      isEnglishTitleShellGroup(currentBlocks) &&
      (isEnglishTitleShellGroup(nextBlocks) || nextBlocks.some(isEnglishVocabularyInlineCue) || nextBlocks.some(isEnglishLanguagePointBlock));
    const canMergeIntoNextTitle =
      currentBlocks[0]?.semanticRole === "stageTitle" &&
      nextStartsWithTitle &&
      !isStrongBoundary(nextBlocks[0]) &&
      nextBlocks[0]?.semanticRole !== "moduleTitle";
    const canMergeChemistryTitleShellIntoNextTitle =
      isChemistryLikeProfile(profile) &&
      nextStartsWithTitle &&
      nextBlocks.some((block) => block.blockKind !== "title") &&
      groupsAreConsecutive(currentBlocks, nextBlocks, parseResult) &&
      !currentBlocks.some((block) => isChemistryTeachingStageShellTitle(block) || isChemistryEvaluateStageBoundary(block)) &&
      isSparseTitleShellGroup(currentBlocks, typography, designProfile) &&
      (
        resolveBestChemistrySlideLayoutForGroup(
          [...currentBlocks, ...nextBlocks],
          typography,
          designProfile,
          chooseTemplateForProfile([...currentBlocks, ...nextBlocks], designProfile, "chemistry", next.templateId)
        ).mergeSucceeded
      );
    const canMergeHumanitiesStageShell = profile === "humanities" && currentBlocks.some(profileIsHumanitiesStageTitle);

    if (
      nextStartsWithTitle &&
      !canMergeIntoNextTitle &&
      !canMergeChemistryTitleShellIntoNextTitle &&
      !canMergeEnglishTitleShell &&
      !canMergeHumanitiesStageShell
    ) {
      merged.push(current);
      continue;
    }

    merged.push({
      ...next,
      titleBlockId: current.titleBlockId ?? currentBlocks.find((block) => block.blockKind === "title")?.id ?? next.titleBlockId,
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

function mergeEnglishTitleShellPlannedSlides(plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult) {
  const merged: AiPlannedSlide[] = [];

  for (let index = 0; index < plannedSlides.length; index += 1) {
    const current = plannedSlides[index];
    const currentBlocks = blocksByIds(parseResult, current.blockIds);
    if (!isEnglishTitleShellGroup(currentBlocks) || index === plannedSlides.length - 1) {
      merged.push(current);
      continue;
    }

    const next = plannedSlides[index + 1];
    const nextBlocks = blocksByIds(parseResult, next.blockIds);
    const canMerge =
      groupsAreConsecutive(currentBlocks, nextBlocks, parseResult) &&
      (isEnglishTitleShellGroup(nextBlocks) || nextBlocks.some(isEnglishVocabularyInlineCue) || nextBlocks.some(isEnglishLanguagePointBlock));

    if (!canMerge) {
      merged.push(current);
      continue;
    }

    merged.push({
      ...next,
      titleBlockId: current.titleBlockId ?? currentBlocks[0]?.id ?? next.titleBlockId,
      blockIds: sourceSequence([...currentBlocks, ...nextBlocks]),
      teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
      reason: [current.reason, next.reason, "Merged adjacent English vocabulary heading shell."]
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
  if (params.designProfile === "classroom" && right.some((block) => isBiologyTeachingStageTitleStrict(block) || block.semanticRole === "stageTitle")) {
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
  const rightStartsChoiceBlock = rightFirst.blockKind === "paragraph" && /^[A-D][.．、)]/.test(normalizeSemanticText(rightFirst.rawText));
  const sameContext = groupsShareSemanticContext(left, right);
  const leftHasText = left.some((block) => block.editableLevel === "text");
  const leftIsDenseVisualOnly = isVisualOnlyGroup(left) && left.some(isDenseTable);
  const leftHasQuestionChoice = hasQuestionChoiceLine(left);
  const rightHasQuestionChoice = hasQuestionChoiceLine(right);
  const biologyQuestionUnitContinuation =
    params.parseResult.title &&
    params.designProfile === "classroom" &&
    params.parseResult.blocks.length > 0 &&
    (left.some(isBiologyTeachingStageTitle) || left.some((block) => block.semanticRole === "taskTitle" && block.blockKind === "title")) &&
    rightFirst.blockKind === "title" &&
    (rightFirst.semanticRole === "taskTitle" || rightFirst.semanticRole === "topicTitle") &&
    sameContext &&
    isTextOnlyGroup(left) &&
    isTextOnlyGroup(right);

  if ((rightIsImageOnly || rightIsSmallVisualOnly) && leftHasText) {
    return true;
  }
  if (rightIsShortTextContinuation && sameContext) {
    return true;
  }
  if ((leftHasQuestionChoice || rightHasQuestionChoice) && sameContext && isTextOnlyGroup(left) && isTextOnlyGroup(right)) {
    return true;
  }
  if (biologyQuestionUnitContinuation) {
    return true;
  }
  if (rightStartsTaskHeading && sameContext && isTextOnlyGroup(left) && isTextOnlyGroup(right) && textCharCount(combined) <= 520) {
    return true;
  }
  if (rightStartsPromptHeading && sameContext && isTextOnlyGroup(left) && isTextOnlyGroup(right) && textCharCount(combined) <= 620) {
    return true;
  }
  if (rightStartsChoiceBlock && sameContext && isTextOnlyGroup(left) && isTextOnlyGroup(right) && textCharCount(combined) <= 720) {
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
  return profileMathGroupCanFit(
    {
      resolveSingleSlideLayout,
      chooseTemplate
    },
    blocks,
    typography,
    designProfile
  );
}

function buildMathCoverPlacements(blocks: SourceBlock[]): Placement[] {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  return orderedBlocks.map((block, index) => ({
    blockId: block.id,
    regionId: index === 0 ? "cover_title" : `cover_body_${index}`,
    frame: index === 0 ? { x: 0.12, y: 0.30, w: 0.76, h: 0.20 } : { x: 0.18, y: 0.58 + (index - 1) * 0.09, w: 0.64, h: 0.07 }
  }));
}

function buildMathFrontMatterPlacements(blocks: SourceBlock[], typography: TypographyProfile): Placement[] {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const heights = orderedBlocks.map((block, index) => {
    const estimated = estimateTextHeight(block, typography, STACK_W);
    if (index === 0) {
      return clamp(estimated, 0.09, 0.13);
    }
    return clamp(estimated, 0.09, 0.18);
  });
  return buildMathCompactPlacements(orderedBlocks, heights, 0.024);
}

function buildMathKnowledgePlacements(blocks: SourceBlock[], typography: TypographyProfile): Placement[] | null {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const heights = orderedBlocks.map((block, index) => {
    const estimated = estimateTextHeight(block, typography, STACK_W);
    if (index === 0) {
      return clamp(estimated, 0.09, 0.13);
    }
    if (isMathFormulaHeading(block)) {
      return clamp(estimated, 0.075, 0.11);
    }
    if (isMathFormulaLikeBlock(block)) {
      return clamp(Math.max(estimated, 0.085), 0.085, 0.18);
    }
    return clamp(estimated, 0.07, 0.14);
  });
  const placements = buildMathCompactPlacements(orderedBlocks, heights, 0.02);
  return placementsFitPageWindow(placements) ? placements : null;
}

function buildMathWorkedExamplePlacements(blocks: SourceBlock[], typography: TypographyProfile): Placement[] | null {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const titleBlock = orderedBlocks.find((block) => block.blockKind === "title");
  const remaining = orderedBlocks.filter((block) => block.id !== titleBlock?.id);
  const visuals = remaining.filter((block) => isVisualHeavy(block));
  const texts = remaining.filter((block) => !isVisualHeavy(block));
  if (visuals.length === 0) {
    return null;
  }

  const placements: Placement[] = [];
  let leftY = CONTENT_TOP;
  if (titleBlock) {
    const titleH = clamp(estimateTextHeight(titleBlock, typography, 0.8), 0.09, 0.13);
    placements.push({
      blockId: titleBlock.id,
      regionId: "two_col_title",
      frame: { x: LEFT_COL_X, y: TOP_BAND_Y, w: 0.8, h: titleH }
    });
    leftY = Math.max(leftY, TOP_BAND_Y + titleH + 0.03);
  }

  const gap = 0.018;
  for (const [index, block] of texts.entries()) {
    const preferredMax = index === 0 ? 0.20 : isMathFormulaLikeBlock(block) ? 0.16 : 0.13;
    const preferredMin = index === 0 ? 0.09 : isMathFormulaLikeBlock(block) ? 0.085 : 0.07;
    const h = clamp(Math.max(estimateTextHeight(block, typography, LEFT_COL_W), preferredMin), preferredMin, preferredMax);
    if (leftY + h > CONTENT_BOTTOM + 0.001) {
      return null;
    }
    placements.push({
      blockId: block.id,
      regionId: `left_text_${index + 1}`,
      frame: { x: LEFT_COL_X, y: leftY, w: LEFT_COL_W, h }
    });
    leftY += h + gap;
  }

  const visualSlots = visuals.length === 1 ? [{ y: CONTENT_TOP, h: CONTENT_H }] : [{ y: CONTENT_TOP, h: (CONTENT_H - gap) / 2 }, { y: CONTENT_TOP + (CONTENT_H - gap) / 2 + gap, h: (CONTENT_H - gap) / 2 }];
  visuals.slice(0, visualSlots.length).forEach((block, index) => {
    const slot = visualSlots[index];
    placements.push({
      blockId: block.id,
      regionId: `visual_${index + 1}`,
      frame: { x: RIGHT_COL_X, y: slot.y, w: RIGHT_COL_W, h: slot.h }
    });
  });

  return placementsFitBounds(placements) ? placements : null;
}

function resolveBestMathSlideLayout(
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile
): ResolvedSlideLayout {
  return profileResolveBestMathSlideLayout(
    {
      resolveSingleSlideLayout,
      chooseTemplate
    },
    blocks,
    typography,
    designProfile
  );
}

function resolveBestPhysicsSlideLayout(
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile
): ResolvedSlideLayout {
  return profileResolveBestPhysicsSlideLayout(createPhysicsLayoutContext(), blocks, typography, designProfile);
}

const isPhysicsLessonTitle = profileIsPhysicsLessonTitle;
const isPhysicsFrontMatterTitle = profileIsPhysicsFrontMatterTitle;
const isPhysicsStageTitle = profileIsPhysicsStageTitle;
const isPhysicsFrontMatterBody = profileIsPhysicsFrontMatterBody;
const isPhysicsSectionSubTitle = profileIsPhysicsSectionSubTitle;

function repairPhysicsClassroomRhythmSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  return profileRepairPhysicsClassroomRhythmSlides(createPhysicsLayoutContext(), plannedSlides, parseResult, typography, designProfile);
}

function compactPhysicsCandidateGroups(
  groups: SourceBlock[][],
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  return profileCompactPhysicsCandidateGroups(createPhysicsLayoutContext(), groups, typography, designProfile);
}

function splitPhysicsOverflowGroups(
  groups: SourceBlock[][],
  typography: TypographyProfile,
  designProfile: DesignProfile
): SourceBlock[][] {
  return profileSplitPhysicsOverflowGroups(createPhysicsLayoutContext(), groups, typography, designProfile);
}

function compactPhysicsShortLayoutSlides(
  slides: LayoutSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  return profileCompactPhysicsShortLayoutSlides(createPhysicsLayoutContext(), slides, parseResult, typography, designProfile);
}

function isReadableChineseTeachingStageTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (!text) {
    return false;
  }
  return /^(?:[（(]?[一二三四五六七八九十\d]+[)）]?|【[^】]+】|\d+[.．、)])/.test(text);
}

function isBiologyTeachingStageTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (!text || /^【[导思议展评检用]】/.test(text)) {
    return false;
  }
  return /[导思议展评检用].*(?:环节|设计|讲评|分钟|min)/i.test(text) || isReadableChineseTeachingStageTitle(block);
}

function isBiologyTeachingStageTitleStrict(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (!text) {
    return false;
  }
  if (/^【[导思议展评检用]】/.test(text)) {
    return false;
  }
  return /^[（(]?[一二三四五六七八九十\d]+[)）]?[“"'‘’]?[导思议展评检用][”"'‘’]?[^A-Za-z0-9]*?(?:环节|设计|讲评|分钟|min).*$/i.test(text);
}

function findLeadingBiologyStageBodyEnd(blocks: SourceBlock[]) {
  if (!blocks.length || !isBiologyTeachingStageTitle(blocks[0])) {
    return -1;
  }
  let endIndex = 0;
  let sawBody = false;
  for (let index = 1; index < blocks.length; index += 1) {
    const block = blocks[index];
    if (!block) {
      break;
    }
    if (isBiologyTeachingStageTitleStrict(block) || isStandaloneModuleTitle(block)) {
      break;
    }
    endIndex = index;
    sawBody = true;
    if (block.blockKind !== "title" && !isShortShellTextBlock(block)) {
      break;
    }
  }
  return sawBody ? endIndex : -1;
}

function isBiologyTrueStageBoundaryBlock(block?: SourceBlock) {
  return Boolean(block && (isBiologyTeachingStageTitleStrict(block) || (block.semanticRole === "stageTitle" && isBiologyTeachingStageTitle(block))));
}

function sameBiologyStageContext(block: SourceBlock | undefined, stageBlock: SourceBlock | undefined) {
  return Boolean(block && stageBlock && block.parentHeadingId === stageBlock.id);
}

function hasBiologyStageLikeGroupHint(block?: SourceBlock) {
  return Boolean(
    block &&
      (block.groupHint === "think" ||
        block.groupHint === "discuss" ||
        block.groupHint === "present" ||
        block.groupHint === "evaluate" ||
        block.groupHint === "check")
  );
}

function isBiologyStageCueTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (!text || isBiologyTrueStageBoundaryBlock(block)) {
    return false;
  }
  return /^(?:[“"'‘’]?[导思议展评检用][”"'‘’]?|[导思议展评检用][:：])/.test(text);
}

function isBiologyDiscussStageHardBoundaryTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (!text) {
    return false;
  }
  return (
    /^[（(]?[一二三四五六七八九十\d]+[)）]?[“"'‘’]?议[”"'‘’]?[^A-Za-z0-9]*?(?:环节|设计|讲评|分钟|min).*$/i.test(text) ||
    /^(?:[“"'‘’]?议[”"'‘’]?|议[:：])$/.test(text)
  );
}

function compactChemistryLikeShortLayoutSlides(
  slides: LayoutSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile,
  profile: PaginationProfile
) {
  const compacted: LayoutSlide[] = [];
  let index = 0;

  while (index < slides.length) {
    const current = slides[index];
    const next = slides[index + 1];
    if (!next) {
      compacted.push(current);
      index += 1;
      continue;
    }

    const currentBlocks = blocksByIds(parseResult, current.placements.map((placement) => placement.blockId));
    const nextBlocks = blocksByIds(parseResult, next.placements.map((placement) => placement.blockId));
    const currentIsTeachingStageShell =
      profile === "biology"
        ? currentBlocks.some((block) => isBiologyTrueStageBoundaryBlock(block))
        : currentBlocks.some((block) => isChemistryTeachingStageShellTitle(block));
    const nextStartsTeachingStageShell =
      profile === "biology"
        ? Boolean(nextBlocks[0] && isBiologyTrueStageBoundaryBlock(nextBlocks[0]))
        : Boolean(nextBlocks[0] && isChemistryTeachingStageShellTitle(nextBlocks[0]));
    const biologyDiscussStageHardBoundary =
      profile === "biology" && nextBlocks.some((block) => isBiologyDiscussStageHardBoundaryTitle(block));
    const biologyHasStageBoundaryOrHint =
      profile === "biology" &&
      [...currentBlocks, ...nextBlocks].some((block) => isBiologyTrueStageBoundaryBlock(block));
    const currentIsShortShell =
      currentBlocks.length > 0 &&
      currentBlocks.length <= 2 &&
      currentBlocks.every((block) => block.blockKind === "title" || isShortShellTextBlock(block));
    const nextHasContent = nextBlocks.some((block) => block.blockKind !== "title");

    const isSourceAdjacent =
      currentBlocks.length > 0 &&
      nextBlocks.length > 0 &&
      Math.max(...currentBlocks.map((block) => block.order)) < Math.min(...nextBlocks.map((block) => block.order));
    if (
      currentIsTeachingStageShell ||
      nextStartsTeachingStageShell ||
      biologyDiscussStageHardBoundary ||
      biologyHasStageBoundaryOrHint ||
      !currentIsShortShell ||
      !nextHasContent ||
      (!groupsAreConsecutive(currentBlocks, nextBlocks, parseResult) && !(profile === "biology" && isSourceAdjacent))
    ) {
      compacted.push(current);
      index += 1;
      continue;
    }

    const candidateBlocks = [...currentBlocks, ...nextBlocks];
    const templateId = chooseTemplateForProfile(candidateBlocks, designProfile, "chemistry", next.templateId);
    const biologyShortPairPlacements =
      profile === "biology" && candidateBlocks.length === 2 && currentBlocks.length === 1 && nextBlocks.length === 1
        ? [
            {
              blockId: candidateBlocks[0].id,
              regionId: "biology_short_pair_title",
              frame: { x: STACK_X, y: TOP_BAND_Y, w: STACK_W, h: 0.13 }
            },
            {
              blockId: candidateBlocks[1].id,
              regionId: "biology_short_pair_body",
              frame: { x: STACK_X, y: CONTENT_TOP, w: STACK_W, h: 0.18 }
            }
          ]
        : undefined;
    const resolved =
      biologyShortPairPlacements
        ? {
            templateId: "titleThenBodyCompact" as const,
            placements: biologyShortPairPlacements,
            mergeSucceeded: true,
            bodyFontPt: typography.bodyFontPt,
            visualScale: 1
          }
      : profile === "biology"
        ? resolveSingleSlideLayout(candidateBlocks, templateId, typography, designProfile)
        : resolveBestChemistrySlideLayoutForGroup(candidateBlocks, typography, designProfile, templateId);
    if (!resolved.mergeSucceeded || placementsBottom(resolved.placements) > 0.92) {
      compacted.push(current);
      index += 1;
      continue;
    }

    const orderedPlacements = orderPlacementsBySource(resolved.placements, candidateBlocks);
    compacted.push({
      ...next,
      slideId: current.slideId,
      order: current.order,
      sourcePage: current.sourcePage,
      title: currentBlocks.find((block) => block.blockKind === "title")?.rawText ?? next.title,
      templateId: resolved.templateId,
      placements: sanitizePlacements(orderedPlacements),
      sourceSequence: sourceSequence(candidateBlocks),
      placementSequence: orderedPlacements.map((placement) => placement.blockId),
      mergeSucceeded: true,
      splitReason: undefined,
      mergeReason: "merged_after_chemistry_like_shell_compaction",
      semanticRoles: Array.from(new Set(candidateBlocks.map((block) => block.semanticRole))),
      visualScale: resolved.visualScale,
      teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
      warnings: [
        ...current.warnings.filter((warning) => !warning.startsWith("Pagination reason:")),
        ...next.warnings.filter((warning) => !warning.startsWith("Pagination reason:")),
        "Merged sparse chemistry-like title shell with the following content slide."
      ]
    });
    index += 2;
  }

  return compacted.map((slide, slideIndex) => ({ ...slide, order: slideIndex + 1 }));
}

function mergeBiologyShortSingletonLayoutSlides(slides: LayoutSlide[], parseResult: DocumentParseResult) {
  const merged: LayoutSlide[] = [];
  let index = 0;

  while (index < slides.length) {
    const current = slides[index];
    const next = slides[index + 1];
    if (!next) {
      merged.push(current);
      index += 1;
      continue;
    }

    const currentBlocks = blocksByIds(parseResult, current.placements.map((placement) => placement.blockId));
    const nextBlocks = blocksByIds(parseResult, next.placements.map((placement) => placement.blockId));
    const currentBlock = currentBlocks[0];
    const nextBlock = nextBlocks[0];
    const canMerge =
      currentBlocks.length === 1 &&
      nextBlocks.length === 1 &&
      currentBlock?.blockKind === "title" &&
      nextBlock &&
      nextBlock.blockKind !== "title" &&
      !isBiologyTeachingStageTitle(currentBlock) &&
      currentBlock.order < nextBlock.order;

    if (!canMerge) {
      merged.push(current);
      index += 1;
      continue;
    }

    const placements: Placement[] = [
      {
        blockId: currentBlock.id,
        regionId: "biology_short_singleton_title",
        frame: { x: STACK_X, y: TOP_BAND_Y, w: STACK_W, h: 0.13 }
      },
      {
        blockId: nextBlock.id,
        regionId: "biology_short_singleton_body",
        frame: { x: STACK_X, y: CONTENT_TOP, w: STACK_W, h: 0.2 }
      }
    ];
    merged.push({
      ...next,
      slideId: current.slideId,
      order: current.order,
      sourcePage: current.sourcePage,
      title: currentBlock.rawText,
      templateId: "titleThenBodyCompact",
      placements: sanitizePlacements(placements),
      sourceSequence: [currentBlock.id, nextBlock.id],
      placementSequence: [currentBlock.id, nextBlock.id],
      mergeSucceeded: true,
      splitReason: undefined,
      mergeReason: "merged_after_biology_short_singleton_compaction",
      semanticRoles: Array.from(new Set([currentBlock.semanticRole, nextBlock.semanticRole])),
      teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
      warnings: [
        ...current.warnings.filter((warning) => !warning.startsWith("Pagination reason:")),
        ...next.warnings.filter((warning) => !warning.startsWith("Pagination reason:")),
        "Merged short biology singleton title with its following body line."
      ]
    });
    index += 2;
  }

  return merged.map((slide, slideIndex) => ({ ...slide, order: slideIndex + 1 }));
}

function repairBiologyStageTitleOnlyLayoutSlides(slides: LayoutSlide[], parseResult: DocumentParseResult) {
  const merged: LayoutSlide[] = [];
  let index = 0;

  while (index < slides.length) {
    const current = slides[index];
    const next = slides[index + 1];
    if (!next) {
      merged.push(current);
      index += 1;
      continue;
    }

    const currentBlocks = blocksByIds(parseResult, current.placements.map((placement) => placement.blockId));
    const nextBlocks = blocksByIds(parseResult, next.placements.map((placement) => placement.blockId));
    const currentBlock = currentBlocks[0];
    const currentText = currentBlock?.rawText ?? "";
    void currentText;
    const looksLikeBiologyStageTitle =
      currentBlocks.length === 1 &&
      currentBlock?.blockKind === "title" &&
      /[导思议展评检用].*(环节|设计|讲评|分钟|min)/i.test(normalizeSemanticText(currentText));
    const nextPrefixCount = nextBlocks.findIndex((block) => isBiologyTeachingStageTitleStrict(block) || isStandaloneModuleTitle(block));
    const absorbCount = nextPrefixCount >= 0 ? nextPrefixCount : Math.min(2, nextBlocks.length);
  const canMerge = looksLikeBiologyStageTitle && absorbCount > 0 && !nextBlocks.some((block) => block.semanticRole === "stageTitle");
    const stageAwarePrefixBlocks = nextBlocks.slice(0, absorbCount);
    const stageAwareCanMerge =
      currentBlocks.length === 1 &&
      isBiologyTrueStageBoundaryBlock(currentBlock) &&
      absorbCount > 0 &&
      stageAwarePrefixBlocks.every(
        (block) => !isBiologyTrueStageBoundaryBlock(block) && (block.semanticRole !== "stageTitle" || sameBiologyStageContext(block, currentBlock))
      );

    if ((!canMerge && !stageAwareCanMerge) || !currentBlock) {
      merged.push(current);
      index += 1;
      continue;
    }

    const absorbablePrefix = stageAwarePrefixBlocks.filter((block) => !isBiologyTrueStageBoundaryBlock(block));
    const candidateBlocks = [currentBlock, ...absorbablePrefix];
    if (candidateBlocks.length < 2) {
      merged.push(current);
      index += 1;
      continue;
    }
    const localTypography = {
      bodyFontPt: next.bodyFontPt,
      titleFontPt: Math.max(next.bodyFontPt + 12, 30),
      tableFontPt: Math.max(next.bodyFontPt - 3, 15),
      captionFontPt: Math.max(next.bodyFontPt - 3, 12)
    };
    const heights = candidateBlocks.map((block, blockIndex) =>
      blockIndex === 0 ? 0.13 : clamp(estimateTextHeight(block, localTypography, STACK_W), 0.075, 0.18)
    );
    const placements = buildCompactPlacements(candidateBlocks, heights, 0.02);

    merged.push({
      ...next,
      slideId: current.slideId,
      order: current.order,
      sourcePage: current.sourcePage,
      title: currentBlock.rawText,
      templateId: "titleThenBodyCompact",
      placements: sanitizePlacements(placements),
      sourceSequence: sourceSequence(candidateBlocks),
      placementSequence: candidateBlocks.map((block) => block.id),
      mergeSucceeded: true,
      splitReason: undefined,
      mergeReason: "merged_biology_stage_title_with_following_body",
      semanticRoles: Array.from(new Set(candidateBlocks.map((block) => block.semanticRole))),
      teacherNoteIds: Array.from(new Set([...current.teacherNoteIds, ...next.teacherNoteIds])),
      warnings: [
        ...current.warnings.filter((warning) => !warning.startsWith("Pagination reason:")),
        ...next.warnings.filter((warning) => !warning.startsWith("Pagination reason:")),
        "Merged biology teaching stage title-only slide with following body content."
      ]
    });
    index += absorbCount >= nextBlocks.length ? 2 : 1;
  }

  return merged.map((slide, slideIndex) => ({ ...slide, order: slideIndex + 1 }));
}

function repairBiologyTeachingStageContinuationLayoutSlides(slides: LayoutSlide[], parseResult: DocumentParseResult) {
  const merged: LayoutSlide[] = [];
  let index = 0;

  const isBiologyStageTaskLine = (block?: SourceBlock) => {
    if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
      return false;
    }
    const text = normalizeSemanticText(block.rawText);
    return (
      (block.semanticRole === "topicTitle" || block.semanticRole === "taskTitle") &&
      block.headingLevel <= 2 &&
      text.length <= 32 &&
      /^\d+[.銆侊紟]/.test(text) &&
      !/[？?]/.test(text) &&
      !/[A-D][.．、)]/.test(text)
    );
  };

  const isBoundaryStart = (blocks: SourceBlock[]) => {
    const first = blocks[0];
    return Boolean(first && (isBiologyTeachingStageTitleStrict(first) || isStandaloneModuleTitle(first)) && !isBiologyStageTaskLine(first));
  };

  const canAbsorbStageContinuation = (blocks: SourceBlock[], stageBlock?: SourceBlock) =>
    blocks.length > 0 &&
    !blocks.some((block) => isBiologyTrueStageBoundaryBlock(block) || (block.semanticRole === "stageTitle" && !sameBiologyStageContext(block, stageBlock))) &&
    !blocks.some((block) => isBiologyStageCueTitle(block) && !sameBiologyStageContext(block, stageBlock)) &&
    !isBoundaryStart(blocks) &&
    !blocks.some(
      (block) =>
        block.visibility !== "student" ||
        isVisualHeavy(block) ||
        (block.blockKind === "title" && (isBiologyTeachingStageTitleStrict(block) || isStandaloneModuleTitle(block)))
    ) &&
    textCharCount(blocks) <= 420;

  const canAbsorbQuestionUnit = (blocks: SourceBlock[]) => {
    const first = blocks[0];
    if (first && (isBiologyTeachingStageTitleStrict(first) || isStandaloneModuleTitle(first))) {
      return false;
    }
    if (blocks.some((block) => isBiologyStageCueTitle(block))) {
      return false;
    }
    if (blocks.some((block) => isBiologyTeachingStageTitleStrict(block) || isStandaloneModuleTitle(block))) {
      return false;
    }
    const units = buildBiologyQuestionUnits(blocks);
    return units.length === 1 && units[0].length > 0 && textCharCount(units[0]) <= 420;
  };

  const stageContinuationHeight = (block: SourceBlock, blockIndex: number, typography: TypographyProfile) => {
    if (blockIndex === 0) {
      return 0.13;
    }
    const text = normalizeSemanticText(block.rawText);
    if (isBiologyStageTaskLine(block)) {
      return text.length <= 18 ? 0.07 : 0.085;
    }
    if (block.blockKind === "title" && block.semanticRole === "promptTitle" && text.length <= 8) {
      return 0.07;
    }
    return clamp(estimateTextHeight(block, typography, STACK_W), 0.055, 0.14);
  };

  while (index < slides.length) {
    const current = slides[index];
    const currentBlocks = blocksByIds(parseResult, current.placements.map((placement) => placement.blockId));
    const currentBlock = currentBlocks[0];
    const hasBiologyStageMarker = currentBlocks.some((block) => isBiologyTrueStageBoundaryBlock(block));
    const canStartRepair =
      Boolean(currentBlock && isBiologyTrueStageBoundaryBlock(currentBlock) && hasBiologyStageMarker) &&
      !currentBlocks.some((block) => block.blockKind === "image" || block.blockKind === "table") &&
      currentBlocks.length <= 8 &&
      textCharCount(currentBlocks) <= 460;

    if (!canStartRepair || !currentBlock) {
      merged.push(current);
      index += 1;
      continue;
    }

    let candidateBlocks = [...currentBlocks];
    let absorbedSlideCount = 0;
    let lastGoodBlocks: SourceBlock[] | undefined;
    let lastGoodSlideCount = 0;
    let lastGoodSlide: LayoutSlide | undefined;
    let probeIndex = index + 1;

    while (probeIndex < slides.length && absorbedSlideCount < 3) {
      const probeSlide = slides[probeIndex];
      const probeBlocks = blocksByIds(parseResult, probeSlide.placements.map((placement) => placement.blockId));
      if (isBiologyDiscussStageHardBoundaryTitle(probeBlocks[0])) {
        break;
      }
      if (probeBlocks.some((block) => isBiologyTrueStageBoundaryBlock(block))) {
        break;
      }
      if (!canAbsorbStageContinuation(probeBlocks, currentBlock) && !canAbsorbQuestionUnit(probeBlocks)) {
        break;
      }

      const probeCandidate = [...candidateBlocks, ...probeBlocks];
      const localTypography = {
        bodyFontPt: probeSlide.bodyFontPt,
        titleFontPt: Math.max(probeSlide.bodyFontPt + 12, 30),
        tableFontPt: Math.max(probeSlide.bodyFontPt - 3, 15),
        captionFontPt: Math.max(probeSlide.bodyFontPt - 3, 12)
      };
      const heights = probeCandidate.map((block, blockIndex) => stageContinuationHeight(block, blockIndex, localTypography));
      const placements = buildCompactPlacements(probeCandidate, heights, 0.016);
      if (placementsBottom(placements) > 0.92) {
        break;
      }

      candidateBlocks = probeCandidate;
      absorbedSlideCount += 1;
      lastGoodBlocks = probeCandidate;
      lastGoodSlideCount = absorbedSlideCount;
      lastGoodSlide = probeSlide;
      probeIndex += 1;
    }

    if (!lastGoodBlocks || !lastGoodSlide) {
      merged.push(current);
      index += 1;
      continue;
    }

    if (!isBiologyTrueStageBoundaryBlock(lastGoodBlocks[0]) || !lastGoodBlocks.some((block) => isBiologyTrueStageBoundaryBlock(block))) {
      merged.push(current);
      index += 1;
      continue;
    }

    const absorbedSlides = slides.slice(index, index + lastGoodSlideCount + 1);
    const localTypography = {
      bodyFontPt: lastGoodSlide.bodyFontPt,
      titleFontPt: Math.max(lastGoodSlide.bodyFontPt + 12, 30),
      tableFontPt: Math.max(lastGoodSlide.bodyFontPt - 3, 15),
      captionFontPt: Math.max(lastGoodSlide.bodyFontPt - 3, 12)
    };
    const heights = lastGoodBlocks.map((block, blockIndex) => stageContinuationHeight(block, blockIndex, localTypography));
    const placements = buildCompactPlacements(lastGoodBlocks, heights, 0.016);
    const renderedPlacements = placements.map((placement, placementIndex) => ({
      ...placement,
      renderAsBody: placementIndex > 0
    }));

    merged.push({
      ...lastGoodSlide,
      slideId: current.slideId,
      order: current.order,
      sourcePage: current.sourcePage,
      title: currentBlock.rawText,
      templateId: "titleThenBodyCompact",
      placements: sanitizePlacements(renderedPlacements),
      sourceSequence: sourceSequence(lastGoodBlocks),
      placementSequence: lastGoodBlocks.map((block) => block.id),
      mergeSucceeded: true,
      splitReason: undefined,
      mergeReason: "merged_biology_stage_title_with_continuation_slides",
      semanticRoles: Array.from(new Set(lastGoodBlocks.map((block) => block.semanticRole))),
      teacherNoteIds: Array.from(new Set(absorbedSlides.flatMap((slide) => slide.teacherNoteIds))),
      warnings: [
        ...absorbedSlides.flatMap((slide) => slide.warnings.filter((warning) => !warning.startsWith("Pagination reason:"))),
        "Merged biology teaching stage title with its continuation slides."
      ]
    });
    index += lastGoodSlideCount + 1;
  }

  return merged.map((slide, slideIndex) => ({ ...slide, order: slideIndex + 1 }));
}

function repairBiologyTeachingStageSlides(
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
    const currentBoundaryBlock = currentBlocks[0];
    if (!isBiologyTrueStageBoundaryBlock(currentBoundaryBlock)) {
      continue;
    }
    const nextBlocks = blocksByIds(parseResult, repaired[index + 1].blockIds);
    if (nextBlocks.length === 0) {
      continue;
    }
    const bodyEnd = findLeadingBiologyStageBodyEnd([...currentBlocks, ...nextBlocks]);
    if (bodyEnd < 0) {
      continue;
    }

    const absorbedNextCount = Math.max(0, bodyEnd + 1 - currentBlocks.length);
    const candidate = [...currentBlocks, ...nextBlocks.slice(0, absorbedNextCount)];
    const resolved = resolveSingleSlideLayout(candidate, chooseTemplate(candidate, designProfile), typography, designProfile);
    if (!resolved.mergeSucceeded) {
      continue;
    }

    repaired[index].blockIds = candidate.map((block) => block.id);
    repaired[index].titleBlockId = currentBlocks.find((block) => block.blockKind === "title")?.id;
    repaired[index].templateId = undefined;
    repaired[index].reason = [repaired[index].reason, "Kept biology stage title with the following body line on the same slide."]
      .filter(Boolean)
      .join(" ");

    repaired[index + 1].blockIds = nextBlocks.slice(absorbedNextCount).map((block) => block.id);
    repaired[index + 1].titleBlockId = nextBlocks.slice(absorbedNextCount).find((block) => block.blockKind === "title")?.id;
  }

  return repaired.filter((slide) => slide.blockIds.length > 0);
}

function repairMathTinyOperationalSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  return plannedSlides;
}

function splitMathMixedStageSlides(plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult) {
  return plannedSlides;
}

function repairMathTrailingFormulaFragments(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  return plannedSlides;
}

function repairMathClassroomRhythmSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  return plannedSlides;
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
  designProfile: DesignProfile,
  profile: PaginationProfile = "default"
) {
  const repaired = plannedSlides.map((slide) => ({
    ...slide,
    blockIds: [...slide.blockIds],
    teacherNoteIds: [...slide.teacherNoteIds]
  }));

  for (let index = 0; index < repaired.length - 1; index += 1) {
    const currentBlocks = blocksByIds(parseResult, repaired[index].blockIds);
    const nextBlocks = blocksByIds(parseResult, repaired[index + 1].blockIds);
    const isMathStageShell = currentBlocks.length === 1 && currentBlocks[0]?.visibility === "student" && isMathTeachingStageTitle(currentBlocks[0]);
    const isChemistryLooseShell = isChemistryLikeProfile(profile) && isChemistryLooseTitleShellGroup(currentBlocks);
    if ((!isSparseTitleShellGroup(currentBlocks, typography, designProfile) && !isMathStageShell && !isChemistryLooseShell) || nextBlocks.length === 0) {
      continue;
    }

    const bodyRunEnd = findLeadingBodyRunEnd(nextBlocks);
    const titleBodyBundleEnd = isMathStageShell ? findLeadingTitleBodyBundleEnd(nextBlocks) : -1;
    if (bodyRunEnd < 0 && titleBodyBundleEnd < 0) {
      continue;
    }

    const absorbEnd = bodyRunEnd >= 0 ? bodyRunEnd : titleBodyBundleEnd;
    const candidateBundle = [...currentBlocks, ...nextBlocks.slice(0, absorbEnd + 1)];
    const resolved = currentBlocks.some((block) => isMathTeachingStageTitle(block))
      ? resolveBestMathSlideLayout(candidateBundle, typography, designProfile)
      : isChemistryLikeProfile(profile)
        ? resolveBestChemistrySlideLayout(candidateBundle, typography, designProfile, chooseTemplateForProfile(candidateBundle, designProfile, "chemistry"))
        : resolveSingleSlideLayout(candidateBundle, chooseTemplate(candidateBundle, designProfile), typography, designProfile);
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

    repaired[index + 1].blockIds = nextBlocks.slice(absorbEnd + 1).map((block) => block.id);
    repaired[index + 1].titleBlockId = nextBlocks.slice(absorbEnd + 1).find((block) => block.blockKind === "title")?.id;
  }

  return repaired.filter((slide) => slide.blockIds.length > 0);
}

function repairChinesePlannedSlides(
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  return repairProfilePlannedSlides(createLayoutProfileContext(), plannedSlides, parseResult, typography, designProfile);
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
  outlineProfile?: DocumentOutlineProfile;
}) {
  const profile = params.profile ?? "default";
  const isHumanitiesProfile = params.profile === "humanities";
  const isChemistryProfile = isChemistryLikeProfile(profile);
  const isMathProfile = profile === "math";
  const shouldLimitPreProfileGlobalFinalize =
    profile === "chinese" || profile === "physics" || profile === "humanities" || isMathProfile;
  const repairChemistryFinalSlides = (slides: AiPlannedSlide[]) =>
    isChemistryProfile
      ? repairChemistryTeachingStageShellSlides(
          mergeTitleOnlyPlannedSlides(slides, params.parseResult, params.typography, params.designProfile, profile),
          params.parseResult,
          params.typography,
          params.designProfile,
          profile
        )
      : slides;
  if (params.preserveAiBoundaries) {
    let preserved = normalizePlannedSlides({ slides: params.plannedSlides, warnings: [] }, params.parseResult);
    if (profile === "math") {
      preserved = profileInjectMathDocumentCoverSlide(createMathLayoutContext(), preserved, params.parseResult, params.outlineProfile);
      preserved = profileRepairMathFrontMatterSlides(createMathLayoutContext(), preserved, params.parseResult);
    }
    if (isEnglishPaginationProfile(profile)) {
      preserved = mergeEnglishTitleShellPlannedSlides(preserved, params.parseResult);
    }
    if (!shouldLimitPreProfileGlobalFinalize) {
      preserved = repairSparseTitleShellSlides(preserved, params.parseResult, params.typography, params.designProfile, profile);
      preserved = repairTrailingOrphanPromptTitleSlides(preserved, params.parseResult, params.typography, params.designProfile);
      preserved = repairLeadingOrphanPromptTitleSlides(preserved, params.parseResult, params.typography, params.designProfile);
    }
    if (profile === "math") {
      preserved = profileRepairMathClassroomRhythmSlides(createMathLayoutContext(), preserved, params.parseResult, params.typography, params.designProfile);
      preserved = repairSparseTitleShellSlides(preserved, params.parseResult, params.typography, params.designProfile, profile);
    }
    if (profile === "chinese") {
      preserved = repairChinesePlannedSlides(preserved, params.parseResult, params.typography, params.designProfile);
    }
    if (profile === "biology") {
      preserved = repairBiologyTeachingStageSlides(preserved, params.parseResult, params.typography, params.designProfile);
    }
    if (profile === "physics") {
      preserved = repairPhysicsClassroomRhythmSlides(preserved, params.parseResult, params.typography, params.designProfile);
    }
    if (profile === "humanities") {
      preserved = profileRepairHumanitiesPlannedSlides(createHumanitiesLayoutContext(), preserved, params.parseResult, params.typography, params.designProfile);
      return preserved;
    }
    return repairChemistryFinalSlides(preserved);
  }

  let finalized = isEnglishPaginationProfile(profile)
    ? mergeEnglishTitleShellPlannedSlides(params.plannedSlides, params.parseResult)
    : params.plannedSlides;
  if (profile === "math") {
    finalized = profileInjectMathDocumentCoverSlide(createMathLayoutContext(), finalized, params.parseResult, params.outlineProfile);
    finalized = profileRepairMathFrontMatterSlides(createMathLayoutContext(), finalized, params.parseResult);
  }
  if (!shouldLimitPreProfileGlobalFinalize) {
    finalized = mergeTitleOnlyPlannedSlides(finalized, params.parseResult, params.typography, params.designProfile, profile);
  }
  if (isHumanitiesProfile) {
    finalized = profileRepairHumanitiesPlannedSlides(createHumanitiesLayoutContext(), finalized, params.parseResult, params.typography, params.designProfile);
    return finalized;
  }
  if (!shouldLimitPreProfileGlobalFinalize) {
    finalized = repairSparseTitleShellSlides(finalized, params.parseResult, params.typography, params.designProfile, profile);
    finalized = repairTrailingOrphanPromptTitleSlides(finalized, params.parseResult, params.typography, params.designProfile);
    finalized = repairLeadingOrphanPromptTitleSlides(finalized, params.parseResult, params.typography, params.designProfile);
    finalized = rebalanceSparsePlannedSlides(finalized, params.parseResult, params.typography, params.designProfile);
    finalized = mergeAdjacentPlannedSlidesByCapacity(finalized, params.parseResult, params.typography, params.designProfile, profile);
    finalized = repairTrailingOrphanPromptTitleSlides(finalized, params.parseResult, params.typography, params.designProfile);
    finalized = repairLeadingOrphanPromptTitleSlides(finalized, params.parseResult, params.typography, params.designProfile);
    finalized = repairSparseTitleShellSlides(finalized, params.parseResult, params.typography, params.designProfile, profile);
    finalized = rebalanceSparsePlannedSlides(
      finalized,
      params.parseResult,
      params.typography,
      params.designProfile
    );
  }
  if (profile === "math") {
    finalized = profileRepairMathClassroomRhythmSlides(createMathLayoutContext(), finalized, params.parseResult, params.typography, params.designProfile);
    finalized = repairSparseTitleShellSlides(finalized, params.parseResult, params.typography, params.designProfile, profile);
  }
  if (profile === "chinese") {
    finalized = repairChinesePlannedSlides(finalized, params.parseResult, params.typography, params.designProfile);
  }
  if (profile === "biology") {
    finalized = repairBiologyTeachingStageSlides(finalized, params.parseResult, params.typography, params.designProfile);
  }
  if (profile === "physics") {
    finalized = repairPhysicsClassroomRhythmSlides(finalized, params.parseResult, params.typography, params.designProfile);
  }
  if (profile === "humanities") {
    finalized = profileRepairHumanitiesPlannedSlides(createHumanitiesLayoutContext(), finalized, params.parseResult, params.typography, params.designProfile);
  }
  if (shouldLimitPreProfileGlobalFinalize && !isChemistryLikeProfile(profile) && !isMathProfile) {
    finalized = mergeTitleOnlyPlannedSlides(finalized, params.parseResult, params.typography, params.designProfile, profile);
  }
  if (isChemistryLikeProfile(profile)) {
    finalized = mergeTitleOnlyPlannedSlides(finalized, params.parseResult, params.typography, params.designProfile, profile);
    finalized = repairChemistryTeachingStageShellSlides(finalized, params.parseResult, params.typography, params.designProfile, profile);
    finalized = repairSparseTitleShellSlides(finalized, params.parseResult, params.typography, params.designProfile, profile);
  }
  return finalized;
}

function rebuildEnglishSlideFromBlocks(params: {
  sourceSlide: LayoutSlide;
  blocks: SourceBlock[];
  order: number;
  reason: string;
}) {
  const orderedBlocks = [...params.blocks].sort((left, right) => left.order - right.order);
  const hasLongSentenceAnalysis =
    orderedBlocks.some((block) => /^(?:翻译|译文|句意|中文意思|参考译文)\s*[:：]?/.test(String(block.rawText ?? "").trim())) &&
    orderedBlocks.some((block) => /^(?:句子成分与结构|句子结构分析|第[一二三四五六七八九十\d]+句)\s*[:：]?/.test(String(block.rawText ?? "").trim())) &&
    orderedBlocks.some((block) => block.blockKind !== "title" && /[A-Za-z]/.test(String(block.rawText ?? "")) && String(block.rawText ?? "").trim().length >= 180);
  if (hasLongSentenceAnalysis && orderedBlocks.length >= 5) {
    return null;
  }

  const typography = {
    bodyFontPt: params.sourceSlide.bodyFontPt,
    titleFontPt: Math.max(params.sourceSlide.bodyFontPt + 7, 25),
    tableFontPt: Math.max(params.sourceSlide.bodyFontPt - 3, 15),
    captionFontPt: 12
  };
  const resolved = resolveBestEnglishSlideLayout(params.blocks, typography, params.sourceSlide.designProfile);
  if (!resolved.mergeSucceeded || placementsBottom(resolved.placements) > PAGE_FIT_TARGET_BOTTOM + 0.001) {
    return null;
  }
  const placements = sanitizePlacements(orderPlacementsBySource(resolved.placements, params.blocks));
  const sourcePages = Array.from(new Set(params.blocks.map((block) => block.sourcePage)));
  return {
    ...params.sourceSlide,
    order: params.order,
    sourcePage: sourcePages[0] ?? params.sourceSlide.sourcePage,
    title: params.blocks.find((block) => block.blockKind === "title")?.rawText ?? params.sourceSlide.title,
    templateId: resolved.templateId,
    placements,
    sourceSequence: sourceSequence(params.blocks),
    placementSequence: placements.map((placement) => placement.blockId),
    mergeSucceeded: true,
    splitReason: undefined,
    semanticRoles: Array.from(new Set(params.blocks.map((block) => block.semanticRole))),
    warnings: [...params.sourceSlide.warnings, params.reason]
  } satisfies LayoutSlide;
}

function isEnglishSparseSlide(slide: LayoutSlide) {
  return slide.placements.length > 0 && placementsBottom(slide.placements) <= 0.58;
}

function isEnglishVerySparseSlide(slide: LayoutSlide) {
  return slide.placements.length > 0 && placementsBottom(slide.placements) <= 0.5;
}

function isEnglishTitleShellGroup(blocks: SourceBlock[]) {
  if (!blocks.length || blocks.length > 3) {
    return false;
  }
  return blocks.every((block) => {
    if (!block || block.visibility !== "student" || block.editableLevel !== "text" || block.blockKind !== "title") {
      return false;
    }
    if (block.semanticRole === "stageTitle" || isEnglishSkillStageTitle(block)) {
      return false;
    }
    if (!["promptTitle", "topicTitle", "taskTitle", "summaryTitle", "bodyText"].includes(block.semanticRole)) {
      return false;
    }
    const text = String(block.rawText ?? "").replace(/\s+/g, " ").trim();
    return text.length > 0 && text.length <= 90;
  });
}

function isEnglishTitleShellSlide(slide: LayoutSlide, blocks: SourceBlock[]) {
  return slide.placements.length > 0 && slide.placements.length <= 3 && isEnglishTitleShellGroup(blocks);
}

function isEnglishContentRichSlide(slide: LayoutSlide, blocks: SourceBlock[]) {
  if (!slide.placements.length || !blocks.length) {
    return false;
  }
  const textCount = textCharCount(blocks);
  const hasBodyContent = blocks.some((block) => {
    if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
      return false;
    }
    if (block.blockKind === "paragraph") {
      return true;
    }
    return isEnglishExerciseLikeBlock(block) || isEnglishVocabularyInlineCue(block) || isEnglishLanguagePointBlock(block) || isEnglishSectionOrTopicTitle(block);
  });
  return hasBodyContent && (textCount >= 120 || slide.placements.length >= 4);
}

function isEnglishLongSentenceAnalysisGroup(blocks: SourceBlock[]) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  if (orderedBlocks.length < 5) {
    return false;
  }
  const hasLongEnglishBody = orderedBlocks.some(
    (block) => block.blockKind !== "title" && /[A-Za-z]/.test(String(block.rawText ?? "")) && String(block.rawText ?? "").trim().length >= 180
  );
  const hasTranslation = orderedBlocks.some((block) => /^(?:翻译|译文|句意|中文意思|参考译文)\s*[:：]?/.test(String(block.rawText ?? "").trim()));
  const hasSentenceAnalysisHeading = orderedBlocks.some((block) =>
    /^(?:句子成分与结构|句子结构分析|第[一二三四五六七八九十\d]+句)\s*[:：]?/.test(String(block.rawText ?? "").trim())
  );
  return hasLongEnglishBody && hasTranslation && hasSentenceAnalysisHeading;
}

function isEnglishShortStructuralHeadingBlock(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text" || block.blockKind !== "title") {
    return false;
  }
  const text = String(block.rawText ?? "").replace(/\s+/g, "").trim();
  if (!text || text.length > 24) {
    return false;
  }
  if (isEnglishTrueTeachingStageText(text)) {
    return false;
  }
  return isEnglishMajorSectionHeadingText(text) || /^[\u4e00-\u9fff]{1,3}[.\uff0e\u3001][\u4e00-\u9fffA-Za-z\s-]{2,18}$/.test(text);
}

function isEnglishShortStructuralHeadingSlide(slide: LayoutSlide, blocks: SourceBlock[]) {
  return slide.placements.length > 0 && slide.placements.length <= 3 && blocks.length > 0 && blocks.every(isEnglishShortStructuralHeadingBlock);
}

function isEnglishHeadingOnlySlide(slide: LayoutSlide, blocks: SourceBlock[]) {
  return slide.placements.length > 0 && blocks.length > 0 && blocks.every((block) => block.blockKind === "title");
}

function isEnglishStrongBoundaryBlock(block?: SourceBlock) {
  if (!block) {
    return false;
  }
  return (
    isStrongBoundary(block) ||
    block.semanticRole === "stageTitle" ||
    Boolean(block.topicStart) ||
    (block.blockKind === "title" && (block.headingLevel ?? 0) <= 2 && !isEnglishVocabularyInlineCue(block) && !isEnglishExerciseLikeBlock(block))
  );
}

function englishSlideBottomFill(slide: LayoutSlide) {
  return placementsBottom(slide.placements);
}

function isEnglishTailFragmentSlide(slide: LayoutSlide, currentBlocks: SourceBlock[], previousBlocks: SourceBlock[], parseResult: DocumentParseResult) {
  if (!slide.placements.length || currentBlocks.length === 0 || previousBlocks.length === 0) {
    return false;
  }
  if (!groupsAreConsecutive(previousBlocks, currentBlocks, parseResult)) {
    return false;
  }
  if (currentBlocks.some(isEnglishStrongBoundaryBlock)) {
    return false;
  }
  const bodyBlocks = currentBlocks.filter((block) => block.blockKind !== "title");
  if (bodyBlocks.length === 0 || bodyBlocks.length > 3) {
    return false;
  }
  return textCharCount(currentBlocks) <= Math.max(160, Math.floor(textCharCount(previousBlocks) * 0.55));
}

function mergeEnglishTitleShellLayoutSlides(left: LayoutSlide, right: LayoutSlide, leftBlocks: SourceBlock[], rightBlocks: SourceBlock[]) {
  const blocks = [...leftBlocks, ...rightBlocks].sort((a, b) => a.order - b.order);
  const resolved = resolveBestEnglishSlideLayout(blocks, {
    bodyFontPt: left.bodyFontPt,
    titleFontPt: Math.max(left.bodyFontPt + 7, 25),
    tableFontPt: Math.max(left.bodyFontPt - 3, 15),
    captionFontPt: 12
  }, left.designProfile);
  if (!resolved.mergeSucceeded) {
    return null;
  }
  const placements = sanitizePlacements(orderPlacementsBySource(resolved.placements, blocks));
  return {
    ...left,
    title: blocks.find((block) => block.blockKind === "title")?.rawText ?? left.title,
    templateId: resolved.templateId,
    placements,
    sourceSequence: sourceSequence(blocks),
    placementSequence: placements.map((placement) => placement.blockId),
    teacherNoteIds: Array.from(new Set([...left.teacherNoteIds, ...right.teacherNoteIds])),
    semanticRoles: Array.from(new Set(blocks.map((block) => block.semanticRole))),
    mergeSucceeded: true,
    warnings: [...left.warnings, ...right.warnings, "Final repair: merged adjacent English title shell slides."]
  } satisfies LayoutSlide;
}

function tryAbsorbEnglishShellPrefix(
  leftSlide: LayoutSlide,
  rightSlide: LayoutSlide,
  leftBlocks: SourceBlock[],
  rightBlocks: SourceBlock[]
) {
  const leftShell =
    isEnglishTitleShellSlide(leftSlide, leftBlocks) ||
    isEnglishShortStructuralHeadingSlide(leftSlide, leftBlocks) ||
    isEnglishHeadingOnlySlide(leftSlide, leftBlocks);
  if (!leftShell || rightBlocks.length <= 1) {
    return null;
  }

  const minTargetBottom = isEnglishHeadingOnlySlide(leftSlide, leftBlocks) || isEnglishVerySparseSlide(leftSlide) ? 0.7 : 0.68;
  const maxTargetBottom = 0.8;
  const maxPrefixLength = Math.min(4, rightBlocks.length - 1);
  let best:
    | {
        mergedLeft: LayoutSlide;
        mergedRight: LayoutSlide;
        prefixLength: number;
        score: number;
      }
    | null = null;

  for (let prefixLength = 1; prefixLength <= maxPrefixLength; prefixLength += 1) {
    const prefixBlocks = rightBlocks.slice(0, prefixLength);
    const suffixBlocks = rightBlocks.slice(prefixLength);
    if (!suffixBlocks.length) {
      continue;
    }
    if (suffixBlocks[0] && isEnglishStrongBoundaryBlock(suffixBlocks[0])) {
      continue;
    }
    const prefixHasBody = prefixBlocks.some((block) => block.blockKind !== "title");
    const prefixIsPureHeadingShell = prefixBlocks.every((block) => block.blockKind === "title");
    const headingOnlyLeftNeedsBody = isEnglishHeadingOnlySlide(leftSlide, leftBlocks);
    if (!headingOnlyLeftNeedsBody && !prefixHasBody) {
      continue;
    }
    if (headingOnlyLeftNeedsBody && prefixHasBody && prefixLength > 4) {
      continue;
    }

    const mergedLeft = rebuildEnglishSlideFromBlocks({
      sourceSlide: leftSlide,
      blocks: [...leftBlocks, ...prefixBlocks],
      order: leftSlide.order,
      reason: "Final repair: absorbed the leading English title-shell prefix into the previous slide."
    });
    if (!mergedLeft) {
      continue;
    }

    const mergedRight = rebuildEnglishSlideFromBlocks({
      sourceSlide: rightSlide,
      blocks: suffixBlocks,
      order: rightSlide.order,
      reason: "Final repair: retained the remaining English content after prefix absorption."
    });
    if (!mergedRight) {
      continue;
    }

    const leftBottom = englishSlideBottomFill(mergedLeft);
    if (leftBottom < minTargetBottom) {
      continue;
    }
    if (leftBottom > maxTargetBottom + 0.03) {
      continue;
    }

    const leftTextCount = textCharCount(leftBlocks) + textCharCount(prefixBlocks);
    const rightTextCount = textCharCount(suffixBlocks);
    const firstSuffixIsBody = suffixBlocks[0]?.blockKind !== "title";
    const bodyBonus = prefixHasBody ? 140 : 0;
    const fillBonus = Math.max(0, 100 - Math.round(Math.abs(0.75 - leftBottom) * 250));
    const score =
      Math.abs(leftTextCount - rightTextCount) +
      prefixLength * 8 -
      (firstSuffixIsBody ? 20 : 0) -
      bodyBonus -
      fillBonus;
    if (!best || score < best.score) {
      best = {
        mergedLeft,
        mergedRight,
        prefixLength,
        score
      };
    }
  }

  return best;
}

function shouldMergeEnglishSlides(left: SourceBlock[], right: SourceBlock[], parseResult: DocumentParseResult) {
  if (!left.length || !right.length || !groupsAreConsecutive(left, right, parseResult)) {
    return false;
  }
  if (!isTextOnlyGroup(left) || !isTextOnlyGroup(right)) {
    return false;
  }
  if (isEnglishLongSentenceAnalysisGroup([...left, ...right])) {
    return false;
  }
  const rightFirst = right[0];
  const leftSparse = textCharCount(left) <= 260;
  const rightSparse = textCharCount(right) <= 260;
  if (
    rightFirst &&
    isStrongBoundary(rightFirst) &&
    !isEnglishShortStructuralHeadingBlock(rightFirst) &&
    !isEnglishSkillStageTitle(rightFirst) &&
    !isEnglishVocabularyInlineCue(rightFirst) &&
    !isEnglishExerciseLikeBlock(rightFirst)
  ) {
    return false;
  }
  return (
    groupsShareSemanticContext(left, right) ||
    left.some(isEnglishSkillStageTitle) ||
    right.some(isEnglishSkillStageTitle) ||
    left.some(isEnglishShortStructuralHeadingBlock) ||
    right.some(isEnglishShortStructuralHeadingBlock) ||
    left.some(isEnglishExerciseLikeBlock) ||
    right.some(isEnglishExerciseLikeBlock) ||
    left.some(isEnglishLanguagePointBlock) ||
    right.some(isEnglishLanguagePointBlock) ||
    (leftSparse && rightSparse && !right.some((block) => block.semanticRole === "stageTitle" && isEnglishTrueTeachingStageText(block.rawText))) ||
    textCharCount([...left, ...right]) <= 520
  );
}

function orderPlacementsBySource(placements: Placement[], blocks: SourceBlock[]) {
  const orderMap = new Map(blocks.map((block) => [block.id, block.order]));
  return [...placements].sort((left, right) => (orderMap.get(left.blockId) ?? 0) - (orderMap.get(right.blockId) ?? 0));
}

function applyChinesePlacementSafety(placements: Placement[], blocks: SourceBlock[]) {
  return applyProfilePlacementSafety(createLayoutProfileContext(), placements, blocks);
}

function applyHumanitiesPlacementSafety(placements: Placement[], blocks: SourceBlock[]) {
  if (placements.length < 2) {
    return placements;
  }

  const orderedPlacements = orderPlacementsBySource(sanitizePlacements(placements), blocks).map((placement) => ({
    ...placement,
    frame: { ...placement.frame }
  }));
  const blockMap = new Map(blocks.map((block) => [block.id, block]));
  const imageOnlyPlacements = orderedPlacements.filter((placement) => {
    const block = blockMap.get(placement.blockId);
    return Boolean(block && (block.blockKind === "image" || block.editableLevel === "bitmap"));
  });
  const hasTextContent = orderedPlacements.some((placement) => {
    const block = blockMap.get(placement.blockId);
    return Boolean(block && block.editableLevel === "text");
  });
  const hasMixedContent = hasTextContent && imageOnlyPlacements.length > 0;

  if (imageOnlyPlacements.length > 0 && !hasMixedContent) {
    const topBand = 0.18;
    const bottomBand = 0.92;
    const availableHeight = bottomBand - topBand;
    const single = imageOnlyPlacements[0];
    const frame = { ...single.frame };
    const centeredHeight = Math.min(frame.h, availableHeight);
    const targetW = Math.max(frame.w, 0.78);
    const targetX = Math.max(0.07, Math.min(0.92 - targetW, 0.5 - targetW / 2));
    const targetY = topBand + Math.max(0, (availableHeight - centeredHeight) / 2);
    return sanitizePlacements([
      {
        ...single,
        frame: {
          x: targetX,
          y: targetY,
          w: Math.min(0.86, targetW),
          h: centeredHeight
        }
      }
    ]);
  }

  const firstContentY = 0.145;
  const compactTitleHeight = 0.085;
  const minGapAfterTitle = 0.04;
  const minGapAfterBody = 0.035;

  let cursorY = Math.max(firstContentY, orderedPlacements[0].frame.y);
  for (const placement of orderedPlacements) {
    const block = blockMap.get(placement.blockId);
    if (!block || block.editableLevel !== "text") {
      cursorY = Math.max(cursorY, placement.frame.y + placement.frame.h + minGapAfterBody);
      continue;
    }

    const isTitle = block.blockKind === "title";
    const nextY = Math.max(placement.frame.y, cursorY);
    placement.frame.y = nextY;
    if (isTitle) {
      placement.frame.h = Math.min(placement.frame.h, compactTitleHeight);
    }
    cursorY = placement.frame.y + placement.frame.h + (isTitle ? minGapAfterTitle : minGapAfterBody);
  }

  return sanitizePlacements(orderedPlacements);
}

function deterministicGroupedSlides(parseResult: DocumentParseResult, typography: TypographyProfile, designProfile: DesignProfile, profile: PaginationProfile = "default"): AiPagePlan {
  const slides = parseResult.pages.flatMap((page) => {
    const pageBlocks = blocksForPage(parseResult, page.pageNumber);
    const notes = teacherNoteBlocks(pageBlocks).map((block) => block.id);
    return splitBlocksPreservingOrder(studentBlocks(pageBlocks), typography, designProfile, profile).map((group) => ({
      slideId: "",
      titleBlockId: group.find((block) => block.blockKind === "title")?.id,
      blockIds: group.map((block) => block.id),
      teacherNoteIds: notes.filter((id) => {
        const note = pageBlocks.find((block) => block.id === id);
        const noteSection = note?.parentSectionId ?? note?.sectionTitle;
        const groupSectionIds = new Set(
          group.flatMap((block) =>
            [block.id, block.clusterId, block.parentHeadingId, block.parentSectionId, block.sectionTitle].filter(Boolean)
          )
        );
        return !noteSection || groupSectionIds.has(noteSection);
      }),
      reason: "Semantic fallback keeps sections together and splits only after compact single-slide layout fails."
    }));
  });
  let repairedSlides = isEnglishPaginationProfile(profile) ? mergeEnglishTitleShellPlannedSlides(slides, parseResult) : slides;
  if (profile === "math") {
    repairedSlides = profileRepairMathClassroomRhythmSlides(createMathLayoutContext(), repairedSlides, parseResult, typography, designProfile);
    repairedSlides = repairSparseTitleShellSlides(repairedSlides, parseResult, typography, designProfile, profile);
  }
  return {
    slides: repairedSlides,
    warnings: ["Used semantic deterministic grouping."]
  };
}

function expandChunkSlidesToBlockSlides(
  pagePlan: AiPagePlan,
  parseResult: DocumentParseResult,
  profile: PaginationProfile = "default",
  outlineProfile?: DocumentOutlineProfile
): AiPagePlan {
  const plannerProfile = semanticChunkProfile(profile);
  const chunks = buildSemanticChunks(parseResult, plannerProfile, outlineProfile);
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

function relatedTeacherNotesForGroup(
  parseResult: DocumentParseResult,
  plannedSlide: AiPlannedSlide,
  group: SourceBlock[],
  profile: PaginationProfile = "default"
) {
  const isHumanitiesProfile = profile === "humanities";
  const explicit = plannedSlide.teacherNoteIds.filter((id) => parseResult.blocks.some((block) => block.id === id && block.visibility === "teacherNote"));
  const containsStageOrSectionScopedContent = group.some(
    (block) => {
      if (block.semanticRole === "stageTitle") {
        return true;
      }
      if (block.blockKind === "title" && block.semanticRole === "moduleTitle" && !block.parentHeadingId && !block.parentSectionId) {
        return false;
      }
      return Boolean(block.parentHeadingId || block.parentSectionId || block.clusterId);
    }
  );
  if (!containsStageOrSectionScopedContent) {
    return isHumanitiesProfile ? [] : explicit;
  }
  const keysForBlock = (block: SourceBlock) => {
    const keys = [block.id, block.clusterId, block.sectionTitle].filter(Boolean) as string[];
    if (!(isHumanitiesProfile && block.semanticRole === "stageTitle")) {
      if (block.parentHeadingId) {
        keys.push(block.parentHeadingId);
      }
      if (block.parentSectionId) {
        keys.push(block.parentSectionId);
      }
    }
    return keys;
  };
  const groupKeys = new Set(
    group.flatMap((block) => keysForBlock(block))
  );
  const inferred = parseResult.blocks
    .filter((block) => block.visibility === "teacherNote")
    .filter((block) => {
      const noteKeys = [block.clusterId, block.parentHeadingId, block.parentSectionId, block.sectionTitle].filter(Boolean) as string[];
      return noteKeys.length > 0 && noteKeys.some((key) => groupKeys.has(key));
    })
    .map((block) => block.id);
  if (!isHumanitiesProfile) {
    return Array.from(new Set([...explicit, ...inferred]));
  }
  const explicitMatching = explicit.filter((id) => {
    const note = parseResult.blocks.find((block) => block.id === id && block.visibility === "teacherNote");
    if (!note) {
      return false;
    }
    const noteKeys = [note.clusterId, note.parentHeadingId, note.parentSectionId, note.sectionTitle].filter(Boolean) as string[];
    return noteKeys.some((key) => groupKeys.has(key));
  });
  return Array.from(new Set([...explicitMatching, ...inferred]));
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
  flushLogs?: () => Promise<void>;
}) {
  const englishProfile = isEnglishProfileSubject(params.request.subject);
  const usesEnglishAiFirstPipeline = false;
  const humanitiesProfile = isHumanitiesProfileSubject(params.request.subject);
  const normalizedSourceParseResult = humanitiesProfile
    ? normalizeProfileHumanitiesPlanningParseResult(params.parseResult)
    : params.parseResult;
  const outlineResult = englishProfile || humanitiesProfile
    ? {
        profile: buildDocumentOutlineProfile(normalizedSourceParseResult),
        usedModel: false,
        fallbackReason: englishProfile ? "english_deterministic_outline" : "humanities_deterministic_outline"
      }
    : await buildDocumentOutlineProfileWithModel({
        layoutModel: params.request.layoutModel,
        providerCredentials: params.request.providerCredentials,
        logger: params.logger,
        parseResult: normalizedSourceParseResult
    });
  if (englishProfile) {
    params.logger.info("outline", "English chain uses deterministic outline profile to avoid slow outline model calls.", {
      layoutModel: params.request.layoutModel
    });
    await params.flushLogs?.();
  }
  if (humanitiesProfile) {
    params.logger.info("outline", "Humanities chain uses deterministic outline profile to keep teaching-stage structure stable.", {
      layoutModel: params.request.layoutModel
    });
    await params.flushLogs?.();
  }
  const outlineProfile = outlineResult.profile;
  const outlinedParseResult = applyDocumentOutlineProfile(normalizedSourceParseResult, outlineProfile);
  const paginationProfile: PaginationProfile = resolvePaginationProfile(params.request);
  const parseResult = paginationProfile === "math" ? applyMathStageSemanticOverrides(outlinedParseResult) : outlinedParseResult;
  const slides: LayoutSlide[] = [];
  const typography = buildTypographyProfile(params.request);
  const mergeStats = createMergeStats();
  let overflowHandled = false;
  let fallbackUsed = false;
  let paginationSource: LayoutPlan["paginationSource"] = "deterministic";
  let aiPaginationAccepted = false;
  let aiPaginationFallbackReason: string | undefined;
  let order = 1;
  const isPhysicsPaginationProfile = paginationProfile === "physics";
  const plannerProfile = semanticChunkProfile(paginationProfile);
  const usesEnglishProfile = isEnglishPaginationProfile(paginationProfile);

  params.logger.info("layout-profile", "Resolved layout profile.", {
    subject: params.request.subject,
    englishLessonType: params.request.englishLessonType,
    paginationProfile,
    semanticChunkProfile: plannerProfile
  });
  await params.flushLogs?.();

  params.logger.info("page-planner", "Starting semantic page planning.", {
    blockCount: parseResult.blocks.length,
    layoutModel: params.request.layoutModel,
    outlineSource: outlineResult.usedModel ? "ai" : "deterministic",
    outlineFallbackReason: outlineResult.fallbackReason
  });
  await params.flushLogs?.();

  const aiPlanResult = await planSlidesWithModel({
    layoutModel: params.request.layoutModel,
    providerCredentials: params.request.providerCredentials,
    logger: params.logger,
    parseResult,
    subject: params.request.subject,
    englishLessonType: params.request.englishLessonType,
    outlineProfile
  });
  const expandedAiPagePlan = expandChunkSlidesToBlockSlides(aiPlanResult.pagePlan, parseResult, plannerProfile, outlineProfile);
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
    await params.flushLogs?.();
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
    await params.flushLogs?.();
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
    await params.flushLogs?.();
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
    profile: paginationProfile,
    outlineProfile
  });
  if (usesEnglishProfile) {
    params.logger.info("layout-profile", "English profile finalized planned slides.", {
      plannedSlideCount: plannedSlides.length,
      paginationProfile,
      aiPaginationAccepted: aiPlanResult.usedModel && !fallbackUsed
    });
    await params.flushLogs?.();
  }
  if (paginationProfile === "physics") {
    params.logger.info("layout-profile", "Physics profile finalized planned slides.", {
      plannedSlideCount: plannedSlides.length,
      paginationProfile,
      aiPaginationAccepted: aiPlanResult.usedModel && !fallbackUsed
    });
    await params.flushLogs?.();
  }
  for (const plannedSlide of plannedSlides) {
    const group = blocksByIds(parseResult, plannedSlide.blockIds);
    if (group.length === 0) {
      continue;
    }
    const plannedCandidates = candidateTemplatesForProfile(group, params.request.designProfile, paginationProfile);
    const normalizedPlannedTemplate = normalizeTemplateId(plannedSlide.templateId);
    const plannedTemplate =
      normalizedPlannedTemplate && plannedCandidates.includes(normalizedPlannedTemplate)
        ? normalizeTemplateId(plannedSlide.templateId)
        : undefined;
    const englishAiLayoutOptions = undefined;
    const mergeFirstTemplate = chooseTemplateForProfile(
      group,
      params.request.designProfile,
      paginationProfile,
      plannedTemplate ?? candidateTemplatesForProfile(group, params.request.designProfile, paginationProfile)[0] ?? deterministicTemplate(group, params.request.designProfile)
    );
    const mergeFirstAttempt =
      paginationProfile === "physics"
        ? resolveBestPhysicsSlideLayout(group, typography, params.request.designProfile)
        : paginationProfile === "math"
          ? resolveBestMathSlideLayout(group, typography, params.request.designProfile)
          : isChemistryLikeProfile(paginationProfile)
            ? resolveBestChemistrySlideLayoutForGroup(group, typography, params.request.designProfile, mergeFirstTemplate)
          : isEnglishPaginationProfile(paginationProfile)
            ? resolveBestEnglishSlideLayout(group, typography, params.request.designProfile, mergeFirstTemplate, englishAiLayoutOptions)
          : resolveSingleSlideLayout(group, mergeFirstTemplate, typography, params.request.designProfile);
    const shouldPreserveAcceptedAiGroup = aiPlanResult.usedModel && !fallbackUsed && mergeFirstAttempt.mergeSucceeded;
    const rawCandidateGroupPages =
      shouldPreserveAcceptedAiGroup || (isPhysicsPaginationProfile && mergeFirstAttempt.mergeSucceeded)
        ? [group]
        : splitGroupForLayout(group, typography, params.request.designProfile, paginationProfile);
    const candidateGroupPages =
      isPhysicsPaginationProfile
        ? splitPhysicsOverflowGroups(compactPhysicsCandidateGroups(rawCandidateGroupPages, typography, params.request.designProfile), typography, params.request.designProfile)
        : rawCandidateGroupPages;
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
      const teacherNoteIds = relatedTeacherNotesForGroup(parseResult, plannedSlide, pageBlocks, paginationProfile);
      const sourcePages = Array.from(new Set(pageBlocks.map((block) => block.sourcePage)));
      const mathKind = paginationProfile === "math" ? mathSlideKind(pageBlocks, normalizeTemplateId(plannedSlide.templateId)) : undefined;
      const candidates =
        paginationProfile === "math"
          ? candidateTemplatesForProfile(pageBlocks, params.request.designProfile, paginationProfile)
          : candidateTemplates(pageBlocks, params.request.designProfile);
      const normalizedPagePlannedTemplate = normalizeTemplateId(plannedSlide.templateId);
      const pagePlannedTemplate =
        normalizedPagePlannedTemplate && candidates.includes(normalizedPagePlannedTemplate)
          ? normalizedPagePlannedTemplate
          : undefined;
      const modelTemplate = isEnglishPaginationProfile(paginationProfile)
        ? null
        : await chooseTemplateWithModel({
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

      const templateId = chooseTemplateForProfile(
        pageBlocks,
        params.request.designProfile,
        paginationProfile,
        mathKind === "cover"
          ? "sectionCover"
          : pagePlannedTemplate ?? modelTemplate ?? candidateTemplatesForProfile(pageBlocks, params.request.designProfile, paginationProfile)[0] ?? deterministicTemplate(pageBlocks, params.request.designProfile)
      );
      const resolved =
        paginationProfile === "physics"
          ? resolveBestPhysicsSlideLayout(pageBlocks, typography, params.request.designProfile)
          : paginationProfile === "math"
            ? mathKind === "cover"
              ? resolveSingleSlideLayout(pageBlocks, "sectionCover", typography, params.request.designProfile)
              : resolveBestMathSlideLayout(pageBlocks, typography, params.request.designProfile)
          : isChemistryLikeProfile(paginationProfile)
              ? resolveBestChemistrySlideLayoutForGroup(pageBlocks, typography, params.request.designProfile, templateId)
          : isEnglishPaginationProfile(paginationProfile)
            ? resolveBestEnglishSlideLayout(pageBlocks, typography, params.request.designProfile, templateId, englishAiLayoutOptions)
          : resolveSingleSlideLayout(pageBlocks, templateId, typography, params.request.designProfile);
      const safePlacements =
        paginationProfile === "chinese"
          ? applyChinesePlacementSafety(resolved.placements, pageBlocks)
          : paginationProfile === "humanities"
            ? applyHumanitiesPlacementSafety(resolved.placements, pageBlocks)
            : resolved.placements;
      const orderedPlacements = orderPlacementsBySource(safePlacements, pageBlocks);

      const orderedSourceSequence = sourceSequence(pageBlocks);
      const placementSequence = orderedPlacements.map((placement) => placement.blockId);
      const wasSplit = candidateGroupPages.length > 1;
      const effectiveSplitReason = wasSplit ? mergeFirstAttempt.splitReason : resolved.splitReason;
      const semanticRoles = Array.from(new Set(pageBlocks.map((block) => block.semanticRole)));
      const mathStageBadge = paginationProfile === "math" ? resolveMathStageBadge(pageBlocks) : undefined;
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
          ...(mathKind ? [`Math slide kind: ${mathKind}`] : []),
          ...(mathStageBadge ? [`Math teaching stage: ${mathStageBadge}`] : []),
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

  const finalSlides =
    paginationProfile === "physics"
      ? compactPhysicsShortLayoutSlides(slides, parseResult, typography, params.request.designProfile)
      : isChemistryLikeProfile(paginationProfile)
        ? compactChemistryLikeShortLayoutSlides(
            slides,
            parseResult,
            typography,
            params.request.designProfile,
            paginationProfile
          )
      : usesEnglishProfile
        ? profileRepairEnglishFinalSlides(
            {
              clamp,
              isTextOnlyGroup,
              attemptElasticPageFit,
              sanitizePlacements,
              placementsBottom,
              placementsTop,
              translatePlacementsY,
              chooseTemplateForProfile,
              resolveSingleSlideLayout,
              pageFitMinGap: PAGE_FIT_MIN_GAP,
              pageFitTargetBottom: PAGE_FIT_TARGET_BOTTOM,
              englishContentSafeTop: ENGLISH_CONTENT_SAFE_TOP,
              blocksByIds,
              groupsAreConsecutive,
              isStrongBoundary,
              isEnglishTitleShellGroup,
              isEnglishContentRichSlide,
              isEnglishShortStructuralHeadingBlock,
              isEnglishShortStructuralHeadingSlide,
              mergeEnglishTitleShellLayoutSlides,
              tryAbsorbEnglishShellPrefix,
              shouldMergeEnglishSlides,
              rebuildEnglishSlideFromBlocks
            },
            slides,
            parseResult
          )
      : slides;

  if (usesEnglishProfile) {
    params.logger.info("layout-profile", "English final slide repair completed.", {
      beforeRepairSlideCount: slides.length,
      afterRepairSlideCount: finalSlides.length,
      paginationProfile
    });
    await params.flushLogs?.();
  }

  const plan: LayoutPlan = {
    slides:
      paginationProfile === "biology"
        ? repairBiologyQuestionUnitIntegrityLayoutSlides(
            repairBiologyTeachingStageContinuationLayoutSlides(finalSlides, parseResult),
            parseResult,
            typography,
            params.request.designProfile
          )
        : finalSlides,
    subject: params.request.subject,
    ...(params.request.englishLessonType ? { englishLessonType: params.request.englishLessonType } : {}),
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
  normalizeHumanitiesPlanningParseResult: normalizeProfileHumanitiesPlanningParseResult,
  resolveSingleSlideLayout,
  splitGroupForLayout,
  compactChemistryLikeShortLayoutSlides,
  repairBiologyStageTitleOnlyLayoutSlides,
  repairBiologyTeachingStageContinuationLayoutSlides,
  repairBiologyQuestionUnitIntegrityLayoutSlides
};

