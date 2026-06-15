import { DocumentOutlineProfile } from "../../document/outline";
import { DesignProfile, DocumentParseResult, SourceBlock, TemplateId, AiPlannedSlide } from "../../types";
import { ResolvedSlideLayout, TypographyProfile } from "../core/types";
import { LayoutSubjectProfile } from "./types";

export const mathLayoutProfile: LayoutSubjectProfile = {
  id: "math",
  matches: (request) => request.subject === "math",
  resolve: () => "math"
};

function normalizeSemanticText(text: string) {
  return String(text ?? "").replace(/\s+/g, "").trim();
}

function normalizeMathHeadingLabel(text: string) {
  return normalizeSemanticText(text).replace(/^[【\[]+|[】\]]+$/g, "");
}

const MATH_STAGE_CUE_MAP = [
  { stage: "导", hints: ["导", "导学"] },
  { stage: "思", hints: ["思", "思考"] },
  { stage: "议", hints: ["议", "议学", "讨论"] },
  { stage: "展", hints: ["展", "展示"] },
  { stage: "评", hints: ["评", "评价", "点评"] },
  { stage: "检", hints: ["检", "检测", "自检"] },
  { stage: "用", hints: ["用", "应用", "运用"] }
] as const;

function normalizeMathStageHeadingText(text: string) {
  return normalizeSemanticText(text)
    .replace(/[“”"'‘’]/g, "")
    .replace(/[()（）]/g, "")
    .replace(/[【】\[\]]/g, "")
    .replace(/分钟/gi, "min");
}

function detectMathTeachingStageCue(text: string) {
  const normalized = normalizeMathStageHeadingText(text);
  if (!normalized || normalized.length > 28) {
    return undefined;
  }

  for (const entry of MATH_STAGE_CUE_MAP) {
    const hints = entry.hints.join("|");
    const directPattern = new RegExp(
      `^(?:[一二三四五六七八九十\\d]+[.．、]?)?(?:${hints})(?:环节|环节设计|教学环节|课堂环节|活动设计|活动|任务|学习任务|导学设计|学案设计|设计)?(?:\\d+min)?$`
    );
    if (directPattern.test(normalized)) {
      return entry.stage;
    }
  }

  return undefined;
}

export function isMathTeachingStageTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  void outlineProfile;
  if (!block || block.visibility !== "student") {
    return false;
  }
  const hasRealParentHeading = block.parentHeadingId && block.parentHeadingId !== block.id;
  const hasRealParentSection = block.parentSectionId && block.parentSectionId !== block.id;
  if (hasRealParentHeading || hasRealParentSection) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  if (detectMathTeachingStageCue(block.rawText)) {
    return true;
  }
  if (text.length > 20) {
    return false;
  }
  return /^(?:一[.．、]?)?["'“”]?导["'“”]?|^二[.．、]?["'“”]?思["'“”]?|^三[.．、]?["'“”]?议["'“”]?|^[四四四四].?[“"']?展["'“”]?|^五[.．、]?["'“”]?评["'“”]?|^六[.．、]?["'“”]?检["'“”]?|^七[.．、]?板书设计|^板书设计/.test(text);
}

export function isMathEvaluationStageTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  return Boolean(block && isMathTeachingStageTitle(block, outlineProfile) && /评|知识点|题型|总结|小结/.test(normalizeSemanticText(block.rawText)));
}

export function isMathBoardTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  return Boolean(block && isMathTeachingStageTitle(block, outlineProfile) && /板书设计|板书/.test(normalizeSemanticText(block.rawText)));
}

export function isMathFormulaLikeBlock(block?: SourceBlock) {
  if (!block) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return Boolean(block.formula || block.inlineSegments?.some((segment) => segment.kind === "formula") || /[=+−\-<>≈→⇌]|cos|sin|tan|向量|坐标|模长|数量积|夹角|垂直|[xyabAB][0-9]/i.test(text));
}

export function isMathFormulaHeading(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  void outlineProfile;
  if (!block) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /数量.*坐标表示|模长.*坐标表示|向量夹角.*坐标表示|垂直.*坐标表示|知识点|题型[一二三四五六七八九十\d]/.test(text);
}

export function isMathProblemLikeBlock(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  void outlineProfile;
  if (!block) {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^(已知|完成P?\d|A[.．、]|[A-D][.．、]|目的[:：]|形式[:：]|后\d?分钟[:：]|前\d?分钟[:：])/.test(text) || /[(（]\s*[A-D]\s*[)）]/.test(text);
}

export function isMathTinyOperationalNote(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  void outlineProfile;
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return text.length <= 24 && /红笔标记|有疑问|形式[:：]|目的[:：]|后\d?分钟[:：]|前\d?分钟[:：]|背记[:：]?/.test(text);
}

export function isMathFrontMatterTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  void outlineProfile;
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeMathHeadingLabel(block.rawText);
  return /^(课程标准|学习目标|重点难点|教学目标|核心素养|教材分析|学情分析|考情分析)$/.test(text);
}

export function isMathLessonTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  void outlineProfile;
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

export function isMathTrueSectionCoverTitle(block?: SourceBlock, outlineProfile?: DocumentOutlineProfile) {
  void outlineProfile;
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  if (block.semanticRole === "moduleTitle") {
    return false;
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
  if (!text || text.length > 28) {
    return false;
  }
  return /^(?:单元|章|节|课题|课题名称|课题内容|本节课|本课|教学设计|教学内容|数学)/
    .test(text) || /思维导图|板书设计|小结|总结/.test(text);
}

export function isMathSummaryTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /小结|思维导图|板书设计|总结/.test(text);
}

export function isMathFrontMatterGroup(blocks: SourceBlock[], outlineProfile?: DocumentOutlineProfile) {
  return blocks.some((block) => isMathFrontMatterTitle(block, outlineProfile));
}

export function isMathWorkedExampleGroup(blocks: SourceBlock[]) {
  const hasVisual = blocks.some((block) => block.editableLevel === "bitmap" || block.blockKind === "table" || block.blockKind === "image");
  const hasProblem = blocks.some((block) => isMathProblemLikeBlock(block));
  const hasFormula = blocks.some((block) => isMathFormulaLikeBlock(block));
  return (hasProblem && hasFormula) || (hasVisual && (hasProblem || hasFormula));
}

export function isMathKnowledgeGroup(blocks: SourceBlock[], outlineProfile?: DocumentOutlineProfile) {
  return blocks.some((block) => isMathFormulaHeading(block, outlineProfile)) && blocks.some((block) => isMathFormulaLikeBlock(block));
}

export function isMathCheckGroup(blocks: SourceBlock[], outlineProfile?: DocumentOutlineProfile) {
  return blocks.some((block) => isMathTeachingStageTitle(block, outlineProfile) && /检/.test(normalizeSemanticText(block.rawText)));
}

function isMathSectionCoverGroup(blocks: SourceBlock[]) {
  return blocks.length > 0 && blocks[0]?.blockKind === "title";
}

export function candidateMathTemplates(blocks: SourceBlock[], candidates: TemplateId[], designProfile: DesignProfile): TemplateId[] {
  void designProfile;
  const mathFiltered = candidates.filter((template) => template !== "objectiveCards" && template !== "sectionCover");
  if (blocks.length === 1 && isMathTrueSectionCoverTitle(blocks[0])) {
    return ["sectionCover", "titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  if (isMathFrontMatterGroup(blocks)) {
    return ["titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  if (isMathKnowledgeGroup(blocks)) {
    return ["titleThenBodyCompact", "stackedReadingOrderCompact", "summaryBoard"];
  }
  if (isMathWorkedExampleGroup(blocks)) {
    return ["twoColumnVisualFocus", "practiceBoard", "titleThenVisualCompact", "stackedReadingOrderCompact"];
  }
  if (isMathCheckGroup(blocks)) {
    return ["practiceBoard", "titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  if (blocks.some((block) => isMathTeachingStageTitle(block)) || blocks.some((block) => isMathSummaryTitle(block)) || blocks.some((block) => isMathLessonTitle(block))) {
    return ["titleThenBodyCompact", "stackedReadingOrderCompact"];
  }
  return mathFiltered.length > 0 ? mathFiltered : ["titleThenBodyCompact", "stackedReadingOrderCompact"];
}

export type MathLayoutContext = {
  blocksByIds: (parseResult: DocumentParseResult, blockIds: string[]) => SourceBlock[];
  clonePlannedSlide: (slide: AiPlannedSlide) => AiPlannedSlide;
  mergePlannedSlidePair: (left: AiPlannedSlide, right: AiPlannedSlide, parseResult: DocumentParseResult, reason: string) => AiPlannedSlide;
  rebuildPlannedSlidesFromGroups: (groups: SourceBlock[][], sourceWindow: AiPlannedSlide[], reason: string) => AiPlannedSlide[];
  studentBlocks: (blocks: SourceBlock[]) => SourceBlock[];
  blocksForPage: (parseResult: DocumentParseResult, pageNumber: number) => SourceBlock[];
  chooseTemplate: (blocks: SourceBlock[], designProfile: DesignProfile, suggested?: TemplateId | null) => TemplateId;
  resolveSingleSlideLayout: (
    blocks: SourceBlock[],
    templateId: TemplateId,
    typography: TypographyProfile,
    designProfile: DesignProfile
  ) => ResolvedSlideLayout;
};

export function mathGroupCanFit(context: {
  resolveSingleSlideLayout: (
    blocks: SourceBlock[],
    templateId: TemplateId,
    typography: TypographyProfile,
    designProfile: DesignProfile
  ) => ResolvedSlideLayout;
  chooseTemplate: (blocks: SourceBlock[], designProfile: DesignProfile, suggested?: TemplateId | null) => TemplateId;
}, blocks: SourceBlock[], typography: TypographyProfile, designProfile: DesignProfile) {
  return resolveBestMathSlideLayout(context, blocks, typography, designProfile).mergeSucceeded;
}

export function resolveBestMathSlideLayout(
  context: {
    resolveSingleSlideLayout: (
      blocks: SourceBlock[],
      templateId: TemplateId,
      typography: TypographyProfile,
      designProfile: DesignProfile
    ) => ResolvedSlideLayout;
    chooseTemplate: (blocks: SourceBlock[], designProfile: DesignProfile, suggested?: TemplateId | null) => TemplateId;
  },
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile
): ResolvedSlideLayout {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const templates = candidateMathTemplates(orderedBlocks, ["titleThenBodyCompact", "stackedReadingOrderCompact", "practiceBoard"], designProfile);
  for (const template of templates) {
    const resolved = context.resolveSingleSlideLayout(orderedBlocks, template, typography, designProfile);
    if (resolved.mergeSucceeded) {
      return resolved;
    }
  }
  return context.resolveSingleSlideLayout(orderedBlocks, context.chooseTemplate(orderedBlocks, designProfile), typography, designProfile);
}

export function repairMathTinyOperationalSlides(
  context: MathLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const slides = plannedSlides.map(context.clonePlannedSlide);
  for (let index = 0; index < slides.length; index += 1) {
    const blocks = context.blocksByIds(parseResult, slides[index].blockIds);
    if (!blocks.length || !blocks.every((block) => isMathTinyOperationalNote(block))) {
      continue;
    }

    const previous = index > 0 ? slides[index - 1] : undefined;
    const next = index + 1 < slides.length ? slides[index + 1] : undefined;
    const previousBlocks = previous ? context.blocksByIds(parseResult, previous.blockIds) : [];
    const nextBlocks = next ? context.blocksByIds(parseResult, next.blockIds) : [];
    const previousCandidate = previous ? [...previousBlocks, ...blocks] : [];
    const nextCandidate = next ? [...blocks, ...nextBlocks] : [];
    const canMergePrevious = previous && mathGroupCanFit({ resolveSingleSlideLayout: context.resolveSingleSlideLayout, chooseTemplate: context.chooseTemplate }, previousCandidate, typography, designProfile) && !nextBlocks.some((block) => isMathTeachingStageTitle(block));
    const canMergeNext = next && mathGroupCanFit({ resolveSingleSlideLayout: context.resolveSingleSlideLayout, chooseTemplate: context.chooseTemplate }, nextCandidate, typography, designProfile);

    if (canMergePrevious) {
      slides[index - 1] = context.mergePlannedSlidePair(previous, slides[index], parseResult, "Merged isolated math operational note into previous teaching slide.");
      slides.splice(index, 1);
      index = Math.max(-1, index - 2);
      continue;
    }
    if (canMergeNext) {
      slides[index] = context.mergePlannedSlidePair(slides[index], next, parseResult, "Merged isolated math operational note into next teaching slide.");
      slides.splice(index + 1, 1);
      index = Math.max(-1, index - 1);
    }
  }
  return slides;
}

export function injectMathDocumentCoverSlide(
  context: MathLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  outlineProfile?: DocumentOutlineProfile
) {
  if (plannedSlides.length === 0) {
    return plannedSlides;
  }
  const firstPageBlocks = context.studentBlocks(context.blocksForPage(parseResult, 1));
  const coverBlock = firstPageBlocks.find((block) => isMathTrueSectionCoverTitle(block, outlineProfile));
  if (!coverBlock) {
    return plannedSlides;
  }
  const alreadyUsed = plannedSlides.some((slide) => slide.blockIds.includes(coverBlock.id) && slide.blockIds.length === 1);
  if (alreadyUsed) {
    return plannedSlides;
  }
  const nextSlides = plannedSlides.reduce<AiPlannedSlide[]>((slides, slide) => {
    const remainingBlockIds = slide.blockIds.filter((id) => id !== coverBlock.id);
    if (remainingBlockIds.length === 0) {
      return slides;
    }
    slides.push({
      ...slide,
      titleBlockId:
        slide.titleBlockId === coverBlock.id
          ? remainingBlockIds.find((id) => {
              const block = context.blocksByIds(parseResult, [id])[0];
              return block?.blockKind === "title";
            })
          : slide.titleBlockId,
      blockIds: remainingBlockIds,
      teacherNoteIds: [...slide.teacherNoteIds]
    });
    return slides;
  }, []);
  return [
    {
      slideId: "",
      titleBlockId: coverBlock.id,
      blockIds: [coverBlock.id],
      teacherNoteIds: [],
      templateId: "sectionCover" as const,
      reason: "Injected math document cover slide from first-page lesson title."
    },
    ...nextSlides
  ];
}

export function repairMathFrontMatterSlides(
  context: MathLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult
) {
  const repaired = plannedSlides.map(context.clonePlannedSlide);
  for (let index = 0; index < repaired.length; index += 1) {
    const blocks = context
      .blocksByIds(parseResult, repaired[index].blockIds)
      .filter((block) => !isMathLessonTitle(block));
    repaired[index] = {
      ...repaired[index],
      titleBlockId:
        repaired[index].titleBlockId && repaired[index].titleBlockId !== blocks[0]?.id
          ? repaired[index].titleBlockId
          : blocks.find((block) => block.blockKind === "title")?.id,
      blockIds: blocks.map((block) => block.id)
    };
    if (!blocks.length) {
      repaired.splice(index, 1);
      index -= 1;
      continue;
    }
    if (!isMathFrontMatterGroup(blocks)) {
      continue;
    }
    const splitIndexes: number[] = [];
    for (let blockIndex = 1; blockIndex < blocks.length; blockIndex += 1) {
      if (isMathFrontMatterTitle(blocks[blockIndex])) {
        splitIndexes.push(blockIndex);
      }
    }
    if (splitIndexes.length === 0) {
      continue;
    }
    const groups: SourceBlock[][] = [];
    let start = 0;
    for (const splitIndex of splitIndexes) {
      groups.push(blocks.slice(start, splitIndex));
      start = splitIndex;
    }
    groups.push(blocks.slice(start));
    const rebuilt = context.rebuildPlannedSlidesFromGroups(groups.filter((group) => group.length > 0), [repaired[index]], "Split math front matter into dedicated slides.");
    repaired.splice(index, 1, ...rebuilt);
    index += rebuilt.length - 1;
  }
  return repaired;
}

export function splitMathMixedStageSlides(context: MathLayoutContext, plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult) {
  return plannedSlides.flatMap((slide) => {
    const blocks = context.blocksByIds(parseResult, slide.blockIds);
    const splitIndex = blocks.findIndex((block, index) => index > 0 && (isMathEvaluationStageTitle(block) || isMathBoardTitle(block) || isMathTeachingStageTitle(block)));
    if (splitIndex <= 0) {
      return [slide];
    }
    const left = blocks.slice(0, splitIndex);
    const right = blocks.slice(splitIndex);
    if (left.length === 0 || right.length === 0) {
      return [slide];
    }
    return context.rebuildPlannedSlidesFromGroups([left, right], [slide], "Split math teaching stages so trailing activity notes do not mix with the next stage.");
  });
}

export function repairMathTrailingFormulaFragments(
  context: MathLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const slides = plannedSlides.map(context.clonePlannedSlide);
  for (let index = 1; index < slides.length; index += 1) {
    const blocks = context.blocksByIds(parseResult, slides[index].blockIds);
    if (blocks.length === 0 || blocks.length > 2 || !blocks.every((block) => isMathFormulaLikeBlock(block) || isMathTinyOperationalNote(block))) {
      continue;
    }
    const previous = slides[index - 1];
    const previousBlocks = context.blocksByIds(parseResult, previous.blockIds);
    if (!previousBlocks.some((block) => isMathFormulaLikeBlock(block) || isMathFormulaHeading(block))) {
      continue;
    }
    const candidate = [...previousBlocks, ...blocks];
    if (!mathGroupCanFit({ resolveSingleSlideLayout: context.resolveSingleSlideLayout, chooseTemplate: context.chooseTemplate }, candidate, typography, designProfile)) {
      continue;
    }
    slides[index - 1] = context.mergePlannedSlidePair(previous, slides[index], parseResult, "Merged trailing math formula fragment into previous formula slide.");
    slides.splice(index, 1);
    index -= 1;
  }
  return slides;
}

export function repairMathOrphanStageTitleSlides(
  context: MathLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const slides = plannedSlides.map(context.clonePlannedSlide);
  for (let index = 0; index < slides.length - 1; index += 1) {
    const currentBlocks = context.blocksByIds(parseResult, slides[index].blockIds);
    const nextBlocks = context.blocksByIds(parseResult, slides[index + 1].blockIds);
    const currentStageBlock = currentBlocks[0];
    if (
      currentBlocks.length !== 1 ||
      (!isMathTeachingStageTitle(currentStageBlock) && currentStageBlock?.semanticRole !== "stageTitle") ||
      nextBlocks.length === 0 ||
      nextBlocks.some((block, blockIndex) => blockIndex > 0 && isMathTeachingStageTitle(block))
    ) {
      continue;
    }

    let bundleEnd = -1;
    for (let blockIndex = 0; blockIndex < nextBlocks.length; blockIndex += 1) {
      const block = nextBlocks[blockIndex];
      if (!block) {
        break;
      }
      if (blockIndex > 0 && isMathTeachingStageTitle(block)) {
        break;
      }
      bundleEnd = blockIndex;
      if (
        block.blockKind === "table" ||
        block.blockKind === "image" ||
        block.editableLevel === "bitmap"
      ) {
        break;
      }
      if (blockIndex > 0 && (isMathFormulaHeading(block) || isMathProblemLikeBlock(block))) {
        break;
      }
      if (block.blockKind === "list") {
        break;
      }
    }

    if (bundleEnd < 0) {
      continue;
    }

    const candidateBlocks = [...currentBlocks, ...nextBlocks.slice(0, bundleEnd + 1)];
    if (!mathGroupCanFit({ resolveSingleSlideLayout: context.resolveSingleSlideLayout, chooseTemplate: context.chooseTemplate }, candidateBlocks, typography, designProfile)) {
      continue;
    }

    slides[index] = context.mergePlannedSlidePair(
      slides[index],
      {
        ...slides[index + 1],
        blockIds: nextBlocks.slice(0, bundleEnd + 1).map((block) => block.id),
        teacherNoteIds: [...slides[index + 1].teacherNoteIds]
      },
      parseResult,
      "Merged math stage title with its first body unit to avoid an isolated stage-title slide."
    );

    slides[index + 1] = {
      ...slides[index + 1],
      blockIds: nextBlocks.slice(bundleEnd + 1).map((block) => block.id),
      titleBlockId: nextBlocks.slice(bundleEnd + 1).find((block) => block.blockKind === "title")?.id,
      teacherNoteIds: [...slides[index + 1].teacherNoteIds]
    };

    if (slides[index + 1].blockIds.length === 0) {
      slides.splice(index + 1, 1);
      index -= 1;
    }
  }
  return slides;
}

export function repairMathClassroomRhythmSlides(
  context: MathLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  let repaired = splitMathMixedStageSlides(context, plannedSlides, parseResult);
  repaired = repairMathTinyOperationalSlides(context, repaired, parseResult, typography, designProfile);
  repaired = repairMathTrailingFormulaFragments(context, repaired, parseResult, typography, designProfile);
  repaired = splitMathMixedStageSlides(context, repaired, parseResult);
  repaired = repairMathOrphanStageTitleSlides(context, repaired, parseResult, typography, designProfile);
  repaired = repairMathFrontMatterSlides(context, repaired, parseResult);
  return repaired;
}
