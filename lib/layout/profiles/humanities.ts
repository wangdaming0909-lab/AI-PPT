import { AiPlannedSlide, DesignProfile, DocumentParseResult, GenerateRequest, SourceBlock, TemplateId } from "../../types";
import { ResolvedSlideLayout, TypographyProfile } from "../core/types";
import { LayoutSubjectProfile } from "./types";

function normalizeReadableHumanitiesText(text: string) {
  return String(text ?? "")
    .replace(/\s+/g, "")
    .replace(/[\u3010\u3011\u300c\u300d\u300e\u300f\[\]\uff08\uff09()]/g, "")
    .replace(/[\uff1a:；;，,\u3002.]$/, "")
    .trim();
}

function isHumanitiesStandaloneModuleTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text" || block.blockKind !== "title") {
    return false;
  }
  const text = normalizeReadableHumanitiesText(block.rawText);
  return /^(\u8bfe\u6807\u8981\u6c42|\u8bfe\u7a0b\u6807\u51c6|\u5b66\u4e60\u76ee\u6807|\u6559\u5b66\u76ee\u6807|\u7d20\u517b\u76ee\u6807|\u6838\u5fc3\u7d20\u517b|\u91cd\u70b9\u96be\u70b9)$/.test(text);
}

function isReadableHumanitiesStageTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = String(block.rawText ?? "")
    .replace(/\s+/g, "")
    .replace(/[【】「」『』\[\]（）()]/g, "")
    .replace(/[：:；;，,。.]$/, "")
    .trim();
  return /^(?:[一二三四五六七八九十\d]+[.．、:]?)?[导思议展评检用](?:环节|环节设计)?$/.test(text);
}

function stageHintForHumanitiesText(text: string): SourceBlock["groupHint"] {
  const normalized = normalizeHumanitiesText(text);
  const match = normalized.match(/([导思议展评检用])/);
  switch (match?.[1]) {
    case "导":
      return "guide";
    case "思":
      return "think";
    case "议":
      return "discuss";
    case "展":
      return "present";
    case "评":
      return "evaluate";
    case "检":
      return "check";
    case "用":
      return "assessment";
    default:
      return "general";
  }
}

function isHumanitiesTeacherNoteCueText(text: string) {
  const normalized = normalizeReadableHumanitiesText(text);
  return /^(精讲精析|导课方法|导入话术|教师活动|教师点拨|教师提示|教师总结|板书设计)$/.test(normalized);
}

function isHumanitiesQuestionPromptText(text: string) {
  const normalized = normalizeHumanitiesText(text);
  if (!normalized) {
    return false;
  }
  return /[？?]/.test(normalized) || /^(?:\d+[.．、]?)?(?:根据|结合|想一想|思考|指出|说明|分析|比较|归纳|概括)/.test(normalized);
}

function isHumanitiesFrontMatterTitleText(text: string) {
  const normalized = normalizeReadableHumanitiesText(text);
  return /^(课标要求|课程标准|学习目标|教学目标|素养目标|核心素养|重点难点)$/.test(normalized);
}

function isHumanitiesLessonHeadingText(text: string) {
  const normalized = normalizeHumanitiesText(text);
  return /^(?:第[一二三四五六七八九十\d]+单元|第[一二三四五六七八九十\d]+课)/.test(normalized);
}

export function isHumanitiesSubject(subject?: GenerateRequest["subject"]) {
  return subject === "politics" || subject === "history" || subject === "geography";
}

export type HumanitiesLayoutContext = {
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
};

function normalizeHumanitiesText(text: string) {
  return String(text ?? "")
    .replace(/\s+/g, "")
    .replace(/[“”"'「」『』【】\[\]（）()]/g, "")
    .trim();
}

export function isHumanitiesStageTitle(block?: SourceBlock) {
  if (isReadableHumanitiesStageTitle(block)) {
    return true;
  }
  if (!block || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }
  const text = normalizeHumanitiesText(block.rawText).replace(/[：:]$/, "");
  if (!text || text.length > 12) {
    return false;
  }
  return /^(?:[一二三四五六七八九十\d]+[.．、]?)?[导思议展评检用](?:环节|环节设计)?$/.test(text);
}

export function normalizeHumanitiesPlanningParseResult(parseResult: DocumentParseResult): DocumentParseResult {
  const orderedBlocks = [...parseResult.blocks].sort((left, right) => left.order - right.order);
  const teacherNoteIds = new Set<string>();
  let teacherNoteMode = false;

  for (const block of orderedBlocks) {
    const isTextBlock = block.editableLevel === "text";
    const isExplicitStage = isHumanitiesStageTitle(block);
    const isFrontMatter = isHumanitiesFrontMatterTitleText(block.rawText);
    const isTeacherCue = isTextBlock && block.visibility === "student" && isHumanitiesTeacherNoteCueText(block.rawText);

    if (isTeacherCue) {
      teacherNoteIds.add(block.id);
      teacherNoteMode = true;
      continue;
    }

    if (!isTextBlock || isExplicitStage || isFrontMatter) {
      teacherNoteMode = false;
      continue;
    }

    if (
      teacherNoteMode &&
      block.visibility === "student" &&
      !isHumanitiesQuestionPromptText(block.rawText) &&
      !isHumanitiesLessonHeadingText(block.rawText)
    ) {
      teacherNoteIds.add(block.id);
      continue;
    }

    if (block.visibility === "student") {
      teacherNoteMode = false;
    }
  }

  const promotedBlocks = parseResult.blocks.map((block) => {
    if (teacherNoteIds.has(block.id)) {
      return {
        ...block,
        blockKind: "paragraph" as const,
        visibility: "teacherNote" as const,
        semanticRole: "teacherNote" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        topicStart: false,
        taskLevel: 0,
        titleKind: undefined,
        groupHint: "teacherNote" as const
      };
    }

    if (block.visibility !== "student" || block.editableLevel !== "text") {
      return block;
    }

    if (isHumanitiesStageTitle(block)) {
      return {
        ...block,
        blockKind: "title" as const,
        canSplit: false,
        headingStrength: "strong" as const,
        headingLevel: 1,
        pageBreakPolicy: "hard" as const,
        sectionBoundary: true,
        semanticRole: "stageTitle" as const,
        topicStart: true,
        taskLevel: 1,
        titleKind: "structural" as const,
        groupHint: stageHintForHumanitiesText(block.rawText)
      };
    }

    if (isHumanitiesFrontMatterTitleText(block.rawText)) {
      return {
        ...block,
        blockKind: "title" as const,
        canSplit: false,
        headingStrength: "soft" as const,
        headingLevel: 2,
        pageBreakPolicy: "hard" as const,
        sectionBoundary: true,
        semanticRole: "moduleTitle" as const,
        topicStart: true,
        taskLevel: 0,
        titleKind: "structural" as const,
        groupHint: "objective" as const
      };
    }

    if (isHumanitiesLessonHeadingText(block.rawText) && block.order <= 2) {
      return {
        ...block,
        blockKind: "title" as const,
        canSplit: false,
        headingStrength: "strong" as const,
        headingLevel: 1,
        pageBreakPolicy: "hard" as const,
        sectionBoundary: true,
        semanticRole: "moduleTitle" as const,
        topicStart: true,
        taskLevel: 0,
        titleKind: "structural" as const
      };
    }

    return block;
  });

  const promotedById = new Map(promotedBlocks.map((block) => [block.id, block]));
  let currentLessonId: string | undefined;
  let currentLessonTitle: string | undefined;
  let currentFrontMatterId: string | undefined;
  let currentFrontMatterTitle: string | undefined;
  let currentStageId: string | undefined;
  let currentStageTitle: string | undefined;

  const contextualizedBlocks = orderedBlocks.map((sourceBlock) => {
    const block = promotedById.get(sourceBlock.id) ?? sourceBlock;
    const isStage = block.semanticRole === "stageTitle";
    const isFrontMatter = block.blockKind === "title" && isHumanitiesFrontMatterTitleText(block.rawText);
    const isLessonHeading = block.blockKind === "title" && block.semanticRole === "moduleTitle" && isHumanitiesLessonHeadingText(block.rawText);

    if (isLessonHeading) {
      currentLessonId = block.id;
      currentLessonTitle = block.rawText;
      currentFrontMatterId = undefined;
      currentFrontMatterTitle = undefined;
      currentStageId = undefined;
      currentStageTitle = undefined;
      return {
        ...block,
        clusterId: block.id,
        sectionTitle: block.rawText,
        parentSectionId: undefined,
        parentHeadingId: undefined
      };
    }

    if (isFrontMatter) {
      currentFrontMatterId = block.id;
      currentFrontMatterTitle = block.rawText;
      currentStageId = undefined;
      currentStageTitle = undefined;
      return {
        ...block,
        clusterId: block.id,
        sectionTitle: block.rawText,
        parentSectionId: currentLessonId,
        parentHeadingId: currentLessonId
      };
    }

    if (isStage) {
      currentStageId = block.id;
      currentStageTitle = block.rawText;
      currentFrontMatterId = undefined;
      currentFrontMatterTitle = undefined;
      return {
        ...block,
        clusterId: block.id,
        sectionTitle: block.rawText,
        parentSectionId: currentLessonId,
        parentHeadingId: currentLessonId
      };
    }

    if (currentStageId) {
      return {
        ...block,
        clusterId: currentStageId,
        sectionTitle: currentStageTitle ?? block.sectionTitle,
        parentSectionId: currentStageId,
        parentHeadingId: currentStageId
      };
    }

    if (currentFrontMatterId) {
      return {
        ...block,
        clusterId: currentFrontMatterId,
        sectionTitle: currentFrontMatterTitle ?? block.sectionTitle,
        parentSectionId: currentFrontMatterId,
        parentHeadingId: currentFrontMatterId
      };
    }

    if (currentLessonId) {
      return {
        ...block,
        clusterId: block.clusterId ?? currentLessonId,
        sectionTitle: block.sectionTitle ?? currentLessonTitle,
        parentSectionId: block.parentSectionId ?? currentLessonId,
        parentHeadingId: block.parentHeadingId ?? currentLessonId
      };
    }

    return block;
  });
  const contextualizedById = new Map(contextualizedBlocks.map((block) => [block.id, block]));

  return {
    ...parseResult,
    blocks: parseResult.blocks.map((block) => contextualizedById.get(block.id) ?? block)
  };
}

function isHumanitiesLooseFragment(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.editableLevel !== "text" || block.blockKind === "table" || block.blockKind === "image") {
    return false;
  }
  const text = normalizeHumanitiesText(block.rawText);
  return /^\d{1,2}$/.test(text) || /^[①②③④⑤⑥⑦⑧⑨⑩]$/.test(text);
}

function humanitiesGroupCanFit(
  context: HumanitiesLayoutContext,
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const ordered = [...blocks].sort((left, right) => left.order - right.order);
  const resolved = context.resolveSingleSlideLayout(ordered, context.chooseTemplate(ordered, designProfile), typography, designProfile);
  return resolved.mergeSucceeded;
}

function repairHumanitiesStageShellSlides(
  context: HumanitiesLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = plannedSlides.map(context.clonePlannedSlide);

  for (let index = 0; index < repaired.length; index += 1) {
    const currentBlocks = context.blocksByIds(parseResult, repaired[index].blockIds);
    const currentHasStage = currentBlocks.some(isHumanitiesStageTitle);
    const currentIsStageShell =
      currentHasStage && currentBlocks.every((block) => isHumanitiesStageTitle(block) || isHumanitiesLooseFragment(block));

    if (!currentIsStageShell) {
      continue;
    }

    const next = repaired[index + 1];
    const previous = repaired[index - 1];
    const nextBlocks = next ? context.blocksByIds(parseResult, next.blockIds) : [];
    const previousBlocks = previous ? context.blocksByIds(parseResult, previous.blockIds) : [];
    const nextStartsNewStage = nextBlocks.some(isHumanitiesStageTitle);
    const nextIsTextOnly = nextBlocks.length > 0 && nextBlocks.every((block) => block.editableLevel === "text");
    const mergeIntoNext = next && nextIsTextOnly && !nextStartsNewStage && humanitiesGroupCanFit(context, [...currentBlocks, ...nextBlocks], typography, designProfile);

    if (mergeIntoNext) {
      repaired[index] = context.mergePlannedSlidePair(repaired[index], next, parseResult, "Merged humanities teaching-stage shell with following content.");
      repaired.splice(index + 1, 1);
      index = Math.max(-1, index - 1);
      continue;
    }
  }

  return repaired;
}

function repairHumanitiesLooseFragmentSlides(
  context: HumanitiesLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const repaired = plannedSlides.map(context.clonePlannedSlide);

  for (let index = 0; index < repaired.length; index += 1) {
    const currentBlocks = context.blocksByIds(parseResult, repaired[index].blockIds);
    if (!currentBlocks.length || !currentBlocks.every(isHumanitiesLooseFragment)) {
      continue;
    }

    const previous = repaired[index - 1];
    const next = repaired[index + 1];
    const previousBlocks = previous ? context.blocksByIds(parseResult, previous.blockIds) : [];
    const nextBlocks = next ? context.blocksByIds(parseResult, next.blockIds) : [];
    const canMergePrevious =
      previous && humanitiesGroupCanFit(context, [...previousBlocks, ...currentBlocks], typography, designProfile);
    const canMergeNext = next && humanitiesGroupCanFit(context, [...currentBlocks, ...nextBlocks], typography, designProfile);

    if (canMergePrevious) {
      repaired[index - 1] = context.mergePlannedSlidePair(previous, repaired[index], parseResult, "Merged humanities loose numbering fragment into previous slide.");
      repaired.splice(index, 1);
      index = Math.max(-1, index - 2);
      continue;
    }
    if (canMergeNext) {
      repaired[index] = context.mergePlannedSlidePair(repaired[index], next, parseResult, "Merged humanities loose numbering fragment into next slide.");
      repaired.splice(index + 1, 1);
      index = Math.max(-1, index - 1);
    }
  }

  return repaired;
}

function repairHumanitiesStageBoundarySlides(context: HumanitiesLayoutContext, plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult) {
  const repaired: AiPlannedSlide[] = [];

  for (const slide of plannedSlides) {
    const currentBlocks = context.blocksByIds(parseResult, slide.blockIds);
    const splitGroups: SourceBlock[][] = [];
    let currentGroup: SourceBlock[] = [];

    for (const block of currentBlocks) {
      if (isHumanitiesStageTitle(block) && currentGroup.length > 0) {
        splitGroups.push(currentGroup);
        currentGroup = [block];
        continue;
      }
      currentGroup.push(block);
    }

    if (currentGroup.length > 0) {
      splitGroups.push(currentGroup);
    }

    if (splitGroups.length <= 1) {
      repaired.push(context.clonePlannedSlide(slide));
      continue;
    }

    for (const group of splitGroups) {
      repaired.push({
        ...context.clonePlannedSlide(slide),
        blockIds: group.map((block) => block.id),
        titleBlockId: group.find((block) => block.blockKind === "title")?.id,
        templateId: undefined,
        reason: [slide.reason, "Split humanities teaching-stage boundary onto its own ordered slide group."]
          .filter(Boolean)
          .join(" ")
      });
    }
  }

  return repaired;
}

function repairHumanitiesModuleBoundarySlides(context: HumanitiesLayoutContext, plannedSlides: AiPlannedSlide[], parseResult: DocumentParseResult) {
  const repaired: AiPlannedSlide[] = [];

  for (const slide of plannedSlides) {
    const currentBlocks = context.blocksByIds(parseResult, slide.blockIds);
    const splitGroups: SourceBlock[][] = [];
    let currentGroup: SourceBlock[] = [];

    for (const block of currentBlocks) {
      if (isHumanitiesStandaloneModuleTitle(block) && currentGroup.length > 0) {
        splitGroups.push(currentGroup);
        currentGroup = [block];
        continue;
      }
      currentGroup.push(block);
    }

    if (currentGroup.length > 0) {
      splitGroups.push(currentGroup);
    }

    if (splitGroups.length <= 1) {
      repaired.push(context.clonePlannedSlide(slide));
      continue;
    }

    for (const group of splitGroups) {
      repaired.push({
        ...context.clonePlannedSlide(slide),
        blockIds: group.map((block) => block.id),
        titleBlockId: group.find((block) => block.blockKind === "title")?.id,
        templateId: undefined,
        reason: [slide.reason, "Split humanities front-matter module at its heading while keeping its content together."]
          .filter(Boolean)
          .join(" ")
      });
    }
  }

  return repaired;
}

export function repairHumanitiesPlannedSlides(
  context: HumanitiesLayoutContext,
  plannedSlides: AiPlannedSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  let repaired = repairHumanitiesStageShellSlides(context, plannedSlides, parseResult, typography, designProfile);
  repaired = repairHumanitiesLooseFragmentSlides(context, repaired, parseResult, typography, designProfile);
  repaired = repairHumanitiesStageShellSlides(context, repaired, parseResult, typography, designProfile);
  repaired = repairHumanitiesStageBoundarySlides(context, repaired, parseResult);
  repaired = repairHumanitiesModuleBoundarySlides(context, repaired, parseResult);
  return repaired;
}

export const humanitiesLayoutProfile: LayoutSubjectProfile = {
  id: "humanities",
  matches: (request) => isHumanitiesSubject(request.subject),
  resolve: () => "humanities"
};
