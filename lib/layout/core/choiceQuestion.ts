import { DesignProfile, DocumentParseResult, LayoutSlide, SourceBlock, TemplateId } from "../../types";
import { PaginationProfile } from "../profiles";
import { ResolvedSlideLayout, TypographyProfile } from "./types";

type ChoiceQuestionLayoutContext = {
  blocksByIds: (parseResult: DocumentParseResult, blockIds: string[]) => SourceBlock[];
  candidateTemplatesForProfile: (blocks: SourceBlock[], designProfile: DesignProfile, profile: PaginationProfile) => TemplateId[];
  chooseTemplateForProfile: (blocks: SourceBlock[], designProfile: DesignProfile, profile: PaginationProfile, suggested?: TemplateId | null) => TemplateId;
  resolveSingleSlideLayout: (
    blocks: SourceBlock[],
    templateId: TemplateId,
    typography: TypographyProfile,
    designProfile: DesignProfile
  ) => ResolvedSlideLayout;
  placementsBottom: (placements: Array<{ blockId: string; regionId: string; frame: { x: number; y: number; w: number; h: number }; renderAsBody?: boolean }>) => number;
  buildCompactPlacements: (
    blocks: SourceBlock[],
    heights: number[],
    gap: number
  ) => Array<{ blockId: string; regionId: string; frame: { x: number; y: number; w: number; h: number } }>;
  sanitizePlacements: (
    placements: Array<{ blockId: string; regionId: string; frame: { x: number; y: number; w: number; h: number }; renderAsBody?: boolean }>
  ) => Array<{ blockId: string; regionId: string; frame: { x: number; y: number; w: number; h: number }; renderAsBody?: boolean }>;
  orderPlacementsBySource: (
    placements: Array<{ blockId: string; regionId: string; frame: { x: number; y: number; w: number; h: number }; renderAsBody?: boolean }>,
    blocks: SourceBlock[]
  ) => Array<{ blockId: string; regionId: string; frame: { x: number; y: number; w: number; h: number }; renderAsBody?: boolean }>;
  sourceSequence: (blocks: SourceBlock[]) => string[];
  normalizeSemanticText: (text: string) => string;
  isQuestionChoiceLine: (block?: SourceBlock) => boolean;
  isVisualHeavy: (block: SourceBlock) => boolean;
};

type ChoiceQuestionRepairOptions = {
  profile: PaginationProfile;
  preserveLegacyStemHeuristics?: boolean;
};

function slideContainsBlockId(slide: LayoutSlide, blockId: string) {
  return slide.placementSequence.includes(blockId) || slide.sourceSequence.includes(blockId);
}

function isChoiceQuestionSupportBlock(block?: SourceBlock) {
  if (!block || block.visibility !== "student") {
    return false;
  }
  return (
    block.blockKind === "image" ||
    block.blockKind === "table" ||
    Boolean(block.formula) ||
    (block.inlineSegments?.some((segment) => segment.kind === "formula") ?? false)
  );
}

function isChoiceQuestionAnswerOrAnalysisBlock(block?: SourceBlock, normalizeSemanticText?: (text: string) => string) {
  if (!block || !normalizeSemanticText || block.visibility !== "student") {
    return false;
  }
  const text = normalizeSemanticText(block.rawText);
  return /^(?:\[?答案\]?|答案[:：]|\[?解析\]?|解析[:：])/.test(text);
}

function isChoiceQuestionStemCandidate(block?: SourceBlock, normalizeSemanticText?: (text: string) => string) {
  if (!block || !normalizeSemanticText || block.visibility !== "student" || block.editableLevel !== "text") {
    return false;
  }

  const text = normalizeSemanticText(block.rawText);
  if (!text) {
    return false;
  }

  if (block.blockKind === "title" && ["topicTitle", "taskTitle", "promptTitle"].includes(block.semanticRole)) {
    return true;
  }
  if (/^\[(?:典例(?:\d+)?|例题|练习)\]/.test(text)) {
    return true;
  }
  if (/^[【(（](?:典例(?:\d+)?|例题|练习)[】)）]/.test(text)) {
    return true;
  }
  if (/^(?:典例(?:\d+)?|例题|练习)[:：]?/.test(text)) {
    return true;
  }
  if (/^\d+[.．、)]/.test(text)) {
    return true;
  }
  if (/^[（(]?\d+[)）]/.test(text)) {
    return true;
  }
  if (/^[一二三四五六七八九十]+[、.．]/.test(text)) {
    return true;
  }
  if (/^[①②③④⑤⑥⑦⑧⑨⑩]/.test(text)) {
    return true;
  }
  if (/[（(]\s*[)）]\s*$/.test(text)) {
    return true;
  }
  if (/_{3,}|_{2,}/.test(text)) {
    return true;
  }

  return false;
}

function isChoiceQuestionMaterialCandidate(block?: SourceBlock) {
  if (!block || block.visibility !== "student") {
    return false;
  }
  return (
    isChoiceQuestionSupportBlock(block) ||
    block.blockKind === "paragraph" ||
    (block.blockKind === "title" && (block.semanticRole === "promptTitle" || block.semanticRole === "topicTitle" || block.semanticRole === "taskTitle"))
  );
}

function buildChoiceOptionGroups(
  blocks: SourceBlock[],
  context: Pick<ChoiceQuestionLayoutContext, "isQuestionChoiceLine" | "normalizeSemanticText">
) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const groups: Array<{ optionBlocks: SourceBlock[]; firstOptionIndex: number; nextIndex: number }> = [];
  let index = 0;

  while (index < orderedBlocks.length) {
    const current = orderedBlocks[index];
    if (!context.isQuestionChoiceLine(current)) {
      index += 1;
      continue;
    }

    const optionBlocks: SourceBlock[] = [current];
    let probe = index + 1;
    while (probe < orderedBlocks.length) {
      const block = orderedBlocks[probe];
      if (!block) {
        break;
      }
      if (isChoiceQuestionAnswerOrAnalysisBlock(block, context.normalizeSemanticText)) {
        break;
      }
      if (context.isQuestionChoiceLine(block)) {
        optionBlocks.push(block);
        probe += 1;
        continue;
      }
      break;
    }

    if (optionBlocks.length >= 2) {
      groups.push({ optionBlocks, firstOptionIndex: index, nextIndex: probe });
      index = probe;
      continue;
    }

    index += 1;
  }

  return groups;
}

function buildChoiceQuestionUnits(
  blocks: SourceBlock[],
  context: Pick<ChoiceQuestionLayoutContext, "normalizeSemanticText" | "isQuestionChoiceLine">,
  options?: { preserveLegacyStemHeuristics?: boolean }
) {
  const orderedBlocks = [...blocks].sort((left, right) => left.order - right.order);
  const units: SourceBlock[][] = [];
  const consumedIds = new Set<string>();

  for (const group of buildChoiceOptionGroups(orderedBlocks, context)) {
    if (group.optionBlocks.some((block) => consumedIds.has(block.id))) {
      continue;
    }

    const leadingBlocks: SourceBlock[] = [];
    let foundStem = false;
    for (let probe = group.firstOptionIndex - 1; probe >= 0; probe -= 1) {
      const block = orderedBlocks[probe];
      if (!block || consumedIds.has(block.id)) {
        break;
      }
      if (isChoiceQuestionAnswerOrAnalysisBlock(block, context.normalizeSemanticText)) {
        break;
      }
      if (context.isQuestionChoiceLine(block)) {
        break;
      }
      if (isChoiceQuestionStemCandidate(block, context.normalizeSemanticText)) {
        leadingBlocks.unshift(block);
        foundStem = true;
        continue;
      }
      if (!foundStem) {
        if (isChoiceQuestionMaterialCandidate(block)) {
          leadingBlocks.unshift(block);
          continue;
        }
        break;
      }
      if (
        isChoiceQuestionSupportBlock(block) ||
        (block.blockKind === "title" && (block.semanticRole === "promptTitle" || block.semanticRole === "topicTitle" || block.semanticRole === "taskTitle"))
      ) {
        leadingBlocks.unshift(block);
        continue;
      }
      break;
    }

    if (!leadingBlocks.some((block) => isChoiceQuestionStemCandidate(block, context.normalizeSemanticText))) {
      if (options?.preserveLegacyStemHeuristics !== false) {
        let fallbackStart = group.firstOptionIndex - 1;
        while (fallbackStart >= 0) {
          const block = orderedBlocks[fallbackStart];
          if (!block || consumedIds.has(block.id)) {
            break;
          }
          if (isChoiceQuestionAnswerOrAnalysisBlock(block, context.normalizeSemanticText) || context.isQuestionChoiceLine(block)) {
            break;
          }
          if (isChoiceQuestionStemCandidate(block, context.normalizeSemanticText) || isChoiceQuestionMaterialCandidate(block)) {
            leadingBlocks.unshift(block);
            fallbackStart -= 1;
            continue;
          }
          break;
        }
      }
    }

    if (!leadingBlocks.some((block) => isChoiceQuestionStemCandidate(block, context.normalizeSemanticText))) {
      continue;
    }

    const unit = [...leadingBlocks, ...group.optionBlocks];
    for (const block of unit) {
      consumedIds.add(block.id);
    }
    units.push(unit);
  }

  if (units.length > 0) {
    return units;
  }

  let index = 0;
  while (index < orderedBlocks.length) {
    const current = orderedBlocks[index];
    if (!isChoiceQuestionStemCandidate(current, context.normalizeSemanticText)) {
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
      if (isChoiceQuestionAnswerOrAnalysisBlock(block, context.normalizeSemanticText)) {
        break;
      }
      if (probe > index + 1 && isChoiceQuestionStemCandidate(block, context.normalizeSemanticText)) {
        break;
      }
      if (context.isQuestionChoiceLine(block)) {
        unit.push(block);
        optionCount += 1;
        probe += 1;
        continue;
      }
      if (optionCount > 0) {
        break;
      }
      if (isChoiceQuestionMaterialCandidate(block)) {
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

function slideContainsOnlyAnswerOrAnalysisTail(
  blocks: SourceBlock[],
  normalizeSemanticText: (text: string) => string
) {
  return blocks.length > 0 && blocks.every((block) => isChoiceQuestionAnswerOrAnalysisBlock(block, normalizeSemanticText));
}

function blocksFitSingleSlideForChoiceQuestion(
  context: ChoiceQuestionLayoutContext,
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile,
  profile: PaginationProfile
) {
  const candidates = context.candidateTemplatesForProfile(blocks, designProfile, profile);
  const orderedCandidates = Array.from(
    new Set(candidates.length ? candidates : [context.chooseTemplateForProfile(blocks, designProfile, profile)])
  );
  for (const template of orderedCandidates) {
    const resolved = context.resolveSingleSlideLayout(blocks, template, typography, designProfile);
    if (resolved.mergeSucceeded && context.placementsBottom(resolved.placements) <= 0.92) {
      return true;
    }
  }

  const isCompactQuestionUnit =
    blocks.some((block) => isChoiceQuestionStemCandidate(block, context.normalizeSemanticText)) &&
    blocks.some((block) => context.isQuestionChoiceLine(block)) &&
    blocks.some((block) => isChoiceQuestionSupportBlock(block));
  if (isCompactQuestionUnit && blocks.length <= 7) {
    const heights = blocks.map((block, blockIndex) => {
      if (context.isVisualHeavy(block)) return 0.18;
      if (blockIndex === 0) return 0.12;
      if (context.isQuestionChoiceLine(block)) return 0.07;
      return 0.095;
    });
    return context.placementsBottom(context.buildCompactPlacements(blocks, heights, 0.012)) <= 0.92;
  }

  return false;
}

function rebuildChoiceQuestionSlide(
  context: ChoiceQuestionLayoutContext,
  sourceSlide: LayoutSlide,
  blocks: SourceBlock[],
  order: number,
  reason: string,
  typography: TypographyProfile,
  designProfile: DesignProfile,
  profile: PaginationProfile
): LayoutSlide | null {
  if (!blocks.length) {
    return null;
  }

  const candidates = context.candidateTemplatesForProfile(blocks, designProfile, profile);
  let resolved: ResolvedSlideLayout | null = null;
  for (const templateId of Array.from(new Set([sourceSlide.templateId, ...candidates].filter(Boolean) as TemplateId[]))) {
    const attempt = context.resolveSingleSlideLayout(blocks, templateId, typography, designProfile);
    if (attempt.mergeSucceeded && context.placementsBottom(attempt.placements) <= 0.92) {
      resolved = attempt;
      break;
    }
    resolved ??= attempt;
  }

  let orderedPlacements = resolved?.mergeSucceeded ? context.orderPlacementsBySource(resolved.placements, blocks) : [];
  let visualScale = resolved?.visualScale ?? 1;
  let templateId = resolved?.templateId ?? sourceSlide.templateId;
  if (!resolved || !resolved.mergeSucceeded) {
    const isCompactQuestionUnit =
      blocks.some((block) => isChoiceQuestionStemCandidate(block, context.normalizeSemanticText)) &&
      blocks.some((block) => context.isQuestionChoiceLine(block)) &&
      blocks.some((block) => isChoiceQuestionSupportBlock(block));
    const hasVeryLongChoice = blocks.some(
      (block) => context.isQuestionChoiceLine(block) && context.normalizeSemanticText(block.rawText).length >= 80
    );
    if (!isCompactQuestionUnit || blocks.length > 7 || hasVeryLongChoice) {
      return null;
    }
    const heights = blocks.map((block, blockIndex) => {
      if (context.isVisualHeavy(block)) return 0.18;
      if (blockIndex === 0) return 0.12;
      if (context.isQuestionChoiceLine(block)) return 0.07;
      return 0.095;
    });
    orderedPlacements = context.buildCompactPlacements(blocks, heights, 0.012);
    if (context.placementsBottom(orderedPlacements) > 0.92) {
      return null;
    }
    templateId = "practiceBoard";
    visualScale = 1;
  }

  return {
    ...sourceSlide,
    order,
    title: blocks.find((block) => block.blockKind === "title")?.rawText ?? "",
    templateId,
    placements: context.sanitizePlacements(orderedPlacements),
    sourceSequence: context.sourceSequence(blocks),
    placementSequence: orderedPlacements.map((placement) => placement.blockId),
    mergeAttempted: true,
    mergeSucceeded: true,
    splitReason: undefined,
    mergeReason: sourceSlide.mergeReason,
    semanticRoles: Array.from(new Set(blocks.map((block) => block.semanticRole))),
    bodyFontPt: typography.bodyFontPt,
    visualScale,
    warnings: [...sourceSlide.warnings.filter((warning) => !warning.startsWith("Pagination reason:")), reason]
  };
}

export function repairChoiceQuestionIntegrityLayoutSlides(
  context: ChoiceQuestionLayoutContext,
  slides: LayoutSlide[],
  parseResult: DocumentParseResult,
  typography: TypographyProfile,
  designProfile: DesignProfile,
  options: ChoiceQuestionRepairOptions
) {
  const repaired = slides.map((slide) => ({
    ...slide,
    placements: [...slide.placements],
    sourceSequence: [...slide.sourceSequence],
    placementSequence: [...slide.placementSequence],
    teacherNoteIds: [...slide.teacherNoteIds],
    warnings: [...slide.warnings]
  }));

  const questionUnits = buildChoiceQuestionUnits(parseResult.blocks, context, {
    preserveLegacyStemHeuristics: options.preserveLegacyStemHeuristics
  });

  for (const unit of questionUnits) {
    const unitBlockIdSet = new Set(unit.map((block) => block.id));
    const slideIndexes = repaired
      .map((slide, slideIndex) => (slide.placementSequence.some((blockId) => unitBlockIdSet.has(blockId)) ? slideIndex : -1))
      .filter((value) => value >= 0);
    if (!slideIndexes.length) {
      continue;
    }
    const firstSlideIndex = Math.min(...slideIndexes);
    const lastSlideIndex = Math.max(...slideIndexes);
    if (firstSlideIndex === lastSlideIndex) {
      continue;
    }

    const previousSlide = repaired[firstSlideIndex];
    const nextSlide = repaired[Math.min(firstSlideIndex + 1, repaired.length - 1)];
    if (!previousSlide || !nextSlide) {
      continue;
    }

    const previousBlocks = context.blocksByIds(parseResult, previousSlide.placementSequence);
    const nextBlocks = context.blocksByIds(parseResult, nextSlide.placementSequence);
    const unitFirstOrder = unit[0]?.order ?? 0;
    const unitFirstBlock = unit[0];
    const previousPrefix =
      unitFirstBlock && slideContainsBlockId(previousSlide, unitFirstBlock.id)
        ? previousBlocks.filter((block) => block.order < unitFirstOrder)
        : previousBlocks;
    const remainingOnPrevious = previousBlocks.filter(
      (block) => block.order >= unitFirstOrder && !unit.some((unitBlock) => unitBlock.id === block.id)
    );
    const trailingOnNext = nextBlocks.filter((block) => !unit.some((unitBlock) => unitBlock.id === block.id));
    const leadingSupportFromNext: SourceBlock[] = [];
    for (const block of nextBlocks) {
      if (unitBlockIdSet.has(block.id)) {
        break;
      }
      if (isChoiceQuestionSupportBlock(block)) {
        leadingSupportFromNext.push(block);
        continue;
      }
      break;
    }

    const movedBundle = [...unit, ...leadingSupportFromNext].sort((left, right) => left.order - right.order);
    const canMoveWholeUnit =
      previousPrefix.length > 0 &&
      blocksFitSingleSlideForChoiceQuestion(context, movedBundle, typography, designProfile, options.profile);

    if (canMoveWholeUnit) {
      const rebuiltPreviousBlocks = previousPrefix;
      const leadingSupportIds = new Set(leadingSupportFromNext.map((block) => block.id));
      const rebuiltCurrentBlocks = movedBundle;
      const rebuiltNextBlocks = [...trailingOnNext.filter((block) => !leadingSupportIds.has(block.id)), ...remainingOnPrevious].sort(
        (left, right) => left.order - right.order
      );

      const newPrev = rebuiltPreviousBlocks.length
        ? rebuildChoiceQuestionSlide(
            context,
            previousSlide,
            rebuiltPreviousBlocks,
            previousSlide.order,
            "Moved whole choice question unit forward to keep stem, support blocks, and A-D options together.",
            typography,
            designProfile,
            options.profile
          )
        : null;
      const newCurr = rebuildChoiceQuestionSlide(
        context,
        nextSlide,
        rebuiltCurrentBlocks,
        nextSlide.order,
        "Pulled complete choice question unit onto a fresh slide.",
        typography,
        designProfile,
        options.profile
      );
      const newNext =
        rebuiltNextBlocks.length && firstSlideIndex + 1 < repaired.length
          ? rebuildChoiceQuestionSlide(
              context,
              repaired[firstSlideIndex + 1],
              rebuiltNextBlocks,
              repaired[firstSlideIndex + 1].order,
              "Shifted trailing content after moving a full choice question unit.",
              typography,
              designProfile,
              options.profile
            )
          : null;

      if (newCurr) {
        const replacement: LayoutSlide[] = [];
        if (newPrev) replacement.push(newPrev);
        replacement.push(newCurr);
        if (newNext) replacement.push(newNext);
        repaired.splice(firstSlideIndex, lastSlideIndex - firstSlideIndex + 1, ...replacement);
        continue;
      }
    }
  }

  for (let slideIndex = 0; slideIndex < repaired.length - 1; slideIndex += 1) {
    const previousSlide = repaired[slideIndex];
    const nextSlide = repaired[slideIndex + 1];
    if (!previousSlide || !nextSlide) {
      continue;
    }
    const previousBlocks = context.blocksByIds(parseResult, previousSlide.placementSequence);
    const nextBlocks = context.blocksByIds(parseResult, nextSlide.placementSequence);
    const stemIndex = previousBlocks.findIndex((block) => isChoiceQuestionStemCandidate(block, context.normalizeSemanticText));
    if (stemIndex < 0 || !nextBlocks.length) {
      continue;
    }

    const leadingUnitBlocks: SourceBlock[] = [];
    let optionCount = 0;
    for (const block of nextBlocks) {
      if (
        isChoiceQuestionAnswerOrAnalysisBlock(block, context.normalizeSemanticText) ||
        (leadingUnitBlocks.length > 0 && isChoiceQuestionStemCandidate(block, context.normalizeSemanticText))
      ) {
        break;
      }
      if (context.isQuestionChoiceLine(block)) {
        leadingUnitBlocks.push(block);
        optionCount += 1;
        continue;
      }
      if (optionCount > 0) {
        break;
      }
      if (isChoiceQuestionSupportBlock(block) || block.blockKind === "paragraph") {
        leadingUnitBlocks.push(block);
        continue;
      }
      break;
    }
    if (optionCount <= 0) {
      continue;
    }

    const prefix = previousBlocks.slice(0, stemIndex);
    const movedBlocks = [...previousBlocks.slice(stemIndex), ...leadingUnitBlocks].sort((left, right) => left.order - right.order);
    const movedIds = new Set(movedBlocks.map((block) => block.id));
    const hasVeryLongChoice = movedBlocks.some(
      (block) => context.isQuestionChoiceLine(block) && context.normalizeSemanticText(block.rawText).length >= 80
    );
    if (hasVeryLongChoice) {
      continue;
    }
    if (!prefix.length || !blocksFitSingleSlideForChoiceQuestion(context, movedBlocks, typography, designProfile, options.profile)) {
      continue;
    }

    const rebuiltPrevious = rebuildChoiceQuestionSlide(
      context,
      previousSlide,
      prefix,
      previousSlide.order,
      "Moved leading choice question stem forward to keep it with visual support and options.",
      typography,
      designProfile,
      options.profile
    );
    const rebuiltNext = rebuildChoiceQuestionSlide(
      context,
      nextSlide,
      [...movedBlocks, ...nextBlocks.filter((block) => !movedIds.has(block.id))].sort((left, right) => left.order - right.order),
      nextSlide.order,
      "Pulled choice question stem onto the slide with its visual support and options.",
      typography,
      designProfile,
      options.profile
    );
    if (!rebuiltPrevious || !rebuiltNext) {
      continue;
    }
    repaired.splice(slideIndex, 2, rebuiltPrevious, rebuiltNext);
  }

  for (let slideIndex = 0; slideIndex < repaired.length - 1; slideIndex += 1) {
    const currentSlide = repaired[slideIndex];
    const nextSlide = repaired[slideIndex + 1];
    if (!currentSlide || !nextSlide) {
      continue;
    }

    const currentBlocks = context.blocksByIds(parseResult, currentSlide.placementSequence);
    const nextBlocks = context.blocksByIds(parseResult, nextSlide.placementSequence);
    if (
      !slideContainsOnlyAnswerOrAnalysisTail(currentBlocks, context.normalizeSemanticText) ||
      !slideContainsOnlyAnswerOrAnalysisTail(nextBlocks, context.normalizeSemanticText)
    ) {
      continue;
    }

    const mergedBlocks = [...currentBlocks, ...nextBlocks].sort((left, right) => left.order - right.order);
    if (!blocksFitSingleSlideForChoiceQuestion(context, mergedBlocks, typography, designProfile, options.profile)) {
      continue;
    }

    const rebuiltMerged = rebuildChoiceQuestionSlide(
      context,
      currentSlide,
      mergedBlocks,
      currentSlide.order,
      "Merged adjacent answer/analysis tail blocks when the combined content fit on one slide.",
      typography,
      designProfile,
      options.profile
    );
    if (!rebuiltMerged) {
      continue;
    }

    repaired.splice(slideIndex, 2, rebuiltMerged);
    slideIndex -= 1;
  }

  return repaired.map((slide, slideIndex) => ({ ...slide, order: slideIndex + 1 }));
}
