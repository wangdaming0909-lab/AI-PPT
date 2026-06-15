import { DesignProfile, SourceBlock, TemplateId } from "../../types";
import { ResolvedSlideLayout, TypographyProfile } from "../core/types";
import { LayoutSubjectProfile } from "./types";

export const chemistryLayoutProfile: LayoutSubjectProfile = {
  id: "chemistry",
  matches: (request) => request.subject === "chemistry",
  resolve: () => "chemistry"
};

export function isChemistryFormulaLikeBlock(block?: SourceBlock) {
  if (!block) {
    return false;
  }
  const text = String(block.rawText ?? "").replace(/\s+/g, "");
  return Boolean(
    block.formula?.formulaType === "chemistry" ||
      block.inlineSegments?.some((segment) => segment.kind === "formula" && segment.formula.formulaType === "chemistry") ||
      /(?:[A-Z][a-z]?\d*){2,}|[+＝=→⇌↔]|H2SO4|SO2|SO3|FeS2|CuSO4|CaSO4|BaSO4/.test(text)
  );
}

export function isChemistryTopicOrStageTitle(block?: SourceBlock) {
  if (!block || block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  return block.semanticRole === "topicTitle" || block.semanticRole === "stageTitle" || block.semanticRole === "summaryTitle";
}

export function chemistryTemplateCandidates(blocks: SourceBlock[], candidates: TemplateId[]): TemplateId[] {
  const hasVisual = blocks.some((block) => block.editableLevel === "bitmap" || block.blockKind === "image");
  const hasFormula = blocks.some(isChemistryFormulaLikeBlock);
  const filtered = candidates.filter((template) => template !== "sectionCover" && template !== "summaryBoard");
  const allowed = new Set<TemplateId>(filtered);
  if (hasVisual) {
    const preferred: TemplateId[] = ["twoColumnVisualFocus", "titleThenVisualCompact", "stackedReadingOrderCompact", "titleThenBodyCompact"];
    return preferred.filter((template) => allowed.has(template));
  }
  if (hasFormula) {
    const preferred: TemplateId[] = ["stackedReadingOrderCompact", "titleThenBodyCompact", "practiceBoard"];
    return preferred.filter((template) => allowed.has(template));
  }
  return filtered.length > 0 ? filtered : ["titleThenBodyCompact", "stackedReadingOrderCompact"];
}

export function chemistryGroupCanFit(
  context: {
    chooseTemplate: (blocks: SourceBlock[], designProfile: DesignProfile, suggested?: TemplateId | null) => TemplateId;
    resolveSingleSlideLayout: (
      blocks: SourceBlock[],
      templateId: TemplateId,
      typography: TypographyProfile,
      designProfile: DesignProfile
    ) => ResolvedSlideLayout;
    placementsBottom: (placements: { frame: { y: number; h: number } }[]) => number;
  },
  blocks: SourceBlock[],
  typography: TypographyProfile,
  designProfile: DesignProfile
) {
  const resolved = context.resolveSingleSlideLayout(blocks, context.chooseTemplate(blocks, designProfile), typography, designProfile);
  return resolved.mergeSucceeded && context.placementsBottom(resolved.placements) <= 0.9 && !hasUnsafeChemistryPlacements(resolved.placements, blocks);
}

export function hasUnsafeChemistryPlacements(placements: Array<{ blockId: string; frame: { y: number; h: number } }>, blocks: SourceBlock[]) {
  const blockMap = new Map(blocks.map((block) => [block.id, block]));
  return placements.some((placement) => {
    const block = blockMap.get(placement.blockId);
    if (!block) {
      return false;
    }
    const bottom = placement.frame.y + placement.frame.h;
    if (bottom > 0.92) {
      return true;
    }
    if (block.blockKind !== "title" && placement.frame.h < (isChemistryFormulaLikeBlock(block) ? 0.1 : 0.075)) {
      return true;
    }
    return false;
  });
}
