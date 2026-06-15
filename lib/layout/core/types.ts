import { Placement, TemplateId } from "../../types";

export type TypographyProfile = {
  bodyFontPt: number;
  titleFontPt: number;
  tableFontPt: number;
  captionFontPt: number;
};

export type MergeStats = {
  attempted: number;
  succeeded: number;
  splitDueToFontFloor: number;
  splitDueToVisualMinSize: number;
  splitDueToTrueOverflow: number;
};

export type PaginationReason =
  | "merged_after_visual_scaling"
  | "merged_after_spacing_compaction"
  | "split_due_to_font_floor"
  | "split_due_to_visual_min_size"
  | "split_due_to_true_overflow";

export type ResolvedSlideLayout = {
  templateId: TemplateId;
  placements: Placement[];
  mergeSucceeded: boolean;
  splitReason?: PaginationReason;
  bodyFontPt: number;
  visualScale: number;
};
