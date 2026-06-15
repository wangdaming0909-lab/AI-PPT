import { GenerateRequest } from "../../types";

export type PaginationProfile =
  | "default"
  | "chemistry"
  | "biology"
  | "math"
  | "physics"
  | "humanities"
  | "chinese"
  | "english"
  | "english_vocabulary"
  | "english_extensive_reading"
  | "english_intensive_reading";

export type SemanticChunkProfile = "default" | "chemistry" | "math" | "chinese" | "english";

export type LayoutSubjectProfile = {
  id: PaginationProfile;
  matches: (request: GenerateRequest) => boolean;
  resolve: (request: GenerateRequest) => PaginationProfile;
};
