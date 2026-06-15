import { GenerateRequest } from "../../types";
import { biologyLayoutProfile } from "./biology";
import { chineseLayoutProfile } from "./chinese";
import { chemistryLayoutProfile } from "./chemistry";
import { defaultLayoutProfile } from "./default";
import { englishLayoutProfile } from "./english";
import { humanitiesLayoutProfile, isHumanitiesSubject } from "./humanities";
import { mathLayoutProfile } from "./math";
import { physicsLayoutProfile } from "./physics";
import { LayoutSubjectProfile, PaginationProfile, SemanticChunkProfile } from "./types";

export type { LayoutSubjectProfile, PaginationProfile, SemanticChunkProfile } from "./types";

const subjectProfiles: LayoutSubjectProfile[] = [
  mathLayoutProfile,
  physicsLayoutProfile,
  chemistryLayoutProfile,
  biologyLayoutProfile,
  chineseLayoutProfile,
  englishLayoutProfile,
  humanitiesLayoutProfile,
  defaultLayoutProfile
];

export function resolveLayoutProfile(request: GenerateRequest) {
  return subjectProfiles.find((profile) => profile.matches(request)) ?? defaultLayoutProfile;
}

export function resolvePaginationProfile(request: GenerateRequest): PaginationProfile {
  return resolveLayoutProfile(request).resolve(request);
}

export function isMathProfileSubject(subject?: GenerateRequest["subject"]) {
  return subject === "math";
}

export function isPhysicsProfileSubject(subject?: GenerateRequest["subject"]) {
  return subject === "physics";
}

export function isChineseProfileSubject(subject?: GenerateRequest["subject"]) {
  return subject === "chinese";
}

export function isEnglishProfileSubject(subject?: GenerateRequest["subject"]) {
  return subject === "english";
}

export function isHumanitiesProfileSubject(subject?: GenerateRequest["subject"]) {
  return isHumanitiesSubject(subject);
}

export function isEnglishPaginationProfile(profile: PaginationProfile) {
  return (
    profile === "english" ||
    profile === "english_vocabulary" ||
    profile === "english_extensive_reading" ||
    profile === "english_intensive_reading"
  );
}

export function semanticChunkProfile(profile: PaginationProfile): SemanticChunkProfile {
  if (isEnglishPaginationProfile(profile)) {
    return "english";
  }
  if (profile === "chemistry" || profile === "math" || profile === "chinese") {
    return profile;
  }
  return "default";
}
