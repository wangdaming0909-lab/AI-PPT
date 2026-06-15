import { LayoutSubjectProfile } from "./types";

export const defaultLayoutProfile: LayoutSubjectProfile = {
  id: "default",
  matches: () => true,
  resolve: () => "default"
};
