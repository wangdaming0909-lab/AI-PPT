import { LayoutSubjectProfile } from "./types";

export const biologyLayoutProfile: LayoutSubjectProfile = {
  id: "biology",
  matches: (request) => request.subject === "biology",
  resolve: () => "biology"
};
