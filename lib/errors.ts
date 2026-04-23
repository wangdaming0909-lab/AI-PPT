export class AppError extends Error {
  readonly code: string;
  readonly status: number;
  readonly details?: unknown;

  constructor(code: string, message: string, status = 400, details?: unknown) {
    super(message);
    this.code = code;
    this.status = status;
    this.details = details;
  }
}

export const errorCodes = {
  invalidRequest: "INVALID_REQUEST",
  artifactNotFound: "ARTIFACT_NOT_FOUND",
  unsupportedFileType: "UNSUPPORTED_FILE_TYPE",
  uploadFailed: "UPLOAD_FAILED",
  parseFailed: "PARSE_FAILED",
  layoutFailed: "LAYOUT_FAILED",
  exportFailed: "EXPORT_FAILED",
  aiGenerationFailed: "AI_GENERATION_FAILED",
  invalidModelJson: "INVALID_MODEL_JSON"
} as const;
