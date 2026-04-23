import path from "node:path";
import { NextResponse } from "next/server";
import { AppError, errorCodes } from "../../../../lib/errors";
import { saveUploadedFile } from "../../../../lib/storage";
import { uploadDocumentResponseSchema } from "../../../../lib/types";
import { detectSourceType } from "../../../../lib/utils";

export async function POST(request: Request) {
  try {
    const formData = await request.formData();
    const file = formData.get("file");
    if (!(file instanceof File)) {
      throw new AppError(errorCodes.invalidRequest, "No file was provided.", 400);
    }

    const sourceType = detectSourceType(file.name);
    if (sourceType === "unknown") {
      throw new AppError(errorCodes.unsupportedFileType, "Unsupported file type.", 400, { fileName: file.name });
    }

    const buffer = Buffer.from(await file.arrayBuffer());
    const saved = await saveUploadedFile(file.name, buffer);

    return NextResponse.json(
      uploadDocumentResponseSchema.parse({
        fileId: saved.fileId,
        fileName: file.name,
        sourceType
      })
    );
  } catch (error) {
    const appError =
      error instanceof AppError ? error : new AppError(errorCodes.uploadFailed, "Document upload failed.", 500, error);
    return NextResponse.json(
      {
        error: appError.message,
        code: appError.code,
        details: appError.details
      },
      { status: appError.status }
    );
  }
}
