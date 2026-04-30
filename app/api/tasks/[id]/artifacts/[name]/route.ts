import { readFile } from "node:fs/promises";
import path from "node:path";
import { NextResponse } from "next/server";
import { AppError, errorCodes } from "../../../../../../lib/errors";
import { getTaskDir } from "../../../../../../lib/storage";

function contentType(fileName: string) {
  const ext = path.extname(fileName).toLowerCase();
  if (ext === ".pptx") {
    return "application/vnd.openxmlformats-officedocument.presentationml.presentation";
  }
  if (ext === ".json") {
    return "application/json; charset=utf-8";
  }
  if (ext === ".ndjson") {
    return "application/x-ndjson; charset=utf-8";
  }
  return "application/octet-stream";
}

export async function GET(_: Request, context: { params: Promise<{ id: string; name: string }> }) {
  try {
    const { id, name } = await context.params;
    const targetPath = path.join(getTaskDir(id), name);
    const file = await readFile(targetPath);
    return new NextResponse(file, {
      headers: {
        "Content-Type": contentType(name),
        "Content-Disposition": `inline; filename="${name}"`
      }
    });
  } catch (error) {
    const appError =
      error instanceof AppError ? error : new AppError(errorCodes.artifactNotFound, "Artifact was not found.", 404, error);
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
