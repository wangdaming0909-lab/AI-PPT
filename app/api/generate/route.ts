import { NextResponse } from "next/server";
import { AppError, errorCodes } from "../../../lib/errors";
import { runGeneration } from "../../../lib/pipeline/generate";

export async function POST(request: Request) {
  try {
    const body = await request.json();
    const response = await runGeneration(body);
    return NextResponse.json(response);
  } catch (error) {
    const appError =
      error instanceof AppError ? error : new AppError(errorCodes.aiGenerationFailed, "Generation failed.", 500, error);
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
