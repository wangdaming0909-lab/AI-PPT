import { mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { AppError, errorCodes } from "../errors";
import { GenerationLogEntry } from "../types";
import { safeFileName } from "../utils";

const rootDir = path.join(process.cwd(), "artifacts");
const uploadDir = path.join(rootDir, "uploads");

export function getArtifactsRoot() {
  return rootDir;
}

export function getTaskDir(taskId: string) {
  return path.join(rootDir, taskId);
}

export async function ensureDir(dirPath: string) {
  await mkdir(dirPath, { recursive: true });
}

export async function saveTaskArtifact(taskId: string, fileName: string, content: Buffer | string) {
  const targetDir = getTaskDir(taskId);
  await ensureDir(targetDir);
  const targetPath = path.join(targetDir, fileName);
  await writeFile(targetPath, content);
  return targetPath;
}

export async function saveJsonArtifact(taskId: string, fileName: string, value: unknown) {
  return saveTaskArtifact(taskId, fileName, JSON.stringify(value, null, 2));
}

export async function saveLogs(taskId: string, entries: GenerationLogEntry[]) {
  const content = entries.map((item) => JSON.stringify(item)).join("\n");
  return saveTaskArtifact(taskId, "logs.ndjson", content);
}

export async function saveUploadedFile(fileName: string, content: Buffer) {
  await ensureDir(uploadDir);
  const originalExt = path.extname(fileName).toLowerCase();
  const sanitizedName = safeFileName(fileName);
  const safeName = sanitizedName
    ? sanitizedName.startsWith(".")
      ? `document${sanitizedName}`
      : path.extname(sanitizedName)
        ? sanitizedName
        : originalExt
          ? `${sanitizedName}${originalExt}`
          : sanitizedName
    : originalExt
      ? `document${originalExt}`
      : "document.bin";
  const fileId = `${Date.now()}_${safeName}`;
  const targetPath = path.join(uploadDir, fileId);
  await writeFile(targetPath, content);
  return { fileId, targetPath };
}

export async function loadUploadedFile(fileId: string) {
  const targetPath = path.join(uploadDir, fileId);
  try {
    const content = await readFile(targetPath);
    return { targetPath, content };
  } catch {
    throw new AppError(errorCodes.artifactNotFound, "Uploaded file was not found.", 404, { fileId });
  }
}
