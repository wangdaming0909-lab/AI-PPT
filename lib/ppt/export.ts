import { readFile } from "node:fs/promises";
import path from "node:path";
import PptxGenJS from "pptxgenjs";
import sharp from "sharp";
import { AppError, errorCodes } from "../errors";
import { DocumentAsset, DocumentParseResult, LayoutPlan } from "../types";
import { bufferToDataUri } from "../utils";

const SLIDE_WIDTH = 13.333;
const SLIDE_HEIGHT = 7.5;

function scaleFrame(frame: { x: number; y: number; w: number; h: number }) {
  return {
    x: frame.x * SLIDE_WIDTH,
    y: frame.y * SLIDE_HEIGHT,
    w: frame.w * SLIDE_WIDTH,
    h: frame.h * SLIDE_HEIGHT
  };
}

function fileMimeType(filePath: string) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === ".png") return "image/png";
  if (ext === ".jpg" || ext === ".jpeg") return "image/jpeg";
  if (ext === ".svg") return "image/svg+xml";
  if (ext === ".webp") return "image/webp";
  return "application/octet-stream";
}

async function loadImageData(filePath: string) {
  if (filePath.startsWith("data:image/")) {
    return filePath;
  }
  const buffer = await readFile(filePath);
  return bufferToDataUri(buffer, fileMimeType(filePath));
}

async function resolveImageSize(asset: DocumentAsset) {
  if (asset.width && asset.height) {
    return { width: asset.width, height: asset.height };
  }
  if (asset.absolutePath) {
    try {
      const metadata = await sharp(asset.absolutePath).metadata();
      if (metadata.width && metadata.height) {
        return { width: metadata.width, height: metadata.height };
      }
    } catch {
      return undefined;
    }
  }
  return undefined;
}

async function containImageFrame(frame: { x: number; y: number; w: number; h: number }, asset: DocumentAsset) {
  const size = await resolveImageSize(asset);
  if (!size) {
    return frame;
  }
  const imageRatio = size.width / size.height;
  const frameRatio = frame.w / frame.h;
  if (!Number.isFinite(imageRatio) || imageRatio <= 0) {
    return frame;
  }

  if (imageRatio > frameRatio) {
    const h = frame.w / imageRatio;
    return {
      x: frame.x,
      y: frame.y + (frame.h - h) / 2,
      w: frame.w,
      h
    };
  }

  const w = frame.h * imageRatio;
  return {
    x: frame.x + (frame.w - w) / 2,
    y: frame.y,
    w,
    h: frame.h
  };
}

export async function exportLayoutPlanToPptx(params: {
  parseResult: DocumentParseResult;
  layoutPlan: LayoutPlan;
  outputPath: string;
}) {
  try {
    const pptx = new PptxGenJS();
    pptx.layout = "LAYOUT_WIDE";
    pptx.author = "Codex";
    pptx.company = "OpenAI";
    pptx.subject = params.parseResult.title;
    pptx.title = params.parseResult.title;
    const { bodyFontPt, titleFontPt, tableFontPt } = params.layoutPlan.typography;

    for (const slidePlan of params.layoutPlan.slides) {
      const slide = pptx.addSlide();
      slide.background = { color: "F7F4EE" };
      const teacherNotes = slidePlan.teacherNoteIds
        .map((id) => params.parseResult.blocks.find((item) => item.id === id))
        .filter((item): item is NonNullable<typeof item> => Boolean(item))
        .map((block) => block.rawText)
        .filter(Boolean);
      if (teacherNotes.length > 0) {
        slide.addNotes(teacherNotes.join("\n\n"));
      }

      for (const placement of slidePlan.placements) {
        const block = params.parseResult.blocks.find((item) => item.id === placement.blockId);
        if (!block) {
          continue;
        }
        const frame = scaleFrame(placement.frame);
        if (block.editableLevel === "text") {
          const isTitle = block.blockKind === "title";
          const isSubTitle = isTitle && block.headingLevel >= 2;
          const fontSize = isTitle ? (isSubTitle ? Math.max(bodyFontPt + 4, 16) : titleFontPt) : slidePlan.bodyFontPt || bodyFontPt;
          slide.addText(block.rawText, {
            x: frame.x,
            y: frame.y,
            w: frame.w,
            h: frame.h,
            fontFace: "Microsoft YaHei",
            fontSize,
            bold: isTitle && !isSubTitle,
            color: isSubTitle ? "334155" : "1F2A35",
            margin: isSubTitle ? 0.03 : 0.04,
            valign: (isTitle ? "mid" : "top") as never,
            fit: "shrink" as never,
            breakLine: true
          });
          continue;
        }

        if (block.editableLevel === "table" && block.table) {
          const rows = [
            ...(block.table.headers.length ? [block.table.headers.map((header) => ({ text: header }))] : []),
            ...block.table.rows.map((row) => row.map((cell) => ({ text: cell })))
          ];
          slide.addTable(rows, {
            x: frame.x,
            y: frame.y,
            w: frame.w,
            h: frame.h,
            fontFace: "Microsoft YaHei",
            fontSize: tableFontPt,
            border: { type: "solid", color: "C8B8A5", pt: 1 },
            fill: { color: "FFFDF8" },
            color: "1F2A35",
            margin: 0.02
          });
          continue;
        }

        if (block.editableLevel === "bitmap" && block.assetId) {
          const asset = params.parseResult.assets.find((item) => item.id === block.assetId);
          if (asset?.absolutePath) {
            const data = await loadImageData(asset.absolutePath);
            const imageFrame = await containImageFrame(frame, asset);
            slide.addImage({
              data,
              x: imageFrame.x,
              y: imageFrame.y,
              w: imageFrame.w,
              h: imageFrame.h
            });
            continue;
          }
          if (asset?.dataUri) {
            const imageFrame = await containImageFrame(frame, asset);
            slide.addImage({
              data: asset.dataUri,
              x: imageFrame.x,
              y: imageFrame.y,
              w: imageFrame.w,
              h: imageFrame.h
            });
            continue;
          }
        }

        slide.addShape("roundRect", {
          x: frame.x,
          y: frame.y,
          w: frame.w,
          h: frame.h,
          rectRadius: 0.04,
          fill: { color: "FFF8F0" },
          line: { color: "C8B8A5", width: 1 }
        });
        slide.addText(block.rawText || "Unsupported content", {
          x: frame.x + 0.08,
          y: frame.y + 0.08,
          w: Math.max(0.1, frame.w - 0.16),
          h: Math.max(0.1, frame.h - 0.16),
          fontFace: "Microsoft YaHei",
          fontSize: bodyFontPt,
          color: "6A7684",
          fit: "shrink"
        });
      }
    }

    await pptx.writeFile({ fileName: params.outputPath });
  } catch (error) {
    throw new AppError(errorCodes.exportFailed, "Failed to export PPTX.", 500, error);
  }
}
