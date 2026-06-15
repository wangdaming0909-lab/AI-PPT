import { access, readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { spawnSync } from "node:child_process";
import PptxGenJS from "pptxgenjs";
import sharp from "sharp";
import JSZip from "jszip";
import { AppError, errorCodes } from "../errors";
import { DocumentAsset, DocumentParseResult, Frame, LayoutPlan, Placement } from "../types";
import { bufferToDataUri } from "../utils";

const SLIDE_WIDTH = 13.333;
const SLIDE_HEIGHT = 7.5;
const THEME = {
  bg: "FFFFFF",
  text: "444444",
  muted: "6B7280",
  accent: "E06C35",
  accentSoft: "FFF5EF",
  accentStrong: "E06C35",
  line: "D9E0EA",
  card: "FFFFFF",
  cardWarm: "FFFFFF",
  summary: "FFF5EF",
  deep: "163A6B",
  subtitle: "2D3748"
};

const FONT_FACES = {
  chemistryPreferred: "阿里巴巴普惠体",
  unifiedPreferred: "Microsoft YaHei",
  finalFallback: "Microsoft YaHei",
  body: "Microsoft YaHei"
} as const;

const cachedUnifiedFontFaceBySubject = new Map<string, string>();

const REACTION_SENTENCE_MARKERS = ["请", "思考", "讨论", "说明", "实验", "观察", "学生", "教师", "现象", "原因", "问题", "分析"];
const EXACT_CONDITION_TOKENS = new Set([
  "高温",
  "低温",
  "常温",
  "加热",
  "点燃",
  "催化剂",
  "通电",
  "放电",
  "光照",
  "煅烧",
  "灼烧",
  "燃烧",
  "酶",
  "△",
  "MnO2",
  "V2O5",
  "Pt",
  "Ni",
  "Fe",
  "Cu",
  "Ag",
  "Zn",
  "稀硫酸",
  "浓硫酸",
  "稀盐酸",
  "浓盐酸",
  "氧气",
  "空气",
  "氢气",
  "水蒸气"
]);
const CONDITION_TOKEN_PATTERN =
  /^(高温|低温|常温|加热|点燃|催化剂|通电|放电|光照|煅烧|灼烧|燃烧|酶|△|MnO2|V2O5|Pt|Ni|Fe|Cu|Ag|Zn|浓硫酸|稀硫酸|浓盐酸|稀盐酸|氧气|空气|氢气|水蒸气)$/i;

const ASCII_CONDITION_TOKEN_PATTERN =
  /^(heat|heated|heating|catalyst|catalytic|light|electricity|electrolysis|high-temp|high-temperature|low-temp|low-temperature)$/i;

const DEFAULT_TEXT_INSET_X = 0.08;
const DEFAULT_TEXT_INSET_TOP = 0.06;
const DEFAULT_TEXT_INSET_BOTTOM = 0.05;
const CARD_INSET_X = 0.1;
const CARD_INSET_Y = 0.06;
const CHEMISTRY_THEME = {
  bgWash: "F6FBF8",
  mint: "DFF3EA",
  mintLine: "A8D8C6",
  teal: "16896F",
  blue: "1F6B8F",
  amber: "F4B04F",
  card: "FFFFFF",
  cardLine: "CFE7DD",
  mutedLine: "E2EFEA"
};

const BLUE_SUBJECT_THEME = {
  labelFill: "EEF2FF",
  labelLine: "C7D2FE",
  labelText: "3346A3",
  navFill: "F4F7FF",
  navLine: "CBD7FF",
  navActiveFill: "3346A3",
  navActiveText: "FFFFFF",
  navInactiveText: "253B78",
  pageText: "253B78",
  divider: "D9E0EA"
} as const;

type RenderFrame = {
  x: number;
  y: number;
  w: number;
  h: number;
};

type InlineFormula = {
  sourceFormat: "omml";
  ommlXml: string;
  textFallback: string;
  displayMode: "inline" | "block";
  formulaType: "math" | "chemistry";
};

type InlineSegment =
  | { kind: "text"; text: string; underline?: boolean; blankLine?: boolean }
  | {
      kind: "formula";
      text: string;
      formula: InlineFormula;
    }
  | {
      kind: "image";
      text: string;
      assetId: string;
      width?: number;
      height?: number;
    };

type FormulaExportTarget = {
  slideOrder: number;
  blockId: string;
  objectName: string;
  paragraphXml: string;
  frame?: RenderFrame;
};

type ContentFrameOptions = {
  isTitle: boolean;
  isSubTitle: boolean;
  designProfile: LayoutPlan["designProfile"];
  fontSize: number;
  margin: number;
  chemistryMode: boolean;
  regionId: string;
};

type TeachingStageBadge = "导" | "思" | "议" | "展" | "评" | "检" | "用";

export type ChemistryReactionLayout = {
  reactants: string;
  arrowType: "->" | "<->" | "=";
  products: string;
  conditionsTop: string[];
  suffixText: string;
};

function clamp(value: number, min: number, max: number) {
  return Math.min(max, Math.max(min, value));
}

function escapeXml(value: string) {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function scaleFrame(frame: Frame): RenderFrame {
  return {
    x: frame.x * SLIDE_WIDTH,
    y: frame.y * SLIDE_HEIGHT,
    w: frame.w * SLIDE_WIDTH,
    h: frame.h * SLIDE_HEIGHT
  };
}


function applyChemistryExportContentSafeArea(frame: RenderFrame, params: { chemistryMode: boolean; templateId: string; isTitle: boolean }) {
  if (!params.chemistryMode || params.templateId === "sectionCover") {
    return frame;
  }
  const minY = params.isTitle ? 0.98 : 1.08;
  if (frame.y >= minY) {
    return frame;
  }
  const availableShift = Math.max(0, SLIDE_HEIGHT - 0.42 - (frame.y + frame.h));
  const shift = Math.min(minY - frame.y, availableShift);
  if (shift <= 0) {
    return frame;
  }
  return {
    ...frame,
    y: frame.y + shift
  };
}

function computeChemistryExportVerticalShift(
  placements: Placement[],
  blocksById: Map<string, { blockKind: string }>,
  params: { chemistryMode: boolean; templateId: string }
) {
  if (!params.chemistryMode || params.templateId === "sectionCover") {
    return 0;
  }

  const titlePlacements = placements.filter((placement) => blocksById.get(placement.blockId)?.blockKind === "title");
  const anchorPlacements = titlePlacements.length > 0 ? titlePlacements : placements;
  if (anchorPlacements.length === 0) {
    return 0;
  }

  const minY = Math.min(...anchorPlacements.map((placement) => scaleFrame(placement.frame).y));
  const targetMinY = titlePlacements.length > 0 ? 0.98 : 1.08;
  return Math.max(0, targetMinY - minY);
}

function buildFormulaObjectName(slideOrder: number, blockId: string) {
  return `FORMULA_${slideOrder}_${blockId}`;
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

async function containImageFrame(frame: RenderFrame, asset: DocumentAsset) {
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

function addSlideChrome(slide: PptxGenJS.Slide, order: number, titleFontFace: string, subjectLabel = "课堂学习") {
  slide.background = { color: THEME.bg };
  slide.addShape("rect", {
    x: 0,
    y: 0,
    w: SLIDE_WIDTH,
    h: SLIDE_HEIGHT,
    line: { color: THEME.bg, width: 0 },
    fill: { color: THEME.bg }
  });
  slide.addShape("roundRect", {
    x: 0.55,
    y: 0.28,
    w: 2.1,
    h: 0.38,
    rectRadius: 0.08,
    line: { color: THEME.accentSoft, width: 0 },
    fill: { color: THEME.accentSoft }
  });
  slide.addText(subjectLabel, {
    x: 0.72,
    y: 0.36,
    w: 1.2,
    h: 0.2,
    fontFace: titleFontFace,
    fontSize: 10,
    color: THEME.accent,
    bold: true,
    margin: 0
  });
  slide.addText(String(order).padStart(2, "0"), {
    x: 12.15,
    y: 0.32,
    w: 0.6,
    h: 0.24,
        fontFace: titleFontFace,
    fontSize: 12,
    color: THEME.deep,
    bold: true,
    align: "right",
    margin: 0
  });
  slide.addShape("line", {
    x: 0.72,
    y: 0.78,
    w: 11.5,
    h: 0,
    line: { color: THEME.line, width: 1 }
  });
}

function mathSlideKindFromWarnings(warnings: string[]) {
  const marker = warnings.find((warning) => warning.startsWith("Math slide kind: "));
  if (!marker) {
    return undefined;
  }
  const kind = marker.slice("Math slide kind: ".length).trim();
  return kind === "cover" || kind === "front_matter" || kind === "content" ? kind : undefined;
}

function mathTeachingStageFromWarnings(warnings: string[]) {
  const marker = warnings.find((warning) => warning.startsWith("Math teaching stage: "));
  if (!marker) {
    return undefined;
  }
  const stage = marker.slice("Math teaching stage: ".length).trim();
  return ["导", "思", "议", "展", "评", "检", "用"].includes(stage) ? (stage as TeachingStageBadge) : undefined;
}

const MATH_DIVIDER_Y = 0.78;
const MATH_TITLE_SAFE_TOP = MATH_DIVIDER_Y + 0.18;
const MATH_BODY_SAFE_TOP = MATH_DIVIDER_Y + 0.12;
const MATH_STAGE_BADGE_TITLE_SAFE_TOP = MATH_DIVIDER_Y + 0.12;
const MATH_STAGE_BADGE_BODY_SAFE_TOP = MATH_DIVIDER_Y + 0.1;

function addMathSlideChrome(
  slide: PptxGenJS.Slide,
  order: number,
  titleFontFace: string,
  kind: "cover" | "front_matter" | "content" | undefined
) {
  slide.background = { color: THEME.bg };
  slide.addShape("rect", {
    x: 0,
    y: 0,
    w: SLIDE_WIDTH,
    h: SLIDE_HEIGHT,
    line: { color: THEME.bg, width: 0 },
    fill: { color: THEME.bg }
  });
  slide.addShape("roundRect", {
    x: 0.55,
    y: 0.28,
    w: 2.1,
    h: 0.38,
    rectRadius: 0.08,
    line: { color: BLUE_SUBJECT_THEME.labelLine, width: 0.8 },
    fill: { color: BLUE_SUBJECT_THEME.labelFill }
  });
  slide.addText("Math", {
    x: 0.72,
    y: 0.36,
    w: 1.2,
    h: 0.2,
    fontFace: titleFontFace,
    fontSize: 10,
    color: BLUE_SUBJECT_THEME.labelText,
    bold: true,
    margin: 0
  });
  slide.addText(String(order).padStart(2, "0"), {
    x: 12.15,
    y: 0.32,
    w: 0.6,
    h: 0.24,
    fontFace: titleFontFace,
    fontSize: 12,
    color: BLUE_SUBJECT_THEME.pageText,
    bold: true,
    align: "right",
    margin: 0
  });
  if (kind !== "cover") {
    slide.addShape("line", {
      x: 0.72,
      y: MATH_DIVIDER_Y,
      w: 11.5,
      h: 0,
      line: { color: BLUE_SUBJECT_THEME.divider, width: 1 }
    });
  }
}

function addEnglishSlideChrome(slide: PptxGenJS.Slide, order: number, titleFontFace: string) {
  slide.background = { color: THEME.bg };
  slide.addShape("rect", {
    x: 0,
    y: 0,
    w: SLIDE_WIDTH,
    h: SLIDE_HEIGHT,
    line: { color: THEME.bg, width: 0 },
    fill: { color: THEME.bg }
  });
  slide.addShape("roundRect", {
    x: 0.55,
    y: 0.28,
    w: 2.1,
    h: 0.38,
    rectRadius: 0.08,
    line: { color: BLUE_SUBJECT_THEME.labelLine, width: 0.8 },
    fill: { color: BLUE_SUBJECT_THEME.labelFill }
  });
  slide.addText("English", {
    x: 0.72,
    y: 0.36,
    w: 1.2,
    h: 0.2,
    fontFace: titleFontFace,
    fontSize: 10,
    color: BLUE_SUBJECT_THEME.labelText,
    bold: true,
    margin: 0
  });
  slide.addText(String(order).padStart(2, "0"), {
    x: 12.15,
    y: 0.32,
    w: 0.6,
    h: 0.24,
    fontFace: titleFontFace,
    fontSize: 12,
    color: BLUE_SUBJECT_THEME.pageText,
    bold: true,
    align: "right",
    margin: 0
  });
  slide.addShape("line", {
    x: 0.72,
    y: 0.78,
    w: 11.5,
    h: 0,
    line: { color: BLUE_SUBJECT_THEME.divider, width: 1 }
  });
}

function isMathFrontMatterTitleText(text: string) {
  return /^(?:【)?(?:课程标准|学习目标|重点难点|教学目标|核心素养)(?:】)?$/.test(String(text ?? "").replace(/\s+/g, ""));
}

function addChemistrySlideChrome(slide: PptxGenJS.Slide, order: number, titleFontFace: string) {
  slide.background = { color: THEME.bg };
  slide.addShape("rect", {
    x: 0,
    y: 0,
    w: SLIDE_WIDTH,
    h: SLIDE_HEIGHT,
    line: { color: THEME.bg, width: 0 },
    fill: { color: THEME.bg }
  });
  slide.addShape("roundRect", {
    x: 0.55,
    y: 0.28,
    w: 2.1,
    h: 0.38,
    rectRadius: 0.08,
    line: { color: BLUE_SUBJECT_THEME.labelLine, width: 0.8 },
    fill: { color: BLUE_SUBJECT_THEME.labelFill }
  });
  slide.addText("Chemistry", {
    x: 0.72,
    y: 0.36,
    w: 1.45,
    h: 0.2,
    fontFace: titleFontFace,
    fontSize: 10,
    color: BLUE_SUBJECT_THEME.labelText,
    bold: true,
    margin: 0
  });
  slide.addText(String(order).padStart(2, "0"), {
    x: 12.15,
    y: 0.32,
    w: 0.6,
    h: 0.24,
    fontFace: titleFontFace,
    fontSize: 12,
    color: BLUE_SUBJECT_THEME.pageText,
    bold: true,
    align: "right",
    margin: 0
  });
  slide.addShape("line", {
    x: 0.72,
    y: MATH_DIVIDER_Y,
    w: 11.5,
    h: 0,
    line: { color: BLUE_SUBJECT_THEME.divider, width: 1 }
  });
}

function addTeachingStageBadge(
  slide: PptxGenJS.Slide,
  stage: TeachingStageBadge,
  titleFontFace: string,
  theme: "default" | "chemistry" | "blue"
) {
  const stages: TeachingStageBadge[] = ["导", "思", "议", "展", "评", "检", "用"];
  const isChemistry = theme === "chemistry";
  const isBlue = theme === "blue" || isChemistry;
  const navX = 2.58;
  const navY = 0.28;
  const itemW = isBlue ? 0.7 : 0.7;
  const itemH = 0.38;
  const totalW = itemW * stages.length;
  const activeFill = isBlue ? BLUE_SUBJECT_THEME.navActiveFill : THEME.accent;
  const activeText = "FFFFFF";
  const inactiveFill = isBlue ? BLUE_SUBJECT_THEME.navFill : THEME.accentSoft;
  const inactiveLine = isBlue ? BLUE_SUBJECT_THEME.navLine : "F1D8C7";
  const inactiveText = isBlue ? BLUE_SUBJECT_THEME.navInactiveText : THEME.accent;
  const activeIndex = Math.max(0, stages.indexOf(stage));

  slide.addShape("roundRect", {
    x: navX,
    y: navY,
    w: totalW,
    h: itemH,
    rectRadius: 0.06,
    line: { color: inactiveLine, width: 0.8 },
    fill: { color: inactiveFill }
  });

  slide.addShape("rect", {
    x: navX + activeIndex * itemW,
    y: navY,
    w: itemW,
    h: itemH,
    line: { color: activeFill, width: 0 },
    fill: { color: activeFill }
  });

  stages.forEach((item, index) => {
    const active = item === stage;
    const x = navX + index * itemW;
    if (index > 0) {
      slide.addShape("line", {
        x,
        y: navY + 0.02,
        w: 0,
        h: itemH - 0.04,
        line: { color: inactiveLine, width: 0.8 }
      });
    }
    slide.addText(item, {
      x,
      y: navY + 0.085,
      w: itemW,
      h: 0.16,
      fontFace: titleFontFace,
      fontSize: 12,
      bold: active,
      align: "center",
      color: active ? activeText : inactiveText,
      margin: 0,
      breakLine: false,
      fit: "shrink"
    });
  });
}

function addTemplateBackdrop(slide: PptxGenJS.Slide, templateId: LayoutPlan["slides"][number]["templateId"], chemistryMode = false) {
  if (chemistryMode) {
    addChemistryTemplateBackdrop(slide, templateId);
    return;
  }
  if (templateId === "sectionCover") {
    slide.addShape("roundRect", {
      x: 0.74,
      y: 1.02,
      w: 11.85,
      h: 1.2,
      rectRadius: 0.08,
      line: { color: "E7EDF5", width: 1 },
      fill: { color: "F8FAFD" }
    });
    slide.addShape("rect", {
      x: 0.74,
      y: 1.02,
      w: 0.12,
      h: 1.2,
      line: { color: THEME.accent, width: 0 },
      fill: { color: THEME.accent }
    });
    slide.addShape("ellipse", {
      x: 11.25,
      y: 0.9,
      w: 0.9,
      h: 0.9,
      line: { color: "F6E6DB", width: 0 },
      fill: { color: "FDF3EC" }
    });
    return;
  }

  if (templateId === "objectiveCards") {
    slide.addShape("rect", {
      x: 0.74,
      y: 1.05,
      w: 11.85,
      h: 0.04,
      line: { color: "E7EDF5", width: 0 },
      fill: { color: "E7EDF5" }
    });
    return;
  }

  if (templateId === "practiceBoard") {
    slide.addShape("roundRect", {
      x: 9.45,
      y: 1.04,
      w: 2.55,
      h: 5.75,
      rectRadius: 0.08,
      line: { color: "E9EEF5", width: 1 },
      fill: { color: "FAFCFF" }
    });
    return;
  }

  if (templateId === "summaryBoard") {
    slide.addShape("roundRect", {
      x: 0.84,
      y: 5.95,
      w: 4.2,
      h: 0.42,
      rectRadius: 0.08,
      line: { color: "F6E6DB", width: 0 },
      fill: { color: "FDF4ED" }
    });
    return;
  }

  if (templateId === "tableFocus") {
    slide.addShape("roundRect", {
      x: 0.74,
      y: 1.1,
      w: 1.1,
      h: 5.65,
      rectRadius: 0.06,
      line: { color: "EEF3F8", width: 0 },
      fill: { color: "FAFCFF" }
    });
  }
}

function addChemistryTemplateBackdrop(slide: PptxGenJS.Slide, templateId: LayoutPlan["slides"][number]["templateId"]) {
  if (templateId === "sectionCover") {
    slide.addShape("roundRect", {
      x: 0.74,
      y: 1.02,
      w: 11.85,
      h: 1.18,
      rectRadius: 0.06,
      line: { color: CHEMISTRY_THEME.cardLine, width: 1 },
      fill: { color: CHEMISTRY_THEME.bgWash }
    });
    slide.addShape("rect", {
      x: 0.74,
      y: 1.02,
      w: 0.09,
      h: 1.18,
      line: { color: CHEMISTRY_THEME.teal, width: 0 },
      fill: { color: CHEMISTRY_THEME.teal }
    });
    return;
  }

  if (templateId === "objectiveCards") {
    slide.addShape("rect", {
      x: 0.74,
      y: 1.05,
      w: 11.85,
      h: 0.026,
      line: { color: CHEMISTRY_THEME.mintLine, width: 0 },
      fill: { color: CHEMISTRY_THEME.mintLine }
    });
    return;
  }

  if (templateId === "practiceBoard") {
    slide.addShape("roundRect", {
      x: 9.42,
      y: 1.04,
      w: 2.6,
      h: 5.75,
      rectRadius: 0.05,
      line: { color: CHEMISTRY_THEME.cardLine, width: 1 },
      fill: { color: "F8FCFA" }
    });
    return;
  }

  if (templateId === "summaryBoard") {
    slide.addShape("roundRect", {
      x: 0.84,
      y: 5.95,
      w: 4.2,
      h: 0.42,
      rectRadius: 0.05,
      line: { color: CHEMISTRY_THEME.cardLine, width: 0 },
      fill: { color: CHEMISTRY_THEME.mint }
    });
    return;
  }

  if (templateId === "tableFocus") {
    slide.addShape("roundRect", {
      x: 0.74,
      y: 1.1,
      w: 1.1,
      h: 5.65,
      rectRadius: 0.04,
      line: { color: CHEMISTRY_THEME.mutedLine, width: 0 },
      fill: { color: "F8FCFA" }
    });
  }
}

function fillForRegion(regionId: string, templateId: string) {
  if (templateId === "summaryBoard" && regionId.includes("summary_highlight")) {
    return THEME.summary;
  }
  if (templateId === "objectiveCards" && regionId.includes("objective_row")) {
    return regionId.endsWith("_1") ? THEME.accentSoft : THEME.card;
  }
  if (regionId.includes("highlight")) {
    return THEME.accentSoft;
  }
  if (regionId.includes("card") || regionId.includes("prompt") || regionId.includes("answer")) {
    return THEME.cardWarm;
  }
  return THEME.card;
}

function chemistryFillForRegion(regionId: string, templateId: string) {
  if (templateId === "summaryBoard" && regionId.includes("summary_highlight")) {
    return "EAF7F1";
  }
  if (templateId === "objectiveCards" && regionId.includes("objective_row")) {
    return regionId.endsWith("_1") ? "E7F6EF" : CHEMISTRY_THEME.card;
  }
  if (regionId.includes("prompt")) {
    return "F7FBFF";
  }
  if (regionId.includes("answer")) {
    return "F5FBF8";
  }
  if (regionId.includes("table_side")) {
    return "F8FCFA";
  }
  if (regionId.includes("highlight")) {
    return "E7F6EF";
  }
  return CHEMISTRY_THEME.card;
}

function shouldDrawRegionCard(templateId: string, regionId: string) {
  if (regionId.includes("title") || regionId.includes("visual")) {
    return false;
  }

  switch (templateId) {
    case "objectiveCards":
      return regionId.includes("objective_row");
    case "practiceBoard":
      return regionId.includes("practice_prompt") || regionId.includes("practice_answer");
    case "summaryBoard":
      return regionId.includes("summary_highlight");
    case "tableFocus":
      return regionId.includes("table_side");
    default:
      return false;
  }
}

function drawRegionCard(slide: PptxGenJS.Slide, frame: RenderFrame, regionId: string, templateId: string, chemistryMode = false) {
  if (!shouldDrawRegionCard(templateId, regionId)) {
    return;
  }
  const isObjective = templateId === "objectiveCards" && regionId.includes("objective_row");
  const isPracticePrompt = templateId === "practiceBoard" && regionId.includes("practice_prompt");
  const isPracticeAnswer = templateId === "practiceBoard" && regionId.includes("practice_answer");
  const isSummary = templateId === "summaryBoard" && regionId.includes("summary_highlight");
  const isTableSide = templateId === "tableFocus" && regionId.includes("table_side");
  slide.addShape("roundRect", {
    x: frame.x,
    y: frame.y,
    w: frame.w,
    h: frame.h,
    rectRadius: chemistryMode ? 0.04 : isObjective ? 0.05 : 0.08,
    line: {
      color: chemistryMode
        ? isPracticePrompt
          ? CHEMISTRY_THEME.blue
          : isPracticeAnswer || isSummary || isObjective
            ? CHEMISTRY_THEME.teal
            : isTableSide
              ? CHEMISTRY_THEME.mintLine
              : CHEMISTRY_THEME.cardLine
        : isObjective
          ? regionId.endsWith("_1")
            ? THEME.accent
            : "E7EDF5"
          : isPracticePrompt
            ? THEME.deep
            : isPracticeAnswer || isSummary
              ? THEME.accent
              : isTableSide
                ? "B9C8DA"
                : THEME.line,
      width: chemistryMode ? 0.85 : isObjective ? 0.8 : isPracticePrompt || isPracticeAnswer || isSummary ? 1.15 : 1
    },
    fill: { color: chemistryMode ? chemistryFillForRegion(regionId, templateId) : fillForRegion(regionId, templateId) }
  });

  if (isPracticePrompt || isPracticeAnswer || isSummary) {
    slide.addShape("rect", {
      x: frame.x,
      y: frame.y,
      w: chemistryMode ? 0.045 : 0.08,
      h: frame.h,
      line: { color: chemistryMode ? (isPracticePrompt ? CHEMISTRY_THEME.blue : CHEMISTRY_THEME.teal) : isPracticePrompt ? THEME.deep : THEME.accent, width: 0 },
      fill: { color: chemistryMode ? (isPracticePrompt ? CHEMISTRY_THEME.blue : CHEMISTRY_THEME.teal) : isPracticePrompt ? THEME.deep : THEME.accent }
    });
  }

  if (chemistryMode && isObjective) {
    slide.addShape("rect", {
      x: frame.x,
      y: frame.y + frame.h - 0.03,
      w: frame.w,
      h: 0.018,
      line: { color: CHEMISTRY_THEME.mintLine, width: 0 },
      fill: { color: CHEMISTRY_THEME.mintLine }
    });
  }
}

function drawTitleDecoration(params: {
  slide: PptxGenJS.Slide;
  frame: RenderFrame;
  templateId: LayoutPlan["slides"][number]["templateId"];
  isSubTitle: boolean;
  chemistryMode?: boolean;
  mathMode?: boolean;
}) {
  const accentColor = params.chemistryMode
    ? (params.isSubTitle ? CHEMISTRY_THEME.blue : CHEMISTRY_THEME.teal)
    : params.mathMode
      ? THEME.deep
      : params.isSubTitle
        ? THEME.deep
        : THEME.accent;
  const barHeight = Math.min(Math.max(params.frame.h - 0.1, 0.2), params.isSubTitle ? 0.26 : 0.38);
  const barY = params.frame.y + Math.max(0.03, (params.frame.h - barHeight) / 2);
  const barX = Math.max(0.62, params.frame.x - 0.1);
  params.slide.addShape("roundRect", {
    x: barX,
    y: barY,
    w: params.isSubTitle ? 0.045 : 0.06,
    h: barHeight,
    rectRadius: 0.02,
    line: { color: accentColor, width: 0 },
    fill: { color: accentColor }
  });
  if (params.chemistryMode && !params.isSubTitle) {
    params.slide.addShape("rect", {
      x: params.frame.x,
      y: params.frame.y + params.frame.h + 0.065,
      w: Math.min(params.frame.w, 8.8),
      h: 0.018,
      line: { color: CHEMISTRY_THEME.mintLine, width: 0 },
      fill: { color: CHEMISTRY_THEME.mintLine }
    });
  }
}

async function isWindowsFontInstalled(fontName: string) {
  const fontsDir = process.env.WINDIR ? path.join(process.env.WINDIR, "Fonts") : "C:\\Windows\\Fonts";
  try {
    await access(fontsDir);
  } catch {
    return false;
  }

  const powershellCheck = spawnSync(
    "powershell",
    [
      "-NoProfile",
      "-Command",
      `$fonts = New-Object -ComObject Shell.Application; $folder = $fonts.Namespace('${fontsDir.replace(/'/g, "''")}'); if(-not $folder){ exit 1 }; $found = $false; foreach($item in $folder.Items()){ if(($item.Name -like '*${fontName.replace(/'/g, "''")}*')){ $found = $true; break } }; if($found){ Write-Output 'yes' }`
    ],
    { encoding: "utf8", windowsHide: true }
  );

  return powershellCheck.status === 0 && String(powershellCheck.stdout ?? "").trim().toLowerCase() === "yes";
}

async function resolveUnifiedFontFace(subject?: string) {
  const cacheKey = subject || "default";
  const cached = cachedUnifiedFontFaceBySubject.get(cacheKey);
  if (cached) {
    return cached;
  }

  const preferredFontFace = subject === "chemistry" ? FONT_FACES.chemistryPreferred : FONT_FACES.unifiedPreferred;
  cachedUnifiedFontFaceBySubject.set(cacheKey, preferredFontFace);
  return preferredFontFace;
}

function fontFaceForPlainText(_text: string, _role: "title" | "body" | "meta", unifiedFontFace: string) {
  return unifiedFontFace;
}

function enforceBodyFontSizeFloor(fontSize: number) {
  return Math.max(24, fontSize);
}

function enforceTitleFontSizeFloor(fontSize: number, bodyFontSize: number) {
  return Math.max(fontSize, bodyFontSize, 24);
}

function shouldUseChemistryRunsForText(params: {
  text: string;
  chemistryMode: boolean;
  hasNativeFormula: boolean;
  isTitle: boolean;
  inlineSegments?: InlineSegment[];
}) {
  if (!params.chemistryMode || params.hasNativeFormula || params.isTitle) {
    return false;
  }

  if (params.inlineSegments?.some((segment) => segment.kind === "formula")) {
    return true;
  }

  const normalized = normalizeReactionText(params.text);
  if (!normalized) {
    return false;
  }

  const reactionArrow = /(?:->|<->|↑|↓|△)/.test(normalized);
  const chargedIon = /(?:^|[\s(,，;；])(?:[A-Z][a-z]?(?:\d+)?(?:\^\d*[+-]|[+-])|(?:[A-Z][a-z]?\d*){2,}(?:\^\d*[+-]|[+-]))(?=$|[\s).,，。;；])/u.test(normalized);
  const formulaLikeTokens = normalized.match(/(?:[A-Z][a-z]?\d*)+/g) ?? [];
  const chemistryTokens = formulaLikeTokens.filter((token) => {
    if (/^[Pp]\d+$/u.test(token)) {
      return false;
    }
    if (!/(?:[A-Z][a-z]?\d*){2,}/u.test(token)) {
      return false;
    }
    return /\d/.test(token) || /[A-Z].*[A-Z]/u.test(token);
  });
  const operatorLinkedFormula =
    chemistryTokens.length >= 2 && /(?:=|\+)/.test(normalized);
  const denseFormulaSentence =
    chemistryTokens.length >= 2 &&
    chemistryTokens.join("").length >= Math.max(6, Math.floor(normalized.length * 0.22));

  return reactionArrow || chargedIon || operatorLinkedFormula || denseFormulaSentence;
}

function isBoldForTextRole(params: { isTitle: boolean; isSubTitle: boolean; isHighlight: boolean }) {
  return params.isTitle || params.isSubTitle || params.isHighlight;
}

function textColorForRole(params: { isTitle: boolean; isSubTitle: boolean; isHighlight: boolean }) {
  if (params.isTitle) {
    return THEME.deep;
  }
  if (params.isSubTitle) {
    return THEME.subtitle;
  }
  if (params.isHighlight) {
    return THEME.accent;
  }
  return THEME.text;
}

export function normalizeReactionText(text: string) {
  return String(text ?? "")
    .replace(/\u21cc|\u2194/g, "<->")
    .replace(/\u2192/g, "->")
    .replace(/=>/g, "->")
    .replace(/\s+/g, " ")
    .trim();
}

function isChemistrySubject(layoutPlan: LayoutPlan) {
  return (layoutPlan as LayoutPlan & { subject?: string }).subject === "chemistry";
}

function isBiologySubject(layoutPlan: LayoutPlan) {
  return (layoutPlan as LayoutPlan & { subject?: string }).subject === "biology";
}

function resolveStageBadgeTheme(layoutPlan: LayoutPlan): "default" | "chemistry" | "blue" {
  const subject = (layoutPlan as LayoutPlan & { subject?: string }).subject;
  if (subject === "chemistry") return "chemistry";
  if (subject === "math" || subject === "english") return "blue";
  return "default";
}

function resolveSubjectLabel(layoutPlan: LayoutPlan) {
  const subject = (layoutPlan as LayoutPlan & { subject?: string }).subject;
  switch (subject) {
    case "math":
      return "Math";
    case "english":
      return "English";
    case "chemistry":
      return "化学";
    case "physics":
      return "物理";
    case "biology":
      return "生物";
    case "history":
      return "历史";
    case "geography":
      return "地理";
    case "politics":
      return "政治";
    default:
      return "课堂学习";
  }
}

function normalizeStageDetectionText(text: string) {
  return String(text ?? "")
    .replace(/\s+/g, "")
    .replace(/[“”"「」『』【】\[\]（）()]/g, "")
    .trim();
}

function detectTeachingStageFromText(text: string): TeachingStageBadge | undefined {
  const normalized = normalizeStageDetectionText(text);
  if (!normalized) {
    return undefined;
  }

  if (/讲评|评\d+[:：]?/.test(normalized)) {
    return "评";
  }

  const explicit = normalized.match(/[一二三四五六七八九十\d]+[、.．]?(导|思|议|展|评|检|用)环节/);
  if (explicit?.[1]) {
    return explicit[1] as TeachingStageBadge;
  }

  const quoted = normalized.match(/[导思议展评检用]环节/);
  if (quoted?.[0]) {
    return quoted[0][0] as TeachingStageBadge;
  }

  const bracketed = normalized.match(/(?:^|[一二三四五六七八九十\d、.．])([导思议展评检用])(?:$|环节|设计|[:：])/);
  if (bracketed?.[1]) {
    return bracketed[1] as TeachingStageBadge;
  }

  return undefined;
}

function detectTeachingStageFromBlock(block?: DocumentParseResult["blocks"][number]): TeachingStageBadge | undefined {
  if (!block || block.visibility !== "student") {
    return undefined;
  }

  const fromText = detectTeachingStageFromText(block.rawText);
  if (fromText) {
    return fromText;
  }

  switch (block.groupHint) {
    case "guide":
      return "导";
    case "think":
      return "思";
    case "discuss":
      return "议";
    case "present":
      return "展";
    case "evaluate":
      return "评";
    case "check":
      return "检";
    case "assessment":
      return "用";
    default:
      return undefined;
  }
}

function slideStageCandidateText(slidePlan: LayoutPlan["slides"][number], parseResult: DocumentParseResult) {
  const blockText = slidePlan.placements
    .map((placement) => parseResult.blocks.find((block) => block.id === placement.blockId)?.rawText ?? "")
    .filter(Boolean)
    .join(" ");
  return [slidePlan.title, blockText].filter(Boolean).join(" ");
}

function resolveTeachingStageBadges(layoutPlan: LayoutPlan, parseResult: DocumentParseResult) {
  const badges = new Map<string, TeachingStageBadge>();
  const subject = (layoutPlan as LayoutPlan & { subject?: string }).subject;
  let currentStage: TeachingStageBadge | undefined = subject === "math" ? "导" : undefined;
  const orderedSlides = [...layoutPlan.slides].sort((left, right) => left.order - right.order);
  for (const slide of orderedSlides) {
    const mathWarningStage = subject === "math" ? mathTeachingStageFromWarnings(slide.warnings ?? []) : undefined;
    const slideBlocks = slide.placements
      .map((placement) => parseResult.blocks.find((block) => block.id === placement.blockId))
      .filter((block): block is NonNullable<typeof block> => Boolean(block));
    const detectedStage =
      mathWarningStage ??
      slideBlocks.map((block) => detectTeachingStageFromBlock(block)).find((stage): stage is TeachingStageBadge => Boolean(stage)) ??
      detectTeachingStageFromText(slideStageCandidateText(slide, parseResult));
    if (detectedStage) {
      currentStage = detectedStage;
    }
    if (currentStage) {
      badges.set(slide.slideId, currentStage);
    }
  }
  return badges;
}

function stripWrappingBrackets(text: string) {
  let value = String(text ?? "").trim();
  while (
    (value.startsWith("(") && value.endsWith(")")) ||
    (value.startsWith("（") && value.endsWith("）")) ||
    (value.startsWith("[") && value.endsWith("]"))
  ) {
    value = value.slice(1, -1).trim();
  }
  return value;
}

function isConditionToken(token: string) {
  const normalized = stripWrappingBrackets(token);
  if (!normalized || normalized.length > 16) {
    return false;
  }
  if (EXACT_CONDITION_TOKENS.has(normalized) || CONDITION_TOKEN_PATTERN.test(normalized) || ASCII_CONDITION_TOKEN_PATTERN.test(normalized)) {
    return true;
  }
  if (/^(浓|稀|过量|少量|足量|适量|酸性|碱性|饱和|新制|无水|湿润|工业条件|酒精灯加热)$/.test(normalized)) {
    return true;
  }
  if (/(溶液|硫酸|盐酸|硝酸|氧化|粉末|铜片|铁粉|酒精|空气|氧气|氢气|水蒸气)$/.test(normalized)) {
    return true;
  }
  if (/^(?:[A-Z][a-z]?\d*){1,6}$/.test(normalized)) {
    return true;
  }
  return false;
}

function isGenericFormulaConditionToken(token: string) {
  const normalized = stripWrappingBrackets(token);
  return /^(?:[A-Z][a-z]?\d*){1,6}$/.test(normalized) && !EXACT_CONDITION_TOKENS.has(normalized);
}

function parseConditionTokenList(text: string) {
  const normalized = stripWrappingBrackets(normalizeReactionText(text).replace(/[;；。]$/g, ""));
  if (!normalized || normalized.length > 28) {
    return undefined;
  }

  const tokens = normalized
    .split(/(?:[、/+，,]+|\s+)/)
    .map((token) => stripWrappingBrackets(token))
    .filter(Boolean);

  if (!tokens.length || tokens.some((token) => !isConditionToken(token))) {
    return undefined;
  }

  if (tokens.length > 1 && tokens.some((token) => isGenericFormulaConditionToken(token))) {
    return undefined;
  }

  return tokens;
}

function extractTrailingConditionTokens(text: string) {
  const normalized = String(text ?? "").trim();
  if (!normalized) {
    return { base: "", conditions: [] as string[] };
  }

  const parts = normalized.split(/\s+/);
  for (let start = 1; start < parts.length; start += 1) {
    const candidate = parts.slice(start).join(" ");
    const conditions = parseConditionTokenList(candidate);
    if (conditions) {
      return {
        base: parts.slice(0, start).join(" ").trim(),
        conditions
      };
    }
  }

  const bracketMatch = normalized.match(/^(.*?)(?:\(|（)([^()（）]{1,28})(?:\)|）)$/);
  if (bracketMatch) {
    const conditions = parseConditionTokenList(bracketMatch[2]);
    if (conditions) {
      return { base: bracketMatch[1].trim(), conditions };
    }
  }

  return { base: normalized, conditions: [] as string[] };
}

function extractLeadingConditionTokens(text: string) {
  const normalized = String(text ?? "").trim();
  if (!normalized) {
    return { base: "", conditions: [] as string[] };
  }

  const parts = normalized.split(/\s+/);
  for (let end = parts.length - 1; end >= 1; end -= 1) {
    const candidate = parts.slice(0, end).join(" ");
    const conditions = parseConditionTokenList(candidate);
    if (conditions) {
      return {
        base: parts.slice(end).join(" ").trim(),
        conditions
      };
    }
  }

  const bracketMatch = normalized.match(/^(?:\(|（)([^()（）]{1,28})(?:\)|）)(.*)$/);
  if (bracketMatch) {
    const conditions = parseConditionTokenList(bracketMatch[1]);
    if (conditions) {
      return { base: bracketMatch[2].trim(), conditions };
    }
  }

  return { base: normalized, conditions: [] as string[] };
}

function looksLikeReactionSide(text: string) {
  const normalized = String(text ?? "").trim();
  if (!normalized || normalized.length > 64) {
    return false;
  }
  if (REACTION_SENTENCE_MARKERS.some((marker) => normalized.includes(marker))) {
    return false;
  }
  if (/[。；！？:：]/.test(normalized)) {
    return false;
  }
  return /[A-Z][a-z]?|\d|[+\-<>()（）]/.test(normalized);
}

function getReactionArrowSymbol(arrowType: ChemistryReactionLayout["arrowType"]) {
  if (arrowType === "<->") {
    return "\u21cc";
  }
  if (arrowType === "=") {
    return "=";
  }
  return "\u2192";
}

export function parseChemistryReactionLine(text: string): ChemistryReactionLayout | undefined {
  const normalized = normalizeReactionText(text);
  if (!normalized || normalized.length > 96) {
    return undefined;
  }
  if (REACTION_SENTENCE_MARKERS.some((marker) => normalized.includes(marker))) {
    return undefined;
  }

  const arrowMatch = normalized.match(/<->|->|=/);
  if (!arrowMatch || arrowMatch.index === undefined) {
    return undefined;
  }

  const arrowType = arrowMatch[0] as ChemistryReactionLayout["arrowType"];
  const leftRaw = normalized.slice(0, arrowMatch.index).trim();
  const rightRaw = normalized.slice(arrowMatch.index + arrowType.length).trim();
  if (!leftRaw || !rightRaw) {
    return undefined;
  }

  const leftResult = extractTrailingConditionTokens(leftRaw);
  const rightResult = extractLeadingConditionTokens(rightRaw);
  const reactants = leftResult.base.trim();
  const products = rightResult.base.trim();
  const conditionsTop = [...leftResult.conditions, ...rightResult.conditions].filter(Boolean);

  if (!looksLikeReactionSide(reactants) || !looksLikeReactionSide(products)) {
    return undefined;
  }

  return {
    reactants,
    arrowType,
    products,
    conditionsTop,
    suffixText: ""
  };
}

export function buildChemistryTextRuns(text: string) {
  const normalized = normalizeReactionText(text);
  const runs: PptxGenJS.TextProps[] = [];
  let index = 0;

  const pushPlain = (value: string) => {
    if (!value) return;
    runs.push({ text: value });
  };

  while (index < normalized.length) {
    const rest = normalized.slice(index);
    const caretChargeMatch = rest.match(/^([A-Z][a-z]?|\))(\d+)\^([0-9]+[+-]|[+-])/);
    if (caretChargeMatch) {
      const [full, atom, count, charge] = caretChargeMatch;
      pushPlain(atom);
      runs.push({ text: count, options: { subscript: true } });
      runs.push({ text: charge, options: { superscript: true } });
      index += full.length;
      continue;
    }

    const chargeMatch = rest.match(/^([A-Z][a-z]?|\))(\d*)([+-]|[2-9][+-])/);
    if (chargeMatch) {
      const [full, atom, count, charge] = chargeMatch;
      pushPlain(atom);
      if (count) {
        runs.push({ text: count, options: { subscript: true } });
      }
      runs.push({ text: charge, options: { superscript: true } });
      index += full.length;
      continue;
    }

    const formulaMatch = rest.match(/^([A-Z][a-z]?|\))(\d+)/);
    if (formulaMatch) {
      const [full, atom, count] = formulaMatch;
      pushPlain(atom);
      runs.push({ text: count, options: { subscript: true } });
      index += full.length;
      continue;
    }

    pushPlain(normalized[index]);
    index += 1;
  }

  return runs;
}

function estimateDisplayWidthUnits(text: string) {
  return Array.from(String(text ?? "")).reduce((sum, char) => {
    if (/[\u4e00-\u9fff]/.test(char)) return sum + 1;
    if (/[A-Z]/.test(char)) return sum + 0.72;
    if (/[a-z]/.test(char)) return sum + 0.58;
    if (/[0-9]/.test(char)) return sum + 0.56;
    if (/\s/.test(char)) return sum + 0.28;
    return sum + 0.5;
  }, 0);
}

function computeCharsPerLine(text: string, width: number, fontSize: number, isTitle: boolean) {
  const base = isTitle ? 20 : 26;
  const widthFactor = Math.max(0.5, width / (SLIDE_WIDTH * 0.86));
  const fontFactor = Math.max(0.8, fontSize / 12);
  return Math.max(isTitle ? 6 : 8, Math.floor((base * widthFactor) / fontFactor));
}

function estimateRenderedLineCount(text: string, width: number, fontSize: number, isTitle: boolean) {
  const normalized = String(text ?? "").trim();
  if (!normalized) {
    return 1;
  }
  const unitsPerLine = computeCharsPerLine(normalized, width, fontSize, isTitle);
  const explicitLines = normalized.split(/\n+/).filter(Boolean);
  const estimated = explicitLines.reduce(
    (sum, line) => sum + Math.max(1, Math.ceil(estimateDisplayWidthUnits(line) / unitsPerLine)),
    0
  );
  return isTitle ? Math.min(2, estimated) : estimated;
}

function estimateRenderedTextHeight(text: string, width: number, fontSize: number, options: Pick<ContentFrameOptions, "isTitle" | "isSubTitle" | "chemistryMode">) {
  const lineCount = estimateRenderedLineCount(text, width, fontSize, options.isTitle);
  const lineHeightFactor = options.isTitle ? 1.08 : options.chemistryMode ? 1.28 : 1.22;
  const inchPerPoint = 1 / 72;
  const lineHeight = fontSize * inchPerPoint * lineHeightFactor;
  const topPadding = options.isTitle ? 0.025 : 0.018;
  const bottomPadding = options.isTitle ? 0.025 : 0.018;
  const subtitleAllowance = options.isSubTitle ? 0.006 : 0;
  const rawHeight = lineCount * lineHeight + topPadding + bottomPadding + subtitleAllowance;
  const minHeight = options.isTitle ? (options.isSubTitle ? 0.34 : 0.42) : options.chemistryMode ? 0.18 : 0.22;
  const maxHeight = options.isTitle ? 1.05 : 2.1;
  return clamp(rawHeight, minHeight, maxHeight);
}

function estimateInlineTextWidth(text: string, fontSize: number) {
  const normalized = normalizeReactionText(text);
  if (!normalized) {
    return 0.45;
  }

  let units = 0;
  for (const char of normalized) {
    if (/\s/.test(char)) {
      units += 0.28;
      continue;
    }
    if (/[\u4e00-\u9fff]/.test(char)) {
      units += 1.02;
      continue;
    }
    if (/[A-Z]/.test(char)) {
      units += 0.72;
      continue;
    }
    if (/[a-z]/.test(char)) {
      units += 0.56;
      continue;
    }
    if (/[0-9]/.test(char)) {
      units += 0.52;
      continue;
    }
    if (/[+\-<>=()]/.test(char)) {
      units += 0.46;
      continue;
    }
    units += 0.58;
  }

  return Math.max(0.45, units * (fontSize / 72) * 0.94);
}

function collectInlineText(text: string) {
  return text;
}

function estimateInlineFormulaLineHeight(fontSize: number) {
  return Math.max(0.21, (fontSize / 72) * 1.2 + 0.02);
}

function estimateInlineFormulaSegmentHeight(
  segment: Extract<InlineSegment, { kind: "formula" }>,
  fontSize: number
) {
  const baseLineHeight = estimateInlineFormulaLineHeight(fontSize);
  const ommlXml = segment.formula.ommlXml;
  if (/<m:(?:f|nary|limLow|limUpp|groupChr|bar|rad)\b/.test(ommlXml)) {
    return Math.max(baseLineHeight, (fontSize / 72) * 1.72 + 0.06);
  }
  if (/<m:(?:sSubSup|sSub|sSup)\b/.test(ommlXml)) {
    return Math.max(baseLineHeight, (fontSize / 72) * 1.36 + 0.04);
  }
  return baseLineHeight;
}

function estimateInlineImageHeight(
  segment: Extract<InlineSegment, { kind: "image" }>,
  fontSize: number
) {
  const baseLineHeight = estimateInlineFormulaLineHeight(fontSize);
  const naturalHeight = segment.height ? (segment.height / 72) * 1.08 : baseLineHeight * 0.95;
  return clamp(naturalHeight, Math.max(0.2, baseLineHeight * 0.95), Math.max(0.42, baseLineHeight * 1.9));
}

function estimateInlineLineHeight(line: InlineSegment[], fontSize: number) {
  const baseLineHeight = estimateInlineFormulaLineHeight(fontSize);
  const tallestInlineObject = line.reduce((max, segment) => {
    if (segment.kind === "image") {
      return Math.max(max, estimateInlineImageHeight(segment, fontSize) + 0.02);
    }
    if (segment.kind === "formula") {
      return Math.max(max, estimateInlineFormulaSegmentHeight(segment, fontSize));
    }
    return max;
  }, 0);
  return Math.max(baseLineHeight, tallestInlineObject);
}

function mergeAdjacentInlineTextSegments(segments: InlineSegment[]) {
  const merged: InlineSegment[] = [];
  for (const segment of segments) {
    if (segment.kind === "text") {
      const previous = merged[merged.length - 1];
      if (previous?.kind === "text") {
        previous.text += segment.text;
        continue;
      }
    }
    merged.push(segment);
  }
  return merged;
}

function tokenizeInlineText(text: string) {
  return text.match(/\s+|[A-Za-z0-9_]+|[\u4e00-\u9fff]|./g) ?? [];
}

function tokenizeInlineSegments(segments: InlineSegment[]) {
  const tokens: InlineSegment[] = [];
  for (const segment of segments) {
    if (segment.kind === "text") {
      tokens.push(...tokenizeInlineText(segment.text).map((token) => ({ kind: "text", text: token }) as InlineSegment));
      continue;
    }
    tokens.push(segment);
  }
  return mergeAdjacentInlineTextSegments(tokens);
}

function estimateInlineSegmentWidth(segment: InlineSegment, fontSize: number) {
  if (segment.kind === "text") {
    return estimateInlineTextWidth(segment.text, fontSize);
  }
  if (segment.kind === "image") {
    const imageHeight = estimateInlineImageHeight(segment, fontSize);
    const naturalRatio = segment.width && segment.height ? segment.width / segment.height : 1;
    const naturalWidth = imageHeight * naturalRatio;
    return clamp(naturalWidth + 0.05, 0.2, 1.05);
  }
  const fallback = segment.formula.textFallback || segment.text;
  return Math.max(0.3, estimateInlineTextWidth(fallback, fontSize) + 0.1);
}

function computeInlineFormulaContentFrame(frame: RenderFrame, segments: InlineSegment[], fontSize: number) {
  const lines = lineWrapInlineSegments(segments, frame.w, fontSize);
  const hasFormula = segments.some((segment) => segment.kind === "formula");
  const contentHeight = lines.reduce((sum, line) => sum + estimateInlineLineHeight(line, fontSize), 0);
  return {
    x: frame.x,
    y: frame.y,
    w: frame.w,
    h: Math.min(frame.h, Math.max(hasFormula ? 0.24 : 0.17, contentHeight + (hasFormula ? 0.07 : 0.03)))
  };
}

function computeInlineTextRenderWidth(segmentWidth: number, remainingWidth: number) {
  return Math.min(remainingWidth, Math.max(segmentWidth + 0.12, segmentWidth * 1.18));
}

function computeInlineFormulaRenderWidth(segmentWidth: number, remainingWidth: number) {
  return Math.min(remainingWidth, Math.max(segmentWidth + 0.08, segmentWidth * 1.12));
}

function computeInlineFormulaSlotWidth(segmentWidth: number, remainingWidth: number) {
  return Math.min(remainingWidth, Math.max(computeInlineFormulaRenderWidth(segmentWidth, remainingWidth), segmentWidth * 1.28, 0.42));
}

function estimateChemistryReactionTextHeight(text: string, frameWidth: number, fontSize: number) {
  const lines = normalizeReactionText(text)
    .split(/\n+/)
    .map((line) => line.trim())
    .filter(Boolean);
  if (!lines.length) {
    return 0.24;
  }

  return lines.reduce((total, line) => {
    const reaction = parseChemistryReactionLine(line);
    if (!reaction) {
      return total + estimateRenderedTextHeight(line, frameWidth, fontSize, { isTitle: false, isSubTitle: false, chemistryMode: true });
    }
    const reactionLine = `${reaction.reactants} ${getReactionArrowSymbol(reaction.arrowType)} ${reaction.products}`;
    const baseReactionHeight = estimateRenderedTextHeight(reactionLine, frameWidth, fontSize, {
      isTitle: false,
      isSubTitle: false,
      chemistryMode: true
    });
    const conditionHeight = reaction.conditionsTop.length > 0 ? Math.max(0.1, (Math.max(24, fontSize) / 72) * 0.95 + 0.02) : 0;
    const interBandGap = reaction.conditionsTop.length > 0 ? 0.012 : 0;
    return total + baseReactionHeight + conditionHeight + interBandGap;
  }, 0);
}

function getCardContentFrame(frame: RenderFrame) {
  return {
    x: frame.x + CARD_INSET_X,
    y: frame.y + CARD_INSET_Y,
    w: Math.max(0.6, frame.w - CARD_INSET_X * 2),
    h: Math.max(0.28, frame.h - CARD_INSET_Y * 2)
  };
}

function computeTextContentFrame(text: string, frame: RenderFrame, options: ContentFrameOptions): RenderFrame {
  const baseFrame = shouldDrawRegionCard("objectiveCards", "") ? frame : frame;
  const isObjectiveRow = options.regionId.includes("objective_row");
  const isCardLikeRegion =
    options.regionId.includes("highlight") ||
    options.regionId.includes("prompt") ||
    options.regionId.includes("answer") ||
    isObjectiveRow;
  const isPlainBodyRegion = !options.isTitle && !options.chemistryMode && !isCardLikeRegion;
  const insetX = options.chemistryMode ? 0.025 : isCardLikeRegion ? 0.08 : 0.055;
  const insetTop = options.chemistryMode ? 0.018 : isCardLikeRegion ? 0.04 : isPlainBodyRegion ? 0.05 : 0.03;
  const insetBottom = options.chemistryMode ? 0.015 : isCardLikeRegion ? 0.035 : 0.025;
  const contentWidth = Math.max(0.8, baseFrame.w - insetX * 2);
  const maxHeight = Math.max(0.22, baseFrame.h - insetTop - insetBottom);

  const estimatedHeight = options.chemistryMode
    ? estimateChemistryReactionTextHeight(text, contentWidth, options.fontSize)
    : estimateRenderedTextHeight(text, contentWidth, options.fontSize, options);
  const fittedHeight = clamp(estimatedHeight, options.isTitle ? 0.28 : options.chemistryMode ? 0.15 : 0.2, maxHeight);
  const topAlignedY = baseFrame.y + insetTop;
  const plainBodySafeTop = 1.16;
  const y = options.isTitle
    ? baseFrame.y + Math.max(insetTop, (baseFrame.h - fittedHeight) / 2)
    : isPlainBodyRegion
      ? Math.max(topAlignedY, plainBodySafeTop)
      : topAlignedY;

  return {
    x: baseFrame.x + insetX,
    y,
    w: contentWidth,
    h: fittedHeight
  };
}

function computeCardFrame(frame: RenderFrame, contentFrame: RenderFrame) {
  return {
    x: Math.max(frame.x, contentFrame.x - CARD_INSET_X),
    y: Math.max(frame.y, contentFrame.y - CARD_INSET_Y),
    w: Math.min(frame.w, contentFrame.w + CARD_INSET_X * 2),
    h: Math.min(frame.h, contentFrame.h + CARD_INSET_Y * 2)
  };
}

function chemistryRegionCardFrame(frame: RenderFrame, regionId: string) {
  if (regionId.includes("objective_row")) {
    const x = 0.72;
    const right = Math.min(SLIDE_WIDTH - 0.72, Math.max(frame.x + frame.w, 12.0));
    return {
      x,
      y: frame.y,
      w: Math.max(0.6, right - x),
      h: frame.h
    };
  }
  return frame;
}

function chemistryTextFrame(frame: RenderFrame, regionId: string) {
  if (regionId.includes("objective_row")) {
    const cardFrame = chemistryRegionCardFrame(frame, regionId);
    return {
      x: cardFrame.x + 0.12,
      y: frame.y + 0.035,
      w: Math.max(0.8, cardFrame.w - 0.24),
      h: Math.max(0.1, frame.h - 0.07)
    };
  }
  return frame;
}

function lineWrapInlineSegments(
  segments: InlineSegment[],
  maxWidth: number,
  fontSize: number
) {
  const tokens = tokenizeInlineSegments(segments);
  const lines: InlineSegment[][] = [];
  let currentLine: InlineSegment[] = [];
  let currentWidth = 0;

  const pushLine = () => {
    if (currentLine.length > 0) {
      lines.push(mergeAdjacentInlineTextSegments(currentLine));
      currentLine = [];
      currentWidth = 0;
    }
  };

  for (const segment of tokens) {
    const width = estimateInlineSegmentWidth(segment, fontSize);
    const lineHasFormula = currentLine.some((item) => item.kind === "formula");
    const wrapThreshold = lineHasFormula || segment.kind === "formula" ? maxWidth * 1.14 : maxWidth;
    if (currentLine.length > 0 && currentWidth + width > wrapThreshold) {
      pushLine();
    }
    currentLine.push(segment);
    currentWidth += width;
  }
  pushLine();
  return lines.length > 0 ? lines : [[]];
}

async function renderInlineFormulaSegments(params: {
  slide: PptxGenJS.Slide;
  slideOrder: number;
  blockId: string;
  segments: InlineSegment[];
  frame: RenderFrame;
  fontSize: number;
  color: string;
  fontFace: string;
  formulaTargets: FormulaExportTarget[];
  parseResult: DocumentParseResult;
}) {
  const hasFormulaInBlock = params.segments.some((segment) => segment.kind === "formula");
  const hasImageInBlock = params.segments.some((segment) => segment.kind === "image");
  if (hasFormulaInBlock && !hasImageInBlock) {
    const paragraphText = params.segments.map((segment) => segment.text).join("");
    const objectName = `${buildFormulaObjectName(params.slideOrder, params.blockId)}_inline`;
    params.slide.addText(paragraphText, {
      x: params.frame.x,
      y: params.frame.y,
      w: params.frame.w,
      h: params.frame.h,
      fontFace: params.fontFace,
      fontSize: enforceBodyFontSizeFloor(params.fontSize),
      color: params.color,
      margin: 0,
      fit: "shrink",
      breakLine: true,
      objectName
    });
    params.formulaTargets.push({
      slideOrder: params.slideOrder,
      blockId: `${params.blockId}_inline`,
      objectName,
      paragraphXml: buildInlineFormulaParagraphXml(params.segments, params.fontSize, params.color),
      frame: {
        x: params.frame.x,
        y: params.frame.y,
        w: params.frame.w,
        h: params.frame.h
      }
    });
    return;
  }

  const lines = lineWrapInlineSegments(params.segments, params.frame.w, params.fontSize);
  let currentY = params.frame.y;

  for (const [lineIndex, line] of lines.entries()) {
    const lineHeight = estimateInlineLineHeight(line, params.fontSize);
    let currentX = params.frame.x;
    const hasFormula = line.some((segment) => segment.kind === "formula");
    const hasImage = line.some((segment) => segment.kind === "image");
    if (hasFormula && !hasImage) {
      const lineText = line.map((segment) => segment.text).join("");
      const objectName = `${buildFormulaObjectName(params.slideOrder, params.blockId)}_line_${lineIndex}`;
      params.slide.addText(lineText, {
        x: params.frame.x,
        y: currentY,
        w: params.frame.w,
        h: lineHeight,
        fontFace: params.fontFace,
        fontSize: enforceBodyFontSizeFloor(params.fontSize),
        color: params.color,
        margin: 0,
        fit: "shrink",
        breakLine: false,
        objectName
      });
      params.formulaTargets.push({
        slideOrder: params.slideOrder,
        blockId: `${params.blockId}_line_${lineIndex}`,
        objectName,
        paragraphXml: buildInlineFormulaParagraphXml(line, params.fontSize, params.color),
        frame: {
          x: params.frame.x,
          y: currentY,
          w: params.frame.w,
          h: lineHeight
        }
      });
      currentY += lineHeight;
      continue;
    }

    for (const segment of line) {
      const segmentWidth = estimateInlineSegmentWidth(segment, params.fontSize);
      const remainingWidth = Math.max(0.12, params.frame.x + params.frame.w - currentX);
      if (segment.kind === "text") {
        if (segment.text) {
          const renderWidth = computeInlineTextRenderWidth(segmentWidth, remainingWidth);
          params.slide.addText(segment.text, {
            x: currentX,
            y: currentY,
            w: renderWidth,
            h: lineHeight,
            fontFace: params.fontFace,
            fontSize: enforceBodyFontSizeFloor(params.fontSize),
            color: params.color,
            margin: 0,
            fit: "shrink",
            breakLine: false
          });
        }
        currentX += segmentWidth;
        continue;
      }

      if (segment.kind === "image") {
        const asset = params.parseResult.assets.find((item) => item.id === segment.assetId);
        const imageHeight = Math.min(lineHeight - 0.01, estimateInlineImageHeight(segment, params.fontSize));
        const naturalRatio = segment.width && segment.height ? segment.width / segment.height : 1;
        const imageWidth = clamp(imageHeight * naturalRatio, 0.16, Math.min(1, segmentWidth));
        const imageY = currentY + (lineHeight - imageHeight) / 2;
        if (asset?.absolutePath || asset?.dataUri) {
          const data = asset.dataUri ?? await loadImageData(asset.absolutePath as string);
          params.slide.addImage({
            data,
            x: currentX,
            y: imageY,
            w: imageWidth,
            h: imageHeight
          });
        }
        currentX += segmentWidth;
        continue;
      }

      const objectName = `${buildFormulaObjectName(params.slideOrder, params.blockId)}_line_${lineIndex}_${Math.round((currentX - params.frame.x) * 1000)}`;
      const renderWidth = computeInlineFormulaSlotWidth(segmentWidth, remainingWidth);
      params.slide.addText(segment.text, {
        x: currentX,
        y: currentY,
        w: renderWidth,
        h: lineHeight,
        fontFace: params.fontFace,
        fontSize: enforceBodyFontSizeFloor(params.fontSize),
        color: params.color,
        margin: 0,
        fit: "shrink",
        breakLine: false,
        objectName
      });
      params.formulaTargets.push({
        slideOrder: params.slideOrder,
        blockId: `${params.blockId}_line_${lineIndex}_${Math.round((currentX - params.frame.x) * 1000)}`,
        objectName,
        paragraphXml: buildInlineFormulaParagraphXml([segment], params.fontSize, params.color),
        frame: {
          x: currentX,
          y: currentY,
          w: renderWidth,
          h: lineHeight
        }
      });
      currentX += renderWidth;
    }
    currentY += lineHeight;
  }
}

function buildChemistryTableCellRuns(text: string): PptxGenJS.TableCell[] {
  const lines = normalizeReactionText(text)
    .split(/\n+/)
    .map((line) => line.trim())
    .filter(Boolean);
  const cells: PptxGenJS.TableCell[] = [];
  let hasContent = false;

  const appendRuns = (runs: PptxGenJS.TextProps[], options?: Partial<PptxGenJS.TableCellProps>) => {
    runs.forEach((run, index) => {
      cells.push({
        text: run.text,
        options: {
          ...(run.options as PptxGenJS.TableCellProps | undefined),
          ...(index === 0 && hasContent ? { breakLine: true } : {}),
          ...options
        }
      });
    });
    if (runs.length > 0) {
      hasContent = true;
    }
  };

  for (const line of lines) {
    const reaction = parseChemistryReactionLine(line);
    if (reaction) {
      if (reaction.conditionsTop.length > 0) {
        appendRuns(buildChemistryTextRuns(reaction.conditionsTop.join("、")), {
          color: THEME.muted,
          fontSize: 24
        });
      }
      appendRuns(buildChemistryTextRuns(`${reaction.reactants} ${getReactionArrowSymbol(reaction.arrowType)} ${reaction.products}`));
      continue;
    }
    appendRuns(buildChemistryTextRuns(line));
  }

  return cells;
}

function canUseReactionLayout(text: string) {
  const lines = normalizeReactionText(text)
    .split(/\n+/)
    .map((line) => line.trim())
    .filter(Boolean);
  if (!lines.length || lines.length > 4) {
    return false;
  }
  return lines.some((line) => Boolean(parseChemistryReactionLine(line)));
}

function addChemistryReactionTextBlock(params: {
  slide: PptxGenJS.Slide;
  text: string;
  frame: RenderFrame;
  fontSize: number;
  color: string;
  fontFace: string;
}) {
  const lines = normalizeReactionText(params.text)
    .split(/\n+/)
    .map((line) => line.trim())
    .filter(Boolean);

  if (!lines.length) {
    return false;
  }

  const estimatedHeight = estimateChemistryReactionTextHeight(params.text, params.frame.w, params.fontSize);
  if (estimatedHeight > params.frame.h + 0.01) {
    return false;
  }

  let currentY = params.frame.y;
  lines.forEach((line) => {
    const reaction = parseChemistryReactionLine(line);

    if (!reaction) {
      const plainHeight = estimateRenderedTextHeight(line, params.frame.w, params.fontSize, {
        isTitle: false,
        isSubTitle: false,
        chemistryMode: true
      });
      params.slide.addText(buildChemistryTextRuns(line), {
        x: params.frame.x,
        y: currentY,
        w: params.frame.w,
        h: plainHeight,
        fontFace: params.fontFace,
        fontSize: enforceBodyFontSizeFloor(params.fontSize),
        color: params.color,
        margin: 0,
        fit: "shrink",
        breakLine: true
      });
      currentY += plainHeight + 0.03;
      return;
    }

    const conditionText = reaction.conditionsTop.join("、");
    const conditionHeight = reaction.conditionsTop.length > 0 ? Math.max(0.1, (Math.max(24, params.fontSize) / 72) * 0.95 + 0.02) : 0;
    const mainHeight = Math.max(0.18, (params.fontSize / 72) * 1.06 + 0.025);
    const arrowWidth = clamp(estimateInlineTextWidth(getReactionArrowSymbol(reaction.arrowType), params.fontSize + 1) + 0.08, 0.42, 0.82);
    const segmentGap = clamp(params.frame.w * 0.012, 0.015, 0.04);
    const usableWidth = Math.max(1.2, params.frame.w - arrowWidth - segmentGap * 2);
    const leftNeed = estimateInlineTextWidth(reaction.reactants, params.fontSize);
    const rightNeed = estimateInlineTextWidth(reaction.products, params.fontSize);
    const totalNeed = Math.max(0.1, leftNeed + rightNeed);
    const leftWidth = clamp((usableWidth * leftNeed) / totalNeed, usableWidth * 0.26, usableWidth * 0.74);
    const rightWidth = Math.max(0.2, usableWidth - leftWidth);
    const leftX = params.frame.x;
    const arrowX = leftX + leftWidth + segmentGap;
    const rightX = arrowX + arrowWidth + segmentGap;

    if (reaction.conditionsTop.length > 0) {
      const conditionWidth = Math.min(params.frame.w, Math.max(arrowWidth + 0.18, estimateInlineTextWidth(conditionText, Math.max(24, params.fontSize)) + 0.12));
      params.slide.addText(buildChemistryTextRuns(conditionText), {
        x: clamp(arrowX + arrowWidth / 2 - conditionWidth / 2, params.frame.x, params.frame.x + params.frame.w - conditionWidth),
        y: currentY,
        w: conditionWidth,
        h: conditionHeight,
        fontFace: params.fontFace,
        fontSize: Math.max(24, params.fontSize),
        color: THEME.muted,
        align: "center",
        margin: 0,
        fit: "shrink",
        breakLine: false
      });
    }

    const mainTop = currentY + conditionHeight;
    params.slide.addText(buildChemistryTextRuns(reaction.reactants), {
      x: leftX,
      y: mainTop,
      w: leftWidth,
      h: mainHeight,
      fontFace: params.fontFace,
      fontSize: enforceBodyFontSizeFloor(params.fontSize),
      color: params.color,
      align: "right",
      margin: 0,
      fit: "shrink",
      breakLine: false
    });

    params.slide.addText(getReactionArrowSymbol(reaction.arrowType), {
      x: arrowX,
      y: mainTop,
      w: arrowWidth,
      h: mainHeight,
      fontFace: params.fontFace,
      fontSize: Math.max(24, params.fontSize + 1),
      color: THEME.deep,
      align: "center",
      margin: 0,
      fit: "shrink",
      breakLine: false
    });

    params.slide.addText(buildChemistryTextRuns(reaction.products), {
      x: rightX,
      y: mainTop,
      w: rightWidth,
      h: mainHeight,
      fontFace: params.fontFace,
      fontSize: enforceBodyFontSizeFloor(params.fontSize),
      color: params.color,
      align: "left",
      margin: 0,
      fit: "shrink",
      breakLine: false
    });

    currentY += conditionHeight + mainHeight + (reaction.conditionsTop.length > 0 ? 0.015 : 0.025);
  });

  return true;
}

function buildStandaloneFormulaMathXml(ommlXml: string) {
  return ommlXml.includes("<m:oMathPara")
    ? ommlXml
    : `<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${ommlXml}</m:oMathPara>`;
}

function buildInlineFormulaMathXml(ommlXml: string) {
  if (!ommlXml.includes("<m:oMathPara")) {
    return ommlXml;
  }
  const match = ommlXml.match(/<m:oMath\b[\s\S]*<\/m:oMath>/);
  return match?.[0] ?? ommlXml;
}

function normalizeOmmlFontSize(ommlXml: string, fontSize: number) {
  const targetHalfPoints = Math.max(1, Math.round(fontSize * 2));
  const sizeXml = `<w:sz w:val="${targetHalfPoints}"/><w:szCs w:val="${targetHalfPoints}"/>`;
  const sizeXmlWithNamespace = `<w:sz xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:val="${targetHalfPoints}"/><w:szCs xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:val="${targetHalfPoints}"/>`;

  let xml = ommlXml
    .replace(/<w:sz\b[^>]*\/>/g, `<w:sz w:val="${targetHalfPoints}"/>`)
    .replace(/<w:szCs\b[^>]*\/>/g, `<w:szCs w:val="${targetHalfPoints}"/>`);

  xml = xml.replace(/<w:rPr\b([^>]*)>([\s\S]*?)<\/w:rPr>/g, (match, attrs: string, body: string) => {
    const withoutSize = body.replace(/<w:sz\b[^>]*\/>/g, "").replace(/<w:szCs\b[^>]*\/>/g, "");
    const hasNamespace = /\bxmlns:w=/.test(attrs);
    return `<w:rPr${attrs}>${hasNamespace ? sizeXml : sizeXmlWithNamespace}${withoutSize}</w:rPr>`;
  });

  xml = xml.replace(/<w:rPr\b([^>]*)\/>/g, (_match, attrs: string) => {
    const hasNamespace = /\bxmlns:w=/.test(attrs);
    return `<w:rPr${attrs}>${hasNamespace ? sizeXml : sizeXmlWithNamespace}</w:rPr>`;
  });

  return xml.replace(/<m:r>([\s\S]*?)<\/m:r>/g, (match, body: string) => {
    if (/<w:rPr\b/.test(body)) {
      return match;
    }
    return `<m:r><w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${sizeXml}</w:rPr>${body}</m:r>`;
  });
}

function formulaDrawingFontSize(fontSize: number) {
  return Math.round(fontSize * 100);
}

function buildTextRunXml(text: string, fontSize: number, color: string) {
  if (!text) {
    return "";
  }
  const escapedText = escapeXml(text);
  const preserveSpace = /^\s|\s$| {2,}/.test(text) ? ` xml:space="preserve"` : "";
  const size = Math.round(fontSize * 100);
  return [
    `<a:r>`,
    `<a:rPr lang="zh-CN" sz="${size}" dirty="0">`,
    `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`,
    `<a:latin typeface="${FONT_FACES.body}"/>`,
    `<a:ea typeface="${FONT_FACES.body}"/>`,
    `<a:cs typeface="${FONT_FACES.body}"/>`,
    `</a:rPr>`,
    `<a:t${preserveSpace}>${escapedText}</a:t>`,
    `</a:r>`
  ].join("");
}

function buildStyledFormulaTextRuns(
  segments: Array<Extract<InlineSegment, { kind: "text" }>>,
  options: { chemistryFormulaMode: boolean }
) {
  const runs: PptxGenJS.TextProps[] = [];

  for (const segment of segments) {
    if (!segment.text) {
      continue;
    }

    if (options.chemistryFormulaMode) {
      const chemistryRuns = buildChemistryTextRuns(segment.text);
      chemistryRuns.forEach((run) => {
        const hasFormulaDecoration = Boolean(run.options?.subscript || run.options?.superscript);
        runs.push({
          text: run.text,
          options: {
            ...(run.options ?? {}),
            ...(segment.underline && !segment.blankLine && !hasFormulaDecoration ? { underline: { style: "sng" as const } } : {})
          }
        });
      });
      continue;
    }

    runs.push({
      text: segment.text,
      options: segment.underline && !segment.blankLine ? { underline: { style: "sng" as const } } : undefined
    });
  }

  return runs;
}

function buildFormulaParagraphXml(ommlXml: string, fontSize: number) {
  const innerMath = normalizeOmmlFontSize(buildStandaloneFormulaMathXml(ommlXml), fontSize);
  const size = formulaDrawingFontSize(fontSize);

  return [
    `<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">`,
    `<a:pPr><a:defRPr sz="${size}"/></a:pPr>`,
    `<a14:m>${innerMath}</a14:m>`,
    `<a:endParaRPr lang="zh-CN" sz="${size}"/>`,
    `</a:p>`
  ].join("");
}

function buildInlineFormulaParagraphXml(segments: InlineSegment[], fontSize: number, color: string) {
  const formulaSize = formulaDrawingFontSize(fontSize);
  const body = segments
    .map((segment) =>
      segment.kind === "text"
        ? buildTextRunXml(segment.text, fontSize, color)
        : segment.kind === "formula"
          ? `<a14:m>${normalizeOmmlFontSize(buildInlineFormulaMathXml(segment.formula.ommlXml), fontSize)}</a14:m>`
          : ""
    )
    .join("");

  return [
    `<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">`,
    `<a:pPr><a:defRPr sz="${formulaSize}"/></a:pPr>`,
    body,
    `<a:endParaRPr lang="zh-CN" sz="${formulaSize}"/>`,
    `</a:p>`
  ].join("");
}

function replaceFormulaShapeXml(slideXml: string, target: FormulaExportTarget) {
  const escapedObjectName = escapeXml(target.objectName);
  return slideXml.replace(/<p:sp>[\s\S]*?<\/p:sp>/g, (shapeXml) => {
    if (!new RegExp(`<p:cNvPr[^>]*name="${escapedObjectName}"[^>]*>`).test(shapeXml)) {
      return shapeXml;
    }
    const bodyMatch = shapeXml.match(/<a:bodyPr([^>]*)\/>/);
    const bodyAttrs = bodyMatch?.[1] ?? "";
    const bodyReplacement = `<p:txBody><a:bodyPr${bodyAttrs}/><a:lstStyle/>${target.paragraphXml}</p:txBody>`;
    const patchedShapeName = escapeXml(`NativeFormula_${target.slideOrder}_${target.blockId}`);

    if (/<p:txBody>[\s\S]*<\/p:txBody>/.test(shapeXml)) {
      return shapeXml
        .replace(new RegExp(`(<p:cNvPr[^>]*name=")${escapedObjectName}(")`), `$1${patchedShapeName}$2`)
        .replace(/<p:txBody>[\s\S]*<\/p:txBody>/, bodyReplacement);
    }
    return shapeXml;
  });
}

async function patchPptxFormulas(outputPath: string, targets: FormulaExportTarget[]) {
  if (!targets.length) {
    return;
  }

  const content = await readFile(outputPath);
  const zip = await JSZip.loadAsync(content);

  for (const target of targets) {
    const slidePath = `ppt/slides/slide${target.slideOrder}.xml`;
    const slideEntry = zip.file(slidePath);
    if (!slideEntry) {
      continue;
    }
    const slideXml = await slideEntry.async("string");
    const patchedXml = replaceFormulaShapeXml(slideXml, target);
    zip.file(slidePath, patchedXml);
  }

  const buffer = await zip.generateAsync({ type: "nodebuffer" });
  await writeFile(outputPath, buffer);
}

export async function exportLayoutPlanToPptx(params: {
  parseResult: DocumentParseResult;
  layoutPlan: LayoutPlan;
  outputPath: string;
}) {
  try {
    const titleFontFace = await resolveUnifiedFontFace(params.layoutPlan.subject);
    const pptx = new PptxGenJS();
    pptx.layout = "LAYOUT_WIDE";
    pptx.author = "Codex";
    pptx.company = "OpenAI";
    pptx.subject = params.parseResult.title;
    pptx.title = params.parseResult.title;
    const { bodyFontPt, titleFontPt, tableFontPt } = params.layoutPlan.typography;
    const safeBodyFontPt = enforceBodyFontSizeFloor(bodyFontPt);
    const safeTitleFontPt = enforceTitleFontSizeFloor(titleFontPt, safeBodyFontPt);
    const safeTableFontPt = enforceBodyFontSizeFloor(tableFontPt);
    const formulaTargets: FormulaExportTarget[] = [];
    const teachingStageBadges = resolveTeachingStageBadges(params.layoutPlan, params.parseResult);

    for (const slidePlan of params.layoutPlan.slides) {
      const slide = pptx.addSlide();
      const chemistryMode = isChemistrySubject(params.layoutPlan);
      const mathMode = params.layoutPlan.subject === "math";
      const englishMode = params.layoutPlan.subject === "english";
      const subjectLabel = resolveSubjectLabel(params.layoutPlan);
      const mathSlideKind = mathMode ? mathSlideKindFromWarnings(slidePlan.warnings) : undefined;
      if (chemistryMode) {
        addChemistrySlideChrome(slide, slidePlan.order, titleFontFace);
      } else if (mathMode) {
        addMathSlideChrome(slide, slidePlan.order, titleFontFace, mathSlideKind);
      } else if (englishMode) {
        addEnglishSlideChrome(slide, slidePlan.order, titleFontFace);
      } else {
        addSlideChrome(slide, slidePlan.order, titleFontFace, subjectLabel);
      }
      addTemplateBackdrop(slide, slidePlan.templateId, chemistryMode);
      const stageBadge = teachingStageBadges.get(slidePlan.slideId);
      const hasStageBadge = Boolean(stageBadge);
      if (stageBadge) {
        addTeachingStageBadge(slide, stageBadge, titleFontFace, resolveStageBadgeTheme(params.layoutPlan));
      }
      const teacherNotes = slidePlan.teacherNoteIds
        .map((id) => params.parseResult.blocks.find((item) => item.id === id))
        .filter((item): item is NonNullable<typeof item> => Boolean(item))
        .map((block) => block.rawText)
        .filter(Boolean);
      if (teacherNotes.length > 0) {
        slide.addNotes(teacherNotes.join("\n\n"));
      }

      const slideBlocksById = new Map(
        slidePlan.placements
          .map((placement) => params.parseResult.blocks.find((item) => item.id === placement.blockId))
          .filter((item): item is NonNullable<typeof item> => Boolean(item))
          .map((block) => [block.id, block] as const)
      );
      const chemistryVerticalShift = computeChemistryExportVerticalShift(slidePlan.placements, slideBlocksById, {
        chemistryMode,
        templateId: slidePlan.templateId
      });

      for (const placement of slidePlan.placements) {
        const block = params.parseResult.blocks.find((item) => item.id === placement.blockId);
        if (!block) {
          continue;
        }
        const baseFrame = scaleFrame(placement.frame);
        const frame =
          chemistryMode && chemistryVerticalShift > 0
            ? { ...baseFrame, y: Math.min(baseFrame.y + chemistryVerticalShift, SLIDE_HEIGHT - baseFrame.h - 0.2) }
            : applyChemistryExportContentSafeArea(baseFrame, {
                chemistryMode,
                templateId: slidePlan.templateId,
                isTitle: block.blockKind === "title"
              });
        if (block.editableLevel === "text") {
          const isTitle = block.blockKind === "title";
          const isSubTitle = isTitle && block.headingLevel >= 2;
          const isMathCoverTitle = mathMode && mathSlideKind === "cover" && slidePlan.order === 1;
          const isMathFrontMatterTitle = mathMode && isMathFrontMatterTitleText(block.rawText);
          const hasNativeFormula = block.formula?.sourceFormat === "omml" && block.formula.displayMode === "block";
          const hasInlineRichSegments = block.inlineSegments?.some((segment) => segment.kind !== "text") ?? false;
          const hasStyledInlineTextSegments =
            block.inlineSegments?.some(
              (segment) => segment.kind === "text" && (Boolean(segment.underline) || Boolean(segment.blankLine))
            ) ?? false;
          const fontSize = isTitle
            ? slidePlan.designProfile === "classroom"
              ? isSubTitle
                ? enforceTitleFontSizeFloor(Math.max(safeBodyFontPt + 2, 26), safeBodyFontPt)
                : isMathCoverTitle
                  ? 36
                  : safeTitleFontPt
              : isSubTitle
                ? enforceTitleFontSizeFloor(Math.max(safeBodyFontPt + 4, 24), safeBodyFontPt)
                : safeTitleFontPt
            : enforceBodyFontSizeFloor(slidePlan.bodyFontPt || safeBodyFontPt);
          const isHighlight = placement.regionId.includes("highlight");
          const formulaObjectName =
            hasNativeFormula
              ? buildFormulaObjectName(slidePlan.order, block.id)
              : undefined;
          const textOptions: PptxGenJS.TextPropsOptions = {
            x: frame.x,
            y: frame.y,
            w: frame.w,
            h: frame.h,
            fontFace: fontFaceForPlainText(block.rawText, isTitle || isSubTitle ? "title" : "body", titleFontFace),
            fontSize,
            bold: isBoldForTextRole({ isTitle, isSubTitle, isHighlight }),
            color: textColorForRole({ isTitle, isSubTitle, isHighlight }),
            margin: isSubTitle ? 0.015 : slidePlan.designProfile === "classroom" ? 0.025 : 0.02,
            valign: (isTitle ? "mid" : "top") as never,
            align: "left" as never,
            fit: "shrink" as never,
            breakLine: true,
            paraSpaceAfter: slidePlan.designProfile === "classroom" ? 6 : 2,
            objectName: formulaObjectName
          };
          const shouldUseChemistryRuns = shouldUseChemistryRunsForText({
            text: block.rawText,
            chemistryMode,
            hasNativeFormula,
            isTitle,
            inlineSegments: block.inlineSegments as InlineSegment[] | undefined
          });
          const shouldUseFormulaRuns = shouldUseChemistryRuns;

          const baseContentFrame = computeTextContentFrame(block.rawText, frame, {
            isTitle,
            isSubTitle,
            designProfile: slidePlan.designProfile,
            fontSize,
            margin: textOptions.margin as number,
            chemistryMode: chemistryMode && shouldUseChemistryRuns,
            regionId: placement.regionId
          });
          const contentFrame =
            isMathCoverTitle
              ? {
                  x: 3.7,
                  y: 2.55,
                  w: 5.9,
                  h: 1
                }
              : isMathFrontMatterTitle
                ? {
                    ...baseContentFrame,
                    x: 1.02,
                    y: Math.max(baseContentFrame.y, MATH_TITLE_SAFE_TOP + 0.04),
                    w: 6.2,
                    h: 0.42
                  }
                : mathMode && mathSlideKind === "front_matter" && !isTitle
                  ? {
                      ...baseContentFrame,
                      x: 0.95,
                      y: Math.max(baseContentFrame.y, Math.max(1.45, MATH_BODY_SAFE_TOP + 0.12)),
                      w: 11.3,
                      h: baseContentFrame.h
                    }
                  : mathMode && isTitle
                    ? {
                        ...baseContentFrame,
                        y: Math.max(baseContentFrame.y, hasStageBadge ? MATH_STAGE_BADGE_TITLE_SAFE_TOP : MATH_TITLE_SAFE_TOP)
                      }
                    : mathMode
                      ? {
                          ...baseContentFrame,
                          y: Math.max(baseContentFrame.y, hasStageBadge ? MATH_STAGE_BADGE_BODY_SAFE_TOP : MATH_BODY_SAFE_TOP)
                        }
                  : baseContentFrame;

          if (isTitle && !isMathCoverTitle) {
            drawTitleDecoration({
              slide,
              frame: contentFrame,
              templateId: slidePlan.templateId,
              isSubTitle,
              chemistryMode,
              mathMode
            });
          }

          if (shouldDrawRegionCard(slidePlan.templateId, placement.regionId)) {
            const cardFrame = chemistryMode ? chemistryRegionCardFrame(frame, placement.regionId) : computeCardFrame(frame, contentFrame);
            drawRegionCard(slide, cardFrame, placement.regionId, slidePlan.templateId, chemistryMode);
          }

          const renderFrame = chemistryMode ? chemistryTextFrame(contentFrame, placement.regionId) : contentFrame;
          textOptions.x = renderFrame.x;
          textOptions.y = renderFrame.y;
          textOptions.w = renderFrame.w;
          textOptions.h = renderFrame.h;

          if (hasInlineRichSegments && block.inlineSegments) {
            const inlineContentFrame = computeInlineFormulaContentFrame(
              renderFrame,
              block.inlineSegments as InlineSegment[],
              fontSize
            );
            if (shouldDrawRegionCard(slidePlan.templateId, placement.regionId)) {
              const cardFrame = chemistryMode ? chemistryRegionCardFrame(frame, placement.regionId) : computeCardFrame(frame, inlineContentFrame);
              drawRegionCard(slide, cardFrame, placement.regionId, slidePlan.templateId, chemistryMode);
            }
            await renderInlineFormulaSegments({
              slide,
              slideOrder: slidePlan.order,
              blockId: block.id,
              segments: block.inlineSegments as InlineSegment[],
              frame: inlineContentFrame,
              fontSize,
              color: textOptions.color as string,
              fontFace: titleFontFace,
              formulaTargets,
              parseResult: params.parseResult
            });
            continue;
          }

          if (chemistryMode && shouldUseChemistryRuns && canUseReactionLayout(block.rawText)) {
            const rendered = addChemistryReactionTextBlock({
              slide,
              text: block.rawText,
              frame: renderFrame,
              fontSize,
              color: textOptions.color as string,
              fontFace: titleFontFace
            });
            if (rendered) {
              continue;
            }
          }

          if (shouldUseFormulaRuns) {
            slide.addText(buildChemistryTextRuns(block.rawText), textOptions);
          } else {
            slide.addText(block.rawText, textOptions);
          }
          if (formulaObjectName && block.formula?.ommlXml) {
            formulaTargets.push({
              slideOrder: slidePlan.order,
              blockId: block.id,
              objectName: formulaObjectName,
              paragraphXml: buildFormulaParagraphXml(block.formula.ommlXml, fontSize)
            });
          }
          continue;
        }

        if (block.editableLevel === "table" && block.table) {
          if (shouldDrawRegionCard(slidePlan.templateId, placement.regionId)) {
            drawRegionCard(slide, frame, placement.regionId, slidePlan.templateId, chemistryMode);
          }
          const rows = [
            ...(block.table.headers.length
              ? [block.table.headers.map((header) => (chemistryMode ? { text: buildChemistryTableCellRuns(header) } : { text: header }))]
              : []),
            ...block.table.rows.map((row) =>
              row.map((cell) => (chemistryMode ? { text: buildChemistryTableCellRuns(cell) } : { text: cell }))
            )
          ];
          slide.addTable(rows, {
            x: frame.x,
            y: frame.y,
            w: frame.w,
            h: frame.h,
            fontFace: titleFontFace,
            fontSize: safeTableFontPt,
            border: { type: "solid", color: THEME.line, pt: 1 },
            fill: { color: THEME.card },
            color: THEME.text,
            margin: 0.035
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
            slide.addShape("roundRect", {
              x: frame.x,
              y: frame.y,
              w: frame.w,
              h: frame.h,
              rectRadius: 0.08,
              line: { color: THEME.line, width: 1 },
              fill: { color: "FFFFFF", transparency: 100 }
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
            slide.addShape("roundRect", {
              x: frame.x,
              y: frame.y,
              w: frame.w,
              h: frame.h,
              rectRadius: 0.08,
              line: { color: THEME.line, width: 1 },
              fill: { color: "FFFFFF", transparency: 100 }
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
          fill: { color: THEME.cardWarm },
          line: { color: THEME.line, width: 1 }
        });
        slide.addText(block.rawText || "Unsupported content", {
          x: frame.x + 0.08,
          y: frame.y + 0.08,
          w: Math.max(0.1, frame.w - 0.16),
          h: Math.max(0.1, frame.h - 0.16),
          fontFace: titleFontFace,
          fontSize: safeBodyFontPt,
          color: THEME.muted,
          fit: "shrink"
        });
      }
    }

    await pptx.writeFile({ fileName: params.outputPath });
    await patchPptxFormulas(params.outputPath, formulaTargets);
  } catch (error) {
    throw new AppError(errorCodes.exportFailed, "Failed to export PPTX.", 500, error);
  }
}

export const __testUtils = {
  estimateRenderedTextHeight,
  estimateChemistryReactionTextHeight,
  computeTextContentFrame,
  computeCardFrame,
  applyChemistryExportContentSafeArea,
  computeChemistryExportVerticalShift,
  scaleFrame,
  lineWrapInlineSegments,
  computeInlineFormulaContentFrame,
  estimateInlineSegmentWidth,
  estimateInlineLineHeight,
  resolveUnifiedFontFace
};

