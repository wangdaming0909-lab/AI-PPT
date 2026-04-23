import { mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import mammoth from "mammoth";
import pdf from "pdf-parse";
import sharp from "sharp";
import { load } from "cheerio";
import { AppError, errorCodes } from "../errors";
import {
  DocumentAsset,
  DocumentParseResult,
  GroupHint,
  ParsedPage,
  SemanticRole,
  SourceBlock,
  VisualWeight,
  documentParseResultSchema
} from "../types";
import { createId, detectSourceType, splitParagraphs, cleanText } from "../utils";

type ParseParams = {
  filePath: string;
  fileName: string;
  taskDir: string;
};

type SemanticFields = {
  semanticRole: SemanticRole;
  topicStart: boolean;
  taskLevel: number;
  visualWeight: VisualWeight;
  clusterId?: string;
};

type DraftSourceBlock = Omit<SourceBlock, keyof SemanticFields> & Partial<SemanticFields>;

async function ensureAssetsDir(taskDir: string) {
  const dir = path.join(taskDir, "assets");
  await mkdir(dir, { recursive: true });
  return dir;
}

function pushPage(pages: ParsedPage[], pageNumber: number, blockIds: string[], title = "") {
  if (blockIds.length === 0) {
    return;
  }
  pages.push({
    pageNumber,
    title,
    blockIds: [...blockIds]
  });
}

const teacherNoteKeywords = [
  "备课提示",
  "设计意图",
  "预设追问",
  "展示名单",
  "目标生",
  "根据班级学情",
  "如果学生没有提出问题",
  "教师巡视",
  "点名展示",
  "关注规范",
  "易错点",
  "教学建议",
  "教师活动",
  "教师引导",
  "教师点拨",
  "可追问",
  "说明：",
  "教学提示",
  "温馨提示",
  "教师备注",
  "提示：",
  "学情预设",
  "设计说明",
  "目标：教师",
  "建议：",
  "拓展提醒"
];

function containsAny(text: string, keywords: string[]) {
  return keywords.some((keyword) => text.includes(keyword));
}

function detectVisibility(text: string) {
  const normalized = cleanText(text);
  if (!normalized) {
    return "ignore" as const;
  }
  const semantic = normalizeForSemanticDetection(normalized);
  if (
    containsAny(normalized, teacherNoteKeywords) ||
    /^(备课提示|设计意图|预设追问|教师活动|教师引导|教师点拨|教学提示|教师备注|提示|建议|说明)[:：]/.test(normalized) ||
    /^(备课提示|设计意图|预设追问|教师活动|教师引导|教师点拨|教学提示|教师备注|提示|建议|说明)[:：]/.test(semantic)
  ) {
    return "teacherNote" as const;
  }
  return "student" as const;
}

function normalizeForSemanticDetection(text: string) {
  return cleanText(text)
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'")
    .replace(/\s+/g, "");
}

function detectGroupHint(text: string): GroupHint {
  const semantic = normalizeForSemanticDetection(text);
  if (containsAny(semantic, ["学习目标", "教学目标", "课程标准", "素养目标", "目标"])) return "objective";
  if (containsAny(semantic, ["导环节", "情境导入", "导入", "问题导学", "任务导学"]) || semantic.startsWith("导：")) return "guide";
  if (containsAny(semantic, ["思环节", "自主学习", "独立思考"]) || semantic.startsWith("思：")) return "think";
  if (containsAny(semantic, ["议环节", "合作探究", "讨论", "交流"]) || semantic.startsWith("议：")) return "discuss";
  if (containsAny(semantic, ["展环节", "展示", "汇报"]) || semantic.startsWith("展：")) return "present";
  if (containsAny(semantic, ["评环节", "评价", "点评", "归纳"]) || semantic.startsWith("评：") || /^评\d/.test(semantic)) return "evaluate";
  if (containsAny(semantic, ["检环节", "练习", "检测", "达标", "巩固", "当堂"]) || semantic.startsWith("检：")) return "check";
  if (containsAny(semantic, ["小结", "总结", "板书设计", "知识清单"])) return "summary";
  if (containsAny(semantic, ["作业", "课后", "评价任务"])) return "assessment";
  if (containsAny(semantic, ["图", "表", "流程", "实验装置", "图片"])) return "visual";
  if (detectVisibility(semantic) === "teacherNote") return "teacherNote";
  return "general";
}

function isChineseEnumeratedTopic(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /^[一二三四五六七八九十]+[、.．]/.test(semantic);
}

function isNumericEnumeratedTopic(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /^\d+[、.．]/.test(semantic);
}

function isModuleTitle(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /^【(课程标准|学习目标|重点难点|知识清单).+?】?$/.test(semantic) || containsAny(semantic, ["课程标准", "学习目标", "重点难点", "知识清单"]);
}

function isPromptTitle(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /^(导思|自由展|总结|小结|提示|任务)[:：]/.test(semantic) || semantic.length <= 12 && /[:：]$/.test(semantic);
}

function isStageTitleText(text: string, tag?: string) {
  const semantic = normalizeForSemanticDetection(text);
  const isHtmlTopLevel = /^h1$/.test(tag ?? "");
  return (
    isHtmlTopLevel ||
    semantic.includes("环节设计") ||
    semantic.includes("导环节") ||
    semantic.includes("思环节") ||
    semantic.includes("议环节") ||
    semantic.includes("展环节") ||
    semantic.includes("评环节") ||
    semantic.includes("检环节") ||
    /^[一二三四五六七八九十]+[、.．](课题基本信息|课程标准|学习目标|重点难点|教学过程设计|板书设计)/.test(semantic)
  );
}

function isEvaluationTaskTitle(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /^评\d/.test(semantic);
}

function detectTextSemanticRole(text: string, blockKind: SourceBlock["blockKind"], tag?: string): SemanticRole {
  if (detectVisibility(text) === "teacherNote") return "teacherNote";
  if (detectVisibility(text) === "ignore") return "ignore";
  if (blockKind !== "title") return "bodyText";
  if (isStageTitleText(text, tag)) return "stageTitle";
  if (isEvaluationTaskTitle(text)) return "taskTitle";
  if (isModuleTitle(text)) return normalizeForSemanticDetection(text).includes("知识清单") ? "summaryTitle" : "moduleTitle";
  if (isChineseEnumeratedTopic(text) || isNumericEnumeratedTopic(text)) return "topicTitle";
  if (isPromptTitle(text)) return "promptTitle";
  if (detectGroupHint(text) === "summary") return "summaryTitle";
  return "promptTitle";
}

function detectVisualWeight(blockKind: SourceBlock["blockKind"], rawText: string, table?: { headers: string[]; rows: string[][] }): VisualWeight {
  if (blockKind === "image") return "medium";
  if (blockKind === "bitmapRegion" || blockKind === "pageSnapshot") return "heavy";
  if (blockKind !== "table") return "none";
  const columns = Math.max(table?.headers.length ?? 0, ...(table?.rows ?? []).map((row) => row.length), 0);
  const rows = (table?.headers.length ? 1 : 0) + (table?.rows.length ?? 0);
  if (rows >= 4 || columns >= 4 || rawText.length >= 220) return "heavy";
  return "medium";
}

function defaultSemanticRole(block: DraftSourceBlock): SemanticRole {
  if (block.visibility === "teacherNote") return "teacherNote";
  if (block.visibility === "ignore") return "ignore";
  if (block.blockKind === "list") return "list";
  if (block.blockKind === "table") return "table";
  if (block.editableLevel === "bitmap") return "visual";
  if (block.blockKind === "title" || block.blockKind === "paragraph") {
    return detectTextSemanticRole(block.rawText, block.blockKind, block.rawHtml ? undefined : undefined);
  }
  return "general";
}

function enrichSourceBlock(block: DraftSourceBlock): SourceBlock {
  const semanticRole = block.semanticRole ?? defaultSemanticRole(block);
  return {
    ...block,
    semanticRole,
    topicStart: block.topicStart ?? (semanticRole === "topicTitle" || semanticRole === "summaryTitle"),
    taskLevel: block.taskLevel ?? (semanticRole === "taskTitle" ? 2 : semanticRole === "stageTitle" ? 1 : 0),
    visualWeight: block.visualWeight ?? detectVisualWeight(block.blockKind, block.rawText, block.table),
    clusterId: block.clusterId
  };
}

function isSemanticTitle(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  if (!semantic) {
    return false;
  }
  return (
    /^【.+】/.test(semantic) ||
    /^[（(][一二三四五六七八九十]+[)）]/.test(semantic) ||
    /^[一二三四五六七八九十]+[、.．]/.test(semantic) ||
    containsAny(semantic, ["环节设计", "知识清单", "课堂小结", "课程标准", "学习目标"]) ||
    /^(导|思|议|展|评|检)：/.test(semantic) ||
    /^评\d/.test(semantic)
  );
}

function isChineseLessonHeading(text: string) {
  return isSemanticTitle(text);
}

function detectHeadingStrength(text: string, blockKind: SourceBlock["blockKind"], tag?: string) {
  if (blockKind !== "title") {
    return "none" as const;
  }
  if (/^h[1-3]$/.test(tag ?? "") || isChineseLessonHeading(text)) {
    return "strong" as const;
  }
  return "soft" as const;
}

function detectHeadingSemantics(text: string, blockKind: SourceBlock["blockKind"], tag?: string) {
  if (blockKind !== "title") {
    return {
      headingStrength: "none" as const,
      headingLevel: 0 as const,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false
    };
  }

  const semantic = normalizeForSemanticDetection(text);
  const isHtmlMajor = /^h1$/.test(tag ?? "");
  const isHtmlSection = /^h2$/.test(tag ?? "");
  const isHtmlMinor = /^h[3-6]$/.test(tag ?? "");
  const isStageTitle = isStageTitleText(text, tag);
  const isTaskTitle = isEvaluationTaskTitle(text);
  const isTopicTitle = isChineseEnumeratedTopic(text) || isNumericEnumeratedTopic(text);
  const isSemanticSubTitle =
    semantic.startsWith("总结") ||
    semantic.startsWith("知识清单") ||
    semantic.startsWith("练习") ||
    semantic.startsWith("检测") ||
    semantic.startsWith("课堂小结");

  if (isHtmlMajor || isStageTitle) {
    return {
      headingStrength: "strong" as const,
      headingLevel: 1 as const,
      pageBreakPolicy: "hard" as const,
      sectionBoundary: true
    };
  }

  if (isTaskTitle) {
    return {
      headingStrength: "soft" as const,
      headingLevel: 2 as const,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false
    };
  }

  if (isHtmlSection || isHtmlMinor || isSemanticSubTitle || isTopicTitle || isChineseLessonHeading(text)) {
    return {
      headingStrength: "soft" as const,
      headingLevel: 2 as const,
      pageBreakPolicy: "soft" as const,
      sectionBoundary: false
    };
  }

  return {
    headingStrength: detectHeadingStrength(text, blockKind, tag),
    headingLevel: 3 as const,
    pageBreakPolicy: "soft" as const,
    sectionBoundary: false
  };
}

function classifyTextBlock(text: string, tag?: string) {
  const blockKind = /^h[1-6]$/.test(tag ?? "") || isSemanticTitle(text) || isChineseLessonHeading(text) ? ("title" as const) : ("paragraph" as const);
  const headingSemantics = detectHeadingSemantics(text, blockKind, tag);
  const semanticRole = detectTextSemanticRole(text, blockKind, tag);
  return {
    blockKind,
    visibility: detectVisibility(text),
    groupHint: detectGroupHint(text),
    canSplit: blockKind !== "title",
    headingStrength: headingSemantics.headingStrength,
    headingLevel: headingSemantics.headingLevel,
    pageBreakPolicy: headingSemantics.pageBreakPolicy,
    sectionBoundary: headingSemantics.sectionBoundary,
    semanticRole,
    topicStart: semanticRole === "topicTitle" || semanticRole === "summaryTitle",
    taskLevel: semanticRole === "taskTitle" ? 2 : semanticRole === "stageTitle" ? 1 : 0,
    visualWeight: "none" as const,
    titleLevel: /^h[1-6]$/.test(tag ?? "") ? Number((tag ?? "h2").slice(1)) : blockKind === "title" ? 2 : undefined
  };
}

function paginateBySections(blocks: SourceBlock[], fallbackTitle: string): ParsedPage[] {
  const pages: ParsedPage[] = [];
  let pageNumber = 1;
  let currentIds: string[] = [];
  let currentTitle = fallbackTitle;
  let currentWeight = 0;

  for (const block of blocks) {
    const startsSection = block.visibility === "student" && block.pageBreakPolicy === "hard";
    const weight =
      block.visibility !== "student"
        ? 0.4
        : block.editableLevel === "bitmap"
          ? 3
          : block.editableLevel === "table"
            ? 3
            : Math.max(1, Math.ceil(block.rawText.length / 180));
    if (currentIds.length > 0 && (startsSection || currentWeight + weight > 7)) {
      pushPage(pages, pageNumber, currentIds, currentTitle);
      pageNumber += 1;
      currentIds = [];
      currentWeight = 0;
    }
    currentIds.push(block.id);
    currentWeight += weight;
    if (block.blockKind === "title" && block.rawText) {
      currentTitle = block.rawText;
    }
  }

  pushPage(pages, pageNumber, currentIds, currentTitle);
  return pages.length > 0 ? pages : [{ pageNumber: 1, title: fallbackTitle, blockIds: [] }];
}

function attachSectionMetadata(blocks: SourceBlock[]) {
  let currentSectionId: string | undefined;
  let currentSectionTitle: string | undefined;
  let currentClusterId: string | undefined;

  return blocks.map((block) => {
    if (block.visibility === "student" && block.headingLevel === 1) {
      currentSectionId = block.id;
      currentSectionTitle = block.rawText;
      currentClusterId = block.id;
      return {
        ...block,
        clusterId: currentClusterId,
        sectionTitle: block.rawText,
        parentSectionId: undefined
      };
    }
    if (
      block.visibility === "student" &&
      block.blockKind === "title" &&
      ["moduleTitle", "topicTitle", "taskTitle", "summaryTitle"].includes(block.semanticRole)
    ) {
      currentClusterId = block.id;
    }
    return {
      ...block,
      clusterId: block.clusterId ?? currentClusterId ?? currentSectionId,
      sectionTitle: currentSectionTitle,
      parentSectionId: currentSectionId
    };
  });
}

function normalizeHeaders(headers: string[]) {
  return headers.map((item) => cleanText(item)).filter(Boolean);
}

function normalizeRows(rows: string[][]) {
  return rows
    .map((row) => row.map((cell) => cleanText(cell)))
    .filter((row) => row.some(Boolean));
}

function isSimpleTable(headers: string[], rows: string[][]) {
  if (!headers.length && !rows.length) {
    return false;
  }
  if (headers.length > 6) {
    return false;
  }
  if (rows.length > 12) {
    return false;
  }
  return rows.every((row) => row.length <= 6 && row.join("").length <= 300);
}

async function createBitmapFromHtmlTable(html: string, targetPath: string) {
  const svg = `
    <svg xmlns="http://www.w3.org/2000/svg" width="1400" height="900">
      <foreignObject width="100%" height="100%">
        <div xmlns="http://www.w3.org/1999/xhtml" style="font-family: Microsoft YaHei, Arial, sans-serif; font-size: 24px; background: white; padding: 24px;">
          ${html}
        </div>
      </foreignObject>
    </svg>
  `;
  await sharp(Buffer.from(svg)).png().toFile(targetPath);
}

async function persistDocxImage(params: {
  imageBuffer: Buffer;
  contentType: string;
  assetsDir: string;
}) {
  const mimeType = params.contentType.toLowerCase();
  const ext = mimeType.split("/")[1] ?? "png";
  const needsPng =
    mimeType.includes("tiff") ||
    mimeType.includes("bmp") ||
    mimeType.includes("gif") ||
    mimeType.includes("emf") ||
    mimeType.includes("wmf");

  if (needsPng) {
    const pngPath = path.join(params.assetsDir, `${createId("docx_image")}.png`);
    try {
      await sharp(params.imageBuffer).png().toFile(pngPath);
      return { filePath: pngPath, mimeType: "image/png" };
    } catch {
      const fallbackPath = path.join(params.assetsDir, `${createId("docx_image")}.${ext}`);
      await writeFile(fallbackPath, params.imageBuffer);
      return { filePath: fallbackPath, mimeType: params.contentType };
    }
  }

  const filePath = path.join(params.assetsDir, `${createId("docx_image")}.${ext}`);
  await writeFile(filePath, params.imageBuffer);
  return { filePath, mimeType: params.contentType };
}

function createImageBlock(params: {
  src: string;
  altText: string;
  sourcePage: number;
  order: number;
  pushBlock: (block: DraftSourceBlock) => void;
  assets: DocumentAsset[];
}) {
  const src = String(params.src ?? "").trim();
  if (!src) {
    return;
  }
  const assetId = createId("asset");
  const mimeType =
    src.startsWith("data:image/") && src.includes(";")
      ? src.slice("data:".length, src.indexOf(";"))
      : src.toLowerCase().endsWith(".jpg") || src.toLowerCase().endsWith(".jpeg")
        ? "image/jpeg"
        : "image/png";
  params.assets.push({
    id: assetId,
    kind: "image",
    sourcePage: params.sourcePage,
    absolutePath: src.startsWith("data:image/") ? undefined : src,
    dataUri: src.startsWith("data:image/") ? src : undefined,
    mimeType,
    title: params.altText || "Image"
  });
  params.pushBlock({
    id: createId("block"),
    sourcePage: params.sourcePage,
    order: params.order,
    blockKind: "image",
    editableLevel: "bitmap",
    canSplit: false,
    rawText: cleanText(params.altText || "Image"),
    visibility: "student",
    groupHint: "visual",
    headingStrength: "none",
    headingLevel: 0,
    pageBreakPolicy: "auto",
    sectionBoundary: false,
    assetId
  });
}

function extractParagraphTextAndImages(element: ReturnType<typeof load> extends (...args: never[]) => infer T ? T : never) {
  const cloned = element.clone();
  const imageNodes = cloned.find("img").toArray();
  cloned.find("img").remove();
  return {
    text: cleanText(cloned.text()),
    imageNodes
  };
}

function normalizeInlineNodeText(rawText: string) {
  return cleanText(rawText).replace(/\s*\n\s*/g, "\n");
}

function getTagName(node: unknown) {
  if (!node || typeof node !== "object") {
    return "";
  }
  const tagName = (node as { tagName?: unknown }).tagName;
  return typeof tagName === "string" ? tagName.toLowerCase() : "";
}

function extractDirectTextAndImages(
  $: ReturnType<typeof load>,
  element: ReturnType<typeof load> extends (...args: never[]) => infer T ? T : never
) {
  const parts: string[] = [];
  const imageNodes: ReturnType<typeof element.toArray> = [];

  element.contents().each((_, child) => {
    if (child.type === "text") {
      const text = normalizeInlineNodeText($(child).text());
      if (text) {
        parts.push(text);
      }
      return;
    }

    if (child.type !== "tag") {
      return;
    }

    const childElement = $(child);
    const tag = getTagName(child);
    if (!tag) {
      return;
    }

    if (tag === "img") {
      imageNodes.push(child);
      return;
    }

    if (tag === "br") {
      parts.push("\n");
      return;
    }

    if (["strong", "b", "em", "i", "span", "a", "code", "small", "mark"].includes(tag)) {
      const text = normalizeInlineNodeText(childElement.text());
      if (text) {
        parts.push(text);
      }
    }
  });

  return {
    text: cleanText(parts.join(" ").replace(/ ?\n ?/g, "\n")),
    imageNodes
  };
}

function pushImagesFromNodes(params: {
  $: ReturnType<typeof load>;
  imageNodes: ArrayLike<unknown>;
  sourcePage: number;
  order: number;
  pushBlock: (block: DraftSourceBlock) => void;
  assets: DocumentAsset[];
}) {
  Array.from(params.imageNodes).forEach((imageNode) => {
    const imageElement = params.$(imageNode as Parameters<typeof params.$>[0]);
    createImageBlock({
      src: imageElement.attr("src") ?? "",
      altText: cleanText(imageElement.attr("alt") ?? ""),
      sourcePage: params.sourcePage,
      order: params.order,
      pushBlock: params.pushBlock,
      assets: params.assets
    });
  });
}

async function parseDocx(params: ParseParams): Promise<DocumentParseResult> {
  const assetsDir = await ensureAssetsDir(params.taskDir);
  const buffer = await readFile(params.filePath);
  const mammothAny = mammoth as any;
  const result = await mammoth.convertToHtml(
    { buffer },
    {
      convertImage: mammothAny.images.imgElement(async (image: {
        contentType: string;
        read: (encoding: "base64") => Promise<string>;
      }) => {
        const imageBuffer = Buffer.from(await image.read("base64"), "base64");
        const persisted = await persistDocxImage({
          imageBuffer,
          contentType: image.contentType,
          assetsDir
        });
        return { src: persisted.filePath };
      })
    }
  );
  const html = result.value;
  const $ = load(html);
  const blocks: SourceBlock[] = [];
  const assets: DocumentAsset[] = [];
  let order = 1;
  let pageNumber = 1;
  let documentTitle = path.parse(params.fileName).name;

  const pushBlock = (block: DraftSourceBlock) => {
    blocks.push(enrichSourceBlock(block));
    order += 1;
  };

  $("body")
    .children()
    .each((_, node) => {
      const element = $(node);
      const tag = getTagName(node);
      if (!tag) {
        return;
      }

      if (/^h[1-6]$/.test(tag)) {
        const text = cleanText(element.text());
        if (!text) {
          return;
        }
        if (blocks.length === 0) {
          documentTitle = text;
        }
        const classified = classifyTextBlock(text, tag);
        pushBlock({
          id: createId("block"),
          sourcePage: pageNumber,
          order,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: text,
          rawHtml: $.html(node),
          titleLevel: Number(tag.slice(1)),
          headingStrength: classified.headingStrength,
          headingLevel: classified.headingLevel,
          pageBreakPolicy: classified.pageBreakPolicy,
          sectionBoundary: classified.sectionBoundary,
          semanticRole: classified.semanticRole,
          topicStart: classified.topicStart,
          taskLevel: classified.taskLevel,
          visualWeight: classified.visualWeight,
          visibility: classified.visibility,
          groupHint: classified.groupHint
        });
        return;
      }

      if (tag === "p") {
        const { text, imageNodes } = extractParagraphTextAndImages(element);
        if (text) {
          const classified = classifyTextBlock(text, tag);
          pushBlock({
            id: createId("block"),
            sourcePage: pageNumber,
            order,
            blockKind: classified.blockKind,
            editableLevel: "text",
            canSplit: classified.canSplit,
            rawText: text,
            rawHtml: $.html(node),
            titleLevel: classified.titleLevel,
            headingStrength: classified.headingStrength,
            headingLevel: classified.headingLevel,
            pageBreakPolicy: classified.pageBreakPolicy,
            sectionBoundary: classified.sectionBoundary,
            semanticRole: classified.semanticRole,
            topicStart: classified.topicStart,
            taskLevel: classified.taskLevel,
            visualWeight: classified.visualWeight,
            visibility: classified.visibility,
            groupHint: classified.groupHint
          });
        }
        imageNodes.forEach((imageNode) => {
          const imageElement = $(imageNode);
          createImageBlock({
            src: imageElement.attr("src") ?? "",
            altText: cleanText(imageElement.attr("alt") ?? ""),
            sourcePage: pageNumber,
            order,
            pushBlock,
            assets
          });
        });
        return;
      }

      if (tag === "ul" || tag === "ol") {
        const items = element
          .find("li")
          .toArray()
          .map((item) => cleanText($(item).text()))
          .filter(Boolean);
        if (!items.length) {
          return;
        }
        pushBlock({
          id: createId("block"),
          sourcePage: pageNumber,
          order,
          blockKind: "list",
          editableLevel: "text",
          canSplit: true,
          rawText: items.map((item, index) => `${index + 1}. ${item}`).join("\n"),
          rawHtml: $.html(node),
          visibility: detectVisibility(items.join(" ")),
          groupHint: detectGroupHint(items.join(" ")),
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false
        });
        return;
      }

      if (tag === "table") {
        const rows = element
          .find("tr")
          .toArray()
          .map((tr) =>
            $(tr)
              .find("th,td")
              .toArray()
              .map((cell) => cleanText($(cell).text()))
          )
          .filter((row) => row.some(Boolean));
        if (!rows.length) {
          return;
        }
        const firstRowThCount = element.find("tr").first().find("th").length;
        const headers = firstRowThCount > 0 ? normalizeHeaders(rows[0] ?? []) : [];
        const bodyRows = normalizeRows(firstRowThCount > 0 ? rows.slice(1) : rows);
        if (isSimpleTable(headers, bodyRows)) {
          pushBlock({
            id: createId("block"),
            sourcePage: pageNumber,
            order,
            blockKind: "table",
            editableLevel: "table",
            canSplit: false,
            rawText: bodyRows.map((row) => row.join(" | ")).join("\n"),
            rawHtml: $.html(node),
            visibility: detectVisibility(element.text()),
            groupHint: detectGroupHint(element.text()),
            headingStrength: "none",
            headingLevel: 0,
            pageBreakPolicy: "auto",
            sectionBoundary: false,
            table: {
              headers,
              rows: bodyRows
            }
          });
          return;
        }

        const assetId = createId("asset");
        const assetPath = path.join(assetsDir, `${assetId}.png`);
        createBitmapFromHtmlTable($.html(node), assetPath).catch(() => undefined);
        assets.push({
          id: assetId,
          kind: "bitmap",
          sourcePage: pageNumber,
          absolutePath: assetPath,
          mimeType: "image/png",
          title: "Complex table snapshot"
        });
        pushBlock({
          id: createId("block"),
          sourcePage: pageNumber,
          order,
          blockKind: "bitmapRegion",
          editableLevel: "bitmap",
          canSplit: false,
          rawText: cleanText(element.text()),
          rawHtml: $.html(node),
          visibility: detectVisibility(element.text()),
          groupHint: detectGroupHint(element.text()),
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          assetId
        });
        return;
      }

      if (tag === "img") {
        createImageBlock({
          src: element.attr("src") ?? "",
          altText: cleanText(element.attr("alt") ?? ""),
          sourcePage: pageNumber,
          order,
          pushBlock,
          assets
        });
      }
    });

  const semanticBlocks = attachSectionMetadata(blocks);
  const pages = paginateBySections(semanticBlocks, documentTitle);

  return documentParseResultSchema.parse({
    sourceType: "docx",
    fileName: params.fileName,
    title: documentTitle,
    pages,
    blocks: semanticBlocks,
    assets,
    warnings: result.messages.map((item) => item.message)
  });
}

async function parseHtml(params: ParseParams): Promise<DocumentParseResult> {
  const content = await readFile(params.filePath, "utf8");
  const $ = load(content);
  const blocks: SourceBlock[] = [];
  const assets: DocumentAsset[] = [];
  let order = 1;
  const pageNumber = 1;
  const title = cleanText($("title").first().text()) || path.parse(params.fileName).name;

  const pushBlock = (block: DraftSourceBlock) => {
    blocks.push(enrichSourceBlock(block));
    order += 1;
  };

  const walkNode = (node: Parameters<typeof $>[0]) => {
    if (!node) {
      return;
    }
    const element = $(node);
    const tag = getTagName(node);
    if (!tag) {
      return;
    }

    if (["script", "style", "noscript", "template", "svg", "canvas"].includes(tag)) {
      return;
    }

    if (/^h[1-6]$/.test(tag)) {
      const text = cleanText(element.text());
      if (!text) {
        return;
      }
      const classified = classifyTextBlock(text, tag);
      pushBlock({
        id: createId("block"),
        sourcePage: pageNumber,
        order,
        blockKind: "title",
        editableLevel: "text",
        canSplit: false,
        rawText: text,
        rawHtml: $.html(node),
        titleLevel: Number(tag.slice(1)),
        headingStrength: classified.headingStrength,
        headingLevel: classified.headingLevel,
        pageBreakPolicy: classified.pageBreakPolicy,
        sectionBoundary: classified.sectionBoundary,
        semanticRole: classified.semanticRole,
        topicStart: classified.topicStart,
        taskLevel: classified.taskLevel,
        visualWeight: classified.visualWeight,
        visibility: classified.visibility,
        groupHint: classified.groupHint
      });
      return;
    }

    if (tag === "p") {
      const { text, imageNodes } = extractParagraphTextAndImages(element);
      if (text) {
        const classified = classifyTextBlock(text, tag);
        pushBlock({
          id: createId("block"),
          sourcePage: pageNumber,
          order,
          blockKind: classified.blockKind,
          editableLevel: "text",
          canSplit: classified.canSplit,
          rawText: text,
          rawHtml: $.html(node),
          titleLevel: classified.titleLevel,
          headingStrength: classified.headingStrength,
          headingLevel: classified.headingLevel,
          pageBreakPolicy: classified.pageBreakPolicy,
          sectionBoundary: classified.sectionBoundary,
          semanticRole: classified.semanticRole,
          topicStart: classified.topicStart,
          taskLevel: classified.taskLevel,
          visualWeight: classified.visualWeight,
          visibility: classified.visibility,
          groupHint: classified.groupHint
        });
      }
      pushImagesFromNodes({
        $,
        imageNodes,
        sourcePage: pageNumber,
        order,
        pushBlock,
        assets
      });
      return;
    }

    if (tag === "ul" || tag === "ol") {
      const items = element
        .children("li")
        .toArray()
        .map((item) => cleanText($(item).text()))
        .filter(Boolean);
      if (!items.length) {
        return;
      }
      pushBlock({
        id: createId("block"),
        sourcePage: pageNumber,
        order,
        blockKind: "list",
        editableLevel: "text",
        canSplit: true,
        rawText: items.map((item, index) => `${index + 1}. ${item}`).join("\n"),
        rawHtml: $.html(node),
        visibility: detectVisibility(items.join(" ")),
        groupHint: detectGroupHint(items.join(" ")),
        headingStrength: "none",
        headingLevel: 0,
        pageBreakPolicy: "auto",
        sectionBoundary: false
      });
      return;
    }

    if (tag === "table") {
      const rows = element
        .find("tr")
        .toArray()
        .map((tr) =>
          $(tr)
            .find("th,td")
            .toArray()
            .map((cell) => cleanText($(cell).text()))
        )
        .filter((row) => row.some(Boolean));
      if (!rows.length) {
        return;
      }
      const firstRowThCount = element.find("tr").first().find("th").length;
      const headers = firstRowThCount > 0 ? normalizeHeaders(rows[0] ?? []) : [];
      const bodyRows = normalizeRows(firstRowThCount > 0 ? rows.slice(1) : rows);
      pushBlock({
        id: createId("block"),
        sourcePage: pageNumber,
        order,
        blockKind: isSimpleTable(headers, bodyRows) ? "table" : "bitmapRegion",
        editableLevel: isSimpleTable(headers, bodyRows) ? "table" : "bitmap",
        canSplit: false,
        rawText: cleanText(element.text()),
          rawHtml: $.html(node),
          visibility: detectVisibility(element.text()),
          groupHint: detectGroupHint(element.text()),
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          ...(isSimpleTable(headers, bodyRows)
          ? {
              table: {
                headers,
                rows: bodyRows
              }
            }
          : {})
      });
      return;
    }

    if (tag === "img") {
      createImageBlock({
        src: element.attr("src") ?? "",
        altText: cleanText(element.attr("alt") ?? ""),
        sourcePage: pageNumber,
        order,
        pushBlock,
        assets
      });
      return;
    }

    if (["div", "section", "article", "main", "aside", "header", "footer"].includes(tag)) {
      const childElements = element
        .contents()
        .toArray()
        .filter((child) => child.type === "tag");
      const hasStructuralChildren = childElements.some((child) => {
        const childTag = getTagName(child);
        return ["div", "section", "article", "main", "aside", "header", "footer", "p", "ul", "ol", "table"].includes(childTag) || /^h[1-6]$/.test(childTag);
      });

      const { text, imageNodes } = extractDirectTextAndImages($, element);
      if (text) {
        const classified = classifyTextBlock(text, tag);
        pushBlock({
          id: createId("block"),
          sourcePage: pageNumber,
          order,
          blockKind: classified.blockKind,
          editableLevel: "text",
          canSplit: classified.canSplit,
          rawText: text,
          rawHtml: $.html(node),
          titleLevel: classified.titleLevel,
          headingStrength: classified.headingStrength,
          headingLevel: classified.headingLevel,
          pageBreakPolicy: classified.pageBreakPolicy,
          sectionBoundary: classified.sectionBoundary,
          semanticRole: classified.semanticRole,
          topicStart: classified.topicStart,
          taskLevel: classified.taskLevel,
          visualWeight: classified.visualWeight,
          visibility: classified.visibility,
          groupHint: classified.groupHint
        });
      }
      pushImagesFromNodes({
        $,
        imageNodes,
        sourcePage: pageNumber,
        order,
        pushBlock,
        assets
      });

      if (hasStructuralChildren) {
        childElements.forEach((child) => walkNode(child));
      }
      return;
    }

    const fallbackText = cleanText(element.text());
    if (fallbackText) {
      const classified = classifyTextBlock(fallbackText, tag);
      pushBlock({
        id: createId("block"),
        sourcePage: pageNumber,
        order,
        blockKind: classified.blockKind,
        editableLevel: "text",
        canSplit: classified.canSplit,
        rawText: fallbackText,
        rawHtml: $.html(node),
        titleLevel: classified.titleLevel,
        headingStrength: classified.headingStrength,
        headingLevel: classified.headingLevel,
        pageBreakPolicy: classified.pageBreakPolicy,
        sectionBoundary: classified.sectionBoundary,
        semanticRole: classified.semanticRole,
        topicStart: classified.topicStart,
        taskLevel: classified.taskLevel,
        visualWeight: classified.visualWeight,
        visibility: classified.visibility,
        groupHint: classified.groupHint
      });
    }
  };

  $("body")
    .contents()
    .toArray()
    .filter((node) => node.type === "tag")
    .forEach((node) => walkNode(node));

  const semanticBlocks = attachSectionMetadata(blocks);
  const pages = paginateBySections(semanticBlocks, title);
  return documentParseResultSchema.parse({
    sourceType: "html",
    fileName: params.fileName,
    title,
    pages,
    blocks: semanticBlocks,
    assets,
    warnings: []
  });
}

async function parsePdfFile(params: ParseParams): Promise<DocumentParseResult> {
  const buffer = await readFile(params.filePath);
  const result = await pdf(buffer);
  const paragraphs = splitParagraphs(result.text);
  const blocks: SourceBlock[] = [];
  const pages: ParsedPage[] = [];
  const warnings = ["PDF support is text-first in v1. Complex layouts may need bitmap fallback in a later iteration."];
  let order = 1;
  let pageNumber = 1;
  let currentPageBlockIds: string[] = [];

  const estimatedBlocksPerPage = 6;
  for (const paragraph of paragraphs) {
    const block: SourceBlock = enrichSourceBlock({
      id: createId("block"),
      sourcePage: pageNumber,
      order,
      blockKind: order === 1 ? "title" : "paragraph",
      editableLevel: "text",
      canSplit: true,
      rawText: paragraph,
      visibility: detectVisibility(paragraph),
      groupHint: detectGroupHint(paragraph),
      headingStrength: order === 1 ? "strong" : "none",
      headingLevel: order === 1 ? 1 : 0,
      pageBreakPolicy: order === 1 ? "hard" : "auto",
      sectionBoundary: order === 1
    });
    blocks.push(block);
    currentPageBlockIds.push(block.id);
    order += 1;
    if (currentPageBlockIds.length >= estimatedBlocksPerPage) {
      pushPage(pages, pageNumber, currentPageBlockIds, pageNumber === 1 ? paragraph : `Page ${pageNumber}`);
      pageNumber += 1;
      currentPageBlockIds = [];
    }
  }

  if (currentPageBlockIds.length > 0 || pages.length === 0) {
    pushPage(pages, pageNumber, currentPageBlockIds, pages.length === 0 ? path.parse(params.fileName).name : `Page ${pageNumber}`);
  }

  return documentParseResultSchema.parse({
    sourceType: "pdf",
    fileName: params.fileName,
    title: cleanText(paragraphs[0] ?? path.parse(params.fileName).name),
    pages,
    blocks,
    assets: [],
    warnings
  });
}

async function parseText(params: ParseParams): Promise<DocumentParseResult> {
  const text = await readFile(params.filePath, "utf8");
  const paragraphs = splitParagraphs(text);
  const blocks = paragraphs.map((paragraph, index) => enrichSourceBlock({
    id: createId("block"),
    sourcePage: 1,
    order: index + 1,
    blockKind: index === 0 ? ("title" as const) : ("paragraph" as const),
    editableLevel: "text" as const,
    canSplit: true,
    rawText: paragraph,
    visibility: detectVisibility(paragraph),
    groupHint: detectGroupHint(paragraph),
    headingStrength: index === 0 ? ("strong" as const) : ("none" as const),
    headingLevel: index === 0 ? 1 : 0,
    pageBreakPolicy: index === 0 ? ("hard" as const) : ("auto" as const),
    sectionBoundary: index === 0
  }));
  return documentParseResultSchema.parse({
    sourceType: "text",
    fileName: params.fileName,
    title: cleanText(paragraphs[0] ?? path.parse(params.fileName).name),
    pages: [{ pageNumber: 1, title: cleanText(paragraphs[0] ?? ""), blockIds: blocks.map((item) => item.id) }],
    blocks,
    assets: [],
    warnings: []
  });
}

export async function parseDocument(params: ParseParams): Promise<DocumentParseResult> {
  const sourceType = detectSourceType(params.fileName);

  if (sourceType === "docx") {
    return parseDocx(params);
  }
  if (sourceType === "html") {
    return parseHtml(params);
  }
  if (sourceType === "pdf") {
    return parsePdfFile(params);
  }
  if (sourceType === "text") {
    return parseText(params);
  }

  throw new AppError(errorCodes.unsupportedFileType, "Unsupported file type. Please upload docx, pdf, html, or txt.", 400, {
    fileName: params.fileName
  });
}

