import { mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import mammoth from "mammoth";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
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
import { createId, detectSourceType, splitParagraphs, cleanText, escapeHtml } from "../utils";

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

type DocxNumberingLevel = {
  ilvl: number;
  numFmt: string;
  lvlText: string;
  start: number;
};

type DocxNumberingDefinition = {
  abstractNumId: string;
  levels: Map<number, DocxNumberingLevel>;
};

type DocxNumberingContext = {
  numToAbstract: Map<string, string>;
  abstracts: Map<string, DocxNumberingDefinition>;
  counters: Map<string, number[]>;
};

type DocxImageReference = {
  relationshipId: string;
  target: string;
};

type PersistedDocxImageAsset = {
  assetId: string;
  absolutePath?: string;
  dataUri?: string;
  mimeType: string;
};

type DocxSequenceItem =
  | {
      kind: "paragraph";
      text: string;
      formula?: { ommlXml: string; textFallback: string; displayMode: "inline" | "block"; formulaType: "math" | "chemistry" };
      inlineSegments?: Array<
        | { kind: "text"; text: string; underline?: boolean }
        | {
            kind: "formula";
            text: string;
            formula: { ommlXml: string; textFallback: string; displayMode: "inline" | "block"; formulaType: "math" | "chemistry" };
          }
        | {
            kind: "image";
            text: string;
            imageRef: string;
            width?: number;
            height?: number;
          }
      >;
    }
  | { kind: "table"; rows: string[][] }
  | { kind: "image" };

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
  "Teacher note",
  "Teacher notes",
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
    /^(teacher\s+notes?|teaching\s+notes?|teacher\s+remark|teacher\s+remarks?)\s*[:：]/i.test(normalized) ||
    /^(å¤‡è¯¾|è®¾è®¡|澶囪|璁捐)/.test(normalized) ||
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
  return /^\d+[、.．]/.test(semantic) && !isLongEnumeratedInstructionText(text);
}

function isBiologyNumberedBodyTopic(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /^\d+[、.．]/.test(semantic) && !/[?？]|[A-D][、.．]/.test(semantic) && semantic.length >= 6 && semantic.length <= 28;
}

function isBracketedNumericTopic(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /^[（(]\d+[)）]/.test(semantic);
}

function isHierarchicalNumericHeading(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /^\d+[.．][^0-9]/.test(semantic) && !isLongEnumeratedInstructionText(text);
}

function isAlphabeticEnumeratedHeading(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  if (/^[A-D][.．、]/.test(semantic) || /^[A-D][)）]/.test(semantic)) {
    return false;
  }
  return /^[a-zA-Z][.．、][^a-zA-Z0-9]?/.test(semantic);
}

function isCircledOrdinalTitle(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /^[①②③④⑤⑥⑦⑧⑨⑩]\s*(?:[:：]?\s*[\u4e00-\u9fff]{1,8}|[\u4e00-\u9fff]{1,8})$/.test(semantic);
}

function isCircledOrdinalInstructionText(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  if (!/^[①②③④⑤⑥⑦⑧⑨⑩]/.test(semantic)) {
    return false;
  }
  const body = semantic.slice(1);
  if (!body) {
    return false;
  }
  if (/_{2,}/.test(body)) {
    return true;
  }
  return /^(?:建立|通过|把|将|用|由|按|根据|结合|分析|研究|证明|设|令|记|求|求出|写出|完成|判断|说明|尝试)/.test(body);
}

function isEnglishExerciseBodyLine(text: string) {
  const normalized = cleanText(text).replace(/\s+/g, " ").trim();
  if (!normalized) {
    return false;
  }
  const startsWithCircledOrdinal = /^[①②③④⑤⑥⑦⑧⑨⑩]/.test(normalized);
  const startsWithNumericOrdinal = /^(?:\(\d{1,2}\)|（\d{1,2}）|\d{1,2}[.．、])/.test(normalized);
  if (!startsWithCircledOrdinal && !startsWithNumericOrdinal) {
    return false;
  }
  const body = normalized
    .replace(/^[①②③④⑤⑥⑦⑧⑨⑩]\s*/, "")
    .replace(/^(?:\(\d{1,2}\)|（\d{1,2}）|\d{1,2}[.．、])\s*/, "");
  if (!body) {
    return false;
  }
  const englishLetterCount = (body.match(/[A-Za-z]/g) ?? []).length;
  return (
    englishLetterCount >= 12 &&
    (/_{2,}|translate|fill in|complete|choose|match|rewrite|answer/i.test(body) ||
      /[.?!,]/.test(body) ||
      body.length >= 36)
  );
}

function isEnglishPracticeCueBodyLine(text: string) {
  const normalized = cleanText(text).replace(/\s+/g, " ").trim();
  if (!normalized) {
    return false;
  }
  if (/^(?:[①②③④⑤⑥⑦⑧⑨⑩]|\(?\d{1,2}\)?[.．、]?)[\s]*【?\s*翻译\s*】?[:：]?$/.test(normalized)) {
    return true;
  }
  if (/^(?:[①②③④⑤⑥⑦⑧⑨⑩]|\(?\d{1,2}\)?[.．、]?)[\s]+[A-Za-z][A-Za-z' -]{1,40}$/.test(normalized)) {
    return true;
  }
  if (/^[A-Za-z][A-Za-z' -]{1,40}\s*\([^)]+\)$/.test(normalized)) {
    return true;
  }
  if (/^(?:答案及解析|解析|答案)\s*[:：]?$/.test(normalized)) {
    return true;
  }
  if (/^(?:\(?\d{1,2}\)?[.．、]?|[①②③④⑤⑥⑦⑧⑨⑩])\s*【?[^】]{1,10}】?$/.test(normalized)) {
    return true;
  }
  if (/^(?:answer key|answers?|analysis|translation|translate)\s*[:：]?$/i.test(normalized)) {
    return true;
  }
  return false;
}

function isEnglishNumberedCueLine(text: string) {
  const normalized = cleanText(text).replace(/\s+/g, " ").trim();
  if (!normalized) {
    return false;
  }
  const numberedPrefix = /^(?:\(?\d{1,2}\)?[.．、]?|[①②③④⑤⑥⑦⑧⑨⑩]|[IVXivx]+[.．、])\s*/.exec(normalized);
  if (!numberedPrefix) {
    return false;
  }
  const body = normalized.slice(numberedPrefix[0].length).trim();
  if (!body || body.length > 48) {
    return false;
  }
  if (/^(?:【?翻译】?|答案(?:及解析)?|解析|translate|translation|answer key|answers?)\s*[:：]?$/i.test(body)) {
    return true;
  }
  return /^[A-Za-z][A-Za-z' -]{1,32}$/.test(body);
}

function isEnglishLexicalCueBodyLine(text: string) {
  const normalized = cleanText(text).replace(/\s+/g, " ").trim();
  if (!normalized || normalized.length > 100) {
    return false;
  }
  if (/^(?:答案及解析|解析|答案)\s*[:：]?$/.test(normalized)) {
    return true;
  }
  if (/^[A-Za-z][A-Za-z' -]{0,40}\s*\((?:[^)]{1,24})\)$/.test(normalized)) {
    return true;
  }
  return /^[A-Za-z][A-Za-z' -]{0,40}\s*\/[^/]{1,24}\/$/.test(normalized);
}

function isEnglishVocabularyEntryBodyLine(text: string) {
  const normalized = cleanText(text).replace(/\s+/g, " ").trim();
  if (!normalized || normalized.length > 140) {
    return false;
  }
  const body = normalized
    .replace(/^(?:\(?\d{1,2}\)?[.\uFF0E\u3001]?|[①②③④⑤⑥⑦⑧⑨⑩])\s*/, "")
    .replace(/^[*•]\s*/, "")
    .trim();
  if (!body || !/[\u4e00-\u9fff]/.test(body)) {
    return false;
  }
  return /^(?:[A-Za-z][A-Za-z'/-]*)(?:\s+[A-Za-z][A-Za-z'/-]*){0,5}\s+(?:(?:n|v|vi|vt|adj|adv|prep|conj|pron|num|art|int|aux)\.)/.test(body);
}

function isEnglishVocabularyEntryBodyLineStrict(text: string) {
  const normalized = cleanText(text).replace(/\s+/g, " ").trim();
  if (!normalized || normalized.length > 140) {
    return false;
  }
  const body = normalized
    .replace(/^(?:\(?\d{1,2}\)?[.\uFF0E\u3001]?|[①②③④⑤⑥⑦⑧⑨⑩])\s*/, "")
    .replace(/^[*•]\s*/, "")
    .trim();
  if (!body || !/[\u4e00-\u9fff]/.test(body)) {
    return false;
  }
  const compactPosEntry =
    /^(?:[A-Za-z][A-Za-z'/-]*)(?:\s+[A-Za-z][A-Za-z'/-]*){0,5}(?:\s*)(?:n|v|vi|vt|vz|adj|adv|prep|conj|pron|num|art|int|aux)\.[\u4e00-\u9fff(（]/i;
  if (compactPosEntry.test(body)) {
    return true;
  }
  return /^(?:[A-Za-z][A-Za-z'/-]*)(?:\s+[A-Za-z][A-Za-z'/-]*){1,5}\s+[\u4e00-\u9fff(（]/.test(body);
}

function stripHeadingPrefix(text: string) {
  return normalizeForSemanticDetection(text)
    .replace(/^【/, "")
    .replace(/】$/, "")
    .replace(/^[（(][一二三四五六七八九十\d]+[)）]/, "")
    .replace(/^[一二三四五六七八九十]+[、.．]/, "")
    .replace(/^\d+[、.．]/, "")
    .replace(/^[a-zA-Z][.．、]/, "")
    .replace(/[:：]$/, "");
}

function isModuleTitle(text: string) {
  const semantic = stripHeadingPrefix(text);
  const englishSemantic = cleanText(text).toLowerCase().replace(/\s+/g, " ").trim();
  return (
    /^(课程标准|学习目标|教学目标|素养目标|核心素养|重点难点|知识清单)$/.test(semantic) ||
    /^(course standards?|learning objectives?|teaching objectives?|key points?( and difficulties)?|knowledge checklist)$/i.test(englishSemantic)
  );
}

function normalizeTeachingCue(text: string) {
  return stripHeadingPrefix(text)
    .replace(/^["']+/, "")
    .replace(/["']+$/, "")
    .replace(/["']+/g, "")
    .replace(/[：:]$/, "");
}

function isLikelyChineseSentence(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  return /[。！？；]/.test(semantic) || /[，,]/.test(semantic) || semantic.length >= 24;
}

function isLongEnumeratedInstructionText(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  const match = semantic.match(/^\d+[、.．](.+)$/);
  if (!match) {
    return false;
  }
  const body = match[1] ?? "";
  return body.length >= 18 || /[，,；;。！？]/.test(body);
}

function isChineseTeachingPromptTitle(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  const cue = normalizeTeachingCue(text);
  if (!cue || isLikelyChineseSentence(text)) {
    return false;
  }

  if (
    /^(展评笔记区|品析|赏析|研读|字音识别|字形辨析|文常积累|课堂活动|合作探究|问题探究|学习活动|学习任务|展示任务|评价任务|探究任务|笔记区|展示区|活动区)$/.test(
      cue
    )
  ) {
    return true;
  }

  if (/^展评(笔记区|展示区|活动区)?$/.test(cue)) {
    return true;
  }

  if (/^["']?展["']?["']?评["']?(笔记区|展示区|活动区)?$/.test(semantic)) {
    return true;
  }

  return (
    cue.length <= 12 &&
    /[:：]$/.test(semantic) &&
    /(品析|赏析|研读|识别|辨析|积累|探究|活动|任务|笔记区|展示区|活动区|归纳|总结|对比|思考|讨论|交流)$/.test(cue)
  );
}

function isCueLikePromptTitle(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  const cue = normalizeTeachingCue(text);
  if (!cue || isLikelyChineseSentence(text)) {
    return false;
  }

  if (/^(品析|赏析|研读|思考|归纳|总结|点评|提示|笔记区|展示区|活动区)$/.test(cue)) {
    return true;
  }

  return cue.length <= 10 && /[:：]$/.test(semantic);
}

function isPromptTitle(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  if (
    isEnglishExerciseBodyLine(text) ||
    isEnglishPracticeCueBodyLine(text) ||
    isEnglishNumberedCueLine(text) ||
    isEnglishVocabularyEntryBodyLineStrict(text) ||
    isEnglishLexicalCueBodyLine(text)
  ) {
    return false;
  }
  return (
    /^(导思|自由展|总结|小结|提示|任务)[:：]/.test(semantic) ||
    isChineseTeachingPromptTitle(text) ||
    (semantic.length <= 12 && /[:：]$/.test(semantic)) ||
    (semantic.length <= 20 && isCircledOrdinalTitle(semantic))
  );
}

function detectTitleKind(text: string, blockKind: SourceBlock["blockKind"]) {
  if (blockKind !== "title") {
    return undefined;
  }
  if (
    isStageTitleText(text) ||
    isModuleTitle(text) ||
    isChineseEnumeratedTopic(text) ||
    isNumericEnumeratedTopic(text) ||
    isBracketedNumericTopic(text) ||
    isHierarchicalNumericHeading(text) ||
    isAlphabeticEnumeratedHeading(text) ||
    isCircledOrdinalTitle(text) ||
    isEvaluationTaskTitle(text)
  ) {
    return "structural" as const;
  }
  if (isCueLikePromptTitle(text) || isChineseTeachingPromptTitle(text) || isPromptTitle(text)) {
    return "cue" as const;
  }
  return "cue" as const;
}

function isStageTitleText(text: string, tag?: string) {
  const semantic = normalizeForSemanticDetection(text);
  const isHtmlTopLevel = /^h1$/.test(tag ?? "");
  const normalizedBracketedStage = semantic.replace(/[()]/g, "（）").replace(/[【】\[\]]/g, "");
  return (
    isHtmlTopLevel ||
    /stage\s+design/i.test(text) ||
    semantic.includes("环节设计") ||
    semantic.includes("导环节") ||
    semantic.includes("思环节") ||
    semantic.includes("议环节") ||
    semantic.includes("展环节") ||
    semantic.includes("评环节") ||
    semantic.includes("检环节") ||
    /^[（(][一二三四五六七八九十]+[)）](导|思|议|展|评|检|讲评)/.test(normalizedBracketedStage) ||
    /^[（(][一二三四五六七八九十]+[)）].*(环节设计|讲评).*(分钟)?$/.test(normalizedBracketedStage) ||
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
  if (
    isEnglishExerciseBodyLine(text) ||
    isEnglishPracticeCueBodyLine(text) ||
    isEnglishNumberedCueLine(text) ||
    isEnglishVocabularyEntryBodyLineStrict(text) ||
    isEnglishLexicalCueBodyLine(text)
  ) return "bodyText";
  if (isChineseLessonTitleText(text)) return "moduleTitle";
  if (isStageTitleText(text, tag)) return "stageTitle";
  if (isEvaluationTaskTitle(text)) return "taskTitle";
  if (isModuleTitle(text)) return normalizeForSemanticDetection(text).includes("知识清单") ? "summaryTitle" : "moduleTitle";
  if (isChineseEnumeratedTopic(text)) return "topicTitle";
  if (isNumericEnumeratedTopic(text)) return isModuleTitle(text) ? "moduleTitle" : "topicTitle";
  if (isBracketedNumericTopic(text)) return "topicTitle";
  if (isAlphabeticEnumeratedHeading(text)) return "promptTitle";
  if (isHierarchicalNumericHeading(text)) return "promptTitle";
  if (isCircledOrdinalTitle(text)) return "promptTitle";
  if (isChineseTeachingPromptTitle(text)) return "promptTitle";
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
  const normalizedBlockKind =
    block.blockKind === "title" &&
    semanticRole === "bodyText" &&
    (
      isEnglishExerciseBodyLine(block.rawText) ||
      isEnglishPracticeCueBodyLine(block.rawText) ||
      isEnglishNumberedCueLine(block.rawText) ||
      isEnglishVocabularyEntryBodyLineStrict(block.rawText) ||
      isEnglishLexicalCueBodyLine(block.rawText)
    )
      ? "paragraph"
      : block.blockKind;
  return {
    ...block,
    blockKind: normalizedBlockKind,
    semanticRole,
    titleKind: normalizedBlockKind === "title" ? block.titleKind ?? detectTitleKind(block.rawText, normalizedBlockKind) : undefined,
    topicStart: block.topicStart ?? ((semanticRole === "topicTitle" && (block.headingLevel ?? 0) <= 2) || semanticRole === "summaryTitle"),
    taskLevel: block.taskLevel ?? (semanticRole === "taskTitle" ? 2 : semanticRole === "stageTitle" ? 1 : 0),
    visualWeight: block.visualWeight ?? detectVisualWeight(normalizedBlockKind, block.rawText, block.table),
    clusterId: block.clusterId
  };
}

function isSemanticTitle(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  if (!semantic) {
    return false;
  }
  if (isEnglishVocabularyEntryBodyLineStrict(text)) {
    return false;
  }
  if (isCircledOrdinalInstructionText(text)) {
    return false;
  }
  const isLongEnumeratedKnowledgeLine =
    (/^[①②③④⑤⑥⑦⑧⑨⑩]/.test(semantic) || /^\d+[、.．]/.test(semantic)) &&
    /[:：]/.test(semantic) &&
    semantic.length >= 20;
  if (isLongEnumeratedKnowledgeLine) {
    return false;
  }
  return (
    /^【.+】/.test(semantic) ||
    /^[（(][一二三四五六七八九十]+[)）]/.test(semantic) ||
    /^[（(]\d+[)）]/.test(semantic) ||
    (/^\d+[.．][^0-9]/.test(semantic) && !isLongEnumeratedInstructionText(text)) ||
    /^[一二三四五六七八九十]+[、.．]/.test(semantic) ||
    /^[a-zA-Z][.．、][^a-zA-Z0-9]?/.test(semantic) ||
    /^[①②③④⑤⑥⑦⑧⑨⑩]/.test(semantic) ||
    isChineseTeachingPromptTitle(text) ||
    containsAny(semantic, ["环节设计", "知识清单", "课堂小结", "课程标准", "学习目标"]) ||
    /^(导|思|议|展|评|检)：/.test(semantic) ||
    /^评\d/.test(semantic)
  );
}

function isChineseLessonHeading(text: string) {
  return isSemanticTitle(text);
}

function isChineseLessonTitleText(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  if (!semantic || semantic.length > 40) {
    return false;
  }
  if (isSemanticTitle(text) || /[。！？；，]/.test(semantic)) {
    return false;
  }
  return /(?:第[一二三四五六七八九十\d]+课时|课时)[）)]?$/.test(semantic) || /[《》]/.test(semantic);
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
  const isModuleHeading = isModuleTitle(text);
  const isTopicTitle = isChineseEnumeratedTopic(text) || isNumericEnumeratedTopic(text);
  const isPromptSubTitle = isBracketedNumericTopic(text) || isHierarchicalNumericHeading(text) || isAlphabeticEnumeratedHeading(text);
  const isOrdinalPromptTitle = isCircledOrdinalTitle(text);
  const isTeachingPromptTitle = isChineseTeachingPromptTitle(text);
  const isChineseLessonTitle = isChineseLessonTitleText(text);
  const isSemanticSubTitle =
    semantic.startsWith("总结") ||
    semantic.startsWith("知识清单") ||
    semantic.startsWith("练习") ||
    semantic.startsWith("检测") ||
    semantic.startsWith("课堂小结");

  if (isHtmlMajor || isChineseLessonTitle) {
    return {
      headingStrength: "strong" as const,
      headingLevel: 1 as const,
      pageBreakPolicy: "hard" as const,
      sectionBoundary: true
    };
  }

  if (isStageTitle) {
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

  if (isModuleHeading) {
    return {
      headingStrength: "soft" as const,
      headingLevel: 2 as const,
      pageBreakPolicy: "hard" as const,
      sectionBoundary: true
    };
  }

  if (isBiologyNumberedBodyTopic(text)) {
    return {
      headingStrength: "none" as const,
      headingLevel: 0 as const,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false
    };
  }

  if (isOrdinalPromptTitle) {
    return {
      headingStrength: "soft" as const,
      headingLevel: 3 as const,
      pageBreakPolicy: "soft" as const,
      sectionBoundary: false
    };
  }

  if (isPromptSubTitle) {
    return {
      headingStrength: "soft" as const,
      headingLevel: 3 as const,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false
    };
  }

  if (isTeachingPromptTitle) {
    return {
      headingStrength: "soft" as const,
      headingLevel: 3 as const,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false
    };
  }

  if (isHtmlSection || isHtmlMinor || isSemanticSubTitle || isTopicTitle || isChineseLessonHeading(text)) {
    return {
      headingStrength: "soft" as const,
      headingLevel: isPromptSubTitle ? (3 as const) : (2 as const),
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
  const forceParagraph =
    isEnglishExerciseBodyLine(text) ||
    isEnglishPracticeCueBodyLine(text) ||
    isEnglishNumberedCueLine(text) ||
    isEnglishVocabularyEntryBodyLineStrict(text) ||
    isEnglishLexicalCueBodyLine(text);
  const blockKind =
    !forceParagraph &&
    (/^h[1-6]$/.test(tag ?? "") || isSemanticTitle(text) || isChineseLessonHeading(text) || isChineseLessonTitleText(text))
      ? ("title" as const)
      : ("paragraph" as const);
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
    topicStart: (semanticRole === "topicTitle" && headingSemantics.headingLevel <= 2) || semanticRole === "summaryTitle",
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
  const structuralStack: SourceBlock[] = [];

  return blocks.map((block) => {
    if (block.visibility === "student" && block.blockKind === "title" && block.titleKind === "structural") {
      while (structuralStack.length > 0 && (structuralStack[structuralStack.length - 1]?.headingLevel ?? 0) >= block.headingLevel) {
        structuralStack.pop();
      }

      const parentStructuralHeading = structuralStack[structuralStack.length - 1];
      if (block.headingLevel === 1) {
        currentSectionId = block.id;
        currentSectionTitle = block.rawText;
      } else if (!currentSectionId) {
        currentSectionId = block.id;
        currentSectionTitle = block.rawText;
      }

      const normalizedBlock = {
        ...block,
        clusterId: block.id,
        parentHeadingId: parentStructuralHeading?.id,
        sectionTitle: block.headingLevel === 1 ? block.rawText : currentSectionTitle,
        parentSectionId: block.headingLevel === 1 ? undefined : currentSectionId
      };
      structuralStack.push(normalizedBlock);
      return normalizedBlock;
    }

    const activeStructuralHeading = structuralStack[structuralStack.length - 1];
    return {
      ...block,
      clusterId: block.clusterId ?? activeStructuralHeading?.id ?? currentSectionId,
      parentHeadingId: activeStructuralHeading?.id,
      sectionTitle: currentSectionTitle,
      parentSectionId: currentSectionId
    };
  });
}

function leadingChineseOrdinal(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  const match = semantic.match(/^([一二三四五六七八九十]+)[、.．]/);
  return match?.[1];
}

function leadingBracketedChineseOrdinal(text: string) {
  const semantic = normalizeForSemanticDetection(text);
  const match = semantic.match(/^[（(]([一二三四五六七八九十]+)[)）]/);
  return match?.[1];
}

function ordinalValue(ordinal?: string) {
  if (!ordinal) {
    return undefined;
  }
  const digits = new Map<string, number>([
    ["一", 1],
    ["二", 2],
    ["三", 3],
    ["四", 4],
    ["五", 5],
    ["六", 6],
    ["七", 7],
    ["八", 8],
    ["九", 9],
    ["十", 10]
  ]);
  if (ordinal === "十") {
    return 10;
  }
  if (ordinal.startsWith("十")) {
    return 10 + (digits.get(ordinal.slice(1)) ?? 0);
  }
  if (ordinal.endsWith("十")) {
    return (digits.get(ordinal[0] ?? "") ?? 0) * 10;
  }
  if (ordinal.includes("十")) {
    const [left, right] = ordinal.split("十");
    return (digits.get(left) ?? 0) * 10 + (digits.get(right) ?? 0);
  }
  return digits.get(ordinal);
}

function isSiblingStylePromotable(block: SourceBlock) {
  if (block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  if (!isChineseEnumeratedTopic(block.rawText) && !leadingBracketedChineseOrdinal(block.rawText)) {
    return false;
  }
  if (block.semanticRole === "stageTitle") {
    return false;
  }
  const semantic = normalizeForSemanticDetection(block.rawText);
  return semantic.length <= 22;
}

function alignSiblingOrdinalHeadingLevels(blocks: SourceBlock[]) {
  const aligned = blocks.map((block) => ({ ...block }));

  for (let index = 1; index < aligned.length; index += 1) {
    const current = aligned[index];
    if (!current || !isSiblingStylePromotable(current)) {
      continue;
    }

    let anchor: SourceBlock | undefined;
    for (let lookback = index - 1; lookback >= 0; lookback -= 1) {
      const candidate = aligned[lookback];
      if (!candidate || candidate.visibility !== "student" || candidate.blockKind !== "title") {
        continue;
      }
      if (!leadingChineseOrdinal(candidate.rawText) && !leadingBracketedChineseOrdinal(candidate.rawText)) {
        continue;
      }
      anchor = candidate;
      break;
    }
    if (!anchor) {
      continue;
    }

    const previousOrdinal = ordinalValue(leadingChineseOrdinal(anchor.rawText) ?? leadingBracketedChineseOrdinal(anchor.rawText));
    const currentOrdinal = ordinalValue(leadingChineseOrdinal(current.rawText) ?? leadingBracketedChineseOrdinal(current.rawText));
    if (
      anchor.semanticRole !== "stageTitle" ||
      anchor.headingLevel !== 1 ||
      anchor.pageBreakPolicy !== "hard" ||
      currentOrdinal === undefined ||
      previousOrdinal === undefined ||
      currentOrdinal !== previousOrdinal + 1
    ) {
      continue;
    }

    aligned[index] = {
      ...current,
      headingStrength: "strong",
      headingLevel: 1,
      pageBreakPolicy: "hard",
      sectionBoundary: true,
      semanticRole: "stageTitle",
      topicStart: false,
      taskLevel: 1
    };
  }

  return aligned;
}

type HeadingStyleFamily =
  | "stage"
  | "lesson_title"
  | "module"
  | "html_h1"
  | "html_h2"
  | "html_h3plus"
  | "zh_ordinal"
  | "zh_bracket_ordinal"
  | "numeric_enumerated"
  | "numeric_bracket"
  | "alphabetic"
  | "circled"
  | "cue"
  | "structural_other";

type HeadingFamilyProfile = {
  total: number;
  rootLike: number;
  childLike: number;
  firstWasRootLike: boolean;
};

function detectHeadingStyleFamily(block: SourceBlock): HeadingStyleFamily | undefined {
  if (block.visibility !== "student" || block.blockKind !== "title") {
    return undefined;
  }
  const rawHtml = block.rawHtml?.trim().toLowerCase() ?? "";
  const isExplicitHtmlHeading = /^<h[1-6][\s>]/.test(rawHtml);
  if (isExplicitHtmlHeading && block.titleLevel === 1) {
    return "html_h1";
  }
  if (isExplicitHtmlHeading && block.titleLevel === 2) {
    return "html_h2";
  }
  if (isExplicitHtmlHeading && (block.titleLevel ?? 0) >= 3) {
    return "html_h3plus";
  }
  if (block.semanticRole === "stageTitle" || isStageTitleText(block.rawText)) {
    return "stage";
  }
  if (isChineseLessonTitleText(block.rawText)) {
    return "lesson_title";
  }
  if (isModuleTitle(block.rawText)) {
    return "module";
  }
  if (leadingBracketedChineseOrdinal(block.rawText)) {
    return "zh_bracket_ordinal";
  }
  if (leadingChineseOrdinal(block.rawText)) {
    return "zh_ordinal";
  }
  if (isBracketedNumericTopic(block.rawText)) {
    return "numeric_bracket";
  }
  if (isNumericEnumeratedTopic(block.rawText) || isHierarchicalNumericHeading(block.rawText)) {
    return "numeric_enumerated";
  }
  if (isAlphabeticEnumeratedHeading(block.rawText)) {
    return "alphabetic";
  }
  if (isCircledOrdinalTitle(block.rawText)) {
    return "circled";
  }
  if (block.titleKind === "cue") {
    return "cue";
  }
  return block.titleKind === "structural" ? "structural_other" : "cue";
}

function isExplicitTopLevelHeading(block: SourceBlock) {
  if (block.visibility !== "student" || block.blockKind !== "title") {
    return false;
  }
  const family = detectHeadingStyleFamily(block);
  return family === "stage" || family === "lesson_title" || family === "html_h1" || block.semanticRole === "stageTitle";
}

function isAdaptiveStructuralFamily(family?: HeadingStyleFamily) {
  return Boolean(
    family &&
      ["zh_ordinal", "zh_bracket_ordinal", "numeric_enumerated", "numeric_bracket", "alphabetic", "circled"].includes(family)
  );
}

function isPrimaryPromotableFamily(family?: HeadingStyleFamily) {
  return Boolean(family && ["zh_ordinal", "zh_bracket_ordinal", "numeric_enumerated", "numeric_bracket"].includes(family));
}

function applyHeadingSemanticLevel(block: SourceBlock, headingLevel: 1 | 2 | 3) {
  if (block.visibility !== "student" || block.blockKind !== "title") {
    return block;
  }

  const semanticRole =
    headingLevel === 1 && block.titleKind === "structural" && block.semanticRole !== "moduleTitle" && !isChineseLessonTitleText(block.rawText)
      ? ("stageTitle" as const)
      : block.semanticRole === "stageTitle" && headingLevel > 1
        ? ("topicTitle" as const)
        : block.semanticRole;
  const topicStart =
    semanticRole === "summaryTitle" ||
    (block.titleKind === "structural" && headingLevel === 2 && semanticRole !== "taskTitle" && semanticRole !== "stageTitle");

  return {
    ...block,
    titleKind: headingLevel === 1 ? ("structural" as const) : block.titleKind,
    headingStrength: headingLevel === 1 ? ("strong" as const) : ("soft" as const),
    headingLevel,
    pageBreakPolicy:
      headingLevel === 1 ? ("hard" as const) : headingLevel === 2 && block.titleKind === "structural" && semanticRole !== "taskTitle" ? ("soft" as const) : ("auto" as const),
    sectionBoundary: headingLevel === 1,
    semanticRole,
    topicStart,
    taskLevel: semanticRole === "taskTitle" ? 2 : semanticRole === "stageTitle" ? 1 : 0
  };
}

function buildHeadingFamilyProfiles(blocks: SourceBlock[]) {
  const profiles = new Map<HeadingStyleFamily, HeadingFamilyProfile>();
  let previousStructural: SourceBlock | undefined;
  const establishedRootFamilies = new Set<HeadingStyleFamily>();

  for (const block of blocks) {
    if (
      block.visibility !== "student" ||
      block.blockKind !== "title" ||
      (block.titleKind !== "structural" && block.semanticRole !== "stageTitle")
    ) {
      continue;
    }

    const family = detectHeadingStyleFamily(block);
    if (!family) {
      previousStructural = block;
      continue;
    }

    const existing = profiles.get(family) ?? { total: 0, rootLike: 0, childLike: 0, firstWasRootLike: false };
    existing.total += 1;

    if (isAdaptiveStructuralFamily(family)) {
      const previousFamily = previousStructural ? detectHeadingStyleFamily(previousStructural) : undefined;
      const rootLike =
        !previousStructural ||
        isExplicitTopLevelHeading(previousStructural) ||
        (previousFamily === family && establishedRootFamilies.has(family));
      if (rootLike) {
        existing.rootLike += 1;
        establishedRootFamilies.add(family);
      } else {
        existing.childLike += 1;
      }
      if (existing.total === 1) {
        existing.firstWasRootLike = rootLike;
      }
    }

    profiles.set(family, existing);
    previousStructural = block;
  }

  return profiles;
}

function inferPrimaryHeadingFamily(blocks: SourceBlock[], profiles: Map<HeadingStyleFamily, HeadingFamilyProfile>) {
  const structuralTitles = blocks.filter(
    (block) =>
      block.visibility === "student" &&
      block.blockKind === "title" &&
      (block.titleKind === "structural" || block.semanticRole === "stageTitle")
  );
  if (!structuralTitles.length || structuralTitles.some((block) => isExplicitTopLevelHeading(block))) {
    return undefined;
  }

  const firstFamily = detectHeadingStyleFamily(structuralTitles[0]);
  if (!isPrimaryPromotableFamily(firstFamily)) {
    return undefined;
  }

  const profile = firstFamily ? profiles.get(firstFamily) : undefined;
  if (!profile || profile.total < 2 || profile.childLike > 0 || profile.rootLike < 2) {
    return undefined;
  }

  return firstFamily;
}

function inferHeadingLevelForFamily(
  block: SourceBlock,
  family: HeadingStyleFamily,
  profiles: Map<HeadingStyleFamily, HeadingFamilyProfile>,
  primaryFamily?: HeadingStyleFamily
): 1 | 2 | 3 {
  if (family === primaryFamily) {
    return 1;
  }
  if (family === "stage" || family === "html_h1") {
    return 1;
  }
  if (family === "module" || family === "html_h2" || family === "zh_ordinal" || family === "zh_bracket_ordinal") {
    return 2;
  }
  if (family === "html_h3plus" || family === "cue") {
    return 3;
  }
  if (family === "structural_other") {
    return (block.headingLevel ?? 0) <= 2 ? 2 : 3;
  }

  const profile = profiles.get(family);
  if (!profile) {
    return (block.headingLevel ?? 0) <= 2 ? 2 : 3;
  }
  if (profile.rootLike > profile.childLike) {
    return 2;
  }
  if (profile.rootLike === profile.childLike && profile.firstWasRootLike) {
    return 2;
  }
  return 3;
}

function normalizeDocumentHeadingHierarchy(blocks: SourceBlock[]) {
  const aligned = alignSiblingOrdinalHeadingLevels(blocks).map((block) => ({ ...block }));
  const profiles = buildHeadingFamilyProfiles(aligned);
  const primaryFamily = inferPrimaryHeadingFamily(aligned, profiles);

  return aligned.map((block) => {
    const family = detectHeadingStyleFamily(block);
    if (!family || block.visibility !== "student" || block.blockKind !== "title") {
      return block;
    }
    const headingLevel = inferHeadingLevelForFamily(block, family, profiles, primaryFamily);
    return applyHeadingSemanticLevel(block, headingLevel);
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

function queueBitmapSnapshot(params: {
  pendingWrites: Array<Promise<void>>;
  html: string;
  targetPath: string;
}) {
  params.pendingWrites.push(createBitmapFromHtmlTable(params.html, params.targetPath));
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

async function registerPersistedDocxImage(params: {
  imageBuffer: Buffer;
  contentType: string;
  assetsDir: string;
  assets: DocumentAsset[];
  sourcePage: number;
  title?: string;
}) {
  const persisted = await persistDocxImage({
    imageBuffer: params.imageBuffer,
    contentType: params.contentType,
    assetsDir: params.assetsDir
  });
  const assetId = createId("asset");
  params.assets.push({
    id: assetId,
    kind: "image",
    sourcePage: params.sourcePage,
    absolutePath: persisted.filePath,
    mimeType: persisted.mimeType,
    title: params.title || "Image"
  });
  return {
    assetId,
    absolutePath: persisted.filePath,
    mimeType: persisted.mimeType
  };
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

function getXmlNodeType(node: unknown) {
  const nodeType = (node as { nodeType?: unknown } | null)?.nodeType;
  return typeof nodeType === "number" ? nodeType : 0;
}

function getXmlLocalName(node: unknown) {
  if (!node || typeof node !== "object") {
    return "";
  }

  const localName = (node as { localName?: unknown }).localName;
  if (typeof localName === "string" && localName) {
    return localName;
  }

  const nodeName = (node as { nodeName?: unknown }).nodeName;
  if (typeof nodeName !== "string" || !nodeName) {
    return "";
  }

  const parts = nodeName.split(":");
  return parts[parts.length - 1] ?? "";
}

function getXmlChildNodes(node: unknown) {
  const childNodes = (node as { childNodes?: ArrayLike<unknown> | null } | null)?.childNodes;
  return childNodes ? Array.from(childNodes) : [];
}

function getXmlElementChildren(node: unknown, localName?: string) {
  return getXmlChildNodes(node).filter((child) => {
    if (getXmlNodeType(child) !== 1) {
      return false;
    }
    return !localName || getXmlLocalName(child) === localName;
  });
}

function getFirstXmlElementChild(node: unknown, localName: string) {
  return getXmlElementChildren(node, localName)[0];
}

function getXmlText(node: unknown) {
  const textContent = (node as { textContent?: unknown } | null)?.textContent;
  return typeof textContent === "string" ? textContent : "";
}

function getXmlAttribute(node: unknown, name: string) {
  const getAttribute = (node as { getAttribute?: ((name: string) => string | null) | undefined } | null)?.getAttribute;
  if (typeof getAttribute !== "function") {
    return undefined;
  }
  return getAttribute.call(node, name) ?? undefined;
}

function findFirstXmlElement(node: unknown, predicate: (child: unknown) => boolean): unknown {
  for (const child of getXmlChildNodes(node)) {
    if (getXmlNodeType(child) !== 1) {
      continue;
    }
    if (predicate(child)) {
      return child;
    }
    const nested = findFirstXmlElement(child, predicate);
    if (nested) {
      return nested;
    }
  }
  return undefined;
}

function normalizeDocxInlineText(text: string) {
  return normalizeInlineNodeText(text.replace(/\u00ad/g, ""));
}

function isUnderlinedRun(node: unknown) {
  const run = getXmlLocalName(node) === "r" ? node : getAncestorXmlElement(node, "r");
  const rPr = run ? getFirstXmlElementChild(run, "rPr") : getFirstXmlElementChild(node, "rPr");
  if (!rPr) {
    return false;
  }
  const underline = findFirstXmlElement(rPr, (child) => getXmlLocalName(child) === "u");
  if (!underline) {
    return false;
  }
  const value = getXmlAttribute(underline, "val") ?? getXmlAttribute(underline, "w:val");
  return value !== "none";
}

function getXmlParentNode(node: unknown) {
  return (node as { parentNode?: unknown } | null)?.parentNode;
}

function getAncestorXmlElement(node: unknown, localName: string) {
  let current = getXmlParentNode(node);
  while (current) {
    if (getXmlNodeType(current) === 1 && getXmlLocalName(current) === localName) {
      return current;
    }
    current = getXmlParentNode(current);
  }
  return undefined;
}

function visibleUnderlinedBlankText(text: string) {
  if (/^\s+$/.test(text)) {
    return "_".repeat(Math.max(4, Math.min(16, text.length * 2)));
  }
  const normalized = normalizeDocxInlineText(text);
  if (!/\s{2,}/.test(text)) {
    return normalized;
  }
  return text
    .replace(/\s{2,}/g, (blank) => "_".repeat(Math.max(4, Math.min(18, blank.length * 2))))
    .replace(/\s+/g, " ")
    .trim();
}

function splitDocxUnderlineText(rawText: string, underlined: boolean) {
  const normalized = underlined ? visibleUnderlinedBlankText(rawText) : normalizeDocxInlineText(rawText);
  if (!normalized) {
    return [];
  }
  if (!underlined) {
    return [{ kind: "text" as const, text: normalized, underline: false }];
  }

  const parts: Array<{ kind: "text"; text: string; underline?: boolean; blankLine?: boolean }> = [];
  const pattern = /_+/g;
  let lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(normalized))) {
    if (match.index > lastIndex) {
      const prefix = cleanText(normalized.slice(lastIndex, match.index));
      if (prefix) {
        parts.push({ kind: "text", text: prefix, underline: true });
      }
    }
    parts.push({ kind: "text", text: match[0], underline: true, blankLine: true });
    lastIndex = match.index + match[0].length;
  }
  if (lastIndex < normalized.length) {
    const suffix = cleanText(normalized.slice(lastIndex));
    if (suffix) {
      parts.push({ kind: "text", text: suffix, underline: true });
    }
  }
  return parts.length > 0 ? parts : [{ kind: "text" as const, text: cleanText(normalized), underline: true }];
}

function shouldKeepSuspiciousUnderlineText(text: string) {
  const cleaned = cleanText(text);
  if (!cleaned) {
    return false;
  }
  if (/[，。；：、！？]/.test(cleaned)) {
    return false;
  }
  return cleaned.length <= 12;
}

function shrinkSuspiciousUnderlineSegments(
  segments: Array<
    | { kind: "text"; text: string; underline?: boolean; blankLine?: boolean }
    | {
        kind: "formula";
        text: string;
        formula: { ommlXml: string; textFallback: string; displayMode: "inline" | "block"; formulaType: "math" | "chemistry" };
      }
    | {
        kind: "image";
        text: string;
        imageRef: string;
        width?: number;
        height?: number;
      }
  >
) {
  const textSegments = segments.filter((segment): segment is Extract<typeof segments[number], { kind: "text" }> => segment.kind === "text");
  const underlinedText = textSegments.filter((segment) => Boolean(segment.underline) && !segment.blankLine);
  if (underlinedText.length === 0) {
    return segments;
  }
  const hasSuspiciousLongUnderline = underlinedText.some((segment) => !shouldKeepSuspiciousUnderlineText(segment.text));
  const hasShortUnderlineCandidate = underlinedText.some((segment) => shouldKeepSuspiciousUnderlineText(segment.text));
  if (!hasSuspiciousLongUnderline || !hasShortUnderlineCandidate) {
    return segments;
  }

  return segments.map((segment) => {
    if (segment.kind !== "text" || !segment.underline || segment.blankLine) {
      return segment;
    }
    return shouldKeepSuspiciousUnderlineText(segment.text) ? segment : { ...segment, underline: false };
  });
}

function toPointsFromEmu(value: string | undefined) {
  const parsed = value ? Number.parseFloat(value) : NaN;
  if (!Number.isFinite(parsed) || parsed <= 0) {
    return undefined;
  }
  return parsed / 12700;
}

function extractDocxInlineImageDescriptor(node: unknown) {
  const blip = findFirstXmlElement(node, (child) => getXmlLocalName(child) === "blip");
  const embedId = blip ? getXmlAttribute(blip, "r:embed") ?? getXmlAttribute(blip, "embed") : undefined;
  if (!embedId) {
    return undefined;
  }
  const extent = findFirstXmlElement(node, (child) => getXmlLocalName(child) === "extent");
  const width = extent ? toPointsFromEmu(getXmlAttribute(extent, "cx") ?? getXmlAttribute(extent, "wp:cx")) : undefined;
  const height = extent ? toPointsFromEmu(getXmlAttribute(extent, "cy") ?? getXmlAttribute(extent, "wp:cy")) : undefined;
  return {
    imageRef: embedId,
    width,
    height
  };
}

function decodeWordSymbol(node: unknown) {
  const hex = getXmlAttribute(node, "w:char") ?? getXmlAttribute(node, "char");
  if (!hex) {
    return "";
  }

  const codePoint = Number.parseInt(hex, 16);
  return Number.isFinite(codePoint) ? String.fromCodePoint(codePoint) : "";
}

function toSafeInt(value: string | undefined) {
  if (!value) {
    return undefined;
  }
  const parsed = Number.parseInt(value, 10);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function getNumberingAttr(node: unknown, name: string) {
  return getXmlAttribute(node, `w:${name}`) ?? getXmlAttribute(node, name);
}

function chineseCountingValue(value: number) {
  const digits = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九"];
  if (value <= 0) {
    return String(value);
  }
  if (value < 10) {
    return digits[value];
  }
  if (value === 10) {
    return "十";
  }
  if (value < 20) {
    return `十${digits[value % 10]}`;
  }
  if (value < 100) {
    const tens = Math.floor(value / 10);
    const ones = value % 10;
    return `${digits[tens]}十${ones ? digits[ones] : ""}`;
  }
  return String(value);
}

function formatDocxNumberToken(value: number, numFmt: string) {
  switch (numFmt) {
    case "chineseCounting":
      return chineseCountingValue(value);
    case "decimal":
    default:
      return String(value);
  }
}

function parseDocxNumbering(xmlDocument: unknown): DocxNumberingContext {
  const documentElement = (xmlDocument as { documentElement?: unknown })?.documentElement;
  const numberingRoot = documentElement && getXmlLocalName(documentElement) === "numbering"
    ? documentElement
    : documentElement
      ? getFirstXmlElementChild(documentElement, "numbering")
      : undefined;

  const numToAbstract = new Map<string, string>();
  const abstracts = new Map<string, DocxNumberingDefinition>();

  if (!numberingRoot) {
    return { numToAbstract, abstracts, counters: new Map() };
  }

  for (const child of getXmlElementChildren(numberingRoot)) {
    const localName = getXmlLocalName(child);
    if (localName === "num") {
      const numId = getNumberingAttr(child, "numId");
      const abstractNumId = getNumberingAttr(getFirstXmlElementChild(child, "abstractNumId"), "val");
      if (numId && abstractNumId) {
        numToAbstract.set(numId, abstractNumId);
      }
      continue;
    }

    if (localName === "abstractNum") {
      const abstractNumId = getNumberingAttr(child, "abstractNumId");
      if (!abstractNumId) {
        continue;
      }
      const levels = new Map<number, DocxNumberingLevel>();
      for (const levelNode of getXmlElementChildren(child, "lvl")) {
        const ilvl = toSafeInt(getNumberingAttr(levelNode, "ilvl"));
        if (ilvl === undefined) {
          continue;
        }
        const numFmt = getNumberingAttr(getFirstXmlElementChild(levelNode, "numFmt"), "val") ?? "decimal";
        const lvlText = getNumberingAttr(getFirstXmlElementChild(levelNode, "lvlText"), "val") ?? `%${ilvl + 1}.`;
        const start = toSafeInt(getNumberingAttr(getFirstXmlElementChild(levelNode, "start"), "val")) ?? 1;
        levels.set(ilvl, { ilvl, numFmt, lvlText, start });
      }
      abstracts.set(abstractNumId, { abstractNumId, levels });
    }
  }

  return {
    numToAbstract,
    abstracts,
    counters: new Map()
  };
}

function resolveDocxParagraphNumberPrefix(node: unknown, numbering: DocxNumberingContext) {
  const paragraphProperties = getFirstXmlElementChild(node, "pPr");
  const numPr = paragraphProperties ? getFirstXmlElementChild(paragraphProperties, "numPr") : undefined;
  if (!numPr) {
    return "";
  }

  const numId = getNumberingAttr(getFirstXmlElementChild(numPr, "numId"), "val");
  const ilvl = toSafeInt(getNumberingAttr(getFirstXmlElementChild(numPr, "ilvl"), "val")) ?? 0;
  if (!numId) {
    return "";
  }

  const abstractNumId = numbering.numToAbstract.get(numId);
  const definition = abstractNumId ? numbering.abstracts.get(abstractNumId) : undefined;
  const level = definition?.levels.get(ilvl);
  if (!level) {
    return "";
  }

  const counterKey = `${numId}`;
  const counters = numbering.counters.get(counterKey) ?? [];
  const previousValue = counters[ilvl];
  counters[ilvl] = (previousValue ?? (level.start - 1)) + 1;
  counters.length = Math.max(counters.length, ilvl + 1);
  for (let index = ilvl + 1; index < counters.length; index += 1) {
    counters[index] = 0;
  }
  numbering.counters.set(counterKey, counters);

  return level.lvlText.replace(/%(\d+)/g, (_, rawLevel) => {
    const levelIndex = Number.parseInt(rawLevel, 10) - 1;
    if (levelIndex < 0) {
      return "";
    }
    const counterValue = counters[levelIndex] ?? 0;
    if (!counterValue) {
      return "";
    }
    const referencedLevel = definition?.levels.get(levelIndex) ?? level;
    return formatDocxNumberToken(counterValue, referencedLevel.numFmt);
  });
}

function parseDocxImageRelationships(xmlDocument: unknown) {
  const relationships: DocxImageReference[] = [];
  const documentElement = (xmlDocument as { documentElement?: unknown })?.documentElement;
  const root = documentElement && getXmlLocalName(documentElement) === "Relationships" ? documentElement : documentElement;
  if (!root) {
    return relationships;
  }

  for (const child of getXmlElementChildren(root)) {
    if (getXmlLocalName(child) !== "Relationship") {
      continue;
    }
    const type = getXmlAttribute(child, "Type") ?? getXmlAttribute(child, "type");
    const relationshipId = getXmlAttribute(child, "Id") ?? getXmlAttribute(child, "id");
    const target = getXmlAttribute(child, "Target") ?? getXmlAttribute(child, "target");
    if (!relationshipId || !target || !type?.includes("/image")) {
      continue;
    }
    relationships.push({ relationshipId, target });
  }

  return relationships;
}

function getDelimiterCharacter(node: unknown, tagName: "begChr" | "endChr") {
  const delimiterNode = getFirstXmlElementChild(node, tagName);
  return delimiterNode ? getXmlAttribute(delimiterNode, "m:val") ?? getXmlAttribute(delimiterNode, "val") ?? "" : "";
}

function serializeXmlNode(node: unknown): string {
  try {
    return new XMLSerializer().serializeToString(node as Node);
  } catch {
    return "";
  }
}

function extractOmmlText(node: unknown): string {
  if (getXmlNodeType(node) === 3) {
    return getXmlText(node);
  }

  const localName = getXmlLocalName(node);
  if (!localName) {
    return getXmlChildNodes(node).map((child) => extractOmmlText(child)).join("");
  }

  if (localName.endsWith("Pr")) {
    return "";
  }

  switch (localName) {
    case "t":
      return getXmlText(node);
    case "r":
    case "oMath":
    case "oMathPara":
    case "e":
    case "sub":
    case "sup":
    case "num":
    case "den":
    case "deg":
      return getXmlChildNodes(node).map((child) => extractOmmlText(child)).join("");
    case "sSub": {
      const base = extractOmmlText(getFirstXmlElementChild(node, "e"));
      const sub = extractOmmlText(getFirstXmlElementChild(node, "sub"));
      return `${base}${sub}`;
    }
    case "sSup": {
      const base = extractOmmlText(getFirstXmlElementChild(node, "e"));
      const sup = extractOmmlText(getFirstXmlElementChild(node, "sup"));
      return `${base}${sup}`;
    }
    case "sSubSup": {
      const base = extractOmmlText(getFirstXmlElementChild(node, "e"));
      const sub = extractOmmlText(getFirstXmlElementChild(node, "sub"));
      const sup = extractOmmlText(getFirstXmlElementChild(node, "sup"));
      return `${base}${sub}${sup}`;
    }
    case "d": {
      const delimiterProperties = getFirstXmlElementChild(node, "dPr");
      const begin = delimiterProperties ? getDelimiterCharacter(delimiterProperties, "begChr") : "";
      const end = delimiterProperties ? getDelimiterCharacter(delimiterProperties, "endChr") : "";
      const content = extractOmmlText(getFirstXmlElementChild(node, "e"));
      return `${begin}${content}${end}`;
    }
    case "f": {
      const numerator = extractOmmlText(getFirstXmlElementChild(node, "num"));
      const denominator = extractOmmlText(getFirstXmlElementChild(node, "den"));
      if (!numerator && !denominator) {
        return "";
      }
      return denominator ? `${numerator}/${denominator}` : numerator;
    }
    default:
      return getXmlChildNodes(node).map((child) => extractOmmlText(child)).join("");
  }
}

function extractWordInlineText(node: unknown): string {
  const nodeType = getXmlNodeType(node);
  if (nodeType === 3) {
    return getXmlText(node);
  }

  const localName = getXmlLocalName(node);
  if (!localName) {
    return getXmlChildNodes(node).map((child) => extractWordInlineText(child)).join("");
  }

  switch (localName) {
    case "t":
    case "delText":
      return getXmlText(node);
    case "instrText":
      return "";
    case "tab":
      return " ";
    case "br":
    case "cr":
      return "\n";
    case "noBreakHyphen":
    case "softHyphen":
      return "-";
    case "sym":
      return decodeWordSymbol(node);
    case "drawing":
    case "pict":
    case "object":
      return "";
    case "oMath":
    case "oMathPara":
      return extractOmmlText(node);
    case "pPr":
    case "rPr":
    case "bookmarkStart":
    case "bookmarkEnd":
    case "proofErr":
    case "permStart":
    case "permEnd":
    case "commentRangeStart":
    case "commentRangeEnd":
    case "fldChar":
      return "";
    default:
      return getXmlChildNodes(node).map((child) => extractWordInlineText(child)).join("");
  }
}

function extractDocxParagraphText(node: unknown, numbering?: DocxNumberingContext) {
  const inlineText = normalizeDocxInlineText(getXmlChildNodes(node).map((child) => extractWordInlineText(child)).join(""));
  if (!numbering) {
    return inlineText;
  }
  const prefix = cleanText(resolveDocxParagraphNumberPrefix(node, numbering));
  if (!prefix) {
    return inlineText;
  }
  if (!inlineText) {
    return prefix;
  }
  const normalizedPrefix = prefix.replace(/\s+$/g, "");
  if (inlineText.startsWith(normalizedPrefix)) {
    return inlineText;
  }
  return cleanText(`${normalizedPrefix}${inlineText}`);
}

function detectFormulaTypeFromText(text: string) {
  return /[A-Z][a-z]?\d|[+\-<>=→⇌]/.test(text) ? ("chemistry" as const) : ("math" as const);
}

function extractStandaloneOmmlFormula(node: unknown) {
  const formulaNodes = getXmlChildNodes(node).filter((child) => {
    const localName = getXmlLocalName(child);
    return localName === "oMath" || localName === "oMathPara";
  });

  const nonFormulaContentNodes = getXmlChildNodes(node).filter((child) => {
    const localName = getXmlLocalName(child);
    if (!localName || localName === "pPr") {
      return false;
    }
    if (localName === "oMath" || localName === "oMathPara") {
      return false;
    }
    return cleanText(extractWordInlineText(child)).length > 0;
  });

  if (formulaNodes.length !== 1 || nonFormulaContentNodes.length > 0) {
    return undefined;
  }

  const formulaNode = formulaNodes[0];
  const textFallback = cleanText(extractOmmlText(formulaNode));
  const ommlXml = serializeXmlNode(formulaNode);
  if (!ommlXml || !textFallback) {
    return undefined;
  }

  return {
    ommlXml,
    textFallback,
    displayMode: "block" as const,
    formulaType: detectFormulaTypeFromText(textFallback)
  };
}

function buildDocxParagraphInlineSegments(node: unknown, numbering?: DocxNumberingContext) {
  const segments: Array<
    | { kind: "text"; text: string; underline?: boolean }
    | {
        kind: "formula";
        text: string;
        formula: { ommlXml: string; textFallback: string; displayMode: "inline" | "block"; formulaType: "math" | "chemistry" };
      }
    | {
        kind: "image";
        text: string;
        imageRef: string;
        width?: number;
        height?: number;
      }
  > = [];

  const pushTextSegment = (value: string) => {
    const normalized = normalizeDocxInlineText(value);
    if (!normalized) {
      return;
    }
    const previous = segments[segments.length - 1];
    if (previous?.kind === "text") {
      previous.text = cleanText(`${previous.text}${normalized}`);
      return;
    }
    segments.push({ kind: "text", text: normalized, underline: false });
  };

  const walkNode = (current: unknown) => {
    if (getXmlNodeType(current) === 3) {
      pushTextSegment(getXmlText(current));
      return;
    }

    const localName = getXmlLocalName(current);
    if (!localName) {
      getXmlChildNodes(current).forEach(walkNode);
      return;
    }

    switch (localName) {
      case "pPr":
      case "rPr":
      case "bookmarkStart":
      case "bookmarkEnd":
      case "proofErr":
      case "permStart":
      case "permEnd":
      case "commentRangeStart":
      case "commentRangeEnd":
      case "fldChar":
        return;
      case "t":
      case "delText": {
        const underlined = isUnderlinedRun(current);
        const rawText = getXmlText(current);
        segments.push(...splitDocxUnderlineText(rawText, underlined));
        return;
      }
      case "instrText":
        return;
      case "tab":
        pushTextSegment(" ");
        return;
      case "br":
      case "cr":
        pushTextSegment("\n");
        return;
      case "noBreakHyphen":
      case "softHyphen":
        pushTextSegment("-");
        return;
      case "sym":
        pushTextSegment(decodeWordSymbol(current));
        return;
      case "drawing":
      case "pict":
      case "object": {
        const image = extractDocxInlineImageDescriptor(current);
        if (!image) {
          return;
        }
        segments.push({
          kind: "image",
          text: " ",
          imageRef: image.imageRef,
          width: image.width,
          height: image.height
        });
        return;
      }
      case "oMath":
      case "oMathPara": {
        const textFallback = cleanText(extractOmmlText(current));
        const ommlXml = serializeXmlNode(current);
        if (!textFallback || !ommlXml) {
          return;
        }
        segments.push({
          kind: "formula",
          text: textFallback,
          formula: {
            ommlXml,
            textFallback,
            displayMode: "inline",
            formulaType: detectFormulaTypeFromText(textFallback)
          }
        });
        return;
      }
      default:
        getXmlChildNodes(current).forEach(walkNode);
    }
  };

  getXmlChildNodes(node).forEach(walkNode);

  const prefix = numbering ? cleanText(resolveDocxParagraphNumberPrefix(node, numbering)) : "";
  if (prefix) {
    const first = segments[0];
    if (!first) {
      segments.push({ kind: "text", text: prefix, underline: false });
    } else if (first.kind === "text") {
      if (!first.text.startsWith(prefix)) {
        first.text = cleanText(`${prefix}${first.text}`);
      }
    } else {
      segments.unshift({ kind: "text", text: prefix, underline: false });
    }
  }

  return shrinkSuspiciousUnderlineSegments(segments)
    .map((segment) =>
      segment.kind === "text"
        ? {
            ...segment,
            text: segment.underline && /^_+$/.test(segment.text) ? segment.text : cleanText(segment.text),
            underline: Boolean(segment.underline),
            blankLine: Boolean((segment as { blankLine?: boolean }).blankLine)
          }
        : segment
    )
    .filter((segment) => segment.kind === "formula" || segment.text);
}

function extractDocxTableCellText(node: unknown, numbering?: DocxNumberingContext): string {
  const parts: string[] = [];
  for (const child of getXmlElementChildren(node)) {
    const localName = getXmlLocalName(child);
    if (localName === "p") {
      const text = extractDocxParagraphText(child, numbering);
      if (text) {
        parts.push(text);
      }
      continue;
    }
    if (localName === "tbl") {
      const nestedRows = extractDocxTableRows(child, numbering)
        .map((row) => row.join(" | "))
        .filter(Boolean);
      if (nestedRows.length > 0) {
        parts.push(nestedRows.join("\n"));
      }
    }
  }
  return cleanText(parts.join("\n"));
}

function extractDocxTableRows(node: unknown, numbering?: DocxNumberingContext): string[][] {
  return getXmlElementChildren(node, "tr")
    .map((rowNode) => getXmlElementChildren(rowNode, "tc").map((cellNode) => extractDocxTableCellText(cellNode, numbering)))
    .filter((row) => row.some(Boolean));
}

function paragraphHasDrawing(node: unknown) {
  return getXmlChildNodes(node).some((child) => {
    if (getXmlNodeType(child) !== 1) {
      return false;
    }
    const localName = getXmlLocalName(child);
    if (localName === "drawing" || localName === "pict" || localName === "object") {
      return true;
    }
    return getXmlChildNodes(child).some((nested) => {
      if (getXmlNodeType(nested) !== 1) {
        return false;
      }
      const nestedName = getXmlLocalName(nested);
      return nestedName === "drawing" || nestedName === "pict" || nestedName === "object";
    });
  });
}

async function readDocxSequence(buffer: Buffer): Promise<DocxSequenceItem[]> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    const documentEntry = zip.file("word/document.xml");
    if (!documentEntry) {
      return [];
    }

    const documentXml = await documentEntry.async("string");
    const xmlDocument = new DOMParser().parseFromString(documentXml, "application/xml");
    const numberingEntry = zip.file("word/numbering.xml");
    const numberingDocument = numberingEntry
      ? new DOMParser().parseFromString(await numberingEntry.async("string"), "application/xml")
      : undefined;
    const numbering = numberingDocument ? parseDocxNumbering(numberingDocument) : undefined;
    const documentElement = (xmlDocument as unknown as { documentElement?: unknown }).documentElement;
    const body = documentElement ? getFirstXmlElementChild(documentElement, "body") : undefined;
    if (!body) {
      return [];
    }

    const sequence: DocxSequenceItem[] = [];
    for (const child of getXmlElementChildren(body)) {
      const localName = getXmlLocalName(child);
      if (localName === "p") {
        const standaloneFormula = extractStandaloneOmmlFormula(child);
        const inlineSegments = buildDocxParagraphInlineSegments(child, numbering);
        const text = cleanText(inlineSegments.map((segment) => segment.text).join(""));
        if (text || inlineSegments.some((segment) => segment.kind === "image")) {
          sequence.push({
            kind: "paragraph",
            text,
            formula: standaloneFormula,
            inlineSegments: inlineSegments.length > 0 ? inlineSegments : undefined
          });
        }
        if (paragraphHasDrawing(child) && !inlineSegments.some((segment) => segment.kind === "image")) {
          sequence.push({ kind: "image" });
        }
        continue;
      }
      if (localName === "tbl") {
        sequence.push({ kind: "table", rows: extractDocxTableRows(child, numbering) });
      }
    }
    return sequence;
  } catch {
    return [];
  }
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
  const docxSequence = await readDocxSequence(buffer);
  const zip = await JSZip.loadAsync(buffer);
  const relsEntry = zip.file("word/_rels/document.xml.rels");
  const relsXml = relsEntry ? await relsEntry.async("string") : undefined;
  const imageRelationships = relsXml
    ? parseDocxImageRelationships(new DOMParser().parseFromString(relsXml, "application/xml"))
    : [];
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
  const blocks: SourceBlock[] = [];
  const assets: DocumentAsset[] = [];
  let order = 1;
  let pageNumber = 1;
  let documentTitle = path.parse(params.fileName).name;

  const pushBlock = (block: DraftSourceBlock) => {
    blocks.push(enrichSourceBlock(block));
    order += 1;
  };

  const mammothImages = load(result.value)("img").toArray();
  let mammothImageIndex = 0;
  const imageAssetByRelationshipId = new Map<string, PersistedDocxImageAsset>();

  for (const rel of imageRelationships) {
    const mediaPath = rel.target.startsWith("word/") ? rel.target : `word/${rel.target.replace(/^\/+/, "")}`;
    const mediaEntry = zip.file(mediaPath);
    if (!mediaEntry) {
      continue;
    }
    const imageBuffer = await mediaEntry.async("nodebuffer");
    const extension = path.extname(mediaPath).toLowerCase();
    const contentType =
      extension === ".jpg" || extension === ".jpeg"
        ? "image/jpeg"
        : extension === ".gif"
          ? "image/gif"
          : extension === ".bmp"
            ? "image/bmp"
            : extension === ".tif" || extension === ".tiff"
              ? "image/tiff"
              : extension === ".wmf"
                ? "image/wmf"
                : extension === ".emf"
                  ? "image/emf"
                  : "image/png";
    const persisted = await registerPersistedDocxImage({
      imageBuffer,
      contentType,
      assetsDir,
      assets,
      sourcePage: pageNumber
    });
    imageAssetByRelationshipId.set(rel.relationshipId, {
      assetId: persisted.assetId,
      absolutePath: persisted.absolutePath,
      mimeType: persisted.mimeType
    });
  }

  for (const item of docxSequence) {
    if (item.kind === "paragraph") {
      const text = cleanText(item.text);
      const inlineSegments = item.inlineSegments
        ?.map((segment) => {
          if (segment.kind === "text" || segment.kind === "formula") {
            return segment.kind === "text"
              ? {
                  kind: "text" as const,
                  text: segment.text,
                  underline: segment.underline ? true : undefined
                }
              : {
                  kind: "formula" as const,
                  text: segment.text,
                  formula: {
                    sourceFormat: "omml" as const,
                    ommlXml: segment.formula.ommlXml,
                    textFallback: segment.formula.textFallback,
                    displayMode: segment.formula.displayMode,
                    formulaType: segment.formula.formulaType
                  }
                };
          }
          const asset = imageAssetByRelationshipId.get(segment.imageRef);
          if (!asset) {
            return undefined;
          }
          return {
            kind: "image" as const,
            text: segment.text,
            assetId: asset.assetId,
            width: segment.width,
            height: segment.height
          };
        })
        .filter((segment): segment is NonNullable<typeof segment> => Boolean(segment));

      if (!text && !inlineSegments?.some((segment) => segment.kind === "image")) {
        continue;
      }
      if (text && blocks.length === 0) {
        documentTitle = text;
      }
      const classified = classifyTextBlock(text || "Image", "p");
      pushBlock({
        id: createId("block"),
        sourcePage: pageNumber,
        order,
        blockKind: classified.blockKind,
        editableLevel: "text",
        canSplit: classified.canSplit,
        rawText: text,
        rawHtml: `<p>${escapeHtml(text).replace(/\n/g, "<br/>")}</p>`,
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
        groupHint: classified.groupHint,
        formula: item.formula
          ? {
              sourceFormat: "omml",
              ommlXml: item.formula.ommlXml,
              textFallback: item.formula.textFallback,
              displayMode: item.formula.displayMode,
              formulaType: item.formula.formulaType
            }
          : undefined,
        inlineSegments
      });
      const hasOnlyImageSegments = inlineSegments?.length ? inlineSegments.every((segment) => segment.kind === "image") : false;
      if (!text && hasOnlyImageSegments) {
        const lastBlock = blocks[blocks.length - 1];
        if (lastBlock) {
          lastBlock.blockKind = "image";
          lastBlock.editableLevel = "bitmap";
          lastBlock.canSplit = false;
          lastBlock.groupHint = "visual";
          lastBlock.semanticRole = "visual";
          lastBlock.visualWeight = "medium";
          const firstImage = inlineSegments?.find((segment) => segment.kind === "image");
          if (firstImage?.assetId) {
            lastBlock.assetId = firstImage.assetId;
          }
          lastBlock.inlineSegments = undefined;
        }
      }
      continue;
    }

    if (item.kind === "table") {
      const rows = item.rows.filter((row) => row.some(Boolean));
      if (!rows.length) {
        continue;
      }
      const headers = normalizeHeaders(rows[0] ?? []);
      const bodyRows = normalizeRows(rows.length > 1 ? rows.slice(1) : rows);
      pushBlock({
        id: createId("block"),
        sourcePage: pageNumber,
        order,
        blockKind: "table",
        editableLevel: "table",
        canSplit: false,
        rawText: rows.map((row) => row.join(" | ")).join("\n"),
        rawHtml: `<table>${rows
          .map((row) => `<tr>${row.map((cell) => `<td>${escapeHtml(cell)}</td>`).join("")}</tr>`)
          .join("")}</table>`,
        visibility: detectVisibility(rows.flat().join(" ")),
        groupHint: detectGroupHint(rows.flat().join(" ")),
        headingStrength: "none",
        headingLevel: 0,
        pageBreakPolicy: "auto",
        sectionBoundary: false,
        table: {
          headers: rows.length > 1 ? headers : [],
          rows: rows.length > 1 ? bodyRows : normalizeRows(rows)
        }
      });
      continue;
    }
    const imageNode = mammothImages[mammothImageIndex++];
    const $image = load("<body></body>");
    if (imageNode) {
      $image("body").append(imageNode);
      createImageBlock({
        src: $image(imageNode).attr("src") ?? "",
        altText: cleanText($image(imageNode).attr("alt") ?? ""),
        sourcePage: pageNumber,
        order,
        pushBlock,
        assets
      });
    }
  }

  const semanticBlocks = attachSectionMetadata(normalizeDocumentHeadingHierarchy(blocks));
  const pages = paginateBySections(semanticBlocks, documentTitle);

  return documentParseResultSchema.parse({
    sourceType: "docx",
    fileName: params.fileName,
    title: documentTitle,
    pages,
    blocks: semanticBlocks,
    assets,
    warnings: [
      ...result.messages.map((item) => item.message),
      "DOCX parsing now prefers document.xml reading order to keep headings, paragraphs, and images aligned."
    ]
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

  const semanticBlocks = attachSectionMetadata(normalizeDocumentHeadingHierarchy(blocks));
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

