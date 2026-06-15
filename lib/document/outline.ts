import { DocumentParseResult, SemanticRole, SourceBlock } from "../types";

export type OutlineRole =
  | "document_title"
  | "module"
  | "stage"
  | "task"
  | "knowledge"
  | "summary"
  | "example"
  | "option"
  | "operational_note"
  | "teacher_note"
  | "body";

export type DocumentOutlineItem = {
  blockId: string;
  order: number;
  text: string;
  isHeading: boolean;
  outlineLevel?: 1 | 2 | 3;
  role: OutlineRole;
  patternKey: string;
  confidence: number;
  keepWithNext: boolean;
  keepWithPrevious: boolean;
  mustNotStartSlide: boolean;
  reason: string;
};

export type DocumentOutlineProfile = {
  items: DocumentOutlineItem[];
  patternSummary: Array<{
    patternKey: string;
    count: number;
    inferredLevel?: 1 | 2 | 3;
    examples: string[];
  }>;
};

function normalizeOutlineText(text: string) {
  return String(text ?? "")
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'")
    .replace(/\s+/g, "")
    .trim();
}

function displayText(text: string) {
  return String(text ?? "").replace(/\s+/g, " ").trim();
}

function isMathStageHeadingText(text: string) {
  const normalized = normalizeOutlineText(text);
  if (!normalized || normalized.length > 28) {
    return false;
  }
  return /^(?:[一二三四五六七八九十\d]+[、.．]?)?["']?[导思议展评检用]["']?(?:环节|环节设计|教学环节|课堂环节|活动设计|活动|任务|学习任务|设计)?(?:[（(]?\d+\s*(?:min|分钟)[)）]?)?$/.test(normalized);
}

function isBracketedCueHeadingText(text: string) {
  const normalized = normalizeOutlineText(text);
  if (!normalized || normalized.length > 32) {
    return false;
  }
  return /^【[^】]{1,16}】(?:[（(]?\d+\s*(?:min|分钟)[)）]?)?$/.test(normalized);
}

function shouldPreserveMathTitleStructure(block: SourceBlock) {
  if (block.visibility !== "student") {
    return false;
  }
  if (block.blockKind === "title" && isMathStageHeadingText(block.rawText)) {
    return true;
  }
  return Boolean(
    block.blockKind === "title" &&
      block.semanticRole === "promptTitle" &&
      (block.parentHeadingId || block.parentSectionId) &&
      isBracketedCueHeadingText(block.rawText)
  );
}

function isChoiceOptionText(text: string) {
  const normalized = normalizeOutlineText(text);
  return /^[A-D][.．、)）]/.test(normalized) || /A[.．、)）].*B[.．、)）].*C[.．、)）].*D[.．、)）]/.test(normalized);
}

function isNumericProblemItemText(text: string) {
  const normalized = normalizeOutlineText(text);
  if (/^（[一二三四五六七八九十]+）/.test(normalized)) {
    return false;
  }
  return /^（\d+）/.test(normalized) || /^\(\d+\)/.test(normalized) || /^\d+[.．、]/.test(normalized);
}

function isOperationalNoteText(text: string) {
  const normalized = normalizeOutlineText(text);
  return normalized.length <= 28 && /^(目的|形式|前\d?分钟|后\d?分钟|红笔标记|背记)[:：]?/.test(normalized);
}

function isTeacherPromptText(text: string) {
  const normalized = normalizeOutlineText(text);
  return /^【教师[:：]/.test(normalized) || /^教师[:：]/.test(normalized);
}

function isQuestionLikeText(text: string) {
  const normalized = normalizeOutlineText(text);
  return /[？?]|\(\s*\)|（）|____|={2,}|若|已知|求|证明|判断/.test(normalized);
}

function isEnglishExerciseBodyText(text: string) {
  const normalized = String(text ?? "").replace(/\s+/g, " ").trim();
  if (!normalized) {
    return false;
  }
  const startsWithExerciseOrdinal =
    /^[①②③④⑤⑥⑦⑧⑨⑩]/.test(normalized) || /^(?:\(\d{1,2}\)|（\d{1,2}）|\d{1,2}[.．、])/.test(normalized);
  if (!startsWithExerciseOrdinal) {
    return false;
  }
  const body = normalized
    .replace(/^[①②③④⑤⑥⑦⑧⑨⑩]\s*/, "")
    .replace(/^(?:\(\d{1,2}\)|（\d{1,2}）|\d{1,2}[.．、])\s*/, "");
  const englishLetterCount = (body.match(/[A-Za-z]/g) ?? []).length;
  return (
    englishLetterCount >= 12 &&
    (/_{2,}|translate|fill in|complete|choose|match|rewrite|answer/i.test(body) ||
      /[.?!,]/.test(body) ||
      body.length >= 36)
  );
}

function headingPatternKey(text: string) {
  const normalized = normalizeOutlineText(text);
  if (/^【[^】]{1,24}】/.test(normalized)) {
    return "bracket-title";
  }
  if (/^[一二三四五六七八九十]+[、.．]?["'][^"']{1,8}["']/.test(normalized)) {
    return "quoted-cn-ordinal-title";
  }
  if (/^[一二三四五六七八九十]+[、.．]/.test(normalized)) {
    return "cn-ordinal-title";
  }
  if (/^（[一二三四五六七八九十]+）[、.．]?/.test(normalized)) {
    return "paren-cn-ordinal-title";
  }
  if (/^(任务|活动|环节|步骤|主题|模块)[一二三四五六七八九十\d]+/.test(normalized)) {
    return "named-ordinal-title";
  }
  if (/^\d+[.．、]/.test(normalized)) {
    return "numeric-line";
  }
  if (/^（\d+）/.test(normalized) || /^\(\d+\)/.test(normalized)) {
    return "paren-numeric-line";
  }
  return "plain-title";
}

function inferRole(block: SourceBlock, patternKey: string): OutlineRole {
  const text = normalizeOutlineText(block.rawText);
  if (isChoiceOptionText(text)) {
    return "option";
  }
  if (isEnglishExerciseBodyText(block.rawText)) {
    return "example";
  }
  if (isOperationalNoteText(text)) {
    return "operational_note";
  }
  if (isTeacherPromptText(text)) {
    return "teacher_note";
  }
  if (block.semanticRole === "summaryTitle" || /小结|总结|思维导图|回顾/.test(text)) {
    return "summary";
  }
  if (/知识点|公式|定理|性质|法则|求点的坐标|题型/.test(text)) {
    return "knowledge";
  }
  if (patternKey === "quoted-cn-ordinal-title" || /导|思|议|展|评|检|板书设计/.test(text)) {
    return "stage";
  }
  if (patternKey === "bracket-title") {
    return /目标|标准|重点|难点|素养|评价/.test(text) ? "module" : "task";
  }
  if (isNumericProblemItemText(text) && isQuestionLikeText(text)) {
    return "example";
  }
  if (block.semanticRole === "moduleTitle") {
    return "module";
  }
  if (block.semanticRole === "taskTitle" || block.semanticRole === "promptTitle") {
    return "task";
  }
  if (block.semanticRole === "topicTitle") {
    return "stage";
  }
  return "body";
}

function isCandidateHeading(block: SourceBlock) {
  const text = normalizeOutlineText(block.rawText);
  if (!text || block.visibility !== "student") {
    return false;
  }
  if (isEnglishExerciseBodyText(block.rawText)) {
    return false;
  }
  return block.blockKind === "title" || block.headingLevel > 0 || block.topicStart || block.semanticRole.endsWith("Title");
}

function clampOutlineLevel(level: number): 1 | 2 | 3 {
  if (level <= 1) return 1;
  if (level === 2) return 2;
  return 3;
}

export function buildDocumentOutlineProfile(parseResult: DocumentParseResult): DocumentOutlineProfile {
  const orderedBlocks = parseResult.blocks.filter((block) => block.visibility === "student").sort((left, right) => left.order - right.order);
  const initialItems = orderedBlocks.map((block) => {
    const text = displayText(block.rawText);
    const patternKey = headingPatternKey(text);
    const role = inferRole(block, patternKey);
    const forcedNonHeading = role === "option" || role === "operational_note" || role === "teacher_note" || (role === "example" && isQuestionLikeText(text));
    const isHeading = isCandidateHeading(block) && !forcedNonHeading;
    return { block, text, patternKey, role, isHeading };
  });

  const patternCounts = new Map<string, { count: number; examples: string[]; minHeadingLevel: number; firstOrder: number }>();
  for (const item of initialItems) {
    if (!item.isHeading) {
      continue;
    }
    const current = patternCounts.get(item.patternKey) ?? {
      count: 0,
      examples: [],
      minHeadingLevel: 3,
      firstOrder: item.block.order
    };
    current.count += 1;
    current.minHeadingLevel = Math.min(current.minHeadingLevel, item.block.headingLevel || 3);
    current.firstOrder = Math.min(current.firstOrder, item.block.order);
    if (current.examples.length < 3) {
      current.examples.push(item.text);
    }
    patternCounts.set(item.patternKey, current);
  }

  const structuralPatterns = [...patternCounts.entries()]
    .filter(([, stats]) => stats.count >= 2)
    .sort((left, right) => left[1].firstOrder - right[1].firstOrder || left[1].minHeadingLevel - right[1].minHeadingLevel);
  const patternLevels = new Map<string, 1 | 2 | 3>();
  structuralPatterns.forEach(([patternKey, stats], index) => {
    const inferred = clampOutlineLevel(Math.min(clampOutlineLevel(stats.minHeadingLevel || index + 1), clampOutlineLevel(index + 1)));
    patternLevels.set(patternKey, inferred);
  });

  const items: DocumentOutlineItem[] = initialItems.map((item, index) => {
    const { block, role, patternKey } = item;
    const previous = orderedBlocks[index - 1];
    const next = orderedBlocks[index + 1];
    const forcedNonHeading = role === "option" || role === "operational_note" || role === "teacher_note" || (role === "example" && isQuestionLikeText(block.rawText));
    const isHeading = item.isHeading && !forcedNonHeading;
    const inferredLevel =
      isHeading && role === "document_title"
        ? 1
        : isHeading && role === "stage"
          ? 1
          : isHeading && role === "module"
            ? clampOutlineLevel(block.headingLevel || 2)
            : isHeading && role === "summary"
              ? 2
              : isHeading
                ? patternLevels.get(patternKey) ?? clampOutlineLevel(block.headingLevel || 3)
                : undefined;
    const keepWithNext = Boolean(isHeading && next && next.blockKind !== "title") || role === "operational_note";
    const keepWithPrevious =
      role === "option" ||
      role === "operational_note" ||
      role === "teacher_note" ||
      (role === "example" && Boolean(previous)) ||
      Boolean(block.blockKind !== "title" && previous?.blockKind === "title");
    const mustNotStartSlide = role === "option" || role === "operational_note" || role === "teacher_note";
    return {
      blockId: block.id,
      order: block.order,
      text: item.text,
      isHeading,
      outlineLevel: inferredLevel,
      role,
      patternKey,
      confidence: isHeading ? (patternCounts.get(patternKey)?.count ?? 1) / Math.max(1, structuralPatterns.length + 1) : 0.85,
      keepWithNext,
      keepWithPrevious,
      mustNotStartSlide,
      reason: forcedNonHeading
        ? "Demoted from title-like text because it behaves like an option, operation note, teacher note, or problem item."
        : isHeading
          ? "Inferred from this document's repeated heading pattern and parsed semantic metadata."
          : "Body content or continuation line."
    };
  });

  const patternSummary = [...patternCounts.entries()].map(([patternKey, stats]) => ({
    patternKey,
    count: stats.count,
    inferredLevel: patternLevels.get(patternKey),
    examples: stats.examples
  }));

  return { items, patternSummary };
}

export function outlineItemForBlock(profile: DocumentOutlineProfile | undefined, block: SourceBlock | undefined) {
  if (!profile || !block) {
    return undefined;
  }
  return profile.items.find((item) => item.blockId === block.id);
}

function semanticRoleForOutlineRole(role: OutlineRole): SemanticRole {
  if (role === "document_title" || role === "stage") {
    return "stageTitle";
  }
  if (role === "module") {
    return "moduleTitle";
  }
  if (role === "task" || role === "knowledge") {
    return "taskTitle";
  }
  if (role === "summary") {
    return "summaryTitle";
  }
  if (role === "example") {
    return "promptTitle";
  }
  if (role === "teacher_note") {
    return "teacherNote";
  }
  return "bodyText";
}

export function applyDocumentOutlineProfile(parseResult: DocumentParseResult, profile: DocumentOutlineProfile): DocumentParseResult {
  const itemByBlockId = new Map(profile.items.map((item) => [item.blockId, item]));

  return {
    ...parseResult,
    blocks: parseResult.blocks.map((block) => {
      const item = itemByBlockId.get(block.id);
      if (!item || block.visibility !== "student") {
        return block;
      }

      const preserveMathTitle = shouldPreserveMathTitleStructure(block);
      if (preserveMathTitle && !item.isHeading) {
        const isStage = isMathStageHeadingText(block.rawText);
        const outlineLevel = isStage ? 1 : clampOutlineLevel(block.headingLevel || 3);
        return {
          ...block,
          blockKind: "title",
          headingLevel: outlineLevel,
          headingStrength: outlineLevel === 1 ? "strong" : block.headingStrength,
          pageBreakPolicy: outlineLevel === 1 ? "hard" : block.pageBreakPolicy,
          sectionBoundary: outlineLevel === 1 ? true : block.sectionBoundary,
          semanticRole: isStage ? "stageTitle" : block.semanticRole,
          topicStart: outlineLevel <= 2 ? true : block.topicStart,
          taskLevel: isStage ? 1 : Math.max(block.taskLevel ?? 0, outlineLevel),
          titleKind: block.titleKind ?? (outlineLevel >= 3 ? "cue" : "structural")
        } satisfies SourceBlock;
      }

      if (item.isHeading) {
        const outlineLevel = item.outlineLevel ?? 3;
        return {
          ...block,
          blockKind: block.blockKind === "table" || block.blockKind === "image" || block.blockKind === "bitmapRegion" || block.blockKind === "pageSnapshot" ? block.blockKind : "title",
          headingLevel: outlineLevel,
          headingStrength: outlineLevel === 1 ? "strong" : "soft",
          pageBreakPolicy: outlineLevel === 1 ? "hard" : "soft",
          semanticRole: semanticRoleForOutlineRole(item.role),
          topicStart: outlineLevel <= 2,
          taskLevel: outlineLevel,
          titleKind: outlineLevel >= 3 ? "cue" : "structural"
        } satisfies SourceBlock;
      }

      const demoteTitleLike = block.blockKind === "title" || block.headingLevel > 0 || block.semanticRole.endsWith("Title");
      return {
        ...block,
        blockKind: demoteTitleLike ? "paragraph" : block.blockKind,
        headingLevel: demoteTitleLike ? 0 : block.headingLevel,
        headingStrength: demoteTitleLike ? "none" : block.headingStrength,
        pageBreakPolicy: item.mustNotStartSlide ? "auto" : block.pageBreakPolicy,
        semanticRole: semanticRoleForOutlineRole(item.role),
        topicStart: false,
        taskLevel: 0,
        titleKind: undefined
      } satisfies SourceBlock;
    })
  };
}
