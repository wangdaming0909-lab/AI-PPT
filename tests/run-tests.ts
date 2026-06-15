import { strict as assert } from "node:assert";
import { mkdir, rm, writeFile, readFile } from "node:fs/promises";
import path from "node:path";
import JSZip from "jszip";
import sharp from "sharp";
import { collectPagePlannerPayload } from "../lib/ai/client";
import { buildDocumentOutlineProfile } from "../lib/document/outline";
import { parseDocument } from "../lib/document/parse";
import { __planTestUtils, buildLayoutPlan } from "../lib/layout/plan";
import { isMathTeachingStageTitle } from "../lib/layout/profiles/math";
import { resolvePaginationProfile, semanticChunkProfile } from "../lib/layout/profiles";
import { TaskLogger } from "../lib/logger";
import { __pipelineTestUtils } from "../lib/pipeline/generate";
import { saveUploadedFile } from "../lib/storage";
import {
  __testUtils,
  buildChemistryTextRuns,
  exportLayoutPlanToPptx,
  normalizeReactionText,
  parseChemistryReactionLine
} from "../lib/ppt/export";
import { aiChunkPagePlanSchema } from "../lib/types";

async function withTempDir(name: string, fn: (dir: string) => Promise<void>) {
  const dir = path.join(process.cwd(), ".codex-build", "tmp", name);
  await rm(dir, { recursive: true, force: true });
  await mkdir(dir, { recursive: true });
  await fn(dir);
}

function mockRequest() {
  return {
    fileId: "fake",
    subject: "chemistry" as const,
    layoutModel: "mock",
    layoutMode: "layout_only" as const,
    designProfile: "classroom" as const,
    preserveMode: "strict" as const,
    preserveReadingOrder: true as const,
    enforceGlobalBodyFont: true as const,
    bodyFontPt: 12,
    mergePreference: "balanced_visual_scaling" as const,
    outputEditability: "text_and_simple_table" as const
  };
}

function testChemistrySubjectUsesChemistryProfiles() {
  const paginationProfile = resolvePaginationProfile(mockRequest());
  assert.equal(paginationProfile, "chemistry");
  assert.equal(semanticChunkProfile(paginationProfile), "chemistry");
}

function testBiologySubjectUsesBiologyProfiles() {
  const request = { ...mockRequest(), subject: "biology" as const };
  const paginationProfile = resolvePaginationProfile(request);
  assert.equal(paginationProfile, "biology");
  assert.equal(semanticChunkProfile(paginationProfile), "default");
}

function humanitiesTextBlock(overrides: Partial<any> & { id: string; order: number; rawText: string }) {
  const { id, order, rawText, ...rest } = overrides;
  return {
    id,
    sourcePage: 1,
    order,
    blockKind: "paragraph" as const,
    editableLevel: "text" as const,
    canSplit: true,
    rawText,
    visibility: "student" as const,
    groupHint: "general" as const,
    headingStrength: "none" as const,
    headingLevel: 0,
    pageBreakPolicy: "auto" as const,
    sectionBoundary: false,
    semanticRole: "bodyText" as const,
    topicStart: false,
    taskLevel: 0,
    visualWeight: "none" as const,
    ...rest
  };
}

function testHumanitiesNormalizePromotesStageAndTeacherNotes() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "history.html",
    title: "history",
    pages: [{ pageNumber: 1, title: "history", blockIds: ["lesson", "stage", "note-title", "note-body", "question"] }],
    blocks: [
      humanitiesTextBlock({ id: "lesson", order: 1, rawText: "第1课 文明的产生与早期发展" }),
      humanitiesTextBlock({ id: "stage", order: 2, rawText: "1.导：" }),
      humanitiesTextBlock({ id: "note-title", order: 3, rawText: "【精讲精析】" }),
      humanitiesTextBlock({ id: "note-body", order: 4, rawText: "强调世界古代史、近代史、现代史的时间节点。" }),
      humanitiesTextBlock({ id: "question", order: 5, rawText: "1.根据材料指出文明起源有什么特点？" })
    ],
    assets: [],
    warnings: []
  };

  const normalized = __planTestUtils.normalizeHumanitiesPlanningParseResult(parseResult as any);
  const lesson = normalized.blocks.find((block) => block.id === "lesson");
  const stage = normalized.blocks.find((block) => block.id === "stage");
  const noteTitle = normalized.blocks.find((block) => block.id === "note-title");
  const noteBody = normalized.blocks.find((block) => block.id === "note-body");
  const question = normalized.blocks.find((block) => block.id === "question");

  assert.equal(lesson?.blockKind, "title");
  assert.equal(lesson?.semanticRole, "moduleTitle");
  assert.equal(stage?.blockKind, "title");
  assert.equal(stage?.semanticRole, "stageTitle");
  assert.equal(stage?.pageBreakPolicy, "hard");
  assert.equal(noteTitle?.visibility, "teacherNote");
  assert.equal(noteBody?.visibility, "teacherNote");
  assert.equal(question?.visibility, "student");
  assert.equal(noteTitle?.parentSectionId, "stage");
  assert.equal(noteBody?.parentSectionId, "stage");
  assert.equal(question?.parentSectionId, "stage");
}

async function testHumanitiesBuildLayoutPlanKeepsTeacherNotesOutOfBody() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "history.html",
    title: "history",
    pages: [
      {
        pageNumber: 1,
        title: "history",
        blockIds: ["cover", "module", "goal", "stage", "image", "note-title", "note-body", "prompt"]
      }
    ],
    blocks: [
      humanitiesTextBlock({ id: "cover", order: 1, rawText: "第一单元 古代文明的产生与发展" }),
      humanitiesTextBlock({ id: "module", order: 2, rawText: "第1课 文明的产生与早期发展" }),
      humanitiesTextBlock({ id: "goal", order: 3, rawText: "【学习目标】", blockKind: "title", semanticRole: "promptTitle", headingLevel: 3 }),
      humanitiesTextBlock({ id: "stage", order: 4, rawText: "2.思" }),
      {
        id: "image",
        sourcePage: 1,
        order: 5,
        blockKind: "image" as const,
        editableLevel: "bitmap" as const,
        canSplit: false,
        rawText: "",
        visibility: "student" as const,
        groupHint: "visual" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "visual" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "medium" as const,
        assetId: "asset-1"
      },
      humanitiesTextBlock({ id: "note-title", order: 6, rawText: "【精讲精析】" }),
      humanitiesTextBlock({ id: "note-body", order: 7, rawText: "提问学生回答文明产生的过程，总结文明产生的标志。" }),
      humanitiesTextBlock({ id: "prompt", order: 8, rawText: "1.根据图片指出文明起源有什么特点？" })
    ],
    assets: [
      {
        id: "asset-1",
        kind: "bitmap" as const,
        sourcePage: 1,
        dataUri: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4////fwAJ+wP9KobjigAAAABJRU5ErkJggg==",
        mimeType: "image/png",
        width: 1,
        height: 1,
        title: "img"
      }
    ],
    warnings: []
  };

  const { fidelityReport } = await buildLayoutPlan({
    parseResult: parseResult as any,
    request: { ...mockRequest(), subject: "history" as const },
    logger: new TaskLogger()
  });

  assert.ok(fidelityReport.totalTeacherNoteBlocks >= 2);
  assert.equal(fidelityReport.teacherNoteBlockIds.length, fidelityReport.totalTeacherNoteBlocks);
  assert.equal(fidelityReport.missingBlockIds.includes("note-title"), false);
  assert.equal(fidelityReport.missingBlockIds.includes("note-body"), false);
}

async function testHumanitiesTeacherNotesStayWithinTheirOwnStage() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "history.html",
    title: "history",
    pages: [
      {
        pageNumber: 1,
        title: "history",
        blockIds: ["lesson", "stage-guide", "guide-body", "guide-note-title", "guide-note-body", "stage-think", "think-body", "think-note-title", "think-note-body"]
      }
    ],
    blocks: [
      humanitiesTextBlock({ id: "lesson", order: 1, rawText: "第1课 文明的产生与早期发展" }),
      humanitiesTextBlock({ id: "stage-guide", order: 2, rawText: "1.导：" }),
      humanitiesTextBlock({ id: "guide-body", order: 3, rawText: "观察图片并概括大河流域文明出现的位置特点。" }),
      humanitiesTextBlock({ id: "guide-note-title", order: 4, rawText: "【精讲精析】" }),
      humanitiesTextBlock({ id: "guide-note-body", order: 5, rawText: "导入时先让学生从地图定位，再自然过渡到文明起源条件。" }),
      humanitiesTextBlock({ id: "stage-think", order: 6, rawText: "2.思" }),
      humanitiesTextBlock({ id: "think-body", order: 7, rawText: "结合材料分析早期文明产生的共同因素。" }),
      humanitiesTextBlock({ id: "think-note-title", order: 8, rawText: "【精讲精析】" }),
      humanitiesTextBlock({ id: "think-note-body", order: 9, rawText: "追问地理环境、生产力和社会分工三者之间的关系。" })
    ],
    assets: [],
    warnings: []
  };

  const { plan } = await buildLayoutPlan({
    parseResult: parseResult as any,
    request: { ...mockRequest(), subject: "history" as const },
    logger: new TaskLogger()
  });

  const guideSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === "guide-body"));
  const thinkSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === "think-body"));
  const lessonSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === "lesson"));

  assert.ok(guideSlide);
  assert.ok(thinkSlide);
  assert.ok(lessonSlide);
  assert.ok(guideSlide.teacherNoteIds.includes("guide-note-title"));
  assert.ok(guideSlide.teacherNoteIds.includes("guide-note-body"));
  assert.equal(guideSlide.teacherNoteIds.includes("think-note-title"), false);
  assert.equal(guideSlide.teacherNoteIds.includes("think-note-body"), false);
  assert.ok(thinkSlide.teacherNoteIds.includes("think-note-title"));
  assert.ok(thinkSlide.teacherNoteIds.includes("think-note-body"));
  assert.equal(thinkSlide.teacherNoteIds.includes("guide-note-title"), false);
  assert.equal(thinkSlide.teacherNoteIds.includes("guide-note-body"), false);
  assert.equal(lessonSlide.teacherNoteIds.length, 0);
}

async function testHumanitiesImageStaysWithPromptWhenSlideCanFit() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "history.html",
    title: "history",
    pages: [
      {
        pageNumber: 1,
        title: "history",
        blockIds: ["lesson", "stage", "image", "prompt"]
      }
    ],
    blocks: [
      humanitiesTextBlock({ id: "lesson", order: 1, rawText: "第1课 文明的产生与早期发展" }),
      humanitiesTextBlock({ id: "stage", order: 2, rawText: "2.思" }),
      {
        id: "image",
        sourcePage: 1,
        order: 3,
        blockKind: "image" as const,
        editableLevel: "bitmap" as const,
        canSplit: false,
        rawText: "",
        visibility: "student" as const,
        groupHint: "visual" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "visual" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "medium" as const,
        assetId: "asset-1"
      },
      humanitiesTextBlock({ id: "prompt", order: 4, rawText: "1.根据图片指出文明起源有什么特点？" })
    ],
    assets: [
      {
        id: "asset-1",
        kind: "bitmap" as const,
        sourcePage: 1,
        dataUri: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4////fwAJ+wP9KobjigAAAABJRU5ErkJggg==",
        mimeType: "image/png",
        width: 1,
        height: 1,
        title: "img"
      }
    ],
    warnings: []
  };

  const { plan } = await buildLayoutPlan({
    parseResult: parseResult as any,
    request: { ...mockRequest(), subject: "history" as const },
    logger: new TaskLogger()
  });

  const stageSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === "stage"));
  assert.ok(stageSlide);
  assert.ok(stageSlide.placements.some((placement) => placement.blockId === "image"));
  assert.ok(stageSlide.placements.some((placement) => placement.blockId === "prompt"));
}

function testMathTeachingStageTitleRecognizesFlexibleStageLabels() {
  const makeBlock = (rawText: string) =>
    ({
      id: rawText,
      sourcePage: 1,
      order: 1,
      blockKind: "title" as const,
      editableLevel: "text" as const,
      canSplit: false,
      rawText,
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "soft" as const,
      headingLevel: 2,
      pageBreakPolicy: "soft" as const,
      sectionBoundary: false,
      semanticRole: "topicTitle" as const,
      topicStart: true,
      taskLevel: 0,
      visualWeight: "none" as const
    });

  assert.equal(isMathTeachingStageTitle(makeBlock("二、“思”（12min）")), true);
  assert.equal(isMathTeachingStageTitle(makeBlock("思环节设计")), true);
  assert.equal(isMathTeachingStageTitle(makeBlock("展示活动")), true);
  assert.equal(isMathTeachingStageTitle(makeBlock("思考：用向量解决问题")), false);
}

function testMathNumberedTaskLineIsNotStageTitle() {
  const block = {
    id: "math-task-title",
    sourcePage: 1,
    order: 2,
    blockKind: "title" as const,
    editableLevel: "text" as const,
    canSplit: false,
    rawText: "5.���ɿα�P39��ϰT1",
    visibility: "student" as const,
    groupHint: "check" as const,
    headingStrength: "soft" as const,
    headingLevel: 3,
    pageBreakPolicy: "auto" as const,
    sectionBoundary: false,
    semanticRole: "topicTitle" as const,
    topicStart: false,
    taskLevel: 0,
    visualWeight: "none" as const,
    parentHeadingId: "math-stage-heading"
  };

  assert.equal(isMathTeachingStageTitle(block), false);
}

async function createMinimalDocx(filePath: string, documentXml: string) {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    </Types>`
  );
  zip.folder("_rels")?.file(
    ".rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
    </Relationships>`
  );
  zip.folder("word")?.file("document.xml", documentXml);
  zip.folder("word")?.folder("_rels")?.file(
    "document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`
  );

  const content = await zip.generateAsync({ type: "nodebuffer" });
  await writeFile(filePath, content);
}

async function createMinimalDocxWithInlineImage(filePath: string, documentXml: string) {
  const zip = new JSZip();
  const imageBase64 =
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4////fwAJ+wP9KobjigAAAABJRU5ErkJggg==";
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Default Extension="png" ContentType="image/png"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    </Types>`
  );
  zip.folder("_rels")?.file(
    ".rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
    </Relationships>`
  );
  zip.folder("word")?.file("document.xml", documentXml);
  zip.folder("word")?.folder("_rels")?.file(
    "document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rIdImage1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
    </Relationships>`
  );
  zip.folder("word")?.folder("media")?.file("image1.png", Buffer.from(imageBase64, "base64"));

  const content = await zip.generateAsync({ type: "nodebuffer" });
  await writeFile(filePath, content);
}

async function testHtmlParseAndLayout() {
  await withTempDir("html-parse", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><head><title>HTML Lesson</title></head><body>
        <h1>Sulfur Lesson</h1>
        <p>Sulfur can exist in multiple forms.</p>
        <h2>Learning Objectives</h2>
        <p>Students can describe how to test sulfate ions.</p>
        <h2>Guide Stage</h2>
        <p>Observe the experiment and raise a testable question.</p>
        <p>Teacher note: Prepare dilute sulfuric acid and barium chloride solution.</p>
        <table><tr><th>Form</th><th>Example</th></tr><tr><td>Element</td><td>S</td></tr><tr><td>Compound</td><td>SO2</td></tr></table>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    assert.equal(parseResult.sourceType, "html");
    assert.ok(parseResult.blocks.some((block) => block.blockKind === "title"));
    assert.ok(parseResult.blocks.some((block) => block.blockKind === "table"));
    assert.ok(parseResult.blocks.some((block) => block.visibility === "teacherNote"));
    assert.ok(parseResult.pages.length > 1);

    const { plan, layoutValidation, fidelityReport } = await buildLayoutPlan({
      parseResult,
      request: mockRequest(),
      logger: new TaskLogger()
    });

    assert.ok(plan.slides.length >= 1);
    assert.equal(layoutValidation.valid, true);
    assert.equal(fidelityReport.missingBlockIds.length, 0);
    assert.ok(fidelityReport.totalTeacherNoteBlocks > 0);
    assert.ok(fidelityReport.teacherNoteBlockIds.length > 0);
    assert.equal(fidelityReport.fontConsistencyPreserved, true);
  });
}

async function testDocxOmmlChemistryFormulaIsPreservedAsText() {
  await withTempDir("docx-omml-chemistry", async (dir) => {
    const filePath = path.join(dir, "chemistry.docx");
    await createMinimalDocx(
      filePath,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <w:body>
          <w:p>
            <w:r><w:t>纭吀鏍圭瀛愶細</w:t></w:r>
            <m:oMath>
              <m:sSubSup>
                <m:e>
                  <m:r><m:t>SO</m:t></m:r>
                </m:e>
                <m:sub>
                  <m:r><m:t>4</m:t></m:r>
                </m:sub>
                <m:sup>
                  <m:r><m:t>2-</m:t></m:r>
                </m:sup>
              </m:sSubSup>
            </m:oMath>
          </w:p>
          <w:p>
            <m:oMath>
              <m:r><m:t>4FeS</m:t></m:r>
              <m:sSub>
                <m:e><m:r><m:t>2</m:t></m:r></m:e>
                <m:sub><m:r><m:t></m:t></m:r></m:sub>
              </m:sSub>
              <m:r><m:t>+11O</m:t></m:r>
              <m:sSub>
                <m:e><m:r><m:t>2</m:t></m:r></m:e>
                <m:sub><m:r><m:t></m:t></m:r></m:sub>
              </m:sSub>
              <m:r><m:t>鈫?Fe</m:t></m:r>
              <m:sSub>
                <m:e><m:r><m:t>2</m:t></m:r></m:e>
                <m:sub><m:r><m:t></m:t></m:r></m:sub>
              </m:sSub>
              <m:r><m:t>O</m:t></m:r>
              <m:sSub>
                <m:e><m:r><m:t>3</m:t></m:r></m:e>
                <m:sub><m:r><m:t></m:t></m:r></m:sub>
              </m:sSub>
              <m:r><m:t>+8SO</m:t></m:r>
              <m:sSub>
                <m:e><m:r><m:t>2</m:t></m:r></m:e>
                <m:sub><m:r><m:t></m:t></m:r></m:sub>
              </m:sSub>
            </m:oMath>
          </w:p>
          <w:sectPr/>
        </w:body>
      </w:document>`
    );

    const parseResult = await parseDocument({ filePath, fileName: "chemistry.docx", taskDir: dir });
    const allText = parseResult.blocks.map((block) => block.rawText).join("\n");
    assert.match(allText, /SO\s*4\s*2-/);
    assert.match(allText, /4FeS\s*2\s*\+11O\s*2/);
    assert.match(allText, /Fe\s*2\s*O\s*3\s*\+8SO\s*2/);
    const formulaBlock = parseResult.blocks.find((block) => block.formula?.sourceFormat === "omml");
    assert.ok(formulaBlock);
    assert.match(formulaBlock.formula?.ommlXml ?? "", /<m:oMath/);
    assert.equal(formulaBlock.formula?.formulaType, "chemistry");
  });
}

async function testDocxMixedInlineFormulaDoesNotLeakToNextBlock() {
  await withTempDir("docx-inline-formula-segments", async (dir) => {
    const filePath = path.join(dir, "inline-formula.docx");
    await createMinimalDocx(
      filePath,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <w:body>
          <w:p>
            <w:r><w:t>reaction: </w:t></w:r>
            <m:oMath>
              <m:r><m:t>2SO2+O2</m:t></m:r>
              <m:limUpp><m:e><m:r><m:t>=</m:t></m:r></m:e><m:lim><m:r><m:t>cat</m:t></m:r></m:lim></m:limUpp>
              <m:r><m:t>2SO3</m:t></m:r>
            </m:oMath>
            <w:r><w:t> keep text</w:t></w:r>
          </w:p>
          <w:p><w:r><w:t>next heading</w:t></w:r></w:p>
          <w:sectPr/>
        </w:body>
      </w:document>`
    );

    const parseResult = await parseDocument({ filePath, fileName: "inline-formula.docx", taskDir: dir });
    const first = parseResult.blocks[0];
    const second = parseResult.blocks[1];

    assert.ok(first);
    assert.ok(second);
    assert.match(first.rawText, /reaction:/);
    assert.match(first.rawText, /keep text/);
    const inlineFormulaSegment = first.inlineSegments?.find((segment) => segment.kind === "formula");
    assert.ok(inlineFormulaSegment && inlineFormulaSegment.kind === "formula");
    assert.equal(inlineFormulaSegment?.kind === "formula" ? inlineFormulaSegment.formula.displayMode : undefined, "inline");
    assert.equal(second.rawText, "next heading");
    assert.equal(second.formula, undefined);
    assert.ok(!second.inlineSegments?.some((segment) => segment.kind === "formula"));
  });
}

async function testPptExportPatchesStandaloneOmmlFormula() {
  await withTempDir("ppt-omml-formula", async (dir) => {
    const outputPath = path.join(dir, "formula.pptx");
    const parseResult = {
      sourceType: "docx" as const,
      fileName: "formula.docx",
      title: "Formula",
      pages: [{ pageNumber: 1, title: "Formula", blockIds: ["formula-block"] }],
      blocks: [
        {
          id: "formula-block",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "SO42-",
          rawHtml: "<p>SO42-</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const,
          formula: {
            sourceFormat: "omml" as const,
            ommlXml: `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:sSubSup><m:e><m:r><w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:sz w:val="21"/></w:rPr><m:t>SO</m:t></m:r></m:e><m:sub><m:r><m:t>4</m:t></m:r></m:sub><m:sup><m:r><m:t>2-</m:t></m:r></m:sup></m:sSubSup></m:oMath>`,
            textFallback: "SO42-",
            displayMode: "block" as const,
            formulaType: "chemistry" as const
          }
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "chemistry",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "stackedReadingOrder",
            designProfile: "classroom",
            placements: [{ blockId: "formula-block", regionId: "stack_1", frame: { x: 0.1, y: 0.2, w: 0.7, h: 0.2 } }],
            sourceSequence: ["formula-block"],
            placementSequence: ["formula-block"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 28, tableFontPt: 14, captionFontPt: 11 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = await zip.file("ppt/slides/slide1.xml")?.async("string");
    assert.ok(slideXml);
    assert.match(slideXml ?? "", /<a14:m>/);
    assert.match(slideXml ?? "", /<m:oMath/);
    assert.match(slideXml ?? "", /<w:sz w:val="48"\/>/);
    assert.match(slideXml ?? "", /<w:szCs w:val="48"\/>/);
    assert.match(slideXml ?? "", /<a:defRPr sz="2400"\/>/);
    assert.match(slideXml ?? "", /<a:endParaRPr lang="zh-CN" sz="2400"\/>/);
    assert.doesNotMatch(slideXml ?? "", /<w:sz w:val="21"\/>/);
    assert.doesNotMatch(slideXml ?? "", /FORMULA_1_formula-block/);
  });
}

async function testPptExportKeepsInlineTextAroundOmmlFormula() {
  await withTempDir("ppt-inline-omml-mixed", async (dir) => {
    const outputPath = path.join(dir, "inline-mixed.pptx");
    const parseResult = {
      sourceType: "docx" as const,
      fileName: "inline-mixed.docx",
      title: "Inline Mixed",
      pages: [{ pageNumber: 1, title: "Inline Mixed", blockIds: ["mixed-block"] }],
      blocks: [
        {
          id: "mixed-block",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "prefix SO42- suffix",
          rawHtml: "<p>prefix SO42- suffix</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const,
          formula: {
            sourceFormat: "omml" as const,
            ommlXml: `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:sSubSup><m:e><m:r><m:t>SO</m:t></m:r></m:e><m:sub><m:r><m:t>4</m:t></m:r></m:sub><m:sup><m:r><m:t>2-</m:t></m:r></m:sup></m:sSubSup></m:oMath>`,
            textFallback: "SO42-",
            displayMode: "inline" as const,
            formulaType: "chemistry" as const
          },
          inlineSegments: [
            { kind: "text" as const, text: "prefix " },
            {
              kind: "formula" as const,
              text: "SO42-",
              formula: {
                sourceFormat: "omml" as const,
                ommlXml: `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:sSubSup><m:e><m:r><w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:sz w:val="21"/></w:rPr><m:t>SO</m:t></m:r></m:e><m:sub><m:r><m:t>4</m:t></m:r></m:sub><m:sup><m:r><m:t>2-</m:t></m:r></m:sup></m:sSubSup></m:oMath>`,
                textFallback: "SO42-",
                displayMode: "inline" as const,
                formulaType: "chemistry" as const
              }
            },
            { kind: "text" as const, text: " suffix" }
          ]
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "chemistry",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "stackedReadingOrder",
            designProfile: "classroom",
            placements: [{ blockId: "mixed-block", regionId: "stack_1", frame: { x: 0.1, y: 0.2, w: 0.7, h: 0.2 } }],
            sourceSequence: ["mixed-block"],
            placementSequence: ["mixed-block"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 28, tableFontPt: 14, captionFontPt: 11 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = await zip.file("ppt/slides/slide1.xml")?.async("string");
    assert.ok(slideXml);
    assert.match(slideXml ?? "", /prefix/);
    assert.match(slideXml ?? "", /suffix/);
    assert.match(slideXml ?? "", /<a14:m>/);
    assert.match(slideXml ?? "", /<m:oMath/);
    assert.match(slideXml ?? "", /<w:sz w:val="48"\/>/);
    assert.match(slideXml ?? "", /<w:szCs w:val="48"\/>/);
    assert.match(slideXml ?? "", /<a:defRPr sz="2400"\/>/);
    assert.match(slideXml ?? "", /<a:endParaRPr lang="zh-CN" sz="2400"\/>/);
    assert.doesNotMatch(slideXml ?? "", /<w:sz w:val="21"\/>/);
    assert.match(slideXml ?? "", /NativeFormula_1_mixed-block_inline/);
    assert.doesNotMatch(slideXml ?? "", /NativeFormula_1_mixed-block_line_/);
  });
}

async function testPptExportUsesFormulaSlotWidthForSegmentedInlineFormula() {
  await withTempDir("ppt-inline-formula-slot", async (dir) => {
    const imagePath = path.join(dir, "dot.png");
    await sharp({
      create: {
        width: 8,
        height: 8,
        channels: 4,
        background: { r: 0, g: 0, b: 0, alpha: 1 }
      }
    })
      .png()
      .toFile(imagePath);

    const outputPath = path.join(dir, "inline-slot.pptx");
    const parseResult = {
      sourceType: "docx" as const,
      fileName: "inline-slot.docx",
      title: "Inline Slot",
      pages: [{ pageNumber: 1, title: "Inline Slot", blockIds: ["mixed-block"] }],
      blocks: [
        {
          id: "mixed-block",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "prefix x1x2 suffix",
          rawHtml: "<p>prefix x1x2 suffix</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const,
          inlineSegments: [
            { kind: "text" as const, text: "prefix " },
            {
              kind: "formula" as const,
              text: "x1x2",
              formula: {
                sourceFormat: "omml" as const,
                ommlXml: `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:f><m:num><m:r><m:t>x₁</m:t></m:r></m:num><m:den><m:r><m:t>x₂</m:t></m:r></m:den></m:f></m:oMath>`,
                textFallback: "x1/x2",
                displayMode: "inline" as const,
                formulaType: "math" as const
              }
            },
            { kind: "image" as const, text: " ", assetId: "dot", width: 8, height: 8 },
            { kind: "text" as const, text: " suffix" }
          ]
        }
      ],
      assets: [{ id: "dot", kind: "image" as const, title: "dot", sourcePage: 1, absolutePath: imagePath, mimeType: "image/png" }],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "math",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "stackedReadingOrder",
            designProfile: "classroom",
            placements: [{ blockId: "mixed-block", regionId: "stack_1", frame: { x: 0.1, y: 0.2, w: 0.7, h: 0.2 } }],
            sourceSequence: ["mixed-block"],
            placementSequence: ["mixed-block"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 28, tableFontPt: 14, captionFontPt: 11 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = await zip.file("ppt/slides/slide1.xml")?.async("string");
    assert.ok(slideXml);
    assert.match(slideXml ?? "", /<m:f>/);
    const formulaShape = slideXml?.match(/<p:sp>[\s\S]*?NativeFormula_1_mixed-block_line_0_[\s\S]*?<\/p:sp>/)?.[0] ?? "";
    const formulaWidth = Number(formulaShape.match(/<a:ext cx="(\d+)" cy="\d+"\/>/)?.[1] ?? 0);
    assert.ok(formulaWidth > 420000);
  });
}

async function testUploadedChineseDocxKeepsDetectableExtension() {
  const saved = await saveUploadedFile("测试.docx", Buffer.from("docx"));
  assert.match(saved.fileId, /document\.docx$/);
  assert.doesNotMatch(saved.fileId.replace(/^\d+_/, ""), /^\.docx$/);
}

function testMathSubjectOverridesFormulaTypeHeuristic() {
  const parseResult = {
    sourceType: "docx" as const,
    fileName: "math.docx",
    title: "Math",
    pages: [{ pageNumber: 1, title: "Math", blockIds: ["equation-block"] }],
    blocks: [
      {
        id: "equation-block",
        sourcePage: 1,
        order: 1,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: false,
        rawText: "x+1=2",
        rawHtml: "<p>x+1=2</p>",
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const,
        visibility: "student" as const,
        groupHint: "general" as const,
        formula: {
          sourceFormat: "omml" as const,
          ommlXml: `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x+1=2</m:t></m:r></m:oMath>`,
          textFallback: "x+1=2",
          displayMode: "block" as const,
          formulaType: "chemistry" as const
        },
        inlineSegments: [
          {
            kind: "formula" as const,
            text: "x+1=2",
            formula: {
              sourceFormat: "omml" as const,
              ommlXml: `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x+1=2</m:t></m:r></m:oMath>`,
              textFallback: "x+1=2",
              displayMode: "inline" as const,
              formulaType: "chemistry" as const
            }
          }
        ]
      }
    ],
    assets: [],
    warnings: []
  };

  const normalized = __pipelineTestUtils.normalizeFormulaTypesForSubject(parseResult, "math");
  const block = normalized.blocks[0];
  const inlineFormula = block.inlineSegments?.find((segment) => segment.kind === "formula");
  assert.equal(block.formula?.formulaType, "math");
  assert.equal(inlineFormula?.kind === "formula" ? inlineFormula.formula.formulaType : undefined, "math");
}

async function testDocxEnumeratedSubtitlesStayStructured() {
  await withTempDir("docx-enumerated-subtitles", async (dir) => {
    const filePath = path.join(dir, "structured.docx");
    await createMinimalDocx(
      filePath,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <w:body>
          <w:p><w:r><w:t>(2) Sulfuric acid</w:t></w:r></w:p>
          <w:p><w:r><w:t>Sulfuric acid has three major properties.</w:t></w:r></w:p>
          <w:p><w:r><w:t>A. Water absorption</w:t></w:r></w:p>
          <w:p><w:r><w:t>It absorbs water from gases, liquids, and hydrated solids.</w:t></w:r></w:p>
          <w:p><w:r><w:t>B. Dehydration</w:t></w:r></w:p>
          <w:p><w:r><w:t>It removes hydrogen and oxygen from organic matter in the ratio of water.</w:t></w:r></w:p>
          <w:p>
            <w:r>
              <w:drawing>
                <wp:inline>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                      <pic:pic />
                    </a:graphicData>
                  </a:graphic>
                </wp:inline>
              </w:drawing>
            </w:r>
          </w:p>
          <w:p><w:r><w:t>Observation: sugar turns black and expands.</w:t></w:r></w:p>
          <w:sectPr/>
        </w:body>
      </w:document>`
    );

    const parseResult = await parseDocument({ filePath, fileName: "structured.docx", taskDir: dir });
    const texts = parseResult.blocks.map((block) => block.rawText);
    const mainTitle = parseResult.blocks.find((block) => block.rawText === "(2) Sulfuric acid");
    const subTitleOne = parseResult.blocks.find((block) => block.rawText === "A. Water absorption");
    const subTitleTwo = parseResult.blocks.find((block) => block.rawText === "B. Dehydration");
    const firstBody = parseResult.blocks.find((block) => block.rawText.includes("absorbs water"));
    const secondBody = parseResult.blocks.find((block) => block.rawText.includes("organic matter"));

    assert.ok(mainTitle);
    assert.ok(subTitleOne);
    assert.ok(subTitleTwo);
    assert.ok(firstBody);
    assert.ok(secondBody);
    assert.equal(mainTitle.blockKind, "title");
    assert.equal(mainTitle.semanticRole, "topicTitle");
    assert.equal(subTitleOne.blockKind, "title");
    assert.equal(subTitleOne.semanticRole, "promptTitle");
    assert.equal(subTitleTwo.blockKind, "title");
    assert.equal(subTitleTwo.semanticRole, "promptTitle");
    assert.ok(texts.indexOf("A. Water absorption") < texts.indexOf(firstBody.rawText));
    assert.ok(texts.indexOf("B. Dehydration") < texts.indexOf(secondBody.rawText));
  });
}

async function testPptExportUsesTeachingThemeFonts() {
  await withTempDir("ppt-theme-fonts", async (dir) => {
    const outputPath = path.join(dir, "theme-fonts.pptx");
    const parseResult = {
      sourceType: "html" as const,
      fileName: "theme-fonts.html",
      title: "Theme Fonts",
      pages: [{ pageNumber: 1, title: "Theme Fonts", blockIds: ["title-block", "body-block"] }],
      blocks: [
        {
          id: "title-block",
          sourcePage: 1,
          order: 1,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "教学目标",
          rawHtml: "<h1>教学目标</h1>",
          headingStrength: "strong" as const,
          headingLevel: 1,
          pageBreakPolicy: "hard" as const,
          sectionBoundary: true,
          semanticRole: "stageTitle" as const,
          topicStart: true,
          taskLevel: 1,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "objective" as const
        },
        {
          id: "body-block",
          sourcePage: 1,
          order: 2,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: true,
          rawText: "课堂笔记",
          rawHtml: "<p>课堂笔记</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "chinese",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "教学目标",
            templateId: "stackedReadingOrder",
            designProfile: "classroom",
            placements: [
              { blockId: "title-block", regionId: "stack_1", frame: { x: 0.1, y: 0.1, w: 0.8, h: 0.18 } },
              { blockId: "body-block", regionId: "stack_2", frame: { x: 0.1, y: 0.32, w: 0.8, h: 0.18 } }
            ],
            sourceSequence: ["title-block", "body-block"],
            placementSequence: ["title-block", "body-block"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["stageTitle" as const, "bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 15, captionFontPt: 12 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = await zip.file("ppt/slides/slide1.xml")?.async("string");
    assert.ok(slideXml);
    assert.match(slideXml ?? "", /Microsoft YaHei/);
    assert.doesNotMatch(slideXml ?? "", /Alibaba PuHuiTi|Source Han Serif SC|SimSun/);
  });
}

async function testChemistryExportAddsVisualThemeChrome() {
  await withTempDir("ppt-chemistry-theme-chrome", async (dir) => {
    const outputPath = path.join(dir, "theme-chrome.pptx");
    const parseResult = {
      sourceType: "html" as const,
      fileName: "chemistry-theme.html",
      title: "Chemistry Theme",
      pages: [{ pageNumber: 1, title: "Chemistry Theme", blockIds: ["title-block", "body-block"] }],
      blocks: [
        {
          id: "title-block",
          sourcePage: 1,
          order: 1,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "（一）“导”环节设计",
          rawHtml: "<h1>（一）“导”环节设计</h1>",
          headingStrength: "strong" as const,
          headingLevel: 1,
          pageBreakPolicy: "hard" as const,
          sectionBoundary: true,
          semanticRole: "stageTitle" as const,
          topicStart: true,
          taskLevel: 1,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "objective" as const
        },
        {
          id: "body-block",
          sourcePage: 1,
          order: 2,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: true,
          rawText: "2SO2 + O2 -> 2SO3",
          rawHtml: "<p>2SO2 + O2 -> 2SO3</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "chemistry",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "（一）“导”环节设计",
            templateId: "objectiveCards",
            designProfile: "classroom",
            placements: [
              { blockId: "title-block", regionId: "objective_title", frame: { x: 0.08, y: 0.1, w: 0.78, h: 0.11 } },
              { blockId: "body-block", regionId: "objective_row_1", frame: { x: 0.12, y: 0.24, w: 0.78, h: 0.12 } }
            ],
            sourceSequence: ["title-block", "body-block"],
            placementSequence: ["title-block", "body-block"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["stageTitle" as const, "bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 15, captionFontPt: 12 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = await zip.file("ppt/slides/slide1.xml")?.async("string");
    assert.ok(slideXml);
    assert.match(slideXml ?? "", /F6FBF8/);
    assert.match(slideXml ?? "", /A8D8C6/);
    assert.doesNotMatch(slideXml ?? "", /Chemistry/);
    assert.doesNotMatch(slideXml ?? "", /EAF4FB/);
    assert.doesNotMatch(slideXml ?? "", /DDECF8/);
  });
}

async function testPptExportAddsTeachingStageBadgesByCurrentSection() {
  await withTempDir("ppt-stage-badges", async (dir) => {
    const outputPath = path.join(dir, "stage-badges.pptx");
    const parseResult = {
      sourceType: "html" as const,
      fileName: "stage-badges.html",
      title: "Stage Badges",
      pages: [
        { pageNumber: 1, title: "Stage Badges", blockIds: ["guide-title"] },
        { pageNumber: 2, title: "Stage Badges", blockIds: ["guide-body"] },
        { pageNumber: 3, title: "Stage Badges", blockIds: ["think-title"] }
      ],
      blocks: [
        {
          id: "guide-title",
          sourcePage: 1,
          order: 1,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "（一）“导”环节设计",
          rawHtml: "<h1>（一）“导”环节设计</h1>",
          headingStrength: "strong" as const,
          headingLevel: 1,
          pageBreakPolicy: "hard" as const,
          sectionBoundary: true,
          semanticRole: "stageTitle" as const,
          topicStart: true,
          taskLevel: 1,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "guide" as const
        },
        {
          id: "guide-body",
          sourcePage: 2,
          order: 2,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: true,
          rawText: "提出问题并导入新课。",
          rawHtml: "<p>提出问题并导入新课。</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const
        },
        {
          id: "think-title",
          sourcePage: 3,
          order: 3,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "（二）“思”环节设计",
          rawHtml: "<h1>（二）“思”环节设计</h1>",
          headingStrength: "strong" as const,
          headingLevel: 1,
          pageBreakPolicy: "hard" as const,
          sectionBoundary: true,
          semanticRole: "stageTitle" as const,
          topicStart: true,
          taskLevel: 1,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "think" as const
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "chemistry",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-guide",
            order: 1,
            sourcePage: 1,
            title: "（一）“导”环节设计",
            templateId: "sectionCover",
            designProfile: "classroom",
            placements: [{ blockId: "guide-title", regionId: "cover_title", frame: { x: 0.12, y: 0.28, w: 0.76, h: 0.16 } }],
            sourceSequence: ["guide-title"],
            placementSequence: ["guide-title"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["stageTitle" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          },
          {
            slideId: "slide-guide-body",
            order: 2,
            sourcePage: 2,
            title: "",
            templateId: "titleThenBodyCompact",
            designProfile: "classroom",
            placements: [{ blockId: "guide-body", regionId: "stack_1", frame: { x: 0.1, y: 0.2, w: 0.8, h: 0.2 } }],
            sourceSequence: ["guide-body"],
            placementSequence: ["guide-body"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          },
          {
            slideId: "slide-think",
            order: 3,
            sourcePage: 3,
            title: "（二）“思”环节设计",
            templateId: "sectionCover",
            designProfile: "classroom",
            placements: [{ blockId: "think-title", regionId: "cover_title", frame: { x: 0.12, y: 0.28, w: 0.76, h: 0.16 } }],
            sourceSequence: ["think-title"],
            placementSequence: ["think-title"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["stageTitle" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 15, captionFontPt: 12 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slide1Xml = (await zip.file("ppt/slides/slide1.xml")?.async("string")) ?? "";
    const slide2Xml = (await zip.file("ppt/slides/slide2.xml")?.async("string")) ?? "";
    const slide3Xml = (await zip.file("ppt/slides/slide3.xml")?.async("string")) ?? "";
    assert.match(slide1Xml, /<a:t>导<\/a:t>/);
    assert.match(slide2Xml, /<a:t>导<\/a:t>/);
    assert.match(slide3Xml, /<a:t>思<\/a:t>/);
  });
}

async function testPptExportTreatsLectureEvaluationAsEvaluateStage() {
  await withTempDir("ppt-stage-badges-evaluate", async (dir) => {
    const outputPath = path.join(dir, "stage-badges-evaluate.pptx");
    const parseResult = {
      sourceType: "html" as const,
      fileName: "stage-badges-evaluate.html",
      title: "Stage Badges Evaluate",
      pages: [{ pageNumber: 1, title: "Stage Badges Evaluate", blockIds: ["present-title", "evaluate-title"] }],
      blocks: [
        {
          id: "present-title",
          sourcePage: 1,
          order: 1,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "（四）“展”环节设计",
          rawHtml: "<h1>（四）“展”环节设计</h1>",
          headingStrength: "strong" as const,
          headingLevel: 1,
          pageBreakPolicy: "hard" as const,
          sectionBoundary: true,
          semanticRole: "stageTitle" as const,
          topicStart: true,
          taskLevel: 1,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "present" as const
        },
        {
          id: "evaluate-title",
          sourcePage: 1,
          order: 2,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "评1：强氧化性【讲评】",
          rawHtml: "<h1>评1：强氧化性【讲评】</h1>",
          headingStrength: "strong" as const,
          headingLevel: 1,
          pageBreakPolicy: "hard" as const,
          sectionBoundary: true,
          semanticRole: "stageTitle" as const,
          topicStart: true,
          taskLevel: 1,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "evaluate" as const
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "chemistry",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-present",
            order: 1,
            sourcePage: 1,
            title: "（四）“展”环节设计",
            templateId: "sectionCover",
            designProfile: "classroom",
            placements: [{ blockId: "present-title", regionId: "cover_title", frame: { x: 0.12, y: 0.28, w: 0.76, h: 0.16 } }],
            sourceSequence: ["present-title"],
            placementSequence: ["present-title"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["stageTitle" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          },
          {
            slideId: "slide-evaluate",
            order: 2,
            sourcePage: 1,
            title: "评1：强氧化性【讲评】",
            templateId: "sectionCover",
            designProfile: "classroom",
            placements: [{ blockId: "evaluate-title", regionId: "cover_title", frame: { x: 0.12, y: 0.28, w: 0.76, h: 0.16 } }],
            sourceSequence: ["evaluate-title"],
            placementSequence: ["evaluate-title"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["stageTitle" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 15, captionFontPt: 12 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slide1Xml = (await zip.file("ppt/slides/slide1.xml")?.async("string")) ?? "";
    const slide2Xml = (await zip.file("ppt/slides/slide2.xml")?.async("string")) ?? "";
    assert.match(slide1Xml, /<a:t>展<\/a:t>/);
    assert.match(slide2Xml, /<a:t>评<\/a:t>/);
  });
}

async function testPptExportKeepsExplanatoryChemistrySentencePlain() {
  await withTempDir("ppt-explanatory-chemistry-plain", async (dir) => {
    const outputPath = path.join(dir, "plain-sentence.pptx");
    const rawText =
      "1.宏观辨识与微观探析:能从元素价态(S为+6价，处于最高价)分析浓硫酸的强氧化性;辨析稀硫酸与浓硫酸在微观粒子组成上的差异，从而解释其性质的不同(吸水性vs脱水性)。";
    const parseResult = {
      sourceType: "html" as const,
      fileName: "plain-sentence.html",
      title: "Plain Sentence",
      pages: [{ pageNumber: 1, title: "Plain Sentence", blockIds: ["body-block"] }],
      blocks: [
        {
          id: "body-block",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: true,
          rawText,
          rawHtml: `<p>${rawText}</p>`,
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const,
          inlineSegments: [{ kind: "text" as const, text: rawText }]
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "chemistry",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "stackedReadingOrder",
            designProfile: "classroom",
            placements: [{ blockId: "body-block", regionId: "stack_1", frame: { x: 0.08, y: 0.18, w: 0.84, h: 0.28 } }],
            sourceSequence: ["body-block"],
            placementSequence: ["body-block"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: false,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 28, tableFontPt: 14, captionFontPt: 11 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = await zip.file("ppt/slides/slide1.xml")?.async("string");
    assert.ok(slideXml);
    assert.match(slideXml ?? "", /吸水性vs脱水性/);
    assert.match(slideXml ?? "", /S为\+6价/);
    assert.doesNotMatch(slideXml ?? "", /<a:t>吸<\/a:t>.*<a:t>水<\/a:t>/s);
  });
}

async function testLongNumberedInstructionLinesParseAsBody() {
  await withTempDir("long-numbered-instructions", async (dir) => {
    const filePath = path.join(dir, "numbered.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>1.阅读课本P2,勾画出硫在元素周期表中的位置及主要化合价；硫的物理、化学性质。</p>
        <p>2.阅读课本P3,勾画出硫和二氧化硫的物理、化学性质及用途。</p>
        <p>1.硫的物理性质</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "numbered.html", taskDir: dir });
    const firstInstruction = parseResult.blocks.find((block) => block.rawText.startsWith("1.阅读课本P2"));
    const secondInstruction = parseResult.blocks.find((block) => block.rawText.startsWith("2.阅读课本P3"));
    const shortHeading = parseResult.blocks.find((block) => block.rawText === "1.硫的物理性质");

    assert.ok(firstInstruction);
    assert.ok(secondInstruction);
    assert.ok(shortHeading);
    assert.equal(firstInstruction.blockKind, "paragraph");
    assert.equal(firstInstruction.semanticRole, "bodyText");
    assert.equal(firstInstruction.canSplit, true);
    assert.equal(secondInstruction.blockKind, "paragraph");
    assert.equal(secondInstruction.semanticRole, "bodyText");
    assert.equal(secondInstruction.canSplit, true);
    assert.equal(shortHeading.blockKind, "title");
    assert.equal(shortHeading.semanticRole, "topicTitle");
  });
}

async function testMathCircledStepLinesStayBodyInsteadOfTitle() {
  await withTempDir("math-circled-step-lines", async (dir) => {
    const filePath = path.join(dir, "math-circled-step-lines.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>①建立_______________的联系，用_______________表示问题中涉及的几何元素，将平面问题转化为_______________；</p>
        <p>②通过_______________，研究几何元素之间的关系，如距离，夹角问题；</p>
        <p>③把运算结果_______________成_______________。</p>
        <p>①建立</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "math-circled-step-lines.html", taskDir: dir });
    const firstStep = parseResult.blocks.find((block) => block.rawText.startsWith("①建立_______________的联系"));
    const secondStep = parseResult.blocks.find((block) => block.rawText.startsWith("②通过_______________"));
    const thirdStep = parseResult.blocks.find((block) => block.rawText.startsWith("③把运算结果"));
    const shortCue = parseResult.blocks.find((block) => block.rawText === "①建立");

    assert.ok(firstStep);
    assert.ok(secondStep);
    assert.ok(thirdStep);
    assert.ok(shortCue);
    assert.equal(firstStep.blockKind, "paragraph");
    assert.equal(firstStep.semanticRole, "bodyText");
    assert.equal(secondStep.blockKind, "paragraph");
    assert.equal(secondStep.semanticRole, "bodyText");
    assert.equal(thirdStep.blockKind, "paragraph");
    assert.equal(thirdStep.semanticRole, "bodyText");
    assert.equal(shortCue.blockKind, "title");
    assert.equal(shortCue.semanticRole, "promptTitle");
  });
}

async function testMathCircledInstructionVerbsStayBody() {
  await withTempDir("math-circled-instruction-verbs", async (dir) => {
    const filePath = path.join(dir, "math-circled-instruction-verbs.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>①建立________________的联系，用________________表示问题中涉及的几何元素，将平面问题转化为</p>
        <p>②通过________________，研究几何元素之间的关系，如距离，夹角问题；</p>
        <p>③把运算结果______________成________________。</p>
        <p>①基底法（适用于无坐标系的一般图形）</p>
        <p>②坐标法（适用于有垂直关系的图形，如矩形、直角三角形）。</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "math-circled-instruction-verbs.html", taskDir: dir });
    const step1 = parseResult.blocks.find((block) => block.rawText.startsWith("①建立________________的联系"));
    const step2 = parseResult.blocks.find((block) => block.rawText.startsWith("②通过________________"));
    const step3 = parseResult.blocks.find((block) => block.rawText.startsWith("③把运算结果"));
    const method1 = parseResult.blocks.find((block) => block.rawText.startsWith("①基底法"));
    const method2 = parseResult.blocks.find((block) => block.rawText.startsWith("②坐标法"));

    assert.ok(step1);
    assert.ok(step2);
    assert.ok(step3);
    assert.ok(method1);
    assert.ok(method2);
    assert.equal(step1.blockKind, "paragraph");
    assert.equal(step1.semanticRole, "bodyText");
    assert.equal(step2.blockKind, "paragraph");
    assert.equal(step2.semanticRole, "bodyText");
    assert.equal(step3.blockKind, "paragraph");
    assert.equal(step3.semanticRole, "bodyText");
    assert.equal(method1.blockKind, "title");
    assert.equal(method2.blockKind, "title");
  });
}

async function testMathStageTitlesArePromotedDuringLayoutPlanning() {
  await withTempDir("math-stage-title-promotion", async (dir) => {
    const filePath = path.join(dir, "math-stage-title-promotion.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>二、“思”（12min）</p>
        <p>【课本导读】（5min）</p>
        <p>1.阅读P38-39，划出用向量方法解决平面几何问题的步骤。</p>
        <p>思环节设计</p>
        <p>2.总结用向量方法解决平面几何问题的关键。</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "math-stage-title-promotion.html", taskDir: dir });
    const request = { ...mockRequest(), subject: "math" as const };
    const { plan } = await buildLayoutPlan({ parseResult, request, logger: new TaskLogger() });

    assert.ok(plan.slides.some((slide) => slide.semanticRoles.includes("stageTitle")));
    assert.ok(plan.slides.some((slide) => /二、“思”/.test(slide.title) || slide.placements.some((placement) => {
      const block = parseResult.blocks.find((item) => item.id === placement.blockId);
      return Boolean(block && /二、“思”/.test(block.rawText));
    })));
  });
}

async function testMathNumberedTaskTitleDoesNotPromoteToStageTitle() {
  await withTempDir("math-numbered-task-not-stage", async (dir) => {
    const filePath = path.join(dir, "math-numbered-task-not-stage.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>������˼����12min��</p>
        <p>5.���ɿα�P39��ϰT1</p>
        <p>˵��������Ľ���˼·��</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "math-numbered-task-not-stage.html", taskDir: dir });
    const request = { ...mockRequest(), subject: "math" as const };
    const { plan } = await buildLayoutPlan({ parseResult, request, logger: new TaskLogger() });

    const taskBlock = parseResult.blocks.find((block) => block.rawText.includes("P39"));
    assert.ok(taskBlock);
    const taskSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === taskBlock.id));
    assert.ok(taskSlide);
    assert.notEqual(taskSlide.templateId, "sectionCover");
    assert.ok(!taskSlide.semanticRoles.includes("stageTitle"));
  });
}

async function testMathStageTitleDoesNotForceCoverFromAiSectionTemplate() {
  await withTempDir("math-stage-not-cover-from-ai-template", async (dir) => {
    const filePath = path.join(dir, "math-stage-not-cover-from-ai-template.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>������˼����12min��</p>
        <p>���α���������5min��</p>
        <p>�Ķ��α��������ؼ����衣</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "math-stage-not-cover-from-ai-template.html", taskDir: dir });
    const request = { ...mockRequest(), subject: "math" as const };
    const { plan } = await buildLayoutPlan({ parseResult, request, logger: new TaskLogger() });

    const stageSlide = plan.slides.find((slide) => /������˼��/.test(slide.title));
    assert.ok(stageSlide);
    assert.notEqual(stageSlide.templateId, "sectionCover");
  });
}

async function testDocxWordNumberingStageHeadingIsRecovered() {
  await withTempDir("docx-word-numbering-stage", async (dir) => {
    const filePath = path.join(dir, "numbered-stage.docx");
    const zip = new JSZip();
    zip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
        <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
      </Types>`
    );
    zip.folder("_rels")?.file(
      ".rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>`
    );
    zip.folder("word")?.file(
      "document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p>
            <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr>
            <w:r><w:t>Discussion stage design</w:t></w:r>
          </w:p>
          <w:p><w:r><w:t>Discussion text follows.</w:t></w:r></w:p>
          <w:p>
            <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr>
            <w:r><w:t>Presentation and evaluation notes</w:t></w:r>
          </w:p>
          <w:p><w:r><w:t>Record key presentation points.</w:t></w:r></w:p>
          <w:sectPr/>
        </w:body>
      </w:document>`
    );
    zip.folder("word")?.file(
      "numbering.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:abstractNum w:abstractNumId="0">
          <w:lvl w:ilvl="0">
            <w:start w:val="3"/>
            <w:numFmt w:val="decimal"/>
            <w:lvlText w:val="%1."/>
          </w:lvl>
        </w:abstractNum>
        <w:num w:numId="9">
          <w:abstractNumId w:val="0"/>
        </w:num>
      </w:numbering>`
    );
    zip.folder("word")?.folder("_rels")?.file(
      "document.xml.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`
    );

    await writeFile(filePath, await zip.generateAsync({ type: "nodebuffer" }));

    const parseResult = await parseDocument({ filePath, fileName: "numbered-stage.docx", taskDir: dir });
    const discussStage = parseResult.blocks.find((block) => block.rawText.includes("Discussion stage design"));
    const notesStage = parseResult.blocks.find((block) => block.rawText.includes("Presentation and evaluation notes"));

    assert.ok(discussStage);
    assert.ok(notesStage);
    assert.ok(discussStage.rawText.startsWith("3."));
    assert.ok(notesStage.rawText.startsWith("4."));
    assert.ok(parseResult.blocks.indexOf(discussStage) < parseResult.blocks.indexOf(notesStage));
  });
}

async function testTeacherNotesDoNotRequireBodyPlacement() {
  await withTempDir("teacher-notes", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <h1>Learning Objectives</h1>
        <p>Students master the sulfate ion test.</p>
        <p>Teacher note: Use evidence reasoning to support concept formation.</p>
        <h1>Think Stage</h1>
        <p>Students independently record experimental observations.</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan, fidelityReport } = await buildLayoutPlan({
      parseResult,
      request: mockRequest(),
      logger: new TaskLogger()
    });

    const teacherNote = parseResult.blocks.find((block) => block.visibility === "teacherNote");
    assert.ok(teacherNote);
    assert.equal(fidelityReport.missingBlockIds.length, 0);
    assert.ok(!fidelityReport.placedBlockIds.includes(teacherNote.id));
    assert.ok(plan.slides.some((slide) => slide.teacherNoteIds.includes(teacherNote.id)));
  });
}

async function testTeacherPromptsStayOutOfBody() {
  await withTempDir("teacher-prompts-out-of-body", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <h1>浜屻€?璇剧▼鏍囧噯</h1>
        <p>璁よ瘑鍖栧鍙嶅簲涓庣數鑳戒箣闂寸殑鍏崇郴銆?/p>
        <p>澶囪鎻愮ず锛氳繖閲屾槸缁欐暀甯堢湅鐨勶紝涓嶅簲鍑虹幇鍦ㄥ鐢?PPT 姝ｆ枃銆?/p>
        <p>璁捐鎰忓浘锛氬府鍔╁鐢熷缓绔嬭兘閲忚浆鍖栬蹇点€?/p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const teacherBlocks = parseResult.blocks.filter((block) => block.rawText.includes("澶囪鎻愮ず") || block.rawText.includes("璁捐鎰忓浘"));
    assert.equal(teacherBlocks.length, 2);
    assert.ok(teacherBlocks.every((block) => block.visibility === "teacherNote"));

    const { plan, fidelityReport } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const placedIds = plan.slides.flatMap((slide) => slide.placements.map((placement) => placement.blockId));
    assert.ok(teacherBlocks.every((block) => !placedIds.includes(block.id)));
    assert.ok(teacherBlocks.every((block) => fidelityReport.teacherNoteBlockIds.includes(block.id)));
  });
}

async function testTextOverflowSplit() {
  await withTempDir("text-overflow", async (dir) => {
    const textPath = path.join(dir, "lesson.txt");
    await writeFile(
      textPath,
      ["Sulfur conversion", "First section ".repeat(120), "Second section ".repeat(120), "Third section ".repeat(120), "Fourth section ".repeat(120)].join("\n\n"),
      "utf8"
    );

    const parseResult = await parseDocument({ filePath: textPath, fileName: "lesson.txt", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    assert.ok(plan.slides.length > 1);
    assert.ok(plan.mergeStats.splitDueToTrueOverflow + plan.mergeStats.splitDueToVisualMinSize + plan.mergeStats.splitDueToFontFloor > 0);
  });
}

async function testInlineImageExtraction() {
  await withTempDir("inline-image", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    const tinyPng = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9sY9n0cAAAAASUVORK5CYII=";
    await writeFile(
      filePath,
      `<html><body><h1>Reaction Map</h1><p>Review the conversion path below.</p><p><img src="${tinyPng}" alt="conversion chart" /></p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    assert.ok(parseResult.assets.length > 0);
    assert.ok(parseResult.blocks.some((block) => block.blockKind === "image"));
  });
}

async function testReadingOrderPreservedForTextThenImage() {
  await withTempDir("reading-order", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    const tinyPng = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9sY9n0cAAAAASUVORK5CYII=";
    await writeFile(
      filePath,
      `<html><body><h1>Knowledge List</h1><p>Text must stay above the chart.</p><p><img src="${tinyPng}" alt="chart image" /></p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan, fidelityReport } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const slide = plan.slides.find((item) => item.placementSequence.length >= 2);
    assert.ok(slide);
    assert.deepEqual(slide.placementSequence, slide.sourceSequence);
    assert.equal(fidelityReport.readingOrderPreserved, true);
    assert.equal(slide.bodyFontPt, 18);
  });
}

async function testCompactMergePrefersKeepingVisualWithText() {
  await withTempDir("compact-merge", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    const tinyPng = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9sY9n0cAAAAASUVORK5CYII=";
    await writeFile(
      filePath,
      `<html><body><h1>Different Sulfur Valence Conversion</h1><p>This explanatory paragraph should stay with the visual if there is enough room.</p><p>This follow-up prompt is short.</p><p><img src="${tinyPng}" alt="conversion chart" /></p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan, fidelityReport } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    assert.equal(plan.typography.bodyFontPt, 18);
    assert.ok(plan.mergeStats.attempted >= 1);
    assert.ok(plan.slides.some((slide) => slide.mergeSucceeded));
    assert.ok(plan.slides.some((slide) => ["twoColumnVisualFocus", "practiceBoard", "titleThenVisualCompact"].includes(slide.templateId)));
    assert.equal(fidelityReport.fontConsistencyPreserved, true);
  });
}

async function testEnglishExerciseLinesStayBodyInsteadOfTitle() {
  await withTempDir("english-exercise-body-lines", async (dir) => {
    const filePath = path.join(dir, "english-exercise.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>①The company was ________ in 1998 by a group of young engineers.</p>
        <p>②【翻译】The founder of the museum is a well-known art collector.</p>
        <p>organiser (n.组织者，安排者)</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-exercise.html", taskDir: dir });
    const exerciseLine = parseResult.blocks.find((block) => block.rawText.includes("The company was"));
    const translationLine = parseResult.blocks.find((block) => block.rawText.includes("The founder of the museum"));

    assert.ok(exerciseLine);
    assert.ok(translationLine);
    assert.equal(exerciseLine.blockKind, "paragraph");
    assert.equal(exerciseLine.semanticRole, "bodyText");
    assert.equal(translationLine.blockKind, "paragraph");
    assert.equal(translationLine.semanticRole, "bodyText");

    const outline = buildDocumentOutlineProfile(parseResult);
    const exerciseOutline = outline.items.find((item) => item.blockId === exerciseLine.id);
    const translationOutline = outline.items.find((item) => item.blockId === translationLine.id);

    assert.ok(exerciseOutline);
    assert.ok(translationOutline);
    assert.equal(exerciseOutline.isHeading, false);
    assert.equal(exerciseOutline.role, "example");
    assert.equal(translationOutline.isHeading, false);
    assert.equal(translationOutline.role, "body");
  });
}

async function testAiPlannedAdjacentTextAndImageAreMergedByLayout() {
  await withTempDir("adjacent-ai-merge", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    const tinyPng = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9sY9n0cAAAAASUVORK5CYII=";
    await writeFile(
      filePath,
      `<html><body><h1>Experiment Analysis</h1><p>This prompt should stay with the following image when there is room.</p><p><img src="${tinyPng}" alt="experiment chart" /></p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const titleBlock = parseResult.blocks.find((block) => block.blockKind === "title");
    const textBlock = parseResult.blocks.find((block) => block.blockKind === "paragraph");
    const imageBlock = parseResult.blocks.find((block) => block.blockKind === "image");

    assert.ok(titleBlock);
    assert.ok(textBlock);
    assert.ok(imageBlock);

    parseResult.pages = [
      { pageNumber: 1, title: "Experiment Analysis", blockIds: [titleBlock.id, textBlock.id] },
      { pageNumber: 2, title: "experiment chart", blockIds: [imageBlock.id] }
    ];

    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    assert.equal(plan.slides.length, 1);
    assert.ok(plan.slides[0].placements.some((placement) => placement.blockId === imageBlock.id));
    assert.ok(plan.slides[0].placements.some((placement) => placement.blockId === textBlock.id));
  });
}

function testAiBoundariesArePreservedWhenAiPlanIsAccepted() {
  const plannedSlides = [
    {
      slideId: "",
      titleBlockId: "title-1",
      blockIds: ["title-1", "text-1"],
      teacherNoteIds: [],
      templateId: undefined,
      reason: "ai slide 1"
    },
    {
      slideId: "",
      titleBlockId: "title-2",
      blockIds: ["title-2", "text-2"],
      teacherNoteIds: [],
      templateId: undefined,
      reason: "ai slide 2"
    }
  ];
  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides,
    parseResult: {
      sourceType: "html",
      fileName: "demo.html",
      title: "demo",
      pages: [{ pageNumber: 1, title: "demo", blockIds: ["title-1", "text-1", "title-2", "text-2"] }],
      blocks: [
        {
          id: "title-1",
          sourcePage: 1,
          order: 1,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "绗竴椤垫爣棰?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "strong",
          headingLevel: 1,
          pageBreakPolicy: "hard",
          sectionBoundary: true,
          semanticRole: "stageTitle",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "text-1",
          sourcePage: 1,
          order: 2,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "绗竴椤靛唴瀹?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "title-2",
          sourcePage: 1,
          order: 3,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "绗簩椤垫爣棰?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "strong",
          headingLevel: 2,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "topicTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "text-2",
          sourcePage: 1,
          order: 4,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "绗簩椤靛唴瀹?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        }
      ],
      assets: [],
      warnings: []
    },
    typography: {
      bodyFontPt: 18,
      titleFontPt: 30,
      tableFontPt: 16,
      captionFontPt: 12
    },
    designProfile: "classroom",
    preserveAiBoundaries: true
  });
  assert.equal(finalized.length, 2);
  assert.deepEqual(finalized.map((slide) => slide.blockIds), [
    ["title-1", "text-1"],
    ["title-2", "text-2"]
  ]);
}

function testAiAcceptedPlanDoesNotMergeTitleOnlySlideAway() {
  const plannedSlides = [
    {
      slideId: "",
      titleBlockId: "title-1",
      blockIds: ["title-1"],
      teacherNoteIds: [],
      templateId: undefined,
      reason: "ai chose a standalone cover"
    },
    {
      slideId: "",
      titleBlockId: "title-2",
      blockIds: ["title-2", "text-2"],
      teacherNoteIds: [],
      templateId: undefined,
      reason: "ai chose the following content slide"
    }
  ];

  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides,
    parseResult: {
      sourceType: "html",
      fileName: "demo.html",
      title: "demo",
      pages: [{ pageNumber: 1, title: "demo", blockIds: ["title-1", "title-2", "text-2"] }],
      blocks: [
        {
          id: "title-1",
          sourcePage: 1,
          order: 1,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "灏侀潰鏍囬",
          visibility: "student",
          groupHint: "general",
          headingStrength: "strong",
          headingLevel: 1,
          pageBreakPolicy: "hard",
          sectionBoundary: true,
          semanticRole: "stageTitle",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "title-2",
          sourcePage: 1,
          order: 2,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "姝ｆ枃鏍囬",
          visibility: "student",
          groupHint: "general",
          headingStrength: "strong",
          headingLevel: 2,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "topicTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "text-2",
          sourcePage: 1,
          order: 3,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "姝ｆ枃鍐呭",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        }
      ],
      assets: [],
      warnings: []
    },
    typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 },
    designProfile: "classroom",
    preserveAiBoundaries: true
  });

  assert.equal(finalized.length, 2);
  assert.deepEqual(finalized[0].blockIds, ["title-1"]);
  assert.deepEqual(finalized[1].blockIds, ["title-2", "text-2"]);
}

function testMathBracketedFrontMatterTitlesStayInSlides() {
  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides: [
      {
        slideId: "",
        titleBlockId: "lesson-title",
        blockIds: [
          "lesson-title",
          "standard-title",
          "standard-body",
          "goal-title",
          "goal-body",
          "difficulty-title",
          "difficulty-body"
        ],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai kept math cover and front matter together"
      },
      {
        slideId: "",
        titleBlockId: "guide-stage",
        blockIds: ["guide-stage", "guide-body"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai kept guide stage together"
      }
    ],
    parseResult: {
      sourceType: "html",
      fileName: "math.html",
      title: "math",
      pages: [
        {
          pageNumber: 1,
          title: "math",
          blockIds: [
            "lesson-title",
            "standard-title",
            "standard-body",
            "goal-title",
            "goal-body",
            "difficulty-title",
            "difficulty-body"
          ]
        },
        {
          pageNumber: 2,
          title: "guide",
          blockIds: ["guide-stage", "guide-body"]
        }
      ],
      blocks: [
        {
          id: "lesson-title",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "平面几何中的向量方法",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "standard-title",
          sourcePage: 1,
          order: 2,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "【课程标准】",
          visibility: "student",
          groupHint: "objective",
          headingStrength: "soft",
          headingLevel: 2,
          pageBreakPolicy: "soft",
          sectionBoundary: false,
          semanticRole: "moduleTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none",
          parentSectionId: "standard-title",
          sectionTitle: "【课程标准】",
          clusterId: "standard-title"
        },
        {
          id: "standard-body",
          sourcePage: 1,
          order: 3,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "理解向量方法在平面几何中的应用背景。",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          parentHeadingId: "standard-title",
          parentSectionId: "standard-title",
          sectionTitle: "【课程标准】",
          clusterId: "standard-title"
        },
        {
          id: "goal-title",
          sourcePage: 1,
          order: 4,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "【学习目标】",
          visibility: "student",
          groupHint: "objective",
          headingStrength: "soft",
          headingLevel: 2,
          pageBreakPolicy: "soft",
          sectionBoundary: false,
          semanticRole: "moduleTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none",
          parentSectionId: "standard-title",
          sectionTitle: "【课程标准】",
          clusterId: "goal-title"
        },
        {
          id: "goal-body",
          sourcePage: 1,
          order: 5,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "掌握向量法证明平行与垂直关系。",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          parentHeadingId: "goal-title",
          parentSectionId: "standard-title",
          sectionTitle: "【课程标准】",
          clusterId: "goal-title"
        },
        {
          id: "difficulty-title",
          sourcePage: 1,
          order: 6,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "【重点难点】",
          visibility: "student",
          groupHint: "general",
          headingStrength: "soft",
          headingLevel: 2,
          pageBreakPolicy: "soft",
          sectionBoundary: false,
          semanticRole: "moduleTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none",
          parentSectionId: "standard-title",
          sectionTitle: "【课程标准】",
          clusterId: "difficulty-title"
        },
        {
          id: "difficulty-body",
          sourcePage: 1,
          order: 7,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "能将几何关系转化为向量运算关系。",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          parentHeadingId: "difficulty-title",
          parentSectionId: "standard-title",
          sectionTitle: "【课程标准】",
          clusterId: "difficulty-title"
        },
        {
          id: "guide-stage",
          sourcePage: 2,
          order: 8,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "一、“导”（3min）",
          visibility: "student",
          groupHint: "guide",
          headingStrength: "strong",
          headingLevel: 1,
          pageBreakPolicy: "hard",
          sectionBoundary: true,
          semanticRole: "stageTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "guide-body",
          sourcePage: 2,
          order: 9,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "导入平面向量解决几何问题的基本思路。",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          parentHeadingId: "guide-stage",
          parentSectionId: "guide-stage",
          sectionTitle: "一、“导”（3min）",
          clusterId: "guide-stage"
        }
      ],
      assets: [],
      warnings: []
    },
    typography: { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 },
    designProfile: "classroom",
    preserveAiBoundaries: true,
    profile: "math"
  });

  assert.deepEqual(
    finalized.slice(0, 4).map((slide) => slide.blockIds),
    [
      ["lesson-title"],
      ["standard-title", "standard-body"],
      ["goal-title", "goal-body"],
      ["difficulty-title", "difficulty-body"]
    ]
  );
  assert.ok(finalized.some((slide) => slide.blockIds.includes("guide-stage")));
}

function testChemistryAcceptedTitleShellMergesWithFollowingContent() {
  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides: [
      {
        slideId: "",
        titleBlockId: "knowledge-title",
        blockIds: ["knowledge-title", "topic-title"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai made a chemistry title-only slide"
      },
      {
        slideId: "",
        titleBlockId: "formula-title",
        blockIds: ["formula-title", "formula-1", "body-1"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai put the body on the next slide"
      }
    ],
    parseResult: {
      sourceType: "html",
      fileName: "chemistry.html",
      title: "chemistry",
      pages: [{ pageNumber: 1, title: "chemistry", blockIds: ["knowledge-title", "topic-title", "formula-title", "formula-1", "body-1"] }],
      blocks: [
        {
          id: "knowledge-title",
          sourcePage: 1,
          order: 1,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "Knowledge List",
          visibility: "student",
          groupHint: "summary",
          headingStrength: "strong",
          headingLevel: 2,
          pageBreakPolicy: "soft",
          sectionBoundary: false,
          semanticRole: "summaryTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none",
          titleKind: "structural"
        },
        {
          id: "topic-title",
          sourcePage: 1,
          order: 2,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "Properties of sulfuric acid",
          visibility: "student",
          groupHint: "summary",
          headingStrength: "soft",
          headingLevel: 2,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "topicTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none",
          titleKind: "structural"
        },
        {
          id: "formula-title",
          sourcePage: 1,
          order: 3,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "Reaction with carbon",
          visibility: "student",
          groupHint: "summary",
          headingStrength: "soft",
          headingLevel: 3,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "promptTitle",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          titleKind: "cue"
        },
        {
          id: "formula-1",
          sourcePage: 1,
          order: 4,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "C + 2H2SO4 = CO2 + 2SO2 + 2H2O",
          visibility: "student",
          groupHint: "summary",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          formula: {
            sourceFormat: "omml" as const,
            ommlXml:
              "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>C + 2H2SO4 = CO2 + 2SO2 + 2H2O</m:t></m:r></m:oMath>",
            textFallback: "C + 2H2SO4 = CO2 + 2SO2 + 2H2O",
            displayMode: "block" as const,
            formulaType: "chemistry" as const
          }
        },
        {
          id: "body-1",
          sourcePage: 1,
          order: 5,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "Concentrated sulfuric acid shows strong oxidizing properties in this reaction.",
          visibility: "student",
          groupHint: "summary",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        }
      ],
      assets: [],
      warnings: []
    },
    typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 },
    designProfile: "classroom",
    preserveAiBoundaries: true,
    profile: "chemistry"
  });

  assert.equal(finalized.length, 1);
  assert.deepEqual(finalized[0].blockIds, ["knowledge-title", "topic-title", "formula-title", "formula-1", "body-1"]);
}

function testChemistryAcceptedStageShellMergesWithFollowingTaskContent() {
  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides: [
      {
        slideId: "",
        titleBlockId: "think-stage",
        blockIds: ["think-stage", "think-cue"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai made the think stage a shell slide"
      },
      {
        slideId: "",
        titleBlockId: "task-title",
        blockIds: ["task-title", "task-body-1", "task-body-2"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai moved the task content to the next slide"
      }
    ],
    parseResult: {
      sourceType: "html",
      fileName: "chemistry.html",
      title: "chemistry",
      pages: [{ pageNumber: 1, title: "chemistry", blockIds: ["think-stage", "think-cue", "task-title", "task-body-1", "task-body-2"] }],
      blocks: [
        {
          id: "think-stage",
          sourcePage: 1,
          order: 1,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "（二）“思”环节设计",
          visibility: "student",
          groupHint: "think",
          headingStrength: "strong",
          headingLevel: 1,
          pageBreakPolicy: "hard",
          sectionBoundary: true,
          semanticRole: "stageTitle",
          topicStart: false,
          taskLevel: 1,
          visualWeight: "none",
          titleKind: "structural"
        },
        {
          id: "think-cue",
          sourcePage: 1,
          order: 2,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "任务：",
          visibility: "student",
          groupHint: "think",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          parentHeadingId: "think-stage"
        },
        {
          id: "task-title",
          sourcePage: 1,
          order: 3,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "阅读课本，勾画硫酸的性质",
          visibility: "student",
          groupHint: "think",
          headingStrength: "soft",
          headingLevel: 2,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "topicTitle",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          titleKind: "structural",
          parentHeadingId: "think-stage"
        },
        {
          id: "task-body-1",
          sourcePage: 1,
          order: 4,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "1.阅读课本P4，勾画出硫酸的用途、制备原料以及工业制硫酸的过程。",
          visibility: "student",
          groupHint: "think",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          parentHeadingId: "think-stage"
        },
        {
          id: "task-body-2",
          sourcePage: 1,
          order: 5,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "2.阅读课本P5，勾画出硫酸的物理、化学性质。",
          visibility: "student",
          groupHint: "think",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          parentHeadingId: "think-stage"
        }
      ],
      assets: [],
      warnings: []
    },
    typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 },
    designProfile: "classroom",
    preserveAiBoundaries: true,
    profile: "chemistry"
  });

  assert.equal(finalized.length, 1);
  assert.deepEqual(finalized[0].blockIds, ["think-stage", "think-cue", "task-title", "task-body-1", "task-body-2"]);
}

function chemistryStageTitleBlock(id: string, order: number, rawText: string, groupHint: "think" | "evaluate" | "check") {
  return {
    id,
    sourcePage: 1,
    order,
    blockKind: "title" as const,
    editableLevel: "text" as const,
    canSplit: false,
    rawText,
    visibility: "student" as const,
    groupHint,
    headingStrength: "strong" as const,
    headingLevel: 2,
    pageBreakPolicy: "soft" as const,
    sectionBoundary: false,
    semanticRole: "stageTitle" as const,
    topicStart: false,
    taskLevel: 1,
    visualWeight: "none" as const,
    titleKind: "structural" as const
  };
}

function biologyTextBlock(params: {
  id: string;
  order: number;
  rawText: string;
  blockKind?: "title" | "paragraph";
  semanticRole?: "stageTitle" | "topicTitle" | "taskTitle" | "promptTitle" | "bodyText";
  groupHint?: "think" | "discuss" | "present" | "evaluate" | "check" | "general";
  headingLevel?: number;
  parentHeadingId?: string;
}) {
  const blockKind = params.blockKind ?? "paragraph";
  return {
    id: params.id,
    sourcePage: 1,
    order: params.order,
    blockKind,
    editableLevel: "text" as const,
    canSplit: blockKind !== "title",
    rawText: params.rawText,
    visibility: "student" as const,
    groupHint: params.groupHint ?? "general",
    headingStrength: blockKind === "title" ? ("strong" as const) : ("none" as const),
    headingLevel: params.headingLevel ?? (blockKind === "title" ? 1 : 0),
    pageBreakPolicy: params.semanticRole === "stageTitle" ? ("hard" as const) : ("auto" as const),
    sectionBoundary: params.semanticRole === "stageTitle",
    semanticRole: params.semanticRole ?? "bodyText",
    topicStart: params.semanticRole === "stageTitle",
    taskLevel: params.semanticRole === "stageTitle" ? 1 : 0,
    visualWeight: "none" as const,
    ...(blockKind === "title" ? { titleKind: "structural" as const } : {}),
    ...(params.parentHeadingId ? { parentHeadingId: params.parentHeadingId } : {})
  };
}

function testChemistryStageShellMergesRepeatedlyUntilContent() {
  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides: [
      {
        slideId: "",
        titleBlockId: "think-stage",
        blockIds: ["think-stage"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai left think alone"
      },
      {
        slideId: "",
        titleBlockId: "evaluate-stage",
        blockIds: ["evaluate-stage"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai left evaluate alone"
      },
      {
        slideId: "",
        titleBlockId: "check-stage",
        blockIds: ["check-stage"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai left check alone"
      },
      {
        slideId: "",
        titleBlockId: "check-task",
        blockIds: ["check-task", "check-body"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai finally put content next"
      }
    ],
    parseResult: {
      sourceType: "html",
      fileName: "chemistry.html",
      title: "chemistry",
      pages: [
        {
          pageNumber: 1,
          title: "chemistry",
          blockIds: ["think-stage", "evaluate-stage", "check-stage", "check-task", "check-body"]
        }
      ],
      blocks: [
        chemistryStageTitleBlock("think-stage", 1, "（二）“思”环节设计", "think"),
        chemistryStageTitleBlock("evaluate-stage", 2, "（五）“评”环节设计", "evaluate"),
        chemistryStageTitleBlock("check-stage", 3, "（六）“检”环节设计", "check"),
        {
          id: "check-task",
          sourcePage: 1,
          order: 4,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "完成硫酸性质检测题",
          visibility: "student" as const,
          groupHint: "check" as const,
          headingStrength: "soft" as const,
          headingLevel: 3,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "topicTitle" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          titleKind: "structural" as const,
          parentHeadingId: "check-stage"
        },
        {
          id: "check-body",
          sourcePage: 1,
          order: 5,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: true,
          rawText: "写出硫酸与铜、碳反应的化学方程式，并说明浓硫酸体现出的性质。",
          visibility: "student" as const,
          groupHint: "check" as const,
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          parentHeadingId: "check-stage"
        }
      ],
      assets: [],
      warnings: []
    },
    typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 },
    designProfile: "classroom",
    preserveAiBoundaries: true,
    profile: "chemistry"
  });

  assert.equal(finalized.length, 2);
  assert.deepEqual(finalized[0].blockIds, ["think-stage"]);
  assert.deepEqual(finalized[1].blockIds, ["evaluate-stage", "check-stage", "check-task", "check-body"]);
}

function testBiologyStageTitleOnlyAbsorbsSameStageCue() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "biology.html",
    title: "biology",
    pages: [{ pageNumber: 1, title: "biology", blockIds: ["think-stage", "think-cue", "read-task"] }],
    blocks: [
      biologyTextBlock({
        id: "think-stage",
        order: 1,
        rawText: "（二）“思”环节设计（10分钟）",
        blockKind: "title",
        semanticRole: "stageTitle",
        groupHint: "think"
      }),
      biologyTextBlock({
        id: "think-cue",
        order: 2,
        rawText: "思：",
        blockKind: "title",
        semanticRole: "stageTitle",
        groupHint: "think",
        headingLevel: 2,
        parentHeadingId: "think-stage"
      }),
      biologyTextBlock({
        id: "read-task",
        order: 3,
        rawText: "阅读教材，完成动物细胞培养过程和条件的梳理。",
        groupHint: "think",
        parentHeadingId: "think-stage"
      })
    ],
    assets: [],
    warnings: []
  };
  const slides = [makeLayoutSlide(1, ["think-stage"], parseResult), makeLayoutSlide(2, ["think-cue", "read-task"], parseResult)];

  const repaired = __planTestUtils.repairBiologyStageTitleOnlyLayoutSlides(slides as any, parseResult as any);

  assert.deepEqual(repaired[0].placementSequence, ["think-stage", "think-cue", "read-task"]);
}

function testBiologyClosingThinkPromptDoesNotAbsorbNextStageTitle() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "biology.html",
    title: "biology",
    pages: [{ pageNumber: 1, title: "biology", blockIds: ["think-close", "discuss-stage", "discuss-task"] }],
    blocks: [
      biologyTextBlock({
        id: "think-close",
        order: 1,
        rawText: "【思】最后2分钟ppt展示答案，老师根据课堂巡视结果，酌情看对答案进行点评。",
        blockKind: "title",
        semanticRole: "stageTitle",
        groupHint: "think",
        headingLevel: 2,
        parentHeadingId: "think-stage"
      }),
      biologyTextBlock({
        id: "discuss-stage",
        order: 2,
        rawText: "（三）“议”环节设计（7分钟）",
        blockKind: "title",
        semanticRole: "stageTitle",
        groupHint: "discuss"
      }),
      biologyTextBlock({
        id: "discuss-task",
        order: 3,
        rawText: "小组讨论植物组织培养和动物细胞培养的相同点与不同点。",
        groupHint: "discuss",
        parentHeadingId: "discuss-stage"
      })
    ],
    assets: [],
    warnings: []
  };
  const slides = [makeLayoutSlide(1, ["think-close"], parseResult), makeLayoutSlide(2, ["discuss-stage", "discuss-task"], parseResult)];

  const repaired = __planTestUtils.repairBiologyTeachingStageContinuationLayoutSlides(slides as any, parseResult as any);

  assert.deepEqual(repaired[0].placementSequence, ["think-close"]);
  assert.deepEqual(repaired[1].placementSequence, ["discuss-stage", "discuss-task"]);
}

function testBiologyDiscussStageTitleStartsOwnSlide() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "biology.html",
    title: "biology",
    pages: [{ pageNumber: 1, title: "biology", blockIds: ["think-close", "discuss-stage", "discuss-task"] }],
    blocks: [
      biologyTextBlock({
        id: "think-close",
        order: 1,
        rawText: "【思】最后2分钟讨论并展示答案。",
        groupHint: "think"
      }),
      biologyTextBlock({
        id: "discuss-stage",
        order: 2,
        rawText: "（三）“议”环节设计（7分钟）",
        blockKind: "title",
        semanticRole: "stageTitle",
        groupHint: "discuss"
      }),
      biologyTextBlock({
        id: "discuss-task",
        order: 3,
        rawText: "小组讨论植物组织培养和动物细胞培养的相同点与不同点。",
        groupHint: "discuss",
        parentHeadingId: "discuss-stage"
      })
    ],
    assets: [],
    warnings: []
  };
  const slides = [makeLayoutSlide(1, ["think-close"], parseResult), makeLayoutSlide(2, ["discuss-stage", "discuss-task"], parseResult)];
  const repaired = __planTestUtils.repairBiologyTeachingStageContinuationLayoutSlides(slides as any, parseResult as any);

  assert.deepEqual(repaired[0].placementSequence, ["think-close"]);
  assert.deepEqual(repaired[1].placementSequence, ["discuss-stage", "discuss-task"]);
}

function testBiologyBodyParagraphDiscussWordsDoNotCreateBoundary() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "biology.html",
    title: "biology",
    pages: [{ pageNumber: 1, title: "biology", blockIds: ["think-stage", "body-1", "body-2"] }],
    blocks: [
      biologyTextBlock({
        id: "think-stage",
        order: 1,
        rawText: "（二）“思”环节设计（10分钟）",
        blockKind: "title",
        semanticRole: "stageTitle",
        groupHint: "think"
      }),
      biologyTextBlock({
        id: "body-1",
        order: 2,
        rawText: "讨论动物细胞培养条件，并记录关键结论。",
        groupHint: "think",
        parentHeadingId: "think-stage"
      }),
      biologyTextBlock({
        id: "body-2",
        order: 3,
        rawText: "根据以上建议完善答案。",
        groupHint: "think",
        parentHeadingId: "think-stage"
      })
    ],
    assets: [],
    warnings: []
  };
  const slides = [makeLayoutSlide(1, ["think-stage"], parseResult), makeLayoutSlide(2, ["body-1", "body-2"], parseResult)];
  const repaired = __planTestUtils.repairBiologyTeachingStageContinuationLayoutSlides(slides as any, parseResult as any);

  assert.equal(repaired.length, 1);
  assert.deepEqual(repaired[0].placementSequence, ["think-stage", "body-1", "body-2"]);
}

function testBiologyTrueStageTitlesAreHardBoundaries() {
  for (const [stageId, rawText, groupHint] of [
    ["discuss-stage", "（三）“议”环节设计（7分钟）", "discuss"],
    ["present-stage", "（四）“展”环节设计（7分钟）", "present"],
    ["evaluate-stage", "（五）“评”环节设计（10分钟）", "evaluate"],
    ["check-stage", "（六）“检”环节设计（5分钟）", "check"]
  ] as const) {
    const parseResult = {
      sourceType: "html" as const,
      fileName: "biology.html",
      title: "biology",
      pages: [{ pageNumber: 1, title: "biology", blockIds: ["previous-body", stageId, "stage-task"] }],
      blocks: [
        biologyTextBlock({
          id: "previous-body",
          order: 1,
          rawText: "上一环节收尾提示。",
          groupHint: "think",
          parentHeadingId: "think-stage"
        }),
        biologyTextBlock({
          id: stageId,
          order: 2,
          rawText,
          blockKind: "title",
          semanticRole: "stageTitle",
          groupHint
        }),
        biologyTextBlock({
          id: "stage-task",
          order: 3,
          rawText: "本环节任务说明。",
          groupHint,
          parentHeadingId: stageId
        })
      ],
      assets: [],
      warnings: []
    };
    const slides = [makeLayoutSlide(1, ["previous-body"], parseResult), makeLayoutSlide(2, [stageId, "stage-task"], parseResult)];
    const repaired = __planTestUtils.compactChemistryLikeShortLayoutSlides(slides as any, parseResult as any, { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 }, "classroom", "biology");

    assert.deepEqual(repaired[0].placementSequence, ["previous-body"]);
    assert.deepEqual(repaired[1].placementSequence, [stageId, "stage-task"]);
  }
}

function testBiologyDiscussStageIsNotMergedByChemistryLikeCompaction() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "biology.html",
    title: "biology",
    pages: [{ pageNumber: 1, title: "biology", blockIds: ["think-close", "discuss-stage", "discuss-task"] }],
    blocks: [
      biologyTextBlock({
        id: "think-close",
        order: 1,
        rawText: "【思】最后2分钟ppt展示答案，老师根据课堂巡视结果，酌情看对答案进行点评。",
        blockKind: "title",
        semanticRole: "promptTitle",
        groupHint: "think"
      }),
      biologyTextBlock({
        id: "discuss-stage",
        order: 2,
        rawText: "（三）“议”环节设计（7分钟）",
        blockKind: "title",
        semanticRole: "stageTitle",
        groupHint: "discuss"
      }),
      biologyTextBlock({
        id: "discuss-task",
        order: 3,
        rawText: "教师指令及ppt展示指令：",
        blockKind: "title",
        semanticRole: "promptTitle",
        groupHint: "discuss",
        parentHeadingId: "discuss-stage"
      })
    ],
    assets: [],
    warnings: []
  };

  const slides = [makeLayoutSlide(1, ["think-close"], parseResult), makeLayoutSlide(2, ["discuss-stage", "discuss-task"], parseResult)];
  const repaired = __planTestUtils.compactChemistryLikeShortLayoutSlides(
    slides as any,
    parseResult as any,
    { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 },
    "classroom",
    "biology"
  );

  assert.equal(repaired.length, 2);
  assert.deepEqual(repaired[0].placementSequence, ["think-close"]);
  assert.deepEqual(repaired[1].placementSequence, ["discuss-stage", "discuss-task"]);
}

function testBiologyDiscussStageNonLeadingTitleStillBlocksCompaction() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "biology.html",
    title: "biology",
    pages: [{ pageNumber: 1, title: "biology", blockIds: ["think-close", "short-cue", "discuss-stage", "discuss-task"] }],
    blocks: [
      biologyTextBlock({
        id: "think-close",
        order: 1,
        rawText: "【思】最后2分钟ppt展示答案，老师根据课堂巡视结果，酌情看对答案进行点评。",
        blockKind: "title",
        semanticRole: "promptTitle",
        groupHint: "think"
      }),
      biologyTextBlock({
        id: "short-cue",
        order: 2,
        rawText: "教师指令：",
        blockKind: "title",
        semanticRole: "promptTitle",
        groupHint: "discuss",
        parentHeadingId: "discuss-stage"
      }),
      biologyTextBlock({
        id: "discuss-stage",
        order: 3,
        rawText: "（三）“议”环节设计（7分钟）",
        blockKind: "title",
        semanticRole: "stageTitle",
        groupHint: "discuss"
      }),
      biologyTextBlock({
        id: "discuss-task",
        order: 4,
        rawText: "思考并总结植物组织培养和动物细胞培养，根据表格填写不同点和相同点",
        groupHint: "discuss",
        parentHeadingId: "discuss-stage"
      })
    ],
    assets: [],
    warnings: []
  };
  const slides = [makeLayoutSlide(1, ["think-close", "short-cue"], parseResult), makeLayoutSlide(2, ["discuss-stage", "discuss-task"], parseResult)];
  const repaired = __planTestUtils.compactChemistryLikeShortLayoutSlides(
    slides as any,
    parseResult as any,
    { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 },
    "classroom",
    "biology"
  );

  assert.equal(repaired.length, 2);
  assert.deepEqual(repaired[0].placementSequence, ["think-close", "short-cue"]);
  assert.deepEqual(repaired[1].placementSequence, ["discuss-stage", "discuss-task"]);
}

function testBiologyDiscussStageIsNotMergedByChemistryShellPlannedSlideRepair() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "biology.html",
    title: "biology",
    pages: [{ pageNumber: 1, title: "biology", blockIds: ["think-close", "discuss-stage", "discuss-task"] }],
    blocks: [
      biologyTextBlock({
        id: "think-close",
        order: 1,
        rawText: "【思】最后2分钟ppt展示答案，老师根据课堂巡视结果，酌情看对答案进行点评。",
        blockKind: "title",
        semanticRole: "promptTitle",
        groupHint: "think"
      }),
      biologyTextBlock({
        id: "discuss-stage",
        order: 2,
        rawText: "（三）“议”环节设计（7分钟）",
        blockKind: "title",
        semanticRole: "stageTitle",
        groupHint: "discuss"
      }),
      biologyTextBlock({
        id: "discuss-task",
        order: 3,
        rawText: "教师指令及ppt展示指令：",
        blockKind: "title",
        semanticRole: "promptTitle",
        groupHint: "discuss",
        parentHeadingId: "discuss-stage"
      })
    ],
    assets: [],
    warnings: []
  };

  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides: [
      {
        slideId: "slide-1",
        titleBlockId: "think-close",
        blockIds: ["think-close"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "think wrap-up"
      },
      {
        slideId: "slide-2",
        titleBlockId: "discuss-stage",
        blockIds: ["discuss-stage", "discuss-task"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "discuss stage"
      }
    ],
    parseResult: parseResult as any,
    typography: { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 },
    designProfile: "classroom",
    preserveAiBoundaries: true,
    profile: "biology"
  });

  assert.equal(finalized.length, 2);
  assert.deepEqual(finalized[0].blockIds, ["think-close"]);
  assert.deepEqual(finalized[1].blockIds, ["discuss-stage", "discuss-task"]);
}

function testChemistryTitleShellAbsorbsContentPrefixWhenNextSlideIsTooLarge() {
  const longTail = "Long chemistry explanation. ".repeat(80);
  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides: [
      {
        slideId: "",
        titleBlockId: "knowledge-title",
        blockIds: ["knowledge-title", "topic-title"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai left only chemistry headings"
      },
      {
        slideId: "",
        titleBlockId: "sub-title",
        blockIds: ["sub-title", "first-body", "long-tail"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "next chemistry group is too large as a whole"
      }
    ],
    parseResult: {
      sourceType: "html",
      fileName: "chemistry.html",
      title: "chemistry",
      pages: [{ pageNumber: 1, title: "chemistry", blockIds: ["knowledge-title", "topic-title", "sub-title", "first-body", "long-tail"] }],
      blocks: [
        {
          id: "knowledge-title",
          sourcePage: 1,
          order: 1,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "【知识清单】",
          visibility: "student" as const,
          groupHint: "summary" as const,
          headingStrength: "strong" as const,
          headingLevel: 2,
          pageBreakPolicy: "soft" as const,
          sectionBoundary: false,
          semanticRole: "summaryTitle" as const,
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none" as const,
          titleKind: "structural" as const
        },
        {
          id: "topic-title",
          sourcePage: 1,
          order: 2,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "一、硫酸的性质及工业制法",
          visibility: "student" as const,
          groupHint: "summary" as const,
          headingStrength: "soft" as const,
          headingLevel: 2,
          pageBreakPolicy: "soft" as const,
          sectionBoundary: false,
          semanticRole: "topicTitle" as const,
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none" as const,
          titleKind: "structural" as const
        },
        {
          id: "sub-title",
          sourcePage: 1,
          order: 3,
          blockKind: "title" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "1.硫酸的工业制法",
          visibility: "student" as const,
          groupHint: "general" as const,
          headingStrength: "soft" as const,
          headingLevel: 3,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "topicTitle" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          titleKind: "structural" as const
        },
        {
          id: "first-body",
          sourcePage: 1,
          order: 4,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: true,
          rawText: "硫酸是重要的化工原料，可用于生产化肥、农药、染料和盐类等。",
          visibility: "student" as const,
          groupHint: "general" as const,
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const
        },
        {
          id: "long-tail",
          sourcePage: 1,
          order: 5,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: true,
          rawText: longTail,
          visibility: "student" as const,
          groupHint: "general" as const,
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const
        }
      ],
      assets: [],
      warnings: []
    },
    typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 },
    designProfile: "classroom",
    preserveAiBoundaries: true,
    profile: "chemistry"
  });

  assert.deepEqual(finalized[0].blockIds.slice(0, 4), ["knowledge-title", "topic-title", "sub-title", "first-body"]);
  assert.ok(finalized[0].blockIds.includes("first-body"));
}

async function testChemistryStageTitleStaysWithOwnBodyInLayoutPlan() {
  await withTempDir("chemistry-stage-with-body", async (dir) => {
    const filePath = path.join(dir, "stage.html");
    await writeFile(
      filePath,
      `<html><body><h1>（一）“导”环节设计（2分钟）</h1><p>展示浓硫酸试剂瓶，提问为什么硫酸被称为工业之母。</p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "stage.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const stageSlide = plan.slides.find((slide) => slide.title.includes("导"));
    assert.ok(stageSlide);
    assert.ok(stageSlide.sourceSequence.length >= 2);
    const stageBlocks = stageSlide.sourceSequence
      .map((id) => parseResult.blocks.find((block) => block.id === id))
      .filter(Boolean);
    assert.ok(stageBlocks.some((block) => block?.semanticRole === "stageTitle"));
    assert.ok(stageBlocks.some((block) => block?.blockKind === "paragraph"));
  });
}

function testAiAcceptedSparseTitleShellPullsFollowingBody() {
  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides: [
      {
        slideId: "",
        titleBlockId: "stage-1",
        blockIds: ["stage-1", "cue-1"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai left a title shell alone"
      },
      {
        slideId: "",
        titleBlockId: "body-title",
        blockIds: ["body-1", "body-2", "body-title", "body-3"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai moved the body to the next slide"
      }
    ],
    parseResult: {
      sourceType: "html",
      fileName: "demo.html",
      title: "demo",
      pages: [{ pageNumber: 1, title: "demo", blockIds: ["stage-1", "cue-1", "body-1", "body-2", "body-title", "body-3"] }],
      blocks: [
        {
          id: "stage-1",
          sourcePage: 1,
          order: 1,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "Stage Work",
          visibility: "student",
          groupHint: "general",
          headingStrength: "strong",
          headingLevel: 1,
          pageBreakPolicy: "hard",
          sectionBoundary: true,
          semanticRole: "stageTitle",
          topicStart: false,
          taskLevel: 1,
          visualWeight: "none",
          titleKind: "structural"
        },
        {
          id: "cue-1",
          sourcePage: 1,
          order: 2,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "Task:",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          parentHeadingId: "stage-1"
        },
        {
          id: "body-1",
          sourcePage: 1,
          order: 3,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "Read the source material and mark the key facts.",
          visibility: "student",
          groupHint: "general",
          headingStrength: "soft",
          headingLevel: 3,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "topicTitle",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          titleKind: "structural",
          parentHeadingId: "stage-1"
        },
        {
          id: "body-2",
          sourcePage: 1,
          order: 4,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "Write down one question you still need to solve.",
          visibility: "student",
          groupHint: "general",
          headingStrength: "soft",
          headingLevel: 3,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "topicTitle",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          titleKind: "structural",
          parentHeadingId: "stage-1"
        },
        {
          id: "body-title",
          sourcePage: 1,
          order: 5,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "Knowledge List",
          visibility: "student",
          groupHint: "summary",
          headingStrength: "soft",
          headingLevel: 2,
          pageBreakPolicy: "soft",
          sectionBoundary: false,
          semanticRole: "summaryTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none",
          titleKind: "structural"
        },
        {
          id: "body-3",
          sourcePage: 1,
          order: 6,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "A compact follow-up item.",
          visibility: "student",
          groupHint: "summary",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        }
      ],
      assets: [],
      warnings: []
    },
    typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 },
    designProfile: "classroom",
    preserveAiBoundaries: true
  });

  assert.deepEqual(finalized.map((slide) => slide.blockIds), [
    ["stage-1", "cue-1", "body-1", "body-2"],
    ["body-title", "body-3"]
  ]);
}

function testChunkSlidesExpandBackToOriginalBlocksWithoutChangingOrder() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "demo.html",
    title: "demo",
    pages: [{ pageNumber: 1, title: "demo", blockIds: ["title-1", "text-1", "title-2", "text-2"] }],
    blocks: [
      {
        id: "title-1",
        sourcePage: 1,
        order: 1,
        blockKind: "title" as const,
        editableLevel: "text" as const,
        canSplit: false,
        rawText: "绗竴閮ㄥ垎",
        visibility: "student" as const,
        groupHint: "general" as const,
        headingStrength: "soft" as const,
        headingLevel: 2,
        pageBreakPolicy: "soft" as const,
        sectionBoundary: false,
        semanticRole: "topicTitle" as const,
        topicStart: true,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      {
        id: "text-1",
        sourcePage: 1,
        order: 2,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "绗竴閮ㄥ垎鍐呭",
        visibility: "student" as const,
        groupHint: "general" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      {
        id: "title-2",
        sourcePage: 1,
        order: 3,
        blockKind: "title" as const,
        editableLevel: "text" as const,
        canSplit: false,
        rawText: "绗簩閮ㄥ垎",
        visibility: "student" as const,
        groupHint: "general" as const,
        headingStrength: "soft" as const,
        headingLevel: 2,
        pageBreakPolicy: "soft" as const,
        sectionBoundary: false,
        semanticRole: "topicTitle" as const,
        topicStart: true,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      {
        id: "text-2",
        sourcePage: 1,
        order: 4,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "绗簩閮ㄥ垎鍐呭",
        visibility: "student" as const,
        groupHint: "general" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      }
    ],
    assets: [],
    warnings: []
  };

  const expanded = __planTestUtils.expandChunkSlidesToBlockSlides(
    {
      slides: [
        {
          slideId: "",
          titleBlockId: undefined,
          blockIds: [],
          chunkIds: ["chunk_001"],
          teacherNoteIds: [],
          templateId: undefined,
          reason: "page one"
        },
        {
          slideId: "",
          titleBlockId: undefined,
          blockIds: [],
          chunkIds: ["chunk_002"],
          teacherNoteIds: [],
          templateId: undefined,
          reason: "page two"
        }
      ],
      warnings: []
    },
    parseResult
  );

  assert.deepEqual(expanded.slides[0].blockIds, ["title-1", "text-1"]);
  assert.deepEqual(expanded.slides[1].blockIds, ["title-2", "text-2"]);
}

function testPageFitterPullsContentUpwardWhenBottomOverflowsSlightly() {
  const placements = __planTestUtils.fitPlacementsWithinPage(
    [
      { blockId: "title-1", regionId: "stack_1", frame: { x: 0.07, y: 0.12, w: 0.86, h: 0.12 } },
      { blockId: "text-1", regionId: "stack_2", frame: { x: 0.07, y: 0.28, w: 0.86, h: 0.28 } },
      { blockId: "text-2", regionId: "stack_3", frame: { x: 0.07, y: 0.60, w: 0.86, h: 0.34 } }
    ],
    [
      {
        id: "title-1",
        sourcePage: 1,
        order: 1,
        blockKind: "title",
        editableLevel: "text",
        canSplit: false,
        rawText: "鏍囬",
        visibility: "student",
        groupHint: "general",
        headingStrength: "strong",
        headingLevel: 1,
        pageBreakPolicy: "hard",
        sectionBoundary: true,
        semanticRole: "stageTitle",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none"
      },
      {
        id: "text-1",
        sourcePage: 1,
        order: 2,
        blockKind: "paragraph",
        editableLevel: "text",
        canSplit: true,
        rawText: "绗竴娈垫鏂?",
        visibility: "student",
        groupHint: "general",
        headingStrength: "none",
        headingLevel: 0,
        pageBreakPolicy: "auto",
        sectionBoundary: false,
        semanticRole: "bodyText",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none"
      },
      {
        id: "text-2",
        sourcePage: 1,
        order: 3,
        blockKind: "paragraph",
        editableLevel: "text",
        canSplit: true,
        rawText: "绗簩娈垫鏂?",
        visibility: "student",
        groupHint: "general",
        headingStrength: "none",
        headingLevel: 0,
        pageBreakPolicy: "auto",
        sectionBoundary: false,
        semanticRole: "bodyText",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none"
      }
    ]
  );

  const bottom = Math.max(...placements.map((placement) => placement.frame.y + placement.frame.h));
  const top = Math.min(...placements.map((placement) => placement.frame.y));
  assert.ok(bottom <= 0.91);
  assert.ok(top <= 0.07);
}

function testPageFitterCanShrinkVisualBlockToRelieveCrowding() {
  const placements = __planTestUtils.fitPlacementsWithinPage(
    [
      { blockId: "title-1", regionId: "two_col_title", frame: { x: 0.07, y: 0.10, w: 0.78, h: 0.13 } },
      { blockId: "text-1", regionId: "left_text_1", frame: { x: 0.07, y: 0.26, w: 0.42, h: 0.26 } },
      { blockId: "image-1", regionId: "hero_visual", frame: { x: 0.54, y: 0.24, w: 0.39, h: 0.70 } }
    ],
    [
      {
        id: "title-1",
        sourcePage: 1,
        order: 1,
        blockKind: "title",
        editableLevel: "text",
        canSplit: false,
        rawText: "鏍囬",
        visibility: "student",
        groupHint: "general",
        headingStrength: "strong",
        headingLevel: 1,
        pageBreakPolicy: "hard",
        sectionBoundary: true,
        semanticRole: "stageTitle",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none"
      },
      {
        id: "text-1",
        sourcePage: 1,
        order: 2,
        blockKind: "paragraph",
        editableLevel: "text",
        canSplit: true,
        rawText: "璇存槑鏂囧瓧",
        visibility: "student",
        groupHint: "general",
        headingStrength: "none",
        headingLevel: 0,
        pageBreakPolicy: "auto",
        sectionBoundary: false,
        semanticRole: "bodyText",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none"
      },
      {
        id: "image-1",
        sourcePage: 1,
        order: 3,
        blockKind: "image",
        editableLevel: "bitmap",
        canSplit: false,
        rawText: "绀烘剰鍥?",
        visibility: "student",
        groupHint: "visual",
        headingStrength: "none",
        headingLevel: 0,
        pageBreakPolicy: "auto",
        sectionBoundary: false,
        semanticRole: "visual",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "heavy",
        assetId: "asset-1"
      }
    ]
  );

  const image = placements.find((placement) => placement.blockId === "image-1");
  assert.ok(image);
  assert.ok(image.frame.h <= 0.70);
  assert.ok(image.frame.y < 0.24 || image.frame.h < 0.70);
  assert.ok(Math.max(...placements.map((placement) => placement.frame.y + placement.frame.h)) <= 0.91);
}

function testPageFitterCanElasticReflowDenseTextBeforeSplitting() {
  const placements = __planTestUtils.fitPlacementsWithinPage(
    [
      { blockId: "title-1", regionId: "stack_1", frame: { x: 0.07, y: 0.11, w: 0.86, h: 0.11 } },
      { blockId: "text-1", regionId: "stack_2", frame: { x: 0.07, y: 0.26, w: 0.86, h: 0.22 } },
      { blockId: "text-2", regionId: "stack_3", frame: { x: 0.07, y: 0.53, w: 0.86, h: 0.23 } },
      { blockId: "image-1", regionId: "stack_4", frame: { x: 0.07, y: 0.80, w: 0.86, h: 0.17 } }
    ],
    [
      {
        id: "title-1",
        sourcePage: 1,
        order: 1,
        blockKind: "title",
        editableLevel: "text",
        canSplit: false,
        rawText: "鏍囬",
        visibility: "student",
        groupHint: "general",
        headingStrength: "strong",
        headingLevel: 1,
        pageBreakPolicy: "hard",
        sectionBoundary: true,
        semanticRole: "stageTitle",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none"
      },
      {
        id: "text-1",
        sourcePage: 1,
        order: 2,
        blockKind: "paragraph",
        editableLevel: "text",
        canSplit: true,
        rawText: "绗竴娈垫鏂?",
        visibility: "student",
        groupHint: "general",
        headingStrength: "none",
        headingLevel: 0,
        pageBreakPolicy: "auto",
        sectionBoundary: false,
        semanticRole: "bodyText",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none"
      },
      {
        id: "text-2",
        sourcePage: 1,
        order: 3,
        blockKind: "paragraph",
        editableLevel: "text",
        canSplit: true,
        rawText: "绗簩娈垫鏂?",
        visibility: "student",
        groupHint: "general",
        headingStrength: "none",
        headingLevel: 0,
        pageBreakPolicy: "auto",
        sectionBoundary: false,
        semanticRole: "bodyText",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none"
      },
      {
        id: "image-1",
        sourcePage: 1,
        order: 4,
        blockKind: "image",
        editableLevel: "bitmap",
        canSplit: false,
        rawText: "绀烘剰鍥?",
        visibility: "student",
        groupHint: "visual",
        headingStrength: "none",
        headingLevel: 0,
        pageBreakPolicy: "auto",
        sectionBoundary: false,
        semanticRole: "visual",
        topicStart: false,
        taskLevel: 0,
        visualWeight: "light"
      }
    ]
  );

  const bottom = Math.max(...placements.map((placement) => placement.frame.y + placement.frame.h));
  assert.ok(bottom <= 0.91);
  assert.equal(placements[0].frame.y, 0.07);
}

async function testReadingOrderPreservedForMixedBodyAndVisualPlacements() {
  await withTempDir("mixed-reading-order", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    const tinyPng = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9sY9n0cAAAAASUVORK5CYII=";
    await writeFile(
      filePath,
      `<html><body><h1>鐭ヨ瘑寤烘瀯</h1><p>鍏堣В閲婂浘鍍忓惈涔夈€?/p><p>鍐嶇粰鍑虹粨璁恒€?/p><p><img src="${tinyPng}" alt="chart image" /></p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { fidelityReport } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    assert.equal(fidelityReport.readingOrderPreserved, true);
  });
}

async function testTitleDoesNotBecomeStandaloneSlide() {
  await withTempDir("title-not-standalone", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body><h1>Knowledge Checklist</h1><p>Item one should stay with the section title.</p><p>Item two should stay with the section title when it fits.</p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    assert.ok(plan.slides.length >= 1);
    assert.ok(plan.slides.every((slide) => slide.placements.length > 1));
  });
}

async function testNextSectionTitleDoesNotLeakIntoPreviousSlide() {
  await withTempDir("section-boundary", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body><h1>Discussion Stage</h1><p>${"Long explanation ".repeat(180)}</p><p>${"Follow-up reasoning ".repeat(180)}</p><h1>Presentation Stage</h1><p>New section content starts here.</p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const presentationTitle = parseResult.blocks.find((block) => block.rawText.includes("Presentation Stage"));
    assert.ok(presentationTitle);
    const slideIndex = plan.slides.findIndex((slide) => slide.placements.some((placement) => placement.blockId === presentationTitle.id));
    assert.ok(slideIndex >= 0);
    assert.equal(plan.slides[slideIndex].placements[0]?.blockId, presentationTitle.id);
  });
}

async function testTopicStartSubtitleDoesNotMergeIntoPreviousContentSlide() {
  await withTempDir("topic-start-subtitle", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <h1>Think Stage</h1>
        <p>Lead-in explanation for the stage.</p>
        <p>Another short prompt for students.</p>
        <h2>Knowledge Checklist</h2>
        <h2>1. Sulfur in Nature</h2>
        <p>Students identify where sulfur appears in nature.</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const topicTitle = parseResult.blocks.find((block) => block.rawText.includes("1. Sulfur in Nature"));
    const previousPrompt = parseResult.blocks.find((block) => block.rawText.includes("Another short prompt"));
    assert.ok(topicTitle);
    assert.ok(previousPrompt);

    const topicSlideIndex = plan.slides.findIndex((slide) => slide.placements.some((placement) => placement.blockId === topicTitle.id));
    const promptSlideIndex = plan.slides.findIndex((slide) => slide.placements.some((placement) => placement.blockId === previousPrompt.id));
    assert.ok(topicSlideIndex >= 0);
    assert.ok(promptSlideIndex >= 0);
    assert.notEqual(topicSlideIndex, promptSlideIndex);
  });
}

async function testChineseKnowledgeTopicStartsNewSlide() {
  await withTempDir("chinese-topic-start", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>（二）“思”环节设计（8分钟）</p>
        <p>导思：</p>
        <p>阅读课本并完成下面的问题。</p>
        <p>【知识清单】</p>
        <p>一、自然界中硫的存在与转化</p>
        <p>1.自然界中硫的存在</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const topicTitle = parseResult.blocks.find((block) => block.rawText === "1.自然界中硫的存在");
    assert.ok(topicTitle);
    assert.equal(topicTitle.semanticRole, "topicTitle");
    assert.equal(topicTitle.topicStart, false);

    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const topicSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === topicTitle.id));
    assert.ok(topicSlide);
    assert.equal(topicSlide.placements[0]?.blockId, topicTitle.id);
  });
}

async function testDenseTableKeepsPrecedingTaskTitle() {
  await withTempDir("dense-table-title", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>锛堜簲锛夆€滆瘎鈥濈幆鑺傝璁★紙10鍒嗛挓锛?/p>
        <p>璇?锛氫笉鍚屼环鎬佸惈纭墿璐ㄧ殑杞寲</p>
        <table>
          <tr><th>棰勬湡杞寲</th><th>閫夋嫨璇曞墏</th><th>瀹為獙鎿嶄綔鍜岀幇璞?/th><th>瀹為獙缁撹</th></tr>
          <tr><td>H2S鈫扴</td><td>SO2</td><td>鐢熸垚榛勮壊娌夋穩</td><td>鍙戠敓姘у寲杩樺師鍙嶅簲</td></tr>
          <tr><td>SO2鈫扝2SO4</td><td>姘按銆丅aCl2</td><td>瑜壊鍚庝骇鐢熺櫧鑹叉矇娣€</td><td>SO2琚哀鍖?/td></tr>
          <tr><td>H2SO4鈫扴O2</td><td>閾滅墖</td><td>鐢熸垚鍒烘縺鎬ф皵鍛虫皵浣?/td><td>娴撶～閰歌杩樺師</td></tr>
        </table>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const taskTitle = parseResult.blocks.find((block) => block.rawText.includes("璇?"));
    const table = parseResult.blocks.find((block) => block.blockKind === "table");
    assert.ok(taskTitle);
    assert.ok(table);
    assert.equal(table.visualWeight, "heavy");

    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const tableSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === table.id));
    assert.ok(tableSlide);
    assert.ok(tableSlide.placements.some((placement) => placement.blockId === taskTitle.id));
  });
}

async function testHtmlTopLevelSectionsStaySeparated() {
  await withTempDir("html-top-level-sections", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <h1>浜屻€?璇剧▼鏍囧噯</h1>
        <p>鑳借璇嗗寲瀛﹀弽搴斾笌鐢佃兘涔嬮棿鐨勫叧绯汇€?/p>
        <h1>涓夈€?瀛︿範鐩爣</h1>
        <p>鑳借鍑哄師鐢垫睜鐨勬瀯鎴愭潯浠躲€?/p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const secondTitle = parseResult.blocks.find((block) => block.rawText.includes("瀛︿範鐩爣"));
    assert.ok(secondTitle);
    assert.equal(secondTitle.semanticRole, "stageTitle");
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const secondSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === secondTitle.id));
    assert.ok(secondSlide);
    assert.equal(secondSlide.placements[0]?.blockId, secondTitle.id);
  });
}

async function testModuleTitlesCanShareSlideWhenRoomAllows() {
  await withTempDir("module-title-balanced", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>【课程标准】</p>
        <p>理解硫元素不同价态之间的转化。</p>
        <p>【学习目标】</p>
        <p>能够写出典型含硫物质之间的转化关系。</p>
        <p>【重点难点】</p>
        <p>理解氧化还原视角下的转化规律。</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const moduleTitles = parseResult.blocks.filter((block) => block.semanticRole === "moduleTitle");
    assert.equal(moduleTitles.length, 3);
    assert.ok(moduleTitles.every((block) => block.headingLevel === 2));
    assert.ok(moduleTitles.every((block) => block.pageBreakPolicy !== "hard"));

    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const slideIndexes = moduleTitles.map((block) => plan.slides.findIndex((slide) => slide.placements.some((placement) => placement.blockId === block.id)));
    assert.ok(slideIndexes.every((index) => index >= 0));
    assert.ok(new Set(slideIndexes).size < moduleTitles.length);
  });
}

async function testPptExportKeepsInlineImageNearText() {
  await withTempDir("ppt-inline-image", async (dir) => {
    const imagePath = path.join(dir, "inline.png");
    await writeFile(
      imagePath,
      Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4////fwAJ+wP9KobjigAAAABJRU5ErkJggg==", "base64")
    );
    const outputPath = path.join(dir, "inline-image.pptx");
    const parseResult = {
      sourceType: "docx" as const,
      fileName: "inline-image.docx",
      title: "Inline Image",
      pages: [{ pageNumber: 1, title: "Inline Image", blockIds: ["mixed-block"] }],
      blocks: [
        {
          id: "mixed-block",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "画出原子结构示意图：，确定位置。",
          rawHtml: "<p>画出原子结构示意图：，确定位置。</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const,
          inlineSegments: [
            { kind: "text" as const, text: "画出原子结构示意图：" },
            { kind: "image" as const, text: " ", assetId: "asset-inline", width: 18, height: 18 },
            { kind: "text" as const, text: "，确定位置。" }
          ]
        }
      ],
      assets: [
        {
          id: "asset-inline",
          kind: "image" as const,
          sourcePage: 1,
          absolutePath: imagePath,
          mimeType: "image/png",
          width: 18,
          height: 18,
          title: "Inline"
        }
      ],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "chemistry",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "stackedReadingOrderCompact",
            designProfile: "classroom",
            placements: [{ blockId: "mixed-block", regionId: "stack_1", frame: { x: 0.1, y: 0.2, w: 0.7, h: 0.16 } }],
            sourceSequence: ["mixed-block"],
            placementSequence: ["mixed-block"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: true,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 28, tableFontPt: 14, captionFontPt: 11 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const content = await readFile(outputPath);
    assert.ok(content.length > 0);
  });
}

async function testDocxInlineImageStaysInsideParagraph() {
  await withTempDir("docx-inline-image", async (dir) => {
    const filePath = path.join(dir, "inline-image.docx");
    await createMinimalDocxWithInlineImage(
      filePath,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <w:body>
          <w:p>
            <w:r><w:t>画出原子结构示意图：</w:t></w:r>
            <w:r>
              <w:drawing>
                <wp:inline>
                  <wp:extent cx="228600" cy="228600"/>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                      <pic:pic>
                        <pic:blipFill>
                          <a:blip r:embed="rIdImage1"/>
                        </pic:blipFill>
                      </pic:pic>
                    </a:graphicData>
                  </a:graphic>
                </wp:inline>
              </w:drawing>
            </w:r>
            <w:r><w:t>，确定位置。</w:t></w:r>
          </w:p>
          <w:sectPr/>
        </w:body>
      </w:document>`
    );

    const parseResult = await parseDocument({ filePath, fileName: "inline-image.docx", taskDir: dir });
    assert.equal(parseResult.blocks.length, 1);
    const block = parseResult.blocks[0];
    assert.ok(block);
    assert.match(block.rawText, /画出原子结构示意图/);
    assert.match(block.rawText, /确定位置/);
    assert.ok(block.inlineSegments?.some((segment) => segment.kind === "image"));
    assert.equal(parseResult.blocks.some((item) => item.blockKind === "image"), false);
  });
}

async function testBracketedNumericHeadingsAdaptToDocumentContext() {
  await withTempDir("adaptive-bracketed-heading-levels", async (dir) => {
    const rootFilePath = path.join(dir, "root-like.html");
    await writeFile(
      rootFilePath,
      `<html><body>
        <h1>Discussion Stage</h1>
        <p>(1) First Unit</p>
        <p>Explain the first unit.</p>
        <p>(2) Second Unit</p>
        <p>Explain the second unit.</p>
      </body></html>`,
      "utf8"
    );

    const nestedFilePath = path.join(dir, "nested-like.html");
    await writeFile(
      nestedFilePath,
      `<html><body>
        <h1>Discussion Stage</h1>
        <p>1. Main Topic</p>
        <p>Lead-in for the main topic.</p>
        <p>(1) Nested Prompt</p>
        <p>Explain the nested prompt.</p>
      </body></html>`,
      "utf8"
    );

    const rootParseResult = await parseDocument({ filePath: rootFilePath, fileName: "root-like.html", taskDir: dir });
    const nestedParseResult = await parseDocument({ filePath: nestedFilePath, fileName: "nested-like.html", taskDir: dir });
    const rootBlocks = rootParseResult.blocks.filter((block) => /^[（(]\d+[)）]/.test(block.rawText));
    const nestedBlock = nestedParseResult.blocks.find((block) => block.rawText.includes("Nested Prompt"));

    assert.equal(rootBlocks.length, 2);
    assert.ok(rootBlocks.every((block) => block.headingLevel === 2));
    assert.ok(rootBlocks.every((block) => block.topicStart));
    assert.ok(nestedBlock);
    assert.equal(nestedBlock.headingLevel, 3);
    assert.equal(nestedBlock.topicStart, false);
  });
}

function testSameLevelSemanticUnitsCanShareSlideWhenTheyFit() {
  const blocks = [
    {
      id: "topic-1",
      sourcePage: 1,
      order: 1,
      blockKind: "title" as const,
      editableLevel: "text" as const,
      canSplit: false,
      rawText: "1. First Topic",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "soft" as const,
      headingLevel: 2,
      pageBreakPolicy: "soft" as const,
      sectionBoundary: false,
      semanticRole: "topicTitle" as const,
      topicStart: true,
      taskLevel: 0,
      visualWeight: "none" as const,
      titleKind: "structural" as const
    },
    {
      id: "body-1",
      sourcePage: 1,
      order: 2,
      blockKind: "paragraph" as const,
      editableLevel: "text" as const,
      canSplit: true,
      rawText: "Short body for the first topic.",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "none" as const,
      headingLevel: 0,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "bodyText" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const,
      parentHeadingId: "topic-1"
    },
    {
      id: "topic-2",
      sourcePage: 1,
      order: 3,
      blockKind: "title" as const,
      editableLevel: "text" as const,
      canSplit: false,
      rawText: "2. Second Topic",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "soft" as const,
      headingLevel: 2,
      pageBreakPolicy: "soft" as const,
      sectionBoundary: false,
      semanticRole: "topicTitle" as const,
      topicStart: true,
      taskLevel: 0,
      visualWeight: "none" as const,
      titleKind: "structural" as const
    },
    {
      id: "body-2",
      sourcePage: 1,
      order: 4,
      blockKind: "paragraph" as const,
      editableLevel: "text" as const,
      canSplit: true,
      rawText: "Short body for the second topic.",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "none" as const,
      headingLevel: 0,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "bodyText" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const,
      parentHeadingId: "topic-2"
    }
  ];
  const groups = __planTestUtils.splitGroupForLayout(
    blocks,
    { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 },
    "classroom"
  );

  assert.equal(groups.length, 1);
  assert.deepEqual(groups[0].map((block) => block.id), ["topic-1", "body-1", "topic-2", "body-2"]);
}

async function testPromptSubtitleStaysWithParentTopicWhenRoomAllows() {
  await withTempDir("prompt-stays-with-parent", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>2. 纭吀鐨勬€ц川</p>
        <p>(1) 绋€纭吀</p>
        <p>绋€纭吀鍏锋湁閰哥殑閫氭€э紝鍙笌娲绘臣閲戝睘銆佺⒈鍜岄儴鍒嗙洂鍙戠敓鍙嶅簲銆?/p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const parentTitle = parseResult.blocks.find((block) => block.rawText.includes("纭吀鐨勬€ц川"));
    const childTitle = parseResult.blocks.find((block) => block.rawText.includes("绋€纭吀"));
    assert.ok(parentTitle);
    assert.ok(childTitle);
    assert.equal(parentTitle.semanticRole, "topicTitle");
    assert.ok(["topicTitle", "promptTitle"].includes(childTitle.semanticRole));

    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const parentSlideIndex = plan.slides.findIndex((slide) => slide.placements.some((placement) => placement.blockId === parentTitle.id));
    const childSlideIndex = plan.slides.findIndex((slide) => slide.placements.some((placement) => placement.blockId === childTitle.id));
    assert.ok(parentSlideIndex >= 0);
    assert.ok(childTitle.headingLevel >= 3 || childTitle.topicStart === false);
    assert.equal(parentSlideIndex, childSlideIndex);
  });
}

async function testChineseTeachingCueIsRecognizedAsPromptTitle() {
  await withTempDir("chinese-teaching-cue", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>三、“议”环节设计</p>
        <p>“展”“评”笔记区</p>
        <p>记录同学展示中的关键论据与点评意见。</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const cue = parseResult.blocks.find((block) => block.rawText === "“展”“评”笔记区");
    assert.ok(cue);
    assert.equal(cue.blockKind, "title");
    assert.equal(cue.semanticRole, "promptTitle");
    assert.equal(cue.headingLevel, 3);
  });
}

async function testAlphabeticSubtitlesAreRecognizedAndCueStaysAttached() {
  await withTempDir("alphabetic-subtitles-and-cue", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>四、“展”“评”笔记区</p>
        <p>2.第七段围绕“盐析”从哪两个层次阐述的，有何作用？</p>
        <p>a.纵的方面：</p>
        <p>（生物六部——至于成立）</p>
        <p>品析：</p>
        <p>①父母婚姻，写“挚亲抹舍”的原因；多病不行，写“挚亲抹舍”的不易。</p>
        <p>b.横的方面：（外、内）</p>
        <p>既无——依存</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const alphaA = parseResult.blocks.find((block) => block.rawText === "a.纵的方面：");
    const cue = parseResult.blocks.find((block) => block.rawText === "品析：");
    const alphaB = parseResult.blocks.find((block) => block.rawText === "b.横的方面：（外、内）");

    assert.ok(alphaA);
    assert.ok(cue);
    assert.ok(alphaB);
    assert.equal(alphaA.blockKind, "title");
    assert.equal(alphaA.semanticRole, "promptTitle");
    assert.equal(alphaA.headingLevel, 2);
    assert.equal(alphaA.titleKind, "structural");
    assert.equal(alphaB.blockKind, "title");
    assert.equal(alphaB.semanticRole, "promptTitle");
    assert.equal(alphaB.headingLevel, 2);
    assert.equal(alphaB.titleKind, "structural");
    assert.equal(cue.blockKind, "title");
    assert.equal(cue.semanticRole, "promptTitle");
    assert.equal(cue.titleKind, "cue");
    assert.equal(cue.parentHeadingId, alphaA.id);

    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const slideIndexOf = (blockId: string) => plan.slides.findIndex((slide) => slide.placements.some((placement) => placement.blockId === blockId));
    const aSlide = slideIndexOf(alphaA.id);
    const cueSlide = slideIndexOf(cue.id);
    const bSlide = slideIndexOf(alphaB.id);

    assert.ok(aSlide >= 0);
    assert.equal(aSlide, cueSlide);
    assert.ok(bSlide >= cueSlide);
  });
}

async function testSiblingOrdinalHeadingsAlignToSameStageLevel() {
  await withTempDir("sibling-ordinal-align", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>涓夈€佲€滆鈥濈幆鑺傝璁?/p>
        <p>1. 璁ㄨ鏂囨湰鍐茬獊銆?/p>
        <p>鍥涖€佲€滃睍鈥濃€滆瘎鈥濈瑪璁板尯</p>
        <p>1. 璁板綍灞曠ず瑕佺偣銆?/p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const third = parseResult.blocks.find((block) => block.rawText === "涓夈€佲€滆鈥濈幆鑺傝璁?");
    const fourth = parseResult.blocks.find((block) => block.rawText === "鍥涖€佲€滃睍鈥濃€滆瘎鈥濈瑪璁板尯");
    assert.ok(third);
    assert.ok(fourth);
    assert.equal(third.semanticRole, "stageTitle");
    assert.equal(third.headingLevel, 1);
    assert.equal(fourth.semanticRole, "stageTitle");
    assert.equal(fourth.headingLevel, 1);
    assert.equal(fourth.pageBreakPolicy, "hard");
  });
}

async function testBracketedStageReviewTitlePromotesToSameLevel() {
  await withTempDir("bracketed-stage-review-align", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>锛堝洓锛夆€滃睍鈥濈幆鑺傝璁★紙6鍒嗛挓锛?/p>
        <p>鑷敱灞曠ず锛氳瀛︾敓璇存槑鐜拌薄銆?/p>
        <p>锛堜簲)銆愯璇勩€?10鍒嗛挓)</p>
        <p>璇?锛氬己姘у寲鎬с€愯璇勩€?/p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const stageTitles = parseResult.blocks.filter((block) => block.semanticRole === "stageTitle");
    const fourth = stageTitles[0];
    const fifth = stageTitles[1];
    assert.ok(fourth);
    assert.ok(fifth);
    assert.equal(fourth.semanticRole, "stageTitle");
    assert.equal(fifth.semanticRole, "stageTitle");
    assert.equal(fifth.headingLevel, 1);
    assert.equal(fifth.pageBreakPolicy, "hard");
    assert.equal(fifth.parentSectionId, undefined);
  });
}

function testAiAcceptedPromptTitleStillKeepsOwnBody() {
  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides: [
      {
        slideId: "",
        titleBlockId: "prompt-1",
        blockIds: ["prompt-1"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai left prompt title alone"
      },
      {
        slideId: "",
        titleBlockId: "topic-2",
        blockIds: ["body-1", "topic-2", "body-2"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai put body on next slide"
      }
    ],
    parseResult: {
      sourceType: "html",
      fileName: "demo.html",
      title: "demo",
      pages: [{ pageNumber: 1, title: "demo", blockIds: ["prompt-1", "body-1", "topic-2", "body-2"] }],
      blocks: [
        {
          id: "prompt-1",
          sourcePage: 1,
          order: 1,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "鍝佹瀽锛?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "soft",
          headingLevel: 3,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "promptTitle",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "body-1",
          sourcePage: 1,
          order: 2,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "鍒嗘瀽鏉庡瘑闄堟儏鏃剁殑鎯呮劅灞傛銆?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "topic-2",
          sourcePage: 1,
          order: 3,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "鎷撳睍",
          visibility: "student",
          groupHint: "general",
          headingStrength: "soft",
          headingLevel: 2,
          pageBreakPolicy: "soft",
          sectionBoundary: false,
          semanticRole: "topicTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none"
        },
        {
          id: "body-2",
          sourcePage: 1,
          order: 4,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "鑱旂郴鍏ㄦ枃杩涜浠峰€兼帰绌躲€?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        }
      ],
      assets: [],
      warnings: []
    },
    typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 },
    designProfile: "classroom",
    preserveAiBoundaries: true
  });

  assert.deepEqual(finalized.map((slide) => slide.blockIds), [
    ["prompt-1", "body-1"],
    ["topic-2", "body-2"]
  ]);
}

function testAiAcceptedWeakEnumeratedTitleStillKeepsOwnBody() {
  const finalized = __planTestUtils.finalizePlannedSlides({
    plannedSlides: [
      {
        slideId: "",
        titleBlockId: "prompt-1",
        blockIds: ["prompt-1"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai left weak enumerated title alone"
      },
      {
        slideId: "",
        titleBlockId: "topic-2",
        blockIds: ["body-1", "topic-2", "body-2"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "ai moved the body to the next slide"
      }
    ],
    parseResult: {
      sourceType: "html",
      fileName: "demo.html",
      title: "demo",
      pages: [{ pageNumber: 1, title: "demo", blockIds: ["prompt-1", "body-1", "topic-2", "body-2"] }],
      blocks: [
        {
          id: "prompt-1",
          sourcePage: 1,
          order: 1,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "锛堜簩锛夋€濊€冿細",
          visibility: "student",
          groupHint: "general",
          headingStrength: "soft",
          headingLevel: 3,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "promptTitle",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          titleKind: "cue"
        },
        {
          id: "body-1",
          sourcePage: 1,
          order: 2,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "杩欎竴娈垫槸鈥滄€濊€冣€濇爣棰樺悗闈㈢殑鐩村睘鍐呭锛屼笉搴旇琚媶鍒颁笅涓€椤佃鏍囬鐙嚜鐣欏湪椤靛熬銆?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none",
          parentHeadingId: "prompt-1"
        },
        {
          id: "topic-2",
          sourcePage: 1,
          order: 3,
          blockKind: "title",
          editableLevel: "text",
          canSplit: false,
          rawText: "涓嬩竴鑺?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "soft",
          headingLevel: 2,
          pageBreakPolicy: "soft",
          sectionBoundary: false,
          semanticRole: "topicTitle",
          topicStart: true,
          taskLevel: 0,
          visualWeight: "none",
          titleKind: "structural"
        },
        {
          id: "body-2",
          sourcePage: 1,
          order: 4,
          blockKind: "paragraph",
          editableLevel: "text",
          canSplit: true,
          rawText: "鍚庣画鍐呭銆?",
          visibility: "student",
          groupHint: "general",
          headingStrength: "none",
          headingLevel: 0,
          pageBreakPolicy: "auto",
          sectionBoundary: false,
          semanticRole: "bodyText",
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none"
        }
      ],
      assets: [],
      warnings: []
    },
    typography: { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 },
    designProfile: "classroom",
    preserveAiBoundaries: true
  });

  assert.deepEqual(finalized.map((slide) => slide.blockIds), [
    ["prompt-1", "body-1"],
    ["topic-2", "body-2"]
  ]);
}

function testCompactChineseStudyGroupUsesInlinePairing() {
  const typography = { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 };
  const blocks = [
    {
      id: "title-1",
      sourcePage: 1,
      order: 1,
      blockKind: "title" as const,
      editableLevel: "text" as const,
      canSplit: false,
      rawText: "瀛楅煶璇嗗埆",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "soft" as const,
      headingLevel: 3,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "promptTitle" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const
    },
    {
      id: "item-1",
      sourcePage: 1,
      order: 2,
      blockKind: "paragraph" as const,
      editableLevel: "text" as const,
      canSplit: true,
      rawText: "瀛よ嫤浼朵粌",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "none" as const,
      headingLevel: 0,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "bodyText" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const
    },
    {
      id: "item-2",
      sourcePage: 1,
      order: 3,
      blockKind: "paragraph" as const,
      editableLevel: "text" as const,
      canSplit: true,
      rawText: "鑼曡寱瀛戠珛",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "none" as const,
      headingLevel: 0,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "bodyText" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const
    },
    {
      id: "item-3",
      sourcePage: 1,
      order: 4,
      blockKind: "paragraph" as const,
      editableLevel: "text" as const,
      canSplit: true,
      rawText: "褰㈠奖鐩稿悐",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "none" as const,
      headingLevel: 0,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "bodyText" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const
    },
    {
      id: "item-4",
      sourcePage: 1,
      order: 5,
      blockKind: "paragraph" as const,
      editableLevel: "text" as const,
      canSplit: true,
      rawText: "鏃ヨ杽瑗垮北",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "none" as const,
      headingLevel: 0,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "bodyText" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const
    }
  ];

  const resolved = __planTestUtils.resolveSingleSlideLayout(blocks, "twoColumnVisualFocus", typography, "classroom");
  assert.equal(resolved.mergeSucceeded, true);
  assert.ok(resolved.placements.some((placement) => placement.regionId.startsWith("compact_pair_")));
}

async function testPaginationMetadataIsExposed() {
  await withTempDir("pagination-metadata", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(filePath, `<html><body><h1>Topic</h1><p>Body text.</p></body></html>`, "utf8");

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    assert.equal(plan.paginationSource, "deterministic");
    assert.equal(plan.aiPaginationAccepted, false);
    assert.equal(plan.aiPaginationFallbackReason, "mock_model");
  });
}

async function testAiAcceptedPaginationDoesNotGetResplitDeterministically() {
  await withTempDir("ai-accepted-no-resplit", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <h1>Main Topic</h1>
        <h2>Subtopic</h2>
        <p>Short explanatory content that should stay on the same AI-decided slide.</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({
      parseResult,
      request: {
        ...mockRequest(),
        layoutModel: "mock"
      },
      logger: new TaskLogger()
    });

    assert.ok(plan.slides.length >= 1);
    assert.equal(plan.paginationSource, "deterministic");
  });
}

async function testRebalancePullsShortTrailingContentForward() {
  await withTempDir("rebalance-forward", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    const tinyPng = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9sY9n0cAAAAASUVORK5CYII=";
    await writeFile(
      filePath,
      `<html><body><h1>Conversion Chain</h1><p>Lead-in sentence for the diagram.</p><p><img src="${tinyPng}" alt="diagram" /></p><p>Short follow-up question.</p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    assert.equal(plan.slides.length, 1);
    assert.ok(plan.slides[0].placements.length >= 4);
  });
}

function testObjectivePlacementsUseVerticalRows() {
  const typography = { bodyFontPt: 18, titleFontPt: 30, tableFontPt: 16, captionFontPt: 12 };
  const blocks = [
    {
      id: "title-1",
      sourcePage: 1,
      order: 1,
      blockKind: "title" as const,
      editableLevel: "text" as const,
      canSplit: false,
      rawText: "銆愬涔犵洰鏍囥€?",
      visibility: "student" as const,
      groupHint: "objective" as const,
      headingStrength: "soft" as const,
      headingLevel: 2,
      pageBreakPolicy: "hard" as const,
      sectionBoundary: true,
      semanticRole: "moduleTitle" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const
    },
    {
      id: "goal-1",
      sourcePage: 1,
      order: 2,
      blockKind: "title" as const,
      editableLevel: "text" as const,
      canSplit: false,
      rawText: "鐩爣涓€",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "soft" as const,
      headingLevel: 3,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "topicTitle" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const
    },
    {
      id: "goal-2",
      sourcePage: 1,
      order: 3,
      blockKind: "title" as const,
      editableLevel: "text" as const,
      canSplit: false,
      rawText: "鐩爣浜?",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "soft" as const,
      headingLevel: 3,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "topicTitle" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const
    },
    {
      id: "goal-3",
      sourcePage: 1,
      order: 4,
      blockKind: "title" as const,
      editableLevel: "text" as const,
      canSplit: false,
      rawText: "鐩爣涓?",
      visibility: "student" as const,
      groupHint: "general" as const,
      headingStrength: "soft" as const,
      headingLevel: 3,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "topicTitle" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "none" as const
    }
  ];

  const resolved = __planTestUtils.resolveSingleSlideLayout(blocks, "objectiveCards", typography, "classroom");
  const rowPlacements = resolved.placements.filter((placement) => placement.regionId.startsWith("objective_row_"));
  assert.equal(rowPlacements.length, 3);
  assert.ok(rowPlacements.every((placement, index, list) => index === 0 || placement.frame.y > list[index - 1].frame.y));
}

async function testAiPaginationPayloadPrefersChunkLevelContext() {
  await withTempDir("ai-payload-chunks", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(filePath, `<html><body><h1>Topic</h1><p>Body text.</p><h2>Subtopic</h2><p>More text.</p></body></html>`, "utf8");

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const payload = collectPagePlannerPayload(parseResult);

    assert.ok(Array.isArray(payload.chunks));
    assert.ok(payload.chunks.length >= 1);
    assert.ok(payload.chunks.every((chunk) => !("blockIds" in chunk)));
    assert.ok(Array.isArray(payload.sourcePages[0]?.studentChunkIds));
    assert.ok(payload.blockSummaries.every((block) => !("id" in block)));
  });
}

async function testMathPaginationPayloadUsesClassroomRhythmProfile() {
  await withTempDir("math-payload-rhythm", async (dir) => {
    const filePath = path.join(dir, "math.html");
    await writeFile(filePath, `<html><body><h1>6.3.5 平面向量数量积的坐标表示</h1><p>一、“导”(3min)</p><p>导入：复习旧知</p><p>二、“思”</p><p>平面向量数量积的坐标表示：a=(x1,y1),b=(x2,y2),那么a∙b=x1x2+y1y2</p></body></html>`, "utf8");

    const parseResult = await parseDocument({ filePath, fileName: "math.html", taskDir: dir });
    const payload = collectPagePlannerPayload(parseResult, "math");

    assert.equal(payload.subject, "math");
    assert.equal(payload.plannerMode, "math_classroom_rhythm_pagination_v1");
    assert.ok(payload.slideCapacity.comfortableMax < 88);
    assert.ok("subjectPaginationRules" in payload);
    assert.ok(payload.chunks.some((chunk) => chunk.estimatedHeightUnits >= 30));
  });
}

async function testMathClassroomRhythmAvoidsTinyTailAndMixedStages() {
  await withTempDir("math-classroom-rhythm", async (dir) => {
    const filePath = path.join(dir, "math.html");
    await writeFile(
      filePath,
      `<html><body>
        <h1>6.3.5 平面向量数量积的坐标表示</h1>
        <p>二、“思”</p>
        <p>【自学检测】（7min）</p>
        <p>平面向量数量积的坐标表示：a=（x1，y1）,b=(x2,y2),那么a∙b=x1x2+y1y2</p>
        <p>向量夹角的坐标表示：设a，b都是非零向量，cosθ=(x1x2+y1y2)/(√(x1²+y1²)√(x2²+y2²))</p>
        <p>红笔标记有疑问的地方。</p>
        <p>四.“展”（8min）</p>
        <p>展示方法：①展思：投影学生的【自学检测】</p>
        <p>备用展：P36T2</p>
        <p>目的：强化平面向量数量积的坐标表示的各类题</p>
        <p>五“评”</p>
        <p>（一）、知识点</p>
        <p>1.a=（x1，y1）,b=(x2,y2),那么a∙b=x1x2+y1y2</p>
        <p>2.a=（x，y）,则|a|=√(x²+y²)</p>
        <p>六．“检”（3min）</p>
        <p>后1分钟：</p>
        <p>已知AB=(2,3)，AC=(3,t)，|BC|=1，则AB∙BC=( ).</p>
        <p>A.-3 B.-2 C.2 D.3</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "math.html", taskDir: dir });
    const { plan, fidelityReport } = await buildLayoutPlan({
      parseResult,
      request: { ...mockRequest(), subject: "math" },
      logger: new TaskLogger()
    });

    const textForSlide = (slideIndex: number) =>
      plan.slides[slideIndex].placements
        .map((placement) => parseResult.blocks.find((block) => block.id === placement.blockId)?.rawText ?? "")
        .join("\n");
    const slideTexts = plan.slides.map((_, index) => textForSlide(index));

    assert.equal(fidelityReport.missingBlockIds.length, 0);
    assert.equal(fidelityReport.duplicateBlockIds.length, 0);
    assert.ok(!slideTexts.some((text) => text.replace(/\s+/g, "").trim() === "红笔标记有疑问的地方。"));

    const evaluationSlideIndex = slideTexts.findIndex((text) => text.includes("五") && text.includes("评"));
    assert.ok(evaluationSlideIndex >= 0);
    assert.ok(!slideTexts[evaluationSlideIndex].includes("备用展"));
    assert.ok(!slideTexts[evaluationSlideIndex].includes("目的：强化"));

    const checkQuestionSlide = slideTexts.find((text) => text.includes("已知AB") || text.includes("AB=(2,3)"));
    assert.ok(checkQuestionSlide);
    assert.match(checkQuestionSlide, /A\.-3 B\.-2 C\.2 D\.3/);
  });
}

function testAiChunkPlanSchemaRejectsBlockIdsOnlyPayload() {
  const parsed = aiChunkPagePlanSchema.safeParse({
    slides: [
      {
        slideId: "",
        titleBlockId: "block_1",
        blockIds: ["block_1", "block_2"],
        teacherNoteIds: [],
        reason: "bad"
      }
    ],
    warnings: []
  });

  assert.equal(parsed.success, false);
}

function testAiPaginationRepairDeduplicatesChemistryPromptAndFormula() {
  const parseResult = {
    sourceType: "html" as const,
    fileName: "chemistry.html",
    title: "chemistry",
    pages: [
      {
        pageNumber: 1,
        title: "chemistry",
        blockIds: ["topic-1", "prompt-c", "formula-1", "body-2"]
      }
    ],
    blocks: [
      {
        id: "topic-1",
        sourcePage: 1,
        order: 1,
        blockKind: "title" as const,
        editableLevel: "text" as const,
        canSplit: false,
        rawText: "娴撶～閰哥殑鎬ц川",
        visibility: "student" as const,
        groupHint: "general" as const,
        headingStrength: "soft" as const,
        headingLevel: 2,
        pageBreakPolicy: "soft" as const,
        sectionBoundary: false,
        semanticRole: "topicTitle" as const,
        topicStart: true,
        taskLevel: 0,
        visualWeight: "none" as const,
        titleKind: "structural" as const
      },
      {
        id: "prompt-c",
        sourcePage: 1,
        order: 2,
        blockKind: "title" as const,
        editableLevel: "text" as const,
        canSplit: false,
        rawText: "c.娴撶～閰稿拰鏈ㄧ偔鐨勫弽搴?",
        visibility: "student" as const,
        groupHint: "general" as const,
        headingStrength: "soft" as const,
        headingLevel: 3,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "promptTitle" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const,
        titleKind: "cue" as const
      },
      {
        id: "formula-1",
        sourcePage: 1,
        order: 3,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "C+2H2SO4(娴?=鈻矯O2鈫?2SO2鈫?2H2O",
        visibility: "student" as const,
        groupHint: "general" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const,
        parentHeadingId: "prompt-c",
        formula: {
          sourceFormat: "plainText" as const,
          textFallback: "C+2H2SO4(娴?=鈻矯O2鈫?2SO2鈫?2H2O",
          displayMode: "block" as const,
          formulaType: "chemistry" as const
        }
      },
      {
        id: "body-2",
        sourcePage: 1,
        order: 4,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "鍙嶅簲涓祿纭吀琛ㄧ幇鍑哄己姘у寲鎬с€?",
        visibility: "student" as const,
        groupHint: "general" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      }
    ],
    assets: [],
    warnings: []
  };

  const aiPagePlan = {
    slides: [
      {
        slideId: "ai-1",
        titleBlockId: "topic-1",
        blockIds: ["topic-1", "prompt-c", "formula-1"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "first chemistry group"
      },
      {
        slideId: "ai-2",
        titleBlockId: "prompt-c",
        blockIds: ["formula-1", "prompt-c", "body-2"],
        teacherNoteIds: [],
        templateId: undefined,
        reason: "duplicated chemistry detail and continued"
      }
    ],
    warnings: []
  };

  const before = __planTestUtils.validateAiPagePlan(aiPagePlan as any, parseResult as any);
  assert.equal(before.valid, false);
  assert.deepEqual(before.duplicateIds.sort(), ["formula-1", "prompt-c"]);
  assert.equal(before.globalOutOfOrder, true);

  const repaired = __planTestUtils.repairAiPagePlan(aiPagePlan as any, parseResult as any);
  const after = __planTestUtils.validateAiPagePlan(repaired as any, parseResult as any);

  assert.equal(after.valid, true);
  assert.deepEqual(
    repaired.slides.map((slide) => slide.blockIds),
    [
      ["topic-1", "prompt-c", "formula-1"],
      ["body-2"]
    ]
  );
  assert.ok(repaired.warnings.some((warning) => warning.includes("duplicate student block placements")));
  assert.ok(repaired.warnings.some((warning) => warning.includes("restoring source order")));
}

async function testEvaluationHeadingsHaveDifferentLevels() {
  await withTempDir("evaluation-levels", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body><p>锛堜簲锛夆€滆瘎鈥濈幆鑺傝璁★紙10鍒嗛挓锛?/p><p>璇?锛氳嚜鐒剁晫涓～鐨勫瓨鍦ㄤ笌杞寲</p><p>瀛︾敓瀹屾垚鐭换鍔°€?/p><p>璇?锛氫笉鍚屼环鎬佸惈纭墿璐ㄧ殑杞寲</p><p>褰掔撼涓嶅悓浠锋€佷箣闂寸殑杞寲瑙勫緥銆?/p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const headings = parseResult.blocks.filter((block) => block.blockKind === "title");
    const evaluateStage = headings.find((block) => block.semanticRole === "stageTitle");
    const evaluationTopics = headings.filter((block) => block.headingLevel === 2);
    const evalOne = evaluationTopics[0];
    const evalTwo = evaluationTopics[1];
    assert.ok(evaluateStage);
    assert.ok(evalOne);
    assert.ok(evalTwo);
    assert.equal(evaluateStage.headingLevel, 1);
    assert.equal(evaluateStage.pageBreakPolicy, "hard");
    assert.equal(evalOne.headingLevel, 2);
    assert.equal(evalOne.pageBreakPolicy, "auto");
    assert.equal(evalOne.sectionBoundary, false);
    assert.equal(evalTwo.headingLevel, 2);
    assert.equal(evalTwo.pageBreakPolicy, "auto");
    assert.equal(evalTwo.sectionBoundary, false);
  });
}

async function testShortEvaluationTasksCanShareSlide() {
  await withTempDir("short-evaluation-tasks", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body><p>锛堜簲锛夆€滆瘎鈥濈幆鑺傝璁★紙10鍒嗛挓锛?/p><p>璇?锛氳嚜鐒剁晫涓～鐨勫瓨鍦ㄤ笌杞寲</p><p>瀹屾垚涓€涓煭闂銆?/p><p>璇?锛氫笉鍚屼环鎬佸惈纭墿璐ㄧ殑杞寲</p><p>鍐欏嚭涓€涓煭缁撹銆?/p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const evalOne = parseResult.blocks.find((block) => block.rawText.includes("璇?"));
    const evalTwo = parseResult.blocks.find((block) => block.rawText.includes("璇?"));
    assert.ok(evalOne);
    assert.ok(evalTwo);
    const slideIndex = plan.slides.findIndex(
      (slide) =>
        slide.placements.some((placement) => placement.blockId === evalOne.id) &&
        slide.placements.some((placement) => placement.blockId === evalTwo.id)
    );
    assert.ok(slideIndex >= 0);
  });
}

async function testLongEvaluationTaskSplitsByCapacity() {
  await withTempDir("long-evaluation-task", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body><p>锛堜簲锛夆€滆瘎鈥濈幆鑺傝璁★紙10鍒嗛挓锛?/p><p>璇?锛氳嚜鐒剁晫涓～鐨勫瓨鍦ㄤ笌杞寲</p><p>${"璇勪环浠诲姟鍐呭 ".repeat(260)}</p><p>璇?锛氫笉鍚屼环鎬佸惈纭墿璐ㄧ殑杞寲</p><p>鐭粨璁恒€?/p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const evalTwo = parseResult.blocks.find((block) => block.rawText.includes("璇?"));
    assert.ok(evalTwo);
    const evalTwoSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === evalTwo.id));
    assert.ok(evalTwoSlide);
  });
}

function biologyQuestionRepairParseResult(): any {
  return {
    sourceType: "html" as const,
    fileName: "biology.html",
    title: "biology",
    pages: [
      {
        pageNumber: 1,
        title: "biology",
        blockIds: ["stage-1", "task-1", "stem-1", "opt-a", "opt-b", "opt-c", "opt-d", "ans-1", "next-stem", "next-a", "next-b", "next-c", "next-d"]
      }
    ],
    blocks: [
      {
        id: "stage-1",
        sourcePage: 1,
        order: 1,
        blockKind: "title" as const,
        editableLevel: "text" as const,
        canSplit: false,
        rawText: "（六）“检”环节设计（5分钟）",
        visibility: "student" as const,
        groupHint: "check" as const,
        headingStrength: "strong" as const,
        headingLevel: 1,
        pageBreakPolicy: "hard" as const,
        sectionBoundary: true,
        semanticRole: "stageTitle" as const,
        topicStart: true,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      {
        id: "task-1",
        sourcePage: 1,
        order: 2,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "完成学习指导对应练习。",
        visibility: "student" as const,
        groupHint: "check" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      {
        id: "stem-1",
        sourcePage: 1,
        order: 3,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "[典例] 下列关于动物细胞培养的叙述，错误的是( )",
        visibility: "student" as const,
        groupHint: "check" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      ...(["A．甲", "B．乙", "C．丙", "D．丁"] as const).map((text, index) => ({
        id: ["opt-a", "opt-b", "opt-c", "opt-d"][index],
        sourcePage: 1,
        order: 4 + index,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: text,
        visibility: "student" as const,
        groupHint: "check" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      })),
      {
        id: "ans-1",
        sourcePage: 1,
        order: 8,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "[答案] D",
        visibility: "student" as const,
        groupHint: "general" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      {
        id: "next-stem",
        sourcePage: 1,
        order: 9,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "[典例2] 下列关于干细胞的叙述，正确的是( )",
        visibility: "student" as const,
        groupHint: "check" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      ...(["A．甲2", "B．乙2", "C．丙2", "D．丁2"] as const).map((text, index) => ({
        id: ["next-a", "next-b", "next-c", "next-d"][index],
        sourcePage: 1,
        order: 10 + index,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: text,
        visibility: "student" as const,
        groupHint: "check" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      }))
    ],
    assets: [],
    warnings: []
  };
}

type TestBlock = { id: string; order: number; blockKind: string; rawText: string; semanticRole: string };

function makeLayoutSlide(order: number, blockIds: string[], parseResult: { blocks: TestBlock[] }) {
  const blocks = parseResult.blocks.filter((block) => blockIds.includes(block.id)).sort((a, b) => a.order - b.order);
  return {
    slideId: `slide-${order}`,
    order,
    sourcePage: 1,
    title: blocks.find((block) => block.blockKind === "title")?.rawText ?? "",
    templateId: "titleThenBodyCompact" as const,
    designProfile: "classroom" as const,
    placements: blocks.map((block, index) => ({
      blockId: block.id,
      regionId: `stack_${index + 1}`,
      frame: { x: 0.07, y: 0.07 + index * 0.1, w: 0.86, h: 0.08 }
    })),
    sourceSequence: blocks.map((block) => block.id),
    placementSequence: blocks.map((block) => block.id),
    preserveReadingOrderApplied: true,
    mergeAttempted: true,
    mergeSucceeded: true,
    semanticRoles: Array.from(new Set(blocks.map((block) => block.semanticRole))),
    bodyFontPt: 24,
    visualScale: 1,
    fontConsistencyPreserved: true,
    teacherNoteIds: [],
    warnings: [],
    overflowHandled: false,
    fallbackUsed: false
  };
}

function testBiologyQuestionUnitMovesWholeQuestionToNextSlide() {
  const parseResult = biologyQuestionRepairParseResult();
  const typography = { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 };
  const slides = [
    makeLayoutSlide(1, ["stage-1", "task-1", "stem-1"], parseResult),
    makeLayoutSlide(2, ["opt-a", "opt-b", "opt-c", "opt-d", "ans-1"], parseResult)
  ];

  const repaired = __planTestUtils.repairBiologyQuestionUnitIntegrityLayoutSlides(slides as any, parseResult as any, typography, "classroom");
  assert.deepEqual(repaired[0].placementSequence, ["stage-1", "task-1"]);
  assert.deepEqual(repaired[1].placementSequence.slice(0, 5), ["stem-1", "opt-a", "opt-b", "opt-c", "opt-d"]);
}

async function testPptExportPreservesUnderlinedInlineTextRuns() {
  await withTempDir("ppt-inline-underline", async (dir) => {
    const outputPath = path.join(dir, "inline-underline.pptx");
    const parseResult = {
      sourceType: "docx" as const,
      fileName: "inline-underline.docx",
      title: "Inline Underline",
      pages: [{ pageNumber: 1, title: "Inline Underline", blockIds: ["underline-block"] }],
      blocks: [
        {
          id: "underline-block",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "培养动物细胞一般会使用__________________液体培养基。",
          rawHtml: "<p>培养动物细胞一般会使用__________________液体培养基。</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const,
          inlineSegments: [
            { kind: "text" as const, text: "培养动物细胞一般会使用" },
            { kind: "text" as const, text: "__________________", underline: true },
            { kind: "text" as const, text: "液体培养基。" }
          ]
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "biology",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "stackedReadingOrderCompact",
            designProfile: "classroom",
            placements: [{ blockId: "underline-block", regionId: "stack_1", frame: { x: 0.1, y: 0.2, w: 0.72, h: 0.16 } }],
            sourceSequence: ["underline-block"],
            placementSequence: ["underline-block"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: true,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 28, tableFontPt: 14, captionFontPt: 11 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = (await zip.file("ppt/slides/slide1.xml")?.async("string")) ?? "";
    assert.match(slideXml, /u="sng"/);
  });
}

async function testEnglishLongMixedExplanationAvoidsCompactLayout() {
  await withTempDir("english-long-mixed-explanation", async (dir) => {
    const filePath = path.join(dir, "english-long-mixed.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>2.重点句子</p>
        <p>That's what Roots & Shoots is all about: the value and importance of each individual. Jane Goodall believes that the most important thing is that: "Every individual matters. Every individual has a role to play. Every individual makes a difference."</p>
        <p>翻译：这就是“根与芽”的全部意义：每个个体的价值和重要性。珍・古道尔认为最重要的一点是：“每个个体都很重要。每个个体都能发挥作用。每个个体都能带来改变。”</p>
        <p>第一句：That's what...（表语从句），冒号后解释“全部意义”。</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-long-mixed.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({
      parseResult,
      request: { ...mockRequest(), subject: "english" as const, englishLessonType: "vocabulary" as const, layoutModel: "mock" },
      logger: new TaskLogger()
    });

    assert.ok(plan.slides.length >= 1);
    const contentSlide = plan.slides.find((slide) =>
      slide.placements.some((placement) => {
        const block = parseResult.blocks.find((item) => item.id === placement.blockId);
        return block?.rawText.includes("Roots & Shoots");
      })
    );
    assert.ok(contentSlide);
    assert.notEqual(contentSlide.templateId, "stackedReadingOrderCompact");
  });
}

async function testEnglishShellAbsorptionDoesNotStealBodyInstructions() {
  await withTempDir("english-shell-absorption-body-guard", async (dir) => {
    const filePath = path.join(dir, "english-shell-absorption-body-guard.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>二：“思”环节设计：</p>
        <p>导思（3min）：</p>
        <p>1.阅读P115Lesson1单词，勾画并背记重点单词和短语并写出汉语意思；</p>
        <p>2.词汇的应用，用单词简单造句；</p>
        <p>3.阅读P31课文，画出重点单词和短语并识记</p>
        <p>4.学生画出自己有疑问的单词、短语和句子</p>
        <p>（PPT展示词变形的学法指导）</p>
        <p>【导学流程】</p>
        <p>一.基础感知</p>
        <p>I. 词汇变形</p>
        <p>1.root→roots （复数）</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-shell-absorption-body-guard.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({
      parseResult,
      request: { ...mockRequest(), subject: "english" as const, englishLessonType: "vocabulary" as const, layoutModel: "mock" },
      logger: new TaskLogger()
    });

    const thoughtSlide = plan.slides.find((slide) =>
      slide.placements.some((placement) => {
        const block = parseResult.blocks.find((item) => item.id === placement.blockId);
        return block?.rawText.includes("导思（3min）");
      })
    );
    assert.ok(thoughtSlide);

    const thoughtTexts = thoughtSlide.placements
      .map((placement) => parseResult.blocks.find((item) => item.id === placement.blockId)?.rawText ?? "")
      .join("\n");

    assert.match(thoughtTexts, /1\.阅读P115Lesson1单词/);
    assert.match(thoughtTexts, /2\.词汇的应用/);
    assert.match(thoughtTexts, /3\.阅读P31课文/);
    assert.match(thoughtTexts, /4\.学生画出自己有疑问的单词/);
    assert.doesNotMatch(thoughtTexts, /【导学流程】/);
  });
}

async function testEnglishPracticeCueLinesStayBodyInsteadOfPromptTitles() {
  await withTempDir("english-practice-cue-body-lines", async (dir) => {
    const filePath = path.join(dir, "english-practice-cue.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>② 【翻译】</p>
        <p>1. She was deeply involved in the community activities.</p>
        <p>2. 这份工作需要经常出差。</p>
        <p>firm (adj. 实的；稳固的)</p>
        <p>① We need a ______ commitment to protect the environment.</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-practice-cue.html", taskDir: dir });
    const cue = parseResult.blocks.find((block) => block.rawText.includes("【翻译】"));
    const vocabLine = parseResult.blocks.find((block) => block.rawText.startsWith("firm "));

    assert.ok(cue);
    assert.ok(vocabLine);
    assert.equal(cue.blockKind, "paragraph");
    assert.equal(cue.semanticRole, "bodyText");
    assert.equal(vocabLine.blockKind, "paragraph");
    assert.equal(vocabLine.semanticRole, "bodyText");
  });
}

async function testEnglishAdditionalCueLinesStayBodyInsteadOfPromptTitles() {
  await withTempDir("english-additional-cue-body-lines", async (dir) => {
    const filePath = path.join(dir, "english-additional-cue.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>2. 【翻译】</p>
        <p>answers:</p>
        <p>organiser (n. 组织者)</p>
        <p>IV. summary</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-additional-cue.html", taskDir: dir });
    const translationCue = parseResult.blocks.find((block) => block.rawText.includes("【翻译】"));
    const answerCue = parseResult.blocks.find((block) => block.rawText.toLowerCase().startsWith("answers"));
    const vocabCue = parseResult.blocks.find((block) => block.rawText.startsWith("organiser "));

    assert.ok(translationCue);
    assert.ok(answerCue);
    assert.ok(vocabCue);
    assert.equal(translationCue.blockKind, "paragraph");
    assert.equal(translationCue.semanticRole, "bodyText");
    assert.equal(answerCue.blockKind, "paragraph");
    assert.equal(answerCue.semanticRole, "bodyText");
    assert.equal(vocabCue.blockKind, "paragraph");
    assert.equal(vocabCue.semanticRole, "bodyText");
  });
}

async function testEnglishNumberedVocabularyEntriesStayBodyInsteadOfTopicTitles() {
  await withTempDir("english-numbered-vocabulary-entries", async (dir) => {
    const filePath = path.join(dir, "english-numbered-vocabulary-entries.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>6．*unionn.联合会</p>
        <p>17．headstonen.墓碑</p>
        <p>20．work through 调整(情绪)</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-numbered-vocabulary-entries.html", taskDir: dir });
    const unionLine = parseResult.blocks.find((block) => block.rawText.includes("*union"));
    const headstoneLine = parseResult.blocks.find((block) => block.rawText.includes("headstone"));
    const workThroughLine = parseResult.blocks.find((block) => block.rawText.includes("work through"));

    assert.ok(unionLine);
    assert.ok(headstoneLine);
    assert.ok(workThroughLine);
    assert.equal(unionLine.blockKind, "paragraph");
    assert.equal(unionLine.semanticRole, "bodyText");
    assert.equal(headstoneLine.blockKind, "paragraph");
    assert.equal(headstoneLine.semanticRole, "bodyText");
    assert.equal(workThroughLine.blockKind, "paragraph");
    assert.equal(workThroughLine.semanticRole, "bodyText");
  });
}

async function testEnglishVocabularyListDoesNotSplitOnMisclassifiedEntries() {
  await withTempDir("english-vocabulary-list-no-false-split", async (dir) => {
    const filePath = path.join(dir, "english-vocabulary-list-no-false-split.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>2．foundern.创办人，创始者</p>
        <p>3．profitn.盈利，利润</p>
        <p>4．pmn.下午</p>
        <p>5．organisern.组织者，安排者</p>
        <p>6．*unionn.联合会</p>
        <p>7．contentedadj.满意的；满足的</p>
        <p>8．occurvi.发生</p>
        <p>9．make sb's dream come true(使)某人梦想成真</p>
        <p>10．agriculturen.农业</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-vocabulary-list-no-false-split.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({
      parseResult,
      request: { ...mockRequest(), subject: "english" as const, englishLessonType: "vocabulary" as const, layoutModel: "mock" },
      logger: new TaskLogger()
    });

    assert.equal(plan.slides.length, 1);
    const slideTexts = plan.slides[0].placements.map((placement) => parseResult.blocks.find((item) => item.id === placement.blockId)?.rawText ?? "");
    assert.ok(slideTexts.some((text) => text.includes("*union")));
    assert.ok(slideTexts.some((text) => text.includes("agriculture")));
  });
}

async function testEnglishThoughtIntroKeepsFourStepsOnSameSlideWhenTheyFit() {
  await withTempDir("english-thought-intro-four-steps", async (dir) => {
    const filePath = path.join(dir, "english-thought-intro-four-steps.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>二：“思”环节设计：</p>
        <p>导思（3min）：</p>
        <p>1.阅读P115Lesson1单词，勾画并背记重点单词和短语并写出汉语意思；</p>
        <p>2.词汇的应用，用单词简单造句；</p>
        <p>3.阅读P31课文，画出重点单词和短语并识记</p>
        <p>4.学生画出自己有疑问的单词、短语和句子</p>
        <p>（PPT展示词变形的学法指导）</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-thought-intro-four-steps.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({
      parseResult,
      request: { ...mockRequest(), subject: "english" as const, englishLessonType: "vocabulary" as const, layoutModel: "mock" },
      logger: new TaskLogger()
    });

    const thoughtSlide = plan.slides.find((slide) =>
      slide.placements.some((placement) => {
        const block = parseResult.blocks.find((item) => item.id === placement.blockId);
        return block?.rawText.includes("导思（3min）");
      })
    );
    assert.ok(thoughtSlide);
    const thoughtTexts = thoughtSlide.placements.map((placement) => parseResult.blocks.find((item) => item.id === placement.blockId)?.rawText ?? "");
    assert.ok(thoughtTexts.some((text) => text.includes("3.阅读P31课文")));
    assert.ok(thoughtTexts.some((text) => text.includes("4.学生画出自己有疑问的单词")));
  });
}

async function testEnglishTitleShellPullsBodyBackIntoSameSlide() {
  await withTempDir("english-title-shell-pulls-body-back", async (dir) => {
    const filePath = path.join(dir, "english-title-shell-pulls-body-back.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>【导学流程】</p>
        <p>一.基础感知</p>
        <p>I. 词汇变形</p>
        <p>1 founder (n. 创办人)</p>
        <p>2 organiser (n. 组织者)</p>
        <p>3 occur (vi. 发生)</p>
        <p>4 agriculture (n. 农业)</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-title-shell-pulls-body-back.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({
      parseResult,
      request: { ...mockRequest(), subject: "english" as const, englishLessonType: "vocabulary" as const, layoutModel: "mock" },
      logger: new TaskLogger()
    });

    const shellSlide = plan.slides.find((slide) =>
      slide.placements.some((placement) => {
        const block = parseResult.blocks.find((item) => item.id === placement.blockId);
        return block?.rawText.includes("I. 词汇变形");
      })
    );
    assert.ok(shellSlide);
    const slideTexts = shellSlide.placements.map((placement) => parseResult.blocks.find((item) => item.id === placement.blockId)?.rawText ?? "");
    assert.ok(slideTexts.some((text) => text.includes("founder")));
    assert.ok(slideTexts.some((text) => text.includes("organiser")));
  });
}

async function testEnglishTailFragmentGetsRecoveredOrBalanced() {
  await withTempDir("english-tail-fragment-recovery", async (dir) => {
    const filePath = path.join(dir, "english-tail-fragment-recovery.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>II. 语境运用</p>
        <p>① We need a firm commitment to protect the environment.</p>
        <p>② 【翻译】</p>
        <p>1. She was deeply involved in the community activities.</p>
        <p>2. 这份工作需要经常出差。</p>
        <p>答案及解析：</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-tail-fragment-recovery.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({
      parseResult,
      request: { ...mockRequest(), subject: "english" as const, englishLessonType: "vocabulary" as const, layoutModel: "mock" },
      logger: new TaskLogger()
    });

    const practiceSlides = plan.slides.filter((slide) =>
      slide.placements.some((placement) => {
        const block = parseResult.blocks.find((item) => item.id === placement.blockId);
        return block?.rawText.includes("语境运用") || block?.rawText.includes("firm commitment") || block?.rawText.includes("答案及解析");
      })
    );

    assert.ok(practiceSlides.length <= 2);
    const sparseTail = practiceSlides[practiceSlides.length - 1];
    assert.ok(sparseTail);
    assert.ok(sparseTail.placements.length >= 2 || practiceSlides.length === 1);
  });
}

async function testEnglishLongSentenceAnalysisDoesNotRecompactIntoSingleSlide() {
  await withTempDir("english-long-sentence-analysis-no-recompact", async (dir) => {
    const filePath = path.join(dir, "english-long-sentence-analysis.html");
    await writeFile(
      filePath,
      `<html><body>
        <p>2.重点句子</p>
        <p>That's what Roots & Shoots is all about: the value and importance of each individual. Jane Goodall believes that the most important thing is that: "Every individual matters. Every individual has a role to play. Every individual makes a difference. You get to choose: Do you want to be a person who makes the world a better place for people, animals and the environment? Do you want to make a Roots & Shoots rooted in everyone's heart? Do you want to be a part of a community for a shared future?"</p>
        <p>翻译：这就是“根与芽”的全部意义：每个个体的价值和重要性。珍・古道尔认为最重要的一点是：“每个个体都很重要。每个个体都能发挥作用。每个个体都能带来改变。你可以选择：你想成为一个让世界对人类、动物和环境变得更美好的人吗？你想让“根与芽”的理念根植于每个人心中吗？你想成为一个为共同未来而努力的社区的一员吗？”</p>
        <p>句子成分与结构：</p>
        <p>第一句：That's what...（表语从句），冒号后解释“全部意义”。</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "english-long-sentence-analysis.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({
      parseResult,
      request: { ...mockRequest(), subject: "english" as const, englishLessonType: "vocabulary" as const, layoutModel: "mock" },
      logger: new TaskLogger()
    });

    const sentenceSlides = plan.slides.filter((slide) =>
      slide.placements.some((placement) => {
        const block = parseResult.blocks.find((item) => item.id === placement.blockId);
        return block?.rawText.includes("Roots & Shoots") || block?.rawText.includes("句子成分与结构");
      })
    );
    assert.ok(sentenceSlides.length >= 2);
  });
}

async function testBiologyExportDropsSuspiciousFullSentenceUnderlineButKeepsBlank() {
  await withTempDir("biology-suspicious-underline", async (dir) => {
    const outputPath = path.join(dir, "biology-suspicious-underline.pptx");
    const parseResult = {
      sourceType: "docx" as const,
      fileName: "biology-suspicious-underline.docx",
      title: "Biology Suspicious Underline",
      pages: [{ pageNumber: 1, title: "Biology Suspicious Underline", blockIds: ["bio-1", "bio-2"] }],
      blocks: [
        {
          id: "bio-1",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "1.动物细胞培养指从动物体内取出相关的组织，涉及的细胞分裂为有丝分裂。",
          rawHtml: "<p>1.动物细胞培养指从动物体内取出相关的组织，涉及的细胞分裂为有丝分裂。</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const,
          inlineSegments: [
            { kind: "text" as const, text: "1.动物细胞培养指从动物体内取出相关的组织，", underline: true },
            { kind: "text" as const, text: "涉及的细胞分裂为", underline: true },
            { kind: "text" as const, text: "有丝分裂", underline: true },
            { kind: "text" as const, text: "。", underline: true }
          ]
        },
        {
          id: "bio-2",
          sourcePage: 1,
          order: 2,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "2.培养动物细胞一般会使用__________________液体培养基，也称为培养液。",
          rawHtml: "<p>2.培养动物细胞一般会使用__________________液体培养基，也称为培养液。</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const,
          inlineSegments: [
            { kind: "text" as const, text: "2.培养动物细胞一般会使用", underline: true },
            { kind: "text" as const, text: "__________________液体培养基", underline: true },
            { kind: "text" as const, text: "，也称为培养液。", underline: true }
          ]
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "biology",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "stackedReadingOrderCompact",
            designProfile: "classroom",
            placements: [
              { blockId: "bio-1", regionId: "stack_1", frame: { x: 0.1, y: 0.2, w: 0.72, h: 0.16 } },
              { blockId: "bio-2", regionId: "stack_2", frame: { x: 0.1, y: 0.42, w: 0.72, h: 0.16 } }
            ],
            sourceSequence: ["bio-1", "bio-2"],
            placementSequence: ["bio-1", "bio-2"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: true,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 28, tableFontPt: 14, captionFontPt: 11 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = (await zip.file("ppt/slides/slide1.xml")?.async("string")) ?? "";
    const underlineCount = (slideXml.match(/u="sng"/g) || []).length;
    assert.equal(underlineCount, 4);
    assert.match(slideXml, /__________________/);
  });
}

async function testBiologyPlainTextChemicalFormulaUsesSubscriptRuns() {
  await withTempDir("biology-plain-formula", async (dir) => {
    const outputPath = path.join(dir, "biology-plain-formula.pptx");
    const parseResult = {
      sourceType: "docx" as const,
      fileName: "biology-plain-formula.docx",
      title: "Biology Plain Formula",
      pages: [{ pageNumber: 1, title: "Biology Plain Formula", blockIds: ["bio-formula"] }],
      blocks: [
        {
          id: "bio-formula",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "将动物细胞置于含有95%空气和5%CO2的混合气体的CO2培养箱中进行培养。",
          rawHtml: "<p>将动物细胞置于含有95%空气和5%CO2的混合气体的CO2培养箱中进行培养。</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "biology",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "stackedReadingOrderCompact",
            designProfile: "classroom",
            placements: [{ blockId: "bio-formula", regionId: "stack_1", frame: { x: 0.1, y: 0.2, w: 0.72, h: 0.16 } }],
            sourceSequence: ["bio-formula"],
            placementSequence: ["bio-formula"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: true,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 28, tableFontPt: 14, captionFontPt: 11 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = (await zip.file("ppt/slides/slide1.xml")?.async("string")) ?? "";
    assert.match(slideXml, /baseline="-\d+"/);
  });
}

async function testBiologySuspiciousUnderlinedFormulaSentenceStillUsesSubscriptRuns() {
  await withTempDir("biology-underlined-formula", async (dir) => {
    const outputPath = path.join(dir, "biology-underlined-formula.pptx");
    const parseResult = {
      sourceType: "docx" as const,
      fileName: "biology-underlined-formula.docx",
      title: "Biology Underlined Formula",
      pages: [{ pageNumber: 1, title: "Biology Underlined Formula", blockIds: ["bio-formula-underline"] }],
      blocks: [
        {
          id: "bio-formula-underline",
          sourcePage: 1,
          order: 1,
          blockKind: "paragraph" as const,
          editableLevel: "text" as const,
          canSplit: false,
          rawText: "将动物细胞置于含有95%空气和5%CO2的混合气体的CO2培养箱中进行培养。",
          rawHtml: "<p>将动物细胞置于含有95%空气和5%CO2的混合气体的CO2培养箱中进行培养。</p>",
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "bodyText" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "none" as const,
          visibility: "student" as const,
          groupHint: "general" as const,
          inlineSegments: [
            { kind: "text" as const, text: "将动物细胞置于含有", underline: true },
            { kind: "text" as const, text: "95%空气", underline: true },
            { kind: "text" as const, text: "和", underline: true },
            { kind: "text" as const, text: "5%CO2", underline: true },
            { kind: "text" as const, text: "的混合气体的", underline: true },
            { kind: "text" as const, text: "CO2培养箱", underline: true },
            { kind: "text" as const, text: "中进行培养。", underline: true }
          ]
        }
      ],
      assets: [],
      warnings: []
    };

    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "biology",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        slides: [
          {
            slideId: "slide-1",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "stackedReadingOrderCompact",
            designProfile: "classroom",
            placements: [{ blockId: "bio-formula-underline", regionId: "stack_1", frame: { x: 0.1, y: 0.2, w: 0.72, h: 0.16 } }],
            sourceSequence: ["bio-formula-underline"],
            placementSequence: ["bio-formula-underline"],
            preserveReadingOrderApplied: true,
            mergeAttempted: false,
            mergeSucceeded: true,
            semanticRoles: ["bodyText" as const],
            bodyFontPt: 18,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 18, titleFontPt: 28, tableFontPt: 14, captionFontPt: 11 },
        mergeStats: { attempted: 0, succeeded: 0, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slideXml = (await zip.file("ppt/slides/slide1.xml")?.async("string")) ?? "";
    assert.match(slideXml, /baseline="-\d+"/);
  });
}

function testBiologyQuestionUnitDoesNotPullParagraphPrefixWhenStemCanMoveAlone() {
  const parseResult = biologyQuestionRepairParseResult();
  const typography = { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 };
  const slides = [
    makeLayoutSlide(1, ["stage-1", "task-1", "stem-1"], parseResult),
    makeLayoutSlide(2, ["opt-a", "opt-b", "opt-c", "opt-d"], parseResult)
  ];

  const repaired = __planTestUtils.repairBiologyQuestionUnitIntegrityLayoutSlides(slides as any, parseResult as any, typography, "classroom");
  assert.deepEqual(repaired[0].placementSequence, ["stage-1", "task-1"]);
  assert.deepEqual(repaired[1].placementSequence.slice(0, 5), ["stem-1", "opt-a", "opt-b", "opt-c", "opt-d"]);
}

function testBiologyQuestionUnitKeepsStemVisualAndOptionsTogetherWhenNewSlideFits() {
  const parseResult = biologyQuestionRepairParseResult();
  parseResult.blocks.splice(
    3,
    0,
    {
      id: "img-1",
      sourcePage: 1,
      order: 4,
      blockKind: "image" as const,
      editableLevel: "bitmap" as const,
      canSplit: false,
      rawText: "",
      visibility: "student" as const,
      groupHint: "visual" as const,
      headingStrength: "none" as const,
      headingLevel: 0,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "visual" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "medium" as const,
      assetId: "asset-1"
    } as any
  );
  for (const block of parseResult.blocks) {
    if (["opt-a", "opt-b", "opt-c", "opt-d", "ans-1", "next-stem", "next-a", "next-b", "next-c", "next-d"].includes(block.id)) {
      block.order += 1;
    }
  }
  parseResult.pages[0].blockIds.splice(3, 0, "img-1");
  (parseResult.assets as any[]).push({ id: "asset-1", kind: "image", sourcePage: 1, mimeType: "image/png", title: "" });
  const typography = { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 };
  const slides = [
    makeLayoutSlide(1, ["stage-1", "task-1", "stem-1"], parseResult),
    makeLayoutSlide(2, ["img-1", "opt-a", "opt-b", "opt-c", "opt-d"], parseResult)
  ];

  const repaired = __planTestUtils.repairBiologyQuestionUnitIntegrityLayoutSlides(slides as any, parseResult as any, typography, "classroom");
  assert.deepEqual(repaired[1].placementSequence.slice(0, 6), ["stem-1", "img-1", "opt-a", "opt-b", "opt-c", "opt-d"]);
}

function testBiologyQuestionUnitDoesNotForceMoveWhenWholeQuestionStillWouldNotFit() {
  const parseResult = biologyQuestionRepairParseResult();
  const veryLongOptions = parseResult.blocks.map((block: any) =>
    ["opt-a", "opt-b", "opt-c", "opt-d"].includes(block.id)
      ? { ...block, rawText: `${block.rawText}${" 很长内容".repeat(120)}` }
      : block
  );
  const longParseResult = { ...parseResult, blocks: veryLongOptions };
  const typography = { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 };
  const slides = [
    makeLayoutSlide(1, ["stage-1", "task-1", "stem-1"], longParseResult),
    makeLayoutSlide(2, ["opt-a", "opt-b"], longParseResult),
    makeLayoutSlide(3, ["opt-c", "opt-d", "ans-1"], longParseResult)
  ];

  const repaired = __planTestUtils.repairBiologyQuestionUnitIntegrityLayoutSlides(slides as any, longParseResult as any, typography, "classroom");
  assert.deepEqual(repaired[0].placementSequence, ["stage-1", "task-1", "stem-1"]);
  assert.deepEqual(repaired[1].placementSequence, ["opt-a", "opt-b"]);
  assert.deepEqual(repaired[2].placementSequence, ["opt-c", "opt-d", "ans-1"]);
}

function testBiologyQuestionUnitRemovesTrailingDuplicateOptionSlideAfterThreeSlideRepair() {
  const parseResult = biologyQuestionRepairParseResult();
  parseResult.blocks.splice(
    3,
    0,
    {
      id: "img-1",
      sourcePage: 1,
      order: 4,
      blockKind: "image" as const,
      editableLevel: "bitmap" as const,
      canSplit: false,
      rawText: "",
      visibility: "student" as const,
      groupHint: "visual" as const,
      headingStrength: "none" as const,
      headingLevel: 0,
      pageBreakPolicy: "auto" as const,
      sectionBoundary: false,
      semanticRole: "visual" as const,
      topicStart: false,
      taskLevel: 0,
      visualWeight: "medium" as const,
      assetId: "asset-1"
    } as any
  );
  for (const block of parseResult.blocks) {
    if (["opt-a", "opt-b", "opt-c", "opt-d", "ans-1", "next-stem", "next-a", "next-b", "next-c", "next-d"].includes(block.id)) {
      block.order += 1;
    }
  }
  parseResult.pages[0].blockIds.splice(3, 0, "img-1");
  (parseResult.assets as any[]).push({ id: "asset-1", kind: "image", sourcePage: 1, mimeType: "image/png", title: "" });

  const typography = { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 };
  const slides = [
    makeLayoutSlide(1, ["stage-1", "task-1"], parseResult),
    makeLayoutSlide(2, ["stem-1"], parseResult),
    makeLayoutSlide(3, ["img-1", "opt-a", "opt-b", "opt-c", "opt-d"], parseResult),
    makeLayoutSlide(4, ["opt-b", "opt-c", "opt-d"], parseResult)
  ];

  const repaired = __planTestUtils.repairBiologyQuestionUnitIntegrityLayoutSlides(slides as any, parseResult as any, typography, "classroom");
  assert.equal(repaired.length, 3);
  assert.deepEqual(repaired[1].placementSequence.slice(0, 6), ["stem-1", "img-1", "opt-a", "opt-b", "opt-c", "opt-d"]);
  const duplicateOptionIds = repaired.flatMap((slide: any) => slide.placementSequence).filter((id: string) => ["opt-b", "opt-c", "opt-d"].includes(id));
  assert.equal(duplicateOptionIds.length, 3);
}

function testBiologyQuestionTailMergesAnalysisAndAnswerWhenTheyFit() {
  const parseResult = biologyQuestionRepairParseResult();
  const typography = { bodyFontPt: 24, titleFontPt: 30, tableFontPt: 21, captionFontPt: 18 };
  const slides = [
    makeLayoutSlide(1, ["u-stem"], {
      blocks: [
        {
          id: "u-stem",
          order: 1,
          blockKind: "paragraph",
          rawText: "[典例] 下列关于动物细胞培养的叙述，错误的是( )",
          semanticRole: "bodyText"
        }
      ]
    } as any),
    makeLayoutSlide(2, ["u-analysis"], {
      blocks: [
        {
          id: "u-analysis",
          order: 2,
          blockKind: "paragraph",
          rawText: "[解析] 取小鼠的皮肤组织应在无菌条件下进行，A正确；B正确；C正确；D错误。",
          semanticRole: "bodyText"
        }
      ]
    } as any),
    makeLayoutSlide(3, ["u-answer"], {
      blocks: [
        {
          id: "u-answer",
          order: 3,
          blockKind: "paragraph",
          rawText: "[答案] D",
          semanticRole: "bodyText"
        }
      ]
    } as any)
  ];

  const mergedParseResult = {
    ...parseResult,
    blocks: [
      ...parseResult.blocks.filter((block: any) => !["stage-1", "task-1", "stem-1", "opt-a", "opt-b", "opt-c", "opt-d", "ans-1", "next-stem", "next-a", "next-b", "next-c", "next-d"].includes(block.id)),
      {
        id: "u-stem",
        sourcePage: 1,
        order: 1,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "[典例] 下列关于动物细胞培养的叙述，错误的是( )",
        visibility: "student" as const,
        groupHint: "check" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      {
        id: "u-analysis",
        sourcePage: 1,
        order: 2,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "[解析] 取小鼠的皮肤组织应在无菌条件下进行，A正确；B正确；C正确；D错误。",
        visibility: "student" as const,
        groupHint: "check" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      },
      {
        id: "u-answer",
        sourcePage: 1,
        order: 3,
        blockKind: "paragraph" as const,
        editableLevel: "text" as const,
        canSplit: true,
        rawText: "[答案] D",
        visibility: "student" as const,
        groupHint: "check" as const,
        headingStrength: "none" as const,
        headingLevel: 0,
        pageBreakPolicy: "auto" as const,
        sectionBoundary: false,
        semanticRole: "bodyText" as const,
        topicStart: false,
        taskLevel: 0,
        visualWeight: "none" as const
      }
    ]
  };

  const repaired = __planTestUtils.repairBiologyQuestionUnitIntegrityLayoutSlides(slides as any, mergedParseResult as any, typography, "classroom");
  assert.equal(repaired.length, 2);
  assert.deepEqual(repaired[1].placementSequence, ["u-analysis", "u-answer"]);
}

async function testPptExportKeepsImageAspectRatio() {
  await withTempDir("image-aspect-export", async (dir) => {
    const imagePath = path.join(dir, "wide.svg");
    await writeFile(
      imagePath,
      `<svg xmlns="http://www.w3.org/2000/svg" width="800" height="200"><rect width="800" height="200" fill="white"/><rect x="10" y="10" width="780" height="180" fill="none" stroke="black"/></svg>`,
      "utf8"
    );

    const parseResult = {
      sourceType: "html" as const,
      fileName: "wide.html",
      title: "Wide",
      pages: [{ pageNumber: 1, title: "Wide", blockIds: ["image-block"] }],
      blocks: [
        {
          id: "image-block",
          sourcePage: 1,
          order: 1,
          blockKind: "image" as const,
          editableLevel: "bitmap" as const,
          canSplit: false,
          rawText: "wide image",
          visibility: "student" as const,
          groupHint: "visual" as const,
          headingStrength: "none" as const,
          headingLevel: 0,
          pageBreakPolicy: "auto" as const,
          sectionBoundary: false,
          semanticRole: "visual" as const,
          topicStart: false,
          taskLevel: 0,
          visualWeight: "medium" as const,
          assetId: "asset-wide"
        }
      ],
      assets: [
        {
          id: "asset-wide",
          kind: "image" as const,
          sourcePage: 1,
          absolutePath: imagePath,
          mimeType: "image/svg+xml",
          width: 800,
          height: 200,
          title: "wide"
        }
      ],
      warnings: []
    };
    const outputPath = path.join(dir, "out.pptx");
    await exportLayoutPlanToPptx({
      parseResult,
      layoutPlan: {
        subject: "chemistry",
        designProfile: "classroom",
        paginationSource: "deterministic",
        aiPaginationAccepted: false,
        aiPaginationFallbackReason: "mock_model",
        slides: [
          {
            slideId: "slide-test",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "visualOnlyPage",
            designProfile: "classroom",
            placements: [{ blockId: "image-block", regionId: "image", frame: { x: 0.1, y: 0.1, w: 0.8, h: 0.7 } }],
            sourceSequence: ["image-block"],
            placementSequence: ["image-block"],
            preserveReadingOrderApplied: true,
            mergeAttempted: true,
            mergeSucceeded: true,
            semanticRoles: ["visual" as const],
            bodyFontPt: 12,
            visualScale: 1,
            fontConsistencyPreserved: true,
            teacherNoteIds: [],
            warnings: [],
            overflowHandled: false,
            fallbackUsed: false
          }
        ],
        typography: { bodyFontPt: 12, titleFontPt: 22, tableFontPt: 12, captionFontPt: 11 },
        mergeStats: { attempted: 1, succeeded: 1, splitDueToFontFloor: 0, splitDueToVisualMinSize: 0, splitDueToTrueOverflow: 0 },
        warnings: [],
        overflowHandled: false,
        fallbackUsed: false
      },
      outputPath
    });

    const content = await readFile(outputPath);
    assert.ok(content.length > 0);
  });
}

function testChemistryReactionParserSupportsConditions() {
  const reaction = parseChemistryReactionLine("2SO2 + O2 heat catalyst -> 2SO3");
  assert.ok(reaction);
  assert.equal(reaction.reactants, "2SO2 + O2");
  assert.equal(reaction.arrowType, "->");
  assert.equal(reaction.products, "2SO3");
  assert.deepEqual(reaction.conditionsTop, ["heat", "catalyst"]);
}

function testChemistryReactionParserSupportsReversibleArrowAndCatalystFormula() {
  const reaction = parseChemistryReactionLine("2H2O2 MnO2 <-> 2H2O + O2");
  assert.ok(reaction);
  assert.equal(reaction.arrowType, "<->");
  assert.deepEqual(reaction.conditionsTop, ["MnO2"]);
}

function testChemistryReactionParserDoesNotMisclassifyExplanatorySentence() {
  const reaction = parseChemistryReactionLine("Please analyze how 2SO2 + O2 generates 2SO3 under heat.");
  assert.equal(reaction, undefined);
}

function testNormalizeReactionTextNormalizesArrows() {
  assert.equal(normalizeReactionText("2SO2 + O2 => 2SO3"), "2SO2 + O2 -> 2SO3");
  assert.equal(normalizeReactionText("SO2 <-> SO3"), "SO2 <-> SO3");
}

function testBuildChemistryRunsKeepsSubscriptAndCharge() {
  const runs = buildChemistryTextRuns("SO4^2- Ag+");
  assert.ok(runs.some((run) => run.text === "4" && run.options?.subscript));
  assert.ok(runs.some((run) => run.text?.includes("+") || run.text?.includes("-")));
}

function testContentFrameShrinksForShortBodyText() {
  const placementFrame = __testUtils.scaleFrame({ x: 0.07, y: 0.2, w: 0.86, h: 0.22 });
  const contentFrame = __testUtils.computeTextContentFrame("鍙湁涓€琛屽瓧", placementFrame, {
    isTitle: false,
    isSubTitle: false,
    designProfile: "classroom",
    fontSize: 18,
    margin: 0.05,
    chemistryMode: false,
    regionId: "stack_1"
  });
  assert.ok(contentFrame.h < placementFrame.h);
  assert.ok(contentFrame.h <= 0.45);
}

function testContentFrameGrowsForLongerBodyText() {
  const placementFrame = __testUtils.scaleFrame({ x: 0.07, y: 0.2, w: 0.86, h: 0.32 });
  const shortFrame = __testUtils.computeTextContentFrame("绠€鐭枃鏈?", placementFrame, {
    isTitle: false,
    isSubTitle: false,
    designProfile: "classroom",
    fontSize: 18,
    margin: 0.05,
    chemistryMode: false,
    regionId: "stack_2"
  });
  const longFrame = __testUtils.computeTextContentFrame(
    "杩欎竴娈垫枃鏈細鏇撮暱涓€浜涳紝鐢ㄦ潵妯℃嫙瀵煎嚭鍒?PPT 鏃舵牴鎹瓧鏁板拰瀹藉害鑷姩鎹㈣涔嬪悗锛屾枃鏈楂樺害搴旇姣旂煭鏂囨湰鏇撮珮銆?",
    placementFrame,
    {
      isTitle: false,
      isSubTitle: false,
      designProfile: "classroom",
      fontSize: 18,
      margin: 0.05,
      chemistryMode: false,
      regionId: "stack_2"
    }
  );
  assert.ok(longFrame.h > shortFrame.h);
  assert.ok(longFrame.h <= placementFrame.h);
}

function testContentFrameGrowsForMixedEnglishChineseText() {
  const placementFrame = __testUtils.scaleFrame({ x: 0.07, y: 0.2, w: 0.86, h: 0.5 });
  const shorterChineseFrame = __testUtils.computeTextContentFrame("句子成分与结构：", placementFrame, {
    isTitle: false,
    isSubTitle: false,
    designProfile: "classroom",
    fontSize: 24,
    margin: 0.05,
    chemistryMode: false,
    regionId: "stack_3"
  });
  const mixedFrame = __testUtils.computeTextContentFrame(
    "That's what Roots & Shoots is all about: the value and importance of each individual. Jane Goodall believes that the most important thing is that: 每个个体都很重要，每个个体都能发挥作用。",
    placementFrame,
    {
      isTitle: false,
      isSubTitle: false,
      designProfile: "classroom",
      fontSize: 24,
      margin: 0.05,
      chemistryMode: false,
      regionId: "stack_3"
    }
  );
  assert.ok(mixedFrame.h > shorterChineseFrame.h);
  assert.ok(mixedFrame.h > 1.2);
  assert.ok(mixedFrame.h <= placementFrame.h);
}

function testCardFrameTracksShrunkenContentFrame() {
  const placementFrame = __testUtils.scaleFrame({ x: 0.55, y: 0.24, w: 0.36, h: 0.16 });
  const contentFrame = __testUtils.computeTextContentFrame("浠诲姟", placementFrame, {
    isTitle: false,
    isSubTitle: false,
    designProfile: "classroom",
    fontSize: 18,
    margin: 0.05,
    chemistryMode: false,
    regionId: "practice_prompt_1"
  });
  const cardFrame = __testUtils.computeCardFrame(placementFrame, contentFrame);
  assert.ok(cardFrame.h < placementFrame.h);
  assert.ok(cardFrame.h > contentFrame.h);
}

function testChemistryReactionHeightIncludesConditionBand() {
  const reactionHeight = __testUtils.estimateChemistryReactionTextHeight("2SO2 + O2 heat catalyst -> 2SO3", 6, 18);
  const plainHeight = __testUtils.estimateRenderedTextHeight("2SO2 + O2 -> 2SO3", 6, 18, {
    isTitle: false,
    isSubTitle: false,
    chemistryMode: false
  });
  assert.ok(reactionHeight > plainHeight);
}

function testChemistryContentFrameShrinksForSingleLineFormula() {
  const placementFrame = __testUtils.scaleFrame({ x: 0.07, y: 0.1, w: 0.34, h: 0.22 });
  const chemistryFrame = __testUtils.computeTextContentFrame("2SO2 + O2 heat catalyst -> 2SO3", placementFrame, {
    isTitle: false,
    isSubTitle: false,
    designProfile: "classroom",
    fontSize: 18,
    margin: 0.05,
    chemistryMode: true,
    regionId: "stack_1"
  });
  const regularFrame = __testUtils.computeTextContentFrame("2SO2 + O2 heat catalyst -> 2SO3", placementFrame, {
    isTitle: false,
    isSubTitle: false,
    designProfile: "classroom",
    fontSize: 18,
    margin: 0.05,
    chemistryMode: false,
    regionId: "stack_1"
  });
  assert.ok(chemistryFrame.h < regularFrame.h);
  assert.ok(chemistryFrame.h < placementFrame.h);
}

function testChemistryContentFrameKeepsMoreUsableWidth() {
  const placementFrame = __testUtils.scaleFrame({ x: 0.07, y: 0.1, w: 0.34, h: 0.22 });
  const chemistryFrame = __testUtils.computeTextContentFrame("2(CaSO4路2H2O) 150鈩?= ____ + 3H2O", placementFrame, {
    isTitle: false,
    isSubTitle: false,
    designProfile: "classroom",
    fontSize: 18,
    margin: 0.05,
    chemistryMode: true,
    regionId: "stack_1"
  });
  const regularFrame = __testUtils.computeTextContentFrame("2(CaSO4路2H2O) 150鈩?= ____ + 3H2O", placementFrame, {
    isTitle: false,
    isSubTitle: false,
    designProfile: "classroom",
    fontSize: 18,
    margin: 0.05,
    chemistryMode: false,
    regionId: "stack_1"
  });
  assert.ok(chemistryFrame.w > regularFrame.w);
}

function testChemistrySafeAreaMovesTitleContentLower() {
  const titleFrame = __testUtils.applyChemistryExportContentSafeArea(
    { x: 0.12, y: 0.84, w: 8.1, h: 0.44 },
    { chemistryMode: true, templateId: "titleThenBodyCompact", isTitle: true }
  );
  const bodyFrame = __testUtils.applyChemistryExportContentSafeArea(
    { x: 0.12, y: 0.98, w: 8.1, h: 0.44 },
    { chemistryMode: true, templateId: "titleThenBodyCompact", isTitle: false }
  );
  assert.ok(titleFrame.y >= 0.98);
  assert.ok(bodyFrame.y >= 1.08);
}

function testChemistrySafeAreaCanShiftWholeSlideContentTogether() {
  const shift = __testUtils.computeChemistryExportVerticalShift(
    [
      { blockId: "title-1", regionId: "objective_title", frame: { x: 0.08, y: 0.1, w: 0.78, h: 0.11 } },
      { blockId: "body-1", regionId: "objective_row_1", frame: { x: 0.12, y: 0.24, w: 0.78, h: 0.12 } }
    ] as any,
    new Map([
      ["title-1", { blockKind: "title" }],
      ["body-1", { blockKind: "paragraph" }]
    ]) as any,
    { chemistryMode: true, templateId: "objectiveCards" }
  );
  assert.ok(shift > 0.8);
}

function testInlineFormulaLineWrapKeepsSentenceTogetherWhenItFits() {
  const lines = __testUtils.lineWrapInlineSegments(
    [
      { kind: "text" as const, text: "鍔犲叆" },
      {
        kind: "formula" as const,
        text: "SO2",
        formula: {
          sourceFormat: "omml" as const,
          ommlXml: `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>SO2</m:t></m:r></m:oMath>`,
          textFallback: "SO2",
          displayMode: "inline" as const,
          formulaType: "chemistry" as const
        }
      },
      { kind: "text" as const, text: "鐢熸垚銆?" }
    ],
    4.5,
    18
  );
  assert.equal(lines.length, 1);
  assert.equal(lines[0]?.map((segment) => segment.text).join(""), "鍔犲叆SO2鐢熸垚銆?");
}

function testInlineImageWidthAndHeightStayReadable() {
  const segment = { kind: "image" as const, text: " ", assetId: "asset-inline", width: 26.9, height: 28.85 };
  const width = __testUtils.estimateInlineSegmentWidth(segment, 18);
  const lineHeight = __testUtils.estimateInlineLineHeight([segment], 18);
  assert.ok(width >= 0.32);
  assert.ok(lineHeight >= 0.34);
}

function testInlineMixedContentFrameAllowsSingleLineWhenItFits() {
  const frame = __testUtils.computeInlineFormulaContentFrame(
    { x: 1, y: 1, w: 5.8, h: 1.2 },
    [
      { kind: "text" as const, text: "画出原子结构示意图：" },
      { kind: "image" as const, text: " ", assetId: "asset-inline", width: 26.9, height: 28.85 },
      { kind: "text" as const, text: "，确定硫元素位置。" }
    ],
    18
  );
  assert.ok(frame.h < 0.5);
}

async function testChemistryUsesAlibabaPuHuiTiFont() {
  const chemistryFont = await __testUtils.resolveUnifiedFontFace("chemistry");
  const chineseFont = await __testUtils.resolveUnifiedFontFace("chinese");
  assert.equal(chemistryFont, "阿里巴巴普惠体");
  assert.equal(chineseFont, "Microsoft YaHei");
}

async function testBiologyUsesChemistryExportFont() {
  const biologyFont = await __testUtils.resolveUnifiedFontFace("biology");
  assert.equal(biologyFont, "Microsoft YaHei");
}

async function main() {
  testChemistrySubjectUsesChemistryProfiles();
  testBiologySubjectUsesBiologyProfiles();
  testHumanitiesNormalizePromotesStageAndTeacherNotes();
  await testHumanitiesBuildLayoutPlanKeepsTeacherNotesOutOfBody();
  await testHumanitiesTeacherNotesStayWithinTheirOwnStage();
  await testHumanitiesImageStaysWithPromptWhenSlideCanFit();
  testMathTeachingStageTitleRecognizesFlexibleStageLabels();
  testMathNumberedTaskLineIsNotStageTitle();
  await testHtmlParseAndLayout();
  testChemistryReactionParserSupportsConditions();
  testChemistryReactionParserSupportsReversibleArrowAndCatalystFormula();
  testChemistryReactionParserDoesNotMisclassifyExplanatorySentence();
  testNormalizeReactionTextNormalizesArrows();
  testBuildChemistryRunsKeepsSubscriptAndCharge();
  await testDocxOmmlChemistryFormulaIsPreservedAsText();
  await testDocxMixedInlineFormulaDoesNotLeakToNextBlock();
  await testDocxInlineImageStaysInsideParagraph();
  await testPptExportPatchesStandaloneOmmlFormula();
  await testPptExportKeepsInlineTextAroundOmmlFormula();
  await testPptExportUsesFormulaSlotWidthForSegmentedInlineFormula();
  await testUploadedChineseDocxKeepsDetectableExtension();
  testMathSubjectOverridesFormulaTypeHeuristic();
  await testPptExportUsesTeachingThemeFonts();
  await testChemistryExportAddsVisualThemeChrome();
  await testPptExportAddsTeachingStageBadgesByCurrentSection();
  await testPptExportTreatsLectureEvaluationAsEvaluateStage();
  await testPptExportKeepsExplanatoryChemistrySentencePlain();
  await testPptExportKeepsInlineImageNearText();
  testContentFrameShrinksForShortBodyText();
  testContentFrameGrowsForLongerBodyText();
  testContentFrameGrowsForMixedEnglishChineseText();
  testCardFrameTracksShrunkenContentFrame();
  testChemistryReactionHeightIncludesConditionBand();
  testChemistryContentFrameShrinksForSingleLineFormula();
  testChemistryContentFrameKeepsMoreUsableWidth();
  testChemistrySafeAreaCanShiftWholeSlideContentTogether();
  testInlineFormulaLineWrapKeepsSentenceTogetherWhenItFits();
  testInlineImageWidthAndHeightStayReadable();
  testInlineMixedContentFrameAllowsSingleLineWhenItFits();
  await testChemistryUsesAlibabaPuHuiTiFont();
  await testBiologyUsesChemistryExportFont();
  testAiBoundariesArePreservedWhenAiPlanIsAccepted();
  testAiAcceptedPlanDoesNotMergeTitleOnlySlideAway();
  testMathBracketedFrontMatterTitlesStayInSlides();
  testChemistryAcceptedTitleShellMergesWithFollowingContent();
  testChemistryAcceptedStageShellMergesWithFollowingTaskContent();
  testChemistryStageShellMergesRepeatedlyUntilContent();
  testBiologyStageTitleOnlyAbsorbsSameStageCue();
  testBiologyClosingThinkPromptDoesNotAbsorbNextStageTitle();
  testBiologyDiscussStageTitleStartsOwnSlide();
  testBiologyBodyParagraphDiscussWordsDoNotCreateBoundary();
  testBiologyTrueStageTitlesAreHardBoundaries();
  testBiologyDiscussStageIsNotMergedByChemistryLikeCompaction();
  testBiologyDiscussStageNonLeadingTitleStillBlocksCompaction();
  testBiologyDiscussStageIsNotMergedByChemistryShellPlannedSlideRepair();
  testChemistryTitleShellAbsorbsContentPrefixWhenNextSlideIsTooLarge();
  await testChemistryStageTitleStaysWithOwnBodyInLayoutPlan();
  testAiAcceptedSparseTitleShellPullsFollowingBody();
  testAiAcceptedPromptTitleStillKeepsOwnBody();
  testAiAcceptedWeakEnumeratedTitleStillKeepsOwnBody();
  testChunkSlidesExpandBackToOriginalBlocksWithoutChangingOrder();
  testPageFitterPullsContentUpwardWhenBottomOverflowsSlightly();
  testPageFitterCanShrinkVisualBlockToRelieveCrowding();
  testPageFitterCanElasticReflowDenseTextBeforeSplitting();
  await testAiPaginationPayloadPrefersChunkLevelContext();
  await testMathPaginationPayloadUsesClassroomRhythmProfile();
  testAiChunkPlanSchemaRejectsBlockIdsOnlyPayload();
  testAiPaginationRepairDeduplicatesChemistryPromptAndFormula();
  await testMathClassroomRhythmAvoidsTinyTailAndMixedStages();
  await testTeacherNotesDoNotRequireBodyPlacement();
  await testDocxEnumeratedSubtitlesStayStructured();
  await testLongNumberedInstructionLinesParseAsBody();
  await testMathCircledStepLinesStayBodyInsteadOfTitle();
  await testMathCircledInstructionVerbsStayBody();
  await testMathStageTitlesArePromotedDuringLayoutPlanning();
  await testMathNumberedTaskTitleDoesNotPromoteToStageTitle();
  await testMathStageTitleDoesNotForceCoverFromAiSectionTemplate();
  await testEnglishExerciseLinesStayBodyInsteadOfTitle();
  testBiologyQuestionUnitMovesWholeQuestionToNextSlide();
  testBiologyQuestionUnitDoesNotPullParagraphPrefixWhenStemCanMoveAlone();
  testBiologyQuestionUnitKeepsStemVisualAndOptionsTogetherWhenNewSlideFits();
  testBiologyQuestionUnitDoesNotForceMoveWhenWholeQuestionStillWouldNotFit();
  testBiologyQuestionTailMergesAnalysisAndAnswerWhenTheyFit();
  await testDocxWordNumberingStageHeadingIsRecovered();
  await testTeacherPromptsStayOutOfBody();
  await testTextOverflowSplit();
  await testInlineImageExtraction();
  await testReadingOrderPreservedForTextThenImage();
  await testCompactMergePrefersKeepingVisualWithText();
  await testAiPlannedAdjacentTextAndImageAreMergedByLayout();
  await testReadingOrderPreservedForMixedBodyAndVisualPlacements();
  await testTitleDoesNotBecomeStandaloneSlide();
  await testNextSectionTitleDoesNotLeakIntoPreviousSlide();
  await testTopicStartSubtitleDoesNotMergeIntoPreviousContentSlide();
  await testChineseKnowledgeTopicStartsNewSlide();
  await testDenseTableKeepsPrecedingTaskTitle();
  await testHtmlTopLevelSectionsStaySeparated();
  await testModuleTitlesCanShareSlideWhenRoomAllows();
  await testPromptSubtitleStaysWithParentTopicWhenRoomAllows();
  await testChineseTeachingCueIsRecognizedAsPromptTitle();
  await testAlphabeticSubtitlesAreRecognizedAndCueStaysAttached();
  await testSiblingOrdinalHeadingsAlignToSameStageLevel();
  await testBracketedStageReviewTitlePromotesToSameLevel();
  await testBracketedNumericHeadingsAdaptToDocumentContext();
  testSameLevelSemanticUnitsCanShareSlideWhenTheyFit();
  await testPaginationMetadataIsExposed();
  await testAiAcceptedPaginationDoesNotGetResplitDeterministically();
  await testRebalancePullsShortTrailingContentForward();
  await testEnglishLongMixedExplanationAvoidsCompactLayout();
  await testEnglishShellAbsorptionDoesNotStealBodyInstructions();
  await testEnglishPracticeCueLinesStayBodyInsteadOfPromptTitles();
  await testEnglishAdditionalCueLinesStayBodyInsteadOfPromptTitles();
  await testEnglishNumberedVocabularyEntriesStayBodyInsteadOfTopicTitles();
  await testEnglishVocabularyListDoesNotSplitOnMisclassifiedEntries();
  await testEnglishThoughtIntroKeepsFourStepsOnSameSlideWhenTheyFit();
  await testEnglishTitleShellPullsBodyBackIntoSameSlide();
  await testEnglishTailFragmentGetsRecoveredOrBalanced();
  await testEnglishLongSentenceAnalysisDoesNotRecompactIntoSingleSlide();
  testObjectivePlacementsUseVerticalRows();
  testCompactChineseStudyGroupUsesInlinePairing();
  await testEvaluationHeadingsHaveDifferentLevels();
  await testShortEvaluationTasksCanShareSlide();
  await testLongEvaluationTaskSplitsByCapacity();
  await testPptExportKeepsImageAspectRatio();
  await testPptExportPreservesUnderlinedInlineTextRuns();
  await testBiologyExportDropsSuspiciousFullSentenceUnderlineButKeepsBlank();
  await testBiologyPlainTextChemicalFormulaUsesSubscriptRuns();
  await testBiologySuspiciousUnderlinedFormulaSentenceStillUsesSubscriptRuns();
  console.log("All tests passed.");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
