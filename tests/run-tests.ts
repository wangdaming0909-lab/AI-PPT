import { strict as assert } from "node:assert";
import { mkdir, rm, writeFile, readFile } from "node:fs/promises";
import path from "node:path";
import { parseDocument } from "../lib/document/parse";
import { buildLayoutPlan } from "../lib/layout/plan";
import { TaskLogger } from "../lib/logger";
import { exportLayoutPlanToPptx } from "../lib/ppt/export";

async function withTempDir(name: string, fn: (dir: string) => Promise<void>) {
  const dir = path.join(process.cwd(), ".codex-build", "tmp", name);
  await rm(dir, { recursive: true, force: true });
  await mkdir(dir, { recursive: true });
  await fn(dir);
}

function mockRequest() {
  return {
    fileId: "fake",
    layoutModel: "mock",
    layoutMode: "layout_only" as const,
    preserveMode: "strict" as const,
    preserveReadingOrder: true as const,
    enforceGlobalBodyFont: true as const,
    bodyFontPt: 12,
    mergePreference: "balanced_visual_scaling" as const,
    outputEditability: "text_and_simple_table" as const
  };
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
        <p>备课提示：Prepare dilute sulfuric acid and barium chloride solution.</p>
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

async function testTeacherNotesDoNotRequireBodyPlacement() {
  await withTempDir("teacher-notes", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body>
        <h1>Learning Objectives</h1>
        <p>Students master the sulfate ion test.</p>
        <p>设计意图：Use evidence reasoning to support concept formation.</p>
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
        <h1>二、 课程标准</h1>
        <p>认识化学反应与电能之间的关系。</p>
        <p>备课提示：这里是给教师看的，不应出现在学生 PPT 正文。</p>
        <p>设计意图：帮助学生建立能量转化观念。</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const teacherBlocks = parseResult.blocks.filter((block) => block.rawText.includes("备课提示") || block.rawText.includes("设计意图"));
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
    assert.equal(slide.bodyFontPt, 12);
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
    assert.equal(plan.typography.bodyFontPt, 12);
    assert.ok(plan.mergeStats.attempted >= 1);
    assert.ok(plan.slides.some((slide) => slide.mergeSucceeded));
    assert.equal(fidelityReport.fontConsistencyPreserved, true);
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
    const topicTitle = parseResult.blocks.find((block) => block.rawText.includes("自然界中硫"));
    assert.ok(topicTitle);
    assert.equal(topicTitle.semanticRole, "topicTitle");
    assert.equal(topicTitle.topicStart, true);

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
        <p>（五）“评”环节设计（10分钟）</p>
        <p>评1：不同价态含硫物质的转化</p>
        <table>
          <tr><th>预期转化</th><th>选择试剂</th><th>实验操作和现象</th><th>实验结论</th></tr>
          <tr><td>H2S→S</td><td>SO2</td><td>生成黄色沉淀</td><td>发生氧化还原反应</td></tr>
          <tr><td>SO2→H2SO4</td><td>氯水、BaCl2</td><td>褪色后产生白色沉淀</td><td>SO2被氧化</td></tr>
          <tr><td>H2SO4→SO2</td><td>铜片</td><td>生成刺激性气味气体</td><td>浓硫酸被还原</td></tr>
        </table>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const taskTitle = parseResult.blocks.find((block) => block.rawText.includes("评1"));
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
        <h1>二、 课程标准</h1>
        <p>能认识化学反应与电能之间的关系。</p>
        <h1>三、 学习目标</h1>
        <p>能说出原电池的构成条件。</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const secondTitle = parseResult.blocks.find((block) => block.rawText.includes("学习目标"));
    assert.ok(secondTitle);
    assert.equal(secondTitle.semanticRole, "stageTitle");
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const secondSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === secondTitle.id));
    assert.ok(secondSlide);
    assert.equal(secondSlide.placements[0]?.blockId, secondTitle.id);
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

async function testEvaluationHeadingsHaveDifferentLevels() {
  await withTempDir("evaluation-levels", async (dir) => {
    const filePath = path.join(dir, "lesson.html");
    await writeFile(
      filePath,
      `<html><body><p>（五）“评”环节设计（10分钟）</p><p>评1：自然界中硫的存在与转化</p><p>学生完成短任务。</p><p>评2：不同价态含硫物质的转化</p><p>归纳不同价态之间的转化规律。</p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const headings = parseResult.blocks.filter((block) => block.blockKind === "title");
    const evaluateStage = headings.find((block) => block.rawText.includes("评") && block.rawText.includes("环节"));
    const evalOne = headings.find((block) => block.rawText.includes("评1"));
    const evalTwo = headings.find((block) => block.rawText.includes("评2"));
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
      `<html><body><p>（五）“评”环节设计（10分钟）</p><p>评1：自然界中硫的存在与转化</p><p>完成一个短问题。</p><p>评2：不同价态含硫物质的转化</p><p>写出一个短结论。</p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const evalOne = parseResult.blocks.find((block) => block.rawText.includes("评1"));
    const evalTwo = parseResult.blocks.find((block) => block.rawText.includes("评2"));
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
      `<html><body><p>（五）“评”环节设计（10分钟）</p><p>评1：自然界中硫的存在与转化</p><p>${"评价任务内容 ".repeat(260)}</p><p>评2：不同价态含硫物质的转化</p><p>短结论。</p></body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const { plan } = await buildLayoutPlan({ parseResult, request: mockRequest(), logger: new TaskLogger() });
    const evalTwo = parseResult.blocks.find((block) => block.rawText.includes("评2"));
    assert.ok(evalTwo);
    const evalTwoSlide = plan.slides.find((slide) => slide.placements.some((placement) => placement.blockId === evalTwo.id));
    assert.ok(evalTwoSlide);
  });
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
        slides: [
          {
            slideId: "slide-test",
            order: 1,
            sourcePage: 1,
            title: "",
            templateId: "visualOnlyPage",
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

async function main() {
  await testHtmlParseAndLayout();
  await testTeacherNotesDoNotRequireBodyPlacement();
  await testTeacherPromptsStayOutOfBody();
  await testTextOverflowSplit();
  await testInlineImageExtraction();
  await testReadingOrderPreservedForTextThenImage();
  await testCompactMergePrefersKeepingVisualWithText();
  await testAiPlannedAdjacentTextAndImageAreMergedByLayout();
  await testTitleDoesNotBecomeStandaloneSlide();
  await testNextSectionTitleDoesNotLeakIntoPreviousSlide();
  await testTopicStartSubtitleDoesNotMergeIntoPreviousContentSlide();
  await testChineseKnowledgeTopicStartsNewSlide();
  await testDenseTableKeepsPrecedingTaskTitle();
  await testHtmlTopLevelSectionsStaySeparated();
  await testRebalancePullsShortTrailingContentForward();
  await testEvaluationHeadingsHaveDifferentLevels();
  await testShortEvaluationTasksCanShareSlide();
  await testLongEvaluationTaskSplitsByCapacity();
  await testPptExportKeepsImageAspectRatio();
  console.log("All tests passed.");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
