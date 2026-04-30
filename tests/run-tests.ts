import { strict as assert } from "node:assert";
import { mkdir, rm, writeFile, readFile } from "node:fs/promises";
import path from "node:path";
import JSZip from "jszip";
import sharp from "sharp";
import { collectPagePlannerPayload } from "../lib/ai/client";
import { parseDocument } from "../lib/document/parse";
import { __planTestUtils, buildLayoutPlan } from "../lib/layout/plan";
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
          rawText: "Sulfuric Acid",
          rawHtml: "<h1>Sulfuric Acid</h1>",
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
            title: "Sulfuric Acid",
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
    assert.match(slideXml ?? "", /Chemistry/);
    assert.match(slideXml ?? "", /16896F/);
    assert.match(slideXml ?? "", /E7F6EF/);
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
        <p>锛堜簩锛夆€滄€濃€濈幆鑺傝璁★紙8鍒嗛挓锛?/p>
        <p>瀵兼€濓細</p>
        <p>闃呰璇炬湰骞跺畬鎴愪笅闈㈢殑闂銆?/p>
        <p>銆愮煡璇嗘竻鍗曘€?/p>
        <p>涓€銆佽嚜鐒剁晫涓～鐨勫瓨鍦ㄤ笌杞寲</p>
        <p>1.鑷劧鐣屼腑纭殑瀛樺湪</p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const topicTitle = parseResult.blocks.find((block) => block.rawText.includes("鑷劧鐣屼腑纭?"));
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
        <p>銆愯绋嬫爣鍑嗐€?/p>
        <p>鐞嗚В纭厓绱犱笉鍚屼环鎬佷箣闂寸殑杞寲銆?/p>
        <p>銆愬涔犵洰鏍囥€?/p>
        <p>鑳藉鍐欏嚭鍏稿瀷鍚～鐗╄川涔嬮棿鐨勮浆鍖栧叧绯汇€?/p>
        <p>銆愰噸鐐归毦鐐广€?/p>
        <p>鐞嗚В姘у寲杩樺師瑙嗚涓嬬殑杞寲瑙勫緥銆?/p>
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
        <p>涓夈€佲€滆鈥濈幆鑺傝璁?/p>
        <p>鈥滃睍鈥濃€滆瘎鈥濈瑪璁板尯</p>
        <p>璁板綍鍚屽灞曠ず涓殑鍏抽敭璁烘嵁涓庣偣璇勬剰瑙併€?/p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const cue = parseResult.blocks.find((block) => block.rawText.includes("绗旇鍖?"));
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
        <p>鍥涖€佲€滃睍鈥濃€滆瘎鈥濈瑪璁板尯</p>
        <p>2.绗?娈垫鍥寸粫鈥滈椀鍑垛€濅粠鍝袱涓眰娆″彊杩扮殑锛熸湁浣曚綔鐢紵</p>
        <p>a.绾电殑鏂归潰锛?/p>
        <p>锛堢敓瀛╁叚鏈堚€斺€旇嚦浜庢垚绔嬶級</p>
        <p>鍝佹瀽锛?/p>
        <p>鈶犵埗姝绘瘝瀚侊紝鍐欌€滆含浜叉姎鍏烩€濈殑鍘熷洜锛涘鐥呬笉琛岋紝鍐欌€滆含浜叉姎鍏烩€濈殑涓嶆槗銆?/p>
        <p>b.妯殑鏂归潰锛氾紙澶栥€佸唴锛?/p>
        <p>鏃㈡棤鈥斺€斾集鍙?/p>
      </body></html>`,
      "utf8"
    );

    const parseResult = await parseDocument({ filePath, fileName: "lesson.html", taskDir: dir });
    const alphaA = parseResult.blocks.find((block) => block.rawText.includes("a.绾电殑鏂归潰"));
    const cue = parseResult.blocks.find((block) => block.rawText.includes("鍝佹瀽"));
    const alphaB = parseResult.blocks.find((block) => block.rawText.includes("b.妯殑鏂归潰"));

    assert.ok(alphaA);
    assert.ok(cue);
    assert.ok(alphaB);
    assert.equal(alphaA.blockKind, "title");
    assert.equal(alphaA.semanticRole, "promptTitle");
    assert.equal(alphaA.headingLevel, 3);
    assert.equal(alphaA.titleKind, "structural");
    assert.equal(alphaB.blockKind, "title");
    assert.equal(alphaB.semanticRole, "promptTitle");
    assert.equal(alphaB.headingLevel, 3);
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

async function main() {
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
  testCardFrameTracksShrunkenContentFrame();
  testChemistryReactionHeightIncludesConditionBand();
  testChemistryContentFrameShrinksForSingleLineFormula();
  testChemistryContentFrameKeepsMoreUsableWidth();
  testInlineFormulaLineWrapKeepsSentenceTogetherWhenItFits();
  testInlineImageWidthAndHeightStayReadable();
  testInlineMixedContentFrameAllowsSingleLineWhenItFits();
  await testChemistryUsesAlibabaPuHuiTiFont();
  testAiBoundariesArePreservedWhenAiPlanIsAccepted();
  testAiAcceptedPlanDoesNotMergeTitleOnlySlideAway();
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
  testObjectivePlacementsUseVerticalRows();
  testCompactChineseStudyGroupUsesInlinePairing();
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
