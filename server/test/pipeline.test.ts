import { describe, expect, it } from "vitest";
import { DocxPackage, verifyDocxIntegrity } from "../src/docx/package.js";
import { buildDocumentModel, contentFingerprint } from "../src/docx/model.js";
import { analyzeDocument } from "../src/apa/analysis.js";
import { runEngine } from "../src/apa/engine.js";
import { assertContentPreserved, prepareFormatterStructure } from "../src/pipeline.js";
import { defaultSettings } from "../src/apa/requirements.js";
import { buildDocx, malformedStudentPaper } from "./util/docx_builder.js";
import { TWIPS_PER_INCH } from "../src/apa/types.js";
import { childW, childrenW, descendantsW, getAttrW } from "../src/docx/xml.js";
import { findStyleEl } from "../src/docx/edit.js";

async function formatDocument(buf: Buffer, settings = defaultSettings()) {
  const pkg = await DocxPackage.load(buf);
  const model = await buildDocumentModel(pkg);
  const analysis = analyzeDocument(model);
  const run = await runEngine(model, settings, { fix: true, analysis });
  const out = await pkg.save();
  await verifyDocxIntegrity(out);
  return { out, run, beforeModel: model };
}

describe("golden document formatting", () => {
  it("restores pasted prose paragraphs around an abstract without affecting deliberate short line breaks", async () => {
    const title = "Managing Organizational Contradictions";
    const abstract = "This abstract summarizes the research on organizational practices and competing goals. ".repeat(5).trim();
    const first = "This paragraph explains how team members compare their priorities when managing two competing organizational goals. ".repeat(4).trim();
    const second = "This paragraph describes how team members maintain their judgment while comparing the outcomes of alternative approaches. ".repeat(4).trim();
    const pkg = await DocxPackage.load(await buildDocx({ paragraphs: [
      { text: title, align: "center", bold: true },
      { text: "Author Name", align: "center" },
      { pageBreakAfter: true },
      { text: title, align: "center", bold: true },
      { text: "Abstract", style: "Heading2" },
      { rawXml: `<w:p><w:pPr><w:ind w:firstLine="720"/></w:pPr><w:r><w:t>${abstract}</w:t><w:br/><w:t>Introduction</w:t><w:br/><w:t>${first}</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:br/><w:t>${second}</w:t></w:r></w:p>` },
      { rawXml: "<w:p><w:r><w:t>First short line.</w:t><w:br/><w:t>Second short line.</w:t></w:r></w:p>" },
      { text: "References", pageBreakBefore: true },
      { text: "Smith, A. (2021). Sample reference. Sample Journal, 5, 1–8." },
    ] }));
    const prepared = await prepareFormatterStructure(await buildDocumentModel(pkg));
    const run = await runEngine(prepared.model, { ...defaultSettings(), fixCitationMechanics: false }, {
      fix: true, analysis: prepared.analysis,
    });
    const result = await buildDocumentModel(await DocxPackage.load(await pkg.save()));
    assertContentPreserved(prepared.beforeFp, contentFingerprint(result), [...prepared.changes, ...run.changes]);
    const find = (text: string) => result.paragraphs.find((p) => p.text === text)!;
    expect(find(abstract).props.firstLineIndent ?? 0).toBe(0);
    expect(find("Abstract").props.alignment).toBe("center");
    expect(find("Introduction").props.firstLineIndent ?? 0).toBe(0);
    expect(find(first).props.firstLineIndent).toBe(720);
    expect(find(second).props.firstLineIndent).toBe(720);
    expect(find(second).runProps.italic).toBe(true);
    expect(descendantsW(find("First short line. Second short line.").el, "br")).toHaveLength(1);
    expect(result.paragraphs.find((p) => p.text.startsWith("Smith")).props.hangingIndent).toBe(720);
  });

  it("restores shorter paragraphs, blank separators, and figure lines in copied Word content with proofing marks", async () => {
    const short = "The research considered three different countries and asked how managers in each country made decisions when their teams faced competing priorities.";
    const long = "The second phase of the study examined how team members understood decisions across the three countries, considering the conditions under which managers chose to delegate authority or consult others.";
    const pkg = await DocxPackage.load(await buildDocx({ paragraphs: [
      { text: "Leadership Across Countries", bold: true, align: "center" },
      { rawXml: `<w:p><w:proofErr w:type="spellStart"/><w:r><w:t>${short}</w:t><w:cr/><w:br/><w:t>${long}</w:t><w:br/><w:t>Figure 1</w:t><w:br/><w:t>Leadership Comparison</w:t></w:r><w:proofErr w:type="spellEnd"/></w:p>` },
      { image: true },
      { rawXml: `<w:p><w:r><w:t>Note. Prepared for the study</w:t><w:br/><w:t>Research Implications</w:t><w:br/><w:t>${long}</w:t><w:br/><w:t>${short}</w:t></w:r></w:p>` },
      { text: "References", pageBreakBefore: true },
      { text: "Smith, A. (2021). Sample reference. Sample Journal, 5, 1–8." },
    ] }));
    const prepared = await prepareFormatterStructure(await buildDocumentModel(pkg));
    const run = await runEngine(prepared.model, { ...defaultSettings(), fixCitationMechanics: false }, {
      fix: true, analysis: prepared.analysis,
    });
    const result = await buildDocumentModel(await DocxPackage.load(await pkg.save()));
    assertContentPreserved(prepared.beforeFp, contentFingerprint(result), [...prepared.changes, ...run.changes]);
    expect(result.paragraphs.filter((p) => p.text === short || p.text === long)
      .map((p) => p.props.firstLineIndent)).toEqual([720, 720, 720, 720]);
    expect(result.paragraphs.find((p) => p.text === "Figure 1")?.runProps.bold).toBe(true);
    expect(result.paragraphs.find((p) => p.text === "Leadership Comparison")?.runProps.italic).toBe(true);
    expect(result.paragraphs.find((p) => p.text.startsWith("Note."))?.text).toBe("Note. Prepared for the study");
    expect(result.imageCount).toBe(1);
  });

  it("handles a generated body title and mixed-alignment headings using the same Word style", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs.splice(6, 4,
      { text: "Executive Stakeholder Interests and Priorities", style: "Heading1", bold: true, align: "center" },
      { text: "The executive team works together to understand the different responsibilities and priorities of stakeholders throughout the project and to deliver the intended outcomes for the organisation." },
      { text: "Individual Executive Priorities", style: "Heading1", bold: true, align: "left" },
      { text: "The executives bring their own perspectives to the project and support their teams in delivering the intended benefits and outcomes for everyone involved in the organisation." },
      { text: "Managing Scope, Budget, and Schedule", style: "Heading1", bold: true, align: "center" },
      { text: "The team considers the scope and budget of the project and ensures that the schedule provides enough time for everyone to contribute and complete their work." },
    );
    const { out } = await formatDocument(await buildDocx(spec));
    const model = await buildDocumentModel(await DocxPackage.load(out));
    expect(model.paragraphs.find((p) => p.text === "Executive Stakeholder Interests and Priorities")!.props.alignment).toBe("left");
    expect(model.paragraphs.find((p) => p.text === "Individual Executive Priorities")!.props.alignment).toBe("left");
    expect(model.paragraphs.find((p) => p.text === "Managing Scope, Budget, and Schedule")!.props.alignment).toBe("center");
  });
  it("formats adjacent parent and child headings with a centered parent and left-aligned siblings", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs.splice(7, 0,
      { text: "Managing Digital Transformation", bold: true, align: "center" },
      { text: "Executive Stakeholder Interests and Priorities", bold: true, align: "center" },
      { text: "The executive team works together on the responsibilities and priorities involved in delivering successful project outcomes across the organisation and supporting its people throughout the process." },
      { text: "Individual Executive Priorities", bold: true, align: "center" },
      { text: "The individual executives bring different perspectives to the project and work with their teams to ensure that the organisation can deliver the intended benefits to its people." },
    );
    const { out } = await formatDocument(await buildDocx(spec));
    const model = await buildDocumentModel(await DocxPackage.load(out));
    for (const [text, alignment] of [
      ["Managing Digital Transformation", "center"],
      ["Executive Stakeholder Interests and Priorities", "left"],
      ["Individual Executive Priorities", "left"],
    ]) {
      const p = model.paragraphs.find((p) => p.text === text)!;
      expect(p.props.alignment).toBe(alignment);
      expect(p.props.firstLineIndent ?? 0).toBe(0);
      expect(p.runProps.bold).toBe(true);
    }
    // The formatted output retains its hierarchy on a second analysis.
    expect(analyzeDocument(model).headings.filter((h) => /Executive.*Priorities/.test(h.text))
      .map((h) => h.level)).toEqual([2, 2]);
  });
  it("fixes margins, spacing, fonts, indents, references — and passes audit", async () => {
    const original = await buildDocx(malformedStudentPaper());
    const { out, run } = await formatDocument(original);
    expect(run.changes.length).toBeGreaterThan(5);

    const pkg = await DocxPackage.load(out);
    const model = await buildDocumentModel(pkg);
    const analysis = analyzeDocument(model);

    // Margins fixed to 1"
    for (const s of model.sections) {
      expect(s.marginTop).toBe(TWIPS_PER_INCH);
      expect(s.marginLeft).toBe(TWIPS_PER_INCH);
    }
    // Double spacing everywhere
    for (const p of model.paragraphs) {
      if (p.insideTable) continue;
      expect(p.props.line).toBe(480);
      expect(p.props.spacingAfter ?? 0).toBe(0);
    }
    // Fonts normalized
    for (const p of model.paragraphs) {
      if (p.isEmpty || p.insideTable) continue;
      expect(p.runProps.fontAscii).toBe("Times New Roman");
      expect(p.runProps.sizeHalfPoints).toBe(24);
    }
    // "Bibliography" renamed to "References" and moved formatting
    const refHeading = model.paragraphs[analysis.referencesHeadingIndex!]!;
    expect(refHeading.text.trim()).toBe("References");
    expect(refHeading.props.alignment).toBe("center");
    // Hanging indents on entries
    for (const idx of analysis.referenceEntryIndexes) {
      const p = model.paragraphs[idx]!;
      expect(p.props.hangingIndent).toBe(720);
    }
    // Alphabetical order: Adams, Kumar, Smith
    const firstWords = analysis.referenceEntryIndexes.map(
      (i) => model.paragraphs[i]!.text.trim().split(",")[0]
    );
    expect(firstWords).toEqual(["Adams", "Kumar", "Smith"]);
    // DOI modernized
    const smith = analysis.references.find((r) => r.surnames[0] === "smith")!;
    expect(smith.raw).toContain("https://doi.org/10.1234/jcn.2024.0112");
    expect(smith.raw).not.toContain("doi:10.1234");
    // Page number header created
    expect(model.headersFooters.some((h) => h.hasPageField)).toBe(true);
    // Title bolded
    const title = model.paragraphs[analysis.detectedMetadata.titleParagraphIndex!]!;
    expect(title.runProps.bold).toBe(true);
  });

  it("audit flags missing reference (Johnson) and uncited reference (Adams)", async () => {
    const original = await buildDocx(malformedStudentPaper());
    const { out } = await formatDocument(original);
    const pkg = await DocxPackage.load(out);
    const model = await buildDocumentModel(pkg);
    const audit = await runEngine(model, defaultSettings(), {
      fix: false,
      auditOnly: true,
    });
    const missing = audit.issues.find((i) => i.ruleId === "APA-CITATION-008");
    expect(missing).toBeDefined();
    expect(missing!.message).toContain("Johnson");
    expect(missing!.userResolutionRequired).toBe(true);
    const uncited = audit.issues.find((i) => i.ruleId === "APA-REFERENCE-005");
    expect(uncited).toBeDefined();
    expect(uncited!.message).toContain("Adams");
  });

  it("preserves content: text, tables, images, hyperlinks survive", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs[7]!.image = true;
    spec.paragraphs[8]!.hyperlink = { text: "example", url: "https://example.com" };
    spec.table = { rows: 3, cols: 3 };
    spec.tableAfter = 8;
    const original = await buildDocx(spec);
    const pkgBefore = await DocxPackage.load(original);
    const before = contentFingerprint(await buildDocumentModel(pkgBefore));

    const { out, run } = await formatDocument(original);
    const pkgAfter = await DocxPackage.load(out);
    const after = contentFingerprint(await buildDocumentModel(pkgAfter));

    expect(after.imageCount).toBe(before.imageCount);
    expect(after.tableShapes).toEqual(before.tableShapes);
    expect(after.hyperlinkCount).toBe(before.hyperlinkCount);
    // The full guard should accept the run (text changes are recorded).
    assertContentPreserved(before, after, run.changes);
  });

  it("reconciles citation fixes against the paragraph that was actually changed", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs[6]!.text =
      "Smith and Patel (2024) described the result in narrative form before another paragraph cited the same work.";
    spec.paragraphs[9]!.text =
      "The same result was later confirmed in a parenthetical citation (Smith and Patel, 2024).";
    const original = await buildDocx(spec);
    const before = contentFingerprint(
      await buildDocumentModel(await DocxPackage.load(original))
    );
    const { out, run } = await formatDocument(original);
    const after = contentFingerprint(
      await buildDocumentModel(await DocxPackage.load(out))
    );

    expect(run.changes).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          ruleId: "APA-CITATION-001",
          before: "(Smith and Patel, 2024)",
          after: "(Smith & Patel, 2024)",
        }),
      ])
    );
    expect(() => assertContentPreserved(before, after, run.changes)).not.toThrow();
  });

  it("is idempotent: reformatting a formatted document makes no meaningful changes", async () => {
    const original = await buildDocx(malformedStudentPaper());
    const first = await formatDocument(original);
    const second = await formatDocument(first.out);
    const meaningful = second.run.changes.filter(
      // Style-definition rewrites are harmless no-ops on identical values.
      (c) => c.ruleId !== "APA-HEAD-001"
    );
    expect(meaningful).toHaveLength(0);
  });

  it("check mode reports issues without modifying the document", async () => {
    const original = await buildDocx(malformedStudentPaper());
    const pkg = await DocxPackage.load(original);
    const model = await buildDocumentModel(pkg);
    const settings = { ...defaultSettings(), mode: "check" as const };
    const run = await runEngine(model, settings, { fix: false });
    expect(run.changes).toHaveLength(0);
    expect(run.issues.length).toBeGreaterThan(3);
    expect(pkg.dirtyParts.size).toBe(0);
  });

  it("detects headings via multi-signal classifier", async () => {
    const original = await buildDocx(malformedStudentPaper());
    const pkg = await DocxPackage.load(original);
    const model = await buildDocumentModel(pkg);
    const analysis = analyzeDocument(model);
    const method = analysis.headings.find((h) => h.text === "Method");
    expect(method).toBeDefined();
    expect(method!.level).toBe(1); // centered + bold + section word
  });

  it("recognizes a title page created with blank spacing instead of a hard page break", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs[5]!.pageBreakAfter = false;
    spec.paragraphs.splice(6, 0, ...Array.from({ length: 10 }, () => ({ text: "" })));
    const original = await buildDocx(spec);
    const source = await buildDocumentModel(await DocxPackage.load(original));
    const sourceAnalysis = analyzeDocument(source);

    expect(sourceAnalysis.hasTitlePage).toBe(true);
    expect(sourceAnalysis.titlePageEnd).toBe(16);
    expect(sourceAnalysis.bodyStartIndex).toBe(16);
    expect(sourceAnalysis.detectedMetadata.title).toBe(
      "The Effects of Sleep on Memory Consolidation"
    );
    expect(sourceAnalysis.headings.some((h) => h.text === "Jordan A. Rivera")).toBe(false);

    const { out, run } = await formatDocument(original);
    expect(run.changes.some((c) => c.ruleId === "APA-TITLE-001")).toBe(false);
    expect(run.changes.some((c) => c.ruleId === "APA-TITLE-006")).toBe(true);
    const formatted = await buildDocumentModel(await DocxPackage.load(out));
    expect(
      formatted.paragraphs.filter((p) => p.text === "Jordan A. Rivera")
    ).toHaveLength(1);
    expect(
      formatted.paragraphs.filter(
        (p) => p.text === "The Effects of Sleep on Memory Consolidation"
      )
    ).toHaveLength(2);
  });

  it("strips manual tab indentation and applies real first-line indent", async () => {
    const original = await buildDocx(malformedStudentPaper());
    const { out } = await formatDocument(original);
    const model = await buildDocumentModel(await DocxPackage.load(out));
    const methodBody = model.paragraphs.find((p) =>
      p.text.includes("Participants completed a memory task")
    )!;
    expect(methodBody.text.startsWith(" ")).toBe(false);
    expect(methodBody.props.firstLineIndent).toBe(720);
    expect(methodBody.props.alignment ?? "left").toBe("left"); // was justified
  });

  it("neutralizes Word theme headings and enables contextual spacing", async () => {
    const original = await buildDocx(malformedStudentPaper());
    const { out } = await formatDocument(original);
    const pkg = await DocxPackage.load(out);
    const model = await buildDocumentModel(pkg);
    const styles = model.stylesXml!;

    const heading1 = findStyleEl(styles, "Heading1")!;
    const headingRPr = childW(heading1, "rPr")!;
    const color = childW(headingRPr, "color")!;
    expect(getAttrW(color, "val")).toBe("000000");
    expect(getAttrW(color, "themeColor")).toBeNull();
    expect(getAttrW(childW(headingRPr, "rFonts")!, "ascii")).toBe("Times New Roman");
    const headingPPr = childW(heading1, "pPr")!;
    expect(childW(headingPPr, "contextualSpacing")).not.toBeNull();
    expect(getAttrW(childW(headingPPr, "spacing")!, "after")).toBe("0");
    expect(getAttrW(childW(headingPPr, "ind")!, "left")).toBe("0");

    const normal = findStyleEl(styles, "Normal")!;
    const normalPPr = childW(normal, "pPr")!;
    expect(childW(normalPPr, "contextualSpacing")).not.toBeNull();
    expect(getAttrW(childW(normalPPr, "spacing")!, "before")).toBe("0");
    expect(getAttrW(childW(normalPPr, "spacing")!, "after")).toBe("0");

    const method = model.paragraphs.find((p) => p.text === "Method")!;
    for (const run of childrenW(method.el, "r")) {
      const runColor = childW(childW(run, "rPr"), "color")!;
      expect(getAttrW(runColor, "val")).toBe("000000");
      expect(getAttrW(runColor, "themeColor")).toBeNull();
    }
  });

  it("centers title-page lines from the full page width and removes inherited heading indents", async () => {
    const spec = malformedStudentPaper();
    for (let i = 0; i <= 5; i++) spec.paragraphs[i]!.indent = { firstLine: 720, left: 720 };
    spec.paragraphs[7]!.indent = { firstLine: 720, left: 720 };
    const original = await buildDocx(spec);
    const { out } = await formatDocument(original);
    const model = await buildDocumentModel(await DocxPackage.load(out));
    const analysis = analyzeDocument(model);

    for (let i = 0; i < analysis.titlePageEnd; i++) {
      const p = model.paragraphs[i]!;
      if (p.isEmpty) continue;
      expect(p.props.alignment).toBe("center");
      expect(p.props.firstLineIndent ?? 0).toBe(0);
      expect(p.props.hangingIndent ?? 0).toBe(0);
      expect(p.props.leftIndent ?? 0).toBe(0);
    }
    const method = model.paragraphs.find((p) => p.text.trim() === "Method")!;
    expect(method.props.alignment).toBe("center");
    expect(method.props.firstLineIndent ?? 0).toBe(0);
    expect(method.props.leftIndent ?? 0).toBe(0);
  });

  it("removes forced pagination and permits a heading at the foot of a page", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs[7]!.pageBreakBefore = true;
    spec.paragraphs[8]!.keepLines = true;
    spec.paragraphs[8]!.keepNext = true;
    spec.paragraphs[8]!.pageBreakBefore = true;
    const original = await buildDocx(spec);
    const { out } = await formatDocument(original);
    const model = await buildDocumentModel(await DocxPackage.load(out));

    const heading = model.paragraphs.find((p) => p.text.trim() === "Method")!;
    const body = model.paragraphs.find((p) => p.text.includes("Participants completed"))!;
    expect(heading.props.pageBreakBefore).toBe(false);
    expect(heading.props.keepNext).toBe(false);
    expect(body.props.keepLines).toBe(false);
    expect(body.props.keepNext).toBe(false);
    expect(body.props.pageBreakBefore).toBe(false);
  });

  it("preserves a page-break-before property when it is the title-page boundary", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs[5]!.pageBreakAfter = false;
    spec.paragraphs[6]!.pageBreakBefore = true;
    const original = await buildDocx(spec);
    const { out } = await formatDocument(original);
    const model = await buildDocumentModel(await DocxPackage.load(out));
    const openingBody = model.paragraphs.find((p) => p.text.startsWith("Sleep is essential"))!;
    expect(openingBody.props.pageBreakBefore).toBe(true);
  });

  it("honors explicit heading markers and defaults unlabelled headings to Level 1", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs[7] = { text: "[H2] Participants", bold: false, align: "left" };
    spec.paragraphs.splice(
      9,
      0,
      { text: "A Clear Unlabelled Heading", bold: true, align: "left" },
      { text: "[H3] Measures", bold: false, italic: false, align: "center" }
    );
    const { out } = await formatDocument(await buildDocx(spec));
    const model = await buildDocumentModel(await DocxPackage.load(out));

    const marked = model.paragraphs.find((p) => p.text === "Participants")!;
    expect(marked).toBeDefined();
    expect(marked.styleId).toBe("Heading2");
    expect(marked.props.alignment).toBe("left");
    expect(marked.runProps.fontAscii).toBe("Times New Roman");
    expect(marked.runProps.sizeHalfPoints).toBe(24);

    const unlabelled = model.paragraphs.find((p) => p.text === "A Clear Unlabelled Heading")!;
    expect(unlabelled.styleId).toBe("Heading1");
    expect(unlabelled.props.alignment).toBe("center");
    expect(unlabelled.runProps.fontAscii).toBe("Times New Roman");
    expect(unlabelled.runProps.sizeHalfPoints).toBe(24);

    const level3 = model.paragraphs.find((p) => p.text === "Measures")!;
    expect(level3.styleId).toBe("Heading3");
    expect(level3.props.alignment).toBe("left");
    expect(level3.runProps.bold).toBe(true);
    expect(level3.runProps.italic).toBe(true);
  });

  it("removes a generic subheading prefix and starts at the first subheading level", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs[7] = { text: "Sub-heading : Level of Comparison Between AI and Gen AI" };
    const original = await buildDocx(spec);
    const before = contentFingerprint(
      await buildDocumentModel(await DocxPackage.load(original))
    );
    const { out, run } = await formatDocument(original);
    const model = await buildDocumentModel(await DocxPackage.load(out));
    const heading = model.paragraphs.find((p) => p.text === "Level of Comparison Between AI and Gen AI")!;
    expect(heading).toBeDefined();
    expect(heading.styleId).toBe("Heading2");
    expect(heading.props.alignment).toBe("left");
    expect(heading.runProps.bold).toBe(true);
    expect(heading.runProps.fontAscii).toBe("Times New Roman");
    expect(heading.runProps.sizeHalfPoints).toBe(24);
    expect(() =>
      assertContentPreserved(before, contentFingerprint(model), run.changes)
    ).not.toThrow();
  });

  it("assigns repeated generic subheadings in order and creates Level 4/5 run-ins", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs.splice(
      7,
      0,
      { text: "Subheading: First Detail" },
      { text: "This is the body text following the first subheading and it remains a normal separate paragraph for formatting purposes." },
      { text: "Subheading: Second Detail" },
      { text: "This is the body text following the second subheading and it remains a normal separate paragraph for formatting purposes." },
      { text: "Subheading: third detail involving ai and gen ai" },
      { text: "This is the body text following the third subheading and should render on the same line after its heading." },
      { text: "Subheading: Fourth Detail" },
      { text: "This is the body text following the fourth subheading and should render on the same line after its heading." }
    );
    const original = await buildDocx(spec);
    const before = contentFingerprint(await buildDocumentModel(await DocxPackage.load(original)));
    const { out, run } = await formatDocument(original);
    const model = await buildDocumentModel(await DocxPackage.load(out));
    const expected = [
      ["First Detail", "Heading2", false],
      ["Second Detail", "Heading3", true],
      ["Third Detail Involving AI and Gen AI.", "Heading4", false],
      ["Fourth Detail.", "Heading5", true],
    ] as const;
    for (const [text, style, italic] of expected) {
      const heading = model.paragraphs.find((p) => p.text.trimEnd() === text)!;
      expect(heading.styleId).toBe(style);
      expect(heading.runProps.bold).toBe(true);
      expect(heading.runProps.italic).toBe(italic);
    }
    for (const text of ["Third Detail Involving AI and Gen AI.", "Fourth Detail."]) {
      const heading = model.paragraphs.find((p) => p.text.trimEnd() === text)!;
      expect(
        childW(childW(childW(heading.el, "pPr"), "rPr"), "specVanish")
      ).not.toBeNull();
      const next = model.paragraphs.find((p) => p.index > heading.index && !p.isEmpty)!;
      expect(next.props.firstLineIndent ?? 0).toBe(0);
    }
    expect(() => assertContentPreserved(before, contentFingerprint(model), run.changes)).not.toThrow();
  });

  it("formats table and figure labels/titles as separate APA caption lines", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs.splice(
      9,
      0,
      { text: "Table 1", italic: true, align: "center" },
      { text: "Comparison of Results", bold: true, align: "center" },
      { text: "Figure 1", italic: true, align: "center" },
      { text: "Model Performance by Category", bold: true, align: "center" },
      { image: true }
    );
    spec.table = { rows: 2, cols: 2 };
    spec.tableAfter = 10;
    const { out } = await formatDocument(await buildDocx(spec));
    const model = await buildDocumentModel(await DocxPackage.load(out));
    for (const labelText of ["Table 1", "Figure 1"]) {
      const label = model.paragraphs.find((p) => p.text === labelText)!;
      expect(label.props.alignment).toBe("left");
      expect(label.runProps.bold).toBe(true);
      expect(label.runProps.italic ?? false).toBe(false);
    }
    for (const titleText of ["Comparison of Results", "Model Performance by Category"]) {
      const title = model.paragraphs.find((p) => p.text === titleText)!;
      expect(title.props.alignment).toBe("left");
      expect(title.runProps.bold ?? false).toBe(false);
      expect(title.runProps.italic).toBe(true);
    }
  });

  it("italicizes journal titles and volume numbers without changing reference text", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs[12]!.text = "Kumar, A., Lopez, M., & Chen, W. (2023). Does sleep architecture improve learning? Sleep Research, 12(4), 45–67. https://doi.org/10.5678/sr.2023.045";
    const original = await buildDocx(spec);
    const { out } = await formatDocument(original);
    const model = await buildDocumentModel(await DocxPackage.load(out));
    const smith = model.paragraphs.find((p) => p.text.startsWith("Smith, J. K."))!;
    const italicText = smith.runs.filter((r) => r.effective.italic).map((r) => r.text).join("");
    expect(italicText).toContain("Journal of Cognitive Neuroscience");
    expect(italicText).toContain("36");
    expect(smith.text).toContain("Sleep deprivation and memory consolidation.");
    const kumar = model.paragraphs.find((p) => p.text.startsWith("Kumar, A."))!;
    const kumarItalic = kumar.runs.filter((r) => r.effective.italic).map((r) => r.text).join("");
    expect(kumarItalic).toContain("Sleep Research");
    expect(kumarItalic).toContain("12");
  });

  it("applies horizontal table rules, repeating headers, unsplit rows, and compact cells", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs.splice(9, 0,
      { text: "Table 1" },
      { text: "Household Effects by Group" }
    );
    spec.table = { rows: 3, cols: 3 };
    spec.tableAfter = 10;
    const { out } = await formatDocument(await buildDocx(spec));
    const model = await buildDocumentModel(await DocxPackage.load(out));
    const table = model.tables[0]!.el;
    const borders = childW(childW(table, "tblPr"), "tblBorders")!;
    expect(getAttrW(childW(borders, "top"), "val")).toBe("single");
    expect(getAttrW(childW(borders, "bottom"), "val")).toBe("single");
    expect(getAttrW(childW(borders, "insideV"), "val")).toBe("nil");
    const rows = childrenW(table, "tr");
    expect(childW(childW(rows[0]!, "trPr"), "tblHeader")).not.toBeNull();
    for (const row of rows) {
      expect(childW(childW(row, "trPr"), "cantSplit")).not.toBeNull();
    }
    for (const p of descendantsW(table, "p")) {
      expect(getAttrW(childW(childW(p, "pPr"), "spacing"), "line")).toBe("480");
    }
  });

  it("formats figure notes flush left with only the Note label italicized", async () => {
    const spec = malformedStudentPaper();
    spec.paragraphs.splice(9, 0,
      { text: "Figure 1" },
      { text: "Inflation Burden by Income" },
      { image: true },
      { text: "Note. Values are illustrative.", indent: { firstLine: 720 } }
    );
    const { out } = await formatDocument(await buildDocx(spec));
    const model = await buildDocumentModel(await DocxPackage.load(out));
    const note = model.paragraphs.find((p) => p.text.startsWith("Note."))!;
    expect(note.props.alignment).toBe("left");
    expect(note.props.firstLineIndent ?? 0).toBe(0);
    expect(note.runs[0]!.text).toBe("Note. ");
    expect(note.runs[0]!.effective.italic).toBe(true);
    expect(note.runs.slice(1).every((r) => r.effective.italic !== true)).toBe(true);
    const audit = await runEngine(model, defaultSettings(), { fix: false, auditOnly: true });
    expect(audit.issues.find((i) => i.ruleId === "APA-LAYOUT-003")).toBeUndefined();
    expect(audit.issues.find((i) => i.ruleId === "APA-PARA-001")).toBeUndefined();
    expect(
      audit.issues.find(
        (i) => i.ruleId === "APA-HEAD-002" && /Figure 1/.test(i.message)
      )
    ).toBeUndefined();
  });
});
