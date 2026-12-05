import type { DocumentModel, ParagraphModel } from "../docx/model.js";
import {
  REFERENCES_HEADINGS,
  looksLikeReferenceEntry,
  findEmbeddedReferencesHeadingCandidate,
  type DetectedEmbeddedHeading,
} from "../docx/repair.js";
import { parseCitations, type ParsedCitation } from "./citations/parser.js";
import { parseReference, type ParsedReference } from "./references/parser.js";
import {
  matchCitationsToReferences,
  type MatchingResult,
} from "./references/matcher.js";
import {
  classifyHeadings,
  classifyParagraph,
  normalizeStyleLevels,
  inferAdjacentHeadingLevels,
  type ClassifiedHeading,
} from "./headings/classifier.js";
import type { TitlePageMetadata } from "./types.js";

/**
 * One-pass structural analysis shared by all rules. Built once per document
 * model; cached per processing session so the document is not re-parsed
 * repeatedly.
 */
export interface DocumentAnalysis {
  /** Paragraph indexes belonging to the title page (before first page break). */
  titlePageEnd: number; // exclusive; 0 when no title page detected
  hasTitlePage: boolean;
  detectedMetadata: TitlePageMetadata & { titleParagraphIndex?: number };
  /** Index of the "Abstract" heading paragraph, if present. */
  abstractHeadingIndex: number | null;
  abstractBodyIndexes: number[];
  keywordsParagraphIndex: number | null;
  /** Index of the References heading paragraph, if present. */
  referencesHeadingIndex: number | null;
  referenceEntryIndexes: number[];
  annotationIndexes: number[];
  annotatedBibliography: boolean;
  /**
   * Set only when no standalone References heading paragraph was found, but
   * one paragraph's tail is a References-style heading fused onto the end of
   * a body sentence via a manual line break (Shift+Enter) instead of living
   * in its own paragraph. Read-only detection; the pipeline decides whether
   * to physically split the paragraph (fix mode) or just report it (check
   * mode) — see server/src/docx/repair.ts.
   */
  embeddedReferencesHeadingCandidate: {
    paragraphIndex: number;
    beforeText: string;
    headingText: string;
    detected: DetectedEmbeddedHeading;
  } | null;
  /** First body paragraph (after title page and abstract). */
  bodyStartIndex: number;
  headings: ClassifiedHeading[];
  citations: ParsedCitation[];
  references: ParsedReference[];
  matching: MatchingResult;
  /** Candidate block quotations: 40+ word quoted passages. */
  longQuoteCandidates: { paragraphIndex: number; words: number; isIndented: boolean }[];
}

function findFirstPageBreak(model: DocumentModel): number | null {
  for (const p of model.paragraphs) {
    if (p.hasPageBreakAfterInRuns || (p.props.pageBreakBefore && p.index > 0)) {
      return p.props.pageBreakBefore ? p.index : p.index + 1;
    }
  }
  return null;
}

const DATE_RE =
  /^(?:(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},?\s+\d{4}|\d{1,2}\s+(?:January|February|March|April|May|June|July|August|September|October|November|December),?\s+\d{4}|\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4})$/i;
const COURSE_RE = /^[A-Z]{2,6}[- ]?\d{2,4}[A-Z]?\b/;
const INSTITUTION_RE =
  /(university|college|institute|school|academy|department of)/i;
const INSTRUCTOR_RE = /^(dr\.|prof\.?|professor|instructor|mr\.|ms\.|mrs\.)\s/i;

/**
 * Word does not need a literal page-break element to create a title page.
 * A common student-paper layout uses centered metadata followed by enough
 * empty paragraphs for the body to flow onto page 2.  Treat that pattern as
 * a real title page instead of inserting a duplicate one.
 *
 * This deliberately requires a due date plus two other strong metadata
 * signals.  A centered body title followed by prose therefore cannot be
 * mistaken for a title page.
 */
function findInferredTitlePageEnd(model: DocumentModel): number | null {
  const scan = model.paragraphs.slice(0, Math.min(model.paragraphs.length, 30));
  const dueDate = scan.find((p) => !p.isEmpty && DATE_RE.test(p.text.trim()));
  if (!dueDate) return null;

  const titlePageLines = scan.filter((p) => !p.isEmpty && p.index <= dueDate.index);
  if (titlePageLines.length < 5 || titlePageLines.length > 12) return null;
  if (titlePageLines.some((p) => p.text.trim().split(/\s+/).length > 30)) return null;

  const beforeDate = titlePageLines.map((p) => p.text.trim());
  const strongSignals = [
    beforeDate.some((text) => COURSE_RE.test(text)),
    beforeDate.some((text) => INSTITUTION_RE.test(text)),
    beforeDate.some((text) => INSTRUCTOR_RE.test(text)),
  ].filter(Boolean).length;
  if (strongSignals < 2) return null;

  let bodyStart = dueDate.index + 1;
  let blankCount = 0;
  while (bodyStart < model.paragraphs.length && model.paragraphs[bodyStart]!.isEmpty) {
    blankCount++;
    bodyStart++;
  }
  if (bodyStart >= model.paragraphs.length) return null;

  // At least one blank paragraph is expected when no explicit page-break is
  // present. This extra guard keeps a metadata-like list in body prose from
  // triggering title-page detection.
  return blankCount > 0 ? bodyStart : null;
}

function detectTitlePageMetadata(
  model: DocumentModel,
  end: number
): DocumentAnalysis["detectedMetadata"] {
  const meta: DocumentAnalysis["detectedMetadata"] = {};
  const paras = model.paragraphs.slice(0, end).filter((p) => !p.isEmpty);
  for (const p of paras) {
    const text = p.text.trim();
    if (!meta.title && text.length >= 4 && text.length <= 200) {
      // First substantial non-empty line is the best title candidate.
      meta.title = text;
      meta.titleParagraphIndex = p.index;
      continue;
    }
    if (!meta.dueDate && DATE_RE.test(text)) {
      meta.dueDate = text;
      continue;
    }
    if (!meta.courseNumber && COURSE_RE.test(text)) {
      const m = COURSE_RE.exec(text)!;
      meta.courseNumber = m[0].trim();
      const rest = text.slice(m[0].length).replace(/^[:\-–\s]+/, "").trim();
      if (rest) meta.courseName = rest;
      continue;
    }
    if (!meta.institution && INSTITUTION_RE.test(text) && text.length < 120) {
      meta.institution = text;
      continue;
    }
    if (!meta.instructor && INSTRUCTOR_RE.test(text)) {
      meta.instructor = text;
      continue;
    }
    if (
      !meta.author &&
      meta.title &&
      /^[A-ZÀ-Þ][\w'’\-À-ÿ]+(?:\s[A-ZÀ-Þ][\w.'’\-À-ÿ]+){0,4}$/.test(text) &&
      text.length < 80
    ) {
      meta.author = text;
    }
  }
  return meta;
}

export function analyzeDocument(model: DocumentModel, annotatedMode = false): DocumentAnalysis {
  const paras = model.paragraphs;

  // --- Title page ------------------------------------------------------
  const firstBreak = findFirstPageBreak(model);
  let titlePageEnd = 0;
  let hasTitlePage = false;
  if (firstBreak != null && firstBreak <= 30 &&
    !REFERENCES_HEADINGS.test(paras.slice(firstBreak).find((p) => !p.isEmpty)?.text.trim() ?? "")) {
    const chunk = paras.slice(0, firstBreak).filter((p) => !p.isEmpty);
    // A title page is a handful of short lines with no long prose.
    const longProse = chunk.filter((p) => p.text.trim().split(/\s+/).length > 30);
    if (chunk.length >= 1 && chunk.length <= 12 && longProse.length === 0) {
      hasTitlePage = true;
      titlePageEnd = firstBreak;
    }
  }
  if (!hasTitlePage) {
    const inferredEnd = findInferredTitlePageEnd(model);
    if (inferredEnd != null) {
      hasTitlePage = true;
      titlePageEnd = inferredEnd;
    }
  }
  // Even when no title-page break exists, expose a conservative first-page
  // metadata candidate so the configuration form can create a title page.
  // Stop before the first prose-like paragraph to avoid treating body text as
  // metadata.
  let metadataCandidateEnd = 0;
  if (!hasTitlePage) {
    for (let i = 0; i < Math.min(paras.length, 8); i++) {
      const text = paras[i]!.text.trim();
      if (!text) continue;
      const words = text.split(/\s+/).length;
      if (words > 20 || /\([^)]*(?:19|20)\d{2}/.test(text)) break;
      metadataCandidateEnd = i + 1;
    }
  }
  const detectedMetadata = detectTitlePageMetadata(
    model,
    hasTitlePage ? titlePageEnd : metadataCandidateEnd
  );

  // --- Abstract --------------------------------------------------------
  let abstractHeadingIndex: number | null = null;
  const abstractBodyIndexes: number[] = [];
  let keywordsParagraphIndex: number | null = null;
  // A Table of Contents (not a core APA element, but common) can sit
  // between the title page and the Abstract. Without accounting for it,
  // the "only check the first non-empty paragraph" scan below immediately
  // hits "Table of Contents" instead of "Abstract" and gives up — silently
  // failing to detect the Abstract at all. Skip past a leading ToC block by
  // finding its own section-ending page break (or, failing that, its last
  // short page-numbered entry line) before starting the real scan.
  let abstractScanStart = titlePageEnd;
  {
    let i = abstractScanStart;
    while (i < paras.length && paras[i]!.isEmpty) i++;
    if (i < paras.length && /^table\s+of\s+contents$/i.test(paras[i]!.text.trim())) {
      let j = i + 1;
      const tocScanLimit = Math.min(paras.length, i + 60);
      while (
        j < tocScanLimit &&
        !paras[j]!.hasPageBreakAfterInRuns &&
        !paras[j]!.props.pageBreakBefore
      ) {
        j++;
      }
      if (j < tocScanLimit) abstractScanStart = j + 1;
    }
  }
  for (let i = abstractScanStart; i < Math.min(paras.length, abstractScanStart + 8); i++) {
    const p = paras[i]!;
    if (p.isEmpty) continue;
    // Some Word documents repeat the paper title immediately above Abstract.
    const next = paras.slice(i + 1).find((q) => !q.isEmpty);
    if (p.text.trim() === detectedMetadata.title && next && /^abstract$/i.test(next.text.trim())) continue;
    if (/^abstract$/i.test(p.text.trim())) {
      abstractHeadingIndex = i;
      for (let j = i + 1; j < paras.length; j++) {
        const q = paras[j]!;
        if (q.hasPageBreakAfterInRuns || q.props.pageBreakBefore) break;
        if (q.isEmpty) continue;
        if (/^keywords?\s*:/i.test(q.text.trim())) {
          keywordsParagraphIndex = j;
          break;
        }
        if (REFERENCES_HEADINGS.test(q.text.trim()) ||
          (abstractBodyIndexes.length > 0 && classifyParagraph(q, paras, j))) break;
        if (abstractBodyIndexes.length >= 3) break;
        abstractBodyIndexes.push(j);
      }
    }
    break; // only inspect the first non-empty paragraph after the title page
  }

  // --- References section ---------------------------------------------
  let referencesHeadingIndex: number | null = null;
  for (let i = paras.length - 1; i >= 0; i--) {
    const p = paras[i]!;
    if (p.insideTable) continue;
    if (REFERENCES_HEADINGS.test(p.text.trim())) {
      // Require at least one following non-empty paragraph that looks like a
      // reference (contains a (Year) or a URL) to avoid false positives.
      const following = paras.slice(i + 1).filter((q) => !q.isEmpty);
      const looksLikeRefs = following.some((q) => looksLikeReferenceEntry(q.text));
      if (looksLikeRefs || following.length === 0) {
        referencesHeadingIndex = i;
        break;
      }
    }
  }
  const referenceEntryIndexes: number[] = [];
  const annotationIndexes: number[] = [];
  const annotatedBibliography = annotatedMode ||
    (referencesHeadingIndex != null && /^annotated bibliography$/i.test(paras[referencesHeadingIndex]!.text.trim()));
  if (referencesHeadingIndex != null) {
    for (let i = referencesHeadingIndex + 1; i < paras.length; i++) {
      const p = paras[i]!;
      if (p.isEmpty) continue;
      // Stop at a subsequent heading-like paragraph (e.g. Appendix)
      if (/^(appendix|appendices|footnotes|tables|figures)\b/i.test(p.text.trim()) && p.text.trim().length < 30) break;
      if (!annotatedBibliography) {
        referenceEntryIndexes.push(i);
      } else if (/^.{1,180}\(((?:1[6-9]|20)\d{2}[a-z]?|n\.d\.)\)\.?(?:\s|$)/i.test(p.text.trim()) &&
        parseReference(p.text, i).surnames.length > 0) {
        referenceEntryIndexes.push(i);
      } else {
        annotationIndexes.push(i);
      }
    }
  }

  // A standalone heading paragraph was not found. Check for the fused-line
  // pattern (heading label typed after a Shift+Enter at the tail of a body
  // paragraph) so callers can either repair it (fix mode) or report it
  // (check mode) instead of silently missing the whole references section.
  let embeddedReferencesHeadingCandidate: DocumentAnalysis["embeddedReferencesHeadingCandidate"] =
    null;
  if (referencesHeadingIndex == null) {
    const candidate = findEmbeddedReferencesHeadingCandidate(paras);
    if (candidate) {
      embeddedReferencesHeadingCandidate = {
        paragraphIndex: candidate.paragraph.index,
        beforeText: candidate.detected.beforeText,
        headingText: candidate.detected.headingText,
        detected: candidate.detected,
      };
    }
  }

  // --- Body start ------------------------------------------------------
  let bodyStartIndex = titlePageEnd;
  if (keywordsParagraphIndex != null) bodyStartIndex = keywordsParagraphIndex + 1;
  else if (abstractBodyIndexes.length > 0) {
    bodyStartIndex = abstractBodyIndexes[abstractBodyIndexes.length - 1]! + 1;
  } else if (abstractHeadingIndex != null) bodyStartIndex = abstractHeadingIndex + 1;

  // --- Headings --------------------------------------------------------
  const headings = classifyHeadings(model, {
    bodyStartIndex,
    referencesHeadingIndex,
  }).filter((heading) => {
    const isBodyTitle =
      heading.paragraphIndex === bodyStartIndex &&
      detectedMetadata.title != null &&
      heading.text.trim() === detectedMetadata.title.trim();
    return !isBodyTitle;
  });
  normalizeStyleLevels(headings);
  inferAdjacentHeadingLevels(model, headings);
  // Some papers use Heading1 for every tier, expressing nesting through
  // alignment instead. Preserve that distinction instead of centering all.
  const mixedAlignmentStyles = new Set(headings.filter((h) =>
    h.fromStyle && h.level === 1 && paras[h.paragraphIndex]!.props.alignment === "center"
  ).map((h) => paras[h.paragraphIndex]!.styleId));
  for (const h of headings) {
    const p = paras[h.paragraphIndex]!;
    const firstBodyHeading = h === headings[0] && detectedMetadata.title &&
      paras.slice(bodyStartIndex, h.paragraphIndex).every((q) => q.isEmpty ||
        q.text.trim() === detectedMetadata.title!.trim());
    const leftTier = h.fromStyle && p.props.alignment === "left" &&
      mixedAlignmentStyles.has(p.styleId);
    if (h.level === 1 && !h.marker && (firstBodyHeading || leftTier)) {
      h.level = 2;
      h.confidence = "medium";
      h.signals.push(firstBodyHeading
        ? "inferred Level 2: first body heading directly beneath the paper title"
        : "inferred Level 2: left-aligned tier within a mixed-alignment Word heading style");
    }
  }

  // --- Citations (body only, excluding reference list) -----------------
  const citations: ParsedCitation[] = [];
  const refSet = new Set(referenceEntryIndexes);
  for (const p of paras) {
    if (p.isEmpty || refSet.has(p.index)) continue;
    if (p.index < titlePageEnd) continue;
    if (referencesHeadingIndex != null && p.index >= referencesHeadingIndex) continue;
    citations.push(...parseCitations(p.text, p.index));
  }

  // --- References ------------------------------------------------------
  const references: ParsedReference[] = referenceEntryIndexes.map((i) =>
    parseReference(paras[i]!.text, i)
  );

  const matching = matchCitationsToReferences(citations, references);

  // --- Long quotes -----------------------------------------------------
  const longQuoteCandidates: DocumentAnalysis["longQuoteCandidates"] = [];
  for (const p of paras) {
    if (p.isEmpty || refSet.has(p.index) || p.index < bodyStartIndex) continue;
    const quoteMatch = /[“"]([^”"]{150,})[”"]/.exec(p.text);
    if (quoteMatch) {
      const words = quoteMatch[1]!.split(/\s+/).length;
      if (words >= 40) {
        longQuoteCandidates.push({
          paragraphIndex: p.index,
          words,
          isIndented: (p.props.leftIndent ?? 0) >= 700,
        });
      }
    } else if (
      (p.props.leftIndent ?? 0) >= 700 &&
      p.text.trim().split(/\s+/).length >= 40 &&
      !p.hasNumbering
    ) {
      // Already-indented block quote without quotation marks.
      longQuoteCandidates.push({
        paragraphIndex: p.index,
        words: p.text.trim().split(/\s+/).length,
        isIndented: true,
      });
    }
  }

  return {
    titlePageEnd,
    hasTitlePage,
    detectedMetadata,
    abstractHeadingIndex,
    abstractBodyIndexes,
    keywordsParagraphIndex,
    referencesHeadingIndex,
    referenceEntryIndexes,
    annotationIndexes,
    annotatedBibliography,
    embeddedReferencesHeadingCandidate,
    bodyStartIndex,
    headings,
    citations,
    references,
    matching,
    longQuoteCandidates,
  };
}

/** Convenience: paragraph by index or throw. */
export function paraAt(model: DocumentModel, index: number): ParagraphModel {
  const p = model.paragraphs[index];
  if (!p) throw new Error(`Paragraph ${index} out of range`);
  return p;
}
