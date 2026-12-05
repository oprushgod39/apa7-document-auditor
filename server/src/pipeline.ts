import { randomUUID } from "node:crypto";
import { DocxPackage, verifyDocxIntegrity } from "./docx/package.js";
import {
  buildDocumentModel,
  contentFingerprint,
  type ContentFingerprint,
  type DocumentModel,
} from "./docx/model.js";
import {
  ensureParagraphStyle,
  setParagraphStyle,
  removeParagraphStyle,
} from "./docx/edit.js";
import { restoreSoftBreakParagraphs, splitParagraphAtEmbeddedHeading } from "./docx/repair.js";
import { replaceParagraphText } from "./docx/text.js";
import { insertDraftCitations, clearConfirmedDrafts } from "./apa/citations/drafts.js";
import { runEngine, allRules } from "./apa/engine.js";
import { analyzeDocument, type DocumentAnalysis } from "./apa/analysis.js";
import { HEADING_SPECS } from "./apa/rules/headings.js";
import { excerptOf, type Change, type RuleCategory } from "./apa/types.js";
import { buildReport, issueKey, type ComplianceReport } from "./audit/auditor.js";
import { getProvider } from "./verify/crossref.js";
import { CrossrefProvider } from "./verify/crossref.js";
import type { VerificationResult } from "./verify/provider.js";
import {
  readOriginal,
  writeOutput,
  saveSession,
  STAGE_LABELS,
  type Session,
  type ProcessingStageKey,
} from "./store/sessions.js";
import { AppError, Errors } from "./errors.js";
import { log } from "./logging.js";

const ruleCategoryById = new Map<string, RuleCategory>(
  allRules().map((r) => [r.id, r.category])
);

async function stage(
  session: Session,
  key: ProcessingStageKey,
  status: "running" | "done" | "skipped" | "failed"
): Promise<void> {
  const existing = session.stages.find((s) => s.key === key);
  if (existing) existing.status = status;
  else session.stages.push({ key, label: STAGE_LABELS[key], status });
  await saveSession(session);
}

/** Collapse text to an alphanumeric stream for content comparison. */
function collapse(text: string): string {
  return text.toLowerCase().replace(/[^a-z0-9]/g, "");
}

/**
 * Content-preservation guard. Verifies the formatter did not change
 * substantive text: structural counts must match exactly, and any text
 * difference must be explained by the recorded change log (citation
 * mechanics, DOI presentation, heading label, inserted metadata).
 */
export function assertContentPreserved(
  before: ContentFingerprint,
  after: ContentFingerprint,
  changes: Change[]
): void {
  const problems: string[] = [];
  if (before.imageCount !== after.imageCount) {
    problems.push(`images: ${before.imageCount} → ${after.imageCount}`);
  }
  if (before.tableShapes.join(",") !== after.tableShapes.join(",")) {
    problems.push("table structure changed");
  }
  if (before.hyperlinkCount !== after.hyperlinkCount) {
    problems.push(`hyperlinks: ${before.hyperlinkCount} → ${after.hyperlinkCount}`);
  }
  if (before.footnoteCount !== after.footnoteCount) {
    problems.push(`footnotes: ${before.footnoteCount} → ${after.footnoteCount}`);
  }
  if (before.endnoteCount !== after.endnoteCount) {
    problems.push(`endnotes: ${before.endnoteCount} → ${after.endnoteCount}`);
  }
  if (before.equationCount !== after.equationCount) {
    problems.push(`equations: ${before.equationCount} → ${after.equationCount}`);
  }

  // Paragraph-level multiset comparison. Order changes (e.g. alphabetizing
  // the reference list) are allowed; content loss or unexplained edits are
  // not. Textual changes recorded in the change log are replayed onto the
  // "before" paragraphs so that legitimate mechanics fixes reconcile.
  let expectedParas = before.paragraphs
    .map((text, i) => ({
      text: collapse(text),
      paragraphIndex: before.paragraphIndexes[i] ?? i,
    }))
    .filter((p) => p.text.length > 0);
  const actualParas = after.paragraphs.map(collapse).filter((t) => t.length > 0);

  for (const c of changes) {
    if (c.excluded) continue;
    // Replay either the literal before/after, or — when the change log holds
    // a description — the first quoted values inside it (e.g.
    // `"Bibliography", not bold` → `"References", bold`).
    const candidates: [string, string][] = [[collapse(c.before), collapse(c.after)]];
    const qb = /[“"]([^”"]+)[”"]/.exec(c.before);
    const qa = /[“"]([^”"]+)[”"]/.exec(c.after);
    if (qb && qa) candidates.push([collapse(qb[1]!), collapse(qa[1]!)]);
    for (const [b, a] of candidates) {
      if (b.length === 0 || a === b) continue;
      const targetParagraphIndex = c.location?.paragraphIndex;
      let i = targetParagraphIndex == null
        ? -1
        : expectedParas.findIndex(
            (p) => p.paragraphIndex === targetParagraphIndex && p.text.includes(b)
          );
      // Some document-wide or structural changes do not have a paragraph
      // location. Retain the old fallback for those, but never let a located
      // citation edit reconcile against an earlier occurrence of the same
      // author/year text in another paragraph.
      if (i < 0 && targetParagraphIndex == null) {
        i = expectedParas.findIndex((p) => p.text.includes(b));
      }
      if (i >= 0) {
        expectedParas[i]!.text = expectedParas[i]!.text.replace(b, a);
        break;
      }
    }
  }

  const titlePageInsertion = changes.some(
    (c) =>
      !c.excluded &&
      (c.ruleId === "APA-TITLE-001" ||
        c.ruleId === "APA-TITLE-003" ||
        c.ruleId === "APA-TITLE-006")
  );
  // A fused References-heading repair (docx/repair.ts) splits one paragraph
  // into two: the retained-body-text half reconciles normally via the
  // before/after replay above, but the new heading paragraph is a genuinely
  // extra paragraph the substring-replace reconciliation can't produce.
  const referencesHeadingSplit = changes.some(
    (c) => !c.excluded && c.ruleId === "APA-REFERENCE-000"
  );

  const remaining = [...actualParas];
  const missing: string[] = [];
  for (const exp of expectedParas) {
    const i = remaining.indexOf(exp.text);
    if (i >= 0) remaining.splice(i, 1);
    else missing.push(exp.text);
  }
  if (missing.length > 0) {
    problems.push(
      `document text changed beyond recorded modifications (${missing.length} paragraph(s) altered or lost)`
    );
  }
  // Extra paragraphs in the output are only legitimate when title-page
  // metadata was inserted from user-provided values.
  if (remaining.length > 0 && !titlePageInsertion && !referencesHeadingSplit) {
    problems.push(
      `unexpected content appeared in the output (${remaining.length} paragraph(s))`
    );
  }

  if (problems.length > 0) {
    log.error("content-preservation guard tripped", { problems });
    throw new AppError(
      "PROCESSING_FAILED",
      "Formatting was aborted because a safety check detected an unexpected content change. Your original document is unaffected.",
      500
    );
  }
}

/**
 * If `analysis` found a References heading fused onto the tail of a body
 * paragraph via a manual line break (see docx/repair.ts), physically split
 * that paragraph and re-analyze the rebuilt model so every downstream rule
 * (headings, citations, references) sees the corrected structure. No-op,
 * and returns the inputs unchanged, when there is nothing to repair — this
 * is always safe to call, including in check-only contexts where the
 * caller simply won't invoke it.
 *
 * Must run *after* the "before" content fingerprint has been captured
 * (the split is itself a content change, reconciled via the recorded
 * Change through `assertContentPreserved`) and *before* the analysis that
 * drives rule execution.
 */
export async function repairEmbeddedReferencesHeadingIfNeeded(
  pkg: DocxPackage,
  model: DocumentModel,
  analysis: DocumentAnalysis
): Promise<{ model: DocumentModel; analysis: DocumentAnalysis; change: Change | null }> {
  const cand = analysis.embeddedReferencesHeadingCandidate;
  if (!cand) return { model, analysis, change: null };

  const p = model.paragraphs[cand.paragraphIndex]!;
  const combinedBefore = p.text.trim();
  splitParagraphAtEmbeddedHeading(model.documentXml, pkg, p.el, cand.detected);

  const change: Change = {
    id: randomUUID(),
    ruleId: "APA-REFERENCE-000",
    category: "references",
    location: { paragraphIndex: p.index, blockIndex: p.blockIndex, excerpt: excerptOf(combinedBefore) },
    before: combinedBefore,
    after: cand.beforeText,
    reason:
      `The "References" heading was typed after a line break at the end of a body ` +
      `paragraph instead of on its own paragraph; it has been split out so it can be ` +
      `formatted as the reference-list heading.`,
    confidence: 0.9,
    stage: "format",
    timestamp: new Date().toISOString(),
  };

  const newModel = await buildDocumentModel(pkg);
  const newAnalysis = analyzeDocument(newModel, analysis.annotatedBibliography);
  return { model: newModel, analysis: newAnalysis, change };
}

/** Normalize pasted paragraphs before assigning paragraph indexes to rules and UI controls. */
export async function prepareFormatterStructure(
  model: DocumentModel,
  annotatedMode = false
): Promise<{ model: DocumentModel; analysis: DocumentAnalysis; beforeFp: ContentFingerprint; changes: Change[] }> {
  const original = contentFingerprint(model);
  const restored = restoreSoftBreakParagraphs(model);
  const changes: Change[] = [];
  if (restored > 0) {
    model = await buildDocumentModel(model.pkg);
    const normalized = contentFingerprint(model);
    const normalizeWhitespace = (text: string) => text.replace(/\s+/g, " ").trim();
    // Check ordered text including punctuation before taking the new
    // paragraph-level baseline. A split may only change whitespace.
    if (normalizeWhitespace(original.text) !== normalizeWhitespace(normalized.text)) {
      throw new AppError("PROCESSING_FAILED", "Could not restore the document’s paragraph breaks without changing its text.", 500);
    }
    assertContentPreserved({ ...original, paragraphs: normalized.paragraphs }, normalized, []);
    changes.push({
      id: randomUUID(),
      ruleId: "APA-PARA-001",
      category: "paragraph",
      location: { description: "Pasted body paragraphs" },
      before: `Manual line breaks within ${restored} Word paragraph(s)`,
      after: "Separate Word paragraphs at detected prose boundaries",
      reason: "Separate paragraphs can each receive their own first-line indent.",
      confidence: 0.9,
      stage: "format",
      timestamp: new Date().toISOString(),
    });
  }
  const beforeFp = restored ? contentFingerprint(model) : original;
  const repaired = await repairEmbeddedReferencesHeadingIfNeeded(model.pkg, model, analyzeDocument(model, annotatedMode));
  if (repaired.change) changes.push(repaired.change);
  return { model: repaired.model, analysis: repaired.analysis, beforeFp, changes };
}

/** Full processing pipeline for a session. Never mutates the original file. */
export async function processSession(session: Session): Promise<void> {
  const started = Date.now();
  session.status = "processing";
  session.stages = [];
  session.errorMessage = null;
  await saveSession(session);
  try {
    const mode = session.settings.mode;

    // 1. Read + parse the original (a fresh in-memory copy every run).
    await stage(session, "read", "running");
    const originalBuffer = await readOriginal(session);
    const pkg = await DocxPackage.load(originalBuffer);
    let model = await buildDocumentModel(pkg);
    await stage(session, "read", "done");

    const fix = mode !== "check";

    await stage(session, "structure", "running");
    let beforeFp = contentFingerprint(model);
    let analysis = analyzeDocument(model, session.settings.annotatedBibliography);
    const preChanges: Change[] = [];
    if (fix) {
      const prepared = await prepareFormatterStructure(model, session.settings.annotatedBibliography);
      model = prepared.model;
      analysis = prepared.analysis;
      beforeFp = prepared.beforeFp;
      preChanges.push(...prepared.changes);
    }
    // User choices take precedence over inferred heading levels before the
    // heading and paragraph rules run, so all five styles are applied fully.
    if (fix) {
      for (const [index, level] of session.forcedHeadings) {
        if (level === 0 && model.paragraphs[index]) {
          removeParagraphStyle(model.paragraphs[index]!.el);
          model.pkg.markDirty("word/document.xml");
        }
      }
    }
    analysis.headings = analysis.headings.filter((heading) => {
      const selected = session.forcedHeadings.get(heading.paragraphIndex);
      if (selected === 0) return false;
      if (selected != null) heading.level = selected;
      return true;
    });
    session.cachedAnalysis = analysis;
    await saveSession(session);
    await stage(session, "structure", "done");
    await stage(session, "headings", "done");
    await stage(session, "page_format", "done");
    await stage(session, "citations", "done");
    await stage(session, "references", "done");

    // 2. Format (or check-only) run.
    await stage(session, "apply", fix ? "running" : "skipped");
    const formatRun = await runEngine(model, session.settings, {
      fix,
      analysis,
      stage: "format",
      disabledRules: session.disabledRules,
    });
    let changes: Change[] = [...preChanges, ...formatRun.changes];

    // Revalidate approved suggestions against their exact source and
    // destination against the pristine document on every regeneration.
    if (fix && session.report) {
      for (const oldIssue of session.report.issues) {
        if (oldIssue.ruleId !== "APA-REFERENCE-005" || !oldIssue.resolution?.optionId.startsWith("insert:")) continue;
        const targetIndex = Number(oldIssue.resolution.optionId.slice(7));
        const ref = analysis.references.find((r) => r.raw === oldIssue.originalValue);
        const preview = /Possible location: paragraph \d+, “([^”]+)”/.exec(oldIssue.explanation ?? "")?.[1];
        const target = model.paragraphs.find((p) =>
          p.index === targetIndex && preview && excerptOf(p.text, 95) === preview
        ) ?? model.paragraphs.find((p) => preview && excerptOf(p.text, 95) === preview);
        if (!Number.isInteger(targetIndex) || !ref || !target || !ref.year || !ref.surnames[0] ||
          target.index < analysis.bodyStartIndex ||
          (analysis.referencesHeadingIndex != null && target.index >= analysis.referencesHeadingIndex) ||
          analysis.citations.some((c) => c.paragraphIndex === target.index)) continue;
        const citedNames = ref.surnames.map((name) => name.replace(/^\p{L}/u, (letter) => letter.toLocaleUpperCase("en-US")));
        const citation = `(${citedNames[0] ?? ref.surnames[0]}${ref.surnames.length > 2 ? " et al." : ref.surnames.length === 2 ? ` & ${citedNames[1] ?? ref.surnames[1]}` : ""}, ${ref.year})`;
        const original = target.text;
        const trimmed = original.trimEnd();
        const citedText = /[.!?]$/.test(trimmed)
          ? `${trimmed.slice(0, -1)} ${citation}${trimmed.slice(-1)}`
          : `${trimmed} ${citation}`;
        if (replaceParagraphText(target.el, trimmed, citedText)) {
          model.pkg.markDirty("word/document.xml");
          changes.push({
            id: randomUUID(), ruleId: "APA-REFERENCE-005", category: "citations",
            location: { paragraphIndex: target.index, excerpt: excerptOf(original) },
            before: original, after: citedText,
            reason: "Citation location approved by the user.", confidence: 1,
            stage: "resolution", timestamp: new Date().toISOString(),
          });
        }
      }
    }

    if (fix) {
      const draftModel = await buildDocumentModel(pkg);
      clearConfirmedDrafts(draftModel, session.resolutions);
      if (session.settings.draftCitationPlacement && !session.settings.annotatedBibliography &&
        !session.disabledRules.has("APA-CITATION-DRAFT")) {
        const drafts = insertDraftCitations(draftModel, session.resolutions);
        for (const change of drafts) {
          const target = draftModel.paragraphs[change.location.paragraphIndex!];
          const original = model.paragraphs.find((p) => p.el === target?.el);
          if (original) change.location.paragraphIndex = original.index;
        }
        changes.push(...drafts);
      }
    }

    // 3. Apply user-forced heading levels (from prior resolutions).
    if (fix && session.forcedHeadings.size > 0) {
      for (const [paragraphIndex, level] of session.forcedHeadings) {
        const p = model.paragraphs[paragraphIndex];
        if (!p) continue;
        if (level === 0) {
          removeParagraphStyle(p.el);
        } else {
          const spec = HEADING_SPECS[level];
          if (!spec) continue;
          if (model.stylesXml) {
            ensureParagraphStyle(model.stylesXml, spec.styleId, spec.name);
            model.pkg.markDirty("word/styles.xml");
          }
          setParagraphStyle(model.documentXml, p.el, spec.styleId);
        }
        model.pkg.markDirty("word/document.xml");
        changes.push({
          id: `resolution-${paragraphIndex}`,
          ruleId: "APA-HEAD-002",
          category: "headings",
          location: { paragraphIndex },
          before: "Heading level unresolved",
          after: level === 0 ? "Confirmed as normal paragraph" : `Confirmed as Level ${level} heading`,
          reason: "Resolved by you.",
          confidence: 1,
          stage: "resolution",
          timestamp: new Date().toISOString(),
        });
      }
    }
    if (fix) await stage(session, "apply", "done");

    // 4. Save modified package and verify integrity.
    await stage(session, "prepare_output", "running");
    let outputBuffer: Buffer;
    if (fix) {
      outputBuffer = await pkg.save();
      await verifyDocxIntegrity(outputBuffer);
    } else {
      outputBuffer = originalBuffer;
    }

    // 5. Content-preservation guard on the regenerated document.
    const outPkg = await DocxPackage.load(outputBuffer);
    const outModel = await buildDocumentModel(outPkg);
    if (fix) {
      assertContentPreserved(beforeFp, contentFingerprint(outModel), changes);
    }
    await stage(session, "prepare_output", "done");

    // 6. External metadata verification (graceful degradation).
    let verification: VerificationResult[] | null = null;
    const outAnalysis = analyzeDocument(outModel, session.settings.annotatedBibliography);
    outAnalysis.headings = outAnalysis.headings.filter((heading) => {
      const selected = session.forcedHeadings.get(heading.paragraphIndex);
      if (selected === 0) return false;
      if (selected != null) heading.level = selected;
      return true;
    });
    if (
      mode === "format_verify" &&
      session.settings.verifyMetadata &&
      outAnalysis.references.length > 0
    ) {
      await stage(session, "verify_metadata", "running");
      const provider = getProvider();
      if (provider instanceof CrossrefProvider) provider.resetBudget();
      verification = [];
      for (const ref of outAnalysis.references) {
        verification.push(await provider.verify(ref));
      }
      await stage(session, "verify_metadata", "done");
    } else {
      await stage(session, "verify_metadata", "skipped");
    }

    // 7. Independent audit of the OUTPUT document (check-only, no fixes).
    await stage(session, "audit", "running");
    const auditRun = await runEngine(outModel, session.settings, {
      fix: false,
      auditOnly: true,
      analysis: outAnalysis,
      disabledRules: session.disabledRules,
    });

    // Fold verification results into audit issues.
    if (verification) {
      for (const v of verification) {
        if (v.status === "verified" || v.status === "unverified") continue;
        const ref = outAnalysis.references.find(
          (r) => r.paragraphIndex === v.referenceIndex
        );
        if (!ref) continue;
        const isMismatch = v.status === "mismatch";
        auditRun.issues.push({
          id: `verify-${v.referenceIndex}`,
          ruleId: "APA-REFERENCE-VERIFY",
          category: "references",
          severity: isMismatch ? "warning" : "info",
          status: isMismatch ? "user_review" : v.status === "provider_unavailable" ? "unverified" : "warning",
          message: isMismatch
            ? `Reference metadata differs from the ${v.provider} record.`
            : v.status === "provider_unavailable"
              ? "External metadata verification temporarily unavailable."
              : `Reference verified with minor differences (${Math.round(v.confidence * 100)}%).`,
          explanation: v.differences
            ?.map(
              (d) => `${d.field} — document: “${d.documentValue}” / verified: “${d.verifiedValue}”`
            )
            .join("; ") ?? v.note,
          location: { paragraphIndex: v.referenceIndex, excerpt: ref.raw.slice(0, 80) },
          confidence: v.confidence,
          autoFixable: false,
          userResolutionRequired: isMismatch,
          resolutionOptions: isMismatch
            ? [
                { id: "document_correct", label: "My entry is correct", description: "Keep the document values." },
                { id: "will_fix", label: "I will correct it", description: "I will update the reference to the verified values." },
              ]
            : undefined,
        });
      }
    }

    const report = buildReport(
      auditRun,
      changes,
      verification,
      session.resolutions,
      new Map([...ruleCategoryById, ["APA-REFERENCE-VERIFY", "references" as RuleCategory]])
    );
    await stage(session, "audit", "done");

    if (fix) await writeOutput(session, outputBuffer);
    session.report = report;
    session.changes = changes;
    session.verification = verification;
    session.status = "ready";
    await saveSession(session);
    log.info("processing complete", {
      sessionId: session.id,
      mode,
      ms: Date.now() - started,
      rules: auditRun.ruleResults.length,
      issues: auditRun.issues.length,
      changes: changes.length,
    });
  } catch (err) {
    session.status = "error";
    session.errorMessage =
      err instanceof AppError ? err.userMessage : Errors.internal().userMessage;
    for (const s of session.stages) {
      if (s.status === "running") s.status = "failed";
    }
    await saveSession(session);
    log.error("processing failed", {
      sessionId: session.id,
      code: err instanceof AppError ? err.code : "INTERNAL",
      error: err instanceof Error ? err.message : String(err),
    });
    if (!(err instanceof AppError)) throw Errors.internal();
    throw err;
  }
}

/** Record a user resolution; heading levels are captured for regeneration. */
export function applyResolution(
  session: Session,
  key: string,
  optionId: string,
  note?: string
): void {
  session.resolutions.set(key, { optionId, note });
  const report = session.report;
  if (!report) return;
  const issue = report.issues.find((i) => issueKey(i) === key);
  if (issue) {
    issue.resolution = { optionId, note };
    (issue as { resolved: boolean }).resolved = true;
    if (
      issue.ruleId === "APA-HEAD-002" ||
      issue.ruleId === "APA-HEAD-003"
    ) {
      const idx = issue.location?.paragraphIndex;
      const m = /^level([1-5])$/.exec(optionId);
      if (idx != null && m) {
        session.forcedHeadings.set(idx, Number.parseInt(m[1]!, 10));
      } else if (idx != null && optionId === "normal") {
        session.forcedHeadings.set(idx, 0);
      }
    }
  }
  // Recompute report state and the supplementary percentage.
  const unresolved = report.issues.filter(
    (i) => i.userResolutionRequired && i.resolution == null
  );
  report.unresolvedCount = unresolved.length;
  report.state = unresolved.length === 0 ? "apa_validated" : "review_required";
  if (report.applicableRules > 0) {
    const openRules = new Set(
      report.issues
        .filter(
          (i) =>
            (i.userResolutionRequired && i.resolution == null) ||
            (i.severity === "error" && i.status === "fail")
        )
        .map((i) => i.ruleId)
    );
    report.rulesResolvedPercent = Math.round(
      ((report.applicableRules - openRules.size) / report.applicableRules) * 100
    );
  }
}
