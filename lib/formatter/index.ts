import { readFile } from "node:fs/promises";
import path from "node:path";
import { applyClassification, summaryWarnings, type ChangeEntry, type FormatSummary } from "./apply";
import { DocxPackage, FormatInputError } from "./docx-io";
import { StyleView, extractItems, type Item } from "./extract";
import { NumberingView, installTemplateLists, templateLists } from "./numbering";
import { heuristicClassification, type Classification } from "./roles";
import type { Analyzer } from "./details";
import { rebuildReport } from "./rebuild";
import { syncStyles } from "./styles-sync";
import { requestFieldUpdate } from "./template-fill";
import { assertSameContent, fingerprint } from "./verify";
import { descendants, elementChildren, isW, textOf, val } from "./xml";

export type { ChangeEntry, FormatSummary } from "./apply";
export { FormatInputError } from "./docx-io";
export { ContentChangedError } from "./verify";
export type { Classification } from "./roles";
export type { Analyzer, ReportDetails } from "./details";

/** Decides the role of each paragraph/table. Throwing makes the pipeline fall back to heuristics. */
export type Classifier = (items: Item[]) => Promise<Classification>;

export interface FormatResult {
  buffer: Buffer;
  summary: FormatSummary;
  changes: ChangeEntry[];
  warnings: string[];
  classifiedBy: "claude" | "heuristic";
  model?: string;
  /** "format": restyled in place (started from the TCG template); "rebuild": moved into a fresh copy of the template. */
  mode: "format" | "rebuild";
}

let templateBytes: Promise<Buffer> | null = null;
function templateBuffer(): Promise<Buffer> {
  templateBytes ??= readFile(path.join(process.cwd(), "templates", "tcg-report-template.docx"));
  return templateBytes;
}

// Read-only: the in-place formatter only copies styles and lists from it.
let templateCache: Promise<DocxPackage> | null = null;
function loadTemplate(): Promise<DocxPackage> {
  templateCache ??= templateBuffer().then((b) => DocxPackage.load(b));
  return templateCache;
}

/** A draft started from the TCG template still has its cover table and Text styles. */
async function startedFromTemplate(pkg: DocxPackage): Promise<boolean> {
  if (!pkg.has("word/styles.xml") || !pkg.has("word/numbering.xml")) return false;
  const styles = await pkg.xml("word/styles.xml");
  if (!descendants(styles, "style").some((s) => s.getAttribute("w:styleId") === "Text1")) return false;
  const doc = await pkg.xml("word/document.xml");
  const body = elementChildren(doc.documentElement!).find((e) => isW(e, "body"));
  const firstTable = body ? elementChildren(body).slice(0, 5).find((e) => isW(e, "tbl")) : undefined;
  const usesText = descendants(doc, "pStyle").some((s) => /^Text[1-5]$/.test(val(s) ?? ""));
  return !!firstTable && /project reference/i.test(textOf(firstTable)) && usesText;
}

/**
 * Formats any report to TCG standards. Drafts started from the TCG template are restyled in place;
 * anything else is rebuilt into a fresh copy of the template.
 */
export async function processReport(input: Buffer | Uint8Array, opts: { classify?: Classifier; analyze?: Analyzer; mode?: "auto" | "format" | "rebuild" } = {}): Promise<FormatResult> {
  let mode = opts.mode ?? "auto";
  if (mode === "auto") mode = (await startedFromTemplate(await DocxPackage.load(input))) ? "format" : "rebuild";
  if (mode === "format") return formatReport(input, opts);
  return rebuildReport(input, await templateBuffer(), opts);
}

export async function formatReport(input: Buffer | Uint8Array, opts: { classify?: Classifier } = {}): Promise<FormatResult> {
  const warnings: string[] = [];
  const [pkg, tpl] = await Promise.all([DocxPackage.load(input), loadTemplate()]);

  const doc = await pkg.xml("word/document.xml");
  const body = elementChildren(doc.documentElement!).find((e) => isW(e, "body"));
  if (!body) throw new FormatInputError("The document has no body.");
  if (!pkg.has("word/styles.xml")) throw new FormatInputError("The document has no styles part; open and re-save it in Word first.");
  if (!pkg.has("word/numbering.xml")) throw new FormatInputError("The document has no numbering part; it does not look like it was started from the TCG template.");

  const styles = await pkg.xml("word/styles.xml");
  const numbering = await pkg.xml("word/numbering.xml");
  const before = fingerprint(doc);

  const items = extractItems(body, new StyleView(styles), new NumberingView(numbering));
  if (!items.some((i) => i.type === "p" && !i.empty)) throw new FormatInputError("No report body was found to format.");
  if (!items.some((i) => i.region === "limitations")) warnings.push("No “Limitations” section was found; everything after the table of contents was treated as the report body.");

  let cls: Classification;
  if (opts.classify) {
    try {
      cls = await opts.classify(items);
    } catch (err) {
      warnings.push(`AI classification failed (${err instanceof Error ? err.message : "unknown error"}); rule-based formatting was used instead. Check headings and bullets closely.`);
      cls = heuristicClassification(items);
    }
  } else {
    cls = heuristicClassification(items);
  }

  const tplNumbering = await tpl.xml("word/numbering.xml");
  const lists = installTemplateLists(numbering, tplNumbering);
  const added = syncStyles(styles, await tpl.xml("word/styles.xml"), templateLists(tplNumbering).ids, lists);
  if (added.some((id) => id.startsWith("Text"))) warnings.push("This document was missing TCG text styles; they were added from the template.");

  const { summary, changes } = applyClassification(items, cls, lists);
  if (pkg.has("word/settings.xml")) requestFieldUpdate(await pkg.xml("word/settings.xml"));

  assertSameContent(before, fingerprint(doc), summary.emptyParagraphsRemoved);

  warnings.push(...summaryWarnings(summary));

  return { buffer: await pkg.save(), summary, changes, warnings, classifiedBy: cls.source, model: cls.model, mode: "format" };
}
