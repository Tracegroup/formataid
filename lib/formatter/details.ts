import { isEmptyParagraph, isTocContent, paragraphStyle } from "./extract";
import type { Signatory } from "./template-fill";
import { attr, child, descendants, isW, textOf, val, type Element } from "./xml";

// Where the parts of an arbitrary report are (cover, body, sign-off, Limitations, appendices)
// and the details that go on the TCG cover. Claude proposes both; every value is checked
// against the report's own text, and rules fill in when Claude is unavailable.

const WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const EMU_PER_INCH = 914400;

/** One top-level block of the source report, described for Claude and the rules. */
export interface BlockInfo {
  index: number;
  kind: "p" | "tbl" | "other";
  text: string;
  style: string;
  bold: boolean;
  heading: boolean;
  /** Largest picture in the block, in inches (0 if none). */
  imageInches: number;
  pageBreak: boolean;
}

export interface DocumentMap {
  /** First block of the report body (after the cover and table of contents). */
  bodyStart: number;
  /** First and last block of the sign-off (company name, signatures), if any. */
  signOff: [number, number] | null;
  limitationsStart: number | null;
  appendixStart: number | null;
  /** Block holding the cover photo, if any. */
  coverPhoto: number | null;
}

export interface ReportDetails {
  title: string;
  projectReference: string;
  date: string;
  buildingName: string;
  addressLines: string[];
  corporation: string;
  preparedBy: Signatory[];
  reviewedBy: Signatory[];
}

/** Claude's answer, before checking. Block ids are block indexes; -1 and "" mean "not found". */
export interface RawAnalysis {
  bodyStart: number;
  signOffStart: number;
  signOffEnd: number;
  limitationsStart: number;
  appendixStart: number;
  coverPhoto: number;
  title: string;
  projectReference: string;
  date: string;
  buildingName: string;
  addressLines: string[];
  corporation: string;
  preparedBy: Signatory[];
  reviewedBy: Signatory[];
}

export interface AnalyzeInput {
  blocks: BlockInfo[];
  /** Text of the report's page headers and footers (often repeats the project and building). */
  headerFooterText: string;
}

/** Proposes the document map and cover details. Throwing makes the pipeline fall back to rules. */
export type Analyzer = (input: AnalyzeInput) => Promise<{ analysis: RawAnalysis; model: string }>;

export interface Analysis {
  map: DocumentMap;
  details: ReportDetails;
  /** Values Claude proposed that could not be found in the report, so were not used. */
  rejected: string[];
  source: "claude" | "heuristic";
  model?: string;
}

// ---- block description ----

const hasPageBreak = (el: Element) => descendants(el, "br").some((b) => attr(b, "type") === "page") || !!child(child(el, "pPr"), "pageBreakBefore");

function largestImageInches(el: Element): number {
  let max = 0;
  for (const e of Array.from(el.getElementsByTagNameNS(WP, "extent")) as Element[]) {
    const side = Math.min(Number(e.getAttribute("cx")) || 0, Number(e.getAttribute("cy")) || 0) / EMU_PER_INCH;
    if (side > max) max = side;
  }
  return max;
}

function cellText(tbl: Element): string {
  return descendants(tbl, "tr")
    .map((tr) => descendants(tr, "tc").map((tc) => descendants(tc, "p").map(textOf).join(" ").replace(/\s+/g, " ").trim()).join(" | "))
    .join(" / ");
}

export function describeBlocks(els: Element[]): BlockInfo[] {
  return els.map((el, index) => {
    if (isW(el, "p")) {
      const style = paragraphStyle(el);
      const runs = descendants(el, "r").filter((r) => descendants(r, "t").some((t) => (t.textContent ?? "").trim()));
      const bold = runs.length > 0 && runs.every((r) => {
        const b = child(child(r, "rPr"), "b");
        return !!b && val(b) !== "0" && val(b) !== "false";
      });
      return {
        index,
        kind: "p",
        text: textOf(el).replace(/\s+/g, " ").trim(),
        style,
        bold,
        heading: /^(Heading\d|Title)$/i.test(style) || !!child(child(el, "pPr"), "outlineLvl"),
        imageInches: largestImageInches(el),
        pageBreak: hasPageBreak(el),
      };
    }
    return {
      index,
      kind: isW(el, "tbl") ? "tbl" : "other",
      text: isW(el, "tbl") ? cellText(el) : textOf(el).replace(/\s+/g, " ").trim(),
      style: "",
      bold: false,
      heading: false,
      imageInches: largestImageInches(el),
      pageBreak: false,
    };
  });
}

// ---- rules ----

const SIGN_OFF = /^(yours (truly|sincerely|very truly)|sincerely|best regards|kind regards|regards|trace consulting group( ltd\.?)?)[,.]?$/i;
const LIMITATIONS = /^(\d+(\.\d+)*\.?\s*)?(statement of )?limitations?( of (this |the )?report)?\s*[.:]?$/i;
const APPENDIX = /^(\d+(\.\d+)*\.?\s*)?appendi(x|ces)\b/i;

/** First and last block of the table of contents, following its field to where it ends. */
export function tocRange(els: Element[]): [number, number] | null {
  const start = els.findIndex(isTocContent);
  if (start < 0) return null;
  let depth = 0;
  let end = start;
  for (let i = start; i < els.length; i++) {
    for (const f of descendants(els[i], "fldChar")) {
      const type = attr(f, "fldCharType");
      if (type === "begin") depth++;
      else if (type === "end") depth--;
    }
    end = i;
    const nextIsEntry = i + 1 < els.length && descendants(els[i + 1], "pStyle").some((s) => /^TOC\d/i.test(val(s) ?? ""));
    if (depth <= 0 && !nextIsEntry) break;
  }
  return [start, end];
}

/** A paragraph that shows nothing but (at most) a page break. Dropped at the edges of moved sections. */
export function isBlank(el: Element): boolean {
  if (!isW(el, "p")) return false;
  if (isEmptyParagraph(el)) return true;
  if (textOf(el).trim() || descendants(el, "drawing").length || descendants(el, "pict").length || descendants(el, "object").length) return false;
  const markers = ["fldChar", "instrText", "fldSimple", "footnoteReference", "endnoteReference", "commentReference", "ins", "del", "sdt"];
  return !markers.some((m) => descendants(el, m).length) && hasPageBreak(el);
}

const isTitle = (b: BlockInfo) => b.kind === "p" && b.text.length > 0 && b.text.length <= 120;

export function heuristicMap(blocks: BlockInfo[], toc: [number, number] | null): DocumentMap {
  const n = blocks.length;
  let bodyStart = 0;
  if (toc) {
    bodyStart = toc[1] + 1;
  } else {
    // Without a table of contents, the body starts at the first heading, if it comes early enough to be after a cover.
    const first = blocks.findIndex((b) => b.heading && b.style !== "Title" && b.text);
    if (first > 0 && first < Math.max(40, n * 0.3)) bodyStart = first;
  }
  while (bodyStart < n && !blocks[bodyStart].text && !blocks[bodyStart].imageInches && blocks[bodyStart].kind === "p") bodyStart++;
  if (bodyStart >= n) bodyStart = toc ? toc[1] + 1 : 0;

  const after = (from: number, test: (b: BlockInfo) => boolean) => {
    for (let i = from; i < n; i++) if (test(blocks[i])) return i;
    return null;
  };
  const limitationsStart = after(bodyStart + 1, (b) => isTitle(b) && LIMITATIONS.test(b.text));
  const appendixStart = after((limitationsStart ?? bodyStart) + 1, (b) => isTitle(b) && APPENDIX.test(b.text) && (b.heading || b.bold || b.text === b.text.toUpperCase()));
  const sectionEnd = limitationsStart ?? appendixStart ?? n;
  const signStart = after(bodyStart + 1, (b) => b.kind === "p" && SIGN_OFF.test(b.text));
  const signOff: [number, number] | null = signStart !== null && signStart < sectionEnd ? [signStart, sectionEnd - 1] : null;

  let coverPhoto: number | null = null;
  let best = 1.5;
  for (let i = 0; i < bodyStart; i++) {
    if (blocks[i].imageInches > best) {
      best = blocks[i].imageInches;
      coverPhoto = i;
    }
  }
  return { bodyStart, signOff, limitationsStart, appendixStart, coverPhoto };
}

const valid = (v: number, lo: number, hi: number) => Number.isInteger(v) && v >= lo && v < hi;

/** Takes Claude's map where it is consistent, and the rules' answer where it is not. */
export function checkMap(raw: RawAnalysis, rules: DocumentMap, blocks: BlockInfo[], toc: [number, number] | null): DocumentMap {
  const n = blocks.length;
  const minStart = toc ? toc[1] + 1 : 0;
  const bodyStart = valid(raw.bodyStart, minStart, n) ? raw.bodyStart : rules.bodyStart;
  const limitationsStart = raw.limitationsStart === -1 && rules.limitationsStart === null ? null : valid(raw.limitationsStart, bodyStart + 1, n) ? raw.limitationsStart : rules.limitationsStart;
  const afterLim = (limitationsStart ?? bodyStart) + 1;
  const appendixStart = raw.appendixStart === -1 && rules.appendixStart === null ? null : valid(raw.appendixStart, afterLim, n) ? raw.appendixStart : rules.appendixStart !== null && rules.appendixStart >= afterLim ? rules.appendixStart : null;
  const sectionEnd = limitationsStart ?? appendixStart ?? n;
  let signOff: [number, number] | null = null;
  if (raw.signOffStart !== -1 && valid(raw.signOffStart, bodyStart + 1, sectionEnd) && valid(raw.signOffEnd, raw.signOffStart, sectionEnd)) signOff = [raw.signOffStart, raw.signOffEnd];
  else if (raw.signOffStart === -1 && rules.signOff === null) signOff = null;
  else if (rules.signOff && rules.signOff[0] > bodyStart && rules.signOff[1] < sectionEnd) signOff = rules.signOff;
  const coverPhoto = valid(raw.coverPhoto, 0, bodyStart) && blocks[raw.coverPhoto].imageInches > 0.5 ? raw.coverPhoto : rules.coverPhoto !== null && rules.coverPhoto < bodyStart ? rules.coverPhoto : null;
  return { bodyStart, signOff, limitationsStart, appendixStart, coverPhoto };
}

// ---- checking details against the report text ----

export function normalize(s: string): string {
  return s
    .toLowerCase()
    .replace(/[‘’‚′]/g, "'")
    .replace(/[“”„″]/g, '"')
    .replace(/[‐-―−]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

/** Keeps only values that appear in the report; everything else is reported back as rejected. */
export function checkDetails(raw: RawAnalysis, fullText: string): { details: ReportDetails; rejected: string[] } {
  const hay = normalize(fullText);
  const rejected: string[] = [];
  const found = (label: string, v: string): string => {
    const s = (v ?? "").trim();
    if (!s) return "";
    if (hay.includes(normalize(s))) return s;
    rejected.push(`${label} “${s}”`);
    return "";
  };
  const people = (label: string, list: Signatory[]): Signatory[] =>
    (list ?? [])
      .map((p) => ({ name: found(label, p.name), title: (p.title ?? "").trim() && hay.includes(normalize(p.title)) ? p.title.trim() : "" }))
      .filter((p) => p.name)
      .slice(0, 2);
  return {
    details: {
      title: found("Report title", raw.title),
      projectReference: found("Project reference", raw.projectReference),
      date: found("Date", raw.date),
      buildingName: found("Building name", raw.buildingName),
      addressLines: (raw.addressLines ?? []).map((l) => found("Address line", l)).filter(Boolean).slice(0, 3),
      corporation: found("Corporation number", raw.corporation),
      preparedBy: people("Prepared by", raw.preparedBy),
      reviewedBy: people("Reviewed by", raw.reviewedBy),
    },
    rejected,
  };
}

export const EMPTY_DETAILS: ReportDetails = {
  title: "",
  projectReference: "",
  date: "",
  buildingName: "",
  addressLines: [],
  corporation: "",
  preparedBy: [],
  reviewedBy: [],
};
