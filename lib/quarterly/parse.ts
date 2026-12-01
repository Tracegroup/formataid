import { DocxPackage, FormatInputError } from "../formatter/docx-io";
import { child, children, descendants, elementChildren, isW, textOf, type Element } from "../formatter/xml";

export type Discipline = "mechanical" | "electrical";
export type Bucket = "resolved" | "progress" | "outstanding";

export interface TrackerItem {
  issue: string;
  firstNoted: string;
  status: string;
  notes: string;
}

export interface KeyIssue {
  risk: string;
  issue: string;
  action: string;
}

/** One monthly maintenance review report, read word-for-word. */
export interface MonthlyReport {
  filename: string;
  discipline: Discipline;
  address: string;
  corporation: string;
  month: string;
  /** Sortable: year * 12 + month. */
  order: number;
  /** Counts printed on the cover, when present. */
  cover: { total: number; resolved: number } | null;
  keyIssues: KeyIssue[];
  tracker: TrackerItem[];
  /** The whole report as plain text, for the AI summary. */
  text: string;
  /** Read from a PDF by AI, so the wording is not guaranteed. */
  ocr: boolean;
}

/** What the AI transcribes from a PDF report. */
export interface PdfReading {
  title: string;
  address: string;
  corporation: string;
  month: string;
  /** -1 when not printed on the cover. */
  coverTotal: number;
  coverResolved: number;
  keyIssues: KeyIssue[];
  tracker: (TrackerItem & { quoteStatus: string })[];
  otherText: string;
}

export type PdfReader = (pdf: Buffer, filename: string) => Promise<PdfReading>;

export const UNREADABLE = "[illegible]";

const MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];

const MONTH = new RegExp(`\\b(?:${MONTHS.map((m) => `${m}|${m.slice(0, 3)}`).join("|")}|sept)\\b`, "g");

/** "July/August 2026" and "Aug 2026" both sort as August. Null when the text has no month and year. */
export function monthOrder(text: string): number | null {
  const months = text.toLowerCase().match(MONTH);
  const year = text.match(/\b20\d\d\b/);
  if (!months || !year) return null;
  return Number(year[0]) * 12 + MONTHS.findIndex((m) => m.startsWith(months[months.length - 1].slice(0, 3)));
}

/** Statuses are free text ("Resolved / Monitoring"), so only the leading words decide that work is done or in progress. */
export function bucketOf(status: string): Bucket {
  if (/^(resolved|completed?)\b/i.test(status)) return "resolved";
  if (/^in progress\b/i.test(status)) return "progress";
  if (/outstanding|required|not submitted/i.test(status)) return "outstanding";
  return "progress";
}

const paragraphs = (el: Element) => descendants(el, "p").map((p) => textOf(p).trim()).filter(Boolean);

function rowsOf(tbl: Element): string[][][] {
  return children(tbl, "tr").map((tr) => children(tr, "tc").map(paragraphs));
}

function linesOf(el: Element): string[] {
  return elementChildren(el).flatMap((c) => {
    if (isW(c, "p")) return textOf(c).trim() || [];
    if (isW(c, "tbl")) return rowsOf(c).map((r) => r.map((cell) => cell.join(" / ")).join(" | "));
    const content = isW(c, "sdt") ? child(c, "sdtContent") : null;
    return content ? linesOf(content) : [];
  });
}

const problemIn = (filename: string, problem: string) => new FormatInputError(`“${filename}”: ${problem}`);

type Fields = Omit<MonthlyReport, "filename" | "discipline" | "order" | "tracker"> & { titles: string; tracker: TrackerItem[] | null };

/** The checks every report must pass, whatever file type it came from. */
function checkedReport({ titles, tracker, ...fields }: Fields, filename: string, discipline: Discipline): MonthlyReport {
  if (!/maintenance review report/i.test(titles)) throw problemIn(filename, "this is not a Maintenance Review Report.");
  const actual: Discipline = /electrical maintenance review/i.test(titles) ? "electrical" : "mechanical";
  if (actual !== discipline) throw problemIn(filename, `this is a report of type ${actual} but was added under ${discipline}.`);
  const order = monthOrder(fields.month);
  if (order === null) throw problemIn(filename, "the Reporting Month was not found on the cover.");
  if (!fields.address) throw problemIn(filename, "the Address was not found on the cover.");
  if (!tracker) throw problemIn(filename, "the Issues and Work Order Tracker table was not found.");
  return { ...fields, filename, discipline, order, tracker };
}

async function parsePdf(data: Buffer, filename: string, discipline: Discipline, readPdf: PdfReader): Promise<MonthlyReport> {
  const r = await readPdf(data, filename);
  const row = (...cells: string[]) => cells.join(" | ");
  return checkedReport(
    {
      titles: r.title,
      address: r.address,
      corporation: r.corporation,
      month: r.month,
      cover: r.coverTotal < 0 || r.coverResolved < 0 ? null : { total: r.coverTotal, resolved: r.coverResolved },
      keyIssues: r.keyIssues.map((k) => ({ ...k, risk: k.risk.toUpperCase() })),
      tracker: r.tracker.length ? r.tracker.map(({ issue, firstNoted, status, notes }) => ({ issue, firstNoted, status, notes })) : null,
      text: [
        r.title,
        row(r.address, r.corporation, r.month),
        r.otherText,
        "Risk | Issue | Action Required",
        ...r.keyIssues.map((k) => row(k.risk, k.issue, k.action)),
        "Issue / Scope | First Noted | Quote Status | Work Status | Reference / Notes",
        ...r.tracker.map((t) => row(t.issue, t.firstNoted, t.quoteStatus, t.status, t.notes)),
      ].join("\n"),
      ocr: true,
    },
    filename,
    discipline
  );
}

export async function parseMonthlyReport(data: Buffer, filename: string, discipline: Discipline, readPdf: PdfReader): Promise<MonthlyReport> {
  // The PDF marker may follow a few stray bytes.
  if (data.subarray(0, 1024).includes("%PDF-")) return parsePdf(data, filename, discipline, readPdf);

  const fail = (problem: string) => problemIn(filename, problem);
  const pkg = await DocxPackage.load(data).catch((err) => {
    throw err instanceof FormatInputError ? fail(err.message) : err;
  });
  const body = descendants(await pkg.xml("word/document.xml"), "body")[0];
  if (!body) throw fail("the document has no body.");

  const lines = linesOf(body);

  const tables = descendants(body, "tbl").map(rowsOf);
  const withHeader = (re: RegExp) => tables.find((t) => re.test((t[0] ?? []).map((c) => c.join(" ")).join("|")));
  const label = (name: string) => tables.flat().find((r) => r.length >= 2 && new RegExp(`^${name}:?$`, "i").test(r[0].join(" ")))?.[1] ?? [];

  const trackerRows = withHeader(/^issue.*\|first noted\|.*\|work status\|/i);
  const tracker = trackerRows
    ?.slice(1)
    .filter((r) => r.length >= 5 && r[0].length)
    .map((r) => ({ issue: r[0].join(" "), firstNoted: r[1].join(" "), status: r[3].join(" "), notes: r[4].join("\n") }));

  const keyIssues = (withHeader(/^risk\|issue\|(recommended )?action/i) ?? [])
    .slice(1)
    .filter((r) => r.length >= 3 && r[1].length)
    .map((r) => ({ risk: r[0].join(" ").toUpperCase(), issue: r[1].join("\n"), action: r[2].join("\n") }));

  // Cover counts are cells like ["39", "Total Items"].
  const count = (re: RegExp) => Number(tables.flat(2).find((c) => c.length === 2 && /^\d+$/.test(c[0]) && re.test(c[1]))?.[0] ?? NaN);
  const total = count(/^total items/i);
  const resolved = count(/^resolved/i);

  return checkedReport(
    {
      titles: lines.slice(0, 15).join("\n"),
      address: label("Address").join(", "),
      corporation: label("Corporation Number").join(" "),
      month: label("Reporting Month").join(" "),
      cover: Number.isNaN(total) || Number.isNaN(resolved) ? null : { total, resolved },
      keyIssues,
      tracker: tracker ?? null,
      text: lines.join("\n"),
      ocr: false,
    },
    filename,
    discipline
  );
}
