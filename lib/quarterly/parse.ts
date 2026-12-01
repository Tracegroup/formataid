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
  preparedBy: { name: string; title: string };
  /** Counts printed on the cover, when present. */
  cover: { total: number; resolved: number } | null;
  keyIssues: KeyIssue[];
  tracker: TrackerItem[];
  /** The whole report as plain text, for the AI summary. */
  text: string;
}

const MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];

/** "July/August 2026" sorts by its last month. Null when the text has no month and year. */
export function monthOrder(text: string): number | null {
  const months = text.toLowerCase().match(new RegExp(MONTHS.join("|"), "g"));
  const year = text.match(/\b20\d\d\b/);
  if (!months || !year) return null;
  return Number(year[0]) * 12 + MONTHS.indexOf(months[months.length - 1]);
}

/** Statuses are free text ("Resolved / Monitoring"), so only the leading word decides that work is done. */
export function bucketOf(status: string): Bucket {
  if (/^(resolved|completed?)\b/i.test(status)) return "resolved";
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

export async function parseMonthlyReport(data: Buffer, filename: string, discipline: Discipline): Promise<MonthlyReport> {
  const fail = (problem: string) => new FormatInputError(`“${filename}”: ${problem}`);
  const pkg = await DocxPackage.load(data).catch((err) => {
    throw err instanceof FormatInputError ? fail(err.message) : err;
  });
  const body = descendants(await pkg.xml("word/document.xml"), "body")[0];
  if (!body) throw fail("the document has no body.");

  const lines = linesOf(body);
  const titles = lines.slice(0, 15).join("\n");
  if (!/maintenance review report/i.test(titles)) throw fail("this is not a Maintenance Review Report.");
  const actual: Discipline = /electrical maintenance review/i.test(titles) ? "electrical" : "mechanical";
  if (actual !== discipline) throw fail(`this is a report of type ${actual} but was added under ${discipline}.`);

  const tables = descendants(body, "tbl").map(rowsOf);
  const withHeader = (re: RegExp) => tables.find((t) => re.test((t[0] ?? []).map((c) => c.join(" ")).join("|")));
  const label = (name: string) => tables.flat().find((r) => r.length >= 2 && new RegExp(`^${name}:?$`, "i").test(r[0].join(" ")))?.[1] ?? [];

  const month = label("Reporting Month").join(" ");
  const order = monthOrder(month);
  if (order === null) throw fail("the Reporting Month was not found on the cover.");
  const address = label("Address").join(", ");
  if (!address) throw fail("the Address was not found on the cover.");
  const [name = "", ...title] = label("Prepared By");

  const trackerRows = withHeader(/^issue.*\|first noted\|.*\|work status\|/i);
  if (!trackerRows) throw fail("the Issues and Work Order Tracker table was not found.");
  const tracker = trackerRows
    .slice(1)
    .filter((r) => r.length >= 5 && r[0].length)
    .map((r) => ({ issue: r[0].join(" "), firstNoted: r[1].join(" "), status: r[3].join(" "), notes: r[4].join("\n") }));

  const keyIssues = (withHeader(/^risk\|issue\|action/i) ?? [])
    .slice(1)
    .filter((r) => r.length >= 3 && r[1].length)
    .map((r) => ({ risk: r[0].join(" ").toUpperCase(), issue: r[1].join("\n"), action: r[2].join("\n") }));

  // Cover counts are cells like ["39", "Total Items"].
  const count = (re: RegExp) => Number(tables.flat(2).find((c) => c.length === 2 && /^\d+$/.test(c[0]) && re.test(c[1]))?.[0] ?? NaN);
  const total = count(/^total items/i);
  const resolved = count(/^resolved/i);

  return {
    filename,
    discipline,
    address,
    corporation: label("Corporation Number").join(" "),
    month,
    order,
    preparedBy: { name, title: title.join(", ") },
    cover: Number.isNaN(total) || Number.isNaN(resolved) ? null : { total, resolved },
    keyIssues,
    tracker,
    text: lines.join("\n"),
  };
}
