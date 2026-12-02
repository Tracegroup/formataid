import { readFile } from "node:fs/promises";
import path from "node:path";
import { DocxPackage, FormatInputError } from "../formatter/docx-io";
import { descendants, parseXml, serializeXml } from "../formatter/xml";
import { UNREADABLE, bucketOf, monthOrder, parseMonthlyReport, type Bucket, type Discipline, type MonthlyReport, type PdfReader, type TrackerItem } from "./parse";

export interface Narrative {
  timeline: { visit: string; action: string; outcome: string }[];
  systems: { name: string; status: "GREEN" | "AMBER" | "RED"; note: string }[];
  forwardLook: { item: string; expectedAction: string; priority: string }[];
  /** Headline results for At a Glance and Value Delivered, e.g. { value: "$40K+", label: "Repair value managed" }. */
  highlights: { value: string; label: string }[];
  mechanicalContractor: string;
  electricalContractor: string;
}

export type Narrator = (reports: MonthlyReport[]) => Promise<{ narrative: Narrative; model: string }>;

export interface SourceFile {
  data: Buffer;
  filename: string;
  discipline: Discipline;
}

export interface QuarterlyResult {
  buffer: Buffer;
  filename: string;
  warnings: string[];
  model: string;
}

const DISCIPLINES: { id: Discipline; label: string }[] = [
  { id: "mechanical", label: "Mechanical" },
  { id: "electrical", label: "Electrical" },
];

// Colours of TMG's monthly Maintenance Review Report.
const PURPLE = "6B2D7B";
const NAVY = "1B365D";
const GREY = "666666";
const BLACK = "000000";
const WHITE = "FFFFFF";
const DARK_RED = "9C0006";
const PALE_GREEN = "C6EFCE";
const PALE_ORANGE = "FBE5D6";
const PALE_RED = "FFC7CE";
const RISK_FILL: Record<string, string> = { HIGH: PALE_RED, MEDIUM: "FFEB9C", LOW: "EAEEF0" };
const RISKS = Object.keys(RISK_FILL);
const riskRank = (risk: string) => (RISKS.includes(risk) ? RISKS.indexOf(risk) : RISKS.length);
const HEALTH = {
  GREEN: { label: "Operating normally", fill: PALE_GREEN },
  AMBER: { label: "Action pending", fill: PALE_ORANGE },
  RED: { label: "Urgent", fill: PALE_RED },
};
const BUCKETS: { id: Bucket; title: string; fill: string }[] = [
  { id: "resolved", title: "Resolved / Completed", fill: PALE_GREEN },
  { id: "progress", title: "In Progress", fill: PALE_ORANGE },
  { id: "outstanding", title: "Outstanding", fill: PALE_RED },
];

// ---- WordprocessingML helpers, matching the look of TMG's monthly report ----

const esc = (s: string) =>
  s
    // Control characters are not allowed in XML.
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");

interface RunStyle {
  bold?: boolean;
  color?: string;
  /** Half-points. */
  size?: number;
}

function run(text: string, { bold, color = BLACK, size = 17 }: RunStyle = {}): string {
  const rPr = `<w:rPr>${bold ? "<w:b/><w:bCs/>" : ""}<w:color w:val="${color}"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`;
  const t = text
    .split("\n")
    .map((line) => `<w:t xml:space="preserve">${esc(line)}</w:t>`)
    .join("<w:br/>");
  return `<w:r>${rPr}${t}</w:r>`;
}

const para = (runs: string, pPr = "") => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`;
const spacing = (before: number, after: number) => `<w:spacing w:before="${before}" w:after="${after}"/>`;
const CENTER = '<w:jc w:val="center"/>';
const heading = (text: string) =>
  para(
    run(text, { bold: true, color: WHITE, size: 22 }),
    `<w:pStyle w:val="Heading1"/><w:keepNext/><w:shd w:val="clear" w:color="auto" w:fill="${NAVY}"/>${spacing(300, 160)}`
  );
const subheading = (text: string) => para(run(text, { bold: true, color: NAVY, size: 22 }), `<w:keepNext/>${spacing(160, 100)}`);

interface Cell {
  xml: string;
  fill?: string;
  span?: number;
  border?: string | null;
}

const textCell = (text: string, style: RunStyle = {}, fill?: string, center = false): Cell => ({ xml: para(run(text, style), center ? CENTER : ""), fill });

function tableXml(widths: number[], rows: Cell[][], headerRow = false): string {
  const body = rows.map((cells, i) => {
    let col = 0;
    const tcs = cells.map(({ xml, fill, span = 1, border = "CCCCCC" }) => {
      const w = widths.slice(col, (col += span)).reduce((a, b) => a + b, 0);
      const edges = ["top", "left", "bottom", "right"]
        .map((e) => (border ? `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="${border}"/>` : `<w:${e} w:val="nil"/>`))
        .join("");
      return (
        `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ""}<w:tcBorders>${edges}</w:tcBorders>` +
        (fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : "") +
        `<w:tcMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>` +
        `${fill ? '<w:vAlign w:val="center"/>' : ""}</w:tcPr>${xml}</w:tc>`
      );
    });
    return `<w:tr><w:trPr><w:cantSplit/>${headerRow && i === 0 ? "<w:tblHeader/>" : ""}</w:trPr>${tcs.join("")}</w:tr>`;
  });
  const total = widths.reduce((a, b) => a + b, 0);
  return `<w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${widths
    .map((w) => `<w:gridCol w:w="${w}"/>`)
    .join("")}</w:tblGrid>${body.join("")}</w:tbl>`;
}

const headerCells = (labels: string[]) => labels.map((l) => textCell(l, { bold: true, color: WHITE }, PURPLE));
/** A full-width Mechanical / Electrical divider row. */
const band = (label: string, span: number): Cell => ({
  xml: para(run(label, { bold: true, color: PURPLE }), "<w:keepNext/>"),
  fill: "F3E8F9",
  span,
});
const riskCell = (risk: string) => textCell(risk, { bold: true, color: risk === "LOW" ? BLACK : DARK_RED }, RISK_FILL[risk], true);

// ---- Data ----

const key = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, "");

/** Months differ in how much of the address they print ("…, Thornhill" / "…, Thornhill, ON L3T 0G7"), so with the same corporation one may extend the other. */
function sameBuilding(a: MonthlyReport, b: MonthlyReport): boolean {
  const [x, y] = [key(a.address), key(b.address)];
  if (!a.corporation || !b.corporation) return x === y;
  return key(a.corporation) === key(b.corporation) && (x.startsWith(y) || y.startsWith(x));
}

/** Cross-checks reports sorted by month. Different buildings are refused; everything else is reported for the user to check. */
export function checkReports(reports: MonthlyReport[]): string[] {
  const warnings: string[] = [];
  const [first] = reports;
  for (const r of reports) {
    if (!sameBuilding(r, first)) {
      throw new FormatInputError(
        `The reports are for different buildings: “${first.filename}” is ${first.address} (${first.corporation}), “${r.filename}” is ${r.address} (${r.corporation}).`
      );
    }
  }
  const months = DISCIPLINES.map(({ id }) => reports.filter((r) => r.discipline === id).map((r) => r.month).join(", "));
  if (months[0] && months[1] && months[0] !== months[1]) {
    warnings.push(`The mechanical reports cover ${months[0]}; the electrical reports cover ${months[1]}.`);
  }

  for (const { id, label } of DISCIPLINES) {
    if (!reports.some((r) => r.discipline === id)) {
      warnings.push(`No ${label.toLowerCase()} reports were added, so the report does not cover ${label.toLowerCase()} systems.`);
      continue;
    }
    const own = reports.filter((r) => r.discipline === id);
    const latest = own[own.length - 1];
    own.forEach((r, i) => {
      if (i && r.order === own[i - 1].order) warnings.push(`${label}: two reports are for ${r.month} (“${own[i - 1].filename}” and “${r.filename}”).`);
    });
    if (latest.cover) {
      const resolved = latest.tracker.filter((t) => bucketOf(t.status) === "resolved").length;
      if (latest.cover.total !== latest.tracker.length || latest.cover.resolved !== resolved) {
        warnings.push(
          `${label}: the ${latest.month} cover says ${latest.cover.total} items with ${latest.cover.resolved} resolved, but its tracker has ${latest.tracker.length} with ${resolved} resolved. The tracker was used.`
        );
      }
    }
    if (!latest.keyIssues.length) warnings.push(`${label}: no Key Issues table was found in the ${latest.month} report.`);
    const current = new Set(latest.tracker.map((t) => key(t.issue)));
    const dropped = new Map(
      own
        .flatMap((r) => r.tracker)
        .filter((t) => !current.has(key(t.issue)))
        .map((t) => [key(t.issue), t.issue])
    );
    if (dropped.size) {
      warnings.push(`${label}: in an earlier tracker but not in ${latest.month} (renamed or removed?), so not listed: ${[...dropped.values()].join("; ")}.`);
    }
  }
  return warnings;
}

const numbersIn = (s: string): string[] => s.match(/\d+(?:[.,]\d+)*/g) ?? [];

/** AI sentences containing a figure (date, price, quote number…) that no report contains. */
export function unsupportedFigures(n: Narrative, reports: MonthlyReport[]): string[] {
  const known = new Set(reports.flatMap((r) => numbersIn(r.text)));
  const texts = [
    ...n.timeline.flatMap((t) => [t.visit, t.action, t.outcome]),
    ...n.systems.map((s) => s.note),
    ...n.forwardLook.flatMap((f) => [f.item, f.expectedAction]),
    ...n.highlights.map((h) => h.label),
  ];
  return texts.filter((t) => numbersIn(t).some((x) => !known.has(x)));
}

export async function buildQuarterly(
  files: SourceFile[],
  period: { quarter: number; year: number; preparedBy: { name: string; title: string }; propertyManager: string },
  narrate: Narrator,
  readPdf: PdfReader
): Promise<QuarterlyResult> {
  const reports = (await Promise.all(files.map((f) => parseMonthlyReport(f.data, f.filename, f.discipline, readPdf)))).sort((a, b) => a.order - b.order);
  if (!reports.length) throw new FormatInputError("Add at least one report.");
  const disciplines = DISCIPLINES.filter(({ id }) => reports.some((r) => r.discipline === id));
  const warnings = checkReports(reports);
  for (const r of reports.filter((r) => r.ocr)) {
    warnings.push(`“${r.filename}” is a PDF, so AI read its text. Check the key issues and tracker against the PDF.`);
    if (r.text.includes(UNREADABLE)) warnings.push(`“${r.filename}”: some text could not be read and is marked ${UNREADABLE}.`);
  }
  const { narrative: n, model } = await narrate(reports);

  for (const t of unsupportedFigures(n, reports)) warnings.push(`This text has a figure that is not in the reports: “${t}”`);
  const sourceText = reports.map((r) => r.text).join("\n");
  const contractors = disciplines.flatMap(({ id, label }) => {
    const c = id === "mechanical" ? n.mechanicalContractor : n.electricalContractor;
    if (c && sourceText.includes(c)) return [c];
    warnings.push(`The ${label.toLowerCase()} contractor was not found in the reports; fill it in on the cover.`);
    return [];
  });
  const highlights = n.highlights.slice(0, 4);
  warnings.push(
    "The timeline (section 1), System Status ratings, Forward Look and the highlight figures in At a Glance and Value Delivered are written by AI from the reports. Review them before issuing."
  );

  const q = `Q${period.quarter} ${period.year}`;
  const next = period.quarter === 4 ? `Q1 ${period.year + 1}` : `Q${period.quarter + 1} ${period.year}`;
  const { address, month: firstMonth } = reports[0];
  const corporation = reports.find((r) => r.corporation)?.corporation ?? "";
  const lastMonth = reports[reports.length - 1].month;

  // Each tracker is cumulative, so the latest report of each discipline is the current state.
  const perDiscipline = disciplines.map(({ id, label }) => {
    const own = reports.filter((r) => r.discipline === id);
    const latest = own[own.length - 1];
    const inFirst = new Set(own[0].tracker.map((t) => key(t.issue)));
    const seenOpen = new Set(own.flatMap((r) => r.tracker.filter((t) => bucketOf(t.status) !== "resolved").map((t) => key(t.issue))));
    // Items get renamed between months, so the First Noted date decides; the name is used only when that has no date.
    const isNew = (t: TrackerItem) => {
      const noted = monthOrder(t.firstNoted);
      return noted === null ? own.length > 1 && !inFirst.has(key(t.issue)) : noted >= own[0].order;
    };
    const resolved = latest.tracker.filter((t) => bucketOf(t.status) === "resolved");
    const newlyResolved = resolved.filter((t) => seenOpen.has(key(t.issue)) || isNew(t));
    const unclear = own.length > 1 ? resolved.filter((t) => !newlyResolved.includes(t) && !inFirst.has(key(t.issue))) : [];
    if (unclear.length) {
      warnings.push(
        `${label}: resolved, but not under the same name in the ${own[0].month} tracker, so not counted as newly resolved. Adjust the count if they were resolved this quarter: ${unclear.map((t) => t.issue).join("; ")}.`
      );
    }
    return { label, latest, added: latest.tracker.filter(isNew).length, resolved: newlyResolved.length };
  });
  const all = perDiscipline.flatMap((d) => d.latest.tracker);
  const count = (b: Bucket) => all.filter((t) => bucketOf(t.status) === b).length;
  const sum = (pick: (d: (typeof perDiscipline)[number]) => number) => perDiscipline.reduce((a, d) => a + pick(d), 0);

  const { name, title } = period.preparedBy;
  const months = firstMonth === lastMonth ? firstMonth : `${firstMonth} – ${lastMonth}`;
  const coverRow = (label: string, value: string): Cell[] => [
    { border: null, xml: para("") },
    { border: null, xml: para(run(`${label}:`, { bold: true, color: NAVY, size: 22 }), spacing(80, 80)) },
    { border: null, xml: para(run(value, { size: 22 }), spacing(80, 80)) },
  ];
  const tile = (value: string, label: string, color: string, labelColor: string, fill: string): Cell => ({
    xml: para(run(value, { bold: true, color, size: 48 }), spacing(120, 40) + CENTER) + para(run(label, { color: labelColor, size: 20 }), spacing(0, 120) + CENTER),
    fill,
    border: "DDDDDD",
  });
  const pending = count("progress") + count("outstanding");
  const glanceLine = (text: string, color: string, bold = false) => para(run(text, { bold, color, size: 18 }), spacing(0, 20) + CENTER);
  const glance: Cell = {
    xml: [
      para(run(`${q} AT A GLANCE`, { bold: true, color: NAVY, size: 16 }), spacing(60, 40) + CENTER),
      pending ? glanceLine("ACTION REQUIRED", "7F4F00", true) : "",
      glanceLine(`${all.length} issues identified & tracked`, NAVY, true),
      glanceLine(`${count("resolved")} resolved / completed`, "006100"),
      ...highlights.map((h) => glanceLine(`${h.value} ${h.label}`, "006100")),
      pending ? glanceLine(`${pending} ${pending === 1 ? "item requires" : "items require"} action`, DARK_RED, true) : "",
    ].join(""),
    fill: "FFF2CC",
    border: "BF9000",
  };
  const blank: Cell = { xml: para(""), border: null };
  const valueTiles = [
    tile(String(reports.length), `Monthly ${reports.length === 1 ? "review" : "reviews"} completed`, NAVY, PURPLE, "F7F1F8"),
    tile(String(sum((d) => d.resolved)), "Issues resolved this quarter", NAVY, PURPLE, "F7F1F8"),
    ...highlights.map((h) => tile(h.value, h.label, "1E5C1E", "1E5C1E", "E2EFDA")),
  ];
  const valueRows: Cell[][] = [];
  for (let i = 0; i < valueTiles.length; i += 3) valueRows.push(valueTiles.slice(i, i + 3));
  const lastRow = valueRows[valueRows.length - 1];
  while (lastRow.length < 3) lastRow.push({ xml: para(""), border: "DDDDDD" });

  const front = [
    para(run("Quarterly Maintenance Report", { bold: true, color: NAVY, size: 44 }), spacing(0, 600) + CENTER),
    tableXml(
      [900, 3000, 5460],
      [
        coverRow("Address", address),
        ...(corporation ? [coverRow("Corporation Number", corporation)] : []),
        coverRow("Reporting Period", `${q} (${months})`),
        coverRow("Maintenance Contractor(s)", [...new Set(contractors)].join(", ") || "Not stated"),
        coverRow("Prepared By", [name, title].filter(Boolean).join(", ")),
        coverRow("Distribution", `Board of Directors and ${period.propertyManager}, Property Manager`),
      ]
    ),
    para("", spacing(0, 400)),
    // The empty side cells only centre the box.
    tableXml([2680, 4000, 2680], [[blank, glance, blank]]),
  ].join("");

  const summary = [
    heading(`QUARTERLY SUMMARY – ${q}`),
    subheading("Value Delivered This Quarter"),
    tableXml([3120, 3120, 3120], valueRows),
    para("", spacing(0, 200)),
    tableXml(
      [7560, 1800],
      [
        headerCells(["Item", "Count"]),
        ...(
          [
            ["Monthly reviews completed", reports.length],
            ["New issues identified", sum((d) => d.added)],
            ["Issues newly resolved", sum((d) => d.resolved)],
            ["Issues in progress", count("progress")],
            ["Issues outstanding", count("outstanding")],
            ["High-risk items", sum((d) => d.latest.keyIssues.filter((k) => k.risk === "HIGH").length)],
          ] as [string, number][]
        ).map(([label, value]) => [textCell(label), textCell(String(value), { bold: true }, undefined, true)]),
      ],
      true
    ),
    n.systems.length
      ? subheading("System Status") +
        tableXml(
          [2400, 2160, 4800],
          [
            headerCells(["System", "Status", "Comment"]),
            ...n.systems.map((s) => [textCell(s.name, { bold: true }), textCell(HEALTH[s.status].label, {}, HEALTH[s.status].fill, true), textCell(s.note)]),
          ],
          true
        )
      : "",
  ].join("");

  const tracker = BUCKETS.map((b) => {
    const rows = perDiscipline.flatMap(({ label, latest }) => {
      const items = latest.tracker.filter((t) => bucketOf(t.status) === b.id);
      return items.length
        ? [
            [band(label, 4)],
            ...items.map((t) => [textCell(t.issue, { bold: true }), textCell(t.firstNoted), textCell(t.status, {}, b.fill, true), textCell(t.notes)]),
          ]
        : [];
    });
    if (!rows.length) return "";
    return (
      subheading(b.title) +
      tableXml([2600, 1000, 1600, 4160], [headerCells(["Issue / Scope", "First Noted", "Status", "TMG Notes"]), ...rows], true) +
      para("", spacing(0, 200))
    );
  }).join("");

  const main = [
    summary,
    heading("1. TMG ACTIVITY THIS QUARTER"),
    para(
      run(
        `Actions from the ${reports.length} monthly ${reports.length === 1 ? "review" : "reviews"} in this period.`,
        { color: GREY, size: 20 }
      ),
      spacing(0, 120)
    ),
    tableXml(
      [1000, 5360, 3000],
      [
        headerCells(["Visit", "TMG Action", "Outcome"]),
        ...n.timeline.map((t) => [textCell(t.visit, { bold: true }), textCell(t.action), textCell(t.outcome)]),
      ],
      true
    ),
    heading("2. KEY ISSUES REQUIRING ACTION"),
    tableXml(
      [1200, 4080, 4080],
      [
        headerCells(["Risk", "Issue", "Action / Status"]),
        ...perDiscipline.flatMap(({ label, latest }) =>
          latest.keyIssues.length
            ? [
                [band(label, 3)],
                ...[...latest.keyIssues].sort((a, b) => riskRank(a.risk) - riskRank(b.risk)).map((k) => [riskCell(k.risk), textCell(k.issue), textCell(k.action)]),
              ]
            : []
        ),
      ],
      true
    ),
    heading(`3. FULL ISSUE TRACKER – ${q}`),
    tracker,
    heading(`4. FORWARD LOOK – ${next}`),
    tableXml(
      [3400, 4360, 1600],
      [
        headerCells(["Item", "Expected Action", "Priority"]),
        ...[...n.forwardLook]
          .sort((a, b) => riskRank(a.priority) - riskRank(b.priority))
          .map((f) => [textCell(f.item, { bold: true }), textCell(f.expectedAction), riskCell(f.priority)]),
      ],
      true
    ),
    para(run("TRACE MAINTENANCE GROUP LTD.", { bold: true, color: NAVY, size: 22 }), `<w:keepNext/>${spacing(400, 400)}`),
    para(run([name, title].filter(Boolean).join("\n"), { size: 20 })),
  ].join("");

  const pkg = await DocxPackage.load(await readFile(path.join(process.cwd(), "templates", "tmg-quarterly-template.docx")));
  // The template body is: logo paragraph, paragraph ending the cover section, final section.
  const doc = serializeXml(await pkg.xml("word/document.xml"));
  const afterLogo = doc.indexOf("</w:p>") + "</w:p>".length;
  const end = doc.lastIndexOf("<w:sectPr");
  pkg.setXml("word/document.xml", parseXml(doc.slice(0, afterLogo) + front + doc.slice(afterLogo, end) + main + doc.slice(end)));
  for (const t of descendants(await pkg.xml("word/header1.xml"), "t")) {
    if (t.textContent === "ADDRESS") t.textContent = address;
    if (t.textContent === "PERIOD") t.textContent = `${q} (${months})`;
    if (t.textContent === "Maintenance Management") t.textContent = "Maintenance Oversight";
  }

  return {
    buffer: await pkg.save(),
    filename: `${address} - TMG Quarterly Report - ${q}.docx`.replace(/[\\/:*?"<>|]+/g, "_"),
    warnings,
    model,
  };
}
