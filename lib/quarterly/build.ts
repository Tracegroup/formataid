import { readFile } from "node:fs/promises";
import path from "node:path";
import { DocxPackage, FormatInputError } from "../formatter/docx-io";
import { descendants, parseXml, serializeXml } from "../formatter/xml";
import { bucketOf, parseMonthlyReport, type Bucket, type Discipline, type MonthlyReport } from "./parse";

export interface Narrative {
  timeline: { visit: string; action: string; outcome: string }[];
  systems: { name: string; status: "GREEN" | "AMBER" | "RED"; note: string }[];
  forwardLook: { item: string; expectedAction: string; priority: string }[];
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

const PURPLE = "6B2D7B";
const GREEN = "388E3C";
const ORANGE = "F57C00";
const RED = "D32F2F";
const GREY = "666666";
const BLACK = "000000";
const WHITE = "FFFFFF";
const RISK_FILL: Record<string, string> = { HIGH: RED, MEDIUM: ORANGE, LOW: GREY };
const RISKS = Object.keys(RISK_FILL);
const riskRank = (risk: string) => (RISKS.includes(risk) ? RISKS.indexOf(risk) : RISKS.length);
const HEALTH = { GREEN: { pill: GREEN, fill: "E8F5E9" }, AMBER: { pill: ORANGE, fill: "FFF8E1" }, RED: { pill: RED, fill: "FFEBEE" } };
const BUCKETS: { id: Bucket; title: string; color: string; fill: string; symbol: string }[] = [
  { id: "resolved", title: "Resolved / Complete", color: GREEN, fill: "C8E6C9", symbol: "✓" },
  { id: "progress", title: "In Progress / Under Investigation", color: ORANGE, fill: "FFF9C4", symbol: "⚫" },
  { id: "outstanding", title: "Outstanding – Action Required", color: RED, fill: "FFCDD2", symbol: "✗" },
];

// ---- WordprocessingML helpers, matching the look of TMG's Q1 2026 report ----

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
  para(run(text, { bold: true, color: PURPLE, size: 28 }), `<w:pStyle w:val="Heading1"/><w:keepNext/>${spacing(360, 200)}`);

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
const riskCell = (risk: string) => textCell(risk, { bold: true, color: WHITE }, RISK_FILL[risk] ?? GREY, true);

function chartXml(counts: { label: string; value: number; color: string }[]): string {
  const n = `<c:ptCount val="${counts.length}"/>`;
  const pts = counts
    .map((c, i) => `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${c.color}"/></a:solidFill></c:spPr></c:dPt>`)
    .join("");
  const cat = counts.map((c, i) => `<c:pt idx="${i}"><c:v>${esc(`${c.label} (${c.value})`)}</c:v></c:pt>`).join("");
  const val = counts.map((c, i) => `<c:pt idx="${i}"><c:v>${c.value}</c:v></c:pt>`).join("");
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
    `<c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:doughnutChart><c:varyColors val="1"/>` +
    `<c:ser><c:idx val="0"/><c:order val="0"/>${pts}<c:cat><c:strLit>${n}${cat}</c:strLit></c:cat><c:val><c:numLit><c:formatCode>General</c:formatCode>${n}${val}</c:numLit></c:val></c:ser>` +
    `<c:firstSliceAng val="0"/><c:holeSize val="65"/></c:doughnutChart></c:plotArea>` +
    `<c:legend><c:legendPos val="b"/><c:overlay val="0"/><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:legend>` +
    `<c:plotVisOnly val="1"/></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>`
  );
}

const chartDrawing = (alt: string) =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2160000" cy="2160000"/><wp:docPr id="900" name="Issue status chart" descr="${esc(alt)}"/>` +
  `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
  `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdChart1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

// ---- Data ----

const key = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, "");

/** Cross-checks reports sorted by month. Different buildings are refused; everything else is reported for the user to check. */
export function checkReports(reports: MonthlyReport[]): string[] {
  const warnings: string[] = [];
  const [first] = reports;
  for (const r of reports) {
    if (key(r.address) !== key(first.address) || (r.corporation && first.corporation && key(r.corporation) !== key(first.corporation))) {
      throw new FormatInputError(
        `The reports are for different buildings: “${first.filename}” is ${first.address} (${first.corporation}), “${r.filename}” is ${r.address} (${r.corporation}).`
      );
    }
  }
  const months = DISCIPLINES.map(({ id }) => reports.filter((r) => r.discipline === id).map((r) => r.month).join(", "));
  if (months[0] !== months[1]) warnings.push(`The mechanical reports cover ${months[0]}; the electrical reports cover ${months[1]}.`);

  for (const { id, label } of DISCIPLINES) {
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
  ];
  return texts.filter((t) => numbersIn(t).some((x) => !known.has(x)));
}

export async function buildQuarterly(files: SourceFile[], period: { quarter: number; year: number }, narrate: Narrator): Promise<QuarterlyResult> {
  const reports = (await Promise.all(files.map((f) => parseMonthlyReport(f.data, f.filename, f.discipline)))).sort((a, b) => a.order - b.order);
  for (const { id, label } of DISCIPLINES) {
    if (!reports.some((r) => r.discipline === id)) throw new FormatInputError(`Add at least one ${label.toLowerCase()} report.`);
  }
  const warnings = checkReports(reports);
  const { narrative: n, model } = await narrate(reports);

  for (const t of unsupportedFigures(n, reports)) warnings.push(`This text has a figure that is not in the reports: “${t}”`);
  const sourceText = reports.map((r) => r.text).join("\n");
  const contractors = [n.mechanicalContractor, n.electricalContractor].map((c) => (c && sourceText.includes(c) ? c : "Not stated"));
  DISCIPLINES.forEach(({ label }, i) => {
    if (contractors[i] === "Not stated") warnings.push(`The ${label.toLowerCase()} contractor was not found in the reports; fill it in on the cover.`);
  });
  warnings.push("The timeline (section 1), System Health ratings and Forward Look are written by AI from the reports. Review them before issuing.");

  const q = `Q${period.quarter} ${period.year}`;
  const next = period.quarter === 4 ? `Q1 ${period.year + 1}` : `Q${period.quarter + 1} ${period.year}`;
  const { address, month: firstMonth } = reports[0];
  const corporation = reports.find((r) => r.corporation)?.corporation ?? "";
  const lastMonth = reports[reports.length - 1].month;

  // Each tracker is cumulative, so the latest report of each discipline is the current state.
  const perDiscipline = DISCIPLINES.map(({ id, label }) => {
    const own = reports.filter((r) => r.discipline === id);
    const latest = own[own.length - 1];
    const before = new Map(own[0].tracker.map((t) => [key(t.issue), bucketOf(t.status)]));
    return {
      label,
      latest,
      added: latest.tracker.filter((t) => !before.has(key(t.issue))).length,
      resolved: latest.tracker.filter((t) => bucketOf(t.status) === "resolved" && before.get(key(t.issue)) !== "resolved").length,
    };
  });
  const all = perDiscipline.flatMap((d) => d.latest.tracker);
  const count = (b: Bucket) => all.filter((t) => bucketOf(t.status) === b).length;
  const sum = (pick: (d: (typeof perDiscipline)[number]) => number) => perDiscipline.reduce((a, d) => a + pick(d), 0);

  const people = new Map<string, string>();
  for (const { preparedBy: p } of reports) if (p.name) people.set(p.name, p.title || people.get(p.name) || "");
  const preparers = [...people].map(([name, title]) => [name, title].filter(Boolean).join(", "));

  const coverLine = (label: string, value: string) => para(run(`${label}:  `, { bold: true, size: 18 }) + run(value, { color: GREY, size: 18 }), spacing(0, 40));
  const glance = (text: string, color = BLACK, bold = true) => para(run(text, { bold, color, size: 18 }), spacing(0, 20) + CENTER);
  const tile = (value: number, label: string, color: string, fill: string): Cell => ({
    xml: para(run(String(value), { bold: true, color, size: 32 }) + run(`\n${label}`, { color: GREY, size: 14 }), CENTER),
    fill,
  });

  const front = [
    tableXml(
      [5600, 3760],
      [
        [
          {
            border: null,
            xml:
              para(run(address, { bold: true, size: 36 }), spacing(0, 40)) +
              para(run([corporation, "Quarterly Maintenance Review", q].filter(Boolean).join("  |  "), { color: GREY, size: 18 }), spacing(0, 120)) +
              coverLine("Period", `${firstMonth === lastMonth ? firstMonth : `${firstMonth} – ${lastMonth}`} (${reports.length} monthly reports)`) +
              coverLine("Prepared By", `${preparers.join("; ")} — Trace Maintenance Group Ltd. (TMG)`) +
              coverLine("Mechanical Contractor", contractors[0]) +
              coverLine("Electrical Contractor", contractors[1]) +
              coverLine("Distribution", "Board of Directors  |  Property Manager"),
          },
          {
            border: PURPLE,
            fill: "FAFAFA",
            xml:
              para(run(`${q} AT A GLANCE`, { bold: true, color: PURPLE, size: 20 }), spacing(0, 40) + CENTER) +
              (count("outstanding") ? glance("ACTION REQUIRED", RED) : "") +
              glance(`${all.length} issues identified & tracked`) +
              glance(`${count("resolved")} resolved or completed`, GREEN, false) +
              glance(`${count("progress")} in progress or under investigation`, GREY, false) +
              glance(`${count("outstanding")} outstanding`, RED),
          },
        ],
      ]
    ),
    para("", spacing(0, 60)),
    para(run(`  DASHBOARD — ${q}`, { bold: true, color: WHITE, size: 22 }), `<w:shd w:val="clear" w:color="auto" w:fill="2C3E50"/>${spacing(0, 120)}`),
    para(run("System Health  GREEN = Operating Normally  |  AMBER = Action Pending  |  RED = Urgent", { color: GREY, size: 18 }), spacing(0, 100)),
    n.systems.length
      ? tableXml(
          n.systems.map(() => Math.floor(9360 / n.systems.length)),
          [
            n.systems.map((s) => textCell(s.status, { bold: true, color: WHITE, size: 18 }, HEALTH[s.status].pill, true)),
            n.systems.map((s) => ({
              fill: HEALTH[s.status].fill,
              xml: para(run(s.name, { bold: true, color: "333333", size: 20 }), spacing(40, 60) + CENTER) + para(run(s.note, { color: GREY, size: 16 }), CENTER),
            })),
          ]
        )
      : "",
    para("", spacing(0, 60)),
    tableXml(
      [3700, 5660],
      [
        [
          {
            border: null,
            xml:
              para(run(`Q${period.quarter} Issue Status — ${all.length} total`, { bold: true, size: 20 }), spacing(0, 40)) +
              para(chartDrawing(BUCKETS.map((b) => `${b.title}: ${count(b.id)}`).join("; ")), CENTER),
          },
          {
            border: null,
            xml:
              para(run("Value Delivered This Quarter", { bold: true, size: 20 }), spacing(0, 80)) +
              tableXml(
                [1800, 1800, 1800],
                [
                  [
                    tile(reports.length, "Monthly reviews completed", PURPLE, "F3E8F9"),
                    tile(sum((d) => d.resolved), "Issues newly resolved", GREEN, "E8F5E9"),
                    tile(sum((d) => d.added), "New issues identified", PURPLE, "F3E8F9"),
                  ],
                  [
                    tile(all.length, "Issues tracked", PURPLE, "F3E8F9"),
                    tile(count("outstanding"), "Issues outstanding", ORANGE, "FFF3E0"),
                    tile(sum((d) => d.latest.keyIssues.filter((k) => k.risk === "HIGH").length), "High-risk items flagged", RED, "FFEBEE"),
                  ],
                ]
              ) +
              para(""),
          },
        ],
      ]
    ),
  ].join("");

  const tracker = BUCKETS.map((b) => {
    const rows = perDiscipline.flatMap(({ label, latest }) => {
      const items = latest.tracker.filter((t) => bucketOf(t.status) === b.id);
      return items.length
        ? [
            [band(label, 4)],
            ...items.map((t) => [textCell(t.issue, { bold: true }), textCell(t.firstNoted), textCell(`${b.symbol} ${t.status}`, {}, b.fill, true), textCell(t.notes)]),
          ]
        : [];
    });
    if (!rows.length) return "";
    return (
      para(run(b.title, { bold: true, color: b.color, size: 24 }), `<w:keepNext/>${spacing(100, 100)}`) +
      tableXml([2600, 1000, 1600, 4160], [headerCells(["Issue / Scope", "First Noted", "Status", "TMG Notes"]), ...rows], true) +
      para("", spacing(0, 200))
    );
  }).join("");

  const main = [
    heading("1. WHAT TMG DID THIS QUARTER"),
    para(
      run(
        `The timeline below shows the substantive actions TMG took across the ${reports.length} monthly reviews – what was identified, what was directed, and what was confirmed resolved on your behalf.`,
        { color: GREY, size: 20 }
      ),
      spacing(0, 120)
    ),
    tableXml(
      [1200, 4080, 4080],
      [
        headerCells(["Visit", "TMG Action", "Outcome / Value to Corporation"]),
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
    para(run("TRACE MAINTENANCE GROUP LTD.", { bold: true, color: PURPLE, size: 20 }), `<w:keepNext/>${spacing(600, 400)}`),
    ...[...people].map(([name, title]) => para(run([name, title].filter(Boolean).join("\n"), { size: 20 }), spacing(0, 300))),
  ].join("");

  const pkg = await DocxPackage.load(await readFile(path.join(process.cwd(), "templates", "tmg-quarterly-template.docx")));
  // The template body is: logo paragraph, paragraph ending the cover section, final section.
  const doc = serializeXml(await pkg.xml("word/document.xml"));
  const afterLogo = doc.indexOf("</w:p>") + "</w:p>".length;
  const end = doc.lastIndexOf("<w:sectPr");
  pkg.setXml("word/document.xml", parseXml(doc.slice(0, afterLogo) + front + doc.slice(afterLogo, end) + main + doc.slice(end)));
  const slices = BUCKETS.map((b) => ({ label: b.title.split(" – ")[0], value: count(b.id), color: b.color }));
  pkg.setBytes("word/charts/chart1.xml", new TextEncoder().encode(chartXml(slices)));
  descendants(await pkg.xml("word/header1.xml"), "t")[0].textContent = `${address} – Quarterly Report – ${q}`;

  return {
    buffer: await pkg.save(),
    filename: `${address} - TMG Quarterly Report - ${q}.docx`.replace(/[\\/:*?"<>|]+/g, "_"),
    warnings,
    model,
  };
}
