import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { DocxPackage } from "../formatter/docx-io";
import { W, descendants, textOf } from "../formatter/xml";
import { buildQuarterly, type Narrative, type SourceFile } from "./build";
import { bucketOf, monthOrder, type Discipline } from "./parse";

const p = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
const table = (rows: string[][]) =>
  `<w:tbl>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc>${c.split("/n").map(p).join("")}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;

async function report(discipline: Discipline, month: string, items: [string, string][], opts: { address?: string; cover?: [number, number] } = {}): Promise<SourceFile> {
  const [total, resolved] = opts.cover ?? [items.length, items.filter(([, s]) => s === "Resolved").length];
  const body =
    `<w:sdt><w:sdtContent>${p(discipline === "electrical" ? "Electrical Maintenance Review Report" : "Monthly Maintenance Review Report")}` +
    table([["Address:", opts.address ?? "1 Main St. &amp; Co"], ["Corporation Number:", "TSCC 1"], ["Reporting Month:", month], ["Prepared By:", "Pat Doe/nManager"]]) +
    table([[`${total}/nTotal Items`, `${resolved}/nResolved / Completed`]]) +
    `</w:sdtContent></w:sdt>` +
    table([["Risk", "Issue", "Action Required"], ["LOW", `${discipline} low`, "wait"], ["HIGH", `${discipline} high`, "fix"]]) +
    table([["Issue / Scope", "First Noted", "Quote Status", "Work Status", "Reference / Notes"], ...items.map(([i, s]) => [i, "May 2026", "N/A", s, `Note on ${i} &lt;b&gt;`])]);
  const zip = new JSZip();
  zip.file("word/document.xml", `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`);
  return { data: await zip.generateAsync({ type: "nodebuffer" }), filename: `${discipline} ${month}.docx`, discipline };
}

const narrative = (over: Partial<Narrative> = {}): Narrative => ({
  timeline: [{ visit: "Jul 2026", action: "Looked", outcome: "Seen" }],
  systems: [{ name: "Electrical", status: "AMBER", note: "ok" }],
  forwardLook: [{ item: "Thing", expectedAction: "Do it", priority: "HIGH" }],
  mechanicalContractor: "",
  electricalContractor: "Invented Electric Inc.",
  ...over,
});
const narrator = (over?: Partial<Narrative>) => async () => ({ narrative: narrative(over), model: "test" });
const period = { quarter: 4, year: 2026 };

describe("quarterly report", () => {
  it("reads months and statuses", () => {
    expect(monthOrder("July/August 2026")).toBe(monthOrder("August 2026"));
    expect(monthOrder("December 2025")! < monthOrder("January 2026")!).toBe(true);
    expect(monthOrder("soon")).toBeNull();
    expect(["Resolved / Monitoring", "Completed - November / Ongoing"].map(bucketOf)).toEqual(["resolved", "resolved"]);
    expect(["Partially Resolved / Remaining Section Outstanding", "Confirmation Required"].map(bucketOf)).toEqual(["outstanding", "outstanding"]);
    expect(["In Progress", "Planned", "Operational - Monitor"].map(bucketOf)).toEqual(["progress", "progress", "progress"]);
  });

  it("uses each discipline's latest tracker word-for-word, whatever the upload order", async () => {
    const files = [
      await report("mechanical", "August 2026", [["Pump", "Resolved"], ["Fan", "Outstanding"]]),
      await report("mechanical", "July 2026", [["Pump", "Outstanding"], ["Valve", "Planned"]]),
      await report("electrical", "August 2026", [["Breaker", "In Progress"]]),
    ];
    const { buffer, filename, warnings } = await buildQuarterly(files, period, narrator());
    const pkg = await DocxPackage.load(buffer);
    const rows = descendants(await pkg.xml("word/document.xml"), "tr").map((tr) => descendants(tr, "p").map(textOf).join("|"));
    expect(rows).toContain("Pump|May 2026|✓ Resolved|Note on Pump <b>");
    expect(rows).toContain("Breaker|May 2026|⚫ In Progress|Note on Breaker <b>");
    expect(rows.filter((r) => r.startsWith("Pump|"))).toHaveLength(1);
    expect(rows.indexOf("HIGH|mechanical high|fix")).toBeLessThan(rows.indexOf("LOW|mechanical low|wait"));
    expect(textOf((await pkg.xml("word/header1.xml")).documentElement!)).toBe("1 Main St. & Co – Quarterly Report – Q4 2026");
    expect(filename).toBe("1 Main St. & Co - TMG Quarterly Report - Q4 2026.docx");
    expect(warnings.join("\n")).toMatch(/renamed or removed\?.*Valve/);
    expect(textOf((await pkg.xml("word/document.xml")).documentElement!)).not.toContain("Invented Electric");
    expect(textOf((await pkg.xml("word/document.xml")).documentElement!)).toContain("Q1 2027");
  });

  it("flags cover counts and AI figures that the reports do not support", async () => {
    const files = [await report("mechanical", "July 2026", [["Pump", "Resolved"]], { cover: [9, 3] }), await report("electrical", "July 2026", [["Breaker", "Planned"]])];
    const { warnings } = await buildQuarterly(files, period, narrator({ timeline: [{ visit: "Jul 2026", action: "Quoted $9,999", outcome: "" }] }));
    expect(warnings.join("\n")).toMatch(/cover says 9 items with 3 resolved, but its tracker has 1 with 1/);
    expect(warnings.join("\n")).toMatch(/not in the reports: “Quoted \$9,999”/);
  });

  it("refuses mixed buildings, swapped disciplines and missing disciplines", async () => {
    const mech = await report("mechanical", "July 2026", [["Pump", "Resolved"]]);
    const other = await report("electrical", "July 2026", [["Breaker", "Planned"]], { address: "2 Other Rd" });
    await expect(buildQuarterly([mech, other], period, narrator())).rejects.toThrow(/different buildings/);
    await expect(buildQuarterly([{ ...mech, discipline: "electrical" }], period, narrator())).rejects.toThrow(/added under electrical/);
    await expect(buildQuarterly([mech], period, narrator())).rejects.toThrow(/at least one electrical/);
  });
});
