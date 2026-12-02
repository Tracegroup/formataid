import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { DocxPackage } from "../formatter/docx-io";
import { W, descendants, textOf } from "../formatter/xml";
import { buildQuarterly, type Narrative, type SourceFile } from "./build";
import { bucketOf, monthOrder, type Discipline, type PdfReading } from "./parse";

const p = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
const table = (rows: string[][]) =>
  `<w:tbl>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc>${c.split("/n").map(p).join("")}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;

async function report(discipline: Discipline, month: string, items: [string, string, string?][], opts: { address?: string; cover?: [number, number]; recommended?: boolean } = {}): Promise<SourceFile> {
  const [total, resolved] = opts.cover ?? [items.length, items.filter(([, s]) => s === "Resolved").length];
  const body =
    `<w:sdt><w:sdtContent>${p(discipline === "electrical" ? "Electrical Maintenance Review Report" : "Monthly Maintenance Review Report")}` +
    table([["Address:", opts.address ?? "1 Main St. &amp; Co"], ["Corporation Number:", "TSCC 1"], ["Reporting Month:", month], ["Prepared By:", "Pat Doe/nManager"]]) +
    table([[`${total}/nTotal Items`, `${resolved}/nResolved / Completed`]]) +
    `</w:sdtContent></w:sdt>` +
    table([["Risk", "Issue", opts.recommended ? "Recommended Action" : "Action Required"], ["LOW", `${discipline} low`, "wait"], ["HIGH", `${discipline} high`, "fix"]]) +
    table([["Issue / Scope", "First Noted", "Quote Status", "Work Status", "Reference / Notes"], ...items.map(([i, s, noted = "May 2026"]) => [i, noted, "N/A", s, `Note on ${i} &lt;b&gt;`])]);
  const zip = new JSZip();
  zip.file("word/document.xml", `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`);
  return { data: await zip.generateAsync({ type: "nodebuffer" }), filename: `${discipline} ${month}.docx`, discipline };
}

const narrative = (over: Partial<Narrative> = {}): Narrative => ({
  timeline: [{ visit: "Jul 2026", action: "Looked", outcome: "Seen" }],
  systems: [{ name: "Electrical", status: "AMBER", note: "ok" }],
  forwardLook: [{ item: "Thing", expectedAction: "Do it", priority: "HIGH" }],
  highlights: [{ value: "$40K+", label: "Repair value managed" }],
  mechanicalContractor: "",
  electricalContractor: "Invented Electric Inc.",
  ...over,
});
const narrator = (over?: Partial<Narrative>) => async () => ({ narrative: narrative(over), model: "test" });
const noPdf = async (): Promise<PdfReading> => {
  throw new Error("No PDF expected.");
};
const period = { quarter: 4, year: 2026, preparedBy: { name: "Sam Signer", title: "Manager" }, propertyManager: "Pam Manager" };

describe("quarterly report", () => {
  it("reads months and statuses", () => {
    expect(monthOrder("July/August 2026")).toBe(monthOrder("August 2026"));
    expect(monthOrder("December 2025")! < monthOrder("January 2026")!).toBe(true);
    expect(["Aug 2026", "Sept 2026", "May 2026"].map(monthOrder)).toEqual(["August 2026", "September 2026", "may 2026"].map(monthOrder));
    expect(["soon", "Market 2026"].map(monthOrder)).toEqual([null, null]);
    expect(["In Progress / Completion Confirmation Required", "Approved / Scheduling Required"].map(bucketOf)).toEqual(["progress", "outstanding"]);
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
    const { buffer, filename, warnings } = await buildQuarterly(files, period, narrator(), noPdf);
    const pkg = await DocxPackage.load(buffer);
    const rows = descendants(await pkg.xml("word/document.xml"), "tr").map((tr) => descendants(tr, "p").map(textOf).join("|"));
    expect(rows).toContain("Pump|May 2026|Resolved|Note on Pump <b>");
    expect(rows).toContain("Breaker|May 2026|In Progress|Note on Breaker <b>");
    expect(rows.filter((r) => r.startsWith("Pump|"))).toHaveLength(1);
    expect(rows.indexOf("HIGH|mechanical high|fix")).toBeLessThan(rows.indexOf("LOW|mechanical low|wait"));
    expect(textOf((await pkg.xml("word/header1.xml")).documentElement!)).toMatch(/1 Main St\. & Co.*Q4 2026 \(July 2026 – August 2026\)/);
    expect(filename).toBe("1 Main St. & Co - TMG Quarterly Report - Q4 2026.docx");
    expect(warnings.join("\n")).toMatch(/renamed or removed\?.*Valve/);
    expect(textOf((await pkg.xml("word/document.xml")).documentElement!)).not.toContain("Invented Electric");
    expect(textOf((await pkg.xml("word/document.xml")).documentElement!)).toContain("Q1 2027");
    expect(textOf((await pkg.xml("word/header1.xml")).documentElement!)).toContain("Maintenance Oversight");
    const doc = textOf((await pkg.xml("word/document.xml")).documentElement!);
    expect(doc).toContain("Quarterly Maintenance Report");
    expect(doc).toContain("Board of Directors and Pam Manager, Property Manager");
    expect(doc).toMatch(/Q4 2026 AT A GLANCE.*3 issues identified & tracked.*\$40K\+ Repair value managed.*2 items require action/);
    expect(doc).toMatch(/Value Delivered This Quarter.*3Monthly reviews completed/);
    expect(doc).not.toContain("Total Items");
  });

  it("flags cover counts and AI figures that the reports do not support", async () => {
    const files = [await report("mechanical", "July 2026", [["Pump", "Resolved"]], { cover: [9, 3] }), await report("electrical", "July 2026", [["Breaker", "Planned"]])];
    const { warnings } = await buildQuarterly(files, period, narrator({ timeline: [{ visit: "Jul 2026", action: "Quoted $9,999", outcome: "" }] }), noPdf);
    expect(warnings.join("\n")).toMatch(/cover says 9 items with 3 resolved, but its tracker has 1 with 1/);
    expect(warnings.join("\n")).toMatch(/not in the reports: “Quoted \$9,999”/);
  });

  it("accepts a shortened address for the same corporation and a Recommended Action column", async () => {
    const files = [
      await report("mechanical", "July 2026", [["Pump", "Resolved"]], { address: "1 Main St. &amp; Co, ON L3T 0G7", recommended: true }),
      await report("electrical", "July 2026", [["Breaker", "Planned"]], { recommended: true }),
    ];
    const { buffer, warnings } = await buildQuarterly(files, period, narrator(), noPdf);
    const doc = textOf((await (await DocxPackage.load(buffer)).xml("word/document.xml")).documentElement!);
    expect(doc.split("Sam Signer")).toHaveLength(3); // cover and sign-off
    expect(doc).not.toContain("Pat Doe");
    expect(warnings.join("\n")).not.toMatch(/no Key Issues/);
  });

  it("builds from one discipline and counts new and resolved items by date, not by name", async () => {
    const files = [
      await report("mechanical", "July 2026", [["Vent cover", "Outstanding"], ["Pump", "Outstanding"], ["Tank", "Resolved"], ["Cable", "Resolved"]]),
      await report("mechanical", "August 2026", [
        ["Roof vent cover", "Outstanding"], // renamed: not new
        ["Pump", "Resolved"], // newly resolved
        ["Glycol tank", "Resolved"], // renamed: cannot tell
        ["Cable", "Resolved"], // already resolved
        ["Leak", "Planned", "Aug 2026"], // new
        ["Service", "Completed", "Jul 2026"], // new and newly resolved
        ["Undated", "Planned", "N/A"], // new by name
      ]),
    ];
    const { buffer, warnings } = await buildQuarterly(files, period, narrator(), noPdf);
    const doc = textOf((await (await DocxPackage.load(buffer)).xml("word/document.xml")).documentElement!);
    expect(doc).toMatch(/Issues newly resolved2/);
    expect(doc).toMatch(/New issues identified3/);
    expect(doc).not.toContain("Electrical Contractor");
    expect(warnings.join("\n")).toMatch(/No electrical reports were added/);
    expect(warnings.join("\n")).toMatch(/not counted as newly resolved.*: Glycol tank\./);
    expect(warnings.join("\n")).not.toMatch(/reports cover|electrical contractor/);
  });

  it("refuses mixed buildings, swapped disciplines and no reports", async () => {
    const mech = await report("mechanical", "July 2026", [["Pump", "Resolved"]]);
    const other = await report("electrical", "July 2026", [["Breaker", "Planned"]], { address: "2 Other Rd" });
    await expect(buildQuarterly([mech, other], period, narrator(), noPdf)).rejects.toThrow(/different buildings/);
    await expect(buildQuarterly([{ ...mech, discipline: "electrical" }], period, narrator(), noPdf)).rejects.toThrow(/added under electrical/);
    await expect(buildQuarterly([], period, narrator(), noPdf)).rejects.toThrow(/at least one report/);
  });

  it("reads PDFs through the reader, with the same checks as Word, and flags them", async () => {
    const reading: PdfReading = {
      title: "Electrical Maintenance Review Report",
      address: "1 Main St. & Co",
      corporation: "TSCC 1",
      month: "July 2026",
      coverTotal: 2,
      coverResolved: 0,
      keyIssues: [{ risk: "High", issue: "Panel hot", action: "fix" }],
      tracker: [{ issue: "Breaker", firstNoted: "May 2026", quoteStatus: "Q-77", status: "Planned", notes: "Note [illegible]" }],
      otherText: "",
    };
    const files: SourceFile[] = [
      await report("mechanical", "July 2026", [["Pump", "Resolved"]]),
      { data: Buffer.from("%PDF-1.7"), filename: "scan.pdf", discipline: "electrical" },
    ];
    const build = (over: Partial<PdfReading> = {}) =>
      buildQuarterly(files, period, narrator({ timeline: [{ visit: "Jul 2026", action: "Quote Q-77", outcome: "" }] }), async () => ({ ...reading, ...over }));
    const { buffer, warnings } = await build();
    const body = textOf((await (await DocxPackage.load(buffer)).xml("word/document.xml")).documentElement!);
    expect(body).toContain("Breaker");
    expect(body).toContain("Panel hot");
    expect(warnings.join("\n")).toMatch(/“scan.pdf” is a PDF/);
    expect(warnings.join("\n")).toMatch(/“scan.pdf”: some text could not be read/);
    expect(warnings.join("\n")).toMatch(/cover says 2 items/);
    expect(warnings.join("\n")).not.toMatch(/Q-77/);
    await expect(build({ title: "Invoice" })).rejects.toThrow(/not a Maintenance Review Report/);
    await expect(build({ title: "Monthly Maintenance Review Report" })).rejects.toThrow(/added under electrical/);
    await expect(build({ month: "" })).rejects.toThrow(/Reporting Month/);
    await expect(build({ tracker: [] })).rejects.toThrow(/Tracker table was not found/);
  });
});
