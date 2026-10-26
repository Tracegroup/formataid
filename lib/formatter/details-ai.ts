import { getAiConfig } from "@/lib/ai-config";
import { generateJson } from "@/lib/llm";
import type { Analyzer, BlockInfo, RawAnalysis } from "./details";

const SYSTEM = `You read engineering reports by Trace Consulting Group (TCG) so a program can rebuild them in TCG's Word template. The report may come from any source and in any layout. You never rewrite text; you locate parts of the document and copy details exactly as they are written.

Each input line is one top-level block of the document: B<id> [kind, style, flags] text. Tables show cells separated by " | " and rows by " / ".

Locate (block ids; -1 when the document has no such part):
- bodyStart: the first block of the report body — usually the first section heading such as "Executive Summary" or "Introduction". Everything before it (title page, cover details, "Prepared by/for" lines, logos, the table of contents, revision tables) is replaced by the TCG cover and contents page.
- signOffStart / signOffEnd: the sign-off after the closing remarks — the company name line ("Trace Consulting Group Ltd."), "Yours truly", and the table or lines with the names, titles and signatures of the people who prepared and reviewed the report. Do NOT include the closing sentence itself ("We trust the above is satisfactory…"); it belongs to the body.
- limitationsStart: the heading of the Limitations section (sometimes "Statement of Limitations").
- appendixStart: the heading of the first appendix.
- coverPhoto: the block on the cover/title page that holds a photo of the building (not a logo). -1 if none.

Cover details — copy each exactly as written in the document (same spelling, wording and punctuation; capitalization may differ). Use "" when the document does not state it, or states only a placeholder such as "[TBD]", "XXXX" or "####":
- title: the report type, e.g. "Electrical Power Quality Study", "Reserve Fund Study", "Building Condition Assessment". Not the building name.
- projectReference: TCG's project/reference number.
- date: the report date.
- buildingName: the property or building name, e.g. "Nuvo at Essex I".
- addressLines: the property address as 1–3 lines, e.g. ["35 Viking Lane", "Etobicoke, ON M9B 0A2"]. Each line must be text from the document.
- corporation: the condominium corporation, e.g. "TSCC No. 1862".
- preparedBy / reviewedBy: people from the sign-off, with name (including any designations such as "P.Eng.") and job title. At most two each.`;

const PERSON = {
  type: "object",
  additionalProperties: false,
  required: ["name", "title"],
  properties: { name: { type: "string" }, title: { type: "string" } },
} as const;

const SCHEMA = {
  type: "object",
  additionalProperties: false,
  required: [
    "bodyStart", "signOffStart", "signOffEnd", "limitationsStart", "appendixStart", "coverPhoto",
    "title", "projectReference", "date", "buildingName", "addressLines", "corporation", "preparedBy", "reviewedBy",
  ],
  properties: {
    bodyStart: { type: "integer" },
    signOffStart: { type: "integer" },
    signOffEnd: { type: "integer" },
    limitationsStart: { type: "integer" },
    appendixStart: { type: "integer" },
    coverPhoto: { type: "integer" },
    title: { type: "string" },
    projectReference: { type: "string" },
    date: { type: "string" },
    buildingName: { type: "string" },
    addressLines: { type: "array", items: { type: "string" } },
    corporation: { type: "string" },
    preparedBy: { type: "array", items: PERSON },
    reviewedBy: { type: "array", items: PERSON },
  },
} as const;

/** Blocks near the start and around the sign-off matter most; body text is trimmed to keep the prompt small. */
function describe(b: BlockInfo, full: boolean): string {
  const flags = [
    b.kind === "tbl" ? "table" : b.kind === "other" ? "other" : null,
    b.style && b.style !== "Normal" ? `style=${b.style}` : null,
    b.bold ? "bold" : null,
    b.imageInches ? `image ${b.imageInches.toFixed(1)}in` : null,
    b.pageBreak ? "page break" : null,
  ].filter(Boolean);
  const max = full ? 400 : b.kind === "tbl" ? 200 : 100;
  const text = b.text.length > max ? `${b.text.slice(0, max)}…` : b.text;
  return `B${b.index} [${flags.join(", ")}] ${text}`;
}

export function claudeAnalyzer(who: { userId: string; email?: string; jobId?: string }): Analyzer {
  return async ({ blocks, headerFooterText }) => {
    const config = await getAiConfig();
    const lines = blocks.filter((b) => b.text || b.imageInches || b.pageBreak).map((b) => describe(b, b.index < 60 || b.kind === "tbl"));
    const context = `${headerFooterText ? `Page header/footer text: ${headerFooterText.slice(0, 1000)}\n\n` : ""}Document blocks:\n${lines.join("\n")}`;
    const { output, model } = await generateJson<RawAnalysis>({
      config,
      system: SYSTEM,
      context,
      instruction: "Return the block ids and cover details for this report.",
      schema: SCHEMA as unknown as Record<string, unknown>,
      effort: "low",
      maxTokens: 4000,
      usage: { ...who, task: "analyze_report" },
    });
    return { analysis: output, model };
  };
}
