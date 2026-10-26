import { readFile } from "node:fs/promises";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { checkDetails, checkMap, describeBlocks, heuristicMap, tocRange, type RawAnalysis } from "./details";
import { rebuildReport } from "./rebuild";
import { W, descendants, elementChildren, isW, parseXml, textOf, wName } from "./xml";

const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
// 1×1 PNG.
const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==", "base64");

const p = (text: string, pPr = "", rPr = "") => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const style = (id: string) => `<w:pStyle w:val="${id}"/>`;
const bullet = `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>`;
const pageBreak = `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
const photo = (rid: string, cx: number, cy: number) =>
  `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="Photo"/><a:graphic><a:graphicData uri="${PIC_NS}"><pic:pic><pic:blipFill><a:blip r:embed="${rid}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
const table = (rows: string[][]) =>
  `<w:tbl><w:tblPr/><w:tblGrid>${rows[0].map(() => `<w:gridCol w:w="3000"/>`).join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const toc = `<w:p><w:pPr>${style("TOC1")}</w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Introduction 1</w:t></w:r></w:p><w:p><w:pPr>${style("TOC1")}</w:pPr><w:r><w:t>Limitations 2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;

const BODY = [
  p("BUILDING CONDITION ASSESSMENT", "", "<w:b/>"),
  p("Project Reference 24.0101.1 | March 3, 2026"),
  p("HARBOUR TOWERS", "", "<w:b/>"),
  p("TSCC No. 2001"),
  p("10 Queens Quay"),
  p("Toronto, ON M5J 2N8"),
  photo("rIdPhoto", 3000000, 2000000),
  pageBreak,
  p("Table of Contents", "", "<w:b/>"),
  toc,
  pageBreak,
  p("Introduction", style("Heading1")),
  p("TCG reviewed the building at 10 Queens Quay.", "", `<w:rFonts w:ascii="Arial"/>`),
  `<w:p><w:r><w:t xml:space="preserve">The roof was replaced in 2010.</w:t></w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:p>`,
  p("Observations", style("Heading1")),
  p("Roof", style("Heading2")),
  p("The membrane is worn.", style("ListParagraph") + bullet),
  table([["Item", "Cost"], ["Roof", "$10,000"]]),
  p("Table 1: Costs"),
  p("We trust the above is satisfactory."),
  p("Trace Consulting Group Ltd.", "", "<w:b/>"),
  table([["Report prepared by:", "Report reviewed by:"], ["Jane Doe, P.Eng.", "John Roe"], ["Project Manager", "Director"]]),
  pageBreak,
  p("Limitations", style("Heading1")),
  p("No testing was performed.", style("ListParagraph") + bullet),
  pageBreak,
  p("Appendix 1: Photographs", style("Heading1")),
  p("Photos follow."),
  p("Appendix 2: Drawings", style("Heading1")),
  p("Drawings follow."),
].join("");

async function makeReport(body = BODY): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>`
  );
  zip.file("_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R_NS}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${R_NS}/numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="${R_NS}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdPhoto" Type="${R_NS}/image" Target="media/image1.png"/></Relationships>`
  );
  zip.file(
    "word/document.xml",
    `<w:document xmlns:w="${W}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`
  );
  zip.file(
    "word/styles.xml",
    `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/></w:style><w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style></w:styles>`
  );
  zip.file(
    "word/numbering.xml",
    `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`
  );
  zip.file(
    "word/footnotes.xml",
    `<w:footnotes xmlns:w="${W}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:t>Per the 2010 invoice.</w:t></w:r></w:p></w:footnote></w:footnotes>`
  );
  zip.file("word/media/image1.png", PNG);
  return zip.generateAsync({ type: "nodebuffer" });
}

const template = () => readFile(path.join(process.cwd(), "templates", "tcg-report-template.docx"));

const ANALYSIS: RawAnalysis = {
  bodyStart: -1, // filled per test from the block list
  signOffStart: -1,
  signOffEnd: -1,
  limitationsStart: -1,
  appendixStart: -1,
  coverPhoto: -1,
  title: "Building Condition Assessment",
  projectReference: "24.0101.1",
  date: "March 3, 2026",
  buildingName: "Harbour Towers",
  addressLines: ["10 Queens Quay", "Toronto, ON M5J 2N8"],
  corporation: "TSCC No. 2001",
  preparedBy: [{ name: "Jane Doe, P.Eng.", title: "Project Manager" }],
  reviewedBy: [{ name: "John Roe", title: "Director" }],
};

async function open(buffer: Buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const xml = async (name: string) => parseXml(await zip.file(name)!.async("string"));
  const doc = await xml("word/document.xml");
  const body = elementChildren(doc.documentElement!).find((e) => isW(e, "body"))!;
  return { zip, xml, doc, body, text: descendants(body, "p").map(textOf).join("\n") };
}

describe("rebuild into the template", () => {
  it("moves the body into the TCG template and fills the cover and sign-off", async () => {
    const result = await rebuildReport(await makeReport(), await template(), {
      // Block ids are left at -1 so the rules decide the map; Claude only supplies the details here.
      analyze: async () => ({ analysis: ANALYSIS, model: "test" }),
    });
    const { zip, xml, body, text } = await open(result.buffer);

    // Cover filled from the report; the template's sample content is gone.
    expect(text).toContain("Building Condition Assessment");
    expect(text).toContain("Project Reference 24.0101.1 | March 3, 2026");
    expect(text).toContain("Harbour Towers");
    expect(text).toContain("TSCC No. 2001");
    expect(text).not.toMatch(/BUILDING NAME|XXXX|Sarah Hinchcliffe|Sam Soltani|Parking Garage|Stack Effect/);

    // Body, Limitations and appendices in order, original cover and contents not repeated.
    // Searched after the contents page, which repeats the heading names.
    const bodyText = text.slice(text.indexOf("TCG reviewed the building"));
    const order = ["TCG reviewed the building", "The roof was replaced in 2010.", "Table 1: Costs", "We trust the above is satisfactory.", "Jane Doe, P.Eng.", "Limitations", "No testing was performed.", "Appendix 1: Photographs", "Appendix 2: Drawings"];
    const positions = order.map((t) => bodyText.indexOf(t));
    expect(positions.every((x) => x >= 0)).toBe(true);
    expect([...positions].sort((a, b) => a - b)).toEqual(positions);
    expect(text.match(/Trace Consulting Group Ltd\./g)).toHaveLength(1);
    expect(text).not.toContain("Report prepared by:");

    // Contents rebuilt from the headings.
    expect(text).toMatch(/1\.\s*Introduction/);
    expect(text).toMatch(/2\.1\s*Roof/);

    // The cover photo replaced the template's sample; signature images and sample photos are not shipped.
    expect(result.changes.some((c) => c.kind === "cover" && c.text === "Building photo")).toBe(true);
    const media = Object.keys(zip.files).filter((f) => f.startsWith("word/media/"));
    expect(media.some((f) => f.includes("image1"))).toBe(true);
    for (const sample of ["image10.jpg", "image11.jpeg", "image12.jpeg", "image13.jpeg", "image2.jpg"]) expect(media).not.toContain(`word/media/${sample}`);

    // Footnote carried over with its text.
    const notes = await xml("word/footnotes.xml");
    expect(descendants(notes, "footnote").map(textOf)).toContain("Per the 2010 invoice.");
    const ref = descendants(body, "footnoteReference")[0];
    expect(descendants(notes, "footnote").some((n) => n.getAttribute("w:id") === ref.getAttribute("w:id"))).toBe(true);

    // Each appendix gets its own section and "A<n>-" footer.
    expect(zip.file(/footer4_a2\.xml$/)).toHaveLength(1);
    expect(await zip.file(/footer4_a2\.xml$/)[0].async("string")).toContain(">A2-<");

    // Body text is restyled, and the report's own font override is gone.
    const intro = descendants(body, "p").find((x) => textOf(x) === "TCG reviewed the building at 10 Queens Quay.")!;
    expect(descendants(intro, "pStyle")[0].getAttribute("w:val")).toBe("Text1");
    expect(descendants(intro, "rFonts")).toHaveLength(0);
    expect(result.mode).toBe("rebuild");
  });

  it("ignores details that are not in the report and falls back to placeholders", async () => {
    const result = await rebuildReport(await makeReport(), await template(), {
      analyze: async () => ({ analysis: { ...ANALYSIS, buildingName: "Invented Plaza", projectReference: "" }, model: "test" }),
    });
    const { text } = await open(result.buffer);
    expect(text).not.toContain("Invented Plaza");
    expect(text).toContain("BUILDING NAME");
    expect(text).toContain("Project Reference XX.XXXX.X | March 3, 2026");
    expect(result.warnings.join(" ")).toMatch(/Building name “Invented Plaza”/);
  });

  it("works without Claude, leaving the cover to fill by hand", async () => {
    const result = await rebuildReport(await makeReport(), await template());
    const { text } = await open(result.buffer);
    expect(text).toContain("The membrane is worn.");
    expect(text).not.toMatch(/Sarah Hinchcliffe|23\.0000\.1/);
    expect(result.warnings.join(" ")).toMatch(/placeholder/);
  });

  it("drops the appendix section when there are no appendices", async () => {
    const body = BODY.slice(0, BODY.indexOf(p("Appendix 1: Photographs", style("Heading1"))));
    const result = await rebuildReport(await makeReport(body), await template());
    const { body: out } = await open(result.buffer);
    const breaks = descendants(out, "sectPr");
    // Cover, contents and body sections only.
    expect(breaks).toHaveLength(3);
  });
});

describe("document map", () => {
  const blocksOf = async () => {
    const zip = await JSZip.loadAsync(await makeReport());
    const doc = parseXml(await zip.file("word/document.xml")!.async("string"));
    const body = elementChildren(doc.documentElement!).find((e) => isW(e, "body"))!;
    const els = elementChildren(body).filter((e) => wName(e) !== "sectPr");
    return { els, blocks: describeBlocks(els) };
  };

  it("finds the contents, body, sign-off, Limitations and appendices by rule", async () => {
    const { els, blocks } = await blocksOf();
    const range = tocRange(els)!;
    expect(blocks[range[0]].text).toContain("Introduction 1");
    expect(blocks[range[1]].text).toContain("Limitations 2");
    const map = heuristicMap(blocks, range);
    expect(blocks[map.bodyStart].text).toBe("Introduction");
    expect(blocks[map.signOff![0]].text).toBe("Trace Consulting Group Ltd.");
    expect(blocks[map.limitationsStart!].text).toBe("Limitations");
    expect(blocks[map.appendixStart!].text).toBe("Appendix 1: Photographs");
    expect(map.coverPhoto).toBe(6);
  });

  it("rejects an AI body start inside the table of contents", async () => {
    const { els, blocks } = await blocksOf();
    const range = tocRange(els)!;
    const rules = heuristicMap(blocks, range);
    const map = checkMap({ ...ANALYSIS, bodyStart: range[0] }, rules, blocks, range);
    expect(map.bodyStart).toBe(rules.bodyStart);
  });

  it("accepts cover details only when they appear in the report", () => {
    const { details, rejected } = checkDetails(
      { ...ANALYSIS, title: "BUILDING CONDITION ASSESSMENT", date: "3 March 2026", reviewedBy: [{ name: "John Roe", title: "Made-up Title" }] },
      "BUILDING CONDITION ASSESSMENT\nHarbour Towers\n10 Queens Quay\nJohn Roe\nDirector\nJane Doe, P.Eng.\nProject Manager\nTSCC No. 2001 Toronto, ON M5J 2N8 24.0101.1"
    );
    expect(details.title).toBe("BUILDING CONDITION ASSESSMENT");
    expect(details.date).toBe("");
    expect(details.reviewedBy).toEqual([{ name: "John Roe", title: "" }]);
    expect(rejected).toEqual(["Date “3 March 2026”"]);
  });
});
