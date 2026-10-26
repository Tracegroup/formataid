import { applyClassification, summaryWarnings, type ChangeEntry } from "./apply";
import {
  EMPTY_DETAILS,
  checkDetails,
  checkMap,
  describeBlocks,
  heuristicMap,
  isBlank,
  tocRange,
  type Analysis,
  type Analyzer,
  type DocumentMap,
  type ReportDetails,
} from "./details";
import { DocxPackage, FormatInputError } from "./docx-io";
import { StyleView, describeParagraph, describeTable, type Item, type Region } from "./extract";
import type { Classifier, FormatResult } from "./index";
import { BlockImporter } from "./merge";
import { NumberingView, templateLists } from "./numbering";
import { R, Rels, assertRelsResolve, pruneRels } from "./parts";
import { heuristicClassification, type Classification } from "./roles";
import { addCaptionStyle } from "./styles-sync";
import {
  clearCoverPhoto,
  dropAppendixSection,
  dropLimitationsBreak,
  fillCover,
  fillSignatures,
  prepareTemplate,
  rebuildToc,
  requestFieldUpdate,
  setCoverPhoto,
  splitAppendices,
  type TocEntry,
} from "./template-fill";
import { assertSameContent, fingerprintOf } from "./verify";
import { descendants, elementChildren, isW, textOf, wName, type Element } from "./xml";

// Builds a TCG report from a report in any layout: the output starts as a copy of the TCG
// template (cover, contents, letterhead, sign-off, sections) and the report's body, Limitations
// and appendices are moved into it and formatted. The wording is never changed.

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const APPENDIX = /^(\d+(\.\d+)*\.?\s*)?appendi(x|ces)\b/i;
const TYPED_NUMBER = /^(\d+(\.\d+)*\.?|[A-Z]\.)\s+\S/;

/** Replaces block-level content controls and custom XML wrappers with their content. */
function unwrapContainers(body: Element): void {
  for (let changed = true; changed; ) {
    changed = false;
    for (const el of elementChildren(body)) {
      const name = wName(el);
      if (name !== "sdt" && name !== "customXml") continue;
      const content = name === "sdt" ? elementChildren(el).find((c) => isW(c, "sdtContent")) : el;
      for (const c of content ? elementChildren(content).filter((c) => !isW(c, "sdtPr") && !isW(c, "customXmlPr") && !isW(c, "sdtEndPr")) : []) body.insertBefore(c, el);
      body.removeChild(el);
      changed = true;
    }
  }
}

async function headerFooterText(pkg: DocxPackage): Promise<string> {
  const rels = await Rels.load(pkg, "word/document.xml");
  const out: string[] = [];
  for (const rel of rels.all()) {
    if (rel.external || !/\/(header|footer)$/.test(rel.type)) continue;
    const part = rels.resolve(rel);
    if (!pkg.has(part)) continue;
    const text = descendants(await pkg.xml(part), "p").map(textOf).join(" ").replace(/\s+/g, " ").trim();
    if (text && !out.includes(text)) out.push(text);
  }
  return out.join(" · ");
}

function snippet(text: string, max = 90): string {
  const t = text.replace(/\s+/g, " ").trim();
  return t.length > max ? `${t.slice(0, max)}…` : t;
}

function headingNumbers(entries: { level: number; text: string }[]): TocEntry[] {
  const counters = [0, 0, 0];
  const out: TocEntry[] = [];
  for (const e of entries) {
    const i = e.level - 1;
    counters[i]++;
    for (let j = i + 1; j < 3; j++) counters[j] = 0;
    const number = e.level === 1 ? `${counters[0]}.` : counters.slice(0, e.level).join(".");
    out.push({ level: e.level as 1 | 2 | 3, number, text: e.text });
  }
  return out;
}

export interface RebuildOptions {
  classify?: Classifier;
  analyze?: Analyzer;
}

export async function rebuildReport(input: Buffer | Uint8Array, template: Buffer, opts: RebuildOptions = {}): Promise<FormatResult & { details: ReportDetails; map: DocumentMap }> {
  const warnings: string[] = [];
  const src = await DocxPackage.load(input);
  const srcDoc = await src.xml("word/document.xml");
  const srcBody = elementChildren(srcDoc.documentElement!).find((e) => isW(e, "body"));
  if (!srcBody) throw new FormatInputError("The document has no body.");
  unwrapContainers(srcBody);
  const els = elementChildren(srcBody).filter((e) => wName(e) !== "sectPr");
  if (!els.some((e) => textOf(e).trim())) throw new FormatInputError("The document has no text to format.");

  const styles = new StyleView(src.has("word/styles.xml") ? await src.xml("word/styles.xml") : null);
  const numbering = new NumberingView(src.has("word/numbering.xml") ? await src.xml("word/numbering.xml") : null);
  const blocks = describeBlocks(els);
  const toc = tocRange(els);
  const rules = heuristicMap(blocks, toc);

  // Everything outside the table of contents is classified; only moved blocks use the result.
  const guessRegion = (i: number): Region =>
    rules.appendixStart !== null && i >= rules.appendixStart ? "appendix" : rules.limitationsStart !== null && i >= rules.limitationsStart ? "limitations" : "main";
  const allItems: Item[] = [];
  els.forEach((el, i) => {
    if (toc && i >= toc[0] && i <= toc[1]) return;
    if (isW(el, "p")) allItems.push(describeParagraph(el, i, guessRegion(i), styles, numbering));
    else if (isW(el, "tbl")) allItems.push(describeTable(el, i, guessRegion(i)));
  });

  const hfText = await headerFooterText(src);
  const [cls, analysis] = await Promise.all([
    (async (): Promise<Classification> => {
      if (!opts.classify) return heuristicClassification(allItems);
      try {
        return await opts.classify(allItems.filter((it) => it.id >= rules.bodyStart || it.type === "t"));
      } catch (err) {
        warnings.push(`AI classification failed (${err instanceof Error ? err.message : "unknown error"}); rule-based formatting was used instead. Check headings and bullets closely.`);
        return heuristicClassification(allItems);
      }
    })(),
    (async (): Promise<Analysis> => {
      const fullText = [descendants(srcBody, "p").map(textOf).join("\n"), hfText].join("\n");
      if (opts.analyze) {
        try {
          const { analysis: raw, model } = await opts.analyze({ blocks, headerFooterText: hfText });
          const { details, rejected } = checkDetails(raw, fullText);
          return { map: checkMap(raw, rules, blocks, toc), details, rejected, source: "claude", model };
        } catch (err) {
          warnings.push(`AI could not read the report's details (${err instanceof Error ? err.message : "unknown error"}); fill in the cover and sign-off by hand.`);
        }
      }
      return { map: rules, details: EMPTY_DETAILS, rejected: [], source: "heuristic" };
    })(),
  ]);
  // The AI map can start the body earlier than the rules did; classify anything not yet decided.
  const fallback = heuristicClassification(allItems);
  for (const [id, d] of fallback.paragraphs) if (!cls.paragraphs.has(id)) cls.paragraphs.set(id, d);
  for (const [id, d] of fallback.tables) if (!cls.tables.has(id)) cls.tables.set(id, d);

  const { map, details } = analysis;
  const n = els.length;
  const limStart = map.limitationsStart;
  const appStart = map.appendixStart;
  const mainEnd = map.signOff?.[0] ?? limStart ?? appStart ?? n;
  const range = (from: number, to: number) => Array.from({ length: Math.max(0, to - from) }, (_, k) => from + k);
  const trim = (ids: number[]) => {
    let a = 0;
    let b = ids.length;
    while (a < b && isBlank(els[ids[a]])) a++;
    while (b > a && isBlank(els[ids[b - 1]])) b--;
    return ids.slice(a, b);
  };
  const afterSignOff = map.signOff ? range(map.signOff[1] + 1, limStart ?? appStart ?? n) : [];
  const leftovers = afterSignOff.filter((i) => !isBlank(els[i]));
  if (leftovers.length) warnings.push(`${leftovers.length} block(s) found between the sign-off and the next section were moved to the end of the report body — check where they belong.`);
  const sections: Record<"main" | "limitations" | "appendix", number[]> = {
    main: trim([...range(map.bodyStart, mainEnd), ...leftovers]),
    limitations: limStart !== null ? trim(range(limStart, appStart ?? n)) : [],
    appendix: appStart !== null ? trim(range(appStart, n)) : [],
  };
  if (!sections.main.length) throw new FormatInputError("No report body was found to format.");

  // ---- build into the template ----
  const dst = await DocxPackage.load(template);
  const dstDoc = await dst.xml("word/document.xml");
  const layout = prepareTemplate(dstDoc);
  const importer = await BlockImporter.create(src, dst);
  const moved = new Map<number, Element>();
  const insert = (ids: number[], before: Element) => {
    for (const i of ids) {
      const copy = importer.importBlock(els[i]);
      moved.set(i, copy);
      layout.body.insertBefore(copy, before);
    }
  };
  insert(sections.main, layout.signOff);
  insert(sections.limitations, layout.bodyBreak);
  insert(sections.appendix, layout.finalSectPr);
  if (!sections.limitations.length) dropLimitationsBreak(layout);
  if (!sections.appendix.length) dropAppendixSection(layout);

  const regionOf = new Map<number, Region>();
  for (const [region, ids] of Object.entries(sections) as [Region, number[]][]) for (const i of ids) regionOf.set(i, region);
  const items: Item[] = [];
  for (const it of allItems) {
    const copy = moved.get(it.id);
    if (!copy) continue;
    const item = { ...it, el: copy, region: regionOf.get(it.id)! } as Item;
    if (item.type === "p" && item.numId) importer.extraNumIds.add(item.numId);
    items.push(item);
  }
  const order = new Map([...moved.keys()].map((id, k) => [id, k]));
  items.sort((a, b) => order.get(a.id)! - order.get(b.id)!);

  const before = fingerprintOf(sections.main.concat(sections.limitations, sections.appendix).map((i) => els[i]), ["sectPr"]);
  await importer.finish();
  for (const it of items) if (it.type === "p" && it.numId) it.numId = importer.numIds.get(it.numId) ?? it.numId;

  addCaptionStyle(await dst.xml("word/styles.xml"));
  const lists = templateLists(await dst.xml("word/numbering.xml")).ids;
  const { summary, changes } = applyClassification(items, cls, lists);

  // ---- cover, sign-off, contents, appendix sections ----
  const coverChanges: ChangeEntry[] = [];
  const cover = (label: string, value: string, placeholder: string) => {
    if (value) coverChanges.push({ kind: "cover", section: "Cover page", text: value, from: placeholder, to: label, details: [] });
  };
  fillCover(layout, {
    title: details.title || undefined,
    projectReference: details.projectReference || undefined,
    date: details.date || undefined,
    buildingName: details.buildingName || undefined,
    addressLines: details.addressLines.length ? details.addressLines : undefined,
    corporation: details.corporation || undefined,
  });
  cover("Report title", details.title, "XXXX report");
  cover("Project reference", details.projectReference, "Project reference");
  cover("Date", details.date, "Month DD, 20YY");
  cover("Building name", details.buildingName, "BUILDING NAME");
  cover("Address", details.addressLines.join(", "), "ADDRESS LINE 1 / 2");
  cover("Corporation", details.corporation, "TSCC NO. ####");
  const missing = [
    !details.title && "report title",
    !details.projectReference && "project reference",
    !details.date && "date",
    !details.buildingName && "building name",
    !details.addressLines.length && "address",
    !details.corporation && "corporation number",
  ].filter(Boolean);
  if (missing.length) warnings.push(`Not found in the report, so the cover shows a placeholder to fill in: ${missing.join(", ")}.`);
  if (analysis.rejected.length) warnings.push(`Ignored details that do not appear in the report's text: ${analysis.rejected.join("; ")}.`);

  let photoSet = false;
  if (map.coverPhoto !== null) {
    const blip = Array.from(els[map.coverPhoto].getElementsByTagNameNS(A, "blip"))[0] as Element | undefined;
    const rid = blip?.getAttributeNS(R, "embed");
    const rel = rid ? (await Rels.load(src, "word/document.xml")).get(rid) : null;
    if (rel && !rel.external) {
      const part = await importer.copier.copyPart((await Rels.load(src, "word/document.xml")).resolve(rel));
      const ext = Array.from(els[map.coverPhoto].getElementsByTagNameNS(WP, "extent"))[0] as Element | undefined;
      const aspect = ext ? (Number(ext.getAttribute("cx")) || 1) / (Number(ext.getAttribute("cy")) || 1) : 1;
      photoSet = await setCoverPhoto(dst, layout, part, aspect);
      if (photoSet) coverChanges.push({ kind: "cover", section: "Cover page", text: "Building photo", from: "Template sample photo", to: "Cover photo", details: ["Cropped to the round frame from the centre"] });
    }
  }
  if (!photoSet && (await clearCoverPhoto(layout))) warnings.push("No building photo was found on the original cover, so the cover's photo frame is empty — add one before issue.");

  fillSignatures(layout, details.preparedBy, details.reviewedBy);
  for (const p of details.preparedBy) coverChanges.push({ kind: "cover", section: "Sign-off", text: [p.name, p.title].filter(Boolean).join(", "), from: "Template sample", to: "Report by", details: [] });
  for (const p of details.reviewedBy) coverChanges.push({ kind: "cover", section: "Sign-off", text: [p.name, p.title].filter(Boolean).join(", "), from: "Template sample", to: "Reviewed by", details: [] });
  if (!details.preparedBy.length) warnings.push("No “report by” name was found; the signature block is blank — add the author before issue.");
  warnings.push("Signatures are not carried over; sign the report before issue.");

  const headingEntries: { level: number; text: string }[] = [];
  const appendixStarts: Element[] = [];
  let typedNumbers = 0;
  for (const it of items) {
    if (it.type !== "p") continue;
    const role = cls.paragraphs.get(it.id)?.role;
    const level = role && /^H[1-5]$/.test(role) ? Number(role[1]) : 0;
    if (!level) continue;
    const text = it.text.replace(/\s+/g, " ").trim();
    if (level <= 3) headingEntries.push({ level, text });
    if (TYPED_NUMBER.test(text)) typedNumbers++;
    if (level === 1 && it.region === "appendix" && APPENDIX.test(text)) appendixStarts.push(it.el);
  }
  rebuildToc(layout, headingNumbers(headingEntries));
  if (appendixStarts.length > 1) await splitAppendices(dst, layout, appendixStarts);
  if (typedNumbers) warnings.push(`${typedNumbers} heading(s) start with a typed number (e.g. “1.0”). TCG headings are numbered automatically — delete the typed numbers.`);
  if (importer.stats.sectionBreaksRemoved) warnings.push(`${importer.stats.sectionBreaksRemoved} section break(s) from the original were removed to keep the TCG page layout — check any landscape pages.`);
  if (!sections.limitations.length) warnings.push("No “Limitations” section was found in the report.");
  if (dst.has("word/settings.xml")) requestFieldUpdate(await dst.xml("word/settings.xml"));
  warnings.push(...summaryWarnings(summary));

  // ---- what was replaced rather than moved ----
  const replaced: ChangeEntry[] = [];
  const dropped = (ids: number[], section: string, to: string) => {
    for (const i of ids) {
      const b = blocks[i];
      if (!b.text && !b.imageInches) continue;
      replaced.push({ kind: "replaced", section, text: b.text ? snippet(b.text) : "(picture)", from: b.kind === "tbl" ? "Table" : "Paragraph", to, details: [] });
    }
  };
  const coverIds = range(0, map.bodyStart).filter((i) => !toc || i < toc[0] || i > toc[1]);
  dropped(coverIds, "Original cover page", "Replaced by the TCG cover");
  if (toc) replaced.push({ kind: "replaced", section: "Original table of contents", text: `${toc[1] - toc[0] + 1} block(s)`, from: "Table of contents", to: "Rebuilt from the headings", details: [] });
  if (map.signOff) dropped(range(map.signOff[0], map.signOff[1] + 1), "Original sign-off", "Replaced by the TCG sign-off");
  if (hfText) replaced.push({ kind: "replaced", section: "Original headers and footers", text: snippet(hfText, 140), from: "Header/footer", to: "Replaced by the TCG letterhead", details: [] });
  const bodyLike = coverIds.filter((i) => blocks[i].heading || blocks[i].text.length > 300).length;
  if (bodyLike) warnings.push(`${bodyLike} heading(s) or long paragraph(s) before the report body were treated as cover content and not carried over — check the “Replaced” list.`);

  // ---- verification ----
  const after = fingerprintOf([...moved.values()].filter((e) => e.parentNode), ["sectPr"]);
  assertSameContent(before, after, summary.emptyParagraphsRemoved);
  await pruneRels(dst, "word/document.xml");
  for (const part of ["word/document.xml", "word/footnotes.xml", "word/endnotes.xml", "word/comments.xml"]) await assertRelsResolve(dst, part);

  return {
    buffer: await dst.save(),
    summary,
    changes: [...coverChanges, ...replaced, ...changes],
    warnings,
    classifiedBy: cls.source,
    model: cls.model ?? analysis.model,
    mode: "rebuild",
    details,
    map,
  };
}
