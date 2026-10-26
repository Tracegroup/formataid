import type { DocxPackage } from "./docx-io";
import { ownRuns } from "./extract";
import { REL, Rels, relsPathFor, setContentType } from "./parts";
import { COLORS } from "./standards";
import { PPR_ORDER, W, child, children, closest, descendants, elementChildren, ensureFirst, isW, makeEl, remove, setChild, textOf, val, type Document, type Element } from "./xml";

// The fixed parts of the TCG template — cover, table of contents, sign-off and appendix
// sections — and filling them in for a rebuilt report.

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SIGN_OFF = /^trace consulting group( ltd\.?)?$/i;
const LIMITATIONS = /^limitations\.?$/i;

export interface TemplateLayout {
  body: Element;
  /** Cover table with the report type, project reference and date. */
  titleTable: Element;
  /** Cover table with the building photo, name, address and corporation number. */
  buildingTable: Element;
  tocTable: Element;
  /** Paragraph holding the section break that ends the table of contents. */
  tocBreak: Element;
  signOff: Element;
  signatureTable: Element;
  /** Page break between the signature block and Limitations. */
  limitationsPageBreak: Element | null;
  /** Paragraph holding the section break that ends the report body (before the appendices). */
  bodyBreak: Element;
  finalSectPr: Element;
}

const sectBreak = (el: Element) => isW(el, "p") && !!child(child(el, "pPr"), "sectPr");
const hasPageBreak = (el: Element) => descendants(el, "br").some((b) => b.getAttributeNS(W, "type") === "page" || b.getAttribute("w:type") === "page");

/**
 * Finds the template's fixed parts and removes its sample content (the example report body,
 * Limitations and appendix photos), leaving insertion points for the real report.
 */
export function prepareTemplate(doc: Document): TemplateLayout {
  const body = elementChildren(doc.documentElement!).find((e) => isW(e, "body"))!;
  const els = elementChildren(body);
  const tables = els.filter((e) => isW(e, "tbl"));
  const titleTable = tables.find((t) => /project reference/i.test(textOf(t)));
  const buildingTable = tables.find((t) => /building name/i.test(textOf(t)));
  const tocTable = tables.find((t) => descendants(t, "pStyle").some((s) => /^TOC\d$/.test(val(s) ?? "")));
  const breaks = els.filter(sectBreak);
  const tocBreak = tocTable ? breaks.find((b) => els.indexOf(b) > els.indexOf(tocTable)) : undefined;
  const signOff = tocBreak ? els.find((e, i) => i > els.indexOf(tocBreak) && isW(e, "p") && SIGN_OFF.test(textOf(e).trim())) : undefined;
  const signatureTable = signOff ? els.slice(els.indexOf(signOff) + 1).find((e) => isW(e, "tbl")) : undefined;
  const limitations = signatureTable ? els.find((e, i) => i > els.indexOf(signatureTable) && isW(e, "p") && LIMITATIONS.test(textOf(e).trim())) : undefined;
  const bodyBreak = limitations ? breaks.find((b) => els.indexOf(b) > els.indexOf(limitations)) : undefined;
  const finalSectPr = child(body, "sectPr");
  if (!titleTable || !buildingTable || !tocTable || !tocBreak || !signOff || !signatureTable || !limitations || !bodyBreak || !finalSectPr) {
    throw new Error("The TCG template does not have the expected cover, contents, sign-off and Limitations layout.");
  }
  const at = (e: Element) => els.indexOf(e);
  const between = (from: Element, to: Element) => els.slice(at(from) + 1, at(to));
  const afterSig = between(signatureTable, limitations);
  const limitationsPageBreak = afterSig.find(hasPageBreak) ?? null;

  for (const e of between(tocBreak, signOff)) remove(e);
  for (const e of els.slice(at(limitations), at(bodyBreak))) remove(e);
  for (const e of els.slice(at(bodyBreak) + 1)) if (e !== finalSectPr) remove(e);

  return { body, titleTable, buildingTable, tocTable, tocBreak, signOff, signatureTable, limitationsPageBreak, bodyBreak, finalSectPr };
}

// ---- text replacement that keeps the template's run formatting ----

function textRuns(p: Element): Element[] {
  return ownRuns(p).filter((r) => children(r, "t").length || children(r, "br").length || children(r, "tab").length);
}

/** Replaces a paragraph's text with the given lines (joined by line breaks), keeping the first text run's look. */
export function setParagraphLines(p: Element, lines: string[]): void {
  const doc = p.ownerDocument!;
  const runs = textRuns(p).filter((r) => !descendants(r, "drawing").length && !r.getElementsByTagName("mc:AlternateContent").length);
  const proto = runs.find((r) => children(r, "t").length) ?? runs[0];
  // A paragraph with no text yet takes the look of its paragraph mark.
  const rPr = proto ? child(proto, "rPr") : child(child(p, "pPr"), "rPr");
  const anchor = runs[0] ?? null;
  lines.forEach((line, i) => {
    const r = makeEl(doc, "r");
    if (rPr) r.appendChild(rPr.cloneNode(true));
    if (i > 0) r.appendChild(makeEl(doc, "br"));
    const t = makeEl(doc, "t");
    t.setAttribute("xml:space", "preserve");
    t.appendChild(doc.createTextNode(line));
    r.appendChild(t);
    if (anchor) anchor.parentNode!.insertBefore(r, anchor);
    else p.appendChild(r);
  });
  for (const r of runs) remove(r);
}

function paragraphMatching(el: Element, re: RegExp): Element | null {
  return descendants(el, "p").find((p) => re.test(textOf(p))) ?? null;
}

export const PLACEHOLDER_REFERENCE = "XX.XXXX.X";

export interface CoverFill {
  title?: string;
  projectReference?: string;
  date?: string;
  buildingName?: string;
  addressLines?: string[];
  corporation?: string;
}

/** Fills the cover placeholders; fields left undefined keep the template's placeholder text. */
export function fillCover(layout: TemplateLayout, f: CoverFill): void {
  const titleP = paragraphMatching(layout.titleTable, /XXXX/);
  if (titleP && f.title) setParagraphLines(titleP, [f.title]);
  const refP = paragraphMatching(layout.titleTable, /Project Reference/);
  if (refP && (f.projectReference || f.date)) {
    const current = textOf(refP).trim();
    const [, , date = "Month DD, 20YY"] = /^Project Reference\s*(.*?)\s*\|\s*(.*)$/.exec(current) ?? [];
    // The template's sample number looks real; a missing one gets an obvious placeholder.
    setParagraphLines(refP, [`Project Reference ${f.projectReference ?? PLACEHOLDER_REFERENCE} | ${f.date ?? date}`]);
  } else if (refP) {
    setParagraphLines(refP, [textOf(refP).trim().replace(/^Project Reference\s*[^|]*/, `Project Reference ${PLACEHOLDER_REFERENCE} `)]);
  }
  const nameP = paragraphMatching(layout.buildingTable, /BUILDING NAME/);
  if (nameP && f.buildingName) setParagraphLines(nameP, [f.buildingName]);
  const addrP = paragraphMatching(layout.buildingTable, /ADDRESS LINE/);
  if (addrP && f.addressLines?.length) setParagraphLines(addrP, f.addressLines);
  const corpP = paragraphMatching(layout.buildingTable, /####/);
  if (corpP && f.corporation) setParagraphLines(corpP, [f.corporation]);
}

/**
 * Puts the report's photo into the cover's round frame (in place of the template's sample photo),
 * cropped to a square from the centre so it is not stretched.
 */
export async function setCoverPhoto(pkg: DocxPackage, layout: TemplateLayout, imagePart: string, aspect: number): Promise<boolean> {
  const blip = Array.from(layout.buildingTable.getElementsByTagNameNS(A, "blip"))[0] as Element | undefined;
  const oldId = blip?.getAttributeNS(R, "embed");
  if (!blip || !oldId) return false;
  const rels = await Rels.load(pkg, "word/document.xml");
  const newId = rels.add(REL.image, imagePart);
  // The VML fallback for older Word versions refers to the same image.
  for (const el of Array.from(layout.buildingTable.getElementsByTagName("*")) as Element[]) {
    for (const a of Array.from(el.attributes)) if (a.namespaceURI === R && a.value === oldId) el.setAttributeNS(R, a.name, newId);
  }
  const fill = blip.parentNode as Element;
  for (const old of Array.from(fill.getElementsByTagNameNS(A, "srcRect"))) remove(old as Element);
  if (aspect > 0 && Math.abs(aspect - 1) > 0.01) {
    const rect = fill.ownerDocument!.createElementNS(A, "a:srcRect");
    const crop = String(Math.round(((1 - (aspect > 1 ? 1 / aspect : aspect)) / 2) * 100000));
    if (aspect > 1) {
      rect.setAttribute("l", crop);
      rect.setAttribute("r", crop);
    } else {
      rect.setAttribute("t", crop);
      rect.setAttribute("b", crop);
    }
    fill.insertBefore(rect, blip.nextSibling);
  }
  return true;
}

/**
 * Removes the template's sample building photo (a different property) from the round cover frame,
 * leaving the frame filled with the TCG light blue until a photo is added.
 */
export async function clearCoverPhoto(layout: TemplateLayout): Promise<boolean> {
  const blip = Array.from(layout.buildingTable.getElementsByTagNameNS(A, "blip"))[0] as Element | undefined;
  const oldId = blip?.getAttributeNS(R, "embed");
  if (!blip || !oldId) return false;
  const doc = layout.buildingTable.ownerDocument!;
  const blipFill = blip.parentNode as Element;
  const solid = doc.createElementNS(A, "a:solidFill");
  const color = doc.createElementNS(A, "a:srgbClr");
  color.setAttribute("val", COLORS.tableBody);
  solid.appendChild(color);
  blipFill.parentNode!.replaceChild(solid, blipFill);
  // The VML fallback for older Word versions fills the same shape with the image.
  for (const el of Array.from(layout.buildingTable.getElementsByTagName("*")) as Element[]) {
    if (Array.from(el.attributes).some((a) => a.namespaceURI === R && a.value === oldId)) remove(el);
  }
  return true;
}

export interface Signatory {
  name: string;
  title: string;
}

/**
 * Fills the signature table: up to two "Report by" and two "Reviewed by" people. The template's
 * sample names and signature images are always removed.
 */
export function fillSignatures(layout: TemplateLayout, preparedBy: Signatory[], reviewedBy: Signatory[]): void {
  const t = layout.signatureTable;
  for (const d of descendants(t, "drawing")) {
    const r = closest(d, "r");
    if (r) remove(r);
  }
  const rows = children(t, "tr");
  // Rows come in pairs: a label row ("Report by:" + space to sign) and a name/title row.
  const slots: { label: Element; names: Element; text: string; who: Signatory | undefined }[] = [];
  const add = (labelRow: Element | undefined, nameRow: Element | undefined, text: string, people: Signatory[]) => {
    if (!labelRow || !nameRow) return;
    children(labelRow, "tc").forEach((tc, i) => slots.push({ label: tc, names: children(nameRow, "tc")[i], text, who: people[i] }));
  };
  add(rows[0], rows[1], "Report by:", preparedBy);
  add(rows[2], rows[3], "Reviewed by:", reviewedBy);
  for (const s of slots) {
    if (!s.names) continue;
    const labelP = children(s.label, "p")[0];
    const nameParas = children(s.names, "p");
    if (!s.who) {
      if (labelP) setParagraphLines(labelP, [""]);
      for (const p of nameParas) setParagraphLines(p, [""]);
      continue;
    }
    if (labelP) setParagraphLines(labelP, [s.text]);
    // An empty cell borrows the formatting of its neighbour's name and title.
    const filled = slots.find((o) => o.names && children(o.names, "p").some((p) => textOf(p).trim()));
    const protoParas = nameParas.some((p) => textOf(p).trim()) ? nameParas : filled ? children(filled.names, "p") : nameParas;
    if (protoParas !== nameParas) {
      for (const p of nameParas) remove(p);
      for (const p of protoParas.slice(0, 2)) s.names.appendChild(p.cloneNode(true));
    }
    const [nameP, titleP] = children(s.names, "p");
    if (nameP) setParagraphLines(nameP, [s.who.name]);
    if (titleP) setParagraphLines(titleP, [s.who.title]);
  }
  // Nobody to list as reviewer: drop that pair of rows rather than leave an empty "Reviewed by" block.
  if (!reviewedBy.length && rows[2] && rows[3]) {
    remove(rows[2]);
    remove(rows[3]);
  }
  // Cells with only empty paragraphs keep one so the table stays valid.
  for (const tc of descendants(t, "tc")) if (!children(tc, "p").length) tc.appendChild(makeEl(t.ownerDocument!, "p"));
  keepSignOffTogether(layout);
}

/** Keeps the company name and the whole signature table on one page. */
function keepSignOffTogether(layout: TemplateLayout): void {
  const doc = layout.signatureTable.ownerDocument!;
  const keepNext = (p: Element) => setChild(ensureFirst(p, "pPr"), makeEl(doc, "keepNext"), PPR_ORDER);
  keepNext(layout.signOff);
  const rows = children(layout.signatureTable, "tr");
  rows.forEach((tr, i) => {
    const trPr = ensureFirst(tr, "trPr");
    if (!child(trPr, "cantSplit")) trPr.insertBefore(makeEl(doc, "cantSplit"), trPr.firstChild);
    if (i < rows.length - 1) for (const p of descendants(tr, "p")) keepNext(p);
  });
}

export interface TocEntry {
  level: 1 | 2 | 3;
  number: string;
  text: string;
}

/**
 * Replaces the template's sample contents entries with the report's headings. Page numbers are
 * filled in by Word when it updates the field on opening.
 */
export function rebuildToc(layout: TemplateLayout, entries: TocEntry[]): void {
  const doc = layout.tocTable.ownerDocument!;
  const old = descendants(layout.tocTable, "p").filter((p) => /^TOC\d$/.test(val(child(child(p, "pPr"), "pStyle")) ?? ""));
  if (!old.length) return;
  const instr = descendants(layout.tocTable, "instrText").find((t) => /\bTOC\b/.test(t.textContent ?? ""))?.textContent ?? ' TOC \\o "1-3" \\h \\z \\u ';
  const parent = old[0].parentNode!;
  const fieldRun = (type: string) => {
    const r = makeEl(doc, "r");
    r.appendChild(makeEl(doc, "fldChar", type === "begin" ? { fldCharType: type, dirty: "true" } : { fldCharType: type }));
    return r;
  };
  const textRun = (text: string) => {
    const r = makeEl(doc, "r");
    const t = makeEl(doc, "t");
    t.setAttribute("xml:space", "preserve");
    t.appendChild(doc.createTextNode(text));
    r.appendChild(t);
    return r;
  };
  const rows = entries.length ? entries : [{ level: 1 as const, number: "", text: "Right-click and choose Update Field to build the table of contents." }];
  const paras = rows.map((e) => {
    const p = makeEl(doc, "p");
    const pPr = makeEl(doc, "pPr");
    pPr.appendChild(makeEl(doc, "pStyle", { val: `TOC${e.level}` }));
    p.appendChild(pPr);
    if (e.number) {
      p.appendChild(textRun(e.number));
      const tab = makeEl(doc, "r");
      tab.appendChild(makeEl(doc, "tab"));
      p.appendChild(tab);
    }
    p.appendChild(textRun(e.text));
    return p;
  });
  const first = paras[0];
  const instrRun = makeEl(doc, "r");
  const it = makeEl(doc, "instrText");
  it.setAttribute("xml:space", "preserve");
  it.appendChild(doc.createTextNode(instr));
  instrRun.appendChild(it);
  const firstContent = elementChildren(first)[1] ?? null;
  first.insertBefore(fieldRun("begin"), firstContent);
  first.insertBefore(instrRun, firstContent);
  first.insertBefore(fieldRun("separate"), firstContent);
  paras[paras.length - 1].appendChild(fieldRun("end"));
  for (const p of paras) parent.insertBefore(p, old[0]);
  for (const p of old) remove(p);
}

/** When the report has no appendices, the appendix section is dropped and the body section ends the document. */
export function dropAppendixSection(layout: TemplateLayout): void {
  const bodySect = child(child(layout.bodyBreak, "pPr"), "sectPr")!;
  layout.body.replaceChild(bodySect, layout.finalSectPr);
  remove(layout.bodyBreak);
  layout.finalSectPr = bodySect;
}

/** When the report has no Limitations, the page break that would start them is removed too. */
export function dropLimitationsBreak(layout: TemplateLayout): void {
  if (layout.limitationsPageBreak) remove(layout.limitationsPageBreak);
  layout.limitationsPageBreak = null;
}

/**
 * Starts a new section before each appendix after the first, so each one numbers its pages
 * "A2-1", "A3-1" … like the template's "A1-" footer.
 */
export async function splitAppendices(pkg: DocxPackage, layout: TemplateLayout, starts: Element[]): Promise<void> {
  if (starts.length < 2) return;
  const doc = layout.body.ownerDocument!;
  const rels = await Rels.load(pkg, "word/document.xml");
  const footerRef = child(layout.finalSectPr, "footerReference");
  const footerRel = footerRef ? rels.get(footerRef.getAttributeNS(R, "id") ?? "") : null;
  const footerPart = footerRel ? rels.resolve(footerRel) : null;
  const footerXml = footerPart ? await pkg.text(footerPart) : null;

  const footerFor = async (n: number): Promise<string | null> => {
    if (!footerRel || !footerPart || !footerXml) return null;
    if (n === 1) return footerRel.id;
    const part = footerPart.replace(/(\.xml)$/, `_a${n}$1`);
    pkg.setBytes(part, new TextEncoder().encode(footerXml.replace(/>A1-</g, `>A${n}-<`)));
    await setContentType(pkg, part, { override: "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml", ext: "xml", byExt: null });
    const footerRels = await pkg.bytes(relsPathFor(footerPart));
    if (footerRels) pkg.setBytes(relsPathFor(part), footerRels);
    return rels.add(footerRel.type, part);
  };

  // Section n ends just before appendix n+1 starts; the last one ends at the body's final sectPr.
  for (let i = 0; i < starts.length; i++) {
    const id = await footerFor(i + 1);
    const sect = i === starts.length - 1 ? layout.finalSectPr : (layout.finalSectPr.cloneNode(true) as Element);
    const ref = child(sect, "footerReference");
    if (ref && id) ref.setAttributeNS(R, "r:id", id);
    if (i < starts.length - 1) {
      const p = makeEl(doc, "p");
      const pPr = makeEl(doc, "pPr");
      pPr.appendChild(sect);
      p.appendChild(pPr);
      layout.body.insertBefore(p, starts[i + 1]);
    }
  }
}

// Settings children that must come after w:updateFields (ECMA-376 order).
const AFTER_UPDATE_FIELDS = [
  "hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang",
  "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade", "captions",
  "readModeInkLockDown", "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
];

/** Asks Word to refresh the table of contents and other fields when the document is opened. */
export function requestFieldUpdate(settings: Document): void {
  const root = settings.documentElement!;
  if (child(root, "updateFields")) return;
  const el = makeEl(settings, "updateFields", { val: "true" });
  const before = elementChildren(root).find((c) => AFTER_UPDATE_FIELDS.includes(c.localName ?? "") || c.namespaceURI?.includes("/math"));
  root.insertBefore(el, before ?? null);
}
