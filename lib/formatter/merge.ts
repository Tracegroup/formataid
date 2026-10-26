import type { DocxPackage } from "./docx-io";
import { PartCopier, REL, Rels } from "./parts";
import { W, attr, child, children, descendants, elementChildren, isW, remove, val, type Document, type Element } from "./xml";

// Moves body blocks from a source report into the TCG template package, carrying along
// the styles, lists, footnotes, comments and linked parts they depend on.

const WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

/** Elements whose w:id only has to be unique (bookmarks, tracked changes, permissions). */
const ANNOTATION_IDS = new Set([
  "bookmarkStart", "bookmarkEnd", "ins", "del", "moveFrom", "moveTo", "moveFromRangeStart", "moveFromRangeEnd",
  "moveToRangeStart", "moveToRangeEnd", "pPrChange", "rPrChange", "tblPrChange", "trPrChange", "tcPrChange",
  "sectPrChange", "tblGridChange", "numberingChange", "cellIns", "cellDel", "cellMerge", "customXmlInsRangeStart",
  "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd", "permStart", "permEnd",
]);

/** Template styles that list definitions must not be linked to (they own the TCG lists). */
const TCG_LINKED = /^(Heading[1-9]|ListParagraph)$/;

function maxAttr(doc: Document, ns: string, name: string, attrName: string): number {
  let max = 0;
  for (const el of Array.from(doc.getElementsByTagNameNS(ns, name)) as Element[]) {
    const n = Number(el.getAttribute(attrName) ?? el.getAttributeNS(W, attrName));
    if (Number.isFinite(n) && n > max) max = n;
  }
  return max;
}

function maxAnnotationId(doc: Document): number {
  let max = 0;
  for (const name of ANNOTATION_IDS) {
    for (const el of descendants(doc, name)) {
      const n = Number(attr(el, "id"));
      if (Number.isFinite(n) && n > max) max = n;
    }
  }
  return max;
}

export interface ImportStats {
  sectionBreaksRemoved: number;
  footnotes: number;
  endnotes: number;
  comments: number;
  stylesAdded: string[];
  listsAdded: number;
}

export class BlockImporter {
  readonly copier: PartCopier;
  readonly stats: ImportStats = { sectionBreaksRemoved: 0, footnotes: 0, endnotes: 0, comments: 0, stylesAdded: [], listsAdded: 0 };
  /** Source numId → destination numId. */
  readonly numIds = new Map<string, string>();
  private imported: Element[] = [];

  private constructor(
    readonly src: DocxPackage,
    readonly dst: DocxPackage,
    private srcDoc: Document,
    private dstDoc: Document,
    private idOffset: number,
    private nextDocPr: number
  ) {
    this.copier = new PartCopier(src, dst);
  }

  static async create(src: DocxPackage, dst: DocxPackage): Promise<BlockImporter> {
    const srcDoc = await src.xml("word/document.xml");
    const dstDoc = await dst.xml("word/document.xml");
    return new BlockImporter(src, dst, srcDoc, dstDoc, maxAnnotationId(dstDoc) + 1, maxAttr(dstDoc, WP, "docPr", "id") + 1);
  }

  /** Copies one source block into the destination document (not yet inserted) and returns the copy. */
  importBlock(el: Element): Element {
    const copy = this.dstDoc.importNode(el, true) as Element;
    // Section breaks belong to the template; a source break would split the TCG layout.
    for (const s of descendants(copy, "sectPr")) {
      if (isW(s.parentNode as Element, "pPr")) {
        remove(s);
        this.stats.sectionBreaksRemoved++;
      }
    }
    for (const name of ANNOTATION_IDS) {
      for (const a of descendants(copy, name)) {
        const n = Number(attr(a, "id"));
        if (Number.isFinite(n)) a.setAttributeNS(W, "w:id", String(n + this.idOffset));
      }
    }
    for (const d of Array.from(copy.getElementsByTagNameNS(WP, "docPr")) as Element[]) d.setAttribute("id", String(this.nextDocPr++));
    this.imported.push(copy);
    return copy;
  }

  /** Call once after all blocks are imported: copies what the imported blocks refer to. */
  async finish(): Promise<void> {
    const srcRels = await Rels.load(this.src, "word/document.xml");
    await this.copier.remapElements(this.imported, "word/document.xml", "word/document.xml");
    await this.copyNotes("footnote", REL.footnotes, srcRels);
    await this.copyNotes("endnote", REL.endnotes, srcRels);
    await this.copyComments(srcRels);
    await this.copyStyles();
    await this.copyNumbering();
  }

  // ---- footnotes / endnotes ----

  private async copyNotes(kind: "footnote" | "endnote", relType: string, srcRels: Rels): Promise<void> {
    const refs = this.imported.flatMap((el) => descendants(el, `${kind}Reference`));
    if (!refs.length) return;
    const srcRel = srcRels.byType(relType);
    const dstRel = (await Rels.load(this.dst, "word/document.xml")).byType(relType);
    if (!srcRel || !dstRel) throw new Error(`Cannot copy ${kind}s: the ${srcRel ? "template" : "report"} has no ${kind}s part.`);
    const srcPart = srcRels.resolve(srcRel);
    const dstPart = (await Rels.load(this.dst, "word/document.xml")).resolve(dstRel);
    const srcNotes = await this.src.xml(srcPart);
    const dstNotes = await this.dst.xml(dstPart);
    const byId = new Map(descendants(srcNotes, kind).map((n) => [attr(n, "id"), n] as const));
    let next = Math.max(0, ...descendants(dstNotes, kind).map((n) => Number(attr(n, "id")) || 0)) + 1;
    const copies: Element[] = [];
    for (const ref of refs) {
      const note = byId.get(attr(ref, "id"));
      if (!note) continue;
      const copy = dstNotes.importNode(note, true) as Element;
      const id = String(next++);
      copy.setAttributeNS(W, "w:id", id);
      ref.setAttributeNS(W, "w:id", id);
      dstNotes.documentElement!.appendChild(copy);
      copies.push(copy);
    }
    await this.copier.remapElements(copies, srcPart, dstPart);
    this.imported.push(...copies);
    if (kind === "footnote") this.stats.footnotes = copies.length;
    else this.stats.endnotes = copies.length;
  }

  // ---- comments ----

  private async copyComments(srcRels: Rels): Promise<void> {
    const ids = new Set(this.imported.flatMap((el) => descendants(el, "commentReference")).map((r) => attr(r, "id")));
    const srcRel = srcRels.byType(REL.comments);
    if (!ids.size || !srcRel) return;
    const dstRels = await Rels.load(this.dst, "word/document.xml");
    if (dstRels.byType(REL.comments)) throw new Error("The template already has comments; cannot merge the report's comments.");
    // The template has no comments, so the report's comment parts are copied whole and keep their ids.
    // Threading/resolved state (commentsExtended, commentsIds, people …) travels with them.
    for (const rel of srcRels.all()) {
      if (rel.external || !/\/(comments|commentsExtended|commentsIds|commentsExtensible|people)$/.test(rel.type)) continue;
      const part = await this.copier.copyPart(srcRels.resolve(rel));
      dstRels.add(rel.type, part);
      if (rel.type === REL.comments) {
        const doc = await this.dst.xml(part);
        for (const c of descendants(doc, "comment")) if (!ids.has(attr(c, "id"))) remove(c);
        this.stats.comments = descendants(doc, "comment").length;
        this.imported.push(doc.documentElement!);
      }
    }
  }

  // ---- styles ----

  private async copyStyles(): Promise<void> {
    if (!this.src.has("word/styles.xml")) return;
    const srcStyles = await this.src.xml("word/styles.xml");
    const dstStyles = await this.dst.xml("word/styles.xml");
    const srcById = new Map<string, Element>();
    for (const s of descendants(srcStyles, "style")) srcById.set(attr(s, "styleId") ?? "", s);
    const dstIds = new Set(descendants(dstStyles, "style").map((s) => attr(s, "styleId")));
    const dstNames = new Set(descendants(dstStyles, "style").map((s) => (val(child(s, "name")) ?? "").toLowerCase()));

    const want = new Set<string>();
    for (const el of this.imported) {
      for (const name of ["pStyle", "rStyle", "tblStyle"]) for (const s of descendants(el, name)) want.add(val(s) ?? "");
    }
    const queue = [...want];
    while (queue.length) {
      const id = queue.shift()!;
      if (!id || dstIds.has(id)) continue;
      const source = srcById.get(id);
      if (!source) continue;
      const copy = dstStyles.importNode(source, true) as Element;
      const nameEl = child(copy, "name");
      const name = val(nameEl) ?? id;
      if (nameEl && dstNames.has(name.toLowerCase())) nameEl.setAttributeNS(W, "w:val", `${name} (report)`);
      dstStyles.documentElement!.appendChild(copy);
      dstIds.add(id);
      this.stats.stylesAdded.push(id);
      this.imported.push(copy);
      for (const ref of ["basedOn", "link", "next"]) {
        const v = val(child(copy, ref));
        if (v && !dstIds.has(v)) queue.push(v);
      }
    }
  }

  // ---- numbering ----

  private async copyNumbering(): Promise<void> {
    const used = new Set<string>();
    for (const el of this.imported) for (const n of descendants(el, "numId")) if (val(n) && val(n) !== "0") used.add(val(n)!);
    for (const id of this.extraNumIds) used.add(id);
    if (!used.size || !this.src.has("word/numbering.xml")) return;
    const srcNum = await this.src.xml("word/numbering.xml");
    const dstNum = await this.dst.xml("word/numbering.xml");
    const root = dstNum.documentElement!;
    const srcNums = new Map(descendants(srcNum, "num").map((n) => [attr(n, "numId") ?? "", n] as const));
    const srcAbstracts = new Map(descendants(srcNum, "abstractNum").map((a) => [attr(a, "abstractNumId") ?? "", a] as const));
    let nextAbstract = Math.max(-1, ...descendants(dstNum, "abstractNum").map((a) => Number(attr(a, "abstractNumId")) || 0)) + 1;
    let nextNum = Math.max(0, ...descendants(dstNum, "num").map((n) => Number(attr(n, "numId")) || 0)) + 1;
    const abstractMap = new Map<string, string>();

    for (const srcId of used) {
      const num = srcNums.get(srcId);
      if (!num) continue;
      const srcAbstractId = val(child(num, "abstractNumId")) ?? "";
      let abstractId = abstractMap.get(srcAbstractId);
      if (!abstractId) {
        const abstract = srcAbstracts.get(srcAbstractId);
        if (!abstract) continue;
        const copy = dstNum.importNode(abstract, true) as Element;
        abstractId = String(nextAbstract++);
        copy.setAttributeNS(W, "w:abstractNumId", abstractId);
        const nsid = child(copy, "nsid");
        if (nsid) nsid.setAttributeNS(W, "w:val", Math.floor(Math.random() * 0xffffffff).toString(16).toUpperCase().padStart(8, "0"));
        for (const lvl of children(copy, "lvl")) {
          const ps = child(lvl, "pStyle");
          if (ps && TCG_LINKED.test(val(ps) ?? "")) remove(ps);
        }
        const firstNum = elementChildren(root).find((c) => isW(c, "num") || isW(c, "numIdMacAtCleanup"));
        root.insertBefore(copy, firstNum ?? null);
        abstractMap.set(srcAbstractId, abstractId);
      }
      const copy = dstNum.importNode(num, true) as Element;
      const numId = String(nextNum++);
      copy.setAttributeNS(W, "w:numId", numId);
      child(copy, "abstractNumId")!.setAttributeNS(W, "w:val", abstractId);
      const cleanup = elementChildren(root).find((c) => isW(c, "numIdMacAtCleanup"));
      root.insertBefore(copy, cleanup ?? null);
      this.numIds.set(srcId, numId);
      this.stats.listsAdded++;
    }

    for (const el of this.imported) {
      for (const n of descendants(el, "numId")) {
        const mapped = this.numIds.get(val(n) ?? "");
        if (mapped) n.setAttributeNS(W, "w:val", mapped);
      }
    }
  }

  /** numIds that the formatter will write later (numbered lists inheriting their list from a style). */
  readonly extraNumIds = new Set<string>();
}
