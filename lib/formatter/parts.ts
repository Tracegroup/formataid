import path from "node:path/posix";
import type { DocxPackage } from "./docx-io";
import type { Attr } from "@xmldom/xmldom";
import { parseXml, type Document, type Element } from "./xml";

// Package plumbing for moving content between two .docx files: relationships, content types and part copies.

export const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT = "http://schemas.openxmlformats.org/package/2006/content-types";
const OFFICE = "urn:schemas-microsoft-com:office:office";
const CONTENT_TYPES = "[Content_Types].xml";

export const REL = {
  footnotes: `${R}/footnotes`,
  endnotes: `${R}/endnotes`,
  comments: `${R}/comments`,
  image: `${R}/image`,
};

export function relsPathFor(part: string): string {
  return path.join(path.dirname(part), "_rels", `${path.basename(part)}.rels`);
}

export interface Rel {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

function allElements(el: Element | Document): Element[] {
  return Array.from(el.getElementsByTagName("*")) as Element[];
}

/** The relationships of one part. Created empty if the part has none yet. */
export class Rels {
  private constructor(
    readonly part: string,
    private doc: Document
  ) {}

  static async load(pkg: DocxPackage, part: string): Promise<Rels> {
    const p = relsPathFor(part);
    if (pkg.has(p)) return new Rels(part, await pkg.xml(p));
    const doc = parseXml(`<Relationships xmlns="${PKG_RELS}"/>`);
    pkg.setXml(p, doc);
    return new Rels(part, doc);
  }

  private elements(): Element[] {
    return Array.from(this.doc.getElementsByTagNameNS(PKG_RELS, "Relationship")) as Element[];
  }

  all(): Rel[] {
    return this.elements().map((e) => ({
      id: e.getAttribute("Id") ?? "",
      type: e.getAttribute("Type") ?? "",
      target: e.getAttribute("Target") ?? "",
      external: e.getAttribute("TargetMode") === "External",
    }));
  }

  get(id: string): Rel | null {
    return this.all().find((r) => r.id === id) ?? null;
  }

  byType(type: string): Rel | null {
    return this.all().find((r) => r.type === type) ?? null;
  }

  /** Package path of an internal relationship's target. */
  resolve(rel: Rel): string {
    return rel.target.startsWith("/") ? rel.target.slice(1) : path.normalize(path.join(path.dirname(this.part), rel.target));
  }

  /** Adds a relationship (reusing an identical one) and returns its id. `target` is a package path unless external. */
  add(type: string, target: string, external = false): string {
    const rel = external ? target : path.relative(path.dirname(this.part), target);
    const same = this.all().find((r) => r.type === type && r.target === rel && r.external === external);
    if (same) return same.id;
    const used = new Set(this.all().map((r) => r.id));
    let n = used.size + 1;
    while (used.has(`rId${n}`)) n++;
    const el = this.doc.createElementNS(PKG_RELS, "Relationship");
    el.setAttribute("Id", `rId${n}`);
    el.setAttribute("Type", type);
    el.setAttribute("Target", rel);
    if (external) el.setAttribute("TargetMode", "External");
    this.doc.documentElement!.appendChild(el);
    return `rId${n}`;
  }

  remove(id: string): void {
    const el = this.elements().find((e) => e.getAttribute("Id") === id);
    el?.parentNode?.removeChild(el);
  }
}

/** Attributes that hold relationship ids: anything in the r: namespace, plus VML's o:relid. */
export function relAttributes(el: Element): Attr[] {
  return Array.from(el.attributes).filter((a) => a.namespaceURI === R || (a.namespaceURI === OFFICE && a.localName === "relid"));
}

/** Content type of a part, from its Override or its extension's Default. */
async function contentTypeOf(pkg: DocxPackage, part: string): Promise<{ override: string | null; ext: string; byExt: string | null }> {
  const doc = await pkg.xml(CONTENT_TYPES);
  const ext = path.extname(part).slice(1).toLowerCase();
  let override: string | null = null;
  let byExt: string | null = null;
  for (const o of Array.from(doc.getElementsByTagNameNS(CT, "Override")) as Element[]) {
    if (o.getAttribute("PartName") === `/${part}`) override = o.getAttribute("ContentType");
  }
  for (const d of Array.from(doc.getElementsByTagNameNS(CT, "Default")) as Element[]) {
    if ((d.getAttribute("Extension") ?? "").toLowerCase() === ext) byExt = d.getAttribute("ContentType");
  }
  return { override, ext, byExt };
}

export async function setContentType(pkg: DocxPackage, part: string, type: { override: string | null; ext: string; byExt: string | null }): Promise<void> {
  const doc = await pkg.xml(CONTENT_TYPES);
  const root = doc.documentElement!;
  if (type.override) {
    const el = doc.createElementNS(CT, "Override");
    el.setAttribute("PartName", `/${part}`);
    el.setAttribute("ContentType", type.override);
    root.appendChild(el);
    return;
  }
  const have = (Array.from(doc.getElementsByTagNameNS(CT, "Default")) as Element[]).some((d) => (d.getAttribute("Extension") ?? "").toLowerCase() === type.ext);
  if (have || !type.byExt) return;
  const el = doc.createElementNS(CT, "Default");
  el.setAttribute("Extension", type.ext);
  el.setAttribute("ContentType", type.byExt);
  // Defaults conventionally come before Overrides.
  root.insertBefore(el, root.firstChild);
}

export async function removeContentType(pkg: DocxPackage, part: string): Promise<void> {
  const doc = await pkg.xml(CONTENT_TYPES);
  for (const o of Array.from(doc.getElementsByTagNameNS(CT, "Override")) as Element[]) {
    if (o.getAttribute("PartName") === `/${part}`) o.parentNode?.removeChild(o);
  }
}

/** Copies parts (with everything they link to) from one package into another, renaming on collision. */
export class PartCopier {
  private copied = new Map<string, string>();
  private relCache = new Map<string, Rels>();

  constructor(
    readonly src: DocxPackage,
    readonly dst: DocxPackage
  ) {}

  async rels(pkg: DocxPackage, part: string): Promise<Rels> {
    const key = `${pkg === this.src ? "s" : "d"}:${part}`;
    let r = this.relCache.get(key);
    if (!r) {
      r = await Rels.load(pkg, part);
      this.relCache.set(key, r);
    }
    return r;
  }

  private freeName(part: string): string {
    if (!this.dst.has(part)) return part;
    const dir = path.dirname(part);
    const ext = path.extname(part);
    const base = path.basename(part, ext);
    for (let n = 1; ; n++) {
      const candidate = path.join(dir, `${base}_src${n}${ext}`);
      if (!this.dst.has(candidate)) return candidate;
    }
  }

  /** Copies a source part and its relationship tree; returns the destination path. */
  async copyPart(srcPart: string): Promise<string> {
    const done = this.copied.get(srcPart);
    if (done) return done;
    const data = await this.src.bytes(srcPart);
    if (!data) throw new Error(`Missing part ${srcPart}`);
    const dstPart = this.freeName(srcPart);
    this.copied.set(srcPart, dstPart);
    this.dst.setBytes(dstPart, data);
    await setContentType(this.dst, dstPart, await contentTypeOf(this.src, srcPart));
    if (this.src.has(relsPathFor(srcPart))) {
      const srcRels = await this.rels(this.src, srcPart);
      const dstRels = await this.rels(this.dst, dstPart);
      for (const rel of srcRels.all()) {
        // Keep the same ids so the copied part's own references stay valid.
        const target = rel.external ? rel.target : await this.copyPart(srcRels.resolve(rel));
        const id = dstRels.add(rel.type, target, rel.external);
        if (id !== rel.id) throw new Error(`Relationship id clash copying ${srcPart}`);
      }
    }
    return dstPart;
  }

  /**
   * Rewrites relationship ids inside elements that moved from srcPart (source) into dstPart (destination),
   * copying any images, charts or embedded objects they point to.
   */
  async remapElements(roots: Element[], srcPart: string, dstPart: string): Promise<void> {
    const srcRels = await this.rels(this.src, srcPart);
    const dstRels = await this.rels(this.dst, dstPart);
    const map = new Map<string, string>();
    for (const root of roots) {
      for (const el of [root, ...allElements(root)]) {
        for (const a of relAttributes(el)) {
          let id = map.get(a.value);
          if (!id) {
            const rel = srcRels.get(a.value);
            if (!rel) continue;
            const target = rel.external ? rel.target : await this.copyPart(srcRels.resolve(rel));
            id = dstRels.add(rel.type, target, rel.external);
            map.set(a.value, id);
          }
          el.setAttributeNS(a.namespaceURI!, a.name, id);
        }
      }
    }
  }
}

/** Relationship types that are only referenced from markup and can be dropped once nothing uses them. */
const PRUNABLE = /\/(image|hyperlink|oleObject|chart|package|diagramData|diagramLayout|diagramQuickStyle|diagramColors|diagramDrawing|video|audio|media)$/;

/** Removes unused image/hyperlink/object relationships from a part, and deletes parts nothing links to anymore. */
export async function pruneRels(pkg: DocxPackage, part: string): Promise<number> {
  const doc = await pkg.xml(part);
  const used = new Set<string>();
  for (const el of allElements(doc)) for (const a of relAttributes(el)) used.add(a.value);
  const rels = await Rels.load(pkg, part);
  const dropped: string[] = [];
  for (const rel of rels.all()) {
    if (used.has(rel.id) || !PRUNABLE.test(rel.type)) continue;
    rels.remove(rel.id);
    if (!rel.external) dropped.push(rels.resolve(rel));
  }
  if (!dropped.length) return 0;
  // A target may still be used by another part (e.g. a header logo).
  const stillLinked = new Set<string>();
  for (const p of pkg.paths().filter((x) => x.endsWith(".rels") && x !== "_rels/.rels")) {
    const owner = path.join(path.dirname(path.dirname(p)), path.basename(p, ".rels"));
    const r = await Rels.load(pkg, owner);
    for (const rel of r.all()) if (!rel.external) stillLinked.add(r.resolve(rel));
  }
  let n = 0;
  for (const target of new Set(dropped)) {
    if (stillLinked.has(target)) continue;
    pkg.delete(target);
    await removeContentType(pkg, target);
    n++;
  }
  return n;
}

/** Throws if markup in the part refers to a relationship that does not exist, or to a missing part. */
export async function assertRelsResolve(pkg: DocxPackage, part: string): Promise<void> {
  if (!pkg.has(part)) return;
  const doc = await pkg.xml(part);
  const rels = await Rels.load(pkg, part);
  for (const el of allElements(doc)) {
    for (const a of relAttributes(el)) {
      const rel = rels.get(a.value);
      if (!rel) throw new Error(`${part} refers to missing relationship ${a.value}`);
      if (!rel.external && !pkg.has(rels.resolve(rel))) throw new Error(`${part} links to missing part ${rels.resolve(rel)}`);
    }
  }
}
