import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { attr, esc, HEAD } from "./xml.ts";

export type Rel = { id: string; type: string; target: string; external: boolean };

const dirOf = (part: string) => part.slice(0, part.lastIndexOf("/") + 1);
export const relsPath = (part: string) => `${dirOf(part)}_rels/${part.slice(dirOf(part).length)}.rels`;

export function resolve(from: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const out: string[] = [];
  for (const piece of (dirOf(from) + target).split("/")) {
    if (piece === "..") out.pop();
    else if (piece && piece !== ".") out.push(piece);
  }
  return out.join("/");
}

export class Package {
  files: Record<string, Uint8Array>;

  constructor(data: Uint8Array) {
    this.files = unzipSync(data);
  }

  has(part: string): boolean {
    return part in this.files;
  }

  text(part: string): string {
    const file = this.files[part];
    if (!file) throw new Error(`This file is not a complete PowerPoint file: ${part} is missing.`);
    return strFromU8(file);
  }

  set(part: string, content: string | Uint8Array): void {
    this.files[part] = typeof content === "string" ? strToU8(content) : content;
  }

  rels(part: string): Rel[] {
    const path = relsPath(part);
    if (!this.has(path)) return [];
    return [...this.text(path).matchAll(/<Relationship\b[^>]*>/g)].map(([tag]) => ({
      id: attr(tag, "Id") ?? "",
      type: (attr(tag, "Type") ?? "").split("/").pop() ?? "",
      target: attr(tag, "Target") ?? "",
      external: attr(tag, "TargetMode") === "External",
    }));
  }

  writeRels(part: string, rels: (Rel & { fullType: string })[]): void {
    const body = rels
      .map(
        (r) =>
          `<Relationship Id="${r.id}" Type="${r.fullType}" Target="${esc(r.target)}"${r.external ? ' TargetMode="External"' : ""}/>`,
      )
      .join("");
    this.set(relsPath(part), `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`);
  }

  addRel(part: string, fullType: string, target: string, external = false): string {
    const path = relsPath(part);
    const xml = this.has(path)
      ? this.text(path)
      : `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
    let n = 1;
    while (xml.includes(`Id="rId${n}"`)) n++;
    const rel = `<Relationship Id="rId${n}" Type="${fullType}" Target="${esc(target)}"${external ? ' TargetMode="External"' : ""}/>`;
    this.set(path, xml.replace(/<Relationships\b([^>]*?)\/>/, "<Relationships$1></Relationships>").replace("</Relationships>", () => `${rel}</Relationships>`));
    return `rId${n}`;
  }

  removeRels(part: string, match: (rel: Rel) => boolean): void {
    const ids = new Set(this.rels(part).filter(match).map((r) => r.id));
    if (!ids.size) return;
    const path = relsPath(part);
    this.set(path, this.text(path).replace(/<Relationship\b[^>]*?(\/>|>\s*<\/Relationship>)/g, (tag) => (ids.has(attr(tag, "Id") ?? "") ? "" : tag)));
  }

  override(part: string, contentType: string): void {
    let xml = this.text("[Content_Types].xml").replace(new RegExp(`<Override[^>]*PartName="/${part.replace(/[.[\]]/g, "\\$&")}"[^>]*/>`, "g"), "");
    xml = xml.replace("</Types>", `<Override PartName="/${part}" ContentType="${contentType}"/></Types>`);
    this.set("[Content_Types].xml", xml);
  }

  defaultType(extension: string, contentType: string): void {
    const xml = this.text("[Content_Types].xml");
    if (new RegExp(`Extension="${extension}"`, "i").test(xml)) return;
    this.set("[Content_Types].xml", xml.replace("</Types>", `<Default Extension="${extension}" ContentType="${contentType}"/></Types>`));
  }

  prune(): void {
    const keep = new Set(["[Content_Types].xml"]);
    const queue = [""];
    while (queue.length) {
      const part = queue.pop() as string;
      const rels = relsPath(part);
      if (!this.has(rels)) continue;
      keep.add(rels);
      for (const rel of this.rels(part)) {
        if (rel.external) continue;
        const target = resolve(part, rel.target);
        if (this.has(target) && !keep.has(target)) {
          keep.add(target);
          queue.push(target);
        }
      }
    }
    for (const name of Object.keys(this.files)) if (!keep.has(name)) delete this.files[name];
    const types = this.text("[Content_Types].xml").replace(/<Override\b[^>]*\/>/g, (tag) => (keep.has((attr(tag, "PartName") ?? "").slice(1)) ? tag : ""));
    this.set("[Content_Types].xml", types);
  }

  zip(): Uint8Array {
    return zipSync(this.files, { level: 6 });
  }
}
