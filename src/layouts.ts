import { Package, resolve } from "./package.ts";
import { attr } from "./xml.ts";

export type Box = { x: number; y: number; cx: number; cy: number };
export type Holder = { type: string; idx?: string; box?: Box; size?: number; bulletless?: boolean };
export type Layout = { part: string; name: string; type?: string; holders: Holder[] };
export type Role = "title" | "section" | "content";
export type Choice = Partial<Record<Role, string>>;

const SHAPE = /<p:(sp|pic|graphicFrame)>[\s\S]*?<\/p:\1>/g;

function boxOf(xml: string): Box | undefined {
  const off = /<a:off\b[^>]*>/.exec(xml)?.[0];
  const ext = /<a:ext\s[^>]*cx=[^>]*>/.exec(xml)?.[0];
  if (!off || !ext) return undefined;
  return { x: Number(attr(off, "x")), y: Number(attr(off, "y")), cx: Number(attr(ext, "cx")), cy: Number(attr(ext, "cy")) };
}

const bulletsOf = (xml: string): boolean | undefined => {
  const level = /<a:lvl1pPr\b[^>]*?(\/>|>[\s\S]*?<\/a:lvl1pPr>)/.exec(xml)?.[0] ?? "";
  if (level.includes("<a:buNone")) return true;
  return /<a:bu(Char|AutoNum|Blip)\b/.test(level) ? false : undefined;
};

function holders(xml: string): Holder[] {
  const found: Holder[] = [];
  for (const [shape] of xml.matchAll(SHAPE)) {
    const ph = /<p:ph\b[^>]*>/.exec(shape)?.[0];
    if (!ph) continue;
    const size = /<a:lvl1pPr\b[\s\S]*?<a:defRPr\b[^>]*?\ssz="(\d+)"/.exec(shape)?.[1];
    found.push({ type: attr(ph, "type") ?? "obj", idx: attr(ph, "idx"), box: boxOf(shape), size: size ? Number(size) / 100 : undefined, bulletless: bulletsOf(shape) });
  }
  return found;
}

const family = (type: string) => (type === "ctrTitle" || type === "title" ? "title" : ["obj", "body", "subTitle", "tbl", "chart"].includes(type) ? "body" : type);

export function readLayouts(pkg: Package, presentation: string): Layout[] {
  const layouts: Layout[] = [];
  const masters = [...pkg.text(presentation).matchAll(/<p:sldMasterId\b[^>]*>/g)].map(([tag]) => attr(tag, "r:id"));
  const rels = pkg.rels(presentation);
  for (const id of masters) {
    const rel = rels.find((r) => r.id === id);
    if (!rel) continue;
    const master = resolve(presentation, rel.target);
    const masterXml = pkg.text(master);
    const inherited = holders(masterXml);
    const style = (tag: string) => {
      const block = new RegExp(`<p:${tag}>[\\s\\S]*?</p:${tag}>`).exec(masterXml)?.[0] ?? "";
      const size = /<a:lvl1pPr\b[\s\S]*?<a:defRPr\b[^>]*?\ssz="(\d+)"/.exec(block)?.[1];
      return size ? Number(size) / 100 : undefined;
    };
    const sizes: Record<string, number | undefined> = { title: style("titleStyle"), body: style("bodyStyle") };
    const bodyStyle = /<p:bodyStyle>[\s\S]*?<\/p:bodyStyle>/.exec(masterXml)?.[0] ?? "";
    const masterRels = pkg.rels(master);
    for (const [tag] of masterXml.matchAll(/<p:sldLayoutId\b[^>]*>/g)) {
      const layoutRel = masterRels.find((r) => r.id === attr(tag, "r:id"));
      if (!layoutRel) continue;
      const part = resolve(master, layoutRel.target);
      const xml = pkg.text(part);
      const cSld = /<p:cSld\b[^>]*>/.exec(xml)?.[0] ?? "";
      const root = /<p:sldLayout\b[^>]*>/.exec(xml)?.[0] ?? "";
      layouts.push({
        part,
        name: (attr(cSld, "name") ?? part.split("/").pop() ?? part).replace(/\s+/g, " ").trim(),
        type: attr(root, "type"),
        holders: holders(xml).map((h) => {
          const parent = inherited.find((m) => family(m.type) === family(h.type));
          return {
            ...h,
            box: h.box ?? parent?.box, size: h.size ?? parent?.size ?? sizes[family(h.type)],
            bulletless: h.bulletless ?? parent?.bulletless ?? bulletsOf(bodyStyle),
          };
        }),
      });
    }
  }
  return layouts;
}

export const titleHolder = (layout: Layout) => layout.holders.find((h) => family(h.type) === "title");
const area = (h: Holder) => (h.box ? h.box.cx * h.box.cy : 0);
export const bodyHolders = (layout: Layout) => layout.holders.filter((h) => family(h.type) === "body").sort((a, b) => area(b) - area(a));

const NAMES: Record<Role, RegExp> = {
  title: /title slide|titelfolie|titelbild|cover|start|front|portada|couverture|diapositive de titre|titeldia|\u6a19\u984c|\u6807\u9898\u5e7b/i,
  section: /section|divider|chapter|abschnitt|kapitel|themenwechsel|zwischen|mellan|secci|intertitre|\u7ae0\u8282|\u8282\u6807\u9898/i,
  content: /title and content|titel und inhalt|content|inhalt|rubrik och|inneh|contenido|contenu|text|\u5185\u5bb9/i,
};
const AVOID = /thank|closing|end slide|kontakt|contact|feedback|photo|picture|image|bild|foto|note|pause|paus|vertical|vertikal|blank|leer/i;

function score(layout: Layout, role: Role, index: number): number {
  const title = titleHolder(layout);
  const bodies = bodyHolders(layout);
  let points = -index / 1000;
  if (!title) points -= 100;
  if (NAMES[role].test(layout.name)) points += 20;
  if (AVOID.test(layout.name)) points -= 8;
  if (role === "title") {
    if (layout.type === "title") points += 100;
    if (title?.type === "ctrTitle") points += 15;
    if (layout.holders.some((h) => h.type === "subTitle")) points += 10;
  } else if (role === "section") {
    if (layout.type === "secHead") points += 100;
    if (NAMES.title.test(layout.name) && !NAMES.section.test(layout.name)) points -= 20;
  } else {
    if (layout.type === "obj") points += 100;
    if (NAMES.title.test(layout.name) && !/content|inhalt|inneh/i.test(layout.name)) points -= 30;
    if (NAMES.section.test(layout.name)) points -= 30;
    if (!bodies.length) points -= 50;
    else {
      if (bodies[0].type === "obj") points += 12;
      points += Math.min(area(bodies[0]) / 1e13, 1) * 25;
      points -= (bodies.length - 1) * 4;
    }
    points -= layout.holders.filter((h) => h.type === "pic").length * 3;
  }
  return points;
}

export function pickLayout(layouts: Layout[], role: Role, choice: Choice): Layout {
  if (!layouts.length) throw new Error("This template has no slide layouts.");
  const chosen = layouts.find((l) => l.name === choice[role]);
  if (chosen) return chosen;
  return layouts.map((layout, index) => ({ layout, points: score(layout, role, index) })).sort((a, b) => b.points - a.points)[0].layout;
}
