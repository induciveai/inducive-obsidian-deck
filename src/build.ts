import { imageInfo } from "./image.ts";
import { bodyHolders, pickLayout, readLayouts, titleHolder, type Box, type Choice, type Holder, type Layout } from "./layouts.ts";
import type { Block, Para, Run, Slide } from "./model.ts";
import { notesMasterXml, notesSlideXml } from "./notes.ts";
import { Package, relsPath, resolve } from "./package.ts";
import { attr, CT, esc, HEAD, NS, REL } from "./xml.ts";

export type Images = (src: string) => Promise<Uint8Array | undefined> | Uint8Array | undefined;
export type Result = { data: Uint8Array; slides: number; total: number; warnings: string[] };

const EMU_PER_POINT = 12700;

type Shape = { id: number };
type Page = { kind: Slide["kind"]; title: Run[]; subtitle?: string; block?: Block; notes: string[] };

function openTemplate(data: Uint8Array): { pkg: Package; presentation: string } {
  let pkg: Package;
  try {
    pkg = new Package(data);
  } catch {
    throw new Error("The template is not a .pptx or .potx file.");
  }
  const main = pkg.rels("").find((r) => r.type === "officeDocument");
  const presentation = main ? resolve("", main.target) : "";
  if (!presentation.startsWith("ppt/") || !pkg.has(presentation)) throw new Error("The template is not a PowerPoint file.");
  return { pkg, presentation };
}

export function listLayouts(template: Uint8Array): string[] {
  const { pkg, presentation } = openTemplate(template);
  return readLayouts(pkg, presentation).map((l) => l.name);
}

function clearSlides(pkg: Package, presentation: string): void {
  const xml = pkg
    .text(presentation)
    .replace(/<p:sldIdLst\b[^>]*\/>|<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/g, "")
    .replace(/<p:custShowLst>[\s\S]*?<\/p:custShowLst>/g, "")
    .replace(/<p:ext\b[^>]*>\s*<p14:sectionLst\b[\s\S]*?<\/p14:sectionLst>\s*<\/p:ext>/g, "")
    .replace(/<p:extLst>\s*<\/p:extLst>/g, "");
  pkg.set(presentation, xml);
  pkg.removeRels(presentation, (r) => r.type === "slide");
  for (const part of Object.keys(pkg.files)) {
    if (part.endsWith(".xml") && !part.startsWith("ppt/slides/") && pkg.has(relsPath(part)))
      pkg.removeRels(part, (r) => r.type === "slide" || r.type === "notesSlide");
  }
  for (const part of Object.keys(pkg.files)) if (/^ppt\/(slides|notesSlides)\//.test(part)) delete pkg.files[part];
}

const length = (runs: Run[]) => runs.reduce((n, r) => n + r.text.length, 0);

function capacity(box: Box, size: number): { lines: number; chars: number } {
  return {
    lines: Math.max(3, Math.floor(box.cy / (size * 1.45 * EMU_PER_POINT))),
    chars: Math.max(12, Math.floor(box.cx / (size * 0.52 * EMU_PER_POINT))),
  };
}

const height = (para: Para, chars: number) => Math.max(1, Math.ceil((length(para.runs) + para.level * 4) / chars));

function chunk<T>(items: T[], cost: (item: T) => number, limit: number): T[][] {
  const groups: T[][] = [[]];
  let used = 0;
  for (const item of items) {
    const next = cost(item);
    if (used + next > limit && groups[groups.length - 1].length) {
      groups.push([]);
      used = 0;
    }
    groups[groups.length - 1].push(item);
    used += next;
  }
  return groups;
}

function paginate(slides: Slide[], body: Holder | undefined): Page[] {
  const box = body?.box ?? { x: 0, y: 0, cx: 8e6, cy: 4e6 };
  const room = capacity(box, Math.min(body?.size ?? 20, 24));
  const pages: Page[] = [];
  for (const slide of slides) {
    const base = { kind: slide.kind, title: slide.title, subtitle: slide.subtitle };
    const blocks: (Block | undefined)[] = [];
    for (const block of slide.blocks) {
      if (block.kind === "text")
        for (const paras of chunk(block.paras, (p) => height(p, room.chars), room.lines)) blocks.push({ kind: "text", paras });
      else if (block.kind === "table") {
        const [header, ...rows] = block.rows;
        for (const group of chunk(rows, () => 1, Math.max(3, room.lines - 2))) blocks.push({ kind: "table", rows: [header, ...group] });
      } else blocks.push(block);
    }
    if (!blocks.length) blocks.push(undefined);
    blocks.forEach((block, i) => pages.push({ ...base, kind: block && base.kind !== "content" ? "content" : base.kind, block, notes: i === 0 ? slide.notes : [] }));
  }
  return pages;
}

function runXml(run: Run, link: (href: string) => string): string {
  const flags = `${run.b ? ' b="1"' : ""}${run.i ? ' i="1"' : ""}${run.strike ? ' strike="sngStrike"' : ""}`;
  const font = run.code ? '<a:latin typeface="Consolas"/><a:cs typeface="Consolas"/>' : "";
  const hlink = run.href ? `<a:hlinkClick r:id="${link(run.href)}"/>` : "";
  return run.text
    .split("\n")
    .map((text) => `<a:r><a:rPr dirty="0"${flags}>${font}${hlink}</a:rPr><a:t>${esc(text)}</a:t></a:r>`)
    .join("<a:br/>");
}

function paraXml(para: Para, link: (href: string) => string, bulletless = false): string {
  const level = Math.min(para.level, 4);
  let props: string;
  if (para.list === "none") props = `<a:pPr marL="${level * 342900}" indent="0"${level ? ` lvl="${level}"` : ""}><a:buNone/></a:pPr>`;
  else if (para.list === "number")
    props = `<a:pPr marL="${342900 * (level + 1)}" indent="-342900"${level ? ` lvl="${level}"` : ""}><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>`;
  else if (bulletless)
    props = `<a:pPr marL="${285750 * (level + 1)}" indent="-285750"${level ? ` lvl="${level}"` : ""}><a:buFont typeface="Arial"/><a:buChar char="\u2022"/></a:pPr>`;
  else props = level ? `<a:pPr lvl="${level}"/>` : "";
  return `<a:p>${props}${para.runs.map((r) => runXml(r, link)).join("")}</a:p>`;
}

function placeholder(shape: Shape, holder: Holder, paragraphs: string, autofit = ""): string {
  const type = holder.type === "obj" ? "" : ` type="${holder.type}"`;
  const idx = holder.idx === undefined ? "" : ` idx="${holder.idx}"`;
  const id = shape.id++;
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Placeholder ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${type}${idx}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr>${autofit}</a:bodyPr><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
}

function tableXml(shape: Shape, rows: Run[][][], box: Box, size: number, link: (href: string) => string): string {
  const columns = Math.max(...rows.map((r) => r.length));
  const weights = Array.from({ length: columns }, (_, c) => Math.min(40, Math.max(6, ...rows.map((r) => length(r[c] ?? [])))));
  const total = weights.reduce((a, b) => a + b, 0);
  const widths = weights.map((w) => Math.floor((box.cx * w) / total));
  const rowHeight = Math.min(Math.floor(box.cy / rows.length), Math.round(size * 2 * EMU_PER_POINT));
  const font = Math.round(Math.min(size, 20) * 100);
  const cell = (runs: Run[]) =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs.map((r) => runXml(r, link).replace(/<a:rPr dirty="0"/g, `<a:rPr sz="${font}" dirty="0"`)).join("")}<a:endParaRPr sz="${font}"/></a:p></a:txBody><a:tcPr/></a:tc>`;
  const body = rows
    .map((row) => `<a:tr h="${rowHeight}">${Array.from({ length: columns }, (_, c) => cell(row[c] ?? [])).join("")}</a:tr>`)
    .join("");
  const id = shape.id++;
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${rowHeight * rows.length}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid>${widths.map((w) => `<a:gridCol w="${w}"/>`).join("")}</a:tblGrid>${body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}

function pictureXml(shape: Shape, rel: string, alt: string, box: Box, width: number, height: number): string {
  const scale = Math.min(box.cx / width, box.cy / height);
  const cx = Math.round(width * scale);
  const cy = Math.round(height * scale);
  const id = shape.id++;
  return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}" descr="${esc(alt)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rel}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${box.x + Math.round((box.cx - cx) / 2)}" y="${box.y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}

function fallbackBox(pkg: Package, presentation: string, layout: Layout): Box {
  const size = /<p:sldSz\b[^>]*>/.exec(pkg.text(presentation))?.[0] ?? "";
  const cx = Number(attr(size, "cx") ?? 12192000);
  const cy = Number(attr(size, "cy") ?? 6858000);
  const title = titleHolder(layout)?.box;
  const top = title ? Math.min(title.y + title.cy + Math.round(cy * 0.03), Math.round(cy * 0.45)) : Math.round(cy * 0.2);
  const left = title?.x ?? Math.round(cx * 0.07);
  return { x: left, y: top, cx: Math.min(title?.cx ?? cx, cx - 2 * left), cy: Math.round(cy * 0.88) - top };
}

function ensureNotesMaster(pkg: Package, presentation: string): string {
  const existing = pkg.rels(presentation).find((r) => r.type === "notesMaster");
  if (existing) return resolve(presentation, existing.target);
  const master = "ppt/notesMasters/notesMaster1.xml";
  const slideMaster = pkg.rels(presentation).find((r) => r.type === "slideMaster");
  const theme = slideMaster && pkg.rels(resolve(presentation, slideMaster.target)).find((r) => r.type === "theme");
  if (!slideMaster || !theme) throw new Error("This template has no theme.");
  const themeSource = resolve(resolve(presentation, slideMaster.target), theme.target);
  let n = 1;
  while (pkg.has(`ppt/theme/theme${n}.xml`)) n++;
  pkg.set(`ppt/theme/theme${n}.xml`, pkg.text(themeSource).replace(/<a:blip\b[^>]*r:embed[\s\S]*?<\/a:blip>|<a:blip\b[^>]*r:embed[^>]*\/>/g, "<a:blip/>"));
  pkg.override(`ppt/theme/theme${n}.xml`, `${CT}theme+xml`);
  pkg.set(master, notesMasterXml);
  pkg.override(master, `${CT}presentationml.notesMaster+xml`);
  pkg.addRel(master, `${REL}theme`, `../theme/theme${n}.xml`);
  const id = pkg.addRel(presentation, `${REL}notesMaster`, "notesMasters/notesMaster1.xml");
  pkg.set(
    presentation,
    pkg.text(presentation).replace(/<\/p:sldMasterIdLst>/, `</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="${id}"/></p:notesMasterIdLst>`),
  );
  return master;
}

export async function buildDeck(
  template: Uint8Array,
  slides: Slide[],
  images: Images,
  choice: Choice = {},
  limit = Infinity,
): Promise<Result> {
  const { pkg, presentation } = openTemplate(template);
  const layouts = readLayouts(pkg, presentation);
  const picked = {
    title: pickLayout(layouts, "title", choice),
    section: pickLayout(layouts, "section", choice),
    content: pickLayout(layouts, "content", choice),
  };
  clearSlides(pkg, presentation);
  pkg.set("[Content_Types].xml", pkg.text("[Content_Types].xml").replace(/presentationml\.(template|slideshow)\.main\+xml|ms-powerpoint\.(template|presentation)\.macroEnabled\.main\+xml/g, (m) => (m.startsWith("presentationml") ? "presentationml.presentation.main+xml" : m)));
  if (Object.keys(pkg.files).some((f) => f.endsWith("vbaProject.bin"))) throw new Error("Templates with macros are not supported. Save the template as .potx or .pptx.");

  const warnings: string[] = [];
  const all = paginate(slides, bodyHolders(picked.content)[0]);
  const pages = all.slice(0, limit);
  const ids: string[] = [];
  let media = 0;

  for (const [index, page] of pages.entries()) {
    const n = index + 1;
    const part = `ppt/slides/slide${n}.xml`;
    const layout = picked[page.kind];
    pkg.addRel(part, `${REL}slideLayout`, `/${layout.part}`.replace("/ppt/", "../"));
    const links = new Map<string, string>();
    const link = (href: string) => {
      if (!links.has(href)) links.set(href, pkg.addRel(part, `${REL}hyperlink`, href, true));
      return links.get(href) as string;
    };
    const shape: Shape = { id: 2 };
    const shapes: string[] = [];
    const title = titleHolder(layout);
    if (title && page.title.length) {
      const limit = title.box ? capacity(title.box, title.size ?? 32) : undefined;
      const tight = limit && length(page.title) > limit.chars * Math.max(1, limit.lines - 2);
      shapes.push(placeholder(shape, title, `<a:p>${page.title.map((r) => runXml(r, link)).join("")}</a:p>`, tight ? '<a:normAutofit fontScale="80000"/>' : ""));
    }
    const body = bodyHolders(layout)[0];
    if (page.kind === "title") {
      if (page.subtitle && body) shapes.push(placeholder(shape, body, paraXml({ runs: [{ text: page.subtitle }], level: 0, list: "none" }, link)));
    } else if (page.block) {
      const block = page.block;
      const box = body?.box ?? fallbackBox(pkg, presentation, layout);
      if (block.kind === "text") {
        const room = capacity(box, body?.size ?? 24);
        const used = block.paras.reduce((sum, p) => sum + height(p, room.chars), 0);
        const scale = used > room.lines ? Math.max(60, Math.floor((room.lines / used) * 100)) : 100;
        const holder = body ?? { type: "obj", idx: "1" };
        shapes.push(placeholder(shape, holder, block.paras.map((p) => paraXml(p, link, holder.bulletless)).join(""), scale < 100 ? `<a:normAutofit fontScale="${scale * 1000}" lnSpcReduction="10000"/>` : ""));
      } else if (block.kind === "table") {
        shapes.push(tableXml(shape, block.rows, box, body?.size ?? 18, link));
      } else {
        const data = await images(block.src);
        const info = data && imageInfo(data);
        if (data && info) {
          const name = `deck-image${++media}.${info.ext}`;
          pkg.set(`ppt/media/${name}`, data);
          pkg.defaultType(info.ext, `image/${info.ext}`);
          const rel = pkg.addRel(part, `${REL}image`, `../media/${name}`);
          shapes.push(pictureXml(shape, rel, block.alt, box, info.width, info.height));
        } else {
          warnings.push(`Image left out (not found, or not PNG, JPEG or GIF): ${block.src}`);
          shapes.push(placeholder(shape, body ?? { type: "obj", idx: "1" }, paraXml({ runs: [{ text: `[${block.alt || block.src}]` }], level: 0, list: "none" }, link)));
        }
      }
    }
    pkg.set(part, `${HEAD}<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
    pkg.override(part, `${CT}presentationml.slide+xml`);
    if (page.notes.length) {
      const master = ensureNotesMaster(pkg, presentation);
      const notes = `ppt/notesSlides/notesSlide${n}.xml`;
      pkg.set(notes, notesSlideXml(page.notes.join("\n\n")));
      pkg.override(notes, `${CT}presentationml.notesSlide+xml`);
      pkg.addRel(notes, `${REL}notesMaster`, `/${master}`.replace("/ppt/", "../"));
      pkg.addRel(notes, `${REL}slide`, `../slides/slide${n}.xml`);
      pkg.addRel(part, `${REL}notesSlide`, `../notesSlides/notesSlide${n}.xml`);
    }
    ids.push(pkg.addRel(presentation, `${REL}slide`, `slides/slide${n}.xml`));
  }

  const list = `<p:sldIdLst>${ids.map((id, i) => `<p:sldId id="${256 + i}" r:id="${id}"/>`).join("")}</p:sldIdLst>`;
  const xml = pkg.text(presentation).replace(/<p:sldSz\b/, `${list}<p:sldSz`);
  if (!xml.includes(list)) throw new Error("This template's presentation file has no slide size.");
  pkg.set(presentation, xml);
  pkg.prune();
  return { data: pkg.zip(), slides: pages.length, total: all.length, warnings };
}
