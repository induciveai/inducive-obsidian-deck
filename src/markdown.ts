import { lexer, type Token, type Tokens } from "marked";
import type { Block, Para, Run, Slide } from "./model.ts";

const ENTITIES: Record<string, string> = { "&amp;": "&", "&lt;": "<", "&gt;": ">", "&quot;": '"', "&#39;": "'", "&nbsp;": " " };
const decode = (text: string) => text.replace(/&(amp|lt|gt|quot|#39|nbsp);/g, (m) => ENTITIES[m]);

function frontmatter(source: string): { meta: Record<string, string>; body: string } {
  const match = /^---\r?\n([\s\S]*?)\r?\n---[ \t]*(\r?\n|$)/.exec(source);
  if (!match) return { meta: {}, body: source };
  const meta: Record<string, string> = {};
  for (const line of match[1].split(/\r?\n/)) {
    const pair = /^([A-Za-z][\w-]*):\s*(.+)$/.exec(line);
    if (pair) meta[pair[1].toLowerCase()] = pair[2].trim().replace(/^["']|["']$/g, "");
  }
  return { meta, body: source.slice(match[0].length) };
}

function outsideCode(source: string, change: (text: string) => string): string {
  return source
    .split(/(^(?:```|~~~)[\s\S]*?^(?:```|~~~)[^\n]*$|`[^`\n]*`)/m)
    .map((part, index) => (index % 2 ? part : change(part)))
    .join("");
}

export function normalise(source: string): string {
  return outsideCode(source, (text) =>
    text
      .replace(/%%[\s\S]*?%%/g, "")
      .replace(/<!--[\s\S]*?-->/g, "")
      .replace(/!\[\[([^\]|]+)(?:\|[^\]]*)?\]\]/g, (_, target: string) => `![${target.split("/").pop()}](<${target}>)`)
      .replace(/\[\[([^\]|]+)\|([^\]]+)\]\]/g, "$2")
      .replace(/\[\[([^\]]+)\]\]/g, "$1")
      .replace(/==([^=\n]+)==/g, "$1")
      .replace(/^((?:\s*>)+)\s*\[![\w-]+\][+-]?[ \t]*/gm, "$1 "),
  );
}

type Style = Omit<Run, "text">;
type Inline = { type: string; tokens?: Token[]; text?: string; href?: string };

function inline(tokens: Token[] | undefined, style: Style, runs: Run[], images: Block[]): void {
  for (const token of tokens ?? []) {
    const t = token as Inline;
    if (t.type === "strong") inline(t.tokens, { ...style, b: true }, runs, images);
    else if (t.type === "em") inline(t.tokens, { ...style, i: true }, runs, images);
    else if (t.type === "del") inline(t.tokens, { ...style, strike: true }, runs, images);
    else if (t.type === "link") inline(t.tokens, /^(https?|mailto):/i.test(t.href ?? "") ? { ...style, href: t.href } : style, runs, images);
    else if (t.type === "image") images.push({ kind: "image", src: t.href ?? "", alt: t.text ?? "" });
    else if (t.type === "codespan") runs.push({ ...style, code: true, text: decode(t.text ?? "") });
    else if (t.type === "br") runs.push({ ...style, text: "\n" });
    else if (t.type === "html") continue;
    else if (t.tokens?.length) inline(t.tokens, style, runs, images);
    else runs.push({ ...style, text: decode(t.text ?? "").replace(/\n/g, " ") });
  }
}

const hasText = (runs: Run[]) => runs.some((run) => run.text.trim() !== "");
const plain = (runs: Run[]) => runs.map((run) => run.text).join("");

function textOf(tokens: Token[] | undefined): { runs: Run[]; images: Block[] } {
  const runs: Run[] = [];
  const images: Block[] = [];
  inline(tokens, {}, runs, images);
  return { runs, images };
}

function addText(blocks: Block[], para: Para): void {
  if (!hasText(para.runs)) return;
  const last = blocks[blocks.length - 1];
  if (last?.kind === "text") last.paras.push(para);
  else blocks.push({ kind: "text", paras: [para] });
}

function list(token: Tokens.List, level: number, blocks: Block[]): void {
  for (const item of token.items) {
    let first = true;
    for (const child of item.tokens as Tokens.Generic[]) {
      if (child.type === "list") list(child as unknown as Tokens.List, level + 1, blocks);
      else if (child.type === "text" || child.type === "paragraph") {
        const { runs, images } = textOf(child.tokens ?? [child]);
        if (item.task && first) runs.unshift({ text: item.checked ? "\u2611 " : "\u2610 " });
        addText(blocks, { runs, level, list: first ? (token.ordered ? "number" : "bullet") : "none" });
        blocks.push(...images);
        first = false;
      } else walk([child], blocks);
    }
  }
}

function walk(tokens: Token[], blocks: Block[]): void {
  for (const token of tokens) {
    const t = token as Tokens.Generic;
    if (t.type === "paragraph" || t.type === "text") {
      const { runs, images } = textOf(t.tokens ?? [token]);
      addText(blocks, { runs, level: 0, list: "none" });
      blocks.push(...images);
    } else if (t.type === "list") list(t as unknown as Tokens.List, 0, blocks);
    else if (t.type === "blockquote") walk(t.tokens ?? [], blocks);
    else if (t.type === "heading") {
      const { runs } = textOf(t.tokens);
      addText(blocks, { runs: runs.map((run) => ({ ...run, b: true })), level: 0, list: "none" });
    } else if (t.type === "code") {
      for (const line of (t.text as string).split("\n"))
        addText(blocks, { runs: [{ text: line || " ", code: true }], level: 0, list: "none" });
    } else if (t.type === "table") {
      const cell = (c: Tokens.TableCell) => textOf(c.tokens).runs;
      const table = t as unknown as Tokens.Table;
      blocks.push({ kind: "table", rows: [table.header.map(cell), ...table.rows.map((row) => row.map(cell))] });
    }
  }
}

export function parseNote(source: string, noteName: string): Slide[] {
  const { meta, body } = frontmatter(source);
  const tokens = lexer(normalise(body));
  const headings = tokens.filter((t): t is Tokens.Heading => t.type === "heading");
  const slideLevel = headings.some((h) => h.depth === 2) ? 2 : 1;
  const title: Slide = {
    kind: "title",
    title: [{ text: meta.title || noteName }],
    subtitle: [meta.subtitle, meta.author, meta.date].filter(Boolean).join(" \u00b7 "),
    blocks: [],
    notes: [],
  };
  const slides: Slide[] = [title];
  let current: Slide = title;
  let pending: Token[] = [];
  let inNotes = false;
  const breaks = new Set<Slide>();

  const flush = () => {
    walk(pending, current.blocks);
    pending = [];
  };
  const open = (slide: Slide) => {
    flush();
    inNotes = false;
    current = slide;
    slides.push(slide);
  };

  for (const token of tokens) {
    if (token.type === "heading" && token.depth <= slideLevel) {
      const { runs } = textOf(token.tokens);
      if (slides.length === 1 && !pending.length && token.depth === 1 && plain(runs).trim() === plain(title.title).trim()) continue;
      open({ kind: token.depth < slideLevel ? "section" : "content", title: runs, blocks: [], notes: [] });
      continue;
    }
    if (token.type === "hr") {
      flush();
      inNotes = false;
      if (current.kind === "content" && !current.blocks.length && !current.notes.some(Boolean)) continue;
      open({ kind: "content", title: current.kind === "content" ? current.title : [], blocks: [], notes: [] });
      breaks.add(current);
      continue;
    }
    if (inNotes) {
      current.notes.push(token.raw.trim());
      continue;
    }
    const marker = token.type === "paragraph" ? /(^|\n)notes?:[ \t]*/i.exec(token.raw) : null;
    if (marker) {
      const before = token.raw.slice(0, marker.index);
      if (before.trim()) pending.push(...lexer(before));
      flush();
      current.notes.push(token.raw.slice(marker.index + marker[0].length).trim());
      inNotes = true;
      continue;
    }
    pending.push(token);
  }
  flush();

  for (const slide of slides) slide.notes = slide.notes.filter(Boolean);
  if (slides[0].blocks.length) {
    const intro: Slide = { kind: "content", title: [], blocks: slides[0].blocks, notes: slides[0].notes };
    title.blocks = [];
    title.notes = [];
    slides.splice(1, 0, intro);
  }
  return slides.filter((s) => s.kind !== "content" || s.blocks.length || s.notes.length || (s.title.length && !breaks.has(s)));
}
