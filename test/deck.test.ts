import assert from "node:assert/strict";
import { test } from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { buildDeck, listLayouts } from "../src/build.ts";
import { builtinTemplate } from "../src/builtin.ts";
import { linkPath } from "../src/image.ts";
import { checkLicence } from "../src/licence.ts";
import { parseNote } from "../src/markdown.ts";

const note = `---
title: Water
---
# Why
## Findings
- one
    - two
1. three

Note: say this

## Table
| a | b |
|---|---|
| 1 | [[page|shown]] |
`;

function renamed(): Uint8Array {
  const files = unzipSync(builtinTemplate());
  for (const [name, data] of Object.entries(files)) {
    if (!name.startsWith("ppt/slideLayouts/slideLayout")) continue;
    const xml = strFromU8(data).replace(' type="title" preserve', " preserve").replace(' type="secHead"', "").replace(' type="obj"', "");
    files[name] = strToU8(xml.replace("Title Slide", "Startsida").replace("Section Header", "Mellanrubrik").replace("Title and Content", "Rubrik och innehåll"));
  }
  const types = strFromU8(files["[Content_Types].xml"]).replace("presentation.main+xml", "template.main+xml");
  files["[Content_Types].xml"] = strToU8(types);
  return zipSync(files);
}

const read = (data: Uint8Array) => {
  const files = unzipSync(data);
  return (name: string) => (files[name] ? strFromU8(files[name]) : "");
};

test("note becomes slides with notes, lists and a table", async () => {
  const result = await buildDeck(builtinTemplate(), parseNote(note, "file"), () => undefined);
  const part = read(result.data);
  assert.equal(result.slides, 4);
  assert.match(part("ppt/slides/slide1.xml"), />Water</);
  assert.match(part("ppt/slides/slide3.xml"), /lvl="1"[\s\S]*arabicPeriod/);
  assert.match(part("ppt/notesSlides/notesSlide3.xml"), /say this/);
  assert.match(part("ppt/slides/slide4.xml"), /<a:tbl>[\s\S]*>shown</);
  assert.equal((part("ppt/presentation.xml").match(/<p:sldId /g) ?? []).length, 4);
});

test("renamed layouts in a .potx are used for their role", async () => {
  assert.deepEqual(listLayouts(renamed()), ["Startsida", "Mellanrubrik", "Rubrik och innehåll"]);
  const part = read((await buildDeck(renamed(), parseNote(note, "file"), () => undefined)).data);
  assert.match(part("ppt/slides/_rels/slide1.xml.rels"), /slideLayout1\.xml/);
  assert.match(part("ppt/slides/_rels/slide2.xml.rels"), /slideLayout2\.xml/);
  assert.match(part("ppt/slides/_rels/slide3.xml.rels"), /slideLayout3\.xml/);
  assert.match(part("[Content_Types].xml"), /presentation\.main\+xml/);
});

test("a deck used as a template loses its old slides", async () => {
  const first = await buildDeck(builtinTemplate(), parseNote(note, "file"), () => undefined);
  const second = await buildDeck(first.data, parseNote("## Only\ntext", "x"), () => undefined);
  const part = read(second.data);
  assert.equal(second.slides, 2);
  assert.equal(part("ppt/slides/slide3.xml"), "");
  assert.equal(part("ppt/notesSlides/notesSlide3.xml"), "");
  assert.doesNotMatch(part("[Content_Types].xml"), /slide3\.xml/);
});

test("long lists continue on a new slide and preview stops at the limit", async () => {
  const long = "## Long\n" + Array.from({ length: 40 }, (_, i) => `- item ${i}`).join("\n");
  const full = await buildDeck(builtinTemplate(), parseNote(long, "x"), () => undefined);
  assert.ok(full.slides > 2);
  const preview = await buildDeck(builtinTemplate(), parseNote(long, "x"), () => undefined, {}, 2);
  assert.deepEqual([preview.slides, preview.total], [2, full.slides]);
});

test("a missing image is reported and named on the slide", async () => {
  const result = await buildDeck(builtinTemplate(), parseNote("## P\n![[gone.png]]", "x"), () => undefined);
  assert.equal(result.warnings.length, 1);
  assert.match(read(result.data)("ppt/slides/slide2.xml"), /\[gone\.png\]/);
});

test("code keeps its wikilinks and comments are dropped", () => {
  const [, slide] = parseNote("## C\n`[[keep]]` %%hidden%%", "x");
  assert.equal(slide.blocks[0].kind === "text" && slide.blocks[0].paras[0].runs.map((r) => r.text).join("").trim(), "[[keep]]");
});

test("licence accepts a paid key and refuses test, refunded or unknown ones", async () => {
  const answer = (status: number, json: unknown) => async () => ({ status, json });
  assert.equal(await checkLicence("k", answer(200, { success: true, purchase: {} }), "p"), true);
  assert.equal(await checkLicence("k", answer(200, { success: true, purchase: { refunded: true } }), "p"), false);
  assert.equal(await checkLicence("k", answer(200, { success: true, purchase: { test: true } }), "p"), false);
  assert.equal(await checkLicence("k", answer(404, { success: false }), "p"), false);
  await assert.rejects(checkLicence("k", answer(503, undefined), "p"));
});

test("a file that is not PowerPoint is refused in plain words", async () => {
  await assert.rejects(buildDeck(strToU8("nope"), [], () => undefined), /not a \.pptx/);
});

test("a literal % in an image name does not abort the export", async () => {
  assert.equal(linkPath("my%20photo.png"), "my photo.png");
  const asked: string[] = [];
  const result = await buildDeck(builtinTemplate(), parseNote("## P\n![[100%.png]]\n![x](<50% off.png>)", "x"), (src) => {
    asked.push(linkPath(src));
    return undefined;
  });
  assert.deepEqual(asked, ["100%.png", "50% off.png"]);
  assert.equal(result.warnings.length, 2);
});

test("$ patterns in a link URL are written as typed", async () => {
  const url = "https://e.com/?a=$&b=$$&c=$'&d=$`";
  const result = await buildDeck(builtinTemplate(), parseNote(`## L\n[l](<${url}>)`, "x"), () => undefined);
  const rels = read(result.data)("ppt/slides/_rels/slide2.xml.rels");
  const target = /Target="([^"]*)" TargetMode="External"/.exec(rels)?.[1] ?? "";
  assert.equal(target.replace(/&apos;/g, "'").replace(/&amp;/g, "&"), url);
  assert.equal(rels.split("</Relationships>").length, 2);
});

test("a break next to a heading adds no empty slide", () => {
  const titles = (source: string) => parseNote(source, "x").map((s) => s.title.map((r) => r.text).join(""));
  assert.deepEqual(titles("## One\n\ntext a\n\n---\n\n## Two\n\ntext b\n"), ["x", "One", "Two"]);
  assert.deepEqual(titles("## One\n\n---\n\ntext\n\n---\n\n---\n\nmore\n\n---\n"), ["x", "One", "One", "One"]);
  assert.deepEqual(titles("## Part 2\n\n---\n\n- bullet\n"), ["x", "Part 2", "Part 2"]);
  assert.deepEqual(titles("## A\n\n---\n\n![a](a.png)\n"), ["x", "A", "A"]);
  assert.deepEqual(titles("# Part\n\n---\n\n## Two\n\ntext\n"), ["x", "Part", "Two"]);
  assert.deepEqual(titles("## Bare\n\n---\n\n## Two\n\nNote: kept\n\n---\n\ntail"), ["x", "Bare", "Two", "Two"]);
});

test("a blank line before the first heading adds no second title slide", () => {
  const body = "\n# Uno\n\ntext\n\n## Due\n\nx";
  for (const source of [`---\nmarp: true\n---\n${body}`, body]) {
    const slides = parseNote(source, "Uno");
    assert.deepEqual(slides.map((s) => s.kind), ["title", "content", "content"]);
    assert.deepEqual(slides.map((s) => s.title.map((r) => r.text).join("")), ["Uno", "", "Due"]);
  }
});
