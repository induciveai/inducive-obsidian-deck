import { readFileSync, writeFileSync } from "node:fs";
import { unzipSync, zipSync, strToU8, strFromU8 } from "fflate";
import { builtinTemplate } from "../src/builtin.ts";
import { buildDeck } from "../src/build.ts";
import { parseNote } from "../src/markdown.ts";

const here = new URL(".", import.meta.url);
const solid = (hex) => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const at = (x, y, cx, cy) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
const mark = (id, box, fill, color, text = "") =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Mark ${id}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>${at(...box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${solid(fill)}</p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1500" b="1">${solid(color)}</a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;

function template({ accent, second, font, names, master, move = {} }) {
  const files = unzipSync(builtinTemplate());
  for (const [name, data] of Object.entries(files)) {
    let xml = strFromU8(data);
    if (name === "ppt/theme/theme1.xml") xml = xml.replace("2F5D8A", accent).replace("C2571A", second).replaceAll('typeface="Calibri"', `typeface="${font}"`);
    if (name === "ppt/slideMasters/slideMaster1.xml") xml = master(xml.replace("<p:grpSpPr/>", "<p:grpSpPr/>" + master.marks));
    if (name.startsWith("ppt/slideLayouts/slideLayout")) {
      xml = xml.replace("Title Slide", names[0]).replace("Section Header", names[1]).replace("Title and Content", names[2]);
      xml = move[name.match(/\d+/)[0]]?.(xml) ?? xml;
    }
    files[name] = strToU8(xml);
  }
  return zipSync(files);
}

const northwind = (xml) => xml;
northwind.marks = mark(90, [0, 0, 228600, 6858000], "0F5C4D", "FFFFFF") + mark(91, [9906000, 6217920, 1981200, 411480], "0F5C4D", "FFFFFF", "NORTHWIND LAB");

const band = (xml) =>
  xml
    .replace(at(838200, 365760, 10515600, 1188720), at(838200, 182880, 8229600, 1005840))
    .replace(at(838200, 1828800, 10515600, 4480560), at(838200, 1737360, 10515600, 4389120))
    .replace('<a:bodyPr anchor="b">', '<a:bodyPr anchor="ctr">')
    .replace('<a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="+mj-lt"/>', '<a:schemeClr val="lt1"/></a:solidFill><a:latin typeface="+mj-lt"/>');
band.marks = mark(90, [0, 0, 12192000, 1371600], "1B2A4A", "FFFFFF") + mark(91, [0, 1371600, 12192000, 91440], "D9822B", "FFFFFF") + mark(92, [9845040, 457200, 1981200, 457200], "D9822B", "FFFFFF", "HARBOR &amp; PINE");

const dark = (xml) =>
  xml
    .replace("<p:cSld ", "<p:cSld ")
    .replace(/(<p:cSld[^>]*>)/, `$1<p:bg><p:bgPr>${solid("1B2A4A")}<a:effectLst/></p:bgPr></p:bg>`)
    .replace('<p:sldLayout ', '<p:sldLayout showMasterSp="0" ')
    .replaceAll('<a:defRPr sz="4800"/>', `<a:defRPr sz="4800">${solid("FFFFFF")}</a:defRPr>`)
    .replaceAll('<a:defRPr sz="4000"/>', `<a:defRPr sz="4000">${solid("FFFFFF")}</a:defRPr>`)
    .replaceAll('<a:defRPr sz="2000"/>', `<a:defRPr sz="2000">${solid("F2C48D")}</a:defRPr>`)
    .replace("</p:spTree>", mark(95, [838200, 685800, 1981200, 457200], "D9822B", "FFFFFF", "HARBOR &amp; PINE") + "</p:spTree>");

const templates = {
  northwind: template({ accent: "0F5C4D", second: "E0A100", font: "Calibri", names: ["NW Cover", "NW Divider", "NW Body"], master: northwind }),
  harbor: template({ accent: "1B2A4A", second: "D9822B", font: "Times New Roman", names: ["Opening", "Chapter", "Story"], master: band, move: { 1: dark, 2: dark } }),
};

const note = readFileSync(new URL("note.md", here), "utf8");
for (const [name, data] of Object.entries(templates)) {
  writeFileSync(new URL(`template-${name}.pptx`, here), data);
  const deck = await buildDeck(data, parseNote(note, "Quarterly review"), () => undefined);
  writeFileSync(new URL(`quarterly-review-${name}.pptx`, here), deck.data);
  console.log(name, deck.slides, "slides", deck.warnings);
}
