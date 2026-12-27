import { strToU8, zipSync } from "fflate";
import { CT, HEAD, NS, REL } from "./xml.ts";

const colors = (pairs: [string, string][]) => pairs.map(([name, hex]) => `<a:${name}><a:srgbClr val="${hex}"/></a:${name}>`).join("");
const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const line = `<a:ln w="9525">${fill}</a:ln>`;
const effect = "<a:effectStyle><a:effectLst/></a:effectStyle>";
const font = (face: string) => `<a:latin typeface="${face}"/><a:ea typeface=""/><a:cs typeface=""/>`;

const theme = `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Plain"><a:themeElements><a:clrScheme name="Plain">${colors([
  ["dk1", "1F2328"], ["lt1", "FFFFFF"], ["dk2", "24292F"], ["lt2", "F6F8FA"], ["accent1", "2F5D8A"], ["accent2", "C2571A"],
  ["accent3", "3B7D4F"], ["accent4", "8A5FA8"], ["accent5", "B08900"], ["accent6", "5B6770"], ["hlink", "2F5D8A"], ["folHlink", "8A5FA8"],
])}</a:clrScheme><a:fontScheme name="Plain"><a:majorFont>${font("Calibri")}</a:majorFont><a:minorFont>${font("Calibri")}</a:minorFont></a:fontScheme><a:fmtScheme name="Plain"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${line.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${effect.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

const at = (x: number, y: number, cx: number, cy: number) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;

const holder = (id: number, ph: string, box: string, body = "<a:bodyPr/><a:lstStyle/>") =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Placeholder ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr>${box}</p:spPr><p:txBody>${body}<a:p><a:endParaRPr/></a:p></p:txBody></p:sp>`;

const tree = (name: string, shapes: string) =>
  `<p:cSld${name ? ` name="${name}"` : ""}><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld>`;

const big = (size: number, anchor: string) =>
  `<a:bodyPr anchor="${anchor}"/><a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="l"><a:buNone/><a:defRPr sz="${size}"/></a:lvl1pPr></a:lstStyle>`;

const layout = (type: string, name: string, shapes: string) =>
  `${HEAD}<p:sldLayout ${NS} type="${type}" preserve="1">${tree(name, shapes)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;

const layouts = [
  layout("title", "Title Slide",
    holder(2, 'type="ctrTitle"', at(838200, 1600000, 10515600, 2000000), big(4800, "b")) +
    holder(3, 'type="subTitle" idx="1"', at(838200, 3800000, 10515600, 900000), big(2000, "t"))),
  layout("secHead", "Section Header", holder(2, 'type="title"', at(838200, 2200000, 10515600, 1800000), big(4000, "b"))),
  layout("obj", "Title and Content", holder(2, 'type="title"', "") + holder(3, 'idx="1"', "")),
];

const level = (n: number) =>
  `<a:lvl${n}pPr marL="${342900 * n}" indent="-342900" algn="l"><a:spcBef><a:spcPts val="800"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/><a:defRPr sz="${Math.max(1400, 2600 - n * 200)}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl${n}pPr>`;

const master = `${HEAD}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${
  holder(2, 'type="title"', at(838200, 365760, 10515600, 1188720), '<a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr><a:lstStyle/>') +
  holder(3, 'type="body" idx="1"', at(838200, 1828800, 10515600, 4480560), "<a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/>")
}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst>${layouts
  .map((_, i) => `<p:sldLayoutId id="${2147483649 + i}" r:id="rId${i + 1}"/>`)
  .join("")}</p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="3200" b="1"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle>${[1, 2, 3, 4, 5].map(level).join("")}</p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>`;

const rels = (items: [string, string][]) =>
  `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items
    .map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${REL}${type}" Target="${target}"/>`)
    .join("")}</Relationships>`;

export function builtinTemplate(): Uint8Array {
  const files: Record<string, string> = {
    "[Content_Types].xml": `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="${CT}presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="${CT}presentationml.slideMaster+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="${CT}theme+xml"/>${layouts
      .map((_, i) => `<Override PartName="/ppt/slideLayouts/slideLayout${i + 1}.xml" ContentType="${CT}presentationml.slideLayout+xml"/>`)
      .join("")}</Types>`,
    "_rels/.rels": rels([["officeDocument", "ppt/presentation.xml"]]),
    "ppt/presentation.xml": `${HEAD}<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
    "ppt/_rels/presentation.xml.rels": rels([["slideMaster", "slideMasters/slideMaster1.xml"], ["theme", "theme/theme1.xml"]]),
    "ppt/slideMasters/slideMaster1.xml": master,
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": rels([
      ...layouts.map((_, i): [string, string] => ["slideLayout", `../slideLayouts/slideLayout${i + 1}.xml`]),
      ["theme", "../theme/theme1.xml"],
    ]),
    "ppt/theme/theme1.xml": theme,
  };
  layouts.forEach((xml, i) => {
    files[`ppt/slideLayouts/slideLayout${i + 1}.xml`] = xml;
    files[`ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`] = rels([["slideMaster", "../slideMasters/slideMaster1.xml"]]);
  });
  return zipSync(Object.fromEntries(Object.entries(files).map(([name, text]) => [name, strToU8(text)])));
}
