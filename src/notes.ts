import { esc, HEAD, NS } from "./xml.ts";

const tree = (shapes: string) =>
  `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld>`;

const shape = (id: number, type: string, box: string, text: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${type}"/><p:cNvSpPr/><p:nvPr><p:ph type="${type}" idx="${id - 1}"/></p:nvPr></p:nvSpPr><p:spPr>${box}</p:spPr>${text}</p:sp>`;

const at = (x: number, y: number, cx: number, cy: number) =>
  `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;

export const notesMasterXml = `${HEAD}<p:notesMaster ${NS}>${tree(
  shape(2, "sldImg", at(685800, 1143000, 5486400, 3086100), "") +
    shape(3, "body", at(685800, 4400550, 5486400, 3600450), '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody>'),
)}<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:notesMaster>`;

export function notesSlideXml(text: string): string {
  const paragraphs = text
    .split("\n")
    .map((line) => `<a:p><a:r><a:rPr dirty="0"/><a:t>${esc(line)}</a:t></a:r></a:p>`)
    .join("");
  return `${HEAD}<p:notes ${NS}>${tree(
    shape(2, "sldImg", "", "") + shape(3, "body", "", `<p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody>`),
  )}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`;
}
