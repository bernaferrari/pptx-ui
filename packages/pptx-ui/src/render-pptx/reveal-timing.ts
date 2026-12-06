import type { LayoutNode, LayoutSlide } from "@pptx-ui/core";

const onSlide = (event: string) => `<p:cond evt="${event}" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>`;
const start = (delay: string) => `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>`;

function decodeXmlAttribute(value: string): string {
  return value
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&amp;", "&");
}

export function applyRevealTiming(xml: string, slide: LayoutSlide): string {
  if (!slide.reveals?.length) return xml;
  const ids = new Map<string, string[]>();
  for (const match of xml.matchAll(/<p:cNvPr\b[^>]*>/gu)) {
    const name = /\bname="([^"]*)"/u.exec(match[0])?.[1];
    const id = /\bid="(\d+)"/u.exec(match[0])?.[1];
    if (name && id) {
      const decoded = decodeXmlAttribute(name);
      ids.set(decoded, [...(ids.get(decoded) ?? []), id]);
    }
  }
  const groupIds = new Map<string, string[]>();
  for (const match of xml.matchAll(/<p:nvGrpSpPr>\s*<p:cNvPr\b[^>]*>/gu)) {
    const name = /\bname="([^"]*)"/u.exec(match[0])?.[1];
    const id = /\bid="(\d+)"/u.exec(match[0])?.[1];
    if (name && id) {
      const decoded = decodeXmlAttribute(name);
      groupIds.set(decoded, [...(groupIds.get(decoded) ?? []), id]);
    }
  }
  const nodes = new Map<string, LayoutNode>();
  function index(node: LayoutNode) {
    nodes.set(node.id, node);
    node.children.forEach(index);
  }
  slide.nodes.forEach(index);
  function shapeIds(node: LayoutNode): string[] {
    const opacity = Number.isFinite(node.style.opacity) ? Math.max(0, Math.min(1, node.style.opacity!)) : 1;
    const rotate = Number.isFinite(node.style.rotate) ? node.style.rotate! : 0;
    const composite =
      node.children.length > 0 || node.type === "table" || node.type === "chart" || node.type === "connector";
    const group = groupIds.get(node.id);
    if (group?.length && composite && (opacity !== 1 || rotate !== 0)) return group;
    const own = ids.get(node.id) ?? [];
    return [
      ...own,
      ...(ids.get(node.id + "__surface") ?? []),
      ...(ids.get(node.id + "__label") ?? []),
      ...node.children.flatMap(shapeIds),
    ];
  }
  let serial = 2;
  const clicks = slide.reveals
    .map((step) => {
      const click = ++serial,
        together = ++serial;
      const shapes = step.flatMap((target) => {
        const node = nodes.get(target);
        const found = node ? shapeIds(node) : [];
        if (!found.length)
          throw new Error(`Reveal target "${target}" produced no native object on slide "${slide.id}".`);
        return found;
      });
      const effects = shapes
        .map((shape, i) => {
          return `<p:par><p:cTn id="${++serial}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="${i ? "withEffect" : "clickEffect"}">${start("0")}<p:childTnLst><p:set><p:cBhvr><p:cTn id="${++serial}" dur="1" fill="hold">${start("0")}</p:cTn><p:tgtEl><p:spTgt spid="${shape}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>`;
        })
        .join("");
      return `<p:par><p:cTn id="${click}" fill="hold">${start("indefinite")}<p:childTnLst><p:par><p:cTn id="${together}" fill="hold">${start("0")}<p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
    })
    .join("");
  const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${clicks}</p:childTnLst></p:cTn><p:prevCondLst>${onSlide("onPrev")}</p:prevCondLst><p:nextCondLst>${onSlide("onNext")}</p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  return xml.replace("</p:sld>", timing + "</p:sld>");
}
