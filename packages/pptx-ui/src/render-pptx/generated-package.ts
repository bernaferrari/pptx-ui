import { slideAccessibility, type LayoutNode, type LayoutSlide } from "@pptx-ui/core";
import { applyRevealTiming } from "./reveal-timing.js";
import JSZip from "jszip";
import { hiddenTitleId, nativeArrowDimensions } from "./drawing.js";

// ZIP's DOS timestamp starts in 1980. DeckSpec has no creation or modification date.
const zipEpoch = new Date("1980-01-01T00:00:00Z");

// PptxGenJS numbers chart parts across every presentation in the Node process.
// The numeric order within one deck follows its source, even during concurrent builds.
function chartPartNames(zip: JSZip): Map<string, string> {
  const ids = Object.keys(zip.files)
    .flatMap((name) => {
      const match = /^ppt\/charts\/chart(\d+)\.xml$/u.exec(name);
      return match ? [Number(match[1])] : [];
    })
    .sort((a, b) => a - b);
  const names = new Map<string, string>();
  for (const [index, id] of ids.entries()) {
    names.set(`ppt/charts/chart${id}.xml`, `ppt/charts/chart${index + 1}.xml`);
    names.set(`ppt/charts/_rels/chart${id}.xml.rels`, `ppt/charts/_rels/chart${index + 1}.xml.rels`);
    names.set(
      `ppt/embeddings/Microsoft_Excel_Worksheet${id}.xlsx`,
      `ppt/embeddings/Microsoft_Excel_Worksheet${index + 1}.xlsx`,
    );
  }
  return names;
}

/**
 * PptxGenJS has no line cap or join option for shapes. Lines and connectors
 * named in `roundLines` get round caps and joins, so open arrowheads and
 * elbow bends draw with soft ends the way the previews do.
 */
function roundLineEnds(xml: string, roundLines: ReadonlySet<string>, nodes: ReadonlyMap<string, LayoutNode>): string {
  return xml.replace(/<p:sp>[\s\S]*?<\/p:sp>/gu, (shape) => {
    const name = /<p:cNvPr id="\d+" name="([^"]*)"/u.exec(shape)?.[1];
    const decoded = name === undefined ? undefined : decodeAttribute(name);
    if (decoded === undefined || !roundLines.has(decoded)) return shape;
    const node = nodes.get(decoded);
    const arrows = node?.line ?? node?.connector;
    return shape.replace(/<a:ln( w="\d+")?>([\s\S]*?)<\/a:ln>/u, (_line, width: string | undefined, body: string) => {
      // A dash drawn with round caps grows by one line width; this custom
      // pattern matches core's connectorDashArray (five-width dashes, three-width gaps).
      const dashed = body.replace(
        /<a:prstDash val="dash"\/>/u,
        '<a:custDash><a:ds d="400000" sp="400000"/></a:custDash>',
      );
      const sized =
        arrows === undefined
          ? dashed
          : dashed.replace(/<a:(headEnd|tailEnd) type="([^"]+)"\s*\/>/gu, (_tag, end: string, kind: string) => {
              const arrow = end === "headEnd" ? arrows.beginArrow : arrows.endArrow;
              const { width, length } = nativeArrowDimensions(arrow, arrows.arrowSize);
              return `<a:${end} type="${kind}" w="${width}" len="${length}"/>`;
            });
      const join = /<a:(?:prstDash [^>]*\/>|custDash>[\s\S]*?<\/a:custDash>)/u.test(sized)
        ? sized.replace(/(<a:prstDash [^>]*\/>|<a:custDash>[\s\S]*?<\/a:custDash>)/u, "$1<a:round/>")
        : sized.replace(/(<a:headEnd|<a:tailEnd|$)/u, "<a:round/>$1");
      return `<a:ln${width ?? ""} cap="rnd">${join}</a:ln>`;
    });
  });
}

// Generated marker shapes delimit each composited container in paint order.
// Retain their allocated native ID for the group. All child objects stay editable.
function groupOpacity(xml: string, marker: string): string {
  if (!xml.includes(marker)) return xml;
  return xml.replace(/<p:sp>[\s\S]*?<\/p:sp>/gu, (shape) => {
    const props = /<p:cNvPr id="(\d+)" name="([^"]*)"/u.exec(shape);
    const name = props?.[2];
    if (!name?.startsWith(marker)) return shape;
    if (name === marker + "end") return "</p:grpSp>";
    const match = /^start:([^:]+):([^:]+):([^:]+):([^:]+):([^:]+):([^:]+):(.*)$/u.exec(name.slice(marker.length));
    if (!match) return shape;
    const [opacity, degrees, x, y, width, height] = match.slice(1, 7).map(Number);
    const rotation = Math.round((degrees ?? 0) * 60_000);
    const offset = `x="${Math.round((x ?? 0) * 12_700)}" y="${Math.round((y ?? 0) * 12_700)}"`;
    const extent = `cx="${Math.max(1, Math.round((width ?? 0) * 12_700))}" cy="${Math.max(1, Math.round((height ?? 0) * 12_700))}"`;
    const effect =
      opacity === undefined || opacity === 0 || opacity === 1
        ? ""
        : `<a:effectDag><a:alphaModFix amt="${Math.round(opacity * 100000)}"/></a:effectDag>`;
    return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${props?.[1]}" name="${match[7]}"${opacity === 0 ? ' hidden="1"' : ""}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm${rotation === 0 ? "" : ` rot="${rotation}"`}><a:off ${offset}/><a:ext ${extent}/><a:chOff ${offset}/><a:chExt ${extent}/></a:xfrm>${effect}</p:grpSpPr>`;
  });
}

function encodeAttribute(text: string): string {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
}

/**
 * Screen readers and PowerPoint's accessibility checker find a slide's title
 * through its title placeholder. Promote the accessible title text box to one;
 * its explicit position, size and run formatting keep the master's title style
 * from changing how it looks.
 */
function markTitlePlaceholder(xml: string, slide: LayoutSlide): string {
  const accessibility = slideAccessibility(slide);
  const name =
    accessibility.titleSource === "text"
      ? accessibility.titleNodeId
      : accessibility.titleSource === "hidden"
        ? hiddenTitleId(slide.id)
        : undefined;
  if (name === undefined) return xml;
  const names = new Set([name, encodeAttribute(name)]);
  let marked = false;
  return xml.replace(/<p:sp>[\s\S]*?<\/p:sp>/gu, (shape) => {
    if (marked) return shape;
    const shapeName = /<p:cNvPr id="\d+" name="([^"]*)"/u.exec(shape)?.[1];
    if (shapeName === undefined || !names.has(shapeName)) return shape;
    marked = true;
    return shape
      .replace(/<p:cNvSpPr txBox="1"\/>|<p:cNvSpPr\/>/u, '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>')
      .replace(/<p:nvPr><\/p:nvPr>|<p:nvPr\/>/u, '<p:nvPr><p:ph type="title"/></p:nvPr>');
  });
}

const DECORATIVE_EXTENSION =
  '<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext></a:extLst>';

/** Office's decorative flag tells screen readers to skip a purely visual picture. */
function markDecorativePictures(xml: string, nodes: ReadonlyMap<string, LayoutNode>): string {
  return xml.replace(/<p:pic>[\s\S]*?<\/p:pic>/gu, (picture) =>
    picture.replace(
      /<p:cNvPr\b([^>]*?)(\/>|>([\s\S]*?)<\/p:cNvPr>)/u,
      (tag, attributes: string, _end, body?: string) => {
        const name = /\bname="([^"]*)"/u.exec(attributes)?.[1];
        const node = name === undefined ? undefined : nodes.get(decodeAttribute(name));
        if (node?.image?.decorative !== true || (body ?? "").includes("decorative")) return tag;
        return `<p:cNvPr${attributes}>${body ?? ""}${DECORATIVE_EXTENSION}</p:cNvPr>`;
      },
    ),
  );
}

function decodeAttribute(text: string): string {
  return text
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&amp;", "&");
}

function nodeIndex(slide: LayoutSlide | undefined): Map<string, LayoutNode> {
  const nodes = new Map<string, LayoutNode>();
  function add(node: LayoutNode) {
    nodes.set(node.id, node);
    node.children.forEach(add);
  }
  slide?.nodes.forEach(add);
  return nodes;
}

function roundPictures(xml: string, nodes: ReadonlyMap<string, LayoutNode>): string {
  return xml.replace(/<p:pic>[\s\S]*?<\/p:pic>/gu, (picture) => {
    const name = /<p:cNvPr\b[^>]* name="([^"]*)"/u.exec(picture)?.[1];
    const node = name === undefined ? undefined : nodes.get(decodeAttribute(name));
    const radius = node?.style.borderRadius ?? 0;
    const ext = /<a:ext cx="(\d+)" cy="(\d+)"/u.exec(picture);
    const shortest = Math.min(Number(ext?.[1]), Number(ext?.[2]));
    if (!(radius > 0 && shortest > 0)) return picture;
    const rounding = Math.min(50_000, Math.round((radius * 12_700 * 100_000) / shortest));
    return picture.replace(
      /<a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom>/u,
      `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${rounding}"/></a:avLst></a:prstGeom>`,
    );
  });
}

function uniqueDrawingIds(xml: string): string {
  const ids = [...xml.matchAll(/<p:cNvPr id="(\d+)"/gu)].map((match) => Number(match[1]));
  let next = Math.max(1, ...ids) + 1;
  const used = new Set<number>();
  return xml.replace(/<p:cNvPr id="(\d+)"/gu, (tag, value: string) => {
    const id = Number(value);
    if (used.has(id)) return `<p:cNvPr id="${next++}"`;
    used.add(id);
    return tag;
  });
}

async function replaceSvgFallbacks(
  zip: JSZip,
  slide: JSZip.JSZipObject,
  xml: string,
  rasterize: (svg: Uint8Array) => Promise<Uint8Array>,
) {
  if (!xml.includes("<asvg:svgBlip")) return;
  const rels = zip.file(slide.name.replace(/([^/]+)$/u, "_rels/$1.rels"));
  if (!rels) throw new Error(`Unable to resolve SVG images on ${slide.name}.`);
  const relationships = new Map(
    [...(await rels.async("string")).matchAll(/<Relationship Id="(rId\d+)"[^>]* Target="\.\.\/(media\/[^"]+)"/gu)].map(
      (match) => [match[1], `ppt/${match[2]}`],
    ),
  );
  for (const match of xml.matchAll(
    /<a:blip r:embed="(rId\d+)"[^>]*>(?:(?!<\/a:blip>)[\s\S])*?<asvg:svgBlip [^>]*r:embed="(rId\d+)"/gu,
  )) {
    const fallback = relationships.get(match[1]);
    const source = relationships.get(match[2]);
    const vector = source ? zip.file(source) : null;
    if (!fallback || !vector) throw new Error(`Unable to resolve SVG and PNG fallback on ${slide.name}.`);
    zip.file(fallback, await rasterize(await vector.async("uint8array")));
  }
}

/**
 * PptxGenJS writes an `<a:pPr>` before every run of a multi-run paragraph, but
 * DrawingML allows one, first. Keep the first and drop the rest so rich text is
 * schema-valid and viewers do not have to repair it.
 */
export function singleParagraphProperties(xml: string): string {
  if (!xml.includes("<a:r>")) return xml;
  return xml.replace(/<a:p>([\s\S]*?)<\/a:p>/gu, (paragraph, body: string) => {
    let seenContent = false;
    const cleaned = body.replace(
      /<a:pPr\b[^>]*\/>|<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>|<a:r>|<a:br\/>|<a:fld\b/gu,
      (token) => {
        if (!token.startsWith("<a:pPr")) {
          seenContent = true;
          return token;
        }
        return seenContent ? "" : token;
      },
    );
    return cleaned === body ? paragraph : `<a:p>${cleaned}</a:p>`;
  });
}

/** Only for freshly generated Office files. A user's template retains its metadata. */
export async function serializeGeneratedPackage(
  bytes: Uint8Array,
  compression: boolean,
  roundLines: ReadonlySet<string> = new Set(),
  marker?: string,
  slides?: readonly LayoutSlide[],
  rasterizeSvg?: (svg: Uint8Array) => Promise<Uint8Array>,
): Promise<Uint8Array<ArrayBuffer>> {
  const zip = await JSZip.loadAsync(bytes);
  if (roundLines.size === 0 && !marker) {
    for (const part of zip.file(/^ppt\/slides\/slide\d+\.xml$/u)) {
      const xml = await part.async("string");
      const fixed = singleParagraphProperties(xml);
      if (fixed !== xml) zip.file(part.name, fixed);
    }
  } else {
    for (const part of zip.file(/^ppt\/slides\/slide\d+\.xml$/u)) {
      const xml = await part.async("string");
      const slide = slides?.[Number(/slide(\d+)\.xml$/u.exec(part.name)?.[1]) - 1];
      const nodes = nodeIndex(slide);
      const lined = singleParagraphProperties(roundLines.size ? roundLineEnds(xml, roundLines, nodes) : xml);
      const titled = slide ? markTitlePlaceholder(lined, slide) : lined;
      const rounded = markDecorativePictures(roundPictures(titled, nodes), nodes);
      const grouped = uniqueDrawingIds(marker ? groupOpacity(rounded, marker) : rounded);
      const updated = slide ? applyRevealTiming(grouped, slide) : grouped;
      if (rasterizeSvg) await replaceSvgFallbacks(zip, part, updated, rasterizeSvg);
      if (updated !== xml) zip.file(part.name, updated);
    }
  }
  const presentation = zip.file("ppt/presentation.xml");
  if (presentation) {
    let index = 0;
    const xml = await presentation.async("string");
    // PptxGenJS writes notes masters after the slide list, while PML places
    // all master lists before it.
    const ordered = xml.replace(
      /(<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>)(<p:notesMasterIdLst>[\s\S]*?<\/p:notesMasterIdLst>)/u,
      "$2$1",
    );
    const sections = marker
      ? ordered.replace(/(<p14:section name=")[^"]*?section:\d+:/gu, (original, prefix: string) =>
          original.startsWith(prefix + marker) ? prefix : original,
        )
      : ordered;
    const stable = sections.replace(
      /(<p14:section\b[^>]* id=")\{[0-9a-f-]+\}"/giu,
      (_tag, prefix: string) => `${prefix}{00000000-0000-4000-8000-${(++index).toString(16).padStart(12, "0")}}"`,
    );
    if (xml !== stable) zip.file(presentation.name, stable);
  }
  const core = zip.file("docProps/core.xml");
  if (core) {
    const xml = await core.async("string");
    zip.file(core.name, xml.replace(/<dcterms:(created|modified)\b[^>]*>[^<]*<\/dcterms:\1>/gu, ""));
  }
  for (const workbook of zip.file(/^ppt\/embeddings\/[^/]+\.xlsx$/u)) {
    zip.file(workbook.name, await serializeGeneratedPackage(await workbook.async("uint8array"), true));
  }
  for (const part of zip.file(/^ppt\/charts\/chart\d+\.xml$/u)) {
    const xml = await part.async("string");
    const axes = new Set(
      [...xml.matchAll(/<c:(?:cat|val|date|ser)Ax>\s*<c:axId val="(\d+)"\s*\/>/gu)].map((match) => match[1]),
    );
    // 2D bar charts from PptxGenJS can include an extra series axis reference.
    const valid = xml
      .replace(/<c:lineChart>(?!<c:grouping\b)/gu, '<c:lineChart><c:grouping val="standard"/>')
      .replace(/<c:(bar|line|area|scatter|pie|doughnut)Chart>[\s\S]*?<\/c:\1Chart>/gu, (chart, type: string) => {
        const plot = chart.replace(/<c:axId val="(\d+)"\s*\/>/gu, (entry, id: string) => (axes.has(id) ? entry : ""));
        return type === "bar"
          ? plot
          : plot
              .replace(/<c:invertIfNegative\b[^>]*\/>/gu, "")
              .replace(/(<c:dLbls>[\s\S]*?<\/c:dLbls>)(\s*<c:marker>[\s\S]*?<\/c:marker>)/gu, "$2$1");
      });
    if (valid !== xml) zip.file(part.name, valid);
  }
  const names = chartPartNames(zip);
  if (names.size) {
    const targets = new Map<string, string>();
    for (const [source, renamed] of names) {
      targets.set(`/${source}`, `/${renamed}`);
      targets.set(`../${source.slice("ppt/".length)}`, `../${renamed.slice("ppt/".length)}`);
    }
    for (const part of zip.file(/^(?:\[Content_Types\]\.xml|ppt\/(?:slides|charts)\/_rels\/[^/]+\.rels)$/u)) {
      const xml = await part.async("string");
      const updated = xml.replace(/\b(Target|PartName)="([^"]+)"/gu, (original, attribute: string, target: string) =>
        targets.has(target) ? `${attribute}="${targets.get(target)}"` : original,
      );
      if (updated !== xml) zip.file(part.name, updated);
    }
  }

  // Chart workbooks can finish in different orders. JSZip writes in insertion order.
  const entries = Object.values(zip.files);
  for (const entry of entries) {
    entry.name = names.get(entry.name) ?? entry.name;
    entry.date = zipEpoch;
  }
  entries.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
  zip.files = Object.fromEntries(entries.map((entry) => [entry.name, entry]));
  return new Uint8Array(
    await zip.generateAsync({ type: "arraybuffer", compression: compression ? "DEFLATE" : "STORE" }),
  );
}
