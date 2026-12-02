import type { LayoutSlide } from "@pptx-ui/core";
import { applyRevealTiming } from "./reveal-timing.js";
import JSZip from "jszip";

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
function roundLineEnds(xml: string, roundLines: ReadonlySet<string>): string {
  return xml.replace(/<p:sp>[\s\S]*?<\/p:sp>/gu, (shape) => {
    const name = /<p:cNvPr id="\d+" name="([^"]*)"/u.exec(shape)?.[1];
    if (name === undefined || !roundLines.has(name)) return shape;
    return shape.replace(/<a:ln( w="\d+")?>([\s\S]*?)<\/a:ln>/u, (_line, width: string | undefined, body: string) => {
      // A dash drawn with round caps grows by one line width; this custom
      // pattern matches core's connectorDashArray (five-width dashes, three-width gaps).
      const dashed = body.replace(
        /<a:prstDash val="dash"\/>/u,
        '<a:custDash><a:ds d="400000" sp="400000"/></a:custDash>',
      );
      const join = /<a:(?:prstDash [^>]*\/>|custDash>[\s\S]*?<\/a:custDash>)/u.test(dashed)
        ? dashed.replace(/(<a:prstDash [^>]*\/>|<a:custDash>[\s\S]*?<\/a:custDash>)/u, "$1<a:round/>")
        : dashed.replace(/(<a:headEnd|<a:tailEnd|$)/u, "<a:round/>$1");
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
    const match = /^start:([^:]+):(.*)$/u.exec(name.slice(marker.length));
    if (!match) return shape;
    const opacity = Number(match[1]);
    const effect =
      opacity === 0 ? "" : `<a:effectDag><a:alphaModFix amt="${Math.round(opacity * 100000)}"/></a:effectDag>`;
    return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${props?.[1]}" name="${match[2]}"${opacity === 0 ? ' hidden="1"' : ""}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/><a:chOff x="0" y="0"/><a:chExt cx="12700" cy="12700"/></a:xfrm>${effect}</p:grpSpPr>`;
  });
}

/** Only for freshly generated Office files. A user's template retains its metadata. */
export async function serializeGeneratedPackage(
  bytes: Uint8Array,
  compression: boolean,
  roundLines: ReadonlySet<string> = new Set(),
  marker?: string,
  slides?: readonly LayoutSlide[],
): Promise<Uint8Array<ArrayBuffer>> {
  const zip = await JSZip.loadAsync(bytes);
  if (roundLines.size > 0 || marker) {
    for (const part of zip.file(/^ppt\/slides\/slide\d+\.xml$/u)) {
      const xml = await part.async("string");
      const rounded = roundLines.size ? roundLineEnds(xml, roundLines) : xml;
      const grouped = marker ? groupOpacity(rounded, marker) : rounded;
      const slide = slides?.[Number(/slide(\d+)\.xml$/u.exec(part.name)?.[1]) - 1];
      const updated = slide ? applyRevealTiming(grouped, slide) : grouped;
      if (updated !== xml) zip.file(part.name, updated);
    }
  }
  const core = zip.file("docProps/core.xml");
  if (core) {
    const xml = await core.async("string");
    zip.file(core.name, xml.replace(/<dcterms:(created|modified)\b[^>]*>[^<]*<\/dcterms:\1>/gu, ""));
  }
  for (const workbook of zip.file(/^ppt\/embeddings\/[^/]+\.xlsx$/u)) {
    zip.file(workbook.name, await serializeGeneratedPackage(await workbook.async("uint8array"), true));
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
