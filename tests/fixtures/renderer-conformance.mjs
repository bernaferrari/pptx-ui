import { Box, Chart, Deck, Image, Line, Notes, Shape, Slide, Table, Text } from "@pptx-ui/core/jsx";

export function rendererConformanceFixture() {
  const shapes = ["rect", "roundRect", "ellipse", "triangle", "diamond", "hexagon", "arc", "chevron"];
  const shapeNodes = shapes.map((kind, index) => Shape({
    id: `shape-${kind}`,
    kind,
    fill: "DDEEFF",
    stroke: "123456",
    strokeWidth: 2,
    style: { position: "absolute", left: 20 + index * 62, top: 82, width: 48, height: 42 },
  }));
  const legends = ["b", "t", "l", "r"];
  const charts = legends.map((legendPos, index) => Chart({
    id: `legend-${legendPos}`,
    kind: index === 1 ? "line" : index === 2 ? "pie" : "bar",
    title: `Legend ${legendPos}`,
    categories: ["A", "B"],
    series: [
      { name: "One", values: [2, 4], color: "176B68" },
      { name: "Two", values: [3, 1], color: "6657D9" },
    ],
    showLegend: true,
    legendPos,
    style: { position: "absolute", left: 20 + index * 225, top: 338, width: 205, height: 170 },
  }));
  return Deck({
    id: "renderer-conformance",
    title: "Renderer conformance",
    compatibility: "portable",
    layout: { width: 960, height: 540 },
    theme: {
      colors: {
        background: "FAFAFA",
        foreground: "0F0F0F",
        muted: "ABCDEF",
        mutedForeground: "123456",
        border: "654321",
      },
      fonts: { sans: "Arial" },
    },
    children: [
      Slide({
        id: "conformance-slide",
        background: "FAFAFA",
        style: { position: "relative", allowOverlap: true },
        children: [
          Box({
            id: "exact-frame",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 100,
              height: 40,
              backgroundColor: "ABCDEF",
              borderColor: "123456",
              borderWidth: 1,
              borderRadius: 12,
              shadow: { color: "102030", opacity: 0.25, blur: 6, angle: 45, distance: 3 },
            },
          }),
          Text({
            id: "conformance-text",
            style: { position: "absolute", left: 140, top: 20, width: 230, height: 40, fontSize: 16, fontWeight: 500, overflow: "clip" },
            children: "Shared resolved text",
          }),
          ...shapeNodes,
          Line({
            id: "arrow-line",
            color: "123456",
            width: 2,
            dash: "dash",
            beginArrow: "triangle",
            endArrow: "oval",
            style: { position: "absolute", left: 40, top: 150, width: 300, height: 40 },
          }),
          Table({
            id: "theme-table",
            header: true,
            columns: [{ header: "Metric", width: 130 }, { header: "Value", width: 90, align: "right" }],
            rows: [["Growth", { text: "42%", align: "right", bold: true }]],
            style: { position: "absolute", left: 20, top: 210, width: 280, height: 100 },
          }),
          Image({
            id: "fit-image",
            src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
            alt: "Image fitting proof",
            fit: "contain",
            exportAs: "native",
            style: { position: "absolute", left: 330, top: 210, width: 120, height: 100, borderRadius: 8 },
          }),
          ...charts,
        ],
      }),
      Slide({
        id: "hidden-notes-slide",
        title: "Hidden notes semantics",
        hidden: true,
        children: [
          Notes({ children: "Speaker-only conformance note." }),
          Text({ id: "hidden-slide-text", style: { width: 300, height: 40 }, children: "Hidden slide proof" }),
        ],
      }),
    ],
  });
}
