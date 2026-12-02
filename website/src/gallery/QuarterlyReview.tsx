import { useEffect, useState } from "react";
import { compile, type LayoutDeck } from "@pptx-ui/core";
import { StaticLayoutEngine } from "@pptx-ui/layout/static";
import { HeuristicTextMeasurer } from "@pptx-ui/text/heuristic";
import { drawHtmlDocument } from "@pptx-ui/render-html/browser";
import { buildReview, sample, type Review } from "../../../examples/gallery/quarterly-review/deck";
import template from "../../../examples/gallery/quarterly-review/deck.tsx?raw";
import { SnapshotStage } from "./SnapshotStage";

const csvHeader = "region,prior,current";
const initialCsv = [csvHeader, ...sample.regions.map((r) => [r.region, r.prior, r.current].join(","))].join("\n");
function parseCsv(csv: string): Review["regions"] {
  const [header, ...rows] = csv.trim().split(/\r?\n/u);
  if (header?.trim().toLowerCase() !== csvHeader || !rows.length || rows.length > 140)
    throw new Error("Use the header region,prior,current followed by 1–140 rows.");
  return rows.map((line, i) => {
    const match = /^\s*(?:"((?:[^"]|"")*)"|([^",]+))\s*,\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*$/u.exec(line);
    const region = (match?.[1] ?? match?.[2] ?? "").replaceAll('""', '"').trim();
    if (
      !region ||
      !match ||
      !Number.isSafeInteger(Math.round(Number(match[3]) * 100)) ||
      !Number.isSafeInteger(Math.round(Number(match[4]) * 100))
    )
      throw new Error(`Check CSV row ${i + 2}. Enter a region and two nonnegative revenue amounts in thousands.`);
    return { region, prior: Number(match[3]), current: Number(match[4]) };
  });
}
function download(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}
type Preview = { input: Review; layout: LayoutDeck; slides: string[]; warnings: string[] };
export default function QuarterlyReview() {
  const [company, setCompany] = useState(sample.company),
    [period, setPeriod] = useState(sample.period),
    [accent, setAccent] = useState(sample.accent);
  const [csv, setCsv] = useState(initialCsv),
    [logo, setLogo] = useState<string>();
  const [preview, setPreview] = useState<Preview>(),
    [error, setError] = useState(""),
    [exportError, setExportError] = useState("");
  const [index, setIndex] = useState(0),
    [sourceOpen, setSourceOpen] = useState(false),
    [busy, setBusy] = useState(false);
  useEffect(() => {
    let active = true;
    setPreview(undefined);
    setError("");
    setExportError("");
    async function update() {
      if (!company.trim() || !period.trim()) throw new Error("Enter a customer and reporting period.");
      const input = { company, period, accent, regions: parseCsv(csv), ...(logo ? { logo } : {}) };
      const result = compile(buildReview(input), {
        layoutEngine: new StaticLayoutEngine(),
        textMeasurer: new HeuristicTextMeasurer(),
        strict: true,
      });
      const html = await drawHtmlDocument(result.deck, {}, async (node) => node.image?.src ?? "");
      const doc = new DOMParser().parseFromString(html, "text/html");
      const slides = Array.from(doc.querySelectorAll(".slide"), (node) => node.outerHTML);
      if (active) {
        setPreview({
          input,
          layout: result.deck,
          slides,
          warnings: result.diagnostics.filter((d) => d.severity === "warning").map((d) => d.message),
        });
        setIndex((i) => Math.min(i, slides.length - 1));
      }
    }
    void update().catch((reason: Error) => {
      if (active) setError(reason.message);
    });
    return () => {
      active = false;
    };
  }, [company, period, accent, csv, logo]);
  function preset(name: string) {
    setCompany(
      name === "Long name" ? "Juniper Supply and Distribution Cooperative of Northern California" : sample.company,
    );
    setCsv(
      name === "Dense data"
        ? [csvHeader, ...Array.from({ length: 18 }, (_, i) => `District ${i + 1},${210 + i * 7},${245 + i * 6}`)].join(
            "\n",
          )
        : initialCsv,
    );
    setIndex(0);
  }
  async function exportDeck(native: boolean) {
    if (!preview) return;
    setBusy(true);
    setExportError("");
    try {
      const { renderBrowserPptx } = await import("@pptx-ui/render-pptx/browser");
      const bytes = await renderBrowserPptx({ ...preview.layout, compatibility: native ? "native" : "portable" });
      download(
        new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" }),
        `quarterly-review-${native ? "powerpoint" : "portable"}.pptx`,
      );
    } catch (reason) {
      setExportError(String(reason));
    } finally {
      setBusy(false);
    }
  }
  const source = preview
    ? template.replace(
        /export const deck = buildReview\(sample\);/u,
        () => `export const deck = buildReview(${JSON.stringify(preview.input, null, 2)});`,
      )
    : "";
  return (
    <div className="review-workbench">
      <fieldset>
        <legend>Review data</legend>
        <div className="review-presets">
          {["Sample", "Long name", "Dense data"].map((name) => (
            <button type="button" key={name} onClick={() => preset(name)}>
              {name}
            </button>
          ))}
        </div>
        <label>
          Customer
          <input value={company} onChange={(e) => setCompany(e.target.value)} />
        </label>
        <label>
          Quarter
          <input value={period} onChange={(e) => setPeriod(e.target.value)} />
        </label>
        <label>
          Brand color
          <input type="color" value={accent} onChange={(e) => setAccent(e.target.value)} />
        </label>
        <label>
          Logo (PNG or JPEG)
          <input
            type="file"
            accept="image/png,image/jpeg"
            onChange={async (e) => {
              const file = e.target.files?.[0];
              if (!file) {
                setLogo(undefined);
                return;
              }
              try {
                if (file.size > 1_000_000 || !["image/png", "image/jpeg"].includes(file.type))
                  throw new Error("Choose a PNG or JPEG under 1 MB.");
                const reader = new FileReader();
                const data = await new Promise<string>((resolve, reject) => {
                  reader.onload = () => resolve(String(reader.result));
                  reader.onerror = () => reject(reader.error);
                  reader.readAsDataURL(file);
                });
                const img = new Image();
                img.src = data;
                await img.decode();
                setLogo(data);
                setExportError("");
              } catch (reason) {
                setExportError(String(reason));
              }
            }}
          />
        </label>
        <label>
          Import CSV file
          <input
            type="file"
            accept=".csv,text/csv"
            onChange={async (event) => {
              const file = event.target.files?.[0];
              if (!file) return;
              try {
                if (file.size > 128_000) throw new Error("Choose a CSV under 128 KB.");
                setCsv((await file.text()).replace(/^\uFEFF/u, ""));
                setExportError("");
              } catch (reason) {
                setExportError(String(reason));
              }
            }}
          />
        </label>
        <div>
          <label htmlFor="review-regions">Regional revenue CSV ($k)</label>
          <textarea id="review-regions" rows={7} value={csv} onChange={(e) => setCsv(e.target.value)} />
        </div>
      </fieldset>
      <div className="review-output">
        {error && <p role="alert">{error}</p>}
        {preview && (
          <>
            <SnapshotStage accessible html={preview.slides[index] ?? preview.slides[0]!} />
            {preview.warnings.length > 0 && (
              <ul aria-label="Layout warnings">
                {[...new Set(preview.warnings)].map((warning) => (
                  <li key={warning}>{warning}</li>
                ))}
              </ul>
            )}
            <nav aria-label="Review preview">
              <button disabled={!index} onClick={() => setIndex((i) => i - 1)}>
                Previous
              </button>
              <span aria-live="polite">
                Frame {index + 1} of {preview.slides.length}
              </span>
              <button disabled={index >= preview.slides.length - 1} onClick={() => setIndex((i) => i + 1)}>
                Next
              </button>
            </nav>
            <p>
              PowerPoint uses click-to-appear effects. The portable deck reveals the same objects as you advance through
              editable slides in Google Slides or PowerPoint. Google Slides imports the chart as an image and keeps the
              ledger editable.
            </p>
            <div className="review-actions">
              <button disabled={busy} onClick={() => void exportDeck(false)}>
                Download portable PPTX
              </button>
              <button disabled={busy} onClick={() => void exportDeck(true)}>
                Download PowerPoint animation
              </button>
              <button onClick={() => setSourceOpen(!sourceOpen)}>{sourceOpen ? "Hide TSX" : "View TSX"}</button>
            </div>
            {sourceOpen && (
              <>
                <button onClick={() => download(new Blob([source], { type: "text/plain" }), "deck.tsx")}>
                  Download TSX
                </button>
                <pre>
                  <code>{source}</code>
                </pre>
              </>
            )}
          </>
        )}
        {exportError && <p role="alert">{exportError}</p>}
      </div>
    </div>
  );
}
