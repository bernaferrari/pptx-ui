import type { PreviewErrorDiagnostic } from "./source-loader.js";

interface WorkbenchChromeOptions {
  readonly slideCount: number;
  readonly errors: number;
  readonly warnings: number;
}

/**
 * Appends the demo-grade workbench chrome to compiler HTML: a fixed artifact
 * bar (downloads, diagnostics pill, honesty note), a one-slide-at-a-time pager
 * over the renderer's `section.slide-card` elements, and the SSE client that
 * reloads on `built` / renders structured build errors. The rendered markup
 * between `<body>` markers is left untouched.
 */
export function injectPreviewClient(
  html: string,
  { slideCount, errors, warnings }: WorkbenchChromeOptions = { slideCount: 0, errors: 0, warnings: 0 },
): string {
  const issueCount = errors + warnings;
  const deckTitle = /<title>([^<]*)<\/title>/iu.exec(html)?.[1]?.trim().replace(/\s+/gu, " ") || "Untitled deck";
  const dots =
    slideCount >= 2 && slideCount <= 12
      ? `<div id="pptx-ui-dots" role="group" aria-label="Slides">${Array.from(
          { length: slideCount },
          (_, dotIndex) =>
            `<button type="button" class="pptx-ui-dot" data-index="${dotIndex}" aria-label="Go to slide ${dotIndex + 1}"></button>`,
        ).join("")}</div>`
      : "";
  const chrome = `<style data-pptx-ui-preview>
#pptx-ui-bar{position:fixed;top:0;left:0;right:0;z-index:2147483647;display:flex;align-items:center;gap:12px;padding:9px 16px;font:12px/1.4 ui-sans-serif,system-ui,Arial,sans-serif;color:#dbe7f3;background:#0c121af2;border-bottom:1px solid #ffffff1f;backdrop-filter:blur(14px)}
.pptx-ui-brand{margin-right:auto;display:inline-flex;align-items:center;gap:9px;min-width:0}
.pptx-ui-badge{flex:none;border:1px solid #ffffff24;border-radius:999px;padding:3px 8px;background:#172536;color:#9cc4ea;font-size:10px;font-weight:700;letter-spacing:.09em;text-transform:uppercase}
.pptx-ui-brand strong{font-size:12.5px;letter-spacing:-.01em;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
#pptx-ui-bar a{color:#9cc4ea;text-decoration:none}#pptx-ui-bar a:hover{text-decoration:underline}
#pptx-ui-pill{border-radius:999px;padding:2px 10px;border:1px solid;font-weight:600;text-decoration:none!important;white-space:nowrap}
#pptx-ui-pill.ok{color:#7ce8b5;border-color:#2c7a54;background:#12331f66}
#pptx-ui-pill.bad{color:#ff8790;border-color:#914047;background:#3a142166}
#pptx-ui-latency{border-radius:999px;padding:2px 10px;border:1px solid #2c7a54;background:#12331f66;color:#7ce8b5;font-variant-numeric:tabular-nums;opacity:0;transition:opacity .25s ease .15s}
#pptx-ui-latency.show{opacity:1}
#pptx-ui-note{color:#7e93a7;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.pptx-ui-pager{position:fixed;bottom:16px;left:50%;transform:translateX(-50%);z-index:2147483647;display:none;align-items:center;gap:12px;padding:7px 12px;border-radius:999px;background:#0c121af2;border:1px solid #ffffff26;box-shadow:0 14px 44px rgba(0,0,0,.5);font:13px/1 ui-sans-serif,system-ui,Arial,sans-serif;color:#edf4fa}
.pptx-ui-pager.on{display:inline-flex}
.pptx-ui-pager button{all:unset;cursor:pointer;padding:6px 12px;border-radius:999px;background:#172536;font:inherit;transition:background .15s ease}
.pptx-ui-pager button:hover{background:#22374e}
.pptx-ui-pager span{font-variant-numeric:tabular-nums;min-width:44px;text-align:center}
#pptx-ui-dots{display:flex;align-items:center;gap:6px}
.pptx-ui-dot{all:unset;cursor:pointer;width:8px;height:8px;border-radius:999px;background:#31435a;transition:background .15s ease,transform .15s ease}
.pptx-ui-dot:hover{background:#4c647f}
.pptx-ui-dot.on{background:#9cc4ea;transform:scale(1.2)}
body:has(#pptx-ui-bar){overflow:hidden}
body:has(#pptx-ui-bar) .toolbar{display:none}
body:has(#pptx-ui-bar) main{position:fixed;top:var(--pptx-ui-bar,40px);right:0;bottom:0;left:0;z-index:0;display:grid;grid-template-columns:minmax(0,1fr);grid-template-rows:minmax(0,1fr);place-items:center;margin:0;padding:22px 30px 84px;background:radial-gradient(120% 95%,#15202e 0%,#0b0f14 54%,#06090d 100%)}
body:not(.pptx-ui-ready):has(#pptx-ui-bar) main>*{visibility:hidden}
.pptx-ui-stage{grid-area:1/1;display:grid;grid-template-columns:minmax(0,1fr);grid-template-rows:minmax(0,1fr);place-items:center;width:100%;height:100%;min-height:0}
body.pptx-ui-active .pptx-ui-stage{pointer-events:none}
body.pptx-ui-active .pptx-ui-stage:not(.pptx-ui-current){opacity:0;visibility:hidden}
.pptx-ui-stage>.slide-card{width:100%;max-width:none;transform:scale(var(--pptx-ui-scale,1));transform-origin:center;transition:opacity .18s ease}
body:has(#pptx-ui-bar) main{position:fixed;top:var(--pptx-ui-bar,40px);right:0;bottom:0;left:0;z-index:0;display:grid;place-items:center;margin:0;padding:22px 30px 84px;background:radial-gradient(120% 95%,#15202e 0%,#0b0f14 54%,#06090d 100%)}
.pptx-ui-stage>.slide-card>header{display:none}
.pptx-ui-stage .slide{transform:scale(calc(100cqi / var(--sw) / 1px))}
.pptx-ui-stage .slide-frame{border-radius:4px;border-color:#ffffff26;box-shadow:0 26px 90px rgba(0,0,0,.66),0 8px 24px rgba(0,0,0,.5)}
@media(max-width:700px){#pptx-ui-note{display:none}}
@media(max-width:520px){#pptx-ui-bar>a{display:none}}
@media(prefers-reduced-motion:reduce){.pptx-ui-stage>.slide-card,.pptx-ui-pager button,.pptx-ui-dot{transition:none}}
</style>
<div id="pptx-ui-bar" data-pptx-ui-workbench>
  <span class="pptx-ui-brand"><span class="pptx-ui-badge">PPTX UI</span><strong>${deckTitle}</strong></span>
  <a href="/deck.pptx" download>deck.pptx</a>
  <a href="/manifest.json">manifest.json</a>
  <a href="/diagnostics.json">diagnostics.json</a>
  <a href="/layout.json">layout.json</a>
  <a id="pptx-ui-pill" class="${issueCount === 0 ? "ok" : "bad"}" href="/diagnostics.json" title="${errors} errors · ${warnings} warnings">${issueCount === 0 ? "0 issues" : `${issueCount} issue${issueCount === 1 ? "" : "s"}`}</a>
  <span id="pptx-ui-latency"></span>
  <span id="pptx-ui-note">HTML preview shares compiled geometry with PPTX; PowerPoint rendering may differ.</span>
</div>
<div class="pptx-ui-pager${slideCount > 1 ? " on" : ""}" id="pptx-ui-pager"${slideCount > 0 ? ` data-slides="${slideCount}"` : ""}>
  <button type="button" id="pptx-ui-prev" aria-label="Previous slide">&#8592;</button>
  <span id="pptx-ui-count">1 / ${Math.max(slideCount, 1)}</span>
  ${dots}
  <button type="button" id="pptx-ui-next" aria-label="Next slide">&#8594;</button>
</div>
<script data-pptx-ui-preview>
(() => {
  const overlayId = "pptx-ui-build-error";
  const removeOverlay = () => document.getElementById(overlayId)?.remove();
  const showError = (entriesOrMessage) => {
    removeOverlay();
    const overlay = document.createElement("pre");
    overlay.id = overlayId;
    let entries = Array.isArray(entriesOrMessage)
      ? entriesOrMessage.filter((entry) => entry && typeof entry.message === "string")
      : [];
    if (!Array.isArray(entriesOrMessage)) {
      overlay.textContent = typeof entriesOrMessage === "string" && entriesOrMessage.length > 0
        ? entriesOrMessage
        : "PPTX UI build failed.";
    } else if (entries.length === 0) {
      overlay.textContent = "PPTX UI build failed.";
    } else {
      overlay.textContent = "";
      for (const entry of entries.slice(0, 50)) {
        const line = document.createElement("div");
        if (entry.file || entry.line !== undefined) {
          const where = document.createElement("strong");
          where.style.color = "#ffb3ba";
          where.textContent = [entry.file, entry.line !== undefined ? ":".concat(String(entry.line)) : ""].filter(Boolean).join("") + "  ";
          line.appendChild(where);
        }
        line.appendChild(document.createTextNode(entry.message));
        overlay.appendChild(line);
      }
    }
    Object.assign(overlay.style, {
      position: "fixed", left: "16px", right: "16px", bottom: "16px", zIndex: "2147483647",
      maxHeight: "40vh", overflow: "auto", margin: "0", padding: "16px 18px",
      whiteSpace: "pre-wrap", font: "12px/1.5 ui-monospace, SFMono-Regular, Menlo, monospace",
      color: "#fff", background: "rgba(122, 20, 35, .96)", border: "1px solid rgba(255,255,255,.25)",
      borderRadius: "12px", boxShadow: "0 18px 60px rgba(0,0,0,.35)"
    });
    document.body.appendChild(overlay);
  };
  const latency = document.getElementById("pptx-ui-latency");
  let latencyTimer;
  const showLatency = (ms) => {
    if (!latency) return;
    latency.textContent = "rebuilt in ".concat(String(ms), " ms");
    latency.classList.add("show");
    clearTimeout(latencyTimer);
    latencyTimer = setTimeout(() => latency.classList.remove("show"), 2600);
  };
  const events = new EventSource("/events");
  events.addEventListener("built", (event) => {
    removeOverlay();
    try { showLatency(JSON.parse(event.data).ms); } catch {}
    // Let the latency badge register before the reload wipes it.
    setTimeout(() => location.reload(), 450);
  });
  events.addEventListener("build-error", (event) => {
    let payload = event.data;
    try { payload = JSON.parse(event.data); } catch {}
    if (payload && typeof payload === "object") {
      showError(Array.isArray(payload.diagnostics) ? payload.diagnostics : String(payload.message ?? ""));
    } else {
      showError(typeof payload === "string" && payload.length > 0 ? payload : "PPTX UI build failed.");
    }
  });
  const slides = Array.from(document.querySelectorAll("main > section.slide-card"));
  const pager = document.getElementById("pptx-ui-pager");
  const count = document.getElementById("pptx-ui-count");
  const dots = Array.from(document.querySelectorAll("#pptx-ui-dots .pptx-ui-dot"));
  const stages = slides.map((slide) => {
    const stage = document.createElement("div");
    stage.className = "pptx-ui-stage";
    slide.replaceWith(stage);
    stage.appendChild(slide);
    return stage;
  });
  const fitStage = () => {
    for (const [stage, slide] of stages.map((stage, stageIndex) => [stage, slides[stageIndex]])) {
      const frame = stage.querySelector(".slide-frame");
      const card = stage.querySelector(".slide-card");
      if (!frame || !card) continue;
      // Layout box ignores the transform, so it is the unscaled slide size.
      const layoutWidth = card.offsetWidth;
      const layoutHeight = card.offsetHeight;
      if (layoutWidth === 0 || layoutHeight === 0) continue;
      const rect = stage.getBoundingClientRect();
      const scale = Math.min(rect.width / layoutWidth, rect.height / layoutHeight);
      stage.style.setProperty("--pptx-ui-scale", String(Math.max(scale, 0.01)));
      slide.dataset.stageScale = String(Math.round(scale * 1000));
    }
  };
  const observer = typeof ResizeObserver === "function" ? new ResizeObserver(fitStage) : null;
  for (const stage of stages) observer?.observe(stage);
  window.addEventListener("resize", fitStage);
  fitStage();
  document.body.classList.add("pptx-ui-ready");
  const syncDots = (index) => dots.forEach((dot, dotIndex) => dot.classList.toggle("on", dotIndex === index));
  if (slides.length > 1) {
    document.body.classList.add("pptx-ui-active");
    let index = 0;
    const render = () => {
      slides.forEach((slide, position) => slide.classList.toggle("current", position === index));
      stages.forEach((stage, position) => stage.classList.toggle("pptx-ui-current", position === index));
      if (count) count.textContent = "".concat(String(index + 1), " / ").concat(String(slides.length));
      syncDots(index);
    };
    const move = (step) => {
      index = Math.min(Math.max(index + step, 0), slides.length - 1);
      render();
    };
    document.getElementById("pptx-ui-prev")?.addEventListener("click", () => move(-1));
    document.getElementById("pptx-ui-next")?.addEventListener("click", () => move(1));
    for (const dot of dots) {
      dot.addEventListener("click", () => {
        index = Number(dot.dataset.index);
        render();
      });
    }
    document.addEventListener("keydown", (event) => {
      if (event.key === "ArrowLeft") move(-1);
      if (event.key === "ArrowRight") move(1);
    });
    render();
  } else if (pager && !pager.classList.contains("on")) {
    pager.remove();
  } else {
    stages.forEach((stage) => stage.classList.add("pptx-ui-current"));
    document.body.classList.add("pptx-ui-single");
  }
})();
</script>`;
  return html.includes("</body>") ? html.replace("</body>", `${chrome}</body>`) : `${html}${chrome}`;
}

function escapeHtml(text: string): string {
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
}

/**
 * Server-side full-page counterpart of the client overlay: structured build
 * diagnostics rendered as static HTML for the very first failed build, when
 * no successful compile has produced a page to inject the workbench into.
 */
export function renderBuildErrorPage(diagnostics: readonly PreviewErrorDiagnostic[], fallbackMessage: string): string {
  const entries = diagnostics.slice(0, 50);
  const body =
    entries.length > 0
      ? entries
          .map((entry) => {
            const where =
              entry.file === undefined && entry.line === undefined
                ? ""
                : `<strong>${escapeHtml([entry.file ?? "", entry.line === undefined ? "" : `:${String(entry.line)}`].filter(Boolean).join(""))}  </strong>`;
            return `<div>${where}${escapeHtml(entry.message)}</div>`;
          })
          .join("\n")
      : escapeHtml(fallbackMessage.length > 0 ? fallbackMessage : "PPTX UI build failed.");
  return `<!doctype html>
<html lang="en">
<head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"/><title>PPTX UI preview — build failed</title>
<style data-pptx-ui-preview>
:root{color-scheme:dark}
body{margin:0;min-height:100dvh;display:grid;place-items:center;padding:32px;background:radial-gradient(120% 95%,#15202e 0%,#0b0f14 54%,#06090d 100%);font:13px/1.6 ui-sans-serif,system-ui,Arial,sans-serif;color:#dbe7f3}
.pptx-ui-shell{width:min(880px,100%)}
#pptx-ui-bar{display:flex;align-items:center;gap:12px;margin-bottom:22px;padding:9px 16px;border-radius:12px;border:1px solid #ffffff1f;background:#0c121af2;font-size:12px;color:#dbe7f3}
.pptx-ui-badge{flex:none;border:1px solid #ffffff24;border-radius:999px;padding:3px 8px;background:#172536;color:#9cc4ea;font-size:10px;font-weight:700;letter-spacing:.09em;text-transform:uppercase}
#pptx-ui-pill{border-radius:999px;padding:2px 10px;border:1px solid #914047;background:#3a142166;color:#ff8790;font-weight:600;text-decoration:none}
#pptx-ui-build-error{margin:0;max-height:60dvh;overflow:auto;padding:20px 22px;border:1px solid #ffffff1a;border-radius:14px;background:#0c121ae6;box-shadow:0 26px 90px rgba(0,0,0,.66);white-space:pre-wrap;font:12.5px/1.65 ui-monospace,SFMono-Regular,Menlo,monospace;color:#eef4fa}
#pptx-ui-build-error strong{color:#ffb3ba}
</style></head>
<body>
<div class="pptx-ui-shell">
<header id="pptx-ui-bar" data-pptx-ui-workbench><span class="pptx-ui-badge">PPTX UI</span><strong style="margin-right:auto">Build failed</strong><a id="pptx-ui-pill" href="/diagnostics.json">${entries.length} issue${entries.length === 1 ? "" : "s"}</a></header>
<pre id="pptx-ui-build-error">${body}</pre>
</div>
<script>
const events = new EventSource("/events");
const reload = () => { events.close(); location.reload(); };
events.addEventListener("built", reload);
events.addEventListener("ready", (event) => {
  if (JSON.parse(event.data).generation > 0) reload();
});
</script>
</body>
</html>`;
}
