/** Compiled slides are 960x540pt (16:9). */
const SLIDE_WIDTH = 960;
const SLIDE_HEIGHT = 540;

const snapshotHead = `<!doctype html><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:; base-uri 'none'; form-action 'none'">
<style>
*{box-sizing:border-box}body{margin:0;overflow:hidden}.slide{position:absolute;inset:0;overflow:hidden}
.node-text>span:first-child{width:100%}.rich-line{display:block;position:relative;white-space:pre}.rich-marker{position:absolute;top:0;text-align:right}.rich-line a{color:inherit}
.node-table table{width:100%;height:100%;border-collapse:collapse}
.node-table th,.node-table td{padding:7px 12px;vertical-align:middle;overflow:hidden;text-overflow:ellipsis}
.node-table th{letter-spacing:.02em}.debug-label{display:none}.node-chart{background:transparent}
</style>`;

export function SnapshotStage({ html, accessible = false }: { html: string; accessible?: boolean }) {
  return (
    <div
      className="gallery-snapshot"
      aria-hidden={accessible ? undefined : true}
      data-slide-width={SLIDE_WIDTH}
      data-slide-height={SLIDE_HEIGHT}
    >
      <iframe
        className="gallery-snapshot-scale"
        title="Slide preview"
        sandbox=""
        tabIndex={accessible ? undefined : -1}
        width={SLIDE_WIDTH}
        height={SLIDE_HEIGHT}
        srcDoc={snapshotHead + html}
      />
    </div>
  );
}
