import { Canvas, loadImage } from "../packages/pptx-ui/node_modules/skia-canvas/lib/index.js";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { writeFileSync } from "node:fs";
import { score } from "./score.mjs";
process.chdir(import.meta.dirname);
const slides = await Promise.all(
  [
    "example",
    "data-deck-charts",
    "title-deck-divider",
    "metrics-deck-quarterly",
    "timeline-deck-pipeline",
    "quote-deck-pull-two",
    "data-deck-table",
    "../brand/icon",
  ].map((n) => loadImage("../docs/images/readme/" + n + ".png")),
);
const canvas = new Canvas(1920, 1080),
  c = canvas.getContext("2d");
const mint = "#61edd2",
  white = "#fafafa",
  black = "#090a0c";
const clamp = (x) => Math.max(0, Math.min(1, x)),
  out = (x) => 1 - (1 - clamp(x)) ** 4;
const ease = (x) => {
  x = clamp(x);
  return x * x * x * (10 + x * (-15 + 6 * x));
};
function group(x, y, s, r, fn) {
  c.save();
  c.translate(x, y);
  c.scale(s, s);
  c.rotate(r);
  fn();
  c.restore();
}
function box(x, y, w, h, r, color, line = 0) {
  c.beginPath();
  c.roundRect(x, y, w, h, r);
  if (line) {
    c.lineWidth = line;
    c.strokeStyle = color;
    c.stroke();
  } else {
    c.fillStyle = color;
    c.fill();
  }
}
function type(str, x, y, size, color = white, align = "center", mono = false) {
  c.font = mono ? size + "px Menlo" : "bold " + size + "px Helvetica Neue";
  c.letterSpacing = (mono ? 0 : -size * 0.045) + "px";
  c.textAlign = align;
  c.fillStyle = color;
  c.fillText(str, x, y);
  return c.measureText(str).width;
}
function card(i, x, y, w, r = 0) {
  group(x, y, w / 840, r, () => {
    box(-423, -239, 846, 478, 14, "#ffffff25");
    c.drawImage(slides[i], -420, -236.25, 840, 472.5);
  });
}
function logo(x, y, w) {
  c.drawImage(slides[7], x - w / 2, y - w / 2, w, w);
}
function scene(t) {
  const a = (start, d = 0.6) => out((t - start) / d),
    e = (start, d = 0.6) => ease((t - start) / d);
  c.reset();
  box(0, 0, 1920, 1080, 0, black);
  let g = c.createRadialGradient(0, 0, 0, 0, 0, 1050);
  g.addColorStop(0, "#124e48");
  g.addColorStop(1, black);
  group(960 + 420 * Math.sin(t * 1.05), 600 + 320 * Math.cos(t * 1.5), 1, 0, () => box(-1060, -1060, 2120, 2120, 0, g));
  if (t < 3.1) {
    const go = e(2.38, 0.7);
    for (let i = 0; i < 6; i++) {
      let p = (i * Math.PI) / 3 + 0.22 * t - 0.35;
      card(
        i + 1,
        960 + (1030 + 800 * go) * Math.cos(p),
        540 + (643 + 600 * go) * Math.sin(p),
        515 + 65 * Math.sin(p),
        0.19 * Math.sin(p * 2) + 0.06 * t,
      );
    }
    group(960, 540 - 950 * go, 0.96 + 0.032 * t, 0, () => {
      logo(0, -246, 116);
      type("Write slides", 0, 10 + 105 * (1 - a(-0.16)), 175);
      c.globalAlpha = a(0.35);
      type("in React.", 0, 185 + 120 * (1 - a(0.35)), 175, mint);
    });
  }
  if (t >= 2.65 && t < 9.25) {
    const turn = e(6.65, 0.85),
      zoom = e(8.45, 0.8);
    group(480 - 1080 * turn, 540 + 880 * (1 - a(2.65, 0.75)), 1, 0, () => {
      box(-400, -344, 800, 688, 28, "#101216");
      box(-400, -344, 800, 688, 28, "#394244", 2);
      type("deck.tsx", -344, -275, 29, "#a2abaa", "left", true);
      box(-400, -240, 800, 2, 0, "#282d31");
      const lines = [
        "<Slide>",
        '  <Text role="title">',
        "    Every mix grew better",
        "    under cover.",
        "  </Text>",
        "  <Table header",
        "    columns={columns}",
        "    rows={rows} />",
        "</Slide>",
      ];
      lines.forEach((line, i) => {
        let n = clamp((t - 3 - i * 0.239) / 0.29),
          x = -345,
          y = -162 + i * 54;
        for (let word of line
          .slice(0, Math.ceil(n * line.length))
          .split(/([<>/]|Text|Table|Slide|"title"|rows|columns)/)) {
          x += type(
            word,
            x,
            y,
            36,
            /^(Text|Table|Slide)$/.test(word)
              ? mint
              : /title/.test(word)
                ? "#f5ca87"
                : /[<>/]/.test(word)
                  ? "#829099"
                  : white,
            "left",
            true,
          );
        }
        if (n > 0 && n < 1) box(x, y - 33, 3, 39, 0, mint);
      });
    });
    const w = 866 + 214 * turn + 640 * zoom;
    group(
      1420 - 460 * turn,
      540 + 82 * turn + 32 * zoom + 870 * (1 - a(2.87, 0.75)),
      w / 840,
      0.052 * (1 - a(3.1)),
      () => {
        card(0, 0, 0, 840);
        box(-390, -110, 780, 50, 0, "rgba(255,255,255," + (1 - a(3.98, 0.58)) + ")");
        for (let i = 0; i < 4; i++)
          box(-390, -43 + i * 35, 780, 35, 0, "rgba(255,255,255," + (1 - a(4.77 + i * 0.18)) + ")");
      },
    );
    if (turn) {
      c.globalAlpha = turn * (1 - zoom);
      type("Export to PowerPoint.", 960, 232, 100);
      type("deck.pptx", 960, 1015, 37, mint, "center", true);
      c.globalAlpha = 1;
    }
  }
  if (t >= 8.45 && t < 13.7) {
    const enter = e(8.45, 0.8),
      close = e(9.7, 0.85),
      leave = e(12.7, 0.84);
    if (t >= 9.25 || leave) {
      c.save();
      c.beginPath();
      c.rect(0, 174 - 1500 * leave, 1920, 1300);
      c.clip();
      group(960 - 430 * close, 654 - 82 * close - 1500 * leave, 1720 / 840 + 1.15 * close, 0, () => {
        card(0, 0, 0, 840);
        if (t > 10.43) {
          box(128, -9, 251, 35, 1, "#169b87", 1.6);
          box(349, -3, 23, 24, 1, t < 11.1 ? "#b8d9ff" : "white");
          if (t >= 11.1) type(t < 11.32 ? "8" : "82", 369, 13, 14, "#141418", "right", true);
          else type("74", 369, 13, 14, "#141418", "right", true);
          if (t < 12.52 && Math.floor(t * 4) % 2 === 0) box(370, 0, 0.75, 17, 0, "#172121");
        }
      });
      c.restore();
    }
    c.globalAlpha = enter;
    type("Edit any cell.", 960, 145 - 400 * leave, 102, mint);
    c.globalAlpha = 1;
    if (t > 9.51 && t < 11) {
      const m = e(9.51, 0.95);
      group(1830 - 155 * m, 980 - 376 * m, 1 - 0.19 * Math.sin(Math.PI * clamp((t - 10.38) / 0.22)), 0, () => {
        c.globalAlpha = 1 - e(10.65, 0.28);
        c.beginPath();
        c.moveTo(0, 0);
        for (const [x, y] of [
          [5, 63],
          [21, 47],
          [34, 75],
          [48, 68],
          [34, 41],
          [56, 40],
        ])
          c.lineTo(x, y);
        c.closePath();
        c.strokeStyle = "white";
        c.lineWidth = 6;
        c.stroke();
        c.fillStyle = black;
        c.fill();
      });
    }
  }
  if (t >= 12.95 && t < 17.7) {
    const end = e(16.55, 0.93);
    for (let row of [-1, 1])
      for (let i = -2; i <= 2; i++) {
        let x = 960 + i * 708 + row * (t - 15) * 152;
        card(
          (i + 2 + (row + 1) * 1.5) % 7,
          x,
          540 + row * (440 + 720 * (1 - a(13.02 + 0.085 * (i + 2), 0.96)) + 780 * end),
          676,
          0.024 * row,
        );
      }
    group(960, 540 + 340 * (1 - a(13.3, 0.8)), 1 + 0.017 * (t - 14), 0, () => {
      c.globalAlpha = a(13.35) * (1 - e(16.55, 0.52));
      type("Reuse components.", 0, -16, 135);
      type("Build whole decks.", 0, 121, 135, mint);
    });
  }
  if (t >= 16.85) {
    group(960, 540 + 120 * (1 - a(16.85)), 0.88 + 0.12 * a(16.85, 0.82), 0, () => {
      c.globalAlpha = a(16.85);
      logo(0, -219, 194);
      c.globalAlpha = a(17.08);
      type("PPTX UI", 0, 94 + 62 * (1 - a(17.08)), 205);
      c.globalAlpha = a(17.4);
      type("github.com/bernaferrari/pptx-ui", 0, 238, 43, mint, "center", true);
    });
  }
}
if (process.argv[2] === "proof") {
  const sheet = new Canvas(1440, 1080),
    ctx = sheet.getContext("2d");
  [0.3, 1.65, 3.9, 6.1, 8, 9.5, 10.55, 12, 13.8, 15.5, 17.25, 19].forEach((t, i) => {
    scene(t);
    ctx.drawImage(canvas, (i % 3) * 480, Math.floor(i / 3) * 270, 480, 270);
  });
  writeFileSync("proof.jpg", sheet.toBufferSync("jpg"));
} else {
  writeFileSync("track.f32", score());
  const ff = spawn(
    "ffmpeg",
    "-loglevel error -y -f rawvideo -pix_fmt rgba -s 1920x1080 -r 30 -i pipe:0 -f f32le -ar 48000 -ac 2 -i track.f32 -c:v libx264 -preset fast -crf 16 -pix_fmt yuv420p -c:a aac -b:a 256k -movflags +faststart PPTX-UI.mp4".split(
      " ",
    ),
    { stdio: ["pipe", "inherit", "inherit"] },
  );
  for (let f = 0; f < 600; f++) {
    scene(f / 30);
    if (!ff.stdin.write(canvas.toBufferSync("raw"))) await once(ff.stdin, "drain");
  }
  ff.stdin.end();
  if ((await once(ff, "close"))[0]) throw Error("encode failed");
}
