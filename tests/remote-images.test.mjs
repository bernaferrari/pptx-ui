import test from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import sharp from "sharp";
import { readImageSource, setRemoteImageFetcher } from "@pptx-ui/core/image-files";
import { Deck, Image, Slide, compilePresentation, renderToPptx } from "pptx-ui/export";

const options = { layout: "static", text: "heuristic" };
const png = await sharp({ create: { width: 8, height: 4, channels: 3, background: "#336699" } })
  .png()
  .toBuffer();
const pin = `sha256-${createHash("sha256").update(png).digest("base64")}`;

/** Serve `png` for every URL and record what was requested. */
function fakeNetwork(respond = () => new Response(png, { headers: { "content-type": "image/png" } })) {
  const requested = [];
  const previous = setRemoteImageFetcher(async (url) => {
    requested.push(url.href);
    return respond(url);
  });
  return { requested, restore: () => setRemoteImageFetcher(previous) };
}

const photoDeck = (src, integrity) =>
  Deck({
    children: Slide({
      children: Image({
        id: "photo",
        src,
        alt: "Photo",
        ...(integrity === undefined ? {} : { integrity }),
        style: { width: 200, height: 100 },
      }),
    }),
  });

test("remote images are refused unless the build allows their host", async () => {
  const network = fakeNetwork();
  try {
    await assert.rejects(
      renderToPptx(photoDeck("https://images.example.com/a.png"), options),
      /host images\.example\.com is not allowed.*remoteImages: \{ allow: \["images\.example\.com"\] \}/u,
    );
    assert.deepEqual(network.requested, [], "nothing is fetched without a policy");
  } finally {
    network.restore();
  }
});

test("an allowed host is fetched once and embedded natively", async () => {
  const network = fakeNetwork();
  try {
    const result = await renderToPptx(photoDeck("https://images.example.com/b.png", pin), {
      ...options,
      remoteImages: { allow: ["*.example.com"] },
    });
    assert.ok(result.bytes.byteLength > 0);
    assert.deepEqual(network.requested, ["https://images.example.com/b.png"]);
  } finally {
    network.restore();
  }
});

test("wildcards match subdomains only, not look-alike hosts", async () => {
  const network = fakeNetwork();
  const policy = { remoteImages: { allow: ["*.example.com"] } };
  try {
    await assert.rejects(readImageSource(".", "https://example.com.evil.test/c.png", policy), /not allowed/u);
    await assert.rejects(readImageSource(".", "https://badexample.com/c.png", policy), /not allowed/u);
    await assert.rejects(readImageSource(".", "https://example.com/c.png", policy), /not allowed/u);
  } finally {
    network.restore();
  }
});

test("integrity pins fail the build when the bytes change", async () => {
  const network = fakeNetwork();
  try {
    await assert.rejects(
      readImageSource(".", "https://images.example.com/d.png", {
        remoteImages: { allow: ["images.example.com"] },
        integrity: "sha256-AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA=",
      }),
      new RegExp(`does not match its integrity pin \\(got ${pin.replace(/[+/]/gu, "\\$&")}\\)`, "u"),
    );
  } finally {
    network.restore();
  }
});

test("redirects, non-images and oversized bodies are refused", async () => {
  const policy = { remoteImages: { allow: ["images.example.com"] } };
  let network = fakeNetwork(
    () => new Response(null, { status: 302, headers: { location: "https://elsewhere.test/" } }),
  );
  try {
    await assert.rejects(readImageSource(".", "https://images.example.com/e.png", policy), /redirects/u);
  } finally {
    network.restore();
  }
  network = fakeNetwork(() => new Response("<html>not an image</html>"));
  try {
    await assert.rejects(readImageSource(".", "https://images.example.com/f.png", policy), /is not a PNG/u);
  } finally {
    network.restore();
  }
  network = fakeNetwork(() => new Response(png, { headers: { "content-length": String(30 * 1024 * 1024) } }));
  try {
    await assert.rejects(readImageSource(".", "https://images.example.com/g.png", policy), /safety limit/u);
  } finally {
    network.restore();
  }
});

test("the default fetcher refuses hosts that resolve to private addresses", async () => {
  await assert.rejects(
    readImageSource(".", "https://localhost/h.png", { remoteImages: { allow: ["localhost"] } }),
    /private or local address/u,
  );
});

test("lint flags http images as errors and unpinned https images as info", async () => {
  const insecure = await compilePresentation(photoDeck("http://images.example.com/i.png"), options);
  assert.equal(insecure.diagnostics.find((d) => d.code === "asset/insecure-image-url")?.severity, "error");
  const unpinned = await compilePresentation(photoDeck("https://images.example.com/j.png"), options);
  assert.equal(unpinned.diagnostics.find((d) => d.code === "asset/remote-image-unpinned")?.severity, "info");
  const pinned = await compilePresentation(photoDeck("https://images.example.com/k.png", pin), options);
  assert.equal(
    pinned.diagnostics.find((d) => d.code === "asset/remote-image-unpinned"),
    undefined,
  );
});
