import { test } from "node:test";
import assert from "node:assert/strict";
import zlib from "node:zlib";
import { build } from "esbuild";
import { unzipSync, strFromU8 } from "fflate";

const load = async (name) => {
  const bundle = await build({
    entryPoints: [name + ".ts"],
    bundle: true,
    format: "esm",
    platform: "node",
    write: false,
  });
  return import("data:text/javascript;base64," + Buffer.from(bundle.outputFiles[0].contents).toString("base64"));
};

const core = await load("core");
const docxExport = await load("docx-export");
const htmlExport = await load("html-export");

// Builds a real, valid PNG (solid color) so image embedding is exercised
// end to end, not mocked.
function makePng(width, height, rgb) {
  const crcTable = [];
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[n] = c >>> 0;
  }
  const crc32 = (buf) => {
    let c = 0xffffffff;
    for (const b of buf) c = crcTable[(c ^ b) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const chunk = (type, data) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length);
    const body = Buffer.concat([Buffer.from(type, "ascii"), data]);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(crc32(body));
    return Buffer.concat([len, body, crc]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 2; // truecolor
  const row = Buffer.alloc(1 + width * 3);
  for (let x = 0; x < width; x++) {
    row[1 + x * 3] = rgb[0];
    row[1 + x * 3 + 1] = rgb[1];
    row[1 + x * 3 + 2] = rgb[2];
  }
  const raw = Buffer.concat(Array.from({ length: height }, () => row));
  return new Uint8Array(
    Buffer.concat([
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      chunk("IHDR", ihdr),
      chunk("IDAT", zlib.deflateSync(raw)),
      chunk("IEND", Buffer.alloc(0)),
    ]),
  );
}

const ALPHA = `---
tags: [fixture]
---
# Alpha

Alpha links to [[Beta]] and to an [external site](https://example.com), with **bold** and *italic* text.

![[logo.png]]

| Metric | Value |
| ------ | ----: |
| Speed  | 42    |

\`\`\`ts
const answer = 42;
\`\`\`

See [[sub/Gamma#Details]] for more, and [[Missing Note]] which does not exist.

![[gone.png]]
`;

const BETA = `Beta has no top heading, so its title comes from the file name.

Back to [Alpha](Alpha.md) with a Markdown link.

> A quoted line with [[Alpha]] inside.

- [ ] an open task
- [x] a finished task
`;

const GAMMA = `# Gamma

Intro paragraph in a subfolder, linking back to [[Alpha]].

## Details

The details section other notes point at. Jump to [[#Details]] works too.
`;

function fixtureVault() {
  return {
    notes: [
      { path: "sub/Gamma.md", content: GAMMA },
      { path: "Beta.md", content: BETA },
      { path: "Alpha.md", content: ALPHA },
    ],
    attachments: ["logo.png", "notes.txt"],
    imageData: new Map([["logo.png", makePng(8, 8, [200, 30, 30])]]),
  };
}

test("preflight: order, skips, missing images, broken links", () => {
  const p = core.prepareExport(fixtureVault(), "", "Vault Export");
  assert.deepEqual(p.notes.map((n) => n.path), ["Alpha.md", "Beta.md", "sub/Gamma.md"]);
  assert.equal(p.notes[0].title, "Alpha");
  assert.equal(p.notes[1].title, "Beta"); // from file name, no H1 present
  assert.deepEqual(p.skippedFiles, ["notes.txt"]);
  assert.deepEqual(p.missingImages, [{ notePath: "Alpha.md", src: "gone.png" }]);
  assert.deepEqual(p.brokenLinks, [{ notePath: "Alpha.md", target: "Missing Note" }]);
  assert.equal(p.outsideLinks, 0);
});

test("folder selection: only that folder, outside links counted", () => {
  const p = core.prepareExport(fixtureVault(), "sub", "Sub Export");
  assert.deepEqual(p.notes.map((n) => n.path), ["sub/Gamma.md"]);
  assert.equal(p.outsideLinks, 1); // Gamma -> Alpha
  assert.deepEqual(p.skippedFiles, []);
});

test("image size parsing reads real PNG dimensions", () => {
  assert.deepEqual(core.imageSize(makePng(8, 6, [0, 0, 0])), { width: 8, height: 6 });
  assert.equal(core.imageSize(new Uint8Array([1, 2, 3])), null);
});

test("docx: combined document with bookmarks, internal links, image, table, code", async () => {
  const p = core.prepareExport(fixtureVault(), "", "Vault Export");
  const buf = await docxExport.buildDocxBuffer(p, new Date("2026-11-27T00:00:00Z"));
  const files = unzipSync(buf);
  const xml = strFromU8(files["word/document.xml"]);
  const beta = p.notes.find((n) => n.path === "Beta.md");
  const gamma = p.notes.find((n) => n.path === "sub/Gamma.md");
  // Note titles and body text are present.
  assert.ok(xml.includes("Alpha"), "Alpha title");
  assert.ok(xml.includes("Beta"), "Beta title");
  assert.ok(xml.includes("The details section other notes point at"), "Gamma body");
  // A bookmark exists for Beta and internal hyperlinks point at it.
  assert.ok(xml.includes(`w:name="${beta.anchor}"`), "Beta bookmarkStart");
  assert.ok(xml.includes(`w:anchor="${beta.anchor}"`), "internal hyperlink to Beta");
  // Heading link target: Gamma's Details heading got its own bookmark.
  const detailsAnchor = [...xml.matchAll(/w:name="([^"]+)"/g)].map((m) => m[1]).find((a) => a.startsWith(gamma.anchor + "_h_"));
  assert.ok(detailsAnchor, "Gamma heading bookmark exists");
  assert.ok(xml.includes(`w:anchor="${detailsAnchor}"`), "internal hyperlink to Gamma heading");
  // The embedded image became a media part.
  assert.ok(Object.keys(files).some((k) => k.startsWith("word/media/")), "embedded image part");
  // Table cell text and code block text survive.
  assert.ok(xml.includes("Metric") && xml.includes("Speed"), "table content");
  assert.ok(xml.includes("const answer = 42;"), "code block content");
});

test("html: one file with resolved anchors and embedded image", () => {
  const p = core.prepareExport(fixtureVault(), "", "Vault Export");
  const html = htmlExport.buildHtml(p, new Date("2026-11-27T00:00:00Z"));
  const beta = p.notes.find((n) => n.path === "Beta.md");
  const gamma = p.notes.find((n) => n.path === "sub/Gamma.md");
  assert.ok(html.includes(`id="${beta.htmlId}"`), "Beta section id");
  assert.ok(html.includes(`href="#${beta.htmlId}"`), "link to Beta resolves to an anchor");
  assert.ok(html.includes(`href="#${gamma.htmlId}--details"`), "heading link resolves to an anchor");
  assert.ok(html.includes("data:image/png;base64,"), "image embedded as data URI");
  assert.ok(html.includes('class="broken-link"'), "broken link is marked, not silently dropped");
  assert.ok(html.includes("Missing Note"), "broken link text is preserved");
  assert.ok(html.includes('class="missing-image"'), "missing image is reported inline");
  assert.ok(html.includes("<table>") && html.includes("<pre>"), "table and code render as elements");
  assert.ok(!html.includes("tags: [fixture]"), "frontmatter is stripped");
});
