// HTML rendering: consumes a PreparedExport from core.ts and produces ONE
// self-contained HTML file. Images are embedded as data URIs, wikilinks
// become in-page anchors, and the stylesheet is written for print: this file
// is the v1 PDF path (open it, print, save as PDF). No external requests.

import type { PreparedExport, PreparedNote, RBlock, RInline, RListBlock } from "./core";

export function esc(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function inlinesHtml(inlines: RInline[]): string {
  let out = "";
  for (const n of inlines) {
    switch (n.t) {
      case "text":
        out += esc(n.s);
        break;
      case "code":
        out += `<code>${esc(n.s)}</code>`;
        break;
      case "bold":
        out += `<strong>${inlinesHtml(n.c)}</strong>`;
        break;
      case "italic":
        out += `<em>${inlinesHtml(n.c)}</em>`;
        break;
      case "strike":
        out += `<del>${inlinesHtml(n.c)}</del>`;
        break;
      case "highlight":
        out += `<mark>${inlinesHtml(n.c)}</mark>`;
        break;
      case "break":
        out += "<br>";
        break;
      case "link":
        out += `<a href="${esc(n.href)}">${inlinesHtml(n.c)}</a>`;
        break;
      case "inlink":
        out += `<a href="#${esc(n.htmlId)}">${inlinesHtml(n.c)}</a>`;
        break;
      case "broken":
        out += `<span class="broken-link">${inlinesHtml(n.c)}</span>`;
        break;
      case "img": {
        const b64 = Buffer.from(n.data).toString("base64");
        out += `<img src="data:${n.mime};base64,${b64}" alt="${esc(n.alt)}" width="${n.width}" height="${n.height}">`;
        break;
      }
      case "missingimg":
        out += `<span class="missing-image">[image not found: ${esc(n.alt || n.src)}]</span>`;
        break;
    }
  }
  return out;
}

function listHtml(block: RListBlock): string {
  const tag = block.ordered ? "ol" : "ul";
  const items = block.items
    .map((item) => {
      const box = item.checked === null ? "" : item.checked ? "☑ " : "☐ ";
      return `<li>${box}${inlinesHtml(item.c)}${item.sub ? listHtml(item.sub) : ""}</li>`;
    })
    .join("\n");
  return `<${tag}>\n${items}\n</${tag}>`;
}

function blocksHtml(blocks: RBlock[]): string {
  const out: string[] = [];
  for (const b of blocks) {
    switch (b.t) {
      case "heading": {
        out.push(`<h${b.level} id="${esc(b.htmlId)}">${inlinesHtml(b.c)}</h${b.level}>`);
        break;
      }
      case "para":
        out.push(`<p>${inlinesHtml(b.c)}</p>`);
        break;
      case "code":
        out.push(`<pre><code>${esc(b.s)}</code></pre>`);
        break;
      case "list":
        out.push(listHtml(b));
        break;
      case "quote":
        out.push(`<blockquote>${blocksHtml(b.blocks)}</blockquote>`);
        break;
      case "table": {
        const head = b.header.map((cell) => `<th>${inlinesHtml(cell)}</th>`).join("");
        const body = b.rows
          .map((row) => `<tr>${b.header.map((_, ci) => `<td>${inlinesHtml(row[ci] ?? [])}</td>`).join("")}</tr>`)
          .join("\n");
        out.push(`<table><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table>`);
        break;
      }
      case "hr":
        out.push("<hr>");
        break;
      case "html":
        out.push(b.s);
        break;
    }
  }
  return out.join("\n");
}

function noteHtml(note: PreparedNote): string {
  const body = note.blocks[0]?.t === "heading" && note.blocks[0].level === 1 ? note.blocks.slice(1) : note.blocks;
  return `<section class="note" id="${esc(note.htmlId)}">
<h1>${esc(note.title)}</h1>
${blocksHtml(body)}
</section>`;
}

const CSS = `
:root { color-scheme: light; }
body { font-family: Georgia, "Times New Roman", serif; line-height: 1.55; color: #1a1a1a; max-width: 44rem; margin: 2rem auto; padding: 0 1rem; }
h1, h2, h3, h4, h5, h6 { font-family: -apple-system, "Segoe UI", Helvetica, Arial, sans-serif; line-height: 1.25; }
a { color: #0b5394; }
code { font-family: "SF Mono", Consolas, Menlo, monospace; font-size: 0.88em; background: #f0f0f0; padding: 0.1em 0.3em; border-radius: 3px; }
pre { background: #f5f5f5; padding: 0.75rem 1rem; border-radius: 6px; overflow-x: auto; }
pre code { background: none; padding: 0; }
table { border-collapse: collapse; margin: 1em 0; }
th, td { border: 1px solid #bbb; padding: 0.35em 0.6em; text-align: left; }
th { background: #f2f2f2; }
blockquote { border-left: 3px solid #bbb; margin-left: 0; padding-left: 1rem; color: #444; }
img { max-width: 100%; height: auto; }
.broken-link { color: #999; text-decoration: line-through dotted; }
.missing-image { color: #a33; font-style: italic; }
nav.toc { border: 1px solid #ddd; border-radius: 6px; padding: 1rem 1.5rem; margin: 1.5rem 0; }
nav.toc ul { margin: 0.25em 0; }
.export-meta { color: #666; font-style: italic; }
@media print {
  body { margin: 0; max-width: none; }
  section.note { break-before: page; }
  nav.toc { break-after: page; }
  a { color: inherit; text-decoration: none; }
  pre, table, blockquote { break-inside: avoid; }
}
`;

export function buildHtml(prepared: PreparedExport, date: Date): string {
  const tocItems = prepared.notes
    .map((n) => `<li style="margin-left:${n.depth * 1.25}rem"><a href="#${esc(n.htmlId)}">${esc(n.title)}</a></li>`)
    .join("\n");
  const sections = prepared.notes.map(noteHtml).join("\n");
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>${esc(prepared.title)}</title>
<style>${CSS}</style>
</head>
<body>
<header>
<h1>${esc(prepared.title)}</h1>
<p class="export-meta">Exported from Obsidian with One-Click Vault Export · ${prepared.notes.length} notes · ${date.toISOString().slice(0, 10)}</p>
</header>
<nav class="toc">
<h2>Contents</h2>
<ul>
${tocItems}
</ul>
</nav>
<main>
${sections}
</main>
</body>
</html>
`;
}
