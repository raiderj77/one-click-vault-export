// Export preparation: turns raw vault data into a resolved, ordered document
// model. Pure TypeScript with no Obsidian imports, so it runs (and is tested)
// headlessly. The renderers in docx-export.ts and html-export.ts consume the
// PreparedExport produced here and contain no resolution logic of their own.

import { parseMarkdown, inlineText, type Block, type Inline, type ListBlock } from "./markdown";

export interface NoteInput {
  path: string; // vault-relative, "/" separated, ends in .md
  content: string;
}
export interface VaultData {
  notes: NoteInput[]; // every Markdown file in the vault (the link index needs all of them)
  attachments: string[]; // every non-Markdown file path in the vault
  imageData: Map<string, Uint8Array>; // bytes for image attachments, keyed by path
}

export type RInline =
  | { t: "text"; s: string }
  | { t: "bold"; c: RInline[] }
  | { t: "italic"; c: RInline[] }
  | { t: "strike"; c: RInline[] }
  | { t: "highlight"; c: RInline[] }
  | { t: "code"; s: string }
  | { t: "link"; href: string; c: RInline[] }
  | { t: "inlink"; anchor: string; htmlId: string; c: RInline[] }
  | { t: "broken"; c: RInline[] }
  | { t: "img"; data: Uint8Array; mime: string; alt: string; width: number; height: number }
  | { t: "missingimg"; alt: string; src: string }
  | { t: "break" };

export interface RListItem {
  c: RInline[];
  checked: boolean | null;
  sub: RListBlock | null;
}
export interface RListBlock {
  t: "list";
  ordered: boolean;
  items: RListItem[];
}

export type RBlock =
  | { t: "heading"; level: number; c: RInline[]; text: string; anchor: string; htmlId: string }
  | { t: "para"; c: RInline[] }
  | { t: "code"; lang: string; s: string }
  | RListBlock
  | { t: "quote"; blocks: RBlock[] }
  | { t: "table"; header: RInline[][]; rows: RInline[][][]; align: (string | null)[] }
  | { t: "hr" }
  | { t: "html"; s: string };

export interface PreparedNote {
  path: string;
  title: string;
  depth: number; // folder depth below the export root, for TOC indentation
  anchor: string; // DOCX bookmark name
  htmlId: string; // HTML element id
  blocks: RBlock[];
}

export interface BrokenLink {
  notePath: string;
  target: string;
}
export interface MissingImage {
  notePath: string;
  src: string;
}

export interface PreparedExport {
  title: string;
  notes: PreparedNote[];
  skippedFiles: string[];
  missingImages: MissingImage[];
  brokenLinks: BrokenLink[];
  outsideLinks: number; // links to notes outside the selection, rendered as plain text
}

export function slugify(text: string): string {
  const s = text
    .toLowerCase()
    .normalize("NFKD")
    .replace(/[̀-ͯ]/g, "")
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
  return s || "x";
}

export function noteTitle(path: string, blocks: Block[]): string {
  for (const b of blocks) {
    if (b.t === "heading" && b.level === 1 && b.text.trim()) return b.text.trim();
  }
  const base = path.split("/").pop() ?? path;
  return base.replace(/\.md$/i, "");
}

// Reads pixel dimensions from PNG, GIF, JPEG or WebP headers. Returns null
// when the format or header is not recognized.
export function imageSize(data: Uint8Array): { width: number; height: number } | null {
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (data.length >= 24 && data[0] === 0x89 && data[1] === 0x50 && data[2] === 0x4e && data[3] === 0x47) {
    return { width: dv.getUint32(16), height: dv.getUint32(20) };
  }
  if (data.length >= 10 && data[0] === 0x47 && data[1] === 0x49 && data[2] === 0x46) {
    return { width: dv.getUint16(6, true), height: dv.getUint16(8, true) };
  }
  if (data.length >= 4 && data[0] === 0xff && data[1] === 0xd8) {
    let off = 2;
    while (off + 9 < data.length) {
      if (data[off] !== 0xff) return null;
      const marker = data[off + 1];
      const len = dv.getUint16(off + 2);
      if (marker >= 0xc0 && marker <= 0xc3) {
        return { width: dv.getUint16(off + 7), height: dv.getUint16(off + 5) };
      }
      off += 2 + len;
    }
    return null;
  }
  if (
    data.length >= 30 &&
    data[0] === 0x52 && data[1] === 0x49 && data[2] === 0x46 && data[3] === 0x46 &&
    data[8] === 0x57 && data[9] === 0x45 && data[10] === 0x42 && data[11] === 0x50 &&
    data[12] === 0x56 && data[13] === 0x50 && data[14] === 0x38 && data[15] === 0x58
  ) {
    const w = data[24] | (data[25] << 8) | (data[26] << 16);
    const h = data[27] | (data[28] << 8) | (data[29] << 16);
    return { width: w + 1, height: h + 1 };
  }
  return null;
}

export function mimeForPath(path: string): string {
  const ext = path.split(".").pop()?.toLowerCase() ?? "";
  switch (ext) {
    case "png": return "image/png";
    case "jpg":
    case "jpeg": return "image/jpeg";
    case "gif": return "image/gif";
    case "webp": return "image/webp";
    case "svg": return "image/svg+xml";
    case "bmp": return "image/bmp";
    case "avif": return "image/avif";
    default: return "application/octet-stream";
  }
}

export function isImagePath(path: string): boolean {
  return mimeForPath(path).startsWith("image/");
}

function normalizePath(p: string): string {
  const parts: string[] = [];
  for (const seg of p.split("/")) {
    if (seg === "" || seg === ".") continue;
    if (seg === "..") parts.pop();
    else parts.push(seg);
  }
  return parts.join("/");
}

function comparePaths(a: string, b: string): number {
  const as = a.split("/");
  const bs = b.split("/");
  for (let i = 0; i < Math.max(as.length, bs.length); i++) {
    if (as[i] === undefined) return -1;
    if (bs[i] === undefined) return 1;
    const c = as[i].localeCompare(bs[i], undefined, { sensitivity: "base" });
    if (c !== 0) return c;
  }
  return 0;
}

interface Index {
  noteByPath: Map<string, NoteInput>;
  noteByLowerPath: Map<string, NoteInput>;
  noteByName: Map<string, NoteInput>;
  attachmentByPath: Map<string, string>;
  attachmentByLowerPath: Map<string, string>;
  attachmentByName: Map<string, string>;
}

function buildIndex(vault: VaultData): Index {
  const idx: Index = {
    noteByPath: new Map(),
    noteByLowerPath: new Map(),
    noteByName: new Map(),
    attachmentByPath: new Map(),
    attachmentByLowerPath: new Map(),
    attachmentByName: new Map(),
  };
  const sorted = [...vault.notes].sort((a, b) => comparePaths(a.path, b.path));
  for (const n of sorted) {
    idx.noteByPath.set(n.path, n);
    if (!idx.noteByLowerPath.has(n.path.toLowerCase())) idx.noteByLowerPath.set(n.path.toLowerCase(), n);
    const name = (n.path.split("/").pop() ?? n.path).replace(/\.md$/i, "").toLowerCase();
    if (!idx.noteByName.has(name)) idx.noteByName.set(name, n);
  }
  for (const p of vault.attachments) {
    idx.attachmentByPath.set(p, p);
    if (!idx.attachmentByLowerPath.has(p.toLowerCase())) idx.attachmentByLowerPath.set(p.toLowerCase(), p);
    const name = (p.split("/").pop() ?? p).toLowerCase();
    if (!idx.attachmentByName.has(name)) idx.attachmentByName.set(name, p);
  }
  return idx;
}

function resolveNote(idx: Index, rawTarget: string, fromPath: string): NoteInput | null {
  let target = decodeURIComponent(rawTarget.trim());
  if (!target) return null;
  if (!/\.md$/i.test(target)) target += ".md";
  const candidates = [
    target,
    normalizePath(`${fromPath.split("/").slice(0, -1).join("/")}/${target}`),
  ];
  for (const c of candidates) {
    const hit = idx.noteByPath.get(c) ?? idx.noteByLowerPath.get(c.toLowerCase());
    if (hit) return hit;
  }
  const name = (target.split("/").pop() ?? target).replace(/\.md$/i, "").toLowerCase();
  return idx.noteByName.get(name) ?? null;
}

function resolveAttachment(idx: Index, rawSrc: string, fromPath: string): string | null {
  const src = decodeURIComponent(rawSrc.trim());
  if (!src) return null;
  const fromDir = fromPath.split("/").slice(0, -1).join("/");
  const candidates = [src, normalizePath(`${fromDir}/${src}`)];
  for (const c of candidates) {
    const hit = idx.attachmentByPath.get(c) ?? idx.attachmentByLowerPath.get(c.toLowerCase());
    if (hit) return hit;
  }
  const name = (src.split("/").pop() ?? src).toLowerCase();
  return idx.attachmentByName.get(name) ?? null;
}

export function collectImageRefs(blocks: Block[]): string[] {
  const refs: string[] = [];
  const walkInlines = (inlines: Inline[]) => {
    for (const n of inlines) {
      if (n.t === "image" || n.t === "embed") refs.push(n.src);
      else if ("c" in n && Array.isArray(n.c)) walkInlines(n.c);
    }
  };
  const walkBlocks = (bs: Block[]) => {
    for (const b of bs) {
      if (b.t === "para" || b.t === "heading") walkInlines(b.c);
      else if (b.t === "quote") walkBlocks(b.blocks);
      else if (b.t === "list") for (const it of b.items) { walkInlines(it.c); if (it.sub) walkBlocks([it.sub]); }
      else if (b.t === "table") {
        b.header.forEach(walkInlines);
        b.rows.forEach((r) => r.forEach(walkInlines));
      }
    }
  };
  walkBlocks(blocks);
  return refs;
}

interface Ctx {
  idx: Index;
  vault: VaultData;
  included: Set<string>; // paths of notes in the selection
  anchors: Map<string, string>; // note path -> DOCX bookmark
  htmlIds: Map<string, string>; // note path -> HTML id
  headingAnchors: Map<string, Map<string, { anchor: string; htmlId: string }>>; // note path -> heading text lower -> ids
  report: { missingImages: MissingImage[]; brokenLinks: BrokenLink[]; outsideLinks: number };
  currentNote: string;
}

function uniqueName(registry: Map<string, number>, base: string): string {
  const n = (registry.get(base) ?? 0) + 1;
  registry.set(base, n);
  return n === 1 ? base : `${base}-${n}`;
}

export function prepareExport(vault: VaultData, folder: string, title: string): PreparedExport {
  const root = folder.replace(/^\/+|\/+$/g, "");
  const inScope = (p: string) => root === "" || p === root || p.startsWith(root + "/");
  const selected = vault.notes.filter((n) => inScope(n.path)).sort((a, b) => comparePaths(a.path, b.path));
  const skippedFiles = vault.attachments.filter((p) => inScope(p) && !isImagePath(p)).sort(comparePaths);

  const idx = buildIndex(vault);
  const ctx: Ctx = {
    idx,
    vault,
    included: new Set(selected.map((n) => n.path)),
    anchors: new Map(),
    htmlIds: new Map(),
    headingAnchors: new Map(),
    report: { missingImages: [], brokenLinks: [], outsideLinks: 0 },
    currentNote: "",
  };

  // First pass: parse, title, and register note + heading anchors.
  const parsed = new Map<string, Block[]>();
  const anchorRegistry = new Map<string, number>();
  for (const note of selected) {
    const { blocks } = parseMarkdown(note.content);
    parsed.set(note.path, blocks);
    const noteAnchor = "n_" + uniqueName(anchorRegistry, slugify(note.path.replace(/\.md$/i, "")).slice(0, 30));
    ctx.anchors.set(note.path, noteAnchor);
    ctx.htmlIds.set(note.path, slugify(note.path.replace(/\.md$/i, "")));
    const headings = new Map<string, { anchor: string; htmlId: string }>();
    blocks.forEach((b, bi) => {
      if (b.t === "heading") {
        const key = b.text.trim().toLowerCase();
        if (!headings.has(key)) {
          // A leading H1 becomes the note's title heading in the output (the
          // renderers drop the duplicate block), so its anchor is the note's.
          if (bi === 0 && b.level === 1) {
            headings.set(key, { anchor: noteAnchor, htmlId: ctx.htmlIds.get(note.path) ?? "" });
          } else {
            headings.set(key, {
              anchor: noteAnchor + "_h_" + uniqueName(anchorRegistry, slugify(b.text).slice(0, 16)),
              htmlId: ctx.htmlIds.get(note.path) + "--" + slugify(b.text),
            });
          }
        }
      }
    });
    ctx.headingAnchors.set(note.path, headings);
  }

  const resolveInlines = (inlines: Inline[]): RInline[] => inlines.map(resolveInline);
  const resolveInline = (n: Inline): RInline => {
    switch (n.t) {
      case "text": return { t: "text", s: n.s };
      case "code": return { t: "code", s: n.s };
      case "break": return { t: "break" };
      case "bold": return { t: "bold", c: resolveInlines(n.c) };
      case "italic": return { t: "italic", c: resolveInlines(n.c) };
      case "strike": return { t: "strike", c: resolveInlines(n.c) };
      case "highlight": return { t: "highlight", c: resolveInlines(n.c) };
      case "link": {
        if (/\.md(#|$)/i.test(n.href) || /\.md$/i.test(n.href)) {
          const [p, h] = n.href.split("#");
          return linkToNote(p, h ?? null, resolveInlines(n.c), n.href);
        }
        return { t: "link", href: n.href, c: resolveInlines(n.c) };
      }
      case "wikilink":
        return linkToNote(n.target, n.heading, resolveInlines(n.c), n.target + (n.heading ? `#${n.heading}` : ""));
      case "image":
        return resolveImage(n.src, n.alt);
      case "embed":
        if (isImagePath(n.src) || resolveAttachment(ctx.idx, n.src, ctx.currentNote)) return resolveImage(n.src, n.alt);
        return linkToNote(n.src, null, [{ t: "text", s: n.alt }], n.src);
    }
  };
  const linkToNote = (target: string, heading: string | null, display: RInline[], raw: string): RInline => {
    if (target === "") {
      // Same-note heading link: [[#Heading]]
      const h = heading ? ctx.headingAnchors.get(ctx.currentNote)?.get(heading.trim().toLowerCase()) : undefined;
      if (h) return { t: "inlink", anchor: h.anchor, htmlId: h.htmlId, c: display };
      ctx.report.brokenLinks.push({ notePath: ctx.currentNote, target: raw });
      return { t: "broken", c: display };
    }
    const hit = resolveNote(ctx.idx, target, ctx.currentNote);
    if (!hit) {
      ctx.report.brokenLinks.push({ notePath: ctx.currentNote, target: raw });
      return { t: "broken", c: display };
    }
    if (!ctx.included.has(hit.path)) {
      ctx.report.outsideLinks++;
      return { t: "broken", c: display };
    }
    if (heading) {
      const h = ctx.headingAnchors.get(hit.path)?.get(heading.trim().toLowerCase());
      if (h) return { t: "inlink", anchor: h.anchor, htmlId: h.htmlId, c: display };
      ctx.report.brokenLinks.push({ notePath: ctx.currentNote, target: raw });
      return { t: "broken", c: display };
    }
    return {
      t: "inlink",
      anchor: ctx.anchors.get(hit.path) ?? "",
      htmlId: ctx.htmlIds.get(hit.path) ?? "",
      c: display,
    };
  };
  const resolveImage = (src: string, alt: string): RInline => {
    if (/^(https?:)?\/\//i.test(src) || src.startsWith("data:")) {
      return { t: "link", href: src, c: [{ t: "text", s: alt || src }] };
    }
    const path = resolveAttachment(ctx.idx, src, ctx.currentNote);
    const data = path ? ctx.vault.imageData.get(path) : undefined;
    if (!path || !data) {
      ctx.report.missingImages.push({ notePath: ctx.currentNote, src });
      return { t: "missingimg", alt, src };
    }
    const size = imageSize(data) ?? { width: 480, height: 360 };
    return { t: "img", data, mime: mimeForPath(path), alt, width: size.width, height: size.height };
  };
  const resolveBlocks = (blocks: Block[]): RBlock[] =>
    blocks.map((b): RBlock => {
      switch (b.t) {
        case "heading": {
          const h = ctx.headingAnchors.get(ctx.currentNote)?.get(b.text.trim().toLowerCase());
          return { t: "heading", level: b.level, c: resolveInlines(b.c), text: b.text, anchor: h?.anchor ?? "", htmlId: h?.htmlId ?? "" };
        }
        case "para": return { t: "para", c: resolveInlines(b.c) };
        case "code": return { t: "code", lang: b.lang, s: b.s };
        case "hr": return { t: "hr" };
        case "html": return { t: "html", s: b.s };
        case "quote": return { t: "quote", blocks: resolveBlocks(b.blocks) };
        case "table":
          return { t: "table", header: b.header.map(resolveInlines), rows: b.rows.map((r) => r.map(resolveInlines)), align: b.align };
        case "list": return resolveList(b);
      }
    });
  const resolveList = (b: ListBlock): RListBlock => ({
    t: "list",
    ordered: b.ordered,
    items: b.items.map((it) => ({ c: resolveInlines(it.c), checked: it.checked, sub: it.sub ? resolveList(it.sub) : null })),
  });

  const notes: PreparedNote[] = selected.map((note) => {
    ctx.currentNote = note.path;
    const blocks = parsed.get(note.path) ?? [];
    return {
      path: note.path,
      title: noteTitle(note.path, blocks),
      depth: root === "" ? Math.max(0, note.path.split("/").length - 1) : Math.max(0, note.path.split("/").length - root.split("/").length - 1),
      anchor: ctx.anchors.get(note.path) ?? "",
      htmlId: ctx.htmlIds.get(note.path) ?? "",
      blocks: resolveBlocks(blocks),
    };
  });

  return {
    title,
    notes,
    skippedFiles,
    missingImages: ctx.report.missingImages,
    brokenLinks: ctx.report.brokenLinks,
    outsideLinks: ctx.report.outsideLinks,
  };
}
