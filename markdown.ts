// A small, dependency-free Markdown parser covering the constructs Obsidian
// notes actually use: ATX headings, paragraphs, emphasis, inline code, links,
// wikilinks, embeds, images, lists (incl. task lists), blockquotes, fenced
// code, pipe tables and horizontal rules. It produces a plain AST that the
// exporters and the link resolver share. It is deliberately not a full
// CommonMark implementation; anything it does not understand is preserved as
// paragraph text rather than dropped.

export type Inline =
  | { t: "text"; s: string }
  | { t: "bold"; c: Inline[] }
  | { t: "italic"; c: Inline[] }
  | { t: "strike"; c: Inline[] }
  | { t: "highlight"; c: Inline[] }
  | { t: "code"; s: string }
  | { t: "link"; href: string; c: Inline[] }
  | { t: "wikilink"; target: string; heading: string | null; c: Inline[] }
  | { t: "image"; src: string; alt: string }
  | { t: "embed"; src: string; alt: string }
  | { t: "break" };

export interface ListItem {
  c: Inline[];
  checked: boolean | null;
  sub: ListBlock | null;
}
export interface ListBlock {
  t: "list";
  ordered: boolean;
  items: ListItem[];
}

export type Block =
  | { t: "heading"; level: number; c: Inline[]; text: string }
  | { t: "para"; c: Inline[] }
  | { t: "code"; lang: string; s: string }
  | ListBlock
  | { t: "quote"; blocks: Block[] }
  | { t: "table"; header: Inline[][]; rows: Inline[][][]; align: (string | null)[] }
  | { t: "hr" }
  | { t: "html"; s: string };

export function inlineText(inlines: Inline[]): string {
  let out = "";
  for (const n of inlines) {
    switch (n.t) {
      case "text":
      case "code":
        out += n.s;
        break;
      case "image":
      case "embed":
        out += n.alt;
        break;
      case "break":
        out += " ";
        break;
      default:
        out += inlineText(n.c);
    }
  }
  return out;
}

function splitWikiTarget(inner: string): { target: string; heading: string | null; label: string | null } {
  const pipe = inner.indexOf("|");
  const main = pipe >= 0 ? inner.slice(0, pipe) : inner;
  const label = pipe >= 0 ? inner.slice(pipe + 1) : null;
  const hash = main.indexOf("#");
  if (hash >= 0) return { target: main.slice(0, hash).trim(), heading: main.slice(hash + 1).trim(), label };
  return { target: main.trim(), heading: null, label };
}

// Parses [label](href) or ![label](href) starting at src[start] === "[" or "!".
// Returns the node and the index just past the closing ")", or null.
function parseMdLink(src: string, start: number, image: boolean): { node: Inline; end: number } | null {
  const labelStart = start + (image ? 2 : 1);
  let depth = 0;
  let j = labelStart;
  for (; j < src.length; j++) {
    if (src[j] === "[") depth++;
    else if (src[j] === "]") {
      if (depth === 0) break;
      depth--;
    }
  }
  if (j >= src.length || src[j + 1] !== "(") return null;
  let pdepth = 0;
  let k = j + 2;
  for (; k < src.length; k++) {
    if (src[k] === "(") pdepth++;
    else if (src[k] === ")") {
      if (pdepth === 0) break;
      pdepth--;
    }
  }
  if (k >= src.length) return null;
  const label = src.slice(labelStart, j);
  let href = src.slice(j + 2, k).trim();
  const titleMatch = /^(\S+)\s+"[^"]*"$/.exec(href);
  if (titleMatch) href = titleMatch[1];
  if (href.startsWith("<") && href.endsWith(">")) href = href.slice(1, -1);
  if (image) return { node: { t: "image", src: href, alt: label }, end: k + 1 };
  return { node: { t: "link", href, c: parseInlines(label) }, end: k + 1 };
}

export function parseInlines(src: string): Inline[] {
  const out: Inline[] = [];
  let buf = "";
  const flush = () => {
    if (buf) {
      out.push({ t: "text", s: buf });
      buf = "";
    }
  };
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (ch === "\\" && i + 1 < src.length && /[\\`*_[\]()#+\-.!|~=>]/.test(src[i + 1])) {
      buf += src[i + 1];
      i += 2;
      continue;
    }
    if (ch === "`") {
      const m = /^(`+)([\s\S]*?)\1/.exec(src.slice(i));
      if (m) {
        flush();
        out.push({ t: "code", s: m[2] });
        i += m[0].length;
        continue;
      }
    }
    if (src.startsWith("![[", i)) {
      const end = src.indexOf("]]", i + 3);
      if (end > i) {
        const { target, label } = splitWikiTarget(src.slice(i + 3, end));
        flush();
        out.push({ t: "embed", src: target, alt: label ?? target.split("/").pop() ?? target });
        i = end + 2;
        continue;
      }
    }
    if (src.startsWith("[[", i)) {
      const end = src.indexOf("]]", i + 2);
      if (end > i) {
        const { target, heading, label } = splitWikiTarget(src.slice(i + 2, end));
        flush();
        const display = label ?? (heading ? `${target.split("/").pop()} > ${heading}` : target.split("/").pop() ?? target);
        out.push({ t: "wikilink", target, heading, c: [{ t: "text", s: display }] });
        i = end + 2;
        continue;
      }
    }
    if (ch === "!" && src[i + 1] === "[") {
      const parsed = parseMdLink(src, i, true);
      if (parsed) {
        flush();
        out.push(parsed.node);
        i = parsed.end;
        continue;
      }
    }
    if (ch === "[") {
      const parsed = parseMdLink(src, i, false);
      if (parsed) {
        flush();
        out.push(parsed.node);
        i = parsed.end;
        continue;
      }
    }
    if (ch === "<") {
      const m = /^<(https?:\/\/[^>\s]+)>/.exec(src.slice(i));
      if (m) {
        flush();
        out.push({ t: "link", href: m[1], c: [{ t: "text", s: m[1] }] });
        i += m[0].length;
        continue;
      }
    }
    const marks: { mark: string; type: "bold" | "strike" | "highlight" | "italic" }[] = [
      { mark: "**", type: "bold" },
      { mark: "__", type: "bold" },
      { mark: "~~", type: "strike" },
      { mark: "==", type: "highlight" },
      { mark: "*", type: "italic" },
    ];
    let consumed = false;
    for (const { mark, type } of marks) {
      if (src.startsWith(mark, i)) {
        const close = src.indexOf(mark, i + mark.length);
        if (close > i + mark.length) {
          flush();
          out.push({ t: type, c: parseInlines(src.slice(i + mark.length, close)) } as Inline);
          i = close + mark.length;
          consumed = true;
          break;
        }
      }
    }
    if (consumed) continue;
    if (ch === "_" && (i === 0 || /[\s(\[{]/.test(src[i - 1]))) {
      const close = src.indexOf("_", i + 1);
      if (close > i + 1 && (close + 1 >= src.length || /[\s)\]}.,;:!?]/.test(src[close + 1]))) {
        flush();
        out.push({ t: "italic", c: parseInlines(src.slice(i + 1, close)) });
        i = close + 1;
        continue;
      }
    }
    buf += ch;
    i++;
  }
  flush();
  return out;
}

const LIST_RE = /^(\s*)([-*+]|\d{1,9}[.)])\s+(.*)$/;
const HEADING_RE = /^(#{1,6})\s+(.*?)\s*#*\s*$/;
const HR_RE = /^\s{0,3}(-{3,}|\*{3,}|_{3,})\s*$/;

function isTableSeparator(line: string): boolean {
  return /^\s*\|?[\s:|-]+\|?\s*$/.test(line) && line.includes("-") && line.includes("|");
}

function splitTableRow(line: string): string[] {
  let s = line.trim();
  if (s.startsWith("|")) s = s.slice(1);
  if (s.endsWith("|") && !s.endsWith("\\|")) s = s.slice(0, -1);
  return s.split(/(?<!\\)\|/).map((c) => c.replace(/\\\|/g, "|").trim());
}

function parseList(lines: string[], start: number): { block: ListBlock; next: number } {
  interface RawItem { indent: number; ordered: boolean; text: string; checked: boolean | null }
  const raw: RawItem[] = [];
  let i = start;
  while (i < lines.length) {
    const m = LIST_RE.exec(lines[i]);
    if (m) {
      let text = m[3];
      let checked: boolean | null = null;
      const task = /^\[([ xX])\]\s+/.exec(text);
      if (task) {
        checked = task[1].toLowerCase() === "x";
        text = text.slice(task[0].length);
      }
      raw.push({ indent: m[1].replace(/\t/g, "    ").length, ordered: /\d/.test(m[2][0]), text, checked });
      i++;
      continue;
    }
    // Indented continuation of the previous item.
    if (raw.length && /^\s{2,}\S/.test(lines[i]) && lines[i].trim() !== "") {
      raw[raw.length - 1].text += " " + lines[i].trim();
      i++;
      continue;
    }
    break;
  }
  const build = (items: RawItem[], baseIndent: number): ListBlock => {
    const block: ListBlock = { t: "list", ordered: items[0]?.ordered ?? false, items: [] };
    let idx = 0;
    while (idx < items.length) {
      const item = items[idx];
      const children: RawItem[] = [];
      let j = idx + 1;
      while (j < items.length && items[j].indent > baseIndent) {
        children.push(items[j]);
        j++;
      }
      block.items.push({
        c: parseInlines(item.text),
        checked: item.checked,
        sub: children.length ? build(children, children[0].indent) : null,
      });
      idx = j;
    }
    return block;
  };
  return { block: build(raw, raw[0]?.indent ?? 0), next: i };
}

export function parseMarkdown(content: string): { blocks: Block[]; frontmatter: boolean } {
  let text = content.replace(/\r\n/g, "\n");
  let frontmatter = false;
  if (text.startsWith("---\n")) {
    const end = text.indexOf("\n---", 4);
    if (end > 0) {
      text = text.slice(end + 4).replace(/^\n+/, "");
      frontmatter = true;
    }
  }
  const lines = text.split("\n");
  const blocks: Block[] = [];
  let i = 0;
  while (i < lines.length) {
    const line = lines[i];
    if (line.trim() === "") {
      i++;
      continue;
    }
    const fence = /^```(\S*)\s*$/.exec(line) || /^~~~(\S*)\s*$/.exec(line);
    if (fence) {
      const marker = line.trimStart().startsWith("~~~") ? "~~~" : "```";
      const body: string[] = [];
      i++;
      while (i < lines.length && !lines[i].trimStart().startsWith(marker)) {
        body.push(lines[i]);
        i++;
      }
      i++; // closing fence
      blocks.push({ t: "code", lang: fence[1] ?? "", s: body.join("\n") });
      continue;
    }
    const heading = HEADING_RE.exec(line);
    if (heading) {
      const c = parseInlines(heading[2]);
      blocks.push({ t: "heading", level: heading[1].length, c, text: inlineText(c) });
      i++;
      continue;
    }
    if (HR_RE.test(line)) {
      blocks.push({ t: "hr" });
      i++;
      continue;
    }
    if (line.includes("|") && i + 1 < lines.length && isTableSeparator(lines[i + 1])) {
      const headerCells = splitTableRow(line);
      const aligns = splitTableRow(lines[i + 1]).map((c) => {
        const t = c.trim();
        if (t.startsWith(":") && t.endsWith(":")) return "center";
        if (t.endsWith(":")) return "right";
        if (t.startsWith(":")) return "left";
        return null;
      });
      const rows: Inline[][][] = [];
      i += 2;
      while (i < lines.length && lines[i].includes("|") && lines[i].trim() !== "") {
        rows.push(splitTableRow(lines[i]).map((cell) => parseInlines(cell)));
        i++;
      }
      blocks.push({ t: "table", header: headerCells.map((cell) => parseInlines(cell)), rows, align: aligns });
      continue;
    }
    if (/^\s*>/.test(line)) {
      const inner: string[] = [];
      while (i < lines.length && /^\s*>/.test(lines[i])) {
        inner.push(lines[i].replace(/^\s*>\s?/, ""));
        i++;
      }
      blocks.push({ t: "quote", blocks: parseMarkdown(inner.join("\n")).blocks });
      continue;
    }
    if (LIST_RE.test(line)) {
      const { block, next } = parseList(lines, i);
      blocks.push(block);
      i = next;
      continue;
    }
    if (/^\s*</.test(line) && /<\/?[a-zA-Z][^>]*>/.test(line)) {
      const htmlLines: string[] = [];
      while (i < lines.length && lines[i].trim() !== "") {
        htmlLines.push(lines[i]);
        i++;
      }
      blocks.push({ t: "html", s: htmlLines.join("\n") });
      continue;
    }
    // Paragraph: consume until a blank line or another block starter.
    const paraLines: string[] = [line];
    i++;
    while (i < lines.length && lines[i].trim() !== "") {
      const l = lines[i];
      if (HEADING_RE.test(l) || HR_RE.test(l) || LIST_RE.test(l) || /^\s*>/.test(l) || /^```/.test(l) || /^~~~/.test(l)) break;
      if (l.includes("|") && i + 1 < lines.length && isTableSeparator(lines[i + 1])) break;
      paraLines.push(l);
      i++;
    }
    const inlines: Inline[] = [];
    paraLines.forEach((l, idx) => {
      if (idx > 0) inlines.push(/ {2,}$/.test(paraLines[idx - 1]) ? { t: "break" } : { t: "text", s: " " });
      inlines.push(...parseInlines(l.replace(/ {2,}$/, "")));
    });
    blocks.push({ t: "para", c: inlines });
  }
  return { blocks, frontmatter };
}
