// DOCX rendering: consumes a PreparedExport from core.ts and builds a docx
// Document with the "docx" npm package (MIT). No Obsidian imports; callers
// serialize with Packer (toBuffer in Node, toBlob in the browser).

import {
  AlignmentType,
  Bookmark,
  BorderStyle,
  Document,
  ExternalHyperlink,
  HeadingLevel,
  ImageRun,
  InternalHyperlink,
  LevelFormat,
  Packer,
  PageBreak,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
  type ILevelsOptions,
  type ParagraphChild,
} from "docx";
import type { PreparedExport, PreparedNote, RBlock, RInline, RListBlock } from "./core";

const MAX_IMAGE_WIDTH = 620; // ~6.5in at 96dpi, inside standard margins

export function plainText(inlines: RInline[]): string {
  let out = "";
  for (const n of inlines) {
    if (n.t === "text" || n.t === "code") out += n.s;
    else if (n.t === "img") out += n.alt;
    else if (n.t === "missingimg") out += n.alt || n.src;
    else if (n.t === "break") out += " ";
    else if ("c" in n) out += plainText(n.c);
  }
  return out;
}

interface RunStyle {
  bold?: boolean;
  italics?: boolean;
  strike?: boolean;
}

function runs(inlines: RInline[], style: RunStyle = {}): ParagraphChild[] {
  const out: ParagraphChild[] = [];
  for (const n of inlines) {
    switch (n.t) {
      case "text":
        out.push(new TextRun({ text: n.s, ...style }));
        break;
      case "code":
        out.push(new TextRun({ text: n.s, font: "Consolas", size: 20, shading: { type: ShadingType.CLEAR, fill: "F0F0F0" }, ...style }));
        break;
      case "bold":
        out.push(...runs(n.c, { ...style, bold: true }));
        break;
      case "italic":
        out.push(...runs(n.c, { ...style, italics: true }));
        break;
      case "strike":
        out.push(...runs(n.c, { ...style, strike: true }));
        break;
      case "highlight":
        out.push(...runs(n.c, style).map((r) => r)); // highlight has no cheap run equivalent here; keep text
        break;
      case "break":
        out.push(new TextRun({ break: 1 }));
        break;
      case "link":
        out.push(
          new ExternalHyperlink({
            link: n.href,
            children: [new TextRun({ text: plainText(n.c) || n.href, style: "Hyperlink" })],
          }),
        );
        break;
      case "inlink":
        out.push(
          new InternalHyperlink({
            anchor: n.anchor,
            children: [new TextRun({ text: plainText(n.c), style: "Hyperlink" })],
          }),
        );
        break;
      case "broken":
        out.push(new TextRun({ text: plainText(n.c), ...style }));
        break;
      case "img": {
        const type = n.mime === "image/png" ? "png" : n.mime === "image/jpeg" ? "jpg" : n.mime === "image/gif" ? "gif" : n.mime === "image/bmp" ? "bmp" : null;
        if (!type) {
          out.push(new TextRun({ text: `[image: ${n.alt || "embedded image"}]`, italics: true }));
          break;
        }
        const scale = n.width > MAX_IMAGE_WIDTH ? MAX_IMAGE_WIDTH / n.width : 1;
        out.push(
          new ImageRun({
            type,
            data: n.data,
            transformation: { width: Math.max(1, Math.round(n.width * scale)), height: Math.max(1, Math.round(n.height * scale)) },
            altText: { title: n.alt, description: n.alt, name: n.alt || "image" },
          }),
        );
        break;
      }
      case "missingimg":
        out.push(new TextRun({ text: `[image not found: ${n.alt || n.src}]`, italics: true }));
        break;
    }
  }
  return out;
}

const HEADINGS = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];

class Builder {
  private listCounter = 0;
  numberingConfig: { reference: string; levels: ILevelsOptions[] }[] = [];

  private newListRef(ordered: boolean): string {
    const reference = `ve-list-${++this.listCounter}`;
    const levels: ILevelsOptions[] = [];
    for (let level = 0; level < 6; level++) {
      levels.push({
        level,
        format: ordered ? LevelFormat.DECIMAL : LevelFormat.BULLET,
        text: ordered ? "%1." : "•",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 360 + level * 360, hanging: 260 } } },
      });
    }
    this.numberingConfig.push({ reference, levels });
    return reference;
  }

  list(block: RListBlock, depth: number, out: (Paragraph | Table)[]) {
    const reference = this.newListRef(block.ordered);
    const walk = (items: RListBlock["items"], level: number) => {
      for (const item of items) {
        const children: ParagraphChild[] = [];
        if (item.checked !== null) children.push(new TextRun({ text: item.checked ? "☑ " : "☐ " }));
        children.push(...runs(item.c));
        out.push(new Paragraph({ numbering: { reference, level: Math.min(level, 5) }, children, spacing: { after: 40 } }));
        if (item.sub) {
          const subRef = this.newListRef(item.sub.ordered);
          const subWalk = (sub: RListBlock, lvl: number) => {
            for (const si of sub.items) {
              const sc: ParagraphChild[] = [];
              if (si.checked !== null) sc.push(new TextRun({ text: si.checked ? "☑ " : "☐ " }));
              sc.push(...runs(si.c));
              out.push(new Paragraph({ numbering: { reference: subRef, level: Math.min(lvl, 5) }, children: sc, spacing: { after: 40 } }));
              if (si.sub) subWalk(si.sub, lvl + 1);
            }
          };
          subWalk(item.sub, level + 1);
        }
      }
    };
    walk(block.items, depth);
  }

  blocks(blocks: RBlock[], inQuote = false): (Paragraph | Table)[] {
    const out: (Paragraph | Table)[] = [];
    for (const b of blocks) {
      switch (b.t) {
        case "heading": {
          const children: ParagraphChild[] = b.anchor
            ? [new Bookmark({ id: b.anchor, children: runs(b.c) })]
            : runs(b.c);
          out.push(new Paragraph({ heading: HEADINGS[Math.min(b.level, 6) - 1], children, spacing: { before: 240, after: 120 } }));
          break;
        }
        case "para":
          out.push(
            new Paragraph({
              children: runs(b.c),
              spacing: { after: 120 },
              ...(inQuote
                ? { indent: { left: 360 }, border: { left: { style: BorderStyle.SINGLE, size: 12, color: "BBBBBB", space: 8 } } }
                : {}),
            }),
          );
          break;
        case "code":
          for (const line of b.s.split("\n")) {
            out.push(
              new Paragraph({
                children: [new TextRun({ text: line === "" ? " " : line, font: "Consolas", size: 18 })],
                shading: { type: ShadingType.CLEAR, fill: "F5F5F5" },
                spacing: { after: 0, line: 240 },
              }),
            );
          }
          out.push(new Paragraph({ spacing: { after: 120 } }));
          break;
        case "list":
          this.list(b, 0, out);
          out.push(new Paragraph({ spacing: { after: 60 } }));
          break;
        case "quote":
          out.push(...this.blocks(b.blocks, true));
          break;
        case "table": {
          const cellPara = (cells: RInline[], bold: boolean) =>
            new Paragraph({ children: runs(cells, bold ? { bold: true } : {}) });
          const rows = [
            new TableRow({
              tableHeader: true,
              children: b.header.map(
                (cell) =>
                  new TableCell({
                    shading: { type: ShadingType.CLEAR, fill: "F2F2F2" },
                    children: [cellPara(cell, true)],
                  }),
              ),
            }),
            ...b.rows.map(
              (row) =>
                new TableRow({
                  children: b.header.map((_, ci) => new TableCell({ children: [cellPara(row[ci] ?? [], false)] })),
                }),
            ),
          ];
          out.push(new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE } }));
          out.push(new Paragraph({ spacing: { after: 120 } }));
          break;
        }
        case "hr":
          out.push(
            new Paragraph({
              border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "CCCCCC", space: 1 } },
              spacing: { after: 120 },
            }),
          );
          break;
        case "html": {
          const text = b.s.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
          if (text) out.push(new Paragraph({ children: [new TextRun({ text, italics: true, color: "666666" })], spacing: { after: 120 } }));
          break;
        }
      }
    }
    return out;
  }

  note(note: PreparedNote, pageBreakBefore: boolean): (Paragraph | Table)[] {
    const out: (Paragraph | Table)[] = [];
    out.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        pageBreakBefore,
        spacing: { before: 120, after: 160 },
        children: [new Bookmark({ id: note.anchor, children: [new TextRun({ text: note.title })] })],
      }),
    );
    const body = note.blocks[0]?.t === "heading" && note.blocks[0].level === 1 ? note.blocks.slice(1) : note.blocks;
    out.push(...this.blocks(body));
    return out;
  }
}

export function buildDocument(prepared: PreparedExport, date: Date): Document {
  const builder = new Builder();
  const children: (Paragraph | Table)[] = [];
  children.push(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun({ text: prepared.title })] }));
  children.push(
    new Paragraph({
      children: [
        new TextRun({
          text: `Exported from Obsidian with One-Click Vault Export · ${prepared.notes.length} notes · ${date.toISOString().slice(0, 10)}`,
          italics: true,
          color: "666666",
        }),
      ],
      spacing: { after: 240 },
    }),
  );
  children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: "Contents" })] }));
  for (const note of prepared.notes) {
    children.push(
      new Paragraph({
        children: [
          new InternalHyperlink({
            anchor: note.anchor,
            children: [new TextRun({ text: note.title, style: "Hyperlink" })],
          }),
        ],
        indent: { left: note.depth * 240 },
        spacing: { after: 40 },
      }),
    );
  }
  children.push(new Paragraph({ children: [new PageBreak()] }));
  prepared.notes.forEach((note, i) => {
    children.push(...builder.note(note, i > 0));
  });
  return new Document({
    creator: "One-Click Vault Export",
    title: prepared.title,
    numbering: { config: builder.numberingConfig },
    styles: { default: { document: { run: { font: "Calibri", size: 22 } } } },
    sections: [{ children }],
  });
}

export async function buildDocxBuffer(prepared: PreparedExport, date: Date): Promise<Buffer> {
  return Packer.toBuffer(buildDocument(prepared, date));
}
