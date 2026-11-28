import { App, Modal, Notice, Plugin, Setting, TFile, TFolder } from "obsidian";
import { Packer } from "docx";
import { prepareExport, collectImageRefs, isImagePath, type PreparedExport, type VaultData } from "./core";
import { parseMarkdown } from "./markdown";
import { buildDocument } from "./docx-export";
import { buildHtml } from "./html-export";

type Format = "docx" | "html";

function folderOf(path: string): string {
  const idx = path.lastIndexOf("/");
  return idx >= 0 ? path.slice(0, idx) : "";
}

function baseName(path: string): string {
  return path.split("/").pop() ?? path;
}

export default class VaultExportPlugin extends Plugin {
  async onload() {
    this.addRibbonIcon("download", "Export vault or folder", () => new ExportModal(this.app, this, "").open());
    this.addCommand({
      id: "export-vault-or-folder",
      name: "Export folder or vault to DOCX / HTML",
      callback: () => new ExportModal(this.app, this, "").open(),
    });
    this.registerEvent(
      this.app.workspace.on("file-menu", (menu, file) => {
        if (file instanceof TFolder) {
          menu.addItem((item) =>
            item
              .setTitle("Export this folder (DOCX / HTML)")
              .setIcon("download")
              .onClick(() => new ExportModal(this.app, this, file.path).open()),
          );
        }
      }),
    );
  }

  // Builds the VaultData core.ts needs: every note path (for the link index),
  // the selected notes' contents, every attachment path, and the bytes of the
  // images the selected notes actually reference (plus images living inside
  // the selected folder).
  async gather(folder: string): Promise<VaultData> {
    const mdFiles = this.app.vault.getMarkdownFiles();
    const allFiles = this.app.vault.getFiles();
    const inScope = (p: string) => folder === "" || p === folder || p.startsWith(folder + "/");
    const contents = new Map<string, string>();
    const refNames = new Set<string>();
    for (const f of mdFiles) {
      if (!inScope(f.path)) continue;
      const text = await this.app.vault.cachedRead(f);
      contents.set(f.path, text);
      for (const ref of collectImageRefs(parseMarkdown(text).blocks)) {
        refNames.add(baseName(ref).toLowerCase());
      }
    }
    const imageData = new Map<string, Uint8Array>();
    for (const f of allFiles) {
      if (f.extension === "md") continue;
      if (!isImagePath(f.path)) continue;
      if (inScope(f.path) || refNames.has(f.name.toLowerCase())) {
        imageData.set(f.path, new Uint8Array(await this.app.vault.readBinary(f)));
      }
    }
    return {
      notes: mdFiles.map((f) => ({ path: f.path, content: contents.get(f.path) ?? "" })),
      attachments: allFiles.filter((f) => f.extension !== "md").map((f) => f.path),
      imageData,
    };
  }

  async runExport(folder: string, format: Format, onStatus: (s: string) => void): Promise<{ outPath: string; prepared: PreparedExport }> {
    onStatus("Reading notes and resolving links...");
    const data = await this.gather(folder);
    const title = folder === "" ? "Vault Export" : `${baseName(folder)} Export`;
    const prepared = prepareExport(data, folder, title);
    const date = new Date();
    let outPath = `${title}.${format}`;
    if (this.app.vault.getAbstractFileByPath(outPath)) {
      outPath = `${title} ${date.toISOString().replace(/[:.]/g, "-")}.${format}`;
    }
    if (format === "docx") {
      onStatus(`Building DOCX from ${prepared.notes.length} notes...`);
      const blob = await Packer.toBlob(buildDocument(prepared, date));
      await this.app.vault.createBinary(outPath, await blob.arrayBuffer());
    } else {
      onStatus(`Building HTML from ${prepared.notes.length} notes...`);
      await this.app.vault.create(outPath, buildHtml(prepared, date));
    }
    return { outPath, prepared };
  }
}

class ExportModal extends Modal {
  private folder: string;
  private format: Format = "docx";
  private preflightEl: HTMLElement | null = null;
  private statusEl: HTMLElement | null = null;
  private exportBtn: HTMLButtonElement | null = null;
  private prepared: PreparedExport | null = null;

  constructor(app: App, private plugin: VaultExportPlugin, folder: string) {
    super(app);
    this.folder = folder;
  }

  async onOpen() {
    const { contentEl } = this;
    contentEl.addClass("vault-export-modal");
    contentEl.createEl("h2", { text: "Export to one file" });
    contentEl.createEl("p", {
      text: "Pick a folder (or the whole vault) and a format. Notes are combined into a single document with a table of contents, backlinks become working internal links, and images are embedded. No Pandoc, no LaTeX, nothing to install.",
    });

    const folders = ["", ...this.app.vault.getAllLoadedFiles().filter((f): f is TFolder => f instanceof TFolder && f.path !== "/").map((f) => f.path).sort()];
    new Setting(contentEl)
      .setName("What to export")
      .addDropdown((d) => {
        for (const f of folders) d.addOption(f, f === "" ? "Whole vault" : f);
        d.setValue(this.folder);
        d.onChange(async (v) => {
          this.folder = v;
          await this.refreshPreflight();
        });
      });

    new Setting(contentEl)
      .setName("Format")
      .addDropdown((d) => {
        d.addOption("docx", "DOCX (Word document)");
        d.addOption("html", "HTML (print to PDF from your browser)");
        d.setValue(this.format);
        d.onChange((v) => (this.format = v as Format));
      });

    this.preflightEl = contentEl.createDiv({ cls: "ve-preflight" });
    this.statusEl = contentEl.createDiv({ cls: "ve-status" });

    const actions = contentEl.createDiv({ cls: "ve-actions" });
    const cancel = actions.createEl("button", { text: "Cancel" });
    cancel.addEventListener("click", () => this.close());
    this.exportBtn = actions.createEl("button", { text: "Export", cls: "mod-cta" });
    this.exportBtn.addEventListener("click", () => void this.doExport());

    await this.refreshPreflight();
  }

  private async refreshPreflight() {
    if (!this.preflightEl) return;
    this.preflightEl.setText("Scanning...");
    const data = await this.plugin.gather(this.folder);
    const title = this.folder === "" ? "Vault Export" : `${baseName(this.folder)} Export`;
    this.prepared = prepareExport(data, this.folder, title);
    const p = this.prepared;
    const el = this.preflightEl;
    el.empty();
    el.createEl("div", { text: `${p.notes.length} notes will be combined, in folder order.` });
    const list = (heading: string, items: string[]) => {
      if (!items.length) return;
      el.createEl("div", { text: heading });
      const ul = el.createEl("ul");
      for (const item of items.slice(0, 12)) ul.createEl("li", { text: item });
      if (items.length > 12) ul.createEl("li", { text: `and ${items.length - 12} more` });
    };
    list("Skipped (not Markdown):", p.skippedFiles);
    list("Images that will be missing:", p.missingImages.map((m) => `${m.src} (in ${m.notePath})`));
    list("Links that point nowhere:", p.brokenLinks.map((b) => `${b.target} (in ${b.notePath})`));
    if (p.outsideLinks > 0) {
      el.createEl("div", { text: `${p.outsideLinks} link(s) point to notes outside this export and will appear as plain text.` });
    }
    if (!p.skippedFiles.length && !p.missingImages.length && !p.brokenLinks.length) {
      el.createEl("div", { text: "Nothing will be skipped. No missing images, no broken links." });
    }
  }

  private async doExport() {
    if (!this.exportBtn || !this.statusEl) return;
    this.exportBtn.disabled = true;
    try {
      const { outPath, prepared } = await this.plugin.runExport(this.folder, this.format, (s) => {
        if (this.statusEl) this.statusEl.setText(s);
      });
      this.statusEl.setText(`Done: ${outPath}`);
      new Notice(
        `Exported ${prepared.notes.length} notes to ${outPath}` +
          (prepared.missingImages.length ? ` · ${prepared.missingImages.length} missing image(s)` : "") +
          (prepared.brokenLinks.length ? ` · ${prepared.brokenLinks.length} broken link(s)` : ""),
        8000,
      );
    } catch (err) {
      this.statusEl.setText(`Export failed: ${err instanceof Error ? err.message : String(err)}`);
      this.exportBtn.disabled = false;
    }
  }

  onClose() {
    this.contentEl.empty();
  }
}
