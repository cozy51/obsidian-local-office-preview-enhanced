// Inline previews of Office files embedded in notes (![[file.xlsx]], ![[file.docx]], ...).
//
// Kept as an independent module: it only talks to the rest of the plugin through the
// OfficeEmbedHost interface, so the original "Local Office Preview" code base can be synced
// without touching this file.
//
// The Office file is converted to PDF by the host (cached outside the vault) and rendered
// with Obsidian's bundled pdf.js. Conversion is lazy: it starts only when the embed scrolls
// into view, and pages are rendered only while they are visible, so long notes stay smooth.
import { App, Component, loadPdfJs, Plugin, TFile } from "obsidian";
import { t } from "./i18n";

export const EMBED_EXTENSIONS = ["xlsx", "xlsm", "xls", "docx", "doc", "pptx", "ppt", "ppsx", "pps"];

export interface OfficeEmbedHost {
  app: App;
  extensions: string[];
  /** Default embed height in pixels (plugin setting). */
  getEmbedHeight(): number;
  /** Converts the file to PDF (cached) and returns the absolute PDF path. */
  convertToPdf(file: TFile, force: boolean, onSlow?: () => void, onQueued?: () => void): Promise<string>;
  readPdf(pdfPath: string): Promise<Uint8Array>;
  openFile(file: TFile, newLeaf: boolean): void;
  openWithDefaultApp(file: TFile): void;
}

interface EmbedContext {
  app: App;
  containerEl: HTMLElement;
  linktext?: string;
  sourcePath?: string;
  displayMode?: boolean;
}

interface EmbedRegistry {
  registerExtension(extension: string, creator: (ctx: EmbedContext, file: TFile, subpath: string) => Component): void;
  unregisterExtension(extension: string): void;
  isExtensionRegistered?(extension: string): boolean;
}

// Minimal pdf.js surface used here (pdf.js 3.x - 5.x).
interface PdfViewport {
  width: number;
  height: number;
}
interface PdfPage {
  getViewport(options: { scale: number }): PdfViewport;
  render(options: Record<string, unknown>): { promise: Promise<void>; cancel(): void };
  cleanup?(): void;
}
interface PdfDocument {
  numPages: number;
  getPage(pageNumber: number): Promise<PdfPage>;
  destroy(): Promise<void> | void;
}
interface PdfJsLib {
  getDocument(source: Record<string, unknown>): { promise: Promise<PdfDocument>; destroy?(): void };
}

const ZOOM_STEPS = [0.25, 0.33, 0.5, 0.67, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];
const MIN_EMBED_HEIGHT = 120;
const MAX_EMBED_HEIGHT = 4000;
const PAGE_GAP = 8;

/** Registers the inline preview for each extension; returns the extensions actually registered. */
export function registerOfficeEmbeds(plugin: Plugin, host: OfficeEmbedHost): string[] {
  const registry = (host.app as unknown as { embedRegistry?: EmbedRegistry }).embedRegistry;
  if (!registry || typeof registry.registerExtension !== "function") {
    console.warn("[local-office-preview-enhanced] This Obsidian version has no embed registry; inline previews are disabled.");
    return [];
  }
  const registered: string[] = [];
  for (const extension of host.extensions) {
    try {
      registry.registerExtension(extension, (ctx, file, subpath) => new OfficeEmbed(host, ctx, file, subpath));
      registered.push(extension);
    } catch (error) {
      // Another plugin (e.g. the original Local Office Preview) may already embed this type.
      console.warn(`[local-office-preview-enhanced] Could not register the inline preview for .${extension}.`, error);
    }
  }
  plugin.register(() => {
    for (const extension of registered) {
      try {
        registry.unregisterExtension(extension);
      } catch {
        // ignore
      }
    }
  });
  return registered;
}

/** Parses "#height=400&page=2" style subpaths and a numeric "|400" alias. */
export function parseEmbedOptions(subpath: string, alt: string | null): { height: number | null; page: number | null } {
  let height: number | null = null;
  let page: number | null = null;
  if (subpath && subpath.startsWith("#")) {
    const params = new URLSearchParams(subpath.slice(1));
    const h = Number.parseInt(params.get("height") ?? "", 10);
    if (Number.isFinite(h) && h > 0) height = h;
    const p = Number.parseInt(params.get("page") ?? "", 10);
    if (Number.isFinite(p) && p > 0) page = p;
  }
  if (height === null && alt) {
    const match = /^\s*(\d+)\s*(?:x\s*(\d+))?\s*$/.exec(alt);
    if (match) height = Number.parseInt(match[2] ?? match[1], 10);
  }
  if (height !== null) height = Math.min(MAX_EMBED_HEIGHT, Math.max(MIN_EMBED_HEIGHT, height));
  return { height, page };
}

type ZoomMode = { kind: "fit" } | { kind: "scale"; scale: number };

interface PageSlot {
  el: HTMLElement;
  canvas: HTMLCanvasElement | null;
  renderedScale: number;
  rendering: { cancel(): void } | null;
  visible: boolean;
  baseWidth: number;
  baseHeight: number;
  sizeKnown: boolean;
}

export class OfficeEmbed extends Component {
  private host: OfficeEmbedHost;
  private app: App;
  private containerEl: HTMLElement;
  private file: TFile;
  private subpath: string;
  private rootEl: HTMLElement;
  private bodyEl: HTMLElement;
  private statusEl: HTMLElement;
  private pagesEl: HTMLElement;
  private pageInput: HTMLInputElement;
  private pageCountEl: HTMLElement;
  private zoomLabel: HTMLElement;
  private toggleButton: HTMLButtonElement;
  private navButtons: HTMLButtonElement[] = [];
  private collapsed = false;
  private started = false;
  private loadToken = 0;
  private visibilityObserver: IntersectionObserver | null = null;
  private pageObserver: IntersectionObserver | null = null;
  private resizeObserver: ResizeObserver | null = null;
  private pdf: PdfDocument | null = null;
  private pages: PageSlot[] = [];
  private zoom: ZoomMode = { kind: "fit" };
  private currentPage = 1;
  private initialPage: number | null;
  private lastWidth = 0;
  private scrollFrame = 0;

  constructor(host: OfficeEmbedHost, ctx: EmbedContext, file: TFile, subpath: string) {
    super();
    this.host = host;
    this.app = ctx.app;
    this.containerEl = ctx.containerEl;
    this.file = file;
    this.subpath = subpath || "";

    const options = parseEmbedOptions(this.subpath, this.containerEl.getAttribute("alt"));
    this.initialPage = options.page;
    const height = options.height ?? clampHeight(host.getEmbedHeight());

    // "interactive-child" lets clicks reach the embed in live preview instead of moving the
    // editor cursor into the link (same class as Obsidian's own interactive embeds).
    this.containerEl.addClass("local-office-embed-container", "interactive-child");
    this.rootEl = this.containerEl.createDiv({ cls: "local-office-embed" });
    this.rootEl.setAttr("data-extension", file.extension);
    const app = getEmbedAppType(file.extension);
    this.rootEl.setAttr("data-app", app);

    const header = this.rootEl.createDiv({ cls: "local-office-embed-header" });
    this.toggleButton = this.button(header, "▾", t("embedCollapse"), () => this.setCollapsed(!this.collapsed));
    this.toggleButton.addClass("local-office-embed-toggle");
    // Coloured badge (Excel green / Word blue / PowerPoint orange) so Office embeds are easy
    // to tell apart from PDF embeds.
    header.createSpan({ cls: "local-office-embed-badge", text: APP_LABELS[app] });
    const title = header.createDiv({ cls: "local-office-embed-title", text: file.name });
    title.setAttr("title", file.path);

    const nav = header.createDiv({ cls: "local-office-embed-nav" });
    this.navButtons.push(this.button(nav, "‹", t("embedPrevPage"), () => this.goToPage(this.currentPage - 1)));
    this.pageInput = nav.createEl("input", { cls: "local-office-embed-page-input" });
    this.pageInput.type = "number";
    this.pageInput.min = "1";
    this.pageInput.value = "1";
    this.pageInput.setAttr("aria-label", t("embedPageNumber"));
    this.pageInput.addEventListener("change", () => this.goToPage(Number.parseInt(this.pageInput.value, 10)));
    this.pageInput.addEventListener("keydown", (event) => {
      event.stopPropagation();
      if (event.key === "Enter") this.goToPage(Number.parseInt(this.pageInput.value, 10));
    });
    this.pageCountEl = nav.createSpan({ cls: "local-office-embed-page-count", text: "/ -" });
    this.navButtons.push(this.button(nav, "›", t("embedNextPage"), () => this.goToPage(this.currentPage + 1)));

    const zoom = header.createDiv({ cls: "local-office-embed-zoom" });
    this.navButtons.push(this.button(zoom, "−", t("embedZoomOut"), () => this.stepZoom(-1)));
    this.zoomLabel = zoom.createSpan({ cls: "local-office-embed-zoom-label", text: t("embedFitWidth") });
    this.navButtons.push(this.button(zoom, "+", t("embedZoomIn"), () => this.stepZoom(1)));
    this.navButtons.push(this.button(zoom, "↔", t("embedFitWidth"), () => this.setZoom({ kind: "fit" })));

    const actions = header.createDiv({ cls: "local-office-embed-actions" });
    this.button(actions, "↗", t("embedOpenInObsidian"), (event) =>
      this.host.openFile(this.file, event.ctrlKey || event.metaKey)
    ).addClass("local-office-embed-open");
    this.button(actions, "⧉", t("embedOpenExternal"), () => this.host.openWithDefaultApp(this.file)).addClass(
      "local-office-embed-open-external"
    );
    this.button(actions, "⟳", t("embedReload"), () => this.reload(true)).addClass("local-office-embed-reload");

    this.bodyEl = this.rootEl.createDiv({ cls: "local-office-embed-body" });
    this.bodyEl.style.height = `${height}px`;
    this.statusEl = this.bodyEl.createDiv({ cls: "local-office-embed-status" });
    this.pagesEl = this.bodyEl.createDiv({ cls: "local-office-embed-pages" });
    this.pagesEl.addEventListener("scroll", () => this.onScroll(), { passive: true });
    this.setNavEnabled(false);
    this.setStatus(t("embedNotLoaded"));

    // Keep clicks inside the embed from opening the link or moving the editor cursor.
    for (const type of ["click", "mousedown", "pointerdown", "dblclick"]) {
      this.rootEl.addEventListener(type, (event) => event.stopPropagation());
    }
  }

  onload() {
    // Re-render when the Office file changes (the cache key includes mtime and size).
    this.registerEvent(
      this.app.vault.on("modify", (changed) => {
        if (changed === this.file || (changed instanceof TFile && changed.path === this.file.path)) {
          if (this.started) this.reload(false);
        }
      })
    );
  }

  onunload() {
    this.loadToken += 1;
    this.visibilityObserver?.disconnect();
    this.pageObserver?.disconnect();
    this.resizeObserver?.disconnect();
    if (this.scrollFrame) cancelAnimationFrame(this.scrollFrame);
    this.releaseDocument();
  }

  /** Called by Obsidian after the component is added. Conversion waits until the embed is visible. */
  async loadFile(): Promise<void> {
    if (this.started || this.visibilityObserver) return;
    if (typeof IntersectionObserver === "undefined") {
      void this.start();
      return;
    }
    this.visibilityObserver = new IntersectionObserver(
      (entries) => {
        if (entries.some((entry) => entry.isIntersecting)) {
          this.visibilityObserver?.disconnect();
          this.visibilityObserver = null;
          void this.start();
        }
      },
      { rootMargin: "200px 0px" }
    );
    this.visibilityObserver.observe(this.rootEl);
  }

  private async start() {
    if (this.started) return;
    this.started = true;
    if (typeof ResizeObserver !== "undefined") {
      this.resizeObserver = new ResizeObserver(() => this.onResize());
      this.resizeObserver.observe(this.bodyEl);
    }
    if (!this.collapsed) await this.loadPreview(false);
  }

  private reload(force: boolean) {
    this.started = true;
    void this.loadPreview(force);
  }

  private async loadPreview(force: boolean) {
    const token = ++this.loadToken;
    this.releaseDocument();
    this.setNavEnabled(false);
    this.rootEl.removeClass("is-error");
    this.rootEl.addClass("is-loading");
    this.setStatus(t("embedConverting"));
    try {
      const pdfPath = await this.host.convertToPdf(
        this.file,
        force,
        () => {
          if (token === this.loadToken) this.setStatus(t("embedWaitingForFile"), t("waitingCloud"));
        },
        () => {
          if (token === this.loadToken) this.setStatus(t("embedQueued"));
        }
      );
      if (token !== this.loadToken) return;
      this.setStatus(t("embedLoadingPdf"));
      const [data, pdfjs] = await Promise.all([this.host.readPdf(pdfPath), loadPdfJs() as Promise<PdfJsLib>]);
      if (token !== this.loadToken) return;
      const task = pdfjs.getDocument({ data, isEvalSupported: false });
      const pdf = await task.promise;
      if (token !== this.loadToken) {
        void pdf.destroy();
        return;
      }
      this.pdf = pdf;
      await this.buildPages(pdf, token);
    } catch (error) {
      if (token !== this.loadToken) return;
      console.error(`[local-office-preview-enhanced] Inline preview failed for ${this.file.path}.`, error);
      this.showError(error);
    }
  }

  private async buildPages(pdf: PdfDocument, token: number) {
    const first = await pdf.getPage(1);
    if (token !== this.loadToken) return;
    const base = first.getViewport({ scale: 1 });
    this.pagesEl.empty();
    this.pages = [];
    this.pageObserver?.disconnect();
    this.pageObserver =
      typeof IntersectionObserver === "undefined"
        ? null
        : new IntersectionObserver((entries) => this.onPagesIntersect(entries), {
            root: this.pagesEl,
            rootMargin: "300px 0px"
          });
    for (let index = 0; index < pdf.numPages; index += 1) {
      const el = this.pagesEl.createDiv({ cls: "local-office-embed-page" });
      el.setAttr("data-page", index + 1);
      const slot: PageSlot = {
        el,
        canvas: null,
        renderedScale: 0,
        rendering: null,
        visible: false,
        baseWidth: base.width,
        baseHeight: base.height,
        sizeKnown: index === 0
      };
      this.pages.push(slot);
      this.pageObserver?.observe(el);
    }
    this.pageCountEl.setText(`/ ${pdf.numPages}`);
    this.pageInput.max = String(pdf.numPages);
    this.rootEl.removeClass("is-loading");
    this.rootEl.addClass("is-loaded");
    this.statusEl.empty();
    this.statusEl.style.display = "none";
    this.setNavEnabled(true);
    this.lastWidth = this.pagesEl.clientWidth;
    this.layoutPages();
    if (!this.pageObserver) {
      // No IntersectionObserver: render everything (small documents only reach here in tests).
      this.pages.forEach((slot) => (slot.visible = true));
      this.pages.forEach((_slot, index) => void this.renderPage(index));
    }
    this.goToPage(this.initialPage ?? 1);
    this.updateZoomLabel();
  }

  private getScale(slot: PageSlot): number {
    if (this.zoom.kind === "scale") return this.zoom.scale;
    const width = Math.max(100, (this.pagesEl.clientWidth || this.lastWidth || 600) - 2 * PAGE_GAP);
    return width / slot.baseWidth;
  }

  private layoutPages() {
    for (const slot of this.pages) {
      const scale = this.getScale(slot);
      slot.el.style.width = `${Math.floor(slot.baseWidth * scale)}px`;
      slot.el.style.height = `${Math.floor(slot.baseHeight * scale)}px`;
    }
  }

  private onPagesIntersect(entries: IntersectionObserverEntry[]) {
    for (const entry of entries) {
      const index = Number.parseInt((entry.target as HTMLElement).getAttribute("data-page") ?? "0", 10) - 1;
      const slot = this.pages[index];
      if (!slot) continue;
      slot.visible = entry.isIntersecting;
      if (slot.visible) void this.renderPage(index);
      else this.releasePage(slot);
    }
  }

  private async renderPage(index: number) {
    const slot = this.pages[index];
    const pdf = this.pdf;
    if (!slot || !pdf || !slot.visible) return;
    const token = this.loadToken;
    let scale = this.getScale(slot);
    if (slot.canvas && Math.abs(slot.renderedScale - scale) < 0.001) return;
    slot.rendering?.cancel();
    try {
      const page = await pdf.getPage(index + 1);
      if (token !== this.loadToken || !slot.visible) return;
      if (!slot.sizeKnown) {
        const base = page.getViewport({ scale: 1 });
        slot.baseWidth = base.width;
        slot.baseHeight = base.height;
        slot.sizeKnown = true;
        scale = this.getScale(slot);
        slot.el.style.width = `${Math.floor(base.width * scale)}px`;
        slot.el.style.height = `${Math.floor(base.height * scale)}px`;
      }
      const ratio = Math.min(window.devicePixelRatio || 1, 3);
      const viewport = page.getViewport({ scale: scale * ratio });
      const canvas = document.createElement("canvas");
      canvas.width = Math.max(1, Math.floor(viewport.width));
      canvas.height = Math.max(1, Math.floor(viewport.height));
      canvas.addClass("local-office-embed-canvas");
      const context = canvas.getContext("2d");
      if (!context) return;
      const task = page.render({ canvasContext: context, canvas, viewport });
      slot.rendering = task;
      await task.promise;
      if (slot.rendering === task) slot.rendering = null;
      if (token !== this.loadToken || !slot.visible) return;
      slot.canvas?.remove();
      slot.canvas = canvas;
      slot.renderedScale = scale;
      slot.el.appendChild(canvas);
      slot.el.addClass("is-rendered");
    } catch (error) {
      const name = (error as { name?: string })?.name;
      if (name !== "RenderingCancelledException") {
        console.warn(`[local-office-preview-enhanced] Could not render page ${index + 1} of ${this.file.path}.`, error);
      }
    }
  }

  private releasePage(slot: PageSlot) {
    slot.rendering?.cancel();
    slot.rendering = null;
    if (slot.canvas) {
      // Free the bitmap memory of pages far outside the viewport.
      slot.canvas.width = 0;
      slot.canvas.height = 0;
      slot.canvas.remove();
      slot.canvas = null;
      slot.renderedScale = 0;
      slot.el.removeClass("is-rendered");
    }
  }

  private rerenderVisible() {
    this.layoutPages();
    this.pages.forEach((slot, index) => {
      if (slot.visible) void this.renderPage(index);
    });
  }

  private onResize() {
    const width = this.pagesEl.clientWidth;
    if (!this.pdf || width === 0 || Math.abs(width - this.lastWidth) < 2) return;
    this.lastWidth = width;
    if (this.zoom.kind === "fit") {
      const page = this.currentPage;
      this.rerenderVisible();
      this.scrollToPage(page);
    }
  }

  private onScroll() {
    if (this.scrollFrame) return;
    this.scrollFrame = requestAnimationFrame(() => {
      this.scrollFrame = 0;
      this.updateCurrentPage();
    });
  }

  private updateCurrentPage() {
    if (!this.pages.length) return;
    const top = this.pagesEl.scrollTop;
    const middle = top + this.pagesEl.clientHeight / 3;
    let current = 1;
    for (let index = 0; index < this.pages.length; index += 1) {
      if (this.pages[index].el.offsetTop <= middle) current = index + 1;
      else break;
    }
    this.setCurrentPage(current);
  }

  private setCurrentPage(page: number) {
    this.currentPage = page;
    if (this.pageInput.ownerDocument.activeElement !== this.pageInput) this.pageInput.value = String(page);
    this.rootEl.setAttr("data-current-page", page);
  }

  goToPage(page: number) {
    if (!this.pages.length || !Number.isFinite(page)) {
      this.pageInput.value = String(this.currentPage);
      return;
    }
    const target = Math.min(this.pages.length, Math.max(1, Math.round(page)));
    this.scrollToPage(target);
    this.setCurrentPage(target);
    this.pageInput.value = String(target);
  }

  private scrollToPage(page: number) {
    const slot = this.pages[page - 1];
    if (!slot) return;
    // Scroll only the embed, never the note around it.
    this.pagesEl.scrollTop = Math.max(0, slot.el.offsetTop - PAGE_GAP);
  }

  private stepZoom(direction: 1 | -1) {
    const current = this.pages.length ? this.getScale(this.pages[this.currentPage - 1] ?? this.pages[0]) : 1;
    let next = current;
    if (direction > 0) next = ZOOM_STEPS.find((step) => step > current + 0.001) ?? ZOOM_STEPS[ZOOM_STEPS.length - 1];
    else next = [...ZOOM_STEPS].reverse().find((step) => step < current - 0.001) ?? ZOOM_STEPS[0];
    this.setZoom({ kind: "scale", scale: next });
  }

  setZoom(zoom: ZoomMode) {
    const page = this.currentPage;
    this.zoom = zoom;
    this.updateZoomLabel();
    this.rerenderVisible();
    this.scrollToPage(page);
  }

  private updateZoomLabel() {
    if (this.zoom.kind === "fit") {
      const slot = this.pages[0];
      const percent = slot ? Math.round(this.getScale(slot) * 100) : null;
      this.zoomLabel.setText(percent ? `${percent}%` : t("embedFitWidth"));
      this.rootEl.setAttr("data-zoom", "fit");
    } else {
      this.zoomLabel.setText(`${Math.round(this.zoom.scale * 100)}%`);
      this.rootEl.setAttr("data-zoom", this.zoom.scale);
    }
  }

  private setCollapsed(collapsed: boolean) {
    this.collapsed = collapsed;
    if (collapsed) this.rootEl.addClass("is-collapsed");
    else this.rootEl.removeClass("is-collapsed");
    this.bodyEl.style.display = collapsed ? "none" : "";
    this.toggleButton.setText(collapsed ? "▸" : "▾");
    const label = collapsed ? t("embedExpand") : t("embedCollapse");
    this.toggleButton.setAttr("aria-label", label);
    this.toggleButton.setAttr("title", label);
    this.toggleButton.setAttr("aria-expanded", String(!collapsed));
    if (!collapsed && this.started && !this.pdf && !this.rootEl.classList.contains("is-error")) {
      void this.loadPreview(false);
    }
  }

  private showError(error: unknown) {
    this.releaseDocument();
    this.rootEl.removeClass("is-loading");
    this.rootEl.addClass("is-error");
    this.statusEl.style.display = "";
    this.statusEl.empty();
    this.statusEl.createDiv({ cls: "local-office-embed-error-title", text: t("embedFailed") });
    const message = error instanceof Error ? error.message : String(error);
    this.statusEl.createEl("pre", { cls: "local-office-embed-error-message", text: message });
    const hint = (error as { hint?: unknown })?.hint;
    if (typeof hint === "string" && hint) {
      this.statusEl.createDiv({ cls: "local-office-embed-error-hint", text: hint });
    }
    const buttons = this.statusEl.createDiv({ cls: "local-office-embed-error-buttons" });
    this.button(buttons, t("buttonRetry"), t("buttonRetry"), () => this.reload(true)).addClass(
      "local-office-embed-retry"
    );
    this.button(buttons, t("embedOpenExternal"), t("embedOpenExternal"), () => this.host.openWithDefaultApp(this.file));
  }

  private setStatus(message: string, detail?: string) {
    this.statusEl.style.display = "";
    this.statusEl.empty();
    this.statusEl.createDiv({ cls: "local-office-embed-status-message", text: message });
    if (detail) this.statusEl.createDiv({ cls: "local-office-embed-status-detail", text: detail });
  }

  private setNavEnabled(enabled: boolean) {
    for (const button of this.navButtons) button.disabled = !enabled;
    this.pageInput.disabled = !enabled;
  }

  private releaseDocument() {
    for (const slot of this.pages) this.releasePage(slot);
    this.pages = [];
    this.pageObserver?.disconnect();
    this.pageObserver = null;
    this.pagesEl?.empty();
    this.rootEl?.removeClass("is-loaded");
    if (this.pdf) {
      const pdf = this.pdf;
      this.pdf = null;
      try {
        void Promise.resolve(pdf.destroy()).catch(() => undefined);
      } catch {
        // ignore
      }
    }
  }

  private button(
    parent: HTMLElement,
    text: string,
    label: string,
    onClick: (event: MouseEvent) => void
  ): HTMLButtonElement {
    const button = parent.createEl("button", { cls: "local-office-embed-button", text });
    button.setAttr("aria-label", label);
    button.setAttr("title", label);
    button.addEventListener("click", (event) => {
      event.preventDefault();
      event.stopPropagation();
      onClick(event);
    });
    return button;
  }
}

export type EmbedAppType = "excel" | "word" | "powerpoint" | "office";

const APP_LABELS: Record<EmbedAppType, string> = {
  excel: "Excel",
  word: "Word",
  powerpoint: "PowerPoint",
  office: "Office"
};

export function getEmbedAppType(extension: string): EmbedAppType {
  const ext = extension.toLowerCase();
  if (ext === "xlsx" || ext === "xlsm" || ext === "xls") return "excel";
  if (ext === "docx" || ext === "doc") return "word";
  if (ext === "pptx" || ext === "ppt" || ext === "ppsx" || ext === "pps") return "powerpoint";
  return "office";
}

function clampHeight(value: number): number {
  if (!Number.isFinite(value) || value <= 0) return 500;
  return Math.min(MAX_EMBED_HEIGHT, Math.max(MIN_EMBED_HEIGHT, Math.round(value)));
}
