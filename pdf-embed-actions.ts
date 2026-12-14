// Adds "Open in Obsidian" / "Open in default app" buttons to Obsidian's own PDF embeds
// (![[file.pdf]]), so they can be opened the same way as the Office inline previews.
//
// Obsidian's PDF embed is not replaced: the buttons are only inserted into its toolbar
// (.pdf-toolbar-right, next to the "more" button). Independent module, like embed.ts.
import { App, parseLinktext, Plugin, setIcon, TFile } from "obsidian";
import { t } from "./i18n";

export const PDF_ACTIONS_CLASS = "local-office-pdf-embed-actions";

export interface PdfEmbedActionsHost {
  app: App;
  isEnabled(): boolean;
  openFile(file: TFile, newLeaf: boolean): void;
  openWithDefaultApp(file: TFile): void;
}

export interface PdfEmbedActions {
  /** Re-applies the buttons (or removes them when disabled). */
  refresh(): void;
}

export function registerPdfEmbedActions(plugin: Plugin, host: PdfEmbedActionsHost): PdfEmbedActions {
  const root = document.body;
  let scheduled: number | null = null;

  const scan = () => {
    scheduled = null;
    if (!host.isEnabled()) {
      removeAll(root);
      return;
    }
    root.querySelectorAll<HTMLElement>(".pdf-embed").forEach((embedEl) => decorate(host, embedEl));
  };
  const schedule = () => {
    if (scheduled !== null) return;
    scheduled =
      typeof requestAnimationFrame === "function"
        ? requestAnimationFrame(scan)
        : (setTimeout(scan, 16) as unknown as number);
  };

  // PDF embeds are created asynchronously (reading view, live preview, hover popovers,
  // canvases); watch for added elements and decorate them in the next frame.
  const observer = new MutationObserver((mutations) => {
    for (const mutation of mutations) {
      for (const node of Array.from(mutation.addedNodes)) {
        if (node.nodeType === 1 && !(node as HTMLElement).classList?.contains(PDF_ACTIONS_CLASS)) {
          schedule();
          return;
        }
      }
    }
  });
  observer.observe(root, { childList: true, subtree: true });

  plugin.register(() => {
    observer.disconnect();
    if (scheduled !== null) {
      if (typeof cancelAnimationFrame === "function") cancelAnimationFrame(scheduled);
      clearTimeout(scheduled);
    }
    removeAll(root);
  });
  schedule();
  return { refresh: schedule };
}

function removeAll(root: HTMLElement) {
  root.querySelectorAll(`.${PDF_ACTIONS_CLASS}`).forEach((el) => el.remove());
}

function decorate(host: PdfEmbedActionsHost, embedEl: HTMLElement) {
  const right = embedEl.querySelector<HTMLElement>(".pdf-toolbar-right");
  if (!right) return;
  let actions = right.querySelector<HTMLElement>(`:scope > .${PDF_ACTIONS_CLASS}`);
  if (!actions) {
    actions = document.createElement("div");
    actions.className = PDF_ACTIONS_CLASS;
    addButton(actions, "file-symlink", t("embedOpenInObsidian"), "local-office-pdf-open", (event) => {
      const file = resolveEmbedFile(host.app, embedEl);
      if (file) host.openFile(file, event.ctrlKey || event.metaKey);
    });
    addButton(actions, "external-link", t("embedOpenExternal"), "local-office-pdf-open-external", () => {
      const file = resolveEmbedFile(host.app, embedEl);
      if (file) host.openWithDefaultApp(file);
    });
  }
  // Place the buttons right after Obsidian's spacer, i.e. just left of the "more" button.
  // Obsidian adds the spacer once the viewer is ready, so this may move the buttons once.
  const spacer = right.querySelector(":scope > .pdf-toolbar-spacer");
  if (spacer) {
    if (spacer.nextElementSibling !== actions) spacer.after(actions);
  } else if (actions.parentElement !== right) {
    right.appendChild(actions);
  }
}

function addButton(
  parent: HTMLElement,
  icon: string,
  label: string,
  cls: string,
  onClick: (event: MouseEvent) => void
) {
  const button = document.createElement("div");
  button.className = `clickable-icon ${cls}`;
  button.setAttribute("aria-label", label);
  button.setAttribute("title", label);
  button.setAttribute("role", "button");
  try {
    setIcon(button, icon);
  } catch {
    button.textContent = icon === "external-link" ? "⧉" : "↗";
  }
  // Keep clicks from reaching the editor (live preview would select the embed link).
  for (const type of ["mousedown", "pointerdown", "dblclick"]) {
    button.addEventListener(type, (event) => event.stopPropagation());
  }
  button.addEventListener("click", (event) => {
    event.preventDefault();
    event.stopPropagation();
    onClick(event);
  });
  parent.appendChild(button);
}

/** Finds the PDF file of an embed from its link text and the note that contains it. */
export function resolveEmbedFile(app: App, embedEl: HTMLElement): TFile | null {
  const src = embedEl.getAttribute("src");
  if (!src) return null;
  const linkpath = parseLinktext(src).path;
  let sourcePath = "";
  app.workspace.iterateAllLeaves((leaf) => {
    const view = leaf.view as unknown as { containerEl?: HTMLElement; file?: TFile | null };
    if (!sourcePath && view?.containerEl?.contains(embedEl) && view.file) sourcePath = view.file.path;
  });
  if (!sourcePath) sourcePath = app.workspace.getActiveFile()?.path ?? "";
  const file = app.metadataCache.getFirstLinkpathDest(linkpath, sourcePath);
  return file ?? null;
}
