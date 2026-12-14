// Minimal stand-in for the "obsidian" module, used only by the automated tests.
// It mimics the parts of the API the plugin uses, including Obsidian's behaviour of
// lower-casing TFile.extension and throwing when an extension is registered twice.
import * as fs from "fs";
import * as path from "path";

export const notices = [];

// Mirrors Obsidian 1.12's getLanguage(): an explicitly chosen language is stored in
// localStorage; otherwise the OS language (navigator.language) is used. Tests set
// globalThis.__stubOsLanguage to simulate the OS language.
export function getLanguage() {
  const stored = window.localStorage.getItem("language");
  if (stored) return stored;
  const os = globalThis.__stubOsLanguage || "en-US";
  return os.split("-")[0];
}

// Tests provide pdf.js (pdfjs-dist) through globalThis.pdfjsLib, like Obsidian's window.pdfjsLib.
export async function loadPdfJs() {
  if (!globalThis.pdfjsLib) throw new Error("pdf.js is not available in this test environment");
  return globalThis.pdfjsLib;
}

// Same behaviour as Obsidian's EmbedRegistry (throws on duplicate extensions).
export class EmbedRegistry {
  constructor() {
    this.embedByExtension = {};
  }

  registerExtension(extension, creator) {
    if (this.isExtensionRegistered(extension)) {
      throw new Error(`Attempting to register an embed for an already registered extension "${extension}"`);
    }
    this.embedByExtension[extension] = creator;
  }

  unregisterExtension(extension) {
    delete this.embedByExtension[extension];
  }

  isExtensionRegistered(extension) {
    return Object.prototype.hasOwnProperty.call(this.embedByExtension, extension);
  }

  getEmbedCreator(file) {
    return this.isExtensionRegistered(file.extension) ? this.embedByExtension[file.extension] : null;
  }
}

export function setIcon(el, icon) {
  el.setAttribute("data-icon", icon);
  el.textContent = "";
  el.appendChild(el.ownerDocument.createElementNS("http://www.w3.org/2000/svg", "svg"));
}

export function parseLinktext(linktext) {
  const index = linktext.indexOf("#");
  return index < 0 ? { path: linktext, subpath: "" } : { path: linktext.slice(0, index), subpath: linktext.slice(index) };
}

export class Notice {
  constructor(message) {
    notices.push(String(message));
  }
}

export class TFile {
  constructor(vaultPath) {
    this.path = vaultPath;
    this.name = vaultPath.split("/").pop();
    const dot = this.name.lastIndexOf(".");
    this.basename = dot > 0 ? this.name.slice(0, dot) : this.name;
    // Same rule as Obsidian's internal extension helper (lower-cased).
    this.extension = dot > 0 && dot < this.name.length - 1 ? this.name.slice(dot + 1).toLowerCase() : "";
  }
}

export class ViewRegistry {
  constructor() {
    this.viewByType = {};
    this.typeByExtension = {};
  }

  registerView(type, creator) {
    if (this.viewByType[type]) throw new Error(`Attempting to register an existing view type "${type}"`);
    this.viewByType[type] = creator;
  }

  registerExtensions(extensions, type) {
    for (const extension of extensions) {
      if (Object.prototype.hasOwnProperty.call(this.typeByExtension, extension)) {
        throw new Error(`Attempting to register an existing file extension "${extension}"`);
      }
    }
    for (const extension of extensions) this.typeByExtension[extension] = type;
  }

  unregisterExtensions(extensions) {
    for (const extension of extensions) delete this.typeByExtension[extension];
  }

  unregisterView(type) {
    delete this.viewByType[type];
  }

  getTypeByExtension(extension) {
    return this.typeByExtension[extension];
  }

  isExtensionRegistered(extension) {
    return Object.prototype.hasOwnProperty.call(this.typeByExtension, extension);
  }
}

export class App {
  constructor(basePath) {
    this.viewRegistry = new ViewRegistry();
    this.embedRegistry = new EmbedRegistry();
    this.openedFiles = [];
    this.openedExternally = [];
    this.vaultListeners = {};
    this.readCalls = [];
    const app = this;
    this.vault = {
      adapter: {
        getBasePath: () => basePath,
        getFullPath: (vaultPath) => path.join(basePath, vaultPath)
      },
      // Hooks so tests can simulate slow or failing (cloud) reads.
      readOverride: null,
      async read(file) {
        app.readCalls.push(file.path);
        if (this.readOverride) return this.readOverride(file, "text");
        return fs.promises.readFile(path.join(basePath, file.path), "utf8");
      },
      async readBinary(file) {
        app.readCalls.push(file.path);
        if (this.readOverride) return this.readOverride(file, "binary");
        const data = await fs.promises.readFile(path.join(basePath, file.path));
        return data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength);
      },
      on(name, callback) {
        const list = (app.vaultListeners[name] = app.vaultListeners[name] || []);
        list.push(callback);
        return {
          name,
          callback,
          unref: () => {
            const index = list.indexOf(callback);
            if (index >= 0) list.splice(index, 1);
          }
        };
      },
      offref(ref) {
        const list = app.vaultListeners[ref.name] || [];
        const index = list.indexOf(ref.callback);
        if (index >= 0) list.splice(index, 1);
      },
      trigger(name, ...args) {
        for (const callback of [...(app.vaultListeners[name] || [])]) callback(...args);
      },
      getAbstractFileByPath(vaultPath) {
        return fs.existsSync(path.join(basePath, vaultPath)) ? new TFile(vaultPath) : null;
      }
    };
    // Minimal link resolution: exact vault path, then path relative to the source note.
    this.metadataCache = {
      resolveCalls: [],
      getFirstLinkpathDest(linkpath, sourcePath) {
        this.resolveCalls.push({ linkpath, sourcePath });
        const dir = sourcePath.includes("/") ? sourcePath.slice(0, sourcePath.lastIndexOf("/") + 1) : "";
        for (const candidate of [linkpath, dir + linkpath]) {
          if (fs.existsSync(path.join(basePath, candidate))) return new TFile(candidate);
        }
        return null;
      }
    };
    // Views opened by the tests register themselves here (see openFile in run-tests.mjs).
    this.openLeaves = [];
    this.workspace = {
      getActiveViewOfType: () => null,
      activeFile: null,
      getActiveFile() {
        return this.activeFile;
      },
      iterateAllLeaves: (callback) => {
        for (const leaf of app.openLeaves) callback(leaf);
      },
      getLeaf: (newLeaf) => ({
        openFile: async (file) => {
          app.openedFiles.push({ path: file.path, newLeaf });
        }
      }),
      getLeavesOfType: (type) => app.openLeaves.filter((leaf) => leaf.view && leaf.view.getViewType() === type)
    };
  }
}

export class Component {
  constructor() {
    this._cleanups = [];
  }

  register(cb) {
    this._cleanups.push(cb);
  }

  registerEvent(ref) {
    this._cleanups.push(() => ref.unref());
  }

  addChild(child) {
    (this._children = this._children || []).push(child);
    child.load();
    return child;
  }

  load() {
    if (this._loaded) return;
    this._loaded = true;
    if (typeof this.onload === "function") this.onload();
  }

  unload() {
    for (const child of (this._children || []).splice(0)) child.unload();
    for (const cb of this._cleanups.splice(0)) cb();
    if (this._loaded) {
      this._loaded = false;
      if (typeof this.onunload === "function" && !(this instanceof Plugin)) this.onunload();
    }
  }
}

export class Plugin extends Component {
  constructor(app, manifest) {
    super();
    this.app = app;
    this.manifest = manifest;
    this.commands = [];
    this.settingTabs = [];
    this._data = null;
    this._registeredExtensions = [];
    this._registeredViews = [];
  }

  async loadData() {
    return this._data;
  }

  async saveData(data) {
    this._data = JSON.parse(JSON.stringify(data));
  }

  registerView(type, creator) {
    this.app.viewRegistry.registerView(type, creator);
    this._registeredViews.push(type);
  }

  registerExtensions(extensions, type) {
    this.app.viewRegistry.registerExtensions(extensions, type);
    this._registeredExtensions.push(...extensions);
  }

  addCommand(command) {
    this.commands.push(command);
    return command;
  }

  addSettingTab(tab) {
    this.settingTabs.push(tab);
  }

  // Mirrors Obsidian: unloading a plugin removes its views and extensions.
  unload() {
    super.unload();
    this.app.viewRegistry.unregisterExtensions(this._registeredExtensions.splice(0));
    for (const type of this._registeredViews.splice(0)) this.app.viewRegistry.unregisterView(type);
    if (typeof this.onunload === "function") this.onunload();
  }
}

export class WorkspaceLeaf {
  constructor(app) {
    this.app = app;
  }
}

export class FileView extends Component {
  constructor(leaf) {
    super();
    this.leaf = leaf;
    leaf.view = this;
    this.app = leaf.app;
    this.containerEl = document.createElement("div");
    this.contentEl = this.containerEl.createDiv({ cls: "view-content" });
    this.file = null;
  }

  async onOpen() {}

  async onClose() {}

  async onLoadFile() {}

  async onUnloadFile() {}
}

export class PluginSettingTab {
  constructor(app, plugin) {
    this.app = app;
    this.plugin = plugin;
    this.containerEl = document.createElement("div");
  }
}

export class Setting {
  constructor(containerEl) {
    this.settingEl = containerEl.createDiv({ cls: "setting-item" });
    this.nameEl = this.settingEl.createDiv({ cls: "setting-item-name" });
    this.descEl = this.settingEl.createDiv({ cls: "setting-item-description" });
  }

  setName(name) {
    this.nameEl.setText(name);
    return this;
  }

  setDesc(desc) {
    this.descEl.setText(desc);
    return this;
  }

  setHeading() {
    return this;
  }

  addDropdown(cb) {
    const select = this.settingEl.createEl("select");
    const component = {
      selectEl: select,
      addOption(value, label) {
        select.createEl("option", { value, text: label });
        return component;
      },
      setValue(value) {
        select.value = value;
        return component;
      },
      onChange(handler) {
        select.addEventListener("change", () => handler(select.value));
        return component;
      }
    };
    cb(component);
    return this;
  }

  addButton(cb) {
    const button = this.settingEl.createEl("button");
    const component = {
      buttonEl: button,
      setButtonText(text) {
        button.textContent = text;
        return component;
      },
      onClick(handler) {
        button.addEventListener("click", () => handler());
        return component;
      }
    };
    cb(component);
    return this;
  }

  addToggle(cb) {
    const input = this.settingEl.createEl("input");
    input.type = "checkbox";
    input.className = "checkbox-toggle";
    const component = {
      toggleEl: input,
      setValue(value) {
        input.checked = Boolean(value);
        return component;
      },
      onChange(handler) {
        input.addEventListener("change", () => handler(input.checked));
        return component;
      }
    };
    cb(component);
    return this;
  }

  addText(cb) {
    const input = this.settingEl.createEl("input");
    const component = {
      inputEl: input,
      setPlaceholder(value) {
        input.placeholder = value;
        return component;
      },
      setValue(value) {
        input.value = value;
        return component;
      },
      onChange(handler) {
        input.addEventListener("input", () => handler(input.value));
        return component;
      }
    };
    cb(component);
    return this;
  }
}

/** Adds the HTMLElement helpers Obsidian provides (createDiv, createEl, empty, ...). */
export function installDomHelpers(window) {
  const proto = window.HTMLElement.prototype;
  proto.createEl = function createEl(tag, options = {}) {
    const el = this.ownerDocument.createElement(tag);
    if (options.cls) el.className = Array.isArray(options.cls) ? options.cls.join(" ") : options.cls;
    if (options.text !== undefined) el.textContent = options.text;
    if (options.value !== undefined) el.value = options.value;
    if (options.attr) {
      for (const [key, value] of Object.entries(options.attr)) el.setAttribute(key, String(value));
    }
    this.appendChild(el);
    return el;
  };
  proto.createDiv = function createDiv(options = {}) {
    return this.createEl("div", options);
  };
  proto.empty = function empty() {
    while (this.firstChild) this.removeChild(this.firstChild);
  };
  proto.setText = function setText(text) {
    this.textContent = text;
  };
  proto.createSpan = function createSpan(options = {}) {
    return this.createEl("span", options);
  };
  proto.addClass = function addClass(...classes) {
    this.classList.add(...classes);
  };
  proto.removeClass = function removeClass(...classes) {
    this.classList.remove(...classes);
  };
  proto.setAttr = function setAttr(key, value) {
    this.setAttribute(key, String(value));
  };
}
