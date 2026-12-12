// Test bundle entry: exposes the plugin together with the stubbed "obsidian" module
// so the runner can share one module instance with the plugin code.
export { default as LocalOfficePreviewPlugin } from "../main.ts";
export * as obsidian from "./obsidian-stub.js";
export * as embed from "../embed.ts";
export * as officeCom from "../office-com.ts";
export { ConcurrencyLimiter } from "../concurrency.ts";
export { setLanguage } from "../i18n.ts";
