// Test bundle entry: exposes the plugin together with the stubbed "obsidian" module
// so the runner can share one module instance with the plugin code.
export { default as LocalOfficePreviewPlugin } from "../main.ts";
export * as obsidian from "./obsidian-stub.js";
