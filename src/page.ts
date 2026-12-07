/**
 * Self-contained HTML page of a calculator: runtime, model and boot code inline.
 * @packageDocumentation
 */
import type { ModelData } from "./model/types.js";

/** Options of {@link renderPage}. */
export interface PageOptions {
  /** Base URL of the API, when the page is served by `xlserve serve`. */
  api?: string;
  /** Line under the title. */
  subtitle?: string;
}

/** Escape text for HTML content and attributes. */
export function escapeHtml(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c] as string);
}

/** Serialise JSON so that it cannot close the surrounding script element. */
function scriptJson(value: unknown): string {
  return JSON.stringify(value).replace(/</g, "\\u003c").replace(/\u2028/g, "\\u2028").replace(/\u2029/g, "\\u2029");
}

/**
 * Render the page.
 * @param data - The model (pruned or not).
 * @param runtime - Source of the browser runtime (`dist/runtime.js`).
 * @param options - API URL and subtitle.
 */
export function renderPage(data: ModelData, runtime: string, options: PageOptions = {}): string {
  const boot = { ...(options.api ? { api: options.api } : {}), ...(options.subtitle ? { subtitle: options.subtitle } : {}) };
  return `<!DOCTYPE html>
<html lang="${data.locale}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="generator" content="xlserve">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns=%22http://www.w3.org/2000/svg%22 viewBox=%220 0 32 32%22%3E%3Crect width=%2232%22 height=%2232%22 rx=%227%22 fill=%22%2317694a%22/%3E%3Cpath d=%22M9 11h14M9 16h14M9 21h8%22 stroke=%22white%22 stroke-width=%222.6%22 stroke-linecap=%22round%22/%3E%3C/svg%3E">
<title>${escapeHtml(data.title)}</title>
<style>html,body{margin:0;background:#fbfaf7}</style>
</head>
<body>
<div id="xlserve"></div>
<script type="application/json" id="xlserve-model">${scriptJson(data)}</script>
<script>${runtime.replace(/<\/script/gi, "<\\/script")}</script>
<script>Xlserve.boot(${scriptJson(boot)});</script>
</body>
</html>
`;
}
