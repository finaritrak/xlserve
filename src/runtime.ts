/**
 * Browser entry point, bundled as an IIFE exposing the global `Xlserve`.
 * Standalone pages embed it together with the model JSON.
 * @packageDocumentation
 */
import { mount, type MountOptions } from "./ui/calculator.js";
import type { ModelData } from "./model/types.js";

export { Model } from "./model/model.js";
export { mount };

/**
 * Mount the calculator described by the `<script type="application/json" id="xlserve-model">`
 * element of the page into `#xlserve`.
 */
export function boot(options: MountOptions = {}): void {
  const json = document.getElementById("xlserve-model")?.textContent;
  const root = document.getElementById("xlserve");
  if (!json || !root) return;
  mount(root, JSON.parse(json) as ModelData, options);
}
