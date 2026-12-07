/**
 * xlserve studio: load a workbook, choose inputs and outputs, preview the
 * calculator live and export it. Everything runs in the browser.
 * @packageDocumentation
 */
import runtime from "../../dist/runtime.js?raw";
import { ConfigError, Model } from "../../src/model/model.js";
import type { Config, InputSpec, OutputSpec } from "../../src/model/types.js";
import { renderPage } from "../../src/page.js";
import { mount, type Calculator } from "../../src/ui/calculator.js";
import { readXlsx, WorkbookError, type Workbook } from "../../src/xlsx/reader.js";
import samples from "./samples.json" with { type: "json" };
import "./studio.css";

/** A workbook loaded in the studio. */
interface Source {
  /** File name. */
  name: string;
  /** Parsed workbook. */
  workbook: Workbook;
}

/** A candidate field and whether it is selected. */
interface Choice<T> {
  /** Spec as detected (label possibly edited). */
  spec: T;
  /** Included in the calculator. */
  on: boolean;
}

/** Studio state. */
const state = {
  source: undefined as Source | undefined,
  title: "",
  inputs: [] as Choice<InputSpec>[],
  outputs: [] as Choice<OutputSpec>[],
  stats: "",
  error: "",
  sample: "",
};

/** The calculator currently shown in the preview. */
let calculator: Calculator | undefined;

/** Create an element. */
function h<K extends keyof HTMLElementTagNameMap>(tag: K, attrs: Record<string, string> = {}, ...kids: (Node | string)[]): HTMLElementTagNameMap[K] {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
  el.append(...kids);
  return el;
}

/** Offer a file for download. */
function download(name: string, content: string, type: string): void {
  const url = URL.createObjectURL(new Blob([content], { type }));
  const a = h("a", { href: url, download: name });
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** File name without extension. */
const stem = (name: string) => name.replace(/\.[^.]+$/, "");

/** The configuration matching the current choices. */
function currentConfig(): Config {
  return {
    title: state.title || "Calculatrice",
    locale: "fr",
    inputs: state.inputs.filter((c) => c.on).map(({ spec }) => ({ cell: spec.cell, id: spec.id, label: spec.label })),
    outputs: state.outputs.filter((c) => c.on).map(({ spec }) => ({ cell: spec.cell, id: spec.id, label: spec.label })),
  };
}

/** Build the model for the current choices. */
function currentModel(): Model {
  const src = state.source as Source;
  return Model.fromWorkbook(src.workbook, { title: stem(src.name), config: currentConfig() });
}

/**
 * Load a workbook: detect fields, then select those of the configuration
 * (when given) or every detected one.
 */
function load(source: Source, config?: Config): void {
  state.error = "";
  state.source = source;
  const detected = Model.fromWorkbook(source.workbook, { title: stem(source.name) });
  const chosen = config ? Model.fromWorkbook(source.workbook, { title: stem(source.name), config }) : detected;
  const merge = <T extends { cell: string }>(all: T[], picked: T[]): Choice<T>[] => {
    const out: Choice<T>[] = picked.map((spec) => ({ spec: { ...spec }, on: true }));
    for (const spec of all) if (!picked.some((p) => p.cell === spec.cell)) out.push({ spec: { ...spec }, on: false });
    return out;
  };
  state.inputs = merge(detected.inputs, chosen.inputs);
  state.outputs = merge(detected.outputs, chosen.outputs);
  state.title = chosen.title;

  const scan = detected.scan();
  const fidelity = detected.verify();
  const formulas = scan.sheets.reduce((s, x) => s + x.formulas, 0);
  const ok = fidelity.checked - fidelity.mismatches.length;
  const parts = [`${scan.sheets.length} feuille(s) · ${formulas.toLocaleString("fr-FR")} formule(s)`];
  parts.push(fidelity.mismatches.length ? `<span class="warn">✗ ${ok}/${fidelity.checked} formules identiques au fichier</span>` : `<span class="ok">✓ ${ok}/${fidelity.checked} formules identiques au fichier</span>`);
  if (scan.unsupported.length) parts.push(`<span class="warn">Fonctions non prises en charge : ${scan.unsupported.map((u) => u.name).join(", ")}</span>`);
  state.stats = parts.join("<br>");
  render();
}

/** Read a dropped or picked file. */
async function openFile(file: File): Promise<void> {
  try {
    const workbook = readXlsx(new Uint8Array(await file.arrayBuffer()));
    state.sample = "";
    load({ name: file.name, workbook });
  } catch (e) {
    state.error = e instanceof WorkbookError ? e.message : `Lecture impossible : ${(e as Error).message}`;
    render();
  }
}

/** Load one of the bundled examples. */
function loadSample(id: string): void {
  const s = samples.find((x) => x.id === id);
  if (!s) return;
  state.sample = id;
  load({ name: s.file, workbook: s.workbook as unknown as Workbook }, s.config as Config);
}

/** List of selectable fields. */
function fieldList<T extends InputSpec | OutputSpec>(choices: Choice<T>[], kind: (s: T) => string): HTMLElement {
  const box = h("div", { class: "rows" });
  for (const c of choices) {
    const check = h("input", { type: "checkbox" });
    check.checked = c.on;
    check.addEventListener("change", () => {
      c.on = check.checked;
      row.classList.toggle("off", !c.on);
      refreshPreview();
    });
    const label = h("input", { type: "text", value: c.spec.label, "aria-label": "Libellé" });
    label.addEventListener("change", () => {
      c.spec.label = label.value.trim() || c.spec.label;
      refreshPreview();
    });
    const row = h("label", { class: `row${c.on ? "" : " off"}`, title: kind(c.spec) }, check, label, h("code", {}, c.spec.cell));
    box.append(row);
  }
  if (!choices.length) box.append(h("div", { class: "note" }, "Rien de détecté : ajoutez une cellule ci-dessous."));
  return box;
}

/** Field to add a cell (or range, for outputs) by address. */
function adder(kind: "input" | "output"): HTMLElement {
  const field = h("input", { type: "text", placeholder: kind === "input" ? "Feuil1!B4" : "Feuil1!C12 ou A1:F20" });
  const btn = h("button", { class: "btn", type: "button" }, "Ajouter");
  const add = () => {
    const ref = field.value.trim();
    if (!ref || !state.source) return;
    try {
      const m = Model.fromWorkbook(state.source.workbook, { config: kind === "input" ? { inputs: [ref], outputs: [] } : { inputs: [], outputs: [ref] } });
      if (kind === "input") state.inputs.push({ spec: m.inputs[0] as InputSpec, on: true });
      else state.outputs.push({ spec: m.outputs[0] as OutputSpec, on: true });
      state.error = "";
    } catch (e) {
      state.error = e instanceof ConfigError ? e.message.replace(/^Configuration: /, "") : String(e);
    }
    render();
  };
  btn.addEventListener("click", add);
  field.addEventListener("keydown", (e) => e.key === "Enter" && add());
  return h("div", { class: "add" }, field, btn);
}

/** Recompute the preview with the current choices. */
function refreshPreview(): void {
  const host = document.getElementById("preview") as HTMLElement;
  if (!state.source) return;
  try {
    const model = currentModel();
    calculator?.destroy();
    calculator = mount(host, model.toJSON(), { subtitle: state.source.name });
  } catch (e) {
    host.textContent = (e as Error).message;
  }
}

/** Render the whole studio. */
function render(): void {
  const app = document.getElementById("app") as HTMLElement;
  const fileInput = h("input", { type: "file", accept: ".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", hidden: "" });
  fileInput.addEventListener("change", () => {
    const f = fileInput.files?.[0];
    if (f) void openFile(f);
  });
  const drop = h("div", { class: "drop", role: "button", tabindex: "0" }, h("strong", {}, "Déposez un classeur .xlsx"), h("span", {}, "ou cliquez pour choisir. Le fichier ne quitte pas votre navigateur."));
  drop.addEventListener("click", () => fileInput.click());
  drop.addEventListener("keydown", (e) => (e.key === "Enter" || e.key === " ") && fileInput.click());
  drop.addEventListener("dragover", (e) => {
    e.preventDefault();
    drop.classList.add("over");
  });
  drop.addEventListener("dragleave", () => drop.classList.remove("over"));
  drop.addEventListener("drop", (e) => {
    e.preventDefault();
    drop.classList.remove("over");
    const f = e.dataTransfer?.files[0];
    if (f) void openFile(f);
  });
  const chips = samples.map((s) => {
    const b = h("button", { class: `chip${state.sample === s.id ? " on" : ""}`, type: "button" }, s.name);
    b.addEventListener("click", () => loadSample(s.id));
    return b;
  });
  const sourcePanel = h("section", { class: "panel" }, h("h3", {}, "Classeur"), drop, fileInput, h("div", { class: "samples" }, h("em", {}, "Exemples :"), ...chips));
  if (state.source) {
    const stats = h("div", { class: "stats" }, h("div", { class: "file" }, state.source.name));
    const detail = h("div", { class: "muted" });
    detail.innerHTML = state.stats;
    stats.append(detail);
    sourcePanel.append(stats);
  }
  if (state.error) sourcePanel.append(h("div", { class: "error" }, state.error));

  const side = h("aside", { class: "side" }, sourcePanel);
  if (state.source) {
    const title = h("input", { class: "title-input", type: "text", value: state.title });
    title.addEventListener("change", () => {
      state.title = title.value;
      refreshPreview();
    });
    const exportHtml = h("button", { class: "btn primary", type: "button" }, "Télécharger la calculatrice (.html)");
    exportHtml.addEventListener("click", () => {
      const model = currentModel();
      download(`${stem(state.source?.name ?? "calculatrice")}.html`, renderPage(model.toJSON({ prune: true }), runtime, { subtitle: state.source?.name ?? "" }), "text/html");
    });
    const exportConfig = h("button", { class: "btn", type: "button" }, "Télécharger la configuration (.xlserve.json)");
    exportConfig.addEventListener("click", () => download(`${stem(state.source?.name ?? "model")}.xlserve.json`, `${JSON.stringify(currentConfig(), null, 2)}\n`, "application/json"));
    const n = state.source.name;
    side.append(
      h("section", { class: "panel" }, h("h3", {}, "Titre"), title),
      h("section", { class: "panel" }, h("h3", {}, "Paramètres", h("small", {}, "cellules saisies")), fieldList(state.inputs, (s) => s.kind), adder("input")),
      h("section", { class: "panel" }, h("h3", {}, "Résultats", h("small", {}, "cellules ou plages")), fieldList(state.outputs, () => "sortie"), adder("output")),
      h(
        "section",
        { class: "panel" },
        h("h3", {}, "Exporter"),
        h("div", { class: "exports" }, exportHtml, exportConfig),
        h("pre", { class: "cli" }, `# API JSON + page, rechargée à chaque enregistrement\nnpx xlserve serve ${n}\n\n# Calculatrice hors ligne\nnpx xlserve build ${n}`),
        h("div", { class: "note" }, "Placez le .xlserve.json à côté du classeur : la CLI le lit automatiquement."),
      ),
    );
  }

  const top = h(
    "header",
    { class: "top" },
    h("div", { class: "brand" }, h("b", {}, "xl", h("i", {}, "serve")), h("span", {}, "Votre modèle Excel devient une calculatrice web et une API")),
    h("a", { href: "https://github.com/finaritrak/xlserve" }, "GitHub →"),
  );
  app.replaceChildren(top, h("div", { class: "layout" }, side, h("main", { class: "preview", id: "preview" })));
  refreshPreview();
}

loadSample("pret");
