/**
 * Automatic detection of a model's inputs and outputs.
 *
 * Heuristics, in the spirit of how people lay out calculation sheets:
 * - an **input** is a constant cell that some formula references directly
 *   (not only through a range), next to a text label;
 * - an **output** is a formula cell with a text label on its left;
 * - defined names pointing at a single cell are always used, and give the id;
 * - data-validation lists turn inputs into choices, numeric validations give bounds.
 * @packageDocumentation
 */
import { isDateFormat, isPercentFormat } from "../engine/format.js";
import { FormulaSyntaxError, walkRefs, type Node } from "../engine/parser.js";
import { isError } from "../engine/values.js";
import { address } from "../xlsx/refs.js";
import type { Validation } from "../xlsx/reader.js";
import { cellKey, unpackKey, type CellState, type Location, type Store } from "./store.js";
import type { InputKind, InputSpec, OutputSpec } from "./types.js";

/** Data-validation rules of every sheet, resolved to locations. */
export type ValidationIndex = { loc: Location; rule: Validation }[];

/**
 * Build a lookup of validation rules.
 * @param store - The cell store.
 * @param bySheet - Rules per sheet, in sheet order.
 */
export function indexValidations(store: Store, bySheet: (Validation[] | undefined)[]): ValidationIndex {
  const out: ValidationIndex = [];
  bySheet.forEach((rules, sheet) => {
    for (const rule of rules ?? []) {
      for (const part of rule.sqref.split(/\s+/)) {
        const [a, b] = part.split(":");
        try {
          const s = store.sheets[sheet]?.name ?? "";
          const l1 = store.locate(`'${s.replace(/'/g, "''")}'!${a}`);
          const l2 = b ? store.locate(`'${s.replace(/'/g, "''")}'!${b}`) : l1;
          out.push({ loc: { sheet, r1: l1.r1, c1: l1.c1, r2: l2.r1, c2: l2.c1 }, rule });
        } catch {
          // Ignore malformed ranges.
        }
      }
    }
  });
  return out;
}

/** Turn a label into a `snake_case` identifier without accents. */
export function slugify(label: string): string {
  const s = label
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "")
    .slice(0, 40)
    .replace(/_+$/, "");
  return /^[0-9]/.test(s) ? `x_${s}` : s;
}

/** Make ids unique by appending `_2`, `_3`… to repeated ones. Mutates the specs. */
export function dedupeIds(specs: { id: string }[], taken = new Set<string>()): void {
  for (const s of specs) {
    let id = s.id || "value";
    for (let n = 2; taken.has(id); n++) id = `${s.id}_${n}`;
    s.id = id;
    taken.add(id);
  }
}

/** Clean a label: collapse spaces, drop a trailing colon or "=" sign. */
function tidy(s: string): string {
  return s.replace(/\s+/g, " ").replace(/\s*[:=]\s*$/, "").trim();
}

/** A constant text cell, usable as a label. */
function textAt(store: Store, sheet: number, row: number, col: number): string | undefined {
  if (row < 0 || col < 0) return undefined;
  const c = store.cell(cellKey(sheet, row, col));
  if (!c || c.f !== undefined || typeof c.v !== "string") return undefined;
  const t = tidy(c.v);
  return t && t.length <= 120 ? t : undefined;
}

/** True when a cell is empty. */
function empty(store: Store, sheet: number, row: number, col: number): boolean {
  const c = store.cell(cellKey(sheet, row, col));
  return !c || (c.f === undefined && (c.v === null || c.v === ""));
}

/**
 * Label of a cell: the text on its left (skipping one empty column), or with
 * `above`, the text right above it.
 */
export function labelOf(store: Store, key: number, above: boolean): string | undefined {
  const { sheet, row, col } = unpackKey(key);
  const left = textAt(store, sheet, row, col - 1) ?? (empty(store, sheet, row, col - 1) ? textAt(store, sheet, row, col - 2) : undefined);
  if (left) return left;
  return above ? textAt(store, sheet, row - 1, col) : undefined;
}

/**
 * True when a constant sits in a column of data (the cell below holds a
 * constant of the same type and the cell on the left no label): a table, not a field.
 */
function inDataColumn(store: Store, key: number): boolean {
  const { sheet, row, col } = unpackKey(key);
  const v = store.cell(key)?.v;
  const below = store.cell(cellKey(sheet, row + 1, col));
  if (!below || below.f !== undefined || typeof below.v !== typeof v) return false;
  return textAt(store, sheet, row, col - 1) === undefined;
}

/** A short text on the right of a cell, used as a unit ("€", "mois", "%"). */
function unitOf(store: Store, key: number): string | undefined {
  const { sheet, row, col } = unpackKey(key);
  const t = textAt(store, sheet, row, col + 1);
  return t && t.length <= 12 ? t : undefined;
}

/** Turn a defined name into a readable label (`Interest_Rate` → `Interest Rate`). */
function humanize(name: string): string {
  return name.replace(/[_.]+/g, " ").replace(/([a-z])([A-Z])/g, "$1 $2").trim();
}

/** Single cell a defined name points at, if any. */
function nameCell(store: Store, name: string): number | undefined {
  try {
    const loc = store.locate(name);
    return loc.r1 === loc.r2 && loc.c1 === loc.c2 ? cellKey(loc.sheet, loc.r1, loc.c1) : undefined;
  } catch {
    return undefined;
  }
}

/** Constant value of a cell referenced by a validation formula. */
function constantOf(store: Store, formula: string): number | undefined {
  const n = Number(formula);
  if (Number.isFinite(n)) return n;
  try {
    const loc = store.locate(formula);
    const v = store.cell(cellKey(loc.sheet, loc.r1, loc.c1))?.v;
    return typeof v === "number" ? v : undefined;
  } catch {
    return undefined;
  }
}

/** Apply a data-validation rule to an input spec. */
function applyValidation(store: Store, spec: InputSpec, rule: Validation): void {
  if (rule.type === "list" && rule.formula1) {
    const f = rule.formula1;
    let options: (string | number)[] = [];
    if (f.startsWith('"')) {
      options = f
        .slice(1, -1)
        .split(",")
        .map((s) => s.trim())
        .filter(Boolean);
    } else {
      try {
        const loc = store.locate(f);
        for (let r = loc.r1; r <= loc.r2; r++) {
          for (let c = loc.c1; c <= loc.c2; c++) {
            const v = store.cell(cellKey(loc.sheet, r, c))?.v;
            if (typeof v === "string" || typeof v === "number") options.push(v);
          }
        }
      } catch {
        // A list source we cannot read: keep the input as free text.
      }
    }
    if (options.length) {
      spec.kind = "choice";
      spec.options = [...new Set(options)];
    }
    return;
  }
  if (rule.type === "whole" || rule.type === "decimal") {
    const a = rule.formula1 !== undefined ? constantOf(store, rule.formula1) : undefined;
    const b = rule.formula2 !== undefined ? constantOf(store, rule.formula2) : undefined;
    const op = rule.operator ?? "between";
    if (op === "between") {
      if (a !== undefined) spec.min = a;
      if (b !== undefined) spec.max = b;
    } else if (op === "greaterThanOrEqual" || op === "greaterThan") {
      if (a !== undefined) spec.min = a;
    } else if (op === "lessThanOrEqual" || op === "lessThan") {
      if (a !== undefined) spec.max = a;
    }
    if (rule.type === "whole") spec.step = 1;
  }
}

/**
 * Build the input spec of a constant cell.
 * @param store - The cell store.
 * @param key - The cell.
 * @param validations - Validation rules, to find lists and bounds.
 * @param label - Label to use instead of the detected one.
 */
export function inputFromCell(store: Store, key: number, validations: ValidationIndex, label?: string): InputSpec {
  const cell = store.cell(key);
  const v = cell?.v ?? null;
  const nf = cell?.nf;
  let kind: InputKind = "number";
  if (typeof v === "boolean") kind = "boolean";
  else if (typeof v === "string") kind = "text";
  else if (nf && isDateFormat(nf)) kind = "date";
  else if (nf && isPercentFormat(nf)) kind = "percent";
  const text = label ?? labelOf(store, key, true) ?? store.address(key);
  const spec: InputSpec = {
    id: slugify(text) || slugify(store.address(key)),
    label: text,
    cell: store.address(key),
    kind,
    default: isError(v) ? null : v,
  };
  if (nf) spec.format = nf;
  const unit = unitOf(store, key);
  if (unit) spec.unit = unit;
  const { sheet, row, col } = unpackKey(key);
  const rule = validations.find((x) => x.loc.sheet === sheet && row >= x.loc.r1 && row <= x.loc.r2 && col >= x.loc.c1 && col <= x.loc.c2);
  if (rule) applyValidation(store, spec, rule.rule);
  return spec;
}

/**
 * Build the output spec of a formula cell.
 * @param store - The cell store.
 * @param key - The cell.
 * @param label - Label to use instead of the detected one.
 */
export function outputFromCell(store: Store, key: number, label?: string): OutputSpec {
  const text = label ?? labelOf(store, key, true) ?? store.address(key);
  const spec: OutputSpec = { id: slugify(text) || slugify(store.address(key)), label: text, cell: store.address(key) };
  const nf = store.cell(key)?.nf;
  if (nf) spec.format = nf;
  return spec;
}

/**
 * Build the output spec of a range, returned as a table. The first row is used
 * as the label when it holds text headers.
 */
export function outputFromRange(store: Store, loc: Location, label?: string): OutputSpec {
  const cell = store.locationAddress(loc);
  const above = textAt(store, loc.sheet, loc.r1 - 1, loc.c1);
  const text = label ?? above ?? `${store.sheets[loc.sheet]?.name ?? ""} ${address(loc.r1, loc.c1)}:${address(loc.r2, loc.c2)}`;
  return { id: slugify(text) || "table", label: text, cell };
}

/**
 * Detect inputs and outputs.
 * @param store - The cell store.
 * @param validations - Validation rules.
 */
export function detect(store: Store, validations: ValidationIndex): { inputs: InputSpec[]; outputs: OutputSpec[] } {
  // Constants referenced directly by a formula, and formulas referenced by others.
  const direct = new Set<number>();
  const referenced = new Set<number>();
  const visit = (node: Node, home: number) =>
    walkRefs(node, (ref) => {
      if (ref.type === "name") {
        const k = nameCell(store, ref.name);
        if (k !== undefined) direct.add(k);
        return;
      }
      if (ref.type !== "cell") return;
      const s = ref.sheet === undefined ? store.sheets[home] : store.sheet(ref.sheet);
      if (s) direct.add(cellKey(s.index, ref.row, ref.col));
    });
  const formulas = store.formulaKeys();
  for (const k of formulas) {
    const ast = store.ast(store.cell(k) as CellState);
    if (ast && !(ast instanceof FormulaSyntaxError)) visit(ast, unpackKey(k).sheet);
    for (const d of store.deps(k)) referenced.add(d);
  }

  const inputs = new Map<number, InputSpec>();
  const outputs = new Map<number, OutputSpec>();

  // Defined names first: they carry the author's own naming.
  for (const n of store.definedNames()) {
    const k = nameCell(store, n.name);
    if (k === undefined) continue;
    const c = store.cell(k);
    if (!c || store.sheets[unpackKey(k).sheet]?.hidden) continue;
    const label = labelOf(store, k, true) ?? humanize(n.name);
    if (c.f !== undefined) outputs.set(k, { ...outputFromCell(store, k, label), id: slugify(n.name) || "value" });
    else if (direct.has(k) && c.v !== null) inputs.set(k, { ...inputFromCell(store, k, validations, label), id: slugify(n.name) || "value" });
  }

  for (const k of direct) {
    if (inputs.has(k)) continue;
    const c = store.cell(k);
    if (!c || c.f !== undefined || c.v === null || isError(c.v)) continue;
    if (store.sheets[unpackKey(k).sheet]?.hidden) continue;
    const label = labelOf(store, k, true);
    if (!label || inDataColumn(store, k)) continue;
    inputs.set(k, inputFromCell(store, k, validations, label));
  }

  for (const k of formulas) {
    if (outputs.has(k) || store.sheets[unpackKey(k).sheet]?.hidden) continue;
    const label = labelOf(store, k, false);
    if (label) outputs.set(k, outputFromCell(store, k, label));
  }
  // No labelled formula: fall back to the formulas nothing else depends on.
  if (!outputs.size) {
    for (const k of formulas) {
      if (referenced.has(k) || store.sheets[unpackKey(k).sheet]?.hidden) continue;
      outputs.set(k, outputFromCell(store, k));
      if (outputs.size >= 20) break;
    }
  }

  const byKey = <T>(m: Map<number, T>) => [...m.entries()].sort((a, b) => a[0] - b[0]).map((e) => e[1]);
  const result = { inputs: byKey(inputs), outputs: byKey(outputs) };
  dedupeIds(result.inputs);
  dedupeIds(result.outputs, new Set(result.inputs.map((i) => i.id)));
  return result;
}

