/**
 * A calculation model built from a workbook: typed inputs in, formatted outputs out.
 * @packageDocumentation
 */
import { EN, FR, formatNumber } from "../engine/format.js";
import { ExcelError, clean, dateToSerial, isError, jsDateToSerial, type Scalar } from "../engine/values.js";
import { address } from "../xlsx/refs.js";
import { readXlsx, type Workbook } from "../xlsx/reader.js";
import { dedupeIds, detect, indexValidations, inputFromCell, outputFromCell, outputFromRange, slugify, type ValidationIndex } from "./detect.js";
import { AddressError, Store, cellKey, unpackKey, type Location } from "./store.js";
import type { CalcResult, Config, ConfigEntry, InputIssue, InputSpec, ModelData, OutputSpec, OutputValue, StoredCell, StoredSheet } from "./types.js";

/** Thrown by {@link Model.calculate} when some input values are invalid. */
export class InputError extends Error {
  /**
   * @param issues - One entry per invalid input.
   */
  constructor(readonly issues: InputIssue[]) {
    super(issues.map((i) => `${i.id}: ${i.message}`).join("; "));
  }
}

/** Thrown when a configuration entry cannot be applied. */
export class ConfigError extends Error {}

/** Options for {@link Model.fromWorkbook} and {@link Model.fromXlsx}. */
export interface BuildOptions {
  /** Title used when the configuration has none (usually the file name). */
  title?: string;
  /** Configuration overriding the detected inputs and outputs. */
  config?: Config;
}

/** Options for {@link Model.calculate}. */
export interface CalcOptions {
  /** Current time for TODAY() and NOW() (default: the real clock). */
  now?: Date | number;
}

/** One formula whose recomputed value differs from the value saved in the file. */
export interface Mismatch {
  /** Sheet-qualified address. */
  cell: string;
  /** Formula text. */
  formula: string;
  /** Value saved by the spreadsheet application. */
  expected: Scalar | string;
  /** Value computed by xlserve. */
  actual: Scalar | string;
}

/** Result of {@link Model.verify}. */
export interface VerifyReport {
  /** Formulas compared with their saved value. */
  checked: number;
  /** Formulas left out (no saved value, or depending on TODAY/NOW/RAND). */
  skipped: number;
  /** Formulas whose value differs. */
  mismatches: Mismatch[];
}

/** Summary of a model, as printed by `xlserve scan`. */
export interface ScanReport {
  /** Model title. */
  title: string;
  /** Sheets with their formula counts. */
  sheets: { name: string; formulas: number; hidden: boolean }[];
  /** Inputs. */
  inputs: InputSpec[];
  /** Outputs. */
  outputs: OutputSpec[];
  /** Functions used but not implemented, with the cells using them. */
  unsupported: { name: string; cells: string[] }[];
  /** Formulas that could not be parsed. */
  syntaxErrors: { cell: string; formula: string; message: string }[];
}

/** A workbook turned into a function: inputs → outputs. */
export class Model {
  /** Title shown on the calculator. */
  readonly title: string;
  /** Locale used to format outputs. */
  readonly locale: "fr" | "en";
  /** Inputs, in sheet order. */
  readonly inputs: InputSpec[];
  /** Outputs, in sheet order. */
  readonly outputs: OutputSpec[];
  /** Cells of the workbook. */
  readonly store: Store;
  private readonly data: ModelData;
  private readonly inputKeys: number[];
  private readonly outputLocs: Location[];
  private plan?: number[];

  /**
   * Load a model from its JSON form (see {@link Model.toJSON}).
   * @throws {@link ConfigError} when an input or output address is invalid.
   */
  constructor(data: ModelData) {
    if (data.format !== "xlserve/1") throw new ConfigError(`Unsupported model format: ${String(data.format)}`);
    this.data = data;
    this.title = data.title;
    this.locale = data.locale;
    this.inputs = data.inputs;
    this.outputs = data.outputs;
    this.store = new Store(data.sheets, data.names);
    this.inputKeys = data.inputs.map((i) => {
      const loc = this.resolve(i.cell, `input "${i.id}"`);
      return cellKey(loc.sheet, loc.r1, loc.c1);
    });
    this.outputLocs = data.outputs.map((o) => this.resolve(o.cell, `output "${o.id}"`));
  }

  /** Same as the constructor; reads better at call sites. */
  static fromJSON(data: ModelData): Model {
    return new Model(data);
  }

  /**
   * Build a model from an `.xlsx` file.
   * @param bytes - File content.
   * @param options - Title and configuration.
   */
  static fromXlsx(bytes: Uint8Array | ArrayBuffer, options: BuildOptions = {}): Model {
    return Model.fromWorkbook(readXlsx(bytes), options);
  }

  /**
   * Build a model from a parsed workbook: detect inputs and outputs, then apply
   * the configuration.
   */
  static fromWorkbook(wb: Workbook, options: BuildOptions = {}): Model {
    const sheets: StoredSheet[] = wb.sheets.map((s) => {
      const cells: Record<string, StoredCell> = {};
      s.rows.forEach((row, r) =>
        row.forEach((c, col) => {
          if (!c) return;
          const out: StoredCell = {};
          if (c.v !== null) out.v = c.v;
          if (c.e) out.e = c.e;
          // LibreOffice saves a typed TRUE/FALSE as the formula TRUE()/FALSE(): keep it a constant.
          const literal = c.f !== undefined ? /^(TRUE|FALSE)(\(\))?$/i.exec(c.f.trim()) : null;
          if (literal) out.v = (literal[1] as string).toUpperCase() === "TRUE";
          else if (c.f !== undefined) out.f = c.f;
          if (c.nf) out.nf = c.nf;
          cells[address(r, col)] = out;
        }),
      );
      return { name: s.name, rows: s.nRows, cols: s.nCols, ...(s.hidden ? { hidden: true } : {}), cells };
    });
    const store = new Store(sheets, wb.names);
    const validations = indexValidations(
      store,
      wb.sheets.map((s) => s.validations),
    );
    const config = options.config ?? {};
    const detected = detect(store, validations);
    // Unqualified addresses in the configuration refer to the main sheet: the one holding the first detected field.
    const first = detected.inputs[0]?.cell ?? detected.outputs[0]?.cell;
    const home = first ? store.locate(first).sheet : 0;
    const inputs = config.inputs ? configInputs(store, config.inputs, detected.inputs, validations, home) : detected.inputs;
    const outputs = config.outputs ? configOutputs(store, config.outputs, detected.outputs, home) : detected.outputs;
    return new Model({
      format: "xlserve/1",
      title: config.title ?? options.title ?? "Calculator",
      locale: config.locale ?? "fr",
      sheets,
      names: wb.names,
      inputs,
      outputs,
    });
  }

  /** Resolve an address, wrapping errors with some context. */
  private resolve(ref: string, what: string): Location {
    try {
      return this.store.locate(ref);
    } catch (e) {
      throw new ConfigError(`${what}: ${(e as Error).message}`);
    }
  }

  /**
   * Check and coerce input values.
   * @param values - Values keyed by input id; missing ones take their default.
   * @returns The coerced values and the list of problems.
   */
  validate(values: Record<string, unknown>): { values: Record<string, Scalar>; issues: InputIssue[] } {
    const out: Record<string, Scalar> = {};
    const issues: InputIssue[] = [];
    const known = new Set(this.inputs.map((i) => i.id));
    for (const id of Object.keys(values)) if (!known.has(id)) issues.push({ id, code: "unknown", message: "unknown input" });
    for (const spec of this.inputs) {
      const r = coerce(spec, values[spec.id]);
      if (typeof r === "object" && r !== null && !isError(r)) issues.push({ id: spec.id, ...r });
      else out[spec.id] = r as Scalar;
    }
    return { values: out, issues };
  }

  /**
   * Compute the outputs for a set of input values.
   * @param values - Values keyed by input id; missing ones take their default.
   * @throws {@link InputError} when a value is invalid.
   */
  calculate(values: Record<string, unknown> = {}, options: CalcOptions = {}): CalcResult {
    const { values: coerced, issues } = this.validate(values);
    if (issues.length) throw new InputError(issues);
    const overrides = new Map<number, Scalar>();
    this.inputs.forEach((spec, i) => overrides.set(this.inputKeys[i] as number, coerced[spec.id] ?? null));
    const now = options.now === undefined ? jsDateToSerial(new Date()) : typeof options.now === "number" ? options.now : jsDateToSerial(options.now);
    const session = this.store.session(overrides, now);
    this.plan ??= this.store.order(this.outputLocs.flatMap((l) => cellsOf(l)));
    session.prepare(this.plan);

    const outputs: Record<string, OutputValue> = {};
    this.outputs.forEach((spec, i) => {
      const loc = this.outputLocs[i] as Location;
      const single = loc.r1 === loc.r2 && loc.c1 === loc.c2;
      if (single) {
        const key = cellKey(loc.sheet, loc.r1, loc.c1);
        outputs[spec.id] = this.present(session.scalar(key), this.store.cell(key)?.nf);
        return;
      }
      const rows: (number | string | boolean | null)[][] = [];
      const texts: string[][] = [];
      for (let r = loc.r1; r <= loc.r2; r++) {
        const row: (number | string | boolean | null)[] = [];
        const trow: string[] = [];
        for (let c = loc.c1; c <= loc.c2; c++) {
          const key = cellKey(loc.sheet, r, c);
          const v = this.present(session.scalar(key), this.store.cell(key)?.nf);
          row.push(v.error ?? v.value);
          trow.push(v.text);
        }
        rows.push(row);
        texts.push(trow);
      }
      outputs[spec.id] = { value: null, text: "", rows, texts };
    });
    return { outputs, inputs: coerced as CalcResult["inputs"] };
  }

  /** Turn a computed value into an {@link OutputValue}. */
  private present(v: Scalar, nf: string | undefined): OutputValue {
    const locale = this.locale === "fr" ? FR : EN;
    if (isError(v)) return { value: null, error: v.code, text: v.code };
    if (v === null) return { value: null, text: "" };
    if (typeof v === "boolean") return { value: v, text: this.locale === "fr" ? (v ? "VRAI" : "FAUX") : v ? "TRUE" : "FALSE" };
    if (typeof v === "string") return { value: v, text: v };
    const n = clean(v);
    return { value: n, text: formatNumber(n, nf ?? "General", locale) };
  }

  /**
   * Recompute every formula and compare with the values saved in the file.
   * This shows how faithfully xlserve reproduces the spreadsheet application.
   */
  verify(): VerifyReport {
    const keys = this.store.formulaKeys();
    const session = this.store.session(new Map(), jsDateToSerial(new Date()));
    const order = this.store.order(keys);
    session.prepare(order);
    const volatile = new Set<number>();
    for (const k of order) {
      if (this.store.isVolatile(k) || this.store.deps(k).some((d) => volatile.has(d))) volatile.add(k);
    }
    const report: VerifyReport = { checked: 0, skipped: 0, mismatches: [] };
    for (const k of keys) {
      const cell = this.store.cell(k);
      if (!cell || volatile.has(k) || cell.v === null) {
        report.skipped++;
        continue;
      }
      report.checked++;
      const actual = session.scalar(k);
      if (!same(cell.v, actual)) {
        report.mismatches.push({ cell: this.store.address(k), formula: cell.f ?? "", expected: show(cell.v), actual: show(actual) });
      }
    }
    return report;
  }

  /** Summary of the model for `xlserve scan`. */
  scan(): ScanReport {
    return {
      title: this.title,
      sheets: this.store.sheets.map((s) => ({
        name: s.name,
        formulas: [...s.cells.values()].filter((c) => c.f !== undefined).length,
        hidden: s.hidden,
      })),
      inputs: this.inputs,
      outputs: this.outputs,
      unsupported: [...this.store.unsupported()].map(([name, cells]) => ({ name, cells })),
      syntaxErrors: this.store.syntaxErrors(),
    };
  }

  /**
   * JSON form of the model.
   * @param options.prune - Keep only the cells the outputs depend on, and drop
   *   cached formula results (for smaller standalone pages). Default `false`.
   */
  toJSON(options: { prune?: boolean } = {}): ModelData {
    if (!options.prune) return this.data;
    const needed = new Set<number>(this.inputKeys);
    const queue = this.outputLocs.flatMap((l) => cellsOf(l));
    while (queue.length) {
      const k = queue.pop() as number;
      if (needed.has(k) && !this.inputKeys.includes(k)) continue;
      needed.add(k);
      for (const p of this.store.precedents(k)) if (!needed.has(p)) queue.push(p);
    }
    const sheets: StoredSheet[] = this.data.sheets.map((s) => ({ ...s, cells: {} }));
    for (const k of needed) {
      const cell = this.store.cell(k);
      if (!cell) continue;
      const { sheet, row, col } = unpackKey(k);
      const out: StoredCell = {};
      if (cell.f !== undefined) out.f = cell.f;
      else if (isError(cell.v)) out.e = cell.v.code;
      else if (cell.v !== null) out.v = cell.v;
      if (cell.nf) out.nf = cell.nf;
      (sheets[sheet] as StoredSheet).cells[address(row, col)] = out;
    }
    return { ...this.data, sheets };
  }
}

/** Keys of every cell in a location. */
function cellsOf(loc: Location): number[] {
  const out: number[] = [];
  for (let r = loc.r1; r <= loc.r2; r++) for (let c = loc.c1; c <= loc.c2; c++) out.push(cellKey(loc.sheet, r, c));
  return out;
}

/** Locate a configuration entry, with a helpful error. */
function locateEntry(store: Store, cell: string, home: number): Location {
  try {
    return store.locate(cell, home);
  } catch (e) {
    if (e instanceof AddressError) throw new ConfigError(`Configuration: ${e.message}`);
    throw e;
  }
}

/**
 * Copy the defined fields of an override onto a spec. A new label without an
 * explicit id also renames the id.
 */
function merge<T extends { id: string; label: string }>(base: T, override: Partial<T>): T {
  const out = { ...base } as Record<string, unknown>;
  for (const [k, v] of Object.entries(override)) if (v !== undefined) out[k] = v;
  if (override.label !== undefined && override.id === undefined) out.id = slugify(override.label) || base.id;
  return out as T;
}

/** Resolve the `inputs` list of a configuration. */
function configInputs(store: Store, entries: ConfigEntry<InputSpec>[], detected: InputSpec[], validations: ValidationIndex, home: number): InputSpec[] {
  const specs = entries.map((e) => {
    const ref = typeof e === "string" ? e : e.cell;
    const byId = typeof e === "string" ? detected.find((d) => d.id === e) : undefined;
    let base = byId;
    if (!base) {
      const loc = locateEntry(store, ref, home);
      const key = cellKey(loc.sheet, loc.r1, loc.c1);
      const addr = store.address(key);
      base = detected.find((d) => d.cell === addr) ?? inputFromCell(store, key, validations);
      if (store.cell(key)?.f !== undefined) throw new ConfigError(`Configuration: input ${ref} is a formula cell`);
    }
    return typeof e === "string" ? { ...base } : merge(base, { ...e, cell: base.cell });
  });
  dedupeIds(specs);
  return specs;
}

/** Resolve the `outputs` list of a configuration. */
function configOutputs(store: Store, entries: ConfigEntry<OutputSpec>[], detected: OutputSpec[], home: number): OutputSpec[] {
  const specs = entries.map((e) => {
    const ref = typeof e === "string" ? e : e.cell;
    let base = typeof e === "string" ? detected.find((d) => d.id === e) : undefined;
    if (!base) {
      const loc = locateEntry(store, ref, home);
      const single = loc.r1 === loc.r2 && loc.c1 === loc.c2;
      const key = cellKey(loc.sheet, loc.r1, loc.c1);
      base = single ? (detected.find((d) => d.cell === store.address(key)) ?? outputFromCell(store, key)) : outputFromRange(store, loc);
    }
    return typeof e === "string" ? { ...base } : merge(base, { ...e, cell: base.cell });
  });
  dedupeIds(specs);
  return specs;
}

/** Parse a number typed by a person: spaces, decimal comma and a trailing "%" allowed. */
function parseNumber(raw: string): number | undefined {
  let s = raw.replace(/[\s  ]/g, "");
  let scale = 1;
  if (s.endsWith("%")) {
    s = s.slice(0, -1);
    scale = 0.01;
  }
  if (/^-?\d+,\d+$/.test(s)) s = s.replace(",", ".");
  else if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) s = s.replace(/,/g, "");
  if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s)) return undefined;
  return Number(s) * scale;
}

/** Parse a date: ISO `2026-12-07` or French `07/12/2026`. */
function parseDate(raw: string): number | undefined {
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(raw.trim());
  if (m) return dateToSerial(Number(m[1]), Number(m[2]), Number(m[3]));
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(raw.trim());
  if (m) return dateToSerial(Number(m[3]), Number(m[2]), Number(m[1]));
  return undefined;
}

/** Why a value was rejected. */
type Problem = Omit<InputIssue, "id">;

/** Coerce one input value according to its spec. */
function coerce(spec: InputSpec, raw: unknown): Scalar | Problem {
  if (raw === undefined || raw === null || raw === "") return spec.default;
  switch (spec.kind) {
    case "boolean": {
      if (typeof raw === "boolean") return raw;
      const s = String(raw).trim().toLowerCase();
      if (["true", "1", "yes", "oui", "vrai"].includes(s)) return true;
      if (["false", "0", "no", "non", "faux"].includes(s)) return false;
      return { code: "boolean", message: "expected a boolean" };
    }
    case "text":
      return typeof raw === "object" ? { code: "text", message: "expected text" } : String(raw);
    case "choice": {
      const options = spec.options ?? [];
      const hit = options.find((o) => String(o).toLowerCase() === String(raw).trim().toLowerCase() || (typeof o === "number" && o === Number(raw)));
      return hit ?? { code: "choice", message: `expected one of: ${options.join(", ")}` };
    }
    case "date": {
      const n = typeof raw === "number" ? raw : typeof raw === "string" ? parseDate(raw) : undefined;
      return n === undefined || !Number.isFinite(n) ? { code: "date", message: "expected a date (YYYY-MM-DD)" } : bounds(spec, n);
    }
    default: {
      const n = typeof raw === "number" ? raw : typeof raw === "string" ? parseNumber(raw) : undefined;
      if (n === undefined || !Number.isFinite(n)) return { code: "number", message: "expected a number" };
      return bounds(spec, n);
    }
  }
}

/** Check min, max and whole-number constraints. */
function bounds(spec: InputSpec, n: number): number | Problem {
  if (spec.min !== undefined && n < spec.min) return { code: "min", message: `must be at least ${spec.min}`, limit: spec.min };
  if (spec.max !== undefined && n > spec.max) return { code: "max", message: `must be at most ${spec.max}`, limit: spec.max };
  if (spec.step === 1 && !Number.isInteger(n)) return { code: "integer", message: "must be a whole number" };
  return n;
}

/** True when a recomputed value matches the saved one. */
function same(expected: Scalar, actual: Scalar): boolean {
  if (isError(expected) || isError(actual)) return isError(expected) && isError(actual) && expected.code === actual.code;
  if (typeof expected === "number" && typeof actual === "number") {
    return Math.abs(expected - actual) <= 1e-9 * Math.max(1, Math.abs(expected));
  }
  if (expected === "" && (actual === null || actual === "")) return true;
  return expected === actual;
}

/** Printable form of a value in reports. */
function show(v: Scalar): Scalar | string {
  return v instanceof ExcelError ? v.code : v;
}

