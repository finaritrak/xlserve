/**
 * In-memory cell store: parsed formulas, defined names, dependency lookup and
 * demand-driven recalculation with cycle detection.
 * @packageDocumentation
 */
import { Evaluator, type EvalContext } from "../engine/evaluator.js";
import { builtinFunctions } from "../engine/functions/index.js";
import { FormulaSyntaxError, functionNames, parseFormula, walkRefs, type Node } from "../engine/parser.js";
import { ERR, ExcelError, toScalar, type Scalar, type Value } from "../engine/values.js";
import { address, parseAddress } from "../xlsx/refs.js";
import type { StoredName, StoredSheet } from "./types.js";

/** Functions whose result changes without any input changing. */
export const VOLATILE = new Set(["TODAY", "NOW", "RAND", "RANDBETWEEN"]);

/** Shared evaluator with the built-in function library. */
export const evaluator = new Evaluator(builtinFunctions());

/** Columns per row in a cell key (Excel's maximum). */
const COLS = 16_384;
/** Cells per sheet in a cell key (rows × columns, Excel's maximum). */
const CELLS = 1_048_576 * COLS;

/** Pack sheet index, row and column (all 0-based) into one number. */
export const cellKey = (sheet: number, row: number, col: number): number => sheet * CELLS + row * COLS + col;

/** Unpack a cell key built by {@link cellKey}. */
export function unpackKey(key: number): { sheet: number; row: number; col: number } {
  const sheet = Math.floor(key / CELLS);
  const rest = key - sheet * CELLS;
  return { sheet, row: Math.floor(rest / COLS), col: rest % COLS };
}

/** A cell in the store. */
export interface CellState {
  /** Constant value, or the cached result of a formula (`ExcelError` for cached errors). */
  v: Scalar;
  /** Formula text, without "=". */
  f?: string;
  /** Parsed formula, or the syntax error that prevented parsing. Filled lazily. */
  ast?: Node | FormulaSyntaxError;
  /** Number format code. */
  nf?: string;
  /** Formula cells this formula depends on. Filled lazily. */
  deps?: number[];
}

/** A sheet in the store. */
export interface SheetState {
  /** Position of the sheet in the workbook. */
  index: number;
  /** Sheet name. */
  name: string;
  /** Used rows in the original workbook. */
  rows: number;
  /** Used columns in the original workbook. */
  cols: number;
  /** True for hidden sheets. */
  hidden: boolean;
  /** Cells keyed by {@link cellKey}. */
  cells: Map<number, CellState>;
  /** Rows of formula cells, grouped by column and sorted, for range dependency lookups. */
  formulaRows: Map<number, number[]>;
}

/** A parsed sheet-qualified address or range. */
export interface Location {
  /** Sheet index. */
  sheet: number;
  /** First row, 0-based. */
  r1: number;
  /** First column, 0-based. */
  c1: number;
  /** Last row (equal to `r1` for a single cell). */
  r2: number;
  /** Last column (equal to `c1` for a single cell). */
  c2: number;
}

/** Thrown when an address or name cannot be resolved. */
export class AddressError extends Error {}

/** Holds the workbook content and evaluates cells on demand. */
export class Store {
  /** Sheets in workbook order. */
  readonly sheets: SheetState[] = [];
  private readonly byName = new Map<string, SheetState>();
  private readonly names = new Map<string, { def: StoredName; ast?: Node }>();

  /**
   * Build a store from serialised sheets and names.
   * @param sheets - Sheets with cells keyed by A1 address.
   * @param names - Defined names.
   */
  constructor(sheets: StoredSheet[], names: StoredName[]) {
    sheets.forEach((s, index) => {
      const state: SheetState = { index, name: s.name, rows: s.rows, cols: s.cols, hidden: !!s.hidden, cells: new Map(), formulaRows: new Map() };
      for (const [a, c] of Object.entries(s.cells)) {
        const { row, col } = parseAddress(a);
        const cell: CellState = { v: c.e ? ExcelError.of(c.e as never) : (c.v ?? null) };
        if (c.f !== undefined) {
          cell.f = c.f;
          const list = state.formulaRows.get(col) ?? [];
          list.push(row);
          state.formulaRows.set(col, list);
        }
        if (c.nf) cell.nf = c.nf;
        state.cells.set(cellKey(index, row, col), cell);
      }
      for (const list of state.formulaRows.values()) list.sort((a, b) => a - b);
      this.sheets.push(state);
      this.byName.set(s.name.toUpperCase(), state);
    });
    for (const n of names) this.names.set(nameKey(n.name, n.sheet), { def: n });
  }

  /** Find a sheet by name (case-insensitive). */
  sheet(name: string): SheetState | undefined {
    return this.byName.get(name.toUpperCase());
  }

  /** The cell at a key, if it holds anything. */
  cell(key: number): CellState | undefined {
    const { sheet } = unpackKey(key);
    return this.sheets[sheet]?.cells.get(key);
  }

  /** Parsed formula of a cell (cached); `undefined` for constants. */
  ast(cell: CellState): Node | FormulaSyntaxError | undefined {
    if (cell.f === undefined) return undefined;
    if (cell.ast === undefined) {
      try {
        cell.ast = parseFormula(cell.f);
      } catch (e) {
        cell.ast = e instanceof FormulaSyntaxError ? e : new FormulaSyntaxError(String(e), cell.f, 0);
      }
    }
    return cell.ast;
  }

  /** Parsed definition of a defined name; sheet-local names take precedence. */
  name(name: string, sheet: string): Node | undefined {
    const entry = this.names.get(nameKey(name, sheet)) ?? this.names.get(nameKey(name));
    if (!entry) return undefined;
    if (!entry.ast) {
      try {
        entry.ast = parseFormula(entry.def.ref);
      } catch {
        entry.ast = { type: "error", value: ERR.NAME };
      }
    }
    return entry.ast;
  }

  /** All defined names. */
  definedNames(): StoredName[] {
    return [...this.names.values()].map((n) => n.def);
  }

  /** Format a cell key as a sheet-qualified address. */
  address(key: number): string {
    const { sheet, row, col } = unpackKey(key);
    return `${quoteSheet(this.sheets[sheet]?.name ?? "?")}!${address(row, col)}`;
  }

  /** Format a location as a sheet-qualified address or range. */
  locationAddress(loc: Location): string {
    const sheet = quoteSheet(this.sheets[loc.sheet]?.name ?? "?");
    const a = address(loc.r1, loc.c1);
    return loc.r1 === loc.r2 && loc.c1 === loc.c2 ? `${sheet}!${a}` : `${sheet}!${a}:${address(loc.r2, loc.c2)}`;
  }

  /**
   * Resolve an address (`B3`, `Sheet1!B3`, `'My sheet'!A1:C9`) or a defined name.
   * @param ref - Address, range or defined name.
   * @param home - Sheet index used for unqualified addresses (default: the first sheet).
   * @throws {@link AddressError} when it cannot be resolved.
   */
  locate(ref: string, home = 0): Location {
    const text = ref.trim().replace(/^=/, "");
    let node: Node;
    try {
      node = parseFormula(text);
    } catch {
      throw new AddressError(`Invalid address: ${ref}`);
    }
    if (node.type === "name") {
      const def = this.name(node.name, this.sheets[home]?.name ?? "");
      if (!def) throw new AddressError(`Unknown name or address: ${ref}`);
      node = def;
    }
    const sheetOf = (s: string | undefined): number => {
      if (s === undefined) return home;
      const st = this.sheet(s);
      if (!st) throw new AddressError(`Unknown sheet in ${ref}`);
      return st.index;
    };
    if (node.type === "cell") {
      return { sheet: sheetOf(node.sheet), r1: node.row, c1: node.col, r2: node.row, c2: node.col };
    }
    if (node.type === "range" && node.r1 !== null && node.c1 !== null && node.r2 !== null && node.c2 !== null) {
      return { sheet: sheetOf(node.sheet), r1: node.r1, c1: node.c1, r2: node.r2, c2: node.c2 };
    }
    throw new AddressError(`Not a cell or a bounded range: ${ref}`);
  }

  /**
   * Formula cells referenced by a cell's formula, through cells, ranges and names.
   * Constants are left out: they never need to be computed first.
   */
  deps(key: number): number[] {
    const cell = this.cell(key);
    if (!cell || cell.f === undefined) return [];
    if (cell.deps) return cell.deps;
    const out = new Set<number>();
    const ast = this.ast(cell);
    if (ast && !(ast instanceof FormulaSyntaxError)) {
      const home = unpackKey(key).sheet;
      this.collect(ast, home, out, 0);
    }
    out.delete(key);
    cell.deps = [...out];
    return cell.deps;
  }

  /** Add the formula cells a node refers to into `out`. */
  private collect(node: Node, home: number, out: Set<number>, depth: number): void {
    walkRefs(node, (ref) => {
      const sheet = ref.sheet === undefined ? this.sheets[home] : this.sheet(ref.sheet);
      if (ref.type === "name") {
        const def = this.name(ref.name, this.sheets[home]?.name ?? "");
        if (def && depth < 16) this.collect(def, home, out, depth + 1);
        return;
      }
      if (!sheet) return;
      if (ref.type === "cell") {
        const k = cellKey(sheet.index, ref.row, ref.col);
        if (sheet.cells.get(k)?.f !== undefined) out.add(k);
        return;
      }
      const r1 = ref.r1 ?? 0;
      const r2 = ref.r2 ?? Math.max(sheet.rows - 1, 0);
      const c1 = ref.c1 ?? 0;
      const c2 = ref.c2 ?? Math.max(sheet.cols - 1, 0);
      const addColumn = (col: number, rows: number[]) => {
        let i = lowerBound(rows, r1);
        for (; i < rows.length && (rows[i] as number) <= r2; i++) out.add(cellKey(sheet.index, rows[i] as number, col));
      };
      if (c2 - c1 + 1 <= sheet.formulaRows.size) {
        for (let c = c1; c <= c2; c++) {
          const rows = sheet.formulaRows.get(c);
          if (rows) addColumn(c, rows);
        }
      } else {
        for (const [c, rows] of sheet.formulaRows) if (c >= c1 && c <= c2) addColumn(c, rows);
      }
    });
  }

  /** Every cell key, formula or constant, read by a cell's formula (ranges expanded). */
  precedents(key: number): number[] {
    const cell = this.cell(key);
    const ast = cell ? this.ast(cell) : undefined;
    if (!ast || ast instanceof FormulaSyntaxError) return [];
    const out = new Set<number>();
    const home = unpackKey(key).sheet;
    const visit = (node: Node, depth: number) =>
      walkRefs(node, (ref) => {
        if (ref.type === "name") {
          const def = this.name(ref.name, this.sheets[home]?.name ?? "");
          if (def && depth < 16) visit(def, depth + 1);
          return;
        }
        const sheet = ref.sheet === undefined ? this.sheets[home] : this.sheet(ref.sheet);
        if (!sheet) return;
        if (ref.type === "cell") {
          out.add(cellKey(sheet.index, ref.row, ref.col));
          return;
        }
        const r1 = ref.r1 ?? 0;
        const r2 = Math.min(ref.r2 ?? sheet.rows - 1, sheet.rows - 1);
        const c1 = ref.c1 ?? 0;
        const c2 = Math.min(ref.c2 ?? sheet.cols - 1, sheet.cols - 1);
        for (const k of sheet.cells.keys()) {
          const p = unpackKey(k);
          if (p.row >= r1 && p.row <= r2 && p.col >= c1 && p.col <= c2) out.add(k);
        }
      });
    visit(ast, 0);
    return [...out];
  }

  /**
   * Order formula cells so that every cell comes after the formula cells it
   * depends on (iterative depth-first search, safe for long chains).
   * @param roots - Cells to compute.
   */
  order(roots: Iterable<number>): number[] {
    const out: number[] = [];
    const seen = new Set<number>();
    for (const root of roots) {
      if (seen.has(root) || this.cell(root)?.f === undefined) continue;
      seen.add(root);
      const stack: [number, number[], number][] = [[root, this.deps(root), 0]];
      while (stack.length) {
        const top = stack[stack.length - 1] as [number, number[], number];
        if (top[2] < top[1].length) {
          const d = top[1][top[2]++] as number;
          if (!seen.has(d)) {
            seen.add(d);
            stack.push([d, this.deps(d), 0]);
          }
        } else {
          stack.pop();
          out.push(top[0]);
        }
      }
    }
    return out;
  }

  /** Keys of every formula cell, in workbook order. */
  formulaKeys(): number[] {
    const out: number[] = [];
    for (const s of this.sheets) for (const [k, c] of s.cells) if (c.f !== undefined) out.push(k);
    return out;
  }

  /** Function names used in formulas that the engine does not implement, with the cells using them. */
  unsupported(): Map<string, string[]> {
    const known = evaluator.functions;
    const out = new Map<string, string[]>();
    for (const k of this.formulaKeys()) {
      const ast = this.ast(this.cell(k) as CellState);
      if (!ast || ast instanceof FormulaSyntaxError) continue;
      for (const fn of functionNames(ast)) {
        if (known.has(fn)) continue;
        const list = out.get(fn) ?? [];
        list.push(this.address(k));
        out.set(fn, list);
      }
    }
    return out;
  }

  /** Formula cells whose text could not be parsed. */
  syntaxErrors(): { cell: string; formula: string; message: string }[] {
    const out: { cell: string; formula: string; message: string }[] = [];
    for (const k of this.formulaKeys()) {
      const c = this.cell(k) as CellState;
      const ast = this.ast(c);
      if (ast instanceof FormulaSyntaxError) out.push({ cell: this.address(k), formula: c.f ?? "", message: ast.message });
    }
    return out;
  }

  /** True when a formula calls a volatile function (directly, not through precedents). */
  isVolatile(key: number): boolean {
    const c = this.cell(key);
    const ast = c ? this.ast(c) : undefined;
    if (!ast || ast instanceof FormulaSyntaxError) return false;
    for (const fn of functionNames(ast)) if (VOLATILE.has(fn)) return true;
    return false;
  }

  /**
   * Start a calculation session.
   * @param overrides - Values replacing constant cells (the model inputs).
   * @param now - Current date-time as an Excel serial, for TODAY() and NOW().
   */
  session(overrides: Map<number, Scalar>, now: number): Session {
    return new Session(this, overrides, now);
  }
}

/** One recalculation: memoises computed cells and detects circular references. */
export class Session {
  private readonly memo = new Map<number, Value>();
  private readonly active = new Set<number>();

  /**
   * @param store - Cells to compute.
   * @param overrides - Values replacing constant cells.
   * @param now - Excel serial returned by NOW().
   */
  constructor(
    private readonly store: Store,
    private readonly overrides: Map<number, Scalar>,
    private readonly now: number,
  ) {}

  /**
   * Compute cells in dependency order first, so that later lookups hit the memo
   * instead of recursing deeply.
   */
  prepare(roots: Iterable<number>): this {
    for (const k of this.store.order(roots)) this.value(k);
    return this;
  }

  /** Full value of a cell (a matrix for array formulas). */
  value(key: number): Value {
    const o = this.overrides.get(key);
    if (o !== undefined) return o;
    const cell = this.store.cell(key);
    if (!cell) return null;
    if (cell.f === undefined) return cell.v;
    const hit = this.memo.get(key);
    if (hit !== undefined) return hit;
    if (this.active.has(key)) return ERR.CIRC;
    this.active.add(key);
    let v: Value;
    const ast = this.store.ast(cell);
    if (!ast || ast instanceof FormulaSyntaxError) v = ERR.NAME;
    else {
      const { sheet, row, col } = unpackKey(key);
      v = evaluator.evaluate(ast, this.context(sheet, row, col));
      if (v === null) v = 0; // a formula pointing at an empty cell shows 0
    }
    this.active.delete(key);
    this.memo.set(key, v);
    return v;
  }

  /** Scalar value of a cell: the top-left element of array results. */
  scalar(key: number): Scalar {
    return toScalar(this.value(key));
  }

  /** Evaluation context for a formula in a given cell. */
  private context(sheet: number, row: number, col: number): EvalContext {
    const store = this.store;
    const home = store.sheets[sheet] as SheetState;
    return {
      sheet: home.name,
      row,
      col,
      cell: (name, r, c) => {
        const s = name === home.name ? home : store.sheet(name);
        if (!s) return ERR.REF;
        return this.scalar(cellKey(s.index, r, c));
      },
      bounds: (name) => {
        const s = name === home.name ? home : store.sheet(name);
        return s ? { rows: s.rows, cols: s.cols } : undefined;
      },
      name: (name, sheetName) => store.name(name, sheetName),
      now: () => this.now,
    };
  }
}

/** Map key of a defined name, optionally local to a sheet. */
function nameKey(name: string, sheet?: string): string {
  return `${(sheet ?? "").toUpperCase()}\u0000${name.toUpperCase()}`;
}

/** Quote a sheet name for use in an address when needed. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_][\w.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** Index of the first element `>= x` in a sorted array. */
function lowerBound(a: number[], x: number): number {
  let lo = 0;
  let hi = a.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((a[mid] as number) < x) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

