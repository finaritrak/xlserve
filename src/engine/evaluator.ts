/**
 * Evaluate a formula syntax tree against cell values.
 *
 * Array semantics follow modern Excel (dynamic arrays): operators and most
 * scalar functions work element-wise on ranges, and a cell shows the top-left
 * element of an array result.
 * @packageDocumentation
 */
import type { BinaryOp, Node } from "./parser.js";
import { ERR, ExcelError, Matrix, clean, isError, toNumber, toScalar, toText, type Scalar, type Value } from "./values.js";

/** What the evaluator needs from the outside world. */
export interface EvalContext {
  /** Sheet of the cell being computed (for unqualified references). */
  sheet: string;
  /** Row of the cell being computed, 0-based (for ROW()). */
  row: number;
  /** Column of the cell being computed, 0-based (for COLUMN()). */
  col: number;
  /** Value of a cell; `null` when empty. Must return `#REF!` for unknown sheets. */
  cell(sheet: string, row: number, col: number): Scalar;
  /** Used extent of a sheet, to bound whole-column/row references. `undefined` for unknown sheets. */
  bounds(sheet: string): { rows: number; cols: number } | undefined;
  /** Parsed definition of a defined name, if any. */
  name(name: string, sheet: string): Node | undefined;
  /** Current date-time as an Excel serial number (for TODAY/NOW). */
  now(): number;
}

/** How a function receives its arguments: lazily, so IF and IFERROR can short-circuit. */
export interface Call {
  /** Evaluate any node in the current context. */
  ev(node: Node): Value;
  /** The evaluation context. */
  ctx: EvalContext;
}

/** Implementation of a spreadsheet function. */
export type FunctionImpl = (args: Node[], call: Call) => Value;

/** A range reference resolved to absolute coordinates. */
export interface ResolvedRange {
  sheet: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/**
 * The evaluator. Holds the function registry; one instance can be shared by
 * every model.
 */
export class Evaluator {
  constructor(
    /** Functions by upper-case name. */
    readonly functions: Map<string, FunctionImpl>,
  ) {}

  /** Evaluate a node; the result may be an array. */
  evaluate(node: Node, ctx: EvalContext): Value {
    const call: Call = { ctx, ev: (n) => this.evaluate(n, ctx) };
    switch (node.type) {
      case "number":
        return node.value;
      case "string":
        return node.value;
      case "boolean":
        return node.value;
      case "error":
        return node.value;
      case "missing":
        return null;
      case "cell":
        return ctx.cell(node.sheet ?? ctx.sheet, node.row, node.col);
      case "range": {
        const r = resolveRange(node, ctx);
        return r instanceof ExcelError ? r : readRange(r, ctx);
      }
      case "name": {
        const def = ctx.name(node.name, node.sheet ?? ctx.sheet);
        if (!def) return ERR.NAME;
        return this.evaluate(def, ctx);
      }
      case "array":
        return new Matrix(node.rows.map((row) => row.map((n) => toScalar(this.evaluate(n, ctx)))));
      case "unary": {
        const v = this.evaluate(node.arg, ctx);
        return lift1(v, (x) => {
          const n = toNumber(x);
          if (isError(n)) return n;
          return node.op === "-" ? -n : node.op === "%" ? n / 100 : n;
        });
      }
      case "binary":
        return lift2(this.evaluate(node.left, ctx), this.evaluate(node.right, ctx), (a, b) => binary(node.op, a, b));
      case "call": {
        const fn = this.functions.get(node.name);
        if (!fn) return ERR.NAME;
        return fn(node.args, call);
      }
    }
  }
}

/** Resolve a range node to concrete bounds (whole columns/rows clipped to the used area). */
export function resolveRange(node: Extract<Node, { type: "range" }>, ctx: EvalContext): ResolvedRange | ExcelError {
  const sheet = node.sheet ?? ctx.sheet;
  if (node.r1 !== null && node.c1 !== null && node.r2 !== null && node.c2 !== null) {
    return { sheet, r1: node.r1, c1: node.c1, r2: node.r2, c2: node.c2 };
  }
  const b = ctx.bounds(sheet);
  if (!b) return ERR.REF;
  return {
    sheet,
    r1: node.r1 ?? 0,
    r2: node.r2 ?? Math.max(0, b.rows - 1),
    c1: node.c1 ?? 0,
    c2: node.c2 ?? Math.max(0, b.cols - 1),
  };
}

/** Read a resolved range into a matrix. */
export function readRange(r: ResolvedRange, ctx: EvalContext): Matrix {
  const rows: Scalar[][] = [];
  for (let i = r.r1; i <= r.r2; i++) {
    const row: Scalar[] = [];
    for (let j = r.c1; j <= r.c2; j++) row.push(ctx.cell(r.sheet, i, j));
    rows.push(row);
  }
  return new Matrix(rows);
}

/** Apply a scalar function element-wise when given an array. */
export function lift1(v: Value, fn: (x: Scalar) => Scalar): Value {
  return v instanceof Matrix ? v.map(fn) : fn(v);
}

/**
 * Apply a binary scalar function with Excel's broadcasting: a 1×1 or single
 * row/column is stretched; elements outside a smaller array give `#N/A`.
 */
export function lift2(a: Value, b: Value, fn: (x: Scalar, y: Scalar) => Scalar): Value {
  if (!(a instanceof Matrix) && !(b instanceof Matrix)) return fn(a, b);
  const A = a instanceof Matrix ? a : Matrix.of(a);
  const B = b instanceof Matrix ? b : Matrix.of(b);
  const h = Math.max(A.height, B.height);
  const w = Math.max(A.width, B.width);
  const pick = (m: Matrix, r: number, c: number): Scalar => {
    const rr = m.height === 1 ? 0 : r;
    const cc = m.width === 1 ? 0 : c;
    return rr < m.height && cc < m.width ? m.at(rr, cc) : ERR.NA;
  };
  const rows: Scalar[][] = [];
  for (let r = 0; r < h; r++) {
    const row: Scalar[] = [];
    for (let c = 0; c < w; c++) row.push(fn(pick(A, r, c), pick(B, r, c)));
    rows.push(row);
  }
  return new Matrix(rows);
}

/** One binary operation on two scalars. */
function binary(op: BinaryOp, a: Scalar, b: Scalar): Scalar {
  if (op === "&") {
    const x = toText(a);
    if (isError(x)) return x;
    const y = toText(b);
    if (isError(y)) return y;
    return x + y;
  }
  if (op === "=" || op === "<>" || op === "<" || op === ">" || op === "<=" || op === ">=") {
    if (isError(a)) return a;
    if (isError(b)) return b;
    const c = compare(a, b);
    switch (op) {
      case "=":
        return c === 0;
      case "<>":
        return c !== 0;
      case "<":
        return c < 0;
      case ">":
        return c > 0;
      case "<=":
        return c <= 0;
      default:
        return c >= 0;
    }
  }
  const x = toNumber(a);
  if (isError(x)) return x;
  const y = toNumber(b);
  if (isError(y)) return y;
  switch (op) {
    case "+":
      return nearZero(x + y, x, y);
    case "-":
      return nearZero(x - y, x, y);
    case "*":
      return x * y;
    case "/":
      return y === 0 ? ERR.DIV0 : x / y;
    case "^": {
      if (x === 0 && y === 0) return ERR.NUM;
      if (x === 0 && y < 0) return ERR.DIV0;
      const r = x ** y;
      return Number.isFinite(r) ? r : ERR.NUM;
    }
  }
}

/** Excel turns results that are only floating-point noise into exact zero (e.g. 0.3-0.1-0.2). */
function nearZero(r: number, x: number, y: number): number {
  return r !== 0 && Math.abs(r) < Math.max(Math.abs(x), Math.abs(y)) * 1e-15 ? 0 : r;
}

/** Kind order used by comparisons: numbers < text < logicals. */
const rank = (v: Scalar) => (typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);

/**
 * Compare two non-error scalars like Excel: empty equals 0, "" or FALSE depending
 * on the other side, text is case-insensitive, numbers compared at 15 digits.
 * @returns negative, zero or positive.
 */
export function compare(a: Scalar, b: Scalar): number {
  if (a === null && b === null) return 0;
  if (a === null) a = typeof b === "number" ? 0 : typeof b === "string" ? "" : false;
  if (b === null) b = typeof a === "number" ? 0 : typeof a === "string" ? "" : false;
  const ra = rank(a);
  const rb = rank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === "number" && typeof b === "number") {
    const x = clean(a);
    const y = clean(b);
    return x === y ? 0 : x < y ? -1 : 1;
  }
  if (typeof a === "string" && typeof b === "string") {
    const x = a.toLowerCase();
    const y = b.toLowerCase();
    return x === y ? 0 : x < y ? -1 : 1;
  }
  return (a ? 1 : 0) - (b ? 1 : 0);
}
