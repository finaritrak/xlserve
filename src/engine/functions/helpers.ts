/**
 * Building blocks shared by the function implementations: argument handling,
 * coercion, broadcasting and Excel criteria ("&gt;=10", "Tana*", "&lt;&gt;").
 * @packageDocumentation
 */
import type { Call, FunctionImpl } from "../evaluator.js";
import { compare } from "../evaluator.js";
import type { Node } from "../parser.js";
import { ERR, ExcelError, Matrix, isError, toBool, toNumber, toScalar, toText, type Scalar, type Value } from "../values.js";

/** Registry being filled by the function modules. */
export type Registry = Map<string, FunctionImpl>;

/**
 * Register a function whose arguments are all evaluated up front.
 * @param min - Minimum number of arguments.
 * @param max - Maximum number of arguments (`Infinity` for variadic).
 */
export function eager(min: number, max: number, impl: (args: Value[], call: Call, nodes: Node[]) => Value): FunctionImpl {
  return (nodes, call) => {
    if (nodes.length < min || nodes.length > max) return ERR.VALUE;
    return impl(
      nodes.map((n) => call.ev(n)),
      call,
      nodes,
    );
  };
}

/**
 * Register a function of scalars. If any argument is an array, the function is
 * applied element-wise and returns an array (like Excel 365).
 */
export function scalar(min: number, max: number, impl: (...xs: Scalar[]) => Scalar): FunctionImpl {
  return eager(min, max, (args) => broadcast(args, impl));
}

/** Element-wise application of `fn` over any mix of scalars and arrays. */
export function broadcast(args: Value[], fn: (...xs: Scalar[]) => Scalar): Value {
  const mats = args.filter((a): a is Matrix => a instanceof Matrix);
  if (mats.length === 0) return fn(...(args as Scalar[]));
  const h = Math.max(...mats.map((m) => m.height));
  const w = Math.max(...mats.map((m) => m.width));
  const rows: Scalar[][] = [];
  for (let r = 0; r < h; r++) {
    const row: Scalar[] = [];
    for (let c = 0; c < w; c++) {
      const xs = args.map((a) => {
        if (!(a instanceof Matrix)) return a;
        const rr = a.height === 1 ? 0 : r;
        const cc = a.width === 1 ? 0 : c;
        return rr < a.height && cc < a.width ? a.at(rr, cc) : ERR.NA;
      });
      row.push(fn(...xs));
    }
    rows.push(row);
  }
  return new Matrix(rows);
}

/** Numeric argument (top-left element if an array). */
export function num(v: Value): number | ExcelError {
  return toNumber(toScalar(v));
}

/** Integer argument, truncated towards zero like Excel does for counts and indexes. */
export function int(v: Value): number | ExcelError {
  const n = num(v);
  return isError(n) ? n : Math.trunc(n);
}

/** Text argument. */
export function text(v: Value): string | ExcelError {
  return toText(toScalar(v));
}

/** Logical argument. */
export function bool(v: Value): boolean | ExcelError {
  return toBool(toScalar(v));
}

/** View any value as a matrix. */
export function asMatrix(v: Value): Matrix {
  return v instanceof Matrix ? v : Matrix.of(v);
}

/** True when the argument node reads cells (references ignore text and logicals in aggregates). */
export function isReference(node: Node | undefined): boolean {
  return node?.type === "cell" || node?.type === "range" || node?.type === "name";
}

/**
 * Collect the numbers of aggregate arguments, with Excel's rules:
 * direct values are coerced ("3" → 3, TRUE → 1); values coming from references
 * or arrays keep only real numbers. Errors stop everything.
 */
export function numbers(args: Value[], nodes: Node[], opts: { countLogicalsInRefs?: boolean } = {}): number[] | ExcelError {
  const out: number[] = [];
  for (let i = 0; i < args.length; i++) {
    const v = args[i] as Value;
    const fromRef = v instanceof Matrix || isReference(nodes[i]);
    for (const x of v instanceof Matrix ? v.values() : [v]) {
      if (isError(x)) return x;
      if (typeof x === "number") out.push(x);
      else if (fromRef) {
        if (opts.countLogicalsInRefs && typeof x === "boolean") out.push(x ? 1 : 0);
      } else if (nodes[i]?.type !== "missing") {
        const n = toNumber(x);
        if (isError(n)) return n;
        out.push(n);
      }
    }
  }
  return out;
}

/** Every scalar of every argument, flattened. */
export function* scalars(args: Value[]): Generator<Scalar> {
  for (const v of args) {
    if (v instanceof Matrix) yield* v.values();
    else yield v;
  }
}

// ---------------------------------------------------------------- criteria

/** Comparison operators recognised at the start of a criteria string, longest first. */
const OPERATORS = [">=", "<=", "<>", ">", "<", "="] as const;

/** Convert an Excel wildcard pattern (`*`, `?`, `~` escape) into a RegExp. */
export function wildcard(pattern: string): RegExp {
  let re = "";
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i] as string;
    if (ch === "~" && i + 1 < pattern.length) re += escapeRe(pattern[++i] as string);
    else if (ch === "*") re += "[\\s\\S]*";
    else if (ch === "?") re += "[\\s\\S]";
    else re += escapeRe(ch);
  }
  return new RegExp(`^${re}$`, "i");
}

/** Escape regular-expression metacharacters in a literal string. */
const escapeRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/**
 * Build a matcher for COUNTIF/SUMIF-style criteria.
 * Accepts a number, a logical, or text such as `">=10"`, `"<>"`, `"=Tana"` or `"Ta*"`.
 */
export function criteria(c: Scalar): (v: Scalar) => boolean {
  if (isError(c)) return (v) => v === c;
  if (typeof c === "number") return (v) => numericValue(v) === c;
  if (typeof c === "boolean") return (v) => v === c;
  const s = c ?? "";
  const op = OPERATORS.find((o) => s.startsWith(o)) ?? "";
  const rest = s.slice(op.length);
  if (rest === "") {
    if (op === "<>") return (v) => v !== null && v !== "";
    if (op === "" || op === "=") return (v) => v === null || v === "";
    return () => false;
  }
  const target = toNumber(rest);
  if (!isError(target)) {
    return (v) => {
      const n = numericValue(v);
      if (n === undefined) return op === "<>";
      return cmp(op || "=", n === target ? 0 : n < target ? -1 : 1);
    };
  }
  const upper = rest.toUpperCase();
  if (upper === "TRUE" || upper === "FALSE") {
    const b = upper === "TRUE";
    return (v) => cmp(op || "=", typeof v === "boolean" ? compare(v, b) : 2);
  }
  if (op === "" || op === "=" || op === "<>") {
    const re = wildcard(rest);
    const eq = (v: Scalar) => typeof v === "string" && re.test(v);
    return op === "<>" ? (v) => !eq(v) : eq;
  }
  return (v) => typeof v === "string" && cmp(op, compare(v, rest));
}

/** Number value of a cell for criteria: numbers, and text that looks like a number. */
function numericValue(v: Scalar): number | undefined {
  if (typeof v === "number") return v;
  if (typeof v === "string" && v.trim() !== "") {
    const n = toNumber(v);
    return isError(n) ? undefined : n;
  }
  return undefined;
}

/** Apply a comparison operator to a three-way comparison result (-1, 0, 1; 2 = incomparable). */
function cmp(op: string, c: number): boolean {
  if (c === 2) return op === "<>";
  switch (op) {
    case "=":
      return c === 0;
    case "<>":
      return c !== 0;
    case ">":
      return c > 0;
    case "<":
      return c < 0;
    case ">=":
      return c >= 0;
    default:
      return c <= 0;
  }
}

/** Excel's ROUND: half away from zero, robust to binary noise (ROUND(2.675, 2) = 2.68). */
export function roundHalfAway(x: number, digits: number): number {
  const p = 10 ** digits;
  const v = Number((Math.abs(x) * p).toPrecision(15));
  return (Math.sign(x) * Math.round(v)) / p;
}
