/**
 * Lookup functions: VLOOKUP, HLOOKUP, MATCH, INDEX, XLOOKUP, XMATCH, LOOKUP,
 * plus TRANSPOSE.
 * @packageDocumentation
 */
import { compare } from "../evaluator.js";
import { ERR, Matrix, isError, toScalar, type Scalar, type Value } from "../values.js";
import { asMatrix, bool, eager, int, wildcard, type Registry } from "./helpers.js";

/** Exact match, with wildcards for text (case-insensitive). */
function exactIndex(needle: Scalar, hay: Scalar[], wild: boolean): number {
  if (typeof needle === "string" && wild && /[*?~]/.test(needle)) {
    const re = wildcard(needle);
    return hay.findIndex((v) => typeof v === "string" && re.test(v));
  }
  return hay.findIndex((v) => v !== null && !isError(v) && typeof v === typeof needle && compare(v, needle) === 0);
}

/**
 * Approximate match on sorted data (binary search, like Excel):
 * the last position whose value is ≤ needle (`asc`) or ≥ needle (descending).
 */
function approxIndex(needle: Scalar, hay: Scalar[], asc = true): number {
  let lo = 0;
  let hi = hay.length - 1;
  let found = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    let m = mid;
    // Skip values of another kind (Excel ignores them during the search).
    while (m <= hi && (hay[m] === null || typeof hay[m] !== typeof needle)) m++;
    if (m > hi) {
      hi = mid - 1;
      continue;
    }
    const c = compare(hay[m] as Scalar, needle);
    if (asc ? c <= 0 : c >= 0) {
      found = m;
      lo = m + 1;
    } else hi = mid - 1;
  }
  return found;
}

/** Column `i` of a matrix as a list. */
const column = (m: Matrix, i: number) => m.rows.map((r) => r[i] as Scalar);

/** Register the lookup functions. */
export function registerLookup(r: Registry): void {
  const vh = (horizontal: boolean) =>
    eager(3, 4, (args) => {
      const needle = toScalar(args[0] as Value);
      if (isError(needle)) return needle;
      let table = asMatrix(args[1] as Value);
      if (horizontal) table = transpose(table);
      const idx = int(args[2] as Value);
      if (isError(idx)) return idx;
      if (idx < 1) return ERR.VALUE;
      if (idx > table.width) return ERR.REF;
      const approx = args[3] == null ? true : bool(args[3]);
      if (isError(approx)) return approx;
      const keys = column(table, 0);
      const i = approx ? approxIndex(needle, keys) : exactIndex(needle, keys, true);
      return i < 0 ? ERR.NA : table.at(i, idx - 1);
    });
  r.set("VLOOKUP", vh(false));
  r.set("HLOOKUP", vh(true));

  r.set("MATCH", eager(2, 3, (args) => {
    const needle = toScalar(args[0] as Value);
    if (isError(needle)) return needle;
    const m = asMatrix(args[1] as Value);
    if (m.height !== 1 && m.width !== 1) return ERR.NA;
    const hay = [...m.values()];
    const type = args[2] == null ? 1 : int(args[2]);
    if (isError(type)) return type;
    const i = type === 0 ? exactIndex(needle, hay, true) : approxIndex(needle, hay, type > 0);
    return i < 0 ? ERR.NA : i + 1;
  }));

  r.set("INDEX", eager(2, 3, (args) => {
    const m = asMatrix(args[0] as Value);
    let row = int(args[1] as Value);
    let col = args[2] == null ? 0 : int(args[2]);
    if (isError(row)) return row;
    if (isError(col)) return col;
    // A single row or column can be indexed with one number.
    if (args[2] == null && m.height === 1) [row, col] = [1, row];
    if (row < 0 || col < 0 || row > m.height || col > m.width) return ERR.REF;
    if (row === 0 && col === 0) return m;
    if (row === 0) return new Matrix(m.rows.map((r) => [r[col - 1] as Scalar]));
    if (col === 0) return m.width === 1 ? m.at(row - 1, 0) : new Matrix([m.rows[row - 1] as Scalar[]]);
    return m.at(row - 1, col - 1);
  }));

  r.set("XMATCH", eager(2, 4, (args) => {
    const needle = toScalar(args[0] as Value);
    const hay = [...asMatrix(args[1] as Value).values()];
    const mode = args[2] == null ? 0 : int(args[2]);
    const dir = args[3] == null ? 1 : int(args[3]);
    if (isError(mode)) return mode;
    if (isError(dir)) return dir;
    const i = xfind(needle, hay, mode, dir);
    return i < 0 ? ERR.NA : i + 1;
  }));

  r.set("XLOOKUP", eager(3, 6, (args) => {
    const needle = toScalar(args[0] as Value);
    if (isError(needle)) return needle;
    const look = asMatrix(args[1] as Value);
    const ret = asMatrix(args[2] as Value);
    const vertical = look.width === 1;
    if (!vertical && look.height !== 1) return ERR.VALUE;
    const mode = args[4] == null ? 0 : int(args[4]);
    const dir = args[5] == null ? 1 : int(args[5]);
    if (isError(mode)) return mode;
    if (isError(dir)) return dir;
    const i = xfind(needle, [...look.values()], mode, dir);
    if (i < 0) return args[3] != null ? (args[3] as Value) : ERR.NA;
    if (vertical) return ret.width === 1 ? ret.at(i, 0) : new Matrix([ret.rows[i] as Scalar[]]);
    return ret.height === 1 ? ret.at(0, i) : new Matrix(ret.rows.map((row) => [row[i] as Scalar]));
  }));

  r.set("LOOKUP", eager(2, 3, (args) => {
    const needle = toScalar(args[0] as Value);
    const look = asMatrix(args[1] as Value);
    const vertical = look.height >= look.width;
    const keys = vertical ? column(look, 0) : (look.rows[0] as Scalar[]);
    const i = approxIndex(needle, keys);
    if (i < 0) return ERR.NA;
    if (args[2] != null) return [...asMatrix(args[2]).values()][i] ?? ERR.NA;
    return vertical ? look.at(i, look.width - 1) : look.at(look.height - 1, i);
  }));

  r.set("TRANSPOSE", eager(1, 1, (args) => transpose(asMatrix(args[0] as Value))));
}

/**
 * XLOOKUP/XMATCH search.
 * @param mode - 0 exact, -1 exact or next smaller, 1 exact or next larger, 2 wildcard.
 * @param dir - 1 first to last, -1 last to first (binary modes ±2 treated as linear).
 */
function xfind(needle: Scalar, hay: Scalar[], mode: number, dir: number): number {
  const order = hay.map((_, i) => i);
  if (dir < 0) order.reverse();
  if (mode === 2 && typeof needle === "string") {
    const re = wildcard(needle);
    return order.find((i) => typeof hay[i] === "string" && re.test(hay[i] as string)) ?? -1;
  }
  let best = -1;
  for (const i of order) {
    const v = hay[i] as Scalar;
    if (v === null || isError(v) || typeof v !== typeof needle) continue;
    const c = compare(v, needle);
    if (c === 0) return i;
    if (mode === -1 && c < 0 && (best < 0 || compare(v, hay[best] as Scalar) > 0)) best = i;
    if (mode === 1 && c > 0 && (best < 0 || compare(v, hay[best] as Scalar) < 0)) best = i;
  }
  return mode === 0 ? -1 : best;
}

/** Swap rows and columns. */
export function transpose(m: Matrix): Matrix {
  return new Matrix(Array.from({ length: m.width }, (_, c) => m.rows.map((row) => row[c] as Scalar)));
}
