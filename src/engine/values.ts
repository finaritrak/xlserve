/**
 * Runtime values of the formula engine and Excel's coercion rules.
 *
 * Excel has five scalar kinds: number, text, logical, error and "empty" (a blank
 * cell). Dates are plain numbers (serial days), exactly like in Excel.
 * @packageDocumentation
 */

/** Error codes Excel can produce, plus `#CIRC!` for circular references (Excel shows 0 and a warning). */
export type ErrorCode = "#NULL!" | "#DIV/0!" | "#VALUE!" | "#REF!" | "#NAME?" | "#NUM!" | "#N/A" | "#CIRC!" | "#SPILL!" | "#CALC!";

/** An Excel error value. Instances are interned: compare with `===` or by `code`. */
export class ExcelError {
  private static readonly cache = new Map<ErrorCode, ExcelError>();

  private constructor(
    /** The error code as Excel displays it, e.g. `"#DIV/0!"`. */
    readonly code: ErrorCode,
  ) {}

  /** Get the (shared) error object for a code. */
  static of(code: ErrorCode): ExcelError {
    let e = ExcelError.cache.get(code);
    if (!e) {
      e = new ExcelError(code);
      ExcelError.cache.set(code, e);
    }
    return e;
  }

  /** Same text as Excel shows in the cell. */
  toString(): string {
    return this.code;
  }
}

/** Shorthands for the common errors. */
export const ERR = {
  NULL: ExcelError.of("#NULL!"),
  DIV0: ExcelError.of("#DIV/0!"),
  VALUE: ExcelError.of("#VALUE!"),
  REF: ExcelError.of("#REF!"),
  NAME: ExcelError.of("#NAME?"),
  NUM: ExcelError.of("#NUM!"),
  NA: ExcelError.of("#N/A"),
  CIRC: ExcelError.of("#CIRC!"),
  CALC: ExcelError.of("#CALC!"),
} as const;

/** A single value. `null` is an empty cell. */
export type Scalar = number | string | boolean | ExcelError | null;

/** A 2-D block of values: the result of a range reference or an array expression. */
export class Matrix {
  constructor(
    /** Values by row, then column. Every row has the same length. */
    readonly rows: Scalar[][],
  ) {}

  /** Number of rows. */
  get height(): number {
    return this.rows.length;
  }

  /** Number of columns. */
  get width(): number {
    return this.rows[0]?.length ?? 0;
  }

  /** Value at (row, col), 0-based; `#REF!` outside the block. */
  at(r: number, c: number): Scalar {
    const row = this.rows[r];
    if (!row || c < 0 || c >= row.length) return ERR.REF;
    return row[c] as Scalar;
  }

  /** All values, row by row. */
  *values(): Generator<Scalar> {
    for (const row of this.rows) yield* row;
  }

  /** Build a matrix by applying `fn` to every element. */
  map(fn: (v: Scalar, r: number, c: number) => Scalar): Matrix {
    return new Matrix(this.rows.map((row, r) => row.map((v, c) => fn(v, r, c))));
  }

  /** A 1×1 matrix holding `v`. */
  static of(v: Scalar): Matrix {
    return new Matrix([[v]]);
  }
}

/** Anything an expression can evaluate to. */
export type Value = Scalar | Matrix;

/** True for Excel error values. */
export const isError = (v: unknown): v is ExcelError => v instanceof ExcelError;

/** First element of a matrix, or the value itself (what a single cell displays). */
export function toScalar(v: Value): Scalar {
  return v instanceof Matrix ? v.at(0, 0) : v;
}

// ---------------------------------------------------------------------------
// Coercion. These follow what Excel does when a value of one kind is used where
// another is expected, e.g. `="3"+1` → 4 and `=TRUE+1` → 2.

/** Text that Excel accepts as a number (optional sign, exponent and percent). */
const NUMERIC_TEXT = /^\s*[-+]?(\d+(\.\d*)?|\.\d+)(e[-+]?\d+)?\s*(%?)\s*$/i;
/** ISO date or date-time text, accepted where a number is expected. */
const ISO_DATE = /^\s*(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?\s*$/;

/**
 * Convert to a number as Excel does in arithmetic.
 * Text is parsed ("3", "1.5e3", "12%", ISO dates); anything else gives `#VALUE!`.
 */
export function toNumber(v: Scalar): number | ExcelError {
  if (typeof v === "number") return v;
  if (v === null) return 0;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (isError(v)) return v;
  const m = NUMERIC_TEXT.exec(v);
  if (m) {
    const n = Number(v.trim().replace(/%$/, ""));
    return m[5] ? n / 100 : n;
  }
  const d = ISO_DATE.exec(v);
  if (d) {
    const serial = dateToSerial(Number(d[1]), Number(d[2]), Number(d[3]));
    const time = d[4] ? (Number(d[4]) * 3600 + Number(d[5]) * 60 + Number(d[6] ?? 0)) / 86400 : 0;
    return serial + time;
  }
  return ERR.VALUE;
}

/** Convert to text as Excel does with `&` and text functions (numbers in "General" format). */
export function toText(v: Scalar): string | ExcelError {
  if (typeof v === "string") return v;
  if (v === null) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (isError(v)) return v;
  return formatGeneral(v);
}

/** Convert to a logical value. Text other than "TRUE"/"FALSE" gives `#VALUE!`. */
export function toBool(v: Scalar): boolean | ExcelError {
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  if (v === null) return false;
  if (isError(v)) return v;
  const u = v.trim().toUpperCase();
  if (u === "TRUE") return true;
  if (u === "FALSE") return false;
  return ERR.VALUE;
}

/**
 * Excel's "General" number format: up to 15 significant digits, scientific
 * notation for very large or small magnitudes.
 */
export function formatGeneral(n: number): string {
  if (!Number.isFinite(n)) return "#NUM!";
  if (n === 0) return "0";
  const abs = Math.abs(n);
  if (abs >= 1e15 || abs < 1e-9) {
    const [m, e] = n.toExponential(14).split("e") as [string, string];
    const mant = m.includes(".") ? m.replace(/0+$/, "").replace(/\.$/, "") : m;
    const exp = Number(e);
    return `${mant}E${exp < 0 ? "-" : "+"}${String(Math.abs(exp)).padStart(2, "0")}`;
  }
  const s = Number(n.toPrecision(15)).toString();
  return s.includes("e") ? Number(n.toPrecision(15)).toFixed(20).replace(/\.?0+$/, "") : s;
}

/**
 * Round to 15 significant digits, like Excel does when it stores a result.
 * Removes binary noise such as 0.1 + 0.2 = 0.30000000000000004.
 */
export function clean(n: number): number {
  return Number.isFinite(n) && n !== 0 ? Number(n.toPrecision(15)) : n;
}

// ---------------------------------------------------------------------------
// Dates. Serial 1 = 1900-01-01. Excel wrongly treats 1900 as a leap year
// (serial 60 = 1900-02-29); we reproduce that so serials match Excel exactly.

/** Milliseconds per day. */
const DAY_MS = 86_400_000;
/** Serial 0 as a UTC timestamp (valid for dates after 1900-03-01). */
const EPOCH = Date.UTC(1899, 11, 30); // serial 0 for dates after 1900-03-01

/** Serial number of a calendar date (month and day may overflow, like DATE()). */
export function dateToSerial(year: number, month: number, day: number): number {
  const t = Date.UTC(year, month - 1, 1) + (day - 1) * DAY_MS;
  let serial = Math.round((t - EPOCH) / DAY_MS);
  if (serial <= 60) serial -= 1; // before the phantom 1900-02-29
  return serial;
}

/** Calendar parts of a serial number (time of day ignored). */
export function serialToDate(serial: number): { year: number; month: number; day: number } {
  const s = Math.floor(serial);
  if (s === 60) return { year: 1900, month: 2, day: 29 };
  const d = new Date(EPOCH + (s < 60 ? s + 1 : s) * DAY_MS);
  return { year: d.getUTCFullYear(), month: d.getUTCMonth() + 1, day: d.getUTCDate() };
}

/** Serial number of a JavaScript Date (UTC), including the time of day. */
export function jsDateToSerial(d: Date): number {
  const days = (d.getTime() - EPOCH) / DAY_MS;
  return days < 61 ? days - 1 : days;
}
