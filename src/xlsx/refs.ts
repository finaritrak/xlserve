/**
 * A1 references inside formulas: parse, shift, remap.
 * Used to expand Excel's shared formulas and to tell a real formula change
 * from one that only moved because rows or columns were inserted or deleted.
 */

export function colToIndex(col: string): number {
  let n = 0;
  for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** Convert a 0-based column index to letters (0 -> A, 26 -> AA). */
export function indexToCol(i: number): string {
  let s = "";
  let n = i + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Parse an A1 address (absolute markers allowed) into 0-based row and column. */
export function parseAddress(a: string): { row: number; col: number } {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(a.trim());
  if (!m) throw new Error(`Invalid cell address: ${a}`);
  return { col: colToIndex(m[1] as string), row: Number(m[2]) - 1 };
}

/** Format 0-based coordinates as an A1 address. */
export function address(row: number, col: number): string {
  return `${indexToCol(col)}${row + 1}`;
}

/** A cell reference found in a formula. */
export interface Ref {
  col: number | null; // null for whole-row refs (1:1)
  row: number | null; // null for whole-column refs (A:A)
  absCol: boolean;
  absRow: boolean;
}

/** Where a reference sits in the formula. */
export interface RefContext {
  /** Sheet named in the formula ("Hypothèses" in 'Hypothèses'!B3), if any. */
  sheet?: string;
  /** Position in a range: "start" of A1:B5, "end", or a lone "cell". */
  role: "start" | "end" | "cell";
}

/** null result = the reference was deleted → #REF! */
export type RefMapper = (ref: Ref, ctx: RefContext) => Ref | null;

// A cell ref (A1, $A$1), a column ref (A:A, $A:$C parts) or a row ref (1:1).
/** Matches an optionally sheet-qualified cell or range reference, skipping string literals. */
const REF =
  /(?<![A-Za-z0-9_.$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])|(?<![A-Za-z0-9_.$])(\$?)([A-Z]{1,3})(?=:\$?[A-Z]{1,3}(?![A-Za-z0-9_(]))|(?<=:)(\$?)([A-Z]{1,3})(?![A-Za-z0-9_(\d])|(?<![A-Za-z0-9_.$:])(\$?)(\d+)(?=:\$?\d+(?![\d]))|(?<=:)(\$?)(\d+)(?![\d.A-Za-z(])/g;

/** An unquoted sheet name immediately before `!`. */
const SHEET_BEFORE_BANG = /([A-Za-z_À-￿][\w.À-￿]*)!$/u;

/** Apply `fn` to every reference outside string literals and quoted sheet names. */
export function mapRefs(formula: string, fn: RefMapper): string {
  let out = "";
  let i = 0;
  let lastQuoted: string | undefined; // 'Sheet name' just copied
  let rangeSheet: string | undefined; // sheet of the range start, reused for its end
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      // Copy the literal ("text" or 'Sheet name') untouched; doubled quotes escape.
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === ch) {
          if (formula[j + 1] === ch) j += 2;
          else break;
        } else j++;
      }
      out += formula.slice(i, j + 1);
      lastQuoted = ch === "'" ? formula.slice(i + 1, j).replace(/''/g, "'") : undefined;
      i = j + 1;
      continue;
    }
    let j = i;
    while (j < formula.length && formula[j] !== '"' && formula[j] !== "'") j++;
    const segment = formula.slice(i, j);
    const quoted = lastQuoted;
    out += segment.replace(REF, (...m: unknown[]) => {
      const groups = m.slice(0, 13) as (string | undefined)[];
      const offset = m[13] as number;
      const before = segment.slice(0, offset);
      const after = segment.slice(offset + (groups[0] as string).length);
      let sheet: string | undefined;
      if (before.endsWith("!")) {
        const named = SHEET_BEFORE_BANG.exec(before);
        sheet = named ? named[1] : before === "!" ? quoted : undefined;
      } else if (before.endsWith(":")) sheet = rangeSheet;
      const role: RefContext["role"] = after.startsWith(":") ? "start" : before.endsWith(":") ? "end" : "cell";
      if (role !== "end") rangeSheet = sheet;
      return replaceOne(groups, fn, sheet === undefined ? { role } : { sheet, role });
    });
    lastQuoted = undefined;
    i = j;
  }
  return out;
}

/** Rewrite one regex match through the mapper and return the new text. */
function replaceOne(m: (string | undefined)[], fn: RefMapper, ctx: RefContext): string {
  let ref: Ref;
  let kind: "cell" | "col" | "row";
  if (m[2] !== undefined) {
    kind = "cell";
    ref = { col: colToIndex(m[2]), row: Number(m[4]) - 1, absCol: m[1] === "$", absRow: m[3] === "$" };
  } else if (m[6] !== undefined || m[8] !== undefined) {
    kind = "col";
    const col = (m[6] ?? m[8]) as string;
    ref = { col: colToIndex(col), row: null, absCol: (m[5] ?? m[7]) === "$", absRow: false };
  } else {
    kind = "row";
    ref = { col: null, row: Number(m[10] ?? m[12]) - 1, absCol: false, absRow: (m[9] ?? m[11]) === "$" };
  }
  const r = fn(ref, ctx);
  if (!r) return "#REF!";
  const c = r.col !== null ? `${r.absCol ? "$" : ""}${indexToCol(r.col)}` : "";
  const w = r.row !== null ? `${r.absRow ? "$" : ""}${r.row + 1}` : "";
  return kind === "cell" ? c + w : kind === "col" ? c : w;
}

/** Shift relative references, as Excel does when it fills a shared formula down/right. */
export function shiftFormula(formula: string, dRow: number, dCol: number): string {
  return mapRefs(formula, (r) => ({
    ...r,
    row: r.row === null || r.absRow ? r.row : r.row + dRow,
    col: r.col === null || r.absCol ? r.col : r.col + dCol,
  }));
}

/** Canonical form for comparison: no leading "=", uppercase outside literals, no spaces. */
export function canonicalFormula(f: string): string {
  let out = "";
  let i = f.startsWith("=") ? 1 : 0;
  while (i < f.length) {
    const ch = f[i] as string;
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      while (j < f.length && !(f[j] === ch && f[j + 1] !== ch)) j += f[j] === ch ? 2 : 1;
      out += f.slice(i, j + 1);
      i = j + 1;
    } else {
      if (!/\s/.test(ch)) out += ch.toUpperCase();
      i++;
    }
  }
  return out;
}
