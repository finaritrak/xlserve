/**
 * Excel formula parser: text → abstract syntax tree.
 *
 * Supports the A1 reference style as stored in .xlsx files: cells, ranges,
 * whole rows/columns, sheet-qualified references, defined names, function calls
 * (including `_xlfn.` prefixed ones), array constants and all operators with
 * Excel's precedence (`-2^2` is 4, like in Excel).
 * @packageDocumentation
 */
import { colToIndex } from "../xlsx/refs.js";
import { ExcelError, type ErrorCode } from "./values.js";

/** A node of the formula syntax tree. */
export type Node =
  | { type: "number"; value: number }
  | { type: "string"; value: string }
  | { type: "boolean"; value: boolean }
  | { type: "error"; value: ExcelError }
  | { type: "cell"; sheet?: string; row: number; col: number }
  /** `row`/`col` bounds are `null` for whole columns (A:A) or whole rows (1:1). */
  | { type: "range"; sheet?: string; r1: number | null; c1: number | null; r2: number | null; c2: number | null }
  | { type: "name"; name: string; sheet?: string }
  | { type: "call"; name: string; args: Node[] }
  | { type: "unary"; op: "-" | "+" | "%"; arg: Node }
  | { type: "binary"; op: BinaryOp; left: Node; right: Node }
  | { type: "array"; rows: Node[][] }
  /** An omitted argument, as in `IF(A1,,0)`. */
  | { type: "missing" };

/** Binary operators, in Excel syntax. */
export type BinaryOp = "+" | "-" | "*" | "/" | "^" | "&" | "=" | "<>" | "<" | ">" | "<=" | ">=";

/** Raised for formulas that cannot be parsed. */
export class FormulaSyntaxError extends Error {
  constructor(
    message: string,
    /** The formula that failed. */
    readonly formula: string,
    /** Character offset of the problem. */
    readonly at: number,
  ) {
    super(`${message} at position ${at} in "${formula}"`);
    this.name = "FormulaSyntaxError";
  }
}

// ----------------------------------------------------------------- lexer

/** A lexer token. */
type Tok =
  | { t: "num"; v: number; at: number }
  | { t: "str"; v: string; at: number }
  | { t: "err"; v: ErrorCode; at: number }
  /** A reference or identifier, possibly prefixed by a sheet name. */
  | { t: "word"; v: string; sheet?: string; at: number }
  | { t: "op"; v: string; at: number }
  | { t: "("; at: number }
  | { t: ")"; at: number }
  | { t: ","; at: number }
  | { t: ";"; at: number }
  | { t: "{"; at: number }
  | { t: "}"; at: number }
  | { t: "end"; at: number };

/** Error literals accepted in formulas. */
const ERRORS: ErrorCode[] = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"];

/** Split a formula (without its leading "=") into tokens. */
function lex(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  const peek = (k = 0) => src[i + k] ?? "";
  while (i < src.length) {
    const ch = peek();
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    const at = i;
    if (ch === '"') {
      let s = "";
      i++;
      while (i < src.length) {
        if (src[i] === '"') {
          if (src[i + 1] === '"') {
            s += '"';
            i += 2;
            continue;
          }
          break;
        }
        s += src[i++];
      }
      if (src[i] !== '"') throw new FormulaSyntaxError("Unterminated string", src, at);
      i++;
      out.push({ t: "str", v: s, at });
      continue;
    }
    if (ch === "#") {
      const code = ERRORS.find((e) => src.startsWith(e, i));
      if (!code) throw new FormulaSyntaxError("Unknown error literal", src, at);
      i += code.length;
      out.push({ t: "err", v: code, at });
      continue;
    }
    if (/[0-9.]/.test(ch) && !(ch === "." && !/[0-9]/.test(peek(1)))) {
      const m = /^(\d+(\.\d*)?|\.\d+)(e[-+]?\d+)?/i.exec(src.slice(i)) as RegExpExecArray;
      // A number directly followed by ":" and digits is a row range (1:3), handled as a word.
      const rest = src.slice(i + m[0].length);
      if (/^\d+$/.test(m[0]) && /^:\$?\d/.test(rest)) {
        out.push({ t: "word", v: m[0], at });
      } else out.push({ t: "num", v: Number(m[0]), at });
      i += m[0].length;
      continue;
    }
    if (ch === "'") {
      // 'Sheet name'!Ref
      let name = "";
      i++;
      while (i < src.length) {
        if (src[i] === "'") {
          if (src[i + 1] === "'") {
            name += "'";
            i += 2;
            continue;
          }
          break;
        }
        name += src[i++];
      }
      if (src[i] !== "'" || src[i + 1] !== "!") throw new FormulaSyntaxError("Bad quoted sheet name", src, at);
      i += 2;
      const w = /^[$A-Za-z0-9_.\\]+/.exec(src.slice(i));
      if (!w) throw new FormulaSyntaxError("Reference expected after sheet name", src, i);
      i += w[0].length;
      out.push({ t: "word", v: w[0], sheet: name, at });
      continue;
    }
    if (/[$A-Za-z_\\À-￿]/.test(ch)) {
      const w = /^[$A-Za-z0-9_.\\À-￿]+/u.exec(src.slice(i)) as RegExpExecArray;
      i += w[0].length;
      if (src[i] === "!") {
        // Sheet!Ref
        i++;
        const r = /^[$A-Za-z0-9_.\\]+/.exec(src.slice(i));
        if (!r) throw new FormulaSyntaxError("Reference expected after sheet name", src, i);
        i += r[0].length;
        out.push({ t: "word", v: r[0], sheet: w[0], at });
      } else out.push({ t: "word", v: w[0], at });
      continue;
    }
    const two = src.slice(i, i + 2);
    if (two === "<>" || two === "<=" || two === ">=") {
      out.push({ t: "op", v: two, at });
      i += 2;
      continue;
    }
    if ("+-*/^&=<>%:".includes(ch)) {
      out.push({ t: "op", v: ch, at });
      i++;
      continue;
    }
    if ("(),;{}".includes(ch)) {
      out.push({ t: ch as "(", at });
      i++;
      continue;
    }
    throw new FormulaSyntaxError(`Unexpected character "${ch}"`, src, at);
  }
  out.push({ t: "end", at: src.length });
  return out;
}

// ---------------------------------------------------------------- parser

/** A single cell reference such as `$B$7`. */
const CELL = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;
/** A whole-column reference part such as `C`. */
const COL = /^\$?([A-Za-z]{1,3})$/;
/** A whole-row reference part such as `12`. */
const ROW = /^\$?(\d+)$/;

/** Binary operator precedence, low to high (Excel order). */
const PRECEDENCE: Record<string, number> = {
  "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1,
  "&": 2,
  "+": 3, "-": 3,
  "*": 4, "/": 4,
  "^": 5,
};

/**
 * Parse an Excel formula into a syntax tree.
 * @param formula - Formula text, with or without the leading "=".
 * @throws FormulaSyntaxError when the formula is malformed.
 */
export function parseFormula(formula: string): Node {
  const src = formula.startsWith("=") ? formula.slice(1) : formula;
  const toks = lex(src);
  let pos = 0;
  const peek = () => toks[pos] as Tok;
  const next = () => toks[pos++] as Tok;
  const fail = (msg: string, t: Tok = peek()): never => {
    throw new FormulaSyntaxError(msg, src, t.at);
  };
  const expect = (t: Tok["t"]) => {
    if (peek().t !== t) fail(`"${t}" expected`);
    return next();
  };

  /** Comparison level and below, by precedence climbing. */
  function expression(minPrec = 1): Node {
    let left = unary();
    for (;;) {
      const t = peek();
      if (t.t !== "op" || !(t.v in PRECEDENCE)) break;
      const prec = PRECEDENCE[t.v] as number;
      if (prec < minPrec) break;
      next();
      // "^" is left-associative in Excel (2^3^2 = 64), like the others.
      const right = expression(prec + 1);
      left = { type: "binary", op: t.v as BinaryOp, left, right };
    }
    return left;
  }

  /** Prefix + and - bind tighter than ^ in Excel. */
  function unary(): Node {
    const t = peek();
    if (t.t === "op" && (t.v === "-" || t.v === "+")) {
      next();
      return { type: "unary", op: t.v, arg: unary() };
    }
    return postfix();
  }

  /** Postfix percent: `50%` → 0.5. */
  function postfix(): Node {
    let n = rangeExpr();
    while (peek().t === "op" && (peek() as { v: string }).v === "%") {
      next();
      n = { type: "unary", op: "%", arg: n };
    }
    return n;
  }

  /** The range operator ":" has the highest precedence. */
  function rangeExpr(): Node {
    const left = primary();
    const t = peek();
    if (t.t === "op" && t.v === ":") {
      next();
      const right = primary();
      return makeRange(left, right, t);
    }
    return left;
  }

  function primary(): Node {
    const t = next();
    switch (t.t) {
      case "num":
        return { type: "number", value: t.v };
      case "str":
        return { type: "string", value: t.v };
      case "err":
        return { type: "error", value: ExcelError.of(t.v) };
      case "(": {
        const e = expression();
        expect(")");
        return e;
      }
      case "{":
        return arrayConstant();
      case "word":
        return word(t);
      default:
        return fail("Value expected", t);
    }
  }

  function word(t: Extract<Tok, { t: "word" }>): Node {
    const sheet = t.sheet !== undefined ? { sheet: t.sheet } : {};
    if (peek().t === "(" && t.sheet === undefined) {
      next();
      const name = t.v.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, "").replace(/^_XLWS\./, "");
      const args: Node[] = [];
      if (peek().t !== ")") {
        for (;;) {
          if (peek().t === "," || peek().t === ")") args.push({ type: "missing" });
          else args.push(expression());
          if (peek().t === ",") {
            next();
            continue;
          }
          break;
        }
      }
      expect(")");
      return { type: "call", name, args };
    }
    const upper = t.v.toUpperCase();
    if (t.sheet === undefined && (upper === "TRUE" || upper === "FALSE")) return { type: "boolean", value: upper === "TRUE" };
    const cell = CELL.exec(t.v);
    if (cell && Number(cell[2]) > 0 && colToIndex(cell[1] as string) < 16384) {
      return { type: "cell", ...sheet, row: Number(cell[2]) - 1, col: colToIndex(cell[1] as string) };
    }
    // Lone column letters / row numbers only make sense inside a range; keep them as names here.
    return { type: "name", name: t.v, ...sheet };
  }

  function makeRange(left: Node, right: Node, at: Tok): Node {
    const sheet = left.type === "cell" || left.type === "name" ? left.sheet : undefined;
    const s = sheet !== undefined ? { sheet } : {};
    if (left.type === "cell" && right.type === "cell") {
      return { type: "range", ...s, r1: Math.min(left.row, right.row), c1: Math.min(left.col, right.col), r2: Math.max(left.row, right.row), c2: Math.max(left.col, right.col) };
    }
    const asCol = (n: Node) => (n.type === "name" ? COL.exec(n.name) : null);
    const asRow = (n: Node) => (n.type === "name" ? ROW.exec(n.name) : n.type === "number" && Number.isInteger(n.value) ? [String(n.value), String(n.value)] : null);
    const ca = asCol(left);
    const cb = asCol(right);
    if (ca && cb) {
      const x = colToIndex(ca[1] as string);
      const y = colToIndex(cb[1] as string);
      return { type: "range", ...s, r1: null, c1: Math.min(x, y), r2: null, c2: Math.max(x, y) };
    }
    const ra = asRow(left);
    const rb = asRow(right);
    if (ra && rb) {
      const x = Number(ra[1]) - 1;
      const y = Number(rb[1]) - 1;
      return { type: "range", ...s, r1: Math.min(x, y), c1: null, r2: Math.max(x, y), c2: null };
    }
    return fail("Unsupported range (only A1:B2, A:B and 1:2 forms)", at);
  }

  function arrayConstant(): Node {
    const rows: Node[][] = [[]];
    for (;;) {
      const t = peek();
      let item: Node;
      if (t.t === "op" && (t.v === "-" || t.v === "+")) {
        next();
        const n = expect("num") as Extract<Tok, { t: "num" }>;
        item = { type: "number", value: t.v === "-" ? -n.v : n.v };
      } else item = primary();
      if (!["number", "string", "boolean", "error"].includes(item.type)) fail("Only constants are allowed in an array constant", t);
      (rows[rows.length - 1] as Node[]).push(item);
      const sep = next();
      if (sep.t === ",") continue;
      if (sep.t === ";") {
        rows.push([]);
        continue;
      }
      if (sep.t === "}") break;
      fail('"," ";" or "}" expected', sep);
    }
    if (rows.some((r) => r.length !== (rows[0] as Node[]).length)) fail("Array constant rows must have the same length", peek());
    return { type: "array", rows };
  }

  const tree = expression();
  if (peek().t !== "end") fail("Unexpected token");
  return tree;
}

/**
 * Visit every cell/range/name reference of a tree.
 * Used to build the dependency graph.
 */
export function walkRefs(node: Node, visit: (n: Extract<Node, { type: "cell" | "range" | "name" }>) => void): void {
  switch (node.type) {
    case "cell":
    case "range":
    case "name":
      visit(node);
      return;
    case "call":
      for (const a of node.args) walkRefs(a, visit);
      return;
    case "unary":
      walkRefs(node.arg, visit);
      return;
    case "binary":
      walkRefs(node.left, visit);
      walkRefs(node.right, visit);
      return;
    default:
      return;
  }
}

/** Names of all functions called in a tree (to report unsupported ones). */
export function functionNames(node: Node, out = new Set<string>()): Set<string> {
  if (node.type === "call") {
    out.add(node.name);
    for (const a of node.args) functionNames(a, out);
  } else if (node.type === "unary") functionNames(node.arg, out);
  else if (node.type === "binary") {
    functionNames(node.left, out);
    functionNames(node.right, out);
  }
  return out;
}
