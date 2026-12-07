/**
 * Math and aggregate functions: SUM, SUMIF(S), SUMPRODUCT, ROUND family, MOD…
 * @packageDocumentation
 */
import { ERR, Matrix, isError, toNumber, type Scalar, type Value } from "../values.js";
import { asMatrix, criteria, eager, int, num, numbers, roundHalfAway, scalar, type Registry } from "./helpers.js";

/** Wrap a one-argument numeric function with coercion and broadcasting. */
const n1 = (fn: (x: number) => number | Scalar) =>
  scalar(1, 1, (a) => {
    const x = toNumber(a);
    if (isError(x)) return x;
    const r = fn(x);
    return typeof r === "number" && !Number.isFinite(r) ? ERR.NUM : r;
  });

/** Wrap a numeric function of one required and one optional argument (`dflt` when omitted). */
const n2 = (min: number, fn: (x: number, y: number) => number | Scalar, dflt = 0) =>
  scalar(min, 2, (a, b) => {
    const x = toNumber(a);
    if (isError(x)) return x;
    const y = b === undefined || b === null ? dflt : toNumber(b);
    if (isError(y)) return y;
    const r = fn(x, y);
    return typeof r === "number" && !Number.isFinite(r) ? ERR.NUM : r;
  });

/**
 * Pairs (range, criterion) for the *IFS functions; returns the indexes that match all.
 * @returns matching flat indexes, or an error.
 */
export function matchAll(args: Value[], start: number, size: { h: number; w: number }): boolean[] | Scalar {
  const ok = new Array<boolean>(size.h * size.w).fill(true);
  for (let i = start; i + 1 < args.length; i += 2) {
    const range = asMatrix(args[i] as Value);
    if (range.height !== size.h || range.width !== size.w) return ERR.VALUE;
    const test = criteria(asMatrix(args[i + 1] as Value).at(0, 0));
    let k = 0;
    for (const v of range.values()) {
      if (ok[k] && !test(v)) ok[k] = false;
      k++;
    }
  }
  return ok;
}

/** Register the math functions. */
export function registerMath(r: Registry): void {
  r.set("SUM", eager(1, 255, (args, _c, nodes) => {
    const xs = numbers(args, nodes);
    return isError(xs) ? xs : xs.reduce((s, x) => s + x, 0);
  }));
  r.set("PRODUCT", eager(1, 255, (args, _c, nodes) => {
    const xs = numbers(args, nodes);
    return isError(xs) ? xs : xs.length ? xs.reduce((s, x) => s * x, 1) : 0;
  }));
  r.set("SUMSQ", eager(1, 255, (args, _c, nodes) => {
    const xs = numbers(args, nodes);
    return isError(xs) ? xs : xs.reduce((s, x) => s + x * x, 0);
  }));
  r.set("SUMPRODUCT", eager(1, 255, (args) => {
    const ms = args.map(asMatrix);
    const first = ms[0] as Matrix;
    if (ms.some((m) => m.height !== first.height || m.width !== first.width)) return ERR.VALUE;
    let total = 0;
    for (let i = 0; i < first.height; i++)
      for (let j = 0; j < first.width; j++) {
        let p = 1;
        for (const m of ms) {
          const v = m.at(i, j);
          if (isError(v)) return v;
          p *= typeof v === "number" ? v : 0; // text and logicals count as 0
        }
        total += p;
      }
    return total;
  }));
  r.set("SUMIF", eager(2, 3, (args) => {
    const range = asMatrix(args[0] as Value);
    const sum = args[2] !== undefined && args[2] !== null ? asMatrix(args[2]) : range;
    const test = criteria(asMatrix(args[1] as Value).at(0, 0));
    let s = 0;
    for (let i = 0; i < range.height; i++)
      for (let j = 0; j < range.width; j++) {
        if (!test(range.at(i, j))) continue;
        const v = sum.at(i, j);
        if (isError(v) && v !== ERR.REF) return v;
        if (typeof v === "number") s += v;
      }
    return s;
  }));
  r.set("SUMIFS", eager(3, 255, (args) => {
    const sum = asMatrix(args[0] as Value);
    const ok = matchAll(args, 1, { h: sum.height, w: sum.width });
    if (!Array.isArray(ok)) return ok;
    let s = 0;
    let k = 0;
    for (const v of sum.values()) {
      if (ok[k++]) {
        if (isError(v)) return v;
        if (typeof v === "number") s += v;
      }
    }
    return s;
  }));

  r.set("ABS", n1(Math.abs));
  r.set("SIGN", n1(Math.sign));
  r.set("INT", n1(Math.floor));
  r.set("SQRT", n1((x) => (x < 0 ? ERR.NUM : Math.sqrt(x))));
  r.set("EXP", n1(Math.exp));
  r.set("LN", n1((x) => (x <= 0 ? ERR.NUM : Math.log(x))));
  r.set("LOG10", n1((x) => (x <= 0 ? ERR.NUM : Math.log10(x))));
  r.set("LOG", n2(1, (x, b) => (x <= 0 || b <= 0 || b === 1 ? (b === 1 ? ERR.DIV0 : ERR.NUM) : Math.log(x) / Math.log(b)), 10));
  r.set("POWER", n2(2, (x, y) => (x === 0 && y < 0 ? ERR.DIV0 : x ** y)));
  r.set("PI", eager(0, 0, () => Math.PI));
  r.set("SIN", n1(Math.sin));
  r.set("COS", n1(Math.cos));
  r.set("TAN", n1(Math.tan));
  r.set("RADIANS", n1((x) => (x * Math.PI) / 180));
  r.set("DEGREES", n1((x) => (x * 180) / Math.PI));
  r.set("EVEN", n1((x) => Math.sign(x) * Math.ceil(Math.abs(x) / 2) * 2));
  r.set("ODD", n1((x) => {
    const a = Math.ceil(Math.abs(x));
    return Math.sign(x || 1) * (a % 2 === 1 ? a : a + 1);
  }));
  r.set("FACT", n1((x) => {
    if (x < 0) return ERR.NUM;
    let f = 1;
    for (let i = 2; i <= Math.floor(x); i++) f *= i;
    return f;
  }));
  r.set("ROUND", n2(2, (x, d) => roundHalfAway(x, Math.trunc(d))));
  r.set("ROUNDUP", n2(2, (x, d) => {
    const p = 10 ** Math.trunc(d);
    return (Math.sign(x) * Math.ceil(Number((Math.abs(x) * p).toPrecision(15)))) / p;
  }));
  r.set("ROUNDDOWN", n2(2, (x, d) => {
    const p = 10 ** Math.trunc(d);
    return (Math.sign(x) * Math.floor(Number((Math.abs(x) * p).toPrecision(15)))) / p;
  }));
  r.set("TRUNC", n2(1, (x, d) => {
    const p = 10 ** Math.trunc(d);
    return Math.trunc(Number((x * p).toPrecision(15))) / p;
  }));
  r.set("MOD", n2(2, (x, y) => (y === 0 ? ERR.DIV0 : x - y * Math.floor(x / y))));
  r.set("QUOTIENT", n2(2, (x, y) => (y === 0 ? ERR.DIV0 : Math.trunc(x / y))));
  r.set("MROUND", n2(2, (x, m) => (m === 0 ? 0 : x * m < 0 ? ERR.NUM : roundHalfAway(x / m, 0) * m)));
  r.set("CEILING", n2(2, (x, s) => (s === 0 ? 0 : x > 0 && s < 0 ? ERR.NUM : Math.ceil(Number((x / s).toPrecision(15))) * s)));
  r.set("FLOOR", n2(2, (x, s) => (s === 0 ? ERR.DIV0 : x > 0 && s < 0 ? ERR.NUM : Math.floor(Number((x / s).toPrecision(15))) * s)));
  r.set("CEILING.MATH", eager(1, 3, (args) => {
    const x = num(args[0] as Value);
    const s = args[1] == null ? 1 : num(args[1]);
    const mode = args[2] == null ? 0 : num(args[2]);
    if (isError(x)) return x;
    if (isError(s)) return s;
    if (isError(mode)) return mode;
    const step = Math.abs(s) || 1;
    if (x < 0 && mode !== 0) return -Math.ceil(Number((-x / step).toPrecision(15))) * step;
    return Math.ceil(Number((x / step).toPrecision(15))) * step;
  }));
  r.set("FLOOR.MATH", eager(1, 3, (args) => {
    const x = num(args[0] as Value);
    const s = args[1] == null ? 1 : num(args[1]);
    const mode = args[2] == null ? 0 : num(args[2]);
    if (isError(x)) return x;
    if (isError(s)) return s;
    if (isError(mode)) return mode;
    const step = Math.abs(s) || 1;
    if (x < 0 && mode !== 0) return -Math.floor(Number((-x / step).toPrecision(15))) * step;
    return Math.floor(Number((x / step).toPrecision(15))) * step;
  }));
  r.set("GCD", eager(1, 255, (args, _c, nodes) => {
    const xs = numbers(args, nodes);
    if (isError(xs)) return xs;
    if (xs.some((x) => x < 0)) return ERR.NUM;
    const g = (a: number, b: number): number => (b === 0 ? a : g(b, a % b));
    return xs.map(Math.trunc).reduce(g, 0);
  }));
  r.set("LCM", eager(1, 255, (args, _c, nodes) => {
    const xs = numbers(args, nodes);
    if (isError(xs)) return xs;
    if (xs.some((x) => x < 0)) return ERR.NUM;
    const g = (a: number, b: number): number => (b === 0 ? a : g(b, a % b));
    return xs.map(Math.trunc).reduce((a, b) => (a === 0 || b === 0 ? 0 : (a * b) / g(a, b)), 1);
  }));
  r.set("SEQUENCE", eager(1, 4, (args) => {
    const rows = int(args[0] as Value);
    const cols = args[1] == null ? 1 : int(args[1]);
    const start = args[2] == null ? 1 : num(args[2]);
    const step = args[3] == null ? 1 : num(args[3]);
    for (const v of [rows, cols, start, step]) if (isError(v)) return v;
    if ((rows as number) < 1 || (cols as number) < 1) return ERR.CALC;
    return new Matrix(
      Array.from({ length: rows as number }, (_, i) =>
        Array.from({ length: cols as number }, (_, j) => (start as number) + (i * (cols as number) + j) * (step as number)),
      ),
    );
  }));
}
