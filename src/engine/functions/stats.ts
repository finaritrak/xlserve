/**
 * Counting and statistics: COUNT family, AVERAGE family, MIN/MAX, MEDIAN,
 * LARGE/SMALL, RANK, standard deviation and variance.
 * @packageDocumentation
 */
import { ERR, isError, type Value } from "../values.js";
import { asMatrix, criteria, eager, int, num, numbers, scalars, type Registry } from "./helpers.js";
import { matchAll } from "./math.js";

/** Aggregate over the numbers of the arguments; `empty` is returned when there are none. */
const agg = (fn: (xs: number[]) => number | Value, opts: { a?: boolean } = {}) =>
  eager(1, 255, (args, _c, nodes) => {
    const xs = numbers(args, nodes, { countLogicalsInRefs: opts.a });
    return isError(xs) ? xs : fn(xs);
  });

/** Arithmetic mean of a non-empty list. */
const mean = (xs: number[]) => xs.reduce((s, x) => s + x, 0) / xs.length;

/** Sample (n - 1) or population (n) variance; #DIV/0! when there are too few values. */
function variance(xs: number[], sample: boolean): number | Value {
  if (xs.length < (sample ? 2 : 1)) return ERR.DIV0;
  const m = mean(xs);
  return xs.reduce((s, x) => s + (x - m) ** 2, 0) / (xs.length - (sample ? 1 : 0));
}

/** The k-th value of a sorted copy. */
const kth = (desc: boolean) =>
  eager(2, 2, (args) => {
    const xs: number[] = [];
    for (const v of scalars([args[0] as Value])) {
      if (isError(v)) return v;
      if (typeof v === "number") xs.push(v);
    }
    const k = int(args[1] as Value);
    if (isError(k)) return k;
    if (k < 1 || k > xs.length) return ERR.NUM;
    xs.sort((a, b) => (desc ? b - a : a - b));
    return xs[k - 1] as number;
  });

/** Register the statistical functions. */
export function registerStats(r: Registry): void {
  r.set("COUNT", eager(1, 255, (args, _c, nodes) => {
    let n = 0;
    args.forEach((v, i) => {
      const fromRef = asMatrix(v) === v || nodes[i]?.type === "cell" || nodes[i]?.type === "range" || nodes[i]?.type === "name";
      for (const x of scalars([v])) {
        if (typeof x === "number") n++;
        else if (!fromRef && (typeof x === "boolean" || (typeof x === "string" && !isError(num(x))))) n++;
      }
    });
    return n;
  }));
  r.set("COUNTA", eager(1, 255, (args, _c, nodes) => {
    let n = 0;
    args.forEach((v, i) => {
      for (const x of scalars([v])) if (x !== null || nodes[i]?.type === "missing") n++;
    });
    return n;
  }));
  r.set("COUNTBLANK", eager(1, 1, (args) => {
    let n = 0;
    for (const x of scalars(args)) if (x === null || x === "") n++;
    return n;
  }));
  r.set("COUNTIF", eager(2, 2, (args) => {
    const test = criteria(asMatrix(args[1] as Value).at(0, 0));
    let n = 0;
    for (const v of scalars([args[0] as Value])) if (test(v)) n++;
    return n;
  }));
  r.set("COUNTIFS", eager(2, 254, (args) => {
    const first = asMatrix(args[0] as Value);
    const ok = matchAll(args, 0, { h: first.height, w: first.width });
    return Array.isArray(ok) ? ok.filter(Boolean).length : ok;
  }));

  r.set("AVERAGE", agg((xs) => (xs.length ? mean(xs) : ERR.DIV0)));
  r.set("AVERAGEA", agg((xs) => (xs.length ? mean(xs) : ERR.DIV0), { a: true }));
  r.set("AVERAGEIF", eager(2, 3, (args) => {
    const range = asMatrix(args[0] as Value);
    const vals = args[2] != null ? asMatrix(args[2]) : range;
    const test = criteria(asMatrix(args[1] as Value).at(0, 0));
    let s = 0;
    let n = 0;
    for (let i = 0; i < range.height; i++)
      for (let j = 0; j < range.width; j++) {
        if (!test(range.at(i, j))) continue;
        const v = vals.at(i, j);
        if (isError(v) && v !== ERR.REF) return v;
        if (typeof v === "number") {
          s += v;
          n++;
        }
      }
    return n ? s / n : ERR.DIV0;
  }));
  r.set("AVERAGEIFS", eager(3, 255, (args) => {
    const vals = asMatrix(args[0] as Value);
    const ok = matchAll(args, 1, { h: vals.height, w: vals.width });
    if (!Array.isArray(ok)) return ok;
    let s = 0;
    let n = 0;
    let k = 0;
    for (const v of vals.values()) {
      if (ok[k++] && typeof v === "number") {
        s += v;
        n++;
      }
    }
    return n ? s / n : ERR.DIV0;
  }));
  const extreme = (pick: (a: number, b: number) => number) =>
    agg((xs) => (xs.length ? xs.reduce((a, b) => pick(a, b)) : 0));
  r.set("MAX", extreme(Math.max));
  r.set("MIN", extreme(Math.min));
  const extremeIfs = (pick: (a: number, b: number) => number) =>
    eager(3, 255, (args) => {
      const vals = asMatrix(args[0] as Value);
      const ok = matchAll(args, 1, { h: vals.height, w: vals.width });
      if (!Array.isArray(ok)) return ok;
      const xs: number[] = [];
      let k = 0;
      for (const v of vals.values()) if (ok[k++] && typeof v === "number") xs.push(v);
      return xs.length ? xs.reduce((a, b) => pick(a, b)) : 0;
    });
  r.set("MAXIFS", extremeIfs(Math.max));
  r.set("MINIFS", extremeIfs(Math.min));
  r.set("MEDIAN", agg((xs) => {
    if (!xs.length) return ERR.NUM;
    const s = [...xs].sort((a, b) => a - b);
    const m = s.length >> 1;
    return s.length % 2 ? (s[m] as number) : ((s[m - 1] as number) + (s[m] as number)) / 2;
  }));
  r.set("LARGE", kth(true));
  r.set("SMALL", kth(false));
  const rank = eager(2, 3, (args) => {
    const x = num(args[0] as Value);
    if (isError(x)) return x;
    const order = args[2] == null ? 0 : num(args[2]);
    if (isError(order)) return order;
    const xs: number[] = [];
    for (const v of scalars([args[1] as Value])) if (typeof v === "number") xs.push(v);
    if (!xs.includes(x)) return ERR.NA;
    return 1 + xs.filter((y) => (order ? y < x : y > x)).length;
  });
  r.set("RANK", rank);
  r.set("RANK.EQ", rank);
  const sd = (sample: boolean) => agg((xs) => {
    const v = variance(xs, sample);
    return typeof v === "number" ? Math.sqrt(v) : v;
  });
  r.set("STDEV", sd(true));
  r.set("STDEV.S", sd(true));
  r.set("STDEV.P", sd(false));
  r.set("STDEVP", sd(false));
  r.set("VAR", agg((xs) => variance(xs, true)));
  r.set("VAR.S", agg((xs) => variance(xs, true)));
  r.set("VAR.P", agg((xs) => variance(xs, false)));
  r.set("VARP", agg((xs) => variance(xs, false)));
}
