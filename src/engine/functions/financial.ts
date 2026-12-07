/**
 * Financial functions: PMT, IPMT, PPMT, PV, FV, NPER, RATE, NPV, IRR, XNPV, XIRR.
 * Signs follow Excel's cash-flow convention (money paid out is negative).
 * @packageDocumentation
 */
import { ERR, isError, toNumber, type Scalar, type Value } from "../values.js";
import { eager, scalar, scalars, type Registry } from "./helpers.js";

/** Numbers of the arguments, with optional ones defaulting to 0. */
function nums(args: Scalar[], required: number): number[] | Scalar {
  const out: number[] = [];
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if ((a === undefined || a === null) && i >= required) {
      out.push(0);
      continue;
    }
    const n = toNumber(a ?? null);
    if (isError(n)) return n;
    out.push(n);
  }
  return out;
}

/** Payment per period. `type` 1 = payment at the beginning of the period. */
export function pmt(rate: number, nper: number, pv: number, fv = 0, type = 0): number {
  if (rate === 0) return -(pv + fv) / nper;
  const f = (1 + rate) ** nper;
  return (-rate * (pv * f + fv)) / ((1 + rate * type) * (f - 1));
}

/** Future value. */
export function fv(rate: number, nper: number, payment: number, pv = 0, type = 0): number {
  if (rate === 0) return -(pv + payment * nper);
  const f = (1 + rate) ** nper;
  return -(pv * f + (payment * (1 + rate * type) * (f - 1)) / rate);
}

/** Interest part of payment number `per`. */
function ipmt(rate: number, per: number, nper: number, pv: number, fvv = 0, type = 0): number {
  const p = pmt(rate, nper, pv, fvv, type);
  if (per === 1 && type === 1) return 0;
  const balance = fv(rate, per - 1, p, pv, type);
  const interest = balance * rate;
  return type === 1 ? interest / (1 + rate) : interest;
}

/** Newton's method with a bisection fallback, for RATE/IRR/XIRR. */
function solve(f: (x: number) => number, guess: number): number | null {
  let x = guess;
  for (let i = 0; i < 100; i++) {
    const y = f(x);
    if (Math.abs(y) < 1e-10) return x;
    const h = Math.max(1e-7, Math.abs(x) * 1e-7);
    const d = (f(x + h) - y) / h;
    if (!Number.isFinite(d) || d === 0) break;
    const nx = x - y / d;
    if (!Number.isFinite(nx) || nx <= -1) break;
    if (Math.abs(nx - x) < 1e-12) return nx;
    x = nx;
  }
  // Bisection on a wide bracket.
  let lo = -0.9999;
  let hi = 10;
  let flo = f(lo);
  if (!Number.isFinite(flo) || flo * f(hi) > 0) return null;
  for (let i = 0; i < 300; i++) {
    const mid = (lo + hi) / 2;
    const fm = f(mid);
    if (Math.abs(fm) < 1e-10) return mid;
    if (flo * fm < 0) hi = mid;
    else {
      lo = mid;
      flo = fm;
    }
  }
  return (lo + hi) / 2;
}

/** Register the financial functions. */
export function registerFinancial(r: Registry): void {
  r.set("PMT", scalar(3, 5, (...a) => {
    const x = nums(a, 3);
    if (!Array.isArray(x)) return x;
    const [rate, nper, pv, f, t] = x as [number, number, number, number?, number?];
    if (nper === 0) return ERR.NUM;
    return pmt(rate, nper, pv, f ?? 0, t ? 1 : 0);
  }));
  r.set("FV", scalar(3, 5, (...a) => {
    const x = nums(a, 3);
    if (!Array.isArray(x)) return x;
    const [rate, nper, p, pv, t] = x as [number, number, number, number?, number?];
    return fv(rate, nper, p, pv ?? 0, t ? 1 : 0);
  }));
  r.set("PV", scalar(3, 5, (...a) => {
    const x = nums(a, 3);
    if (!Array.isArray(x)) return x;
    const [rate, nper, p, f = 0, t = 0] = x as [number, number, number, number?, number?];
    if (rate === 0) return -(p * nper + f);
    const g = (1 + rate) ** nper;
    return -(f + (p * (1 + rate * (t ? 1 : 0)) * (g - 1)) / rate) / g;
  }));
  r.set("NPER", scalar(3, 5, (...a) => {
    const x = nums(a, 3);
    if (!Array.isArray(x)) return x;
    const [rate, p, pv, f = 0, t = 0] = x as [number, number, number, number?, number?];
    if (rate === 0) return p === 0 ? ERR.NUM : -(pv + f) / p;
    const k = p * (1 + rate * (t ? 1 : 0));
    const v = (k - f * rate) / (k + pv * rate);
    return v <= 0 ? ERR.NUM : Math.log(v) / Math.log(1 + rate);
  }));
  r.set("IPMT", scalar(4, 6, (...a) => {
    const x = nums(a, 4);
    if (!Array.isArray(x)) return x;
    const [rate, per, nper, pv, f = 0, t = 0] = x as [number, number, number, number, number?, number?];
    if (per < 1 || per > nper) return ERR.NUM;
    return ipmt(rate, per, nper, pv, f, t ? 1 : 0);
  }));
  r.set("PPMT", scalar(4, 6, (...a) => {
    const x = nums(a, 4);
    if (!Array.isArray(x)) return x;
    const [rate, per, nper, pv, f = 0, t = 0] = x as [number, number, number, number, number?, number?];
    if (per < 1 || per > nper) return ERR.NUM;
    return pmt(rate, nper, pv, f, t ? 1 : 0) - ipmt(rate, per, nper, pv, f, t ? 1 : 0);
  }));
  r.set("RATE", scalar(3, 6, (...a) => {
    const x = nums(a, 3);
    if (!Array.isArray(x)) return x;
    const [nper, p, pv, f = 0, t = 0, guess = 0.1] = x as [number, number, number, number?, number?, number?];
    const res = solve((rate) => {
      if (Math.abs(rate) < 1e-12) return pv + p * nper + f;
      const g = (1 + rate) ** nper;
      return pv * g + (p * (1 + rate * (t ? 1 : 0)) * (g - 1)) / rate + f;
    }, guess || 0.1);
    return res === null ? ERR.NUM : res;
  }));
  r.set("NPV", eager(2, 255, (args) => {
    const rate = toNumber(args[0] as Scalar);
    if (isError(rate)) return rate;
    let total = 0;
    let i = 1;
    for (const v of scalars(args.slice(1) as Value[])) {
      if (isError(v)) return v;
      if (typeof v !== "number") continue;
      total += v / (1 + rate) ** i++;
    }
    return total;
  }));
  r.set("IRR", eager(1, 2, (args) => {
    const flows: number[] = [];
    for (const v of scalars([args[0] as Value])) {
      if (isError(v)) return v;
      if (typeof v === "number") flows.push(v);
    }
    if (!flows.some((v) => v > 0) || !flows.some((v) => v < 0)) return ERR.NUM;
    const guess = args[1] == null ? 0.1 : toNumber(args[1] as Scalar);
    if (isError(guess)) return guess;
    const res = solve((rate) => flows.reduce((s, v, k) => s + v / (1 + rate) ** k, 0), guess);
    return res === null ? ERR.NUM : res;
  }));
  const dated = (args: Value[]): { v: number[]; d: number[] } | Scalar => {
    const v: number[] = [];
    const d: number[] = [];
    for (const x of scalars([args[0] as Value])) {
      const n = toNumber(x);
      if (isError(n)) return n;
      v.push(n);
    }
    for (const x of scalars([args[1] as Value])) {
      const n = toNumber(x);
      if (isError(n)) return n;
      d.push(Math.floor(n));
    }
    return v.length === d.length && v.length > 0 ? { v, d } : ERR.NUM;
  };
  const xnpv = (rate: number, v: number[], d: number[]) => v.reduce((s, x, i) => s + x / (1 + rate) ** (((d[i] as number) - (d[0] as number)) / 365), 0);
  r.set("XNPV", eager(3, 3, (args) => {
    const rate = toNumber(args[0] as Scalar);
    if (isError(rate)) return rate;
    const f = dated(args.slice(1));
    if (!(f && typeof f === "object" && "v" in f)) return f as Scalar;
    return xnpv(rate, f.v, f.d);
  }));
  r.set("XIRR", eager(2, 3, (args) => {
    const f = dated(args);
    if (!(f && typeof f === "object" && "v" in f)) return f as Scalar;
    if (!f.v.some((x) => x > 0) || !f.v.some((x) => x < 0)) return ERR.NUM;
    const guess = args[2] == null ? 0.1 : toNumber(args[2] as Scalar);
    if (isError(guess)) return guess;
    const res = solve((rate) => xnpv(rate, f.v, f.d), guess);
    return res === null ? ERR.NUM : res;
  }));
}
