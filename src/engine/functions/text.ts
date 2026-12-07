/**
 * Text functions: CONCAT/TEXTJOIN, LEFT/RIGHT/MID, FIND/SEARCH, SUBSTITUTE,
 * TEXT, VALUE, PROPER…
 * @packageDocumentation
 */
import { formatNumber } from "../format.js";
import { ERR, isError, toNumber, toText, type Scalar, type Value } from "../values.js";
import { bool, eager, scalar, scalars, text, wildcard, type Registry } from "./helpers.js";

/** Wrap a one-argument text function with coercion and broadcasting. */
const t1 = (fn: (s: string) => Scalar) =>
  scalar(1, 1, (a) => {
    const s = toText(a);
    return isError(s) ? s : fn(s);
  });

/** Text + optional count argument (LEFT, RIGHT). */
const side = (fromEnd: boolean) =>
  scalar(1, 2, (a, n) => {
    const s = toText(a);
    if (isError(s)) return s;
    const k = n === undefined || n === null ? 1 : toNumber(n);
    if (isError(k)) return k;
    if (k < 0) return ERR.VALUE;
    const count = Math.trunc(k);
    const chars = [...s];
    return fromEnd ? chars.slice(Math.max(0, chars.length - count)).join("") : chars.slice(0, count).join("");
  });

/** Register the text functions. */
export function registerText(r: Registry): void {
  const concat = eager(1, 255, (args) => {
    let out = "";
    for (const v of scalars(args)) {
      const s = toText(v);
      if (isError(s)) return s;
      out += s;
    }
    return out;
  });
  r.set("CONCAT", concat);
  r.set("CONCATENATE", concat);
  r.set("TEXTJOIN", eager(3, 255, (args) => {
    const sep = text(args[0] as Value);
    const skip = bool(args[1] as Value);
    if (isError(sep)) return sep;
    if (isError(skip)) return skip;
    const parts: string[] = [];
    for (const v of scalars(args.slice(2))) {
      const s = toText(v);
      if (isError(s)) return s;
      if (!(skip && s === "")) parts.push(s);
    }
    return parts.join(sep);
  }));
  r.set("LEFT", side(false));
  r.set("RIGHT", side(true));
  r.set("MID", scalar(3, 3, (a, b, c) => {
    const s = toText(a);
    const start = toNumber(b);
    const len = toNumber(c);
    if (isError(s)) return s;
    if (isError(start)) return start;
    if (isError(len)) return len;
    if (start < 1 || len < 0) return ERR.VALUE;
    return [...s].slice(Math.trunc(start) - 1, Math.trunc(start) - 1 + Math.trunc(len)).join("");
  }));
  r.set("LEN", t1((s) => [...s].length));
  r.set("UPPER", t1((s) => s.toUpperCase()));
  r.set("LOWER", t1((s) => s.toLowerCase()));
  r.set("PROPER", t1((s) => s.toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, p: string, c: string) => p + c.toUpperCase())));
  r.set("TRIM", t1((s) => s.replace(/ +/g, " ").trim()));
  r.set("CLEAN", t1((s) => s.replace(/[\x00-\x1f]/g, "")));
  r.set("EXACT", scalar(2, 2, (a, b) => {
    const x = toText(a);
    const y = toText(b);
    return isError(x) ? x : isError(y) ? y : x === y;
  }));
  r.set("REPT", scalar(2, 2, (a, n) => {
    const s = toText(a);
    const k = toNumber(n);
    if (isError(s)) return s;
    if (isError(k)) return k;
    return k < 0 ? ERR.VALUE : s.repeat(Math.trunc(k));
  }));
  r.set("SUBSTITUTE", scalar(3, 4, (a, b, c, d) => {
    const s = toText(a);
    const from = toText(b);
    const to = toText(c);
    if (isError(s)) return s;
    if (isError(from)) return from;
    if (isError(to)) return to;
    if (from === "") return s;
    if (d === undefined || d === null) return s.split(from).join(to);
    const nth = toNumber(d);
    if (isError(nth)) return nth;
    if (nth < 1) return ERR.VALUE;
    let idx = -1;
    for (let k = 0; k < Math.trunc(nth); k++) {
      idx = s.indexOf(from, idx + 1);
      if (idx < 0) return s;
    }
    return s.slice(0, idx) + to + s.slice(idx + from.length);
  }));
  r.set("REPLACE", scalar(4, 4, (a, b, c, d) => {
    const s = toText(a);
    const start = toNumber(b);
    const len = toNumber(c);
    const add = toText(d);
    for (const v of [s, start, len, add]) if (isError(v)) return v;
    if ((start as number) < 1 || (len as number) < 0) return ERR.VALUE;
    const chars = [...(s as string)];
    chars.splice(Math.trunc(start as number) - 1, Math.trunc(len as number), add as string);
    return chars.join("");
  }));
  const find = (caseless: boolean) =>
    scalar(2, 3, (a, b, c) => {
      const needle = toText(a);
      const hay = toText(b);
      const start = c === undefined || c === null ? 1 : toNumber(c);
      if (isError(needle)) return needle;
      if (isError(hay)) return hay;
      if (isError(start)) return start;
      if (start < 1 || start > hay.length + 1) return ERR.VALUE;
      if (caseless) {
        // SEARCH accepts wildcards.
        const re = new RegExp(wildcard(needle).source.slice(1, -1), "i");
        const m = re.exec(hay.slice(Math.trunc(start) - 1));
        return m ? m.index + Math.trunc(start) : ERR.VALUE;
      }
      const i = hay.indexOf(needle, Math.trunc(start) - 1);
      return i < 0 ? ERR.VALUE : i + 1;
    });
  r.set("FIND", find(false));
  r.set("SEARCH", find(true));
  r.set("VALUE", scalar(1, 1, (a) => {
    if (typeof a === "number") return a;
    const s = toText(a);
    if (isError(s)) return s;
    const n = toNumber(s.replace(/\s/g, "").replace(/,(?=\d{3}\b)/g, ""));
    return n;
  }));
  r.set("TEXT", scalar(2, 2, (a, f) => {
    const fmt = toText(f);
    if (isError(fmt)) return fmt;
    if (typeof a === "string") {
      const n = toNumber(a);
      if (isError(n)) return a;
      return formatNumber(n, fmt);
    }
    if (isError(a)) return a;
    const n = toNumber(a);
    return isError(n) ? n : formatNumber(n, fmt);
  }));
  r.set("FIXED", scalar(1, 3, (a, d, noCommas) => {
    const n = toNumber(a);
    const digits = d === undefined || d === null ? 2 : toNumber(d);
    if (isError(n)) return n;
    if (isError(digits)) return digits;
    const fmt = `${noCommas === true ? "0" : "#,##0"}${digits > 0 ? `.${"0".repeat(Math.trunc(digits))}` : ""}`;
    return formatNumber(n, fmt);
  }));
  r.set("CHAR", scalar(1, 1, (a) => {
    const n = toNumber(a);
    return isError(n) ? n : n < 1 || n > 255 ? ERR.VALUE : String.fromCharCode(Math.trunc(n));
  }));
  r.set("UNICHAR", scalar(1, 1, (a) => {
    const n = toNumber(a);
    return isError(n) ? n : n < 1 ? ERR.VALUE : String.fromCodePoint(Math.trunc(n));
  }));
  r.set("CODE", t1((s) => (s === "" ? ERR.VALUE : s.charCodeAt(0))));
  r.set("UNICODE", t1((s) => (s === "" ? ERR.VALUE : (s.codePointAt(0) as number))));
}
