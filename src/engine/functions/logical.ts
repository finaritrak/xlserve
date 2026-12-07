/**
 * Logical and information functions: IF, IFS, SWITCH, IFERROR, AND/OR,
 * IS* tests, ROW/COLUMN, ROWS/COLUMNS, CHOOSE.
 * @packageDocumentation
 */
import type { Call } from "../evaluator.js";
import { compare, lift1 } from "../evaluator.js";
import type { Node } from "../parser.js";
import { ERR, Matrix, isError, toBool, toNumber, toScalar, type Scalar, type Value } from "../values.js";
import { asMatrix, broadcast, eager, int, scalar, scalars, type Registry } from "./helpers.js";

/** Value of an optional argument; omitted arguments of IF etc. default to FALSE/0. */
const optional = (nodes: Node[], i: number, call: Call, dflt: Value): Value => {
  const n = nodes[i];
  if (!n) return dflt;
  if (n.type === "missing") return 0;
  return call.ev(n);
};

/** Combine booleans of all arguments (ranges: logicals and numbers only). */
function logicalArgs(args: Value[], nodes: Node[]): boolean[] | Scalar {
  const out: boolean[] = [];
  args.forEach((v, i) => {
    const fromRef = v instanceof Matrix || nodes[i]?.type === "cell" || nodes[i]?.type === "range";
    for (const x of scalars([v])) {
      if (isError(x)) throw x;
      if (typeof x === "boolean") out.push(x);
      else if (typeof x === "number") out.push(x !== 0);
      else if (!fromRef && typeof x === "string") {
        const b = toBool(x);
        if (isError(b)) throw b;
        out.push(b);
      }
    }
  });
  return out.length ? out : ERR.VALUE;
}

/** Build an AND/OR/XOR-style function from a combiner over the collected booleans. */
const logical = (combine: (xs: boolean[]) => boolean) =>
  eager(1, 255, (args, _c, nodes) => {
    try {
      const xs = logicalArgs(args, nodes);
      return Array.isArray(xs) ? combine(xs) : xs;
    } catch (e) {
      return e as Scalar;
    }
  });

/** Register logical and information functions. */
export function registerLogical(r: Registry): void {
  r.set("IF", (nodes, call) => {
    if (nodes.length < 1 || nodes.length > 3) return ERR.VALUE;
    const cond = call.ev(nodes[0] as Node);
    if (cond instanceof Matrix) {
      // Array condition: evaluate both branches and pick element-wise.
      const yes = optional(nodes, 1, call, true);
      const no = optional(nodes, 2, call, false);
      return broadcast([cond, yes, no], (c, y, n) => {
        const b = toBool(c);
        return isError(b) ? b : b ? y : n;
      });
    }
    const b = toBool(cond);
    if (isError(b)) return b;
    return b ? optional(nodes, 1, call, true) : optional(nodes, 2, call, false);
  });
  r.set("IFS", (nodes, call) => {
    if (nodes.length < 2 || nodes.length % 2) return ERR.VALUE;
    for (let i = 0; i < nodes.length; i += 2) {
      const b = toBool(toScalar(call.ev(nodes[i] as Node)));
      if (isError(b)) return b;
      if (b) return call.ev(nodes[i + 1] as Node);
    }
    return ERR.NA;
  });
  r.set("SWITCH", (nodes, call) => {
    if (nodes.length < 3) return ERR.VALUE;
    const v = toScalar(call.ev(nodes[0] as Node));
    if (isError(v)) return v;
    let i = 1;
    for (; i + 1 < nodes.length; i += 2) {
      const c = toScalar(call.ev(nodes[i] as Node));
      if (isError(c)) return c;
      if (compare(v, c) === 0 && typeof v === typeof c) return call.ev(nodes[i + 1] as Node);
    }
    return i < nodes.length ? call.ev(nodes[i] as Node) : ERR.NA;
  });
  r.set("IFERROR", (nodes, call) => {
    if (nodes.length !== 2) return ERR.VALUE;
    const v = call.ev(nodes[0] as Node);
    const fallback = () => call.ev(nodes[1] as Node);
    if (v instanceof Matrix) {
      const f = [...v.values()].some(isError) ? toScalar(fallback()) : null;
      return v.map((x) => (isError(x) ? f : x));
    }
    return isError(v) ? fallback() : v;
  });
  r.set("IFNA", (nodes, call) => {
    if (nodes.length !== 2) return ERR.VALUE;
    const v = call.ev(nodes[0] as Node);
    if (v instanceof Matrix) {
      const f = [...v.values()].includes(ERR.NA) ? toScalar(call.ev(nodes[1] as Node)) : null;
      return v.map((x) => (x === ERR.NA ? f : x));
    }
    return v === ERR.NA ? call.ev(nodes[1] as Node) : v;
  });
  r.set("AND", logical((xs) => xs.every(Boolean)));
  r.set("OR", logical((xs) => xs.some(Boolean)));
  r.set("XOR", logical((xs) => xs.filter(Boolean).length % 2 === 1));
  r.set("NOT", scalar(1, 1, (x) => {
    const b = toBool(x);
    return isError(b) ? b : !b;
  }));
  r.set("TRUE", eager(0, 0, () => true));
  r.set("FALSE", eager(0, 0, () => false));

  // IS* functions never fail: they test the value.
  const test = (fn: (x: Scalar) => boolean) => eager(1, 1, (args) => lift1(args[0] as Value, fn));
  r.set("ISBLANK", test((x) => x === null));
  r.set("ISNUMBER", test((x) => typeof x === "number"));
  r.set("ISTEXT", test((x) => typeof x === "string"));
  r.set("ISNONTEXT", test((x) => typeof x !== "string"));
  r.set("ISLOGICAL", test((x) => typeof x === "boolean"));
  r.set("ISERROR", test(isError));
  r.set("ISERR", test((x) => isError(x) && x !== ERR.NA));
  r.set("ISNA", test((x) => x === ERR.NA));
  const parity = (want: number) =>
    scalar(1, 1, (x) => {
      const n = toNumber(x);
      return isError(n) ? n : Math.abs(Math.trunc(n)) % 2 === want;
    });
  r.set("ISEVEN", parity(0));
  r.set("ISODD", parity(1));
  r.set("NA", eager(0, 0, () => ERR.NA));
  r.set("N", eager(1, 1, (args) => {
    const x = toScalar(args[0] as Value);
    return typeof x === "number" ? x : typeof x === "boolean" ? (x ? 1 : 0) : isError(x) ? x : 0;
  }));
  r.set("T", eager(1, 1, (args) => {
    const x = toScalar(args[0] as Value);
    return typeof x === "string" ? x : isError(x) ? x : "";
  }));

  r.set("ROW", (nodes, call) => {
    const n = nodes[0];
    if (!n) return call.ctx.row + 1;
    if (n.type === "cell") return n.row + 1;
    if (n.type === "range" && n.r1 !== null) return n.r1 + 1;
    return ERR.VALUE;
  });
  r.set("COLUMN", (nodes, call) => {
    const n = nodes[0];
    if (!n) return call.ctx.col + 1;
    if (n.type === "cell") return n.col + 1;
    if (n.type === "range" && n.c1 !== null) return n.c1 + 1;
    return ERR.VALUE;
  });
  r.set("ROWS", eager(1, 1, (args) => asMatrix(args[0] as Value).height));
  r.set("COLUMNS", eager(1, 1, (args) => asMatrix(args[0] as Value).width));
  r.set("CHOOSE", (nodes, call) => {
    if (nodes.length < 2) return ERR.VALUE;
    const i = int(call.ev(nodes[0] as Node));
    if (isError(i)) return i;
    if (i < 1 || i >= nodes.length) return ERR.VALUE;
    return call.ev(nodes[i] as Node);
  });
}
