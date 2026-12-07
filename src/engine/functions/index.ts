/**
 * The built-in function library.
 * @packageDocumentation
 */
import type { FunctionImpl } from "../evaluator.js";
import { registerDate } from "./date.js";
import { registerFinancial } from "./financial.js";
import { registerLogical } from "./logical.js";
import { registerLookup } from "./lookup.js";
import { registerMath } from "./math.js";
import { registerStats } from "./stats.js";
import { registerText } from "./text.js";

/** Create a registry holding every built-in function. */
export function builtinFunctions(): Map<string, FunctionImpl> {
  const r = new Map<string, FunctionImpl>();
  registerMath(r);
  registerStats(r);
  registerLogical(r);
  registerLookup(r);
  registerText(r);
  registerDate(r);
  registerFinancial(r);
  return r;
}
