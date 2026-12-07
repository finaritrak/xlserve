/**
 * xlserve — turn an Excel model into a web calculator and a JSON API.
 *
 * ```ts
 * import { Model } from "xlserve";
 * const model = Model.fromXlsx(readFileSync("loan.xlsx"));
 * model.calculate({ montant: 200000, duree: 300, taux: 0.035 }).outputs.mensualite_totale.text; // "1 061,25 €"
 * ```
 * @packageDocumentation
 */
export { Model, InputError, ConfigError } from "./model/model.js";
export type { BuildOptions, CalcOptions, Mismatch, ScanReport, VerifyReport } from "./model/model.js";
export type * from "./model/types.js";
export { readXlsx, WorkbookError } from "./xlsx/reader.js";
export type { Workbook, Sheet, Cell, Validation } from "./xlsx/reader.js";
export { parseFormula, FormulaSyntaxError } from "./engine/parser.js";
export type { Node } from "./engine/parser.js";
export { Evaluator } from "./engine/evaluator.js";
export type { EvalContext, FunctionImpl } from "./engine/evaluator.js";
export { builtinFunctions } from "./engine/functions/index.js";
export { formatNumber, FR, EN } from "./engine/format.js";
export { ExcelError, Matrix } from "./engine/values.js";
export { createHandler, serve } from "./server.js";
export type { ServeOptions } from "./server.js";
export { renderPage } from "./page.js";
export { openApi } from "./openapi.js";
