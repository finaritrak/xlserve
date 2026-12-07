/**
 * Public data types of a xlserve model: the serialised workbook, the input and
 * output specifications, the configuration file and calculation results.
 * @packageDocumentation
 */

/** Kind of an input field, which decides how it is rendered and validated. */
export type InputKind = "number" | "percent" | "date" | "text" | "boolean" | "choice";

/** An input of the model: a constant cell whose value the caller may replace. */
export interface InputSpec {
  /** Stable identifier used in the API (`snake_case`, unique). */
  id: string;
  /** Human-readable label, usually the text next to the cell. */
  label: string;
  /** Cell address, sheet-qualified (`Inputs!B3`). */
  cell: string;
  /** Field kind. */
  kind: InputKind;
  /** Value stored in the workbook, used when the caller omits the input. */
  default: number | string | boolean | null;
  /** Number format code of the cell, if any. */
  format?: string;
  /** Unit shown after the field (taken from the cell to the right, e.g. "€"). */
  unit?: string;
  /** Allowed values for `choice` inputs. */
  options?: (string | number)[];
  /** Lower bound (inclusive) for numeric inputs. */
  min?: number;
  /** Upper bound (inclusive) for numeric inputs. */
  max?: number;
  /** Increment for numeric inputs (1 for whole numbers). */
  step?: number;
}

/** An output of the model: a formula cell, or a range returned as a table. */
export interface OutputSpec {
  /** Stable identifier used in the API. */
  id: string;
  /** Human-readable label. */
  label: string;
  /** Cell or range address, sheet-qualified (`Summary!C8`, `Schedule!A2:E13`). */
  cell: string;
  /** Number format code of the cell (single cells only). */
  format?: string;
}

/** A cell as stored in a serialised model. */
export interface StoredCell {
  /** Constant value, or the cached result of a formula. */
  v?: number | string | boolean | null;
  /** Error code of a cached error result. */
  e?: string;
  /** Formula without the leading "=". */
  f?: string;
  /** Number format code. */
  nf?: string;
}

/** A sheet in a serialised model. */
export interface StoredSheet {
  /** Sheet name. */
  name: string;
  /** Number of used rows in the original workbook (bounds whole-column references). */
  rows: number;
  /** Number of used columns in the original workbook. */
  cols: number;
  /** True when the sheet is hidden in the workbook. */
  hidden?: boolean;
  /** Cells keyed by A1 address. */
  cells: Record<string, StoredCell>;
}

/** A defined name. */
export interface StoredName {
  /** The name. */
  name: string;
  /** Its formula text, without "=". */
  ref: string;
  /** Sheet the name is local to, if any. */
  sheet?: string;
}

/** A complete, JSON-serialisable model. */
export interface ModelData {
  /** Format marker and version. */
  format: "xlserve/1";
  /** Title shown on the calculator page. */
  title: string;
  /** Locale used to format output values. */
  locale: "fr" | "en";
  /** The workbook content. */
  sheets: StoredSheet[];
  /** Defined names. */
  names: StoredName[];
  /** Inputs of the model. */
  inputs: InputSpec[];
  /** Outputs of the model. */
  outputs: OutputSpec[];
}

/** An entry of a configuration list: an address or name, or a spec to merge. */
export type ConfigEntry<T> = string | (Partial<T> & { cell: string });

/** User configuration (`xlserve.json`) that overrides automatic detection. */
export interface Config {
  /** Title of the calculator (default: the file name). */
  title?: string;
  /** Locale used to format outputs (default `"fr"`). */
  locale?: "fr" | "en";
  /** Inputs, replacing the detected ones. */
  inputs?: ConfigEntry<InputSpec>[];
  /** Outputs, replacing the detected ones. */
  outputs?: ConfigEntry<OutputSpec>[];
}

/** A computed output value. */
export interface OutputValue {
  /** Raw value of the cell (`null` when empty or an error). */
  value: number | string | boolean | null;
  /** Error code, when the cell evaluates to an error. */
  error?: string;
  /** Value formatted with the cell's number format and the model locale. */
  text: string;
  /** For range outputs: the raw values, row by row. */
  rows?: (number | string | boolean | null)[][];
  /** For range outputs: the formatted values, row by row. */
  texts?: string[][];
}

/** Result of {@link Model.calculate}. */
export interface CalcResult {
  /** Outputs keyed by id. */
  outputs: Record<string, OutputValue>;
  /** Inputs actually used, after coercion and defaults, keyed by id. */
  inputs: Record<string, number | string | boolean | null>;
}

/** Machine-readable reason of an {@link InputIssue}. */
export type IssueCode = "unknown" | "number" | "date" | "boolean" | "text" | "choice" | "min" | "max" | "integer";

/** A problem with one input value. */
export interface InputIssue {
  /** Input id. */
  id: string;
  /** Reason, for clients that show their own messages. */
  code: IssueCode;
  /** Explanation in English. */
  message: string;
  /** The bound that was crossed, for `min` and `max`. */
  limit?: number;
}
