/**
 * Read an .xlsx workbook into plain data the engine can run: values exactly as
 * Excel stores them (dates stay serial numbers), formulas (shared formulas
 * expanded), number formats for display, and defined names.
 * @packageDocumentation
 */
import { strFromU8, unzipSync } from "fflate";

import { parseAddress, shiftFormula } from "./refs.js";
import { allText, child, children, find, parseXml, type El } from "./xml.js";

/** One stored cell. */
export interface Cell {
  /** Value as last computed by the spreadsheet application. `null` for an empty formula result. */
  v: number | string | boolean | null;
  /** Error code (e.g. `"#DIV/0!"`) when the stored value is an error. */
  e?: string;
  /** Formula without the leading "=". */
  f?: string;
  /** Number format code (e.g. `"0.00%"`, `"dd/mm/yyyy"`), when not "General". */
  nf?: string;
}

/** A worksheet. */
export interface Sheet {
  /** Sheet name as shown on its tab. */
  name: string;
  /** `rows[r][c]`, 0-based, dense up to the last used row/column. */
  rows: (Cell | undefined)[][];
  /** Number of rows in `rows`. */
  nRows: number;
  /** Number of columns (max row length). */
  nCols: number;
  /** True for hidden and very hidden sheets. */
  hidden?: boolean;
  /** Data-validation rules of the sheet ("list" and numeric ranges). */
  validations?: Validation[];
}

/** A data-validation rule, as stored in the sheet (formulas without "="). */
export interface Validation {
  /** Space-separated target ranges, e.g. `"B3 D5:D9"`. */
  sqref: string;
  /** Rule type: `"list"`, `"whole"`, `"decimal"`, `"date"`, `"textLength"`… */
  type: string;
  /** Comparison operator for numeric rules (default `"between"`). */
  operator?: string;
  /** First formula: the list source (`"\"a,b,c\""` or a range) or the lower bound. */
  formula1?: string;
  /** Second formula: the upper bound of `between` rules. */
  formula2?: string;
}

/** A defined name, e.g. `Rate` → `Inputs!$B$2`. */
export interface DefinedName {
  name: string;
  /** Formula text of the name, without "=". */
  ref: string;
  /** Set when the name is local to one sheet. */
  sheet?: string;
}

/** A whole workbook. */
export interface Workbook {
  sheets: Sheet[];
  names: DefinedName[];
  /** True when the file uses the 1904 date system (old Mac files). */
  date1904?: boolean;
}

/** Raised when a file cannot be read as .xlsx. */
export class WorkbookError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "WorkbookError";
  }
}

/** Built-in number format codes (ECMA-376 §18.8.30) we need for display. */
const BUILTIN_FORMATS: Record<number, string> = {
  1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
  14: "dd/mm/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM",
  20: "h:mm", 21: "h:mm:ss", 22: "dd/mm/yyyy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
};

/**
 * Parse an .xlsx file.
 * @param data - The file content.
 * @throws WorkbookError for non-xlsx, corrupted or encrypted files.
 */
export function readXlsx(data: Uint8Array | ArrayBuffer): Workbook {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    throw new WorkbookError("Not an .xlsx file (old .xls files are not supported: save it as .xlsx).");
  }
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes, { filter: (f) => f.name.endsWith(".xml") || f.name.endsWith(".rels") });
  } catch {
    throw new WorkbookError("Unreadable .xlsx file (corrupted or password-protected).");
  }
  const xml = (path: string): El | undefined => {
    const f = files[path];
    return f ? parseXml(strFromU8(f)) : undefined;
  };

  const workbook = xml("xl/workbook.xml");
  if (!workbook) throw new WorkbookError("Invalid workbook: xl/workbook.xml is missing (password-protected file?).");
  const rels = new Map<string, string>();
  for (const r of children(find(xml("xl/_rels/workbook.xml.rels"), "Relationships") ?? xml("xl/_rels/workbook.xml.rels"), "Relationship")) {
    const target = r.attrs.Target ?? "";
    rels.set(r.attrs.Id ?? "", target.startsWith("/") ? target.slice(1) : `xl/${target}`);
  }
  const date1904 = ["1", "true"].includes(find(workbook, "workbookPr")?.attrs.date1904 ?? "");
  const shared = children(find(xml("xl/sharedStrings.xml"), "sst"), "si").map(textOf);
  const formats = readFormats(xml("xl/styles.xml"));

  const sheetEls = children(find(workbook, "sheets"), "sheet");
  const sheets: Sheet[] = [];
  for (const s of sheetEls) {
    const path = rels.get(s.attrs.id ?? "");
    const part = path ? xml(path) : undefined;
    if (!part || !find(part, "sheetData")) continue; // chart sheets, dialog sheets…
    const sheet = readSheet(part, s.attrs.name ?? `Sheet${sheets.length + 1}`, shared, formats);
    if (s.attrs.state === "hidden" || s.attrs.state === "veryHidden") sheet.hidden = true;
    sheets.push(sheet);
  }

  const names: DefinedName[] = [];
  for (const dn of children(find(workbook, "definedNames"), "definedName")) {
    const name = dn.attrs.name ?? "";
    if (!name || name.startsWith("_xlnm.") || dn.attrs.hidden === "1") continue; // print areas, filters…
    const local = dn.attrs.localSheetId !== undefined ? sheetEls[Number(dn.attrs.localSheetId)]?.attrs.name : undefined;
    names.push({ name, ref: dn.text.trim(), ...(local !== undefined ? { sheet: local } : {}) });
  }
  return { sheets, names, ...(date1904 ? { date1904 } : {}) };
}

/** Text of a shared or inline string: every <t>, skipping phonetic runs. */
function textOf(el: El): string {
  const parts: string[] = [];
  const walk = (e: El) => {
    for (const c of e.children) {
      if (c.name === "rPh" || c.name === "phoneticPr") continue;
      if (c.name === "t") parts.push(allText(c));
      else walk(c);
    }
  };
  walk(el);
  return parts
    .join("")
    .replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(Number.parseInt(h, 16)))
    .replace(/\r\n?/g, "\n");
}

/** Style index → number format code (only non-General formats are kept). */
function readFormats(styles: El | undefined): Map<number, string> {
  const custom = new Map<number, string>();
  for (const nf of children(find(styles, "numFmts"), "numFmt")) custom.set(Number(nf.attrs.numFmtId), nf.attrs.formatCode ?? "");
  const out = new Map<number, string>();
  children(find(styles, "cellXfs"), "xf").forEach((xf, i) => {
    const id = Number(xf.attrs.numFmtId ?? 0);
    const code = custom.get(id) ?? BUILTIN_FORMATS[id];
    if (code && code !== "General") out.set(i, code);
  });
  return out;
}

/** Read one worksheet part. */
function readSheet(part: El, name: string, shared: string[], formats: Map<number, string>): Sheet {
  const rows: (Cell | undefined)[][] = [];
  const masters = new Map<string, { f: string; row: number; col: number }>();
  let nCols = 0;
  let rowIdx = -1;
  for (const row of children(find(part, "sheetData"), "row")) {
    rowIdx = row.attrs.r ? Number(row.attrs.r) - 1 : rowIdx + 1;
    let colIdx = -1;
    for (const c of children(row, "c")) {
      if (c.attrs.r) {
        const a = parseAddress(c.attrs.r);
        colIdx = a.col;
        rowIdx = a.row;
      } else colIdx++;

      // Formula. Shared formulas are stored once (the "master") and must be shifted.
      const fEl = child(c, "f");
      let formula: string | undefined;
      if (fEl) {
        const text = fEl.text.trim();
        if (fEl.attrs.t === "shared" && fEl.attrs.si !== undefined) {
          if (text) masters.set(fEl.attrs.si, { f: text, row: rowIdx, col: colIdx });
          else {
            const m = masters.get(fEl.attrs.si);
            if (m) formula = shiftFormula(m.f, rowIdx - m.row, colIdx - m.col);
          }
        }
        formula ??= text || undefined;
      }

      // Value.
      const v = child(c, "v")?.text;
      const t = c.attrs.t ?? "n";
      let cell: Cell | undefined;
      if (t === "s") {
        const s = shared[Number(v)];
        if (s !== undefined) cell = { v: s };
      } else if (t === "inlineStr") {
        const is = child(c, "is");
        cell = { v: is ? textOf(is) : "" };
      } else if (t === "str") {
        cell = { v: v ?? "" };
      } else if (t === "b") {
        cell = { v: v === "1" || v === "true" };
      } else if (t === "e") {
        cell = { v: null, e: v ?? "#VALUE!" };
      } else if (t === "d") {
        // ISO 8601 date stored as text: convert to a serial number like Excel's own dates.
        const ms = Date.parse(v ?? "");
        cell = Number.isFinite(ms) ? { v: (ms - Date.UTC(1899, 11, 30)) / 86_400_000 } : { v: v ?? "" };
      } else if (v !== undefined && v !== "") {
        cell = { v: Number(v) };
      }
      if (formula !== undefined) cell = { ...(cell ?? { v: null }), f: formula };
      const nf = formats.get(Number(c.attrs.s ?? 0));
      if (cell && nf) cell.nf = nf;
      if (!cell) continue;
      (rows[rowIdx] ??= [])[colIdx] = cell;
      nCols = Math.max(nCols, colIdx + 1);
    }
  }
  for (let r = 0; r < rows.length; r++) rows[r] ??= [];
  const validations: Validation[] = [];
  for (const dv of children(find(part, "dataValidations"), "dataValidation")) {
    const type = dv.attrs.type;
    const sqref = dv.attrs.sqref;
    if (!type || !sqref) continue;
    const f1 = child(dv, "formula1")?.text.trim();
    const f2 = child(dv, "formula2")?.text.trim();
    validations.push({
      sqref,
      type,
      ...(dv.attrs.operator ? { operator: dv.attrs.operator } : {}),
      ...(f1 ? { formula1: f1 } : {}),
      ...(f2 ? { formula2: f2 } : {}),
    });
  }
  return { name, rows, nRows: rows.length, nCols, ...(validations.length ? { validations } : {}) };
}
