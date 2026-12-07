/**
 * Unit tests for the formula engine: parser, operators and built-in functions.
 * Expected values come from Excel 365.
 */
import { describe, expect, it } from "vitest";
import { Evaluator, type EvalContext } from "../src/engine/evaluator.js";
import { builtinFunctions } from "../src/engine/functions/index.js";
import { parseFormula } from "../src/engine/parser.js";
import { ExcelError, Matrix, dateToSerial, type Scalar, type Value } from "../src/engine/values.js";
import { parseAddress } from "../src/xlsx/refs.js";

const evaluator = new Evaluator(builtinFunctions());

/** Sample data on Sheet1: a small price table in A1:C4 and numbers in E1:E5. */
const DATA: Record<string, Scalar> = {
  A1: "Code", B1: "Product", C1: "Price",
  A2: "P1", B2: "Bolt", C2: 2.5,
  A3: "P2", B3: "Nut", C3: 1.25,
  A4: "P3", B4: "Washer", C4: 0.4,
  E1: 3, E2: 1, E3: 4, E4: 1, E5: 5,
  F1: true, F2: "7",
};

/** Build an evaluation context over {@link DATA}. Pass `now` to pin TODAY/NOW. */
function context(now = dateToSerial(2026, 12, 7)): EvalContext {
  return {
    sheet: "Sheet1",
    row: 9,
    col: 7,
    cell: (sheet, row, col) => {
      if (sheet !== "Sheet1") return ExcelError.of("#REF!");
      for (const [a, v] of Object.entries(DATA)) {
        const p = parseAddress(a);
        if (p.row === row && p.col === col) return v;
      }
      return null;
    },
    bounds: (sheet) => (sheet === "Sheet1" ? { rows: 10, cols: 8 } : undefined),
    name: (n) => (n.toUpperCase() === "RATE" ? parseFormula("0.05") : undefined),
    now: () => now,
  };
}

/** Evaluate a formula and unwrap errors to their code and matrices to arrays. */
function calc(formula: string): unknown {
  const v: Value = evaluator.evaluate(parseFormula(formula), context());
  if (v instanceof ExcelError) return v.code;
  if (v instanceof Matrix) return v.rows.map((r) => r.map((x) => (x instanceof ExcelError ? x.code : x)));
  return v;
}

describe("parser and operators", () => {
  it("follows Excel precedence", () => {
    expect(calc("-2^2")).toBe(4);
    expect(calc("2^3^2")).toBe(64);
    expect(calc("1+2*3")).toBe(7);
    expect(calc("50%*2")).toBe(1);
    expect(calc('"a"&1+1')).toBe("a2");
    expect(calc("1+1=2")).toBe(true);
  });

  it("applies coercion and error rules", () => {
    expect(calc('"3"+1')).toBe(4);
    expect(calc('"x"+1')).toBe("#VALUE!");
    expect(calc("1/0")).toBe("#DIV/0!");
    expect(calc("TRUE+TRUE")).toBe(2);
    expect(calc("0.1+0.2=0.3")).toBe(true);
    expect(calc('"abc"="ABC"')).toBe(true);
    expect(calc("UNKNOWNFN(1)")).toBe("#NAME?");
  });

  it("broadcasts arrays", () => {
    expect(calc("{1,2,3}*2")).toEqual([[2, 4, 6]]);
    expect(calc("{1;2}+{10,20}")).toEqual([[11, 21], [12, 22]]);
    expect(calc("SUM(C2:C4*{1;2;3})")).toBeCloseTo(6.2);
  });

  it("resolves defined names", () => {
    expect(calc("rate*100")).toBe(5);
  });
});

describe("math and statistics", () => {
  it("aggregates with reference rules", () => {
    expect(calc("SUM(E1:E5)")).toBe(14);
    expect(calc("SUM(F1:F2)")).toBe(0); // text and logicals in ranges are ignored
    expect(calc('SUM(TRUE,"7")')).toBe(8); // but direct arguments are coerced
    expect(calc("AVERAGE(E1:E5)")).toBe(2.8);
    expect(calc("COUNT(A1:C4)")).toBe(3);
    expect(calc("COUNTA(A1:C4)")).toBe(12);
    expect(calc("MEDIAN(E1:E5)")).toBe(3);
    expect(calc("LARGE(E1:E5,2)")).toBe(4);
    expect(calc("STDEV.S(E1:E5)")).toBeCloseTo(1.7889, 4);
  });

  it("rounds half away from zero", () => {
    expect(calc("ROUND(2.5,0)")).toBe(3);
    expect(calc("ROUND(-2.5,0)")).toBe(-3);
    expect(calc("ROUND(1234.5678,-2)")).toBe(1200);
    expect(calc("MROUND(10,3)")).toBe(9);
    expect(calc("MOD(-3,2)")).toBe(1);
  });

  it("handles criteria", () => {
    expect(calc('SUMIF(E1:E5,">2")')).toBe(12);
    expect(calc('COUNTIF(B2:B4,"*t")')).toBe(2);
    expect(calc('SUMIFS(C2:C4,A2:A4,"P*",C2:C4,"<2")')).toBeCloseTo(1.65);
    expect(calc("SUMPRODUCT(E1:E3,E3:E5)")).toBe(3 * 4 + 1 * 1 + 4 * 5);
  });
});

describe("logical", () => {
  it("evaluates lazily", () => {
    expect(calc("IF(TRUE,1,1/0)")).toBe(1);
    expect(calc("IF(FALSE,1)")).toBe(false);
    expect(calc("IFERROR(1/0,\"none\")")).toBe("none");
    expect(calc('IFS(E1>5,"big",E1>2,"mid",TRUE,"small")')).toBe("mid");
    expect(calc('SWITCH(2,1,"a",2,"b","z")')).toBe("b");
    expect(calc("AND(E1:E5)")).toBe(true);
  });
});

describe("lookup", () => {
  it("finds values", () => {
    expect(calc('VLOOKUP("P2",A2:C4,3,FALSE)')).toBe(1.25);
    expect(calc('VLOOKUP("P9",A2:C4,3,FALSE)')).toBe("#N/A");
    expect(calc('INDEX(B2:B4,MATCH("P3",A2:A4,0))')).toBe("Washer");
    expect(calc('XLOOKUP("Nut",B2:B4,C2:C4)')).toBe(1.25);
    expect(calc('XLOOKUP("Screw",B2:B4,C2:C4,"missing")')).toBe("missing");
    expect(calc("XLOOKUP(2,{1,2,3},{10,20,30})")).toBe(20);
    expect(calc("XLOOKUP(2.5,{1,2,3},{10,20,30},,1)")).toBe(30);
    expect(calc("MATCH(2.6,{1,2,3},1)")).toBe(2);
    expect(calc("TRANSPOSE({1,2})")).toEqual([[1], [2]]);
  });
});

describe("text", () => {
  it("manipulates strings", () => {
    expect(calc('LEFT("Antananarivo",4)')).toBe("Anta");
    expect(calc('PROPER("hello WORLD")')).toBe("Hello World");
    expect(calc('TRIM("  a   b ")')).toBe("a b");
    expect(calc('SUBSTITUTE("a-b-c","-","+",2)')).toBe("a-b+c");
    expect(calc('TEXTJOIN(", ",TRUE,B2:B4)')).toBe("Bolt, Nut, Washer");
    expect(calc('SEARCH("n?t","Bolt Nut")')).toBe(6);
    expect(calc('TEXT(1234.5,"#,##0.00")')).toBe("1,234.50");
    expect(calc('TEXT(0.256,"0.0%")')).toBe("25.6%");
    expect(calc('TEXT(DATE(2026,3,5),"dd/mm/yyyy")')).toBe("05/03/2026");
  });
});

describe("dates", () => {
  it("uses Excel serials", () => {
    expect(calc("DATE(2026,1,1)")).toBe(46023);
    expect(calc("DATE(1900,3,1)")).toBe(61); // the 1900 leap-year bug
    expect(calc("DATE(2026,14,1)")).toBe(calc("DATE(2027,2,1)"));
    expect(calc("EDATE(DATE(2026,1,31),1)")).toBe(calc("DATE(2026,2,28)"));
    expect(calc("EOMONTH(DATE(2024,1,15),1)")).toBe(calc("DATE(2024,2,29)"));
    expect(calc("WEEKDAY(DATE(2026,12,7))")).toBe(2); // a Monday
    expect(calc("WEEKDAY(DATE(2026,12,7),2)")).toBe(1);
    expect(calc('DATEDIF(DATE(2020,5,15),DATE(2026,12,7),"Y")')).toBe(6);
    expect(calc('DATEDIF(DATE(2020,5,15),DATE(2026,12,7),"YM")')).toBe(6);
    expect(calc("NETWORKDAYS(DATE(2026,12,1),DATE(2026,12,31))")).toBe(23);
    expect(calc("WORKDAY(DATE(2026,12,4),1)")).toBe(calc("DATE(2026,12,7)"));
    expect(calc("TODAY()")).toBe(dateToSerial(2026, 12, 7));
    expect(calc("HOUR(0.75)")).toBe(18);
  });
});

describe("financial", () => {
  it("matches Excel cash-flow conventions", () => {
    expect(calc("PMT(0.05/12,240,-10000000)") as number).toBeCloseTo(65995.57, 2);
    expect(calc("FV(0.04/12,60,-200)") as number).toBeCloseTo(13259.8, 1);
    expect(calc("PV(0.08/12,60,-500)") as number).toBeCloseTo(24659.22, 2);
    expect(calc("NPER(0.01,-100,1000)") as number).toBeCloseTo(10.5886, 4);
    expect(calc("RATE(48,-200,8000)") as number).toBeCloseTo(0.007701, 6);
    expect(calc("NPV(0.1,-1000,300,400,500)") as number).toBeCloseTo(-19.1244, 4);
    expect(calc("IRR({-1000,300,400,500})") as number).toBeCloseTo(0.0889633, 6);
    const ip = calc("IPMT(0.01,1,12,10000)") as number;
    const pp = calc("PPMT(0.01,1,12,10000)") as number;
    expect(ip).toBeCloseTo(-100, 6);
    expect(ip + pp).toBeCloseTo(calc("PMT(0.01,12,10000)") as number, 9);
  });
});
