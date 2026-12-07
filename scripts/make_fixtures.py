"""Generate the test workbooks, then let LibreOffice compute and save every result.

The saved values are the reference: the test suite recomputes each formula with
xlserve and compares. Run with `npm run fixtures` (needs openpyxl and LibreOffice).
"""
import shutil
import subprocess
import sys
import tempfile
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).resolve().parent.parent / "test" / "fixtures"


def functions_workbook() -> Workbook:
    """A wide sample of functions and operators, one formula per row."""
    wb = Workbook()
    data = wb.active
    data.title = "Data"
    rows = [
        ("Code", "Product", "Category", "Price", "Stock", "Added"),
        ("A-100", "Bolt M6", "Hardware", 0.35, 1200, date(2024, 1, 15)),
        ("A-101", "Nut M6", "Hardware", 0.12, 3400, date(2024, 2, 1)),
        ("B-200", "Drill 18V", "Tools", 89.9, 14, date(2023, 11, 20)),
        ("B-201", "Saw blade", "Tools", 12.5, 0, date(2024, 3, 9)),
        ("C-300", "Glue 50ml", "Supplies", 4.75, 260, date(2022, 6, 30)),
        ("C-301", "Tape 25m", "Supplies", 2.2, 410, date(2024, 1, 2)),
        ("C-302", "Sandpaper", "Supplies", 0.9, None, date(2023, 8, 18)),
    ]
    for r in rows:
        data.append(r)
    for row in data.iter_rows(min_row=2, min_col=6, max_col=6):
        for c in row:
            c.number_format = "yyyy-mm-dd"

    calc = wb.create_sheet("Calc")
    formulas = [
        # Operators and coercion
        "=1+2*3-4/8", "=-2^2", "=2^3^2", "=10%*50", '="Total: "&ROUND(1/3,4)', '="5"+1', "=TRUE+1",
        "=1=1", '="abc"="ABC"', '="b">"a"', "=2>\"1\"", "=0.1+0.2=0.3", "=1/0", '=IFERROR(1/0,"div")',
        "=Data!D2*Data!E2", "=Data!E8*2", "=Data!E8&\"x\"",
        # Math
        "=SUM(Data!D2:D8)", "=SUM(Data!E:E)", "=PRODUCT(2,3,4)", "=SUMPRODUCT(Data!D2:D8,Data!E2:E8)",
        "=SUMSQ(1,2,3)", '=SUMIF(Data!C2:C8,"Tools",Data!D2:D8)', '=SUMIF(Data!D2:D8,">1")',
        '=SUMIFS(Data!E2:E8,Data!C2:C8,"Supplies",Data!D2:D8,"<3")', '=SUMIF(Data!B2:B8,"*M6",Data!E2:E8)',
        "=ROUND(2.5,0)", "=ROUND(-2.5,0)", "=ROUND(1234.5678,-2)", "=ROUNDUP(3.141,2)", "=ROUNDDOWN(-3.149,2)",
        "=TRUNC(-4.7)", "=INT(-4.7)", "=MOD(-7,3)", "=MOD(7,-3)", "=QUOTIENT(-7,2)", "=MROUND(17,5)",
        "=CEILING(4.2,0.5)", "=FLOOR(4.7,0.5)", "=_xlfn.CEILING.MATH(-4.2)", "=_xlfn.FLOOR.MATH(-4.2)",
        "=ABS(-3)", "=SIGN(-0.5)", "=SQRT(2)", "=POWER(2,10)", "=EXP(1)", "=LN(10)", "=LOG(1000)", "=LOG(8,2)",
        "=LOG10(0.01)", "=PI()", "=SIN(PI()/6)", "=COS(0)", "=DEGREES(PI())", "=RADIANS(180)",
        "=EVEN(3.2)", "=ODD(-2)", "=FACT(10)", "=GCD(48,36)", "=LCM(4,6)",
        # Statistics
        "=COUNT(Data!D2:F8)", "=COUNTA(Data!A1:F8)", "=COUNTBLANK(Data!E2:E8)", '=COUNTIF(Data!C2:C8,"Supplies")',
        '=COUNTIF(Data!E2:E8,">=260")', '=COUNTIFS(Data!C2:C8,"Hardware",Data!E2:E8,">2000")',
        "=AVERAGE(Data!D2:D8)", '=AVERAGEIF(Data!C2:C8,"Tools",Data!D2:D8)', '=AVERAGEIFS(Data!D2:D8,Data!E2:E8,">0")',
        "=MAX(Data!D2:D8)", "=MIN(Data!E2:E8)", '=_xlfn.MAXIFS(Data!D2:D8,Data!C2:C8,"Supplies")',
        '=_xlfn.MINIFS(Data!E2:E8,Data!C2:C8,"Hardware")', "=MEDIAN(Data!D2:D8)", "=LARGE(Data!E2:E8,2)",
        "=SMALL(Data!D2:D8,3)", "=RANK(Data!D4,Data!D2:D8)", "=_xlfn.RANK.EQ(Data!D2,Data!D2:D8,1)",
        "=_xlfn.STDEV.S(Data!D2:D8)", "=_xlfn.STDEV.P(Data!D2:D8)", "=_xlfn.VAR.S(Data!E2:E7)", "=VARP(1,2,3,4)",
        # Logical
        '=IF(Data!E5=0,"out of stock","ok")', "=IF(FALSE,1)", '=_xlfn.IFS(Data!D4>50,"high",Data!D4>5,"mid",TRUE,"low")',
        '=_xlfn.SWITCH(Data!C3,"Tools",1,"Hardware",2,0)', "=AND(Data!D2>0,Data!E2>0)", "=OR(Data!E2:E8=0)",
        "=_xlfn.XOR(TRUE,TRUE,TRUE)", "=NOT(Data!E5)", '=_xlfn.IFNA(MATCH("Z",Data!A2:A8,0),-1)',
        "=ISBLANK(Data!E8)", "=ISNUMBER(Data!D2)", "=ISTEXT(Data!B2)", "=ISERROR(1/0)", "=ISNA(NA())",
        "=ISEVEN(4)", "=ISODD(4)", '=N("x")', "=CHOOSE(2,\"a\",\"b\",\"c\")", "=ROWS(Data!A1:F8)", "=COLUMNS(Data!A1:F8)",
        "=ROW()", "=COLUMN(Data!C5)",
        # Lookup
        '=VLOOKUP("B-200",Data!A2:F8,4,FALSE)', '=VLOOKUP("C-3*",Data!A2:F8,2,FALSE)', '=VLOOKUP("Z",Data!A2:F8,2,FALSE)',
        "=VLOOKUP(5,{0,\"low\";10,\"mid\";100,\"high\"},2,TRUE)", '=HLOOKUP("Price",Data!A1:F8,3,FALSE)',
        '=INDEX(Data!B2:B8,MATCH("C-301",Data!A2:A8,0))', "=INDEX(Data!A1:F8,4,2)", "=MATCH(4.75,Data!D2:D8,0)",
        "=MATCH(50,{0,10,100},1)", '=LOOKUP(15,{0,10,20},{"a","b","c"})', "=SUM(INDEX(Data!D2:E8,0,2))",
        # Text
        '=LEFT(Data!B4,5)', '=RIGHT("Antananarivo",4)', '=MID("Antananarivo",3,4)', "=LEN(Data!B6)",
        '=UPPER("élan")', '=LOWER("ABC")', '=PROPER("hello wORLD")', '=TRIM("  a   b  ")', '=EXACT("a","A")',
        '=REPT("ab",3)', '=SUBSTITUTE("a-b-c","-","+")', '=SUBSTITUTE("a-b-c","-","+",2)', '=REPLACE("abcdef",2,3,"X")',
        '=FIND("b","abcabc",3)', '=SEARCH("B?","xxabc")', '=VALUE("12.5")', '=_xlfn.CONCAT("a",1,"b")',
        '=CONCATENATE(Data!A2,"/",Data!B2)', '=_xlfn.TEXTJOIN(", ",TRUE,Data!C2:C4)', '=TEXT(1234.567,"#,##0.00")',
        '=TEXT(0.256,"0.0%")', '=TEXT(Data!F2,"dd/mm/yyyy")', '=TEXT(-5,"0;(0)")', '=TEXT(3.14159,"0.000")',
        '=FIXED(1234.567,1)', "=CHAR(65)", '=CODE("a")',
        # Dates
        "=DATE(2026,1,1)", "=DATE(2026,14,1)", "=DATE(2026,3,0)", "=YEAR(Data!F4)", "=MONTH(Data!F4)", "=DAY(Data!F4)",
        "=EDATE(DATE(2026,1,31),1)", "=EOMONTH(DATE(2024,1,15),1)", "=EOMONTH(DATE(2024,3,15),-1)",
        "=WEEKDAY(DATE(2026,12,7))", "=WEEKDAY(DATE(2026,12,7),2)", "=WEEKDAY(DATE(2026,12,7),3)",
        '=DATEDIF(DATE(2020,5,15),DATE(2026,12,7),"Y")', '=DATEDIF(DATE(2020,5,15),DATE(2026,12,7),"M")',
        '=DATEDIF(DATE(2020,5,15),DATE(2026,12,7),"MD")', '=DATEDIF(DATE(2020,5,15),DATE(2026,12,7),"YD")',
        "=NETWORKDAYS(DATE(2026,12,1),DATE(2026,12,31))", "=WORKDAY(DATE(2026,12,4),5)", "=_xlfn.DAYS(DATE(2026,12,25),DATE(2026,12,7))",
        "=TIME(13,30,0)", "=HOUR(0.75)", "=MINUTE(TIME(10,45,30))", "=SECOND(TIME(10,45,30))",
        "=YEARFRAC(DATE(2024,1,1),DATE(2026,7,1))", "=YEARFRAC(DATE(2024,1,1),DATE(2026,7,1),1)",
        # Financial
        "=PMT(0.05/12,240,-200000)", "=PMT(0.06/12,60,10000,0,1)", "=FV(0.04/12,60,-200)", "=PV(0.08/12,60,-500)",
        "=NPER(0.01,-100,1000)", "=RATE(48,-200,8000)", "=IPMT(0.05/12,1,240,-200000)", "=PPMT(0.05/12,1,240,-200000)",
        "=NPV(0.1,-1000,300,400,500)", "=IRR({-1000,300,400,500})", "=PMT(0,12,1200)",
        # Arrays
        "=SUM(Data!D2:D8*Data!E2:E8)", "=SUM((Data!C2:C8=\"Supplies\")*Data!E2:E8)", "=MAX(IF(Data!E2:E8>0,Data!D2:D8))",
        "=SUMPRODUCT((Data!D2:D8>1)*(Data!E2:E8>10))",
    ]
    array_formulas = {"=OR(Data!E2:E8=0)", "=SUM(Data!D2:D8*Data!E2:E8)", "=SUM((Data!C2:C8=\"Supplies\")*Data!E2:E8)", "=MAX(IF(Data!E2:E8>0,Data!D2:D8))"}
    from openpyxl.worksheet.formula import ArrayFormula

    for i, f in enumerate(formulas, start=1):
        calc.cell(row=i, column=1, value=f[1:41])
        ref = f"B{i}"
        calc[ref] = ArrayFormula(ref, f) if f in array_formulas else f
    return wb


def loan_workbook() -> Workbook:
    """A loan simulator: inputs on the left, results below, an amortization schedule."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Simulateur"
    ws["A1"] = "Simulateur de prêt immobilier"
    inputs = [
        ("Montant emprunté", 150000, "#,##0 €", "€"),
        ("Taux annuel", 0.042, "0.00%", None),
        ("Durée", 240, "0", "mois"),
        ("Taux assurance", 0.0036, "0.00%", None),
        ("Date de début", date(2027, 1, 1), "dd/mm/yyyy", None),
        ("Frais de dossier", 1200, "#,##0 €", "€"),
    ]
    for i, (label, value, fmt, unit) in enumerate(inputs, start=3):
        ws.cell(row=i, column=1, value=label)
        c = ws.cell(row=i, column=2, value=value)
        c.number_format = fmt
        if unit:
            ws.cell(row=i, column=3, value=unit)
    dv = DataValidation(type="whole", operator="between", formula1="12", formula2="360")
    ws.add_data_validation(dv)
    dv.add("B5")
    for name, ref in [("Montant", "$B$3"), ("Taux", "$B$4"), ("Duree", "$B$5")]:
        wb.defined_names[name] = DefinedName(name, attr_text=f"Simulateur!{ref}")

    results = [
        ("Mensualité hors assurance", "=ROUND(PMT(Taux/12,Duree,-Montant),2)", "#,##0.00 €"),
        ("Assurance mensuelle", "=ROUND(Montant*B6/12,2)", "#,##0.00 €"),
        ("Mensualité totale", "=B11+B12", "#,##0.00 €"),
        ("Coût des intérêts", "=ROUND(B11*Duree-Montant,2)", "#,##0.00 €"),
        ("Coût total du crédit", "=B14+B12*Duree+B8", "#,##0.00 €"),
        ("Date de dernière échéance", "=EDATE(B7,Duree-1)", "dd/mm/yyyy"),
        ("TAEG", "=ROUND(RATE(Duree,-B13,Montant-B8)*12,5)", "0.00%"),
        ("Revenu minimum (35 %)", '=CEILING(B13/0.35,10)', "#,##0 €"),
        ("Résumé", '="Remboursement de "&TEXT(B13,"#,##0.00")&" € par mois pendant "&Duree&" mois"', "General"),
    ]
    ws["A10"] = "Résultats"
    for i, (label, f, fmt) in enumerate(results, start=11):
        ws.cell(row=i, column=1, value=label)
        c = ws.cell(row=i, column=2, value=f)
        c.number_format = fmt

    sch = wb.create_sheet("Echeancier")
    sch.append(["N°", "Date", "Capital restant début", "Intérêts", "Capital remboursé", "Capital restant fin"])
    for n in range(1, 361):
        r = n + 1
        prev = f"F{r - 1}" if n > 1 else "Montant"
        sch[f"A{r}"] = f"=IF(ROW()-1<=Duree,ROW()-1,\"\")"
        sch[f"B{r}"] = f"=IF(A{r}<=Duree,EDATE(Simulateur!$B$7,A{r}-1),\"\")"
        sch[f"C{r}"] = f"=IF(A{r}<=Duree,{prev},\"\")"
        sch[f"D{r}"] = f"=IF(A{r}<=Duree,ROUND(C{r}*Taux/12,2),\"\")"
        sch[f"E{r}"] = f"=IF(A{r}<=Duree,IF(A{r}=Duree,C{r},Simulateur!$B$11-D{r}),\"\")"
        sch[f"F{r}"] = f"=IF(A{r}<=Duree,C{r}-E{r},\"\")"
        sch[f"B{r}"].number_format = "dd/mm/yyyy"
        for col in "CDEF":
            sch[f"{col}{r}"].number_format = "#,##0.00"
    ws["A21"] = "Total des intérêts (échéancier)"
    ws["B21"] = "=SUM(Echeancier!D2:D361)"
    ws["B21"].number_format = "#,##0.00 €"
    return wb


def quote_workbook() -> Workbook:
    """A price quote: a catalogue, a choice of product, tiered discounts, VAT."""
    wb = Workbook()
    cat = wb.active
    cat.title = "Catalogue"
    cat.append(["Référence", "Désignation", "Prix HT", "Délai (jours)", "Famille"])
    items = [
        ("PV-400", "Panneau 400 W", 189.0, 5, "Production"),
        ("ON-3K", "Onduleur 3 kW", 640.0, 10, "Conversion"),
        ("BAT-5", "Batterie 5 kWh", 1890.0, 15, "Stockage"),
        ("SUP-T", "Support toiture", 42.5, 3, "Pose"),
        ("CAB-6", "Câble 6 mm² (m)", 2.35, 2, "Pose"),
    ]
    for it in items:
        cat.append(it)

    q = wb.create_sheet("Devis")
    q["A1"] = "Devis"
    fields = [
        ("Référence", "ON-3K"),
        ("Quantité", 12),
        ("Type de client", "Professionnel"),
        ("Livraison express", False),
        ("Code postal", "101"),
    ]
    for i, (label, v) in enumerate(fields, start=3):
        q.cell(row=i, column=1, value=label)
        q.cell(row=i, column=2, value=v)
    dv = DataValidation(type="list", formula1="Catalogue!$A$2:$A$6")
    q.add_data_validation(dv)
    dv.add("B3")
    dv2 = DataValidation(type="list", formula1='"Particulier,Professionnel,Revendeur"')
    q.add_data_validation(dv2)
    dv2.add("B5")
    dv3 = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="1")
    q.add_data_validation(dv3)
    dv3.add("B4")

    out = [
        ("Désignation", '=VLOOKUP(B3,Catalogue!$A$2:$E$6,2,FALSE)', "General"),
        ("Prix unitaire HT", '=INDEX(Catalogue!$C$2:$C$6,MATCH(B3,Catalogue!$A$2:$A$6,0))', "#,##0.00 €"),
        ("Remise", '=_xlfn.IFS(B5="Revendeur",0.25,AND(B5="Professionnel",B4>=10),0.15,B4>=10,0.05,TRUE,0)', "0%"),
        ("Total HT", "=ROUND(B4*B11*(1-B12),2)", "#,##0.00 €"),
        ("Frais de port", '=IF(B13>=1500,0,IF(B6,45,15))', "#,##0.00 €"),
        ("TVA (20 %)", "=ROUND((B13+B14)*0.2,2)", "#,##0.00 €"),
        ("Total TTC", "=B13+B14+B15", "#,##0.00 €"),
        ("Délai estimé", '=VLOOKUP(B3,Catalogue!$A$2:$E$6,4,FALSE)+IF(B6,0,_xlfn.SWITCH(LEFT(B7,1),"1",2,"2",4,6))', '0" jours"'),
        ("Libellé", '=_xlfn.TEXTJOIN(" ",TRUE,B4,"x",B10,"—",TEXT(B16,"#,##0.00"),"€ TTC")', "General"),
    ]
    for i, (label, f, fmt) in enumerate(out, start=10):
        q.cell(row=i, column=1, value=label)
        c = q.cell(row=i, column=2, value=f)
        c.number_format = fmt
    return wb


def recalculate(src: Path, dest: Path) -> None:
    """Open a workbook in LibreOffice and save it, so every formula gets a cached value."""
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(
            ["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", tmp, str(src)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=180,
        )
        shutil.move(str(Path(tmp) / src.name), dest)


def main() -> None:
    """Build every fixture."""
    OUT.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        for name, build in [("functions", functions_workbook), ("loan", loan_workbook), ("quote", quote_workbook)]:
            raw = Path(tmp) / f"{name}.xlsx"
            build().save(raw)
            recalculate(raw, OUT / f"{name}.xlsx")
            print(f"wrote {OUT / (name + '.xlsx')}", file=sys.stderr)


if __name__ == "__main__":
    main()
