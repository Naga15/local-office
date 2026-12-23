"""Check Local Sheets against real Microsoft Excel (Windows, Excel installed). Not part of CI.

1. Local Sheets writes a workbook full of formulas; Excel opens it, works every formula out itself,
   and the answers are compared with Local Sheets' own.
2. Excel writes its own workbook; Local Sheets reads it, works it out, and the answers are compared with Excel's.

    python build.py sheets && python tests/excel_check.py <work folder>
"""
import base64, json, math, pathlib, subprocess, sys, textwrap
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parent.parent
WORK = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else ROOT / "dist" / "excel-check").resolve()
WORK.mkdir(parents=True, exist_ok=True)

DATA = [["Region", "Rep", "Sales", "Date"], ["East", "Ann", "1200", "2026-01-15"], ["West", "Bo", "950.5", "2026-02-03"],
        ["East", "Cy", "1430", "2026-02-28"], ["North", "Di", "0", "2026-03-10"], ["West", "Ann", "2210", "2026-03-31"], ["East", "Bo", "780", "2026-04-01"]]
FORMULAS = """=SUM(Data!C2:C7)
=AVERAGE(Data!C2:C7)
=SUMIFS(Data!C2:C7,Data!A2:A7,"East")
=SUMIF(Data!A2:A7,"West",Data!C2:C7)
=COUNTIF(Data!A2:A7,"West")
=COUNTIFS(Data!A2:A7,"East",Data!C2:C7,">1000")
=AVERAGEIF(Data!A2:A7,"East",Data!C2:C7)
=MAX(Data!C:C)
=MIN(Data!C2:C7)
=MEDIAN(Data!C2:C7)
=ROUND(STDEV.S(Data!C2:C7),4)
=ROUND(VAR.P(Data!C2:C7),4)
=VLOOKUP("Cy",Data!B2:C7,2,FALSE)
=HLOOKUP("Sales",Data!A1:D3,3,FALSE)
=INDEX(Data!C2:C7,MATCH("Di",Data!B2:B7,0))
=XLOOKUP("Bo",Data!B2:B7,Data!C2:C7)
=XLOOKUP("Zed",Data!B2:B7,Data!C2:C7,"missing")
=IFERROR(1/0,"none")
=1/0
=NA()
=IF(SUM(Data!C2:C7)>5000,"big","small")
=TEXT(Data!D2,"dd mmm yyyy")
=TEXT(1234.5,"$#,##0.00")
=TEXT(0.256,"0.0%")
=DATE(2026,2,30)
=EOMONTH(DATE(2026,1,15),1)
=EDATE(DATE(2026,1,31),1)
=YEAR(Data!D2)&"-"&MONTH(Data!D2)&"-"&DAY(Data!D2)
=WEEKDAY(Data!D2)
=DAYS(DATE(2026,12,25),DATE(2026,1,1))
=PMT(0.05/12,360,250000)
=FV(0.04,10,-1000)
=PV(0.05,10,-100)
=NPV(0.1,100,200,300)
=CONCAT("a","b",1)
=TEXTJOIN(", ",TRUE,Data!B2:B4)
=LEFT("Spreadsheet",6)&MID("Spreadsheet",7,3)&RIGHT("abc",1)
=UPPER("mixed Case")&LOWER("ABC")&PROPER("hello wORLD")
=LEN(TRIM("  two   words "))
=SUBSTITUTE("a-b-c","-","+")
=FIND("s","Sheets")
=SEARCH("E","sheets")
=REPT("ab",3)
=VALUE("12.5")+1
=ROUNDUP(2.341,1)
=ROUNDDOWN(-2.349,2)
=MOD(-7,3)
=INT(-2.5)
=ABS(-4)*POWER(2,10)
=SQRT(2)
=AND(TRUE,1>0)
=OR(FALSE,ISBLANK(Data!F1))
=ISNUMBER(Data!C2)
=COUNTA(Data!A:A)
=COUNTBLANK(Data!A1:F2)
=SUMPRODUCT(Data!C2:C4,Data!C5:C7)
=RANK(Data!C3,Data!C2:C7)
=LARGE(Data!C2:C7,2)
=SMALL(Data!C2:C7,2)
=MAXIFS(Data!C2:C7,Data!A2:A7,"East")
=SWITCH(2,1,"one",2,"two")
=IFS(FALSE,1,TRUE,2)
=CHOOSE(2,"a","b","c")
="x"&TRUE
=2^10-3*4/2
=-2^2
=10%+1
=Data!C2*2
=TODAY()-TODAY()
=CEILING(4.2,0.5)
=FLOOR(4.7,0.5)
=EXACT("a","A")
=N(TRUE)
=SIGN(-3)
=LOG10(1000)+LN(1)
=PI()"""

PS_OPEN = textwrap.dedent(r"""
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open('{path}', 0, $true)
  $xl.CalculateFull()
  $calc = $wb.Worksheets.Item('Calc'); $data = $wb.Worksheets.Item('Data')
  $vals = @()
  for ($r = 1; $r -le {rows}; $r++) {
    $c = $calc.Cells.Item($r, 2); $v = $c.Value2
    if ($v -is [int]) { $vals += ,@('err', $c.Text) } elseif ($v -is [bool]) { $vals += ,@('bool', $v) } elseif ($v -is [double]) { $vals += ,@('num', $v) } elseif ($v -eq $null) { $vals += ,@('null', '') } else { $vals += ,@('str', [string]$v) }
  }
  $out = [ordered]@{
    sheets = @($wb.Worksheets | ForEach-Object { $_.Name })
    values = $vals
    dataC2Text = $data.Range('C2').Text; dataD2Text = $data.Range('D2').Text; dataC2Format = $data.Range('C2').NumberFormat
    headerBold = $data.Range('A1').Font.Bold; headerFill = $data.Range('A1').Interior.Color
    merged = $data.Range('F9').MergeCells; mergeArea = $data.Range('F9').MergeArea.Address($false, $false)
    charts = $data.ChartObjects().Count; chartType = $(if ($data.ChartObjects().Count) { $data.ChartObjects(1).Chart.ChartType } else { $null })
    colA = $data.Columns.Item(1).ColumnWidth
  }
  $wb.Close($false)
  $out | ConvertTo-Json -Compress -Depth 5
} finally { $xl.Quit() }
""")

PS_MAKE = textwrap.dedent(r"""
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Add()
  while ($wb.Worksheets.Count -lt 2) { $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) | Out-Null }
  $s = $wb.Worksheets.Item(1); $s.Name = 'Sales'
  $s.Range('A1').Value2 = 'Name'; $s.Range('B1').Value2 = 'Amount'; $s.Range('C1').Value2 = 'With tax'; $s.Range('D1').Value2 = 46000
  $s.Range('A1:C1').Font.Bold = $true; $s.Range('A1:C1').Interior.Color = 65535
  $s.Range('A2').Value2 = 'Ann'; $s.Range('A3').Value2 = 'Bob'; $s.Range('A4').Value2 = 'Cyd'; $s.Range('A5').Value2 = 'Dee'
  $s.Range('B2').Value2 = [double]120.5; $s.Range('B3').Value2 = [double]99; $s.Range('B4').Value2 = [double]310; $s.Range('B5').Value2 = [double]42
  $s.Range('C2:C5').Formula = '=B2*1.1'
  $s.Range('B6').Formula = '=SUM(B2:B5)'
  $s.Range('B2:C6').NumberFormat = '$#,##0.00'
  $s.Range('D1').NumberFormat = 'yyyy-mm-dd'
  $s.Range('E1:F1').Merge(); $s.Range('E1').Value2 = 'Merged title'
  $s.Columns.Item(1).ColumnWidth = 20
  $s.Range('A8').Value2 = "two`nlines"; $s.Range('A8').WrapText = $true
  $o = $wb.Worksheets.Item(2); $o.Name = 'Other sheet'
  $o.Range('A1').Formula = '=Sales!B6*2'
  $o.Range('A2').Formula = '=VLOOKUP("Bob",Sales!A2:B5,2,FALSE)'
  $o.Range('A3').Formula = '=IFERROR(1/0,"x")'
  $o.Range('A4').Formula = '=NETWORKDAYS(DATE(2026,1,1),DATE(2026,1,31))'
  $o.Range('A5').Formula = '=TEXT(Sales!D1,"mmm d, yyyy")'
  $o.Range('A6').Formula = "=COUNTIF(Sales!B2:B5,"">100"")"
  $ch = $s.ChartObjects().Add(300, 120, 360, 220).Chart
  $ch.SetSourceData($s.Range('A1:B5')); $ch.ChartType = 51; $ch.HasTitle = $true; $ch.ChartTitle.Text = 'Amounts'
  $xl.CalculateFull()
  $vals = [ordered]@{ C2 = $s.Range('C2').Value2; B6 = $s.Range('B6').Value2; O1 = $o.Range('A1').Value2; O2 = $o.Range('A2').Value2; O3 = $o.Range('A3').Value2; O4 = $o.Range('A4').Value2; O5 = $o.Range('A5').Value2; O6 = $o.Range('A6').Value2 }
  $wb.SaveAs('{path}', 51)
  $wb.Close($false)
  $vals | ConvertTo-Json -Compress
} finally { $xl.Quit() }
""")

def ps(script):
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script], capture_output=True, text=True, timeout=240)
    if r.returncode:
        raise RuntimeError(r.stderr or r.stdout)
    return r.stdout.strip()

def same(ours, theirs):
    kind, v = theirs
    if kind == "num":
        return isinstance(ours, (int, float)) and not isinstance(ours, bool) and math.isclose(ours, v, rel_tol=1e-9, abs_tol=1e-9)
    if kind == "err":
        return isinstance(ours, dict) and ours.get("err") == v
    if kind == "bool":
        return ours is v
    if kind == "null":
        return ours in (None, "")
    return ours == v

def main():
    ours_path, xl_path = WORK / "from-local-sheets.xlsx", WORK / "from-excel.xlsx"
    formulas = FORMULAS.strip().splitlines()
    with sync_playwright() as pw:
        b = pw.chromium.launch()
        page = b.new_page()
        page.goto((ROOT / "dist" / "Local-Sheets.html").as_uri())
        page.wait_for_timeout(800)
        res = page.evaluate("""async ([data, formulas]) => {
            const bk = newBook(); bk.sheets[0].name = 'Data'; bk.sheets.push(newSheet('Calc'));
            book = bk; calc = new Calc(book); book.active = 0;
            data.forEach((row, r) => row.forEach((t, c) => setEntry(0, r, c, t)));
            for (let c = 0; c < 4; c++) { const k = cellKey(0, c), old = book.sheets[0].cells.get(k); book.sheets[0].cells.set(k, { ...old, s: styleIndex(book, { b: true, fill: 'D9EBE0' }) }); }
            for (let r = 1; r < 7; r++) { const k = cellKey(r, 2), old = book.sheets[0].cells.get(k); book.sheets[0].cells.set(k, { ...old, s: styleIndex(book, { fmt: '$#,##0.00' }) }); }
            setEntry(0, 8, 5, 'Merged here'); book.sheets[0].merges.push({ r1: 8, c1: 5, r2: 9, c2: 7 });
            book.sheets[0].freeze = { r: 1, c: 0 }; book.sheets[0].colW.set(0, 120);
            book.sheets[0].charts.push({ id: 'c1', type: 'column', title: 'Sales', src: { r1: 0, c1: 1, r2: 6, c2: 2 }, x: 400, y: 40, w: 420, h: 240 });
            const missing = [];
            formulas.forEach((f, i) => {
              let toks = []; try { toks = tokenize(f.slice(1)); } catch {}
              const unknown = toks.filter(t => t.type === 'func' && !FUNCS[t.name]).map(t => t.name);
              if (unknown.length) missing.push(f);
              setEntry(1, i, 0, "'" + f); setEntry(1, i, 1, f);
            });
            book.sheets[1].colW.set(0, 260); book.sheets[1].colW.set(1, 220);
            calc.recalc();
            const values = formulas.map((f, i) => { const v = calc.value(1, i, 1); return isErr(v) ? { err: v.code } : v; });
            const blob = await exportXlsx(book, calc);
            return { b64: bytesToB64(new Uint8Array(await blob.arrayBuffer())), values, missing };
        }""", [DATA, formulas])
        ours_path.write_bytes(base64.b64decode(res["b64"]))
        if res["missing"]:
            print("Functions Local Sheets does not have (skipped in the comparison):", res["missing"])
        xl = json.loads(ps(PS_OPEN.replace("{path}", str(ours_path)).replace("{rows}", str(len(formulas)))))
        bad = []
        for i, f in enumerate(formulas):
            if f in res["missing"]:
                continue
            if not same(res["values"][i], xl["values"][i]):
                bad.append((f, res["values"][i], xl["values"][i]))
        print(f"1. Excel opened the Local Sheets file. Formulas compared: {len(formulas) - len(res['missing'])}, different: {len(bad)}")
        for f, o, t in bad:
            print(f"   {f}\n      Local Sheets: {o!r}\n      Excel:        {t!r}")
        print("   Excel sees:", json.dumps({k: v for k, v in xl.items() if k != "values"}))

        xl_path.unlink(missing_ok=True)
        theirs = json.loads(ps(PS_MAKE.replace("{path}", str(xl_path))))
        data = base64.b64encode(xl_path.read_bytes()).decode()
        seen = page.evaluate("""async (b64) => {
            const bin = atob(b64), bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
            const r = await importXlsx(new Blob([bytes])), bk = r.book, cc = new Calc(bk); cc.recalc();
            const v = (si, ref) => { const p = parseA1(ref), x = cc.value(si, p.r, p.c); return isErr(x) ? x.code : x; };
            const cell = (si, ref) => { const p = parseA1(ref); return bk.sheets[si].cells.get(cellKey(p.r, p.c)) || {}; };
            const st = (si, ref) => bk.styles[cell(si, ref).s || 0] || {};
            const s0 = bk.sheets[0];
            return { sheets: bk.sheets.map(s => s.name), notes: r.notes, ownFile: r.ownFile,
              values: { C2: v(0, 'C2'), B6: v(0, 'B6'), O1: v(1, 'A1'), O2: v(1, 'A2'), O3: v(1, 'A3'), O4: v(1, 'A4'), O5: v(1, 'A5'), O6: v(1, 'A6') },
              formulas: { C3: cell(0, 'C3').f, O1: cell(1, 'A1').f },
              headerBold: !!st(0, 'A1').b, headerFill: st(0, 'A1').fill, amountFormat: st(0, 'B2').fmt, dateText: formatValue(v(0, 'D1'), st(0, 'D1').fmt).text,
              wrap: !!st(0, 'A8').wrap, a8: v(0, 'A8'), merges: s0.merges, colA: s0.colW.get(0), charts: s0.charts.map(c => ({ type: c.type, title: c.title, src: rangeName(c.src.r1, c.src.c1, c.src.r2, c.src.c2) })) };
        }""", data)
        print("2. Local Sheets read the Excel file:")
        print(json.dumps(seen, indent=1))
        diffs = [k for k in theirs if not (isinstance(theirs[k], (int, float)) and isinstance(seen["values"][k], (int, float)) and math.isclose(theirs[k], seen["values"][k], rel_tol=1e-9)) and theirs[k] != seen["values"][k]]
        print("   Excel's own answers:", json.dumps(theirs))
        print("   Different:", diffs or "none")
        b.close()

if __name__ == "__main__":
    main()
