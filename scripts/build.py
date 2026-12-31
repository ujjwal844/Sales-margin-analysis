"""Usage: python scripts/build.py <sales.csv> <out.xlsx>   (run from the project folder)"""
import csv, sys, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

COLS = ['order_id','date','region','category','quantity','unit_price','unit_cost','returned']
BOLD = Font(name='Arial', bold=True, color='FFFFFF'); FILL = PatternFill('solid', fgColor='1F3A68')

def num(x):
    try: return int(x)
    except ValueError:
        try: return float(x)
        except ValueError: return x or None

def head(ws, row, names):
    for i, n in enumerate(names, 1):
        c = ws.cell(row, i, n); c.font = BOLD; c.fill = FILL

def fmt(ws, widths):
    for r in ws.iter_rows():
        for c in r:
            if not c.font.b: c.font = Font(name='Arial')
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65+i)].width = w

def build(src, out):
    with open(src, newline='', encoding='utf-8-sig') as f:
        rd = csv.DictReader(f)
        if not rd.fieldnames or any(c not in rd.fieldnames for c in COLS):
            raise SystemExit(f'ERROR: {src} is empty or lacks required columns: {COLS}')
        rows = list(rd)
    n = len(rows); last = max(n+1, 2)
    wb = openpyxl.load_workbook('input/analysis-template_task_2.xlsx')
    tpl = wb['Template']

    raw = wb.create_sheet('Raw_Data'); head(raw, 1, COLS)
    for i, r in enumerate(rows, 2):
        for j, c in enumerate(COLS, 1):
            raw.cell(i, j, r[c] if j <= 4 else num(r[c]))
    fmt(raw, [14,14,10,16,10,11,11,10]); raw.freeze_panes = 'A2'

    calc = wb.create_sheet('Calc')
    head(calc, 1, ['row_key','status','month','region','category','valid','returned','net_sales','cost','gross_profit'])
    for i in range(2, n+2):
        R = lambda col: f'Raw_Data!{col}{i}'
        key = '&"|"&'.join(R(x) for x in 'ABCDEFGH')
        date_ok = (f'IFERROR(AND(LEN({R("B")})=10,MONTH(DATE(LEFT({R("B")},4),MID({R("B")},6,2),RIGHT({R("B")},2)))=VALUE(MID({R("B")},6,2)),'
                   f'DAY(DATE(LEFT({R("B")},4),MID({R("B")},6,2),RIGHT({R("B")},2)))=VALUE(RIGHT({R("B")},2))),FALSE)')
        status = (f'=IF(COUNTIF(A$2:A{i},A{i})>1,"Exact duplicate",'
          f'IF(COUNTIF(Raw_Data!A$2:A{i},{R("A")})>1,"Conflicting order_id",'
          f'IF(OR(TRIM({R("A")})="",TRIM({R("C")})="",TRIM({R("D")})=""),"Missing text field",'
          f'IF(NOT({date_ok}),"Invalid date",'
          f'IF(NOT(IF(ISNUMBER({R("F")}),{R("F")}>0,FALSE)),"Missing/invalid unit_price",'
          f'IF(NOT(IF(ISNUMBER({R("E")}),AND({R("E")}>0,{R("E")}=INT({R("E")})),FALSE)),"Invalid quantity",'
          f'IF(NOT(IF(ISNUMBER({R("G")}),{R("G")}>=0,FALSE)),"Invalid unit_cost",'
          f'IF(NOT(IF(ISNUMBER({R("H")}),OR({R("H")}=0,{R("H")}=1),FALSE)),"Invalid returned flag","Valid"))))))))')
        vals = ['='+key, status,
          f'=IF(B{i}="Valid",LEFT({R("B")},7),"")',
          f'=IF(B{i}="Valid",PROPER(TRIM({R("C")})),"")',
          f'=IF(B{i}="Valid",PROPER(TRIM({R("D")})),"")',
          f'=IF(B{i}="Valid",1,0)',
          f'=IF(F{i}=1,{R("H")},0)',
          f'=IF(AND(F{i}=1,G{i}=0),{R("E")}*{R("F")},0)',
          f'=IF(AND(F{i}=1,G{i}=0),{R("E")}*{R("G")},0)',
          f'=H{i}-I{i}']
        for j, v in enumerate(vals, 1):
            c = calc.cell(i, j, v)
            if j >= 8: c.number_format = '#,##0.00'
    fmt(calc, [45,27,10,10,14,7,9,13,13,13]); calc.freeze_panes = 'C2'

    # group labels (same validity rules as the formulas, used only to list groups)
    seen, ids, groups = set(), set(), []
    for r in rows:
        key = tuple(r[c].lower() for c in COLS); first = key not in seen and r['order_id'] not in ids
        seen.add(key); ids.add(r['order_id'])
        try:
            import datetime as dt
            dt.datetime.strptime(r['date'], '%Y-%m-%d')
            q, p, cost, ret = (float(r[c]) for c in COLS[4:])
            ok = first and all(r[c].strip() for c in ('order_id','region','category')) and p > 0 and q > 0 and q == int(q) and cost >= 0 and ret in (0, 1)
        except ValueError: ok = False
        if ok: groups.append({'month': r['date'][:7], 'region': r['region'].strip().title(), 'category': r['category'].strip().title()})

    rng = lambda c: f'Calc!${c}$2:${c}${last}'
    colmap = {'month':'C','region':'D','category':'E'}
    def summary(ws, dims, start, full=True):
        k = len(dims)
        metrics = ['net_sales','gross_profit','margin_pct','return_rate'] if not full else \
                  ['net_sales','cost','gross_profit','margin_pct','valid_txns','returned_txns','return_rate']
        head(ws, start, dims+metrics)
        keys = sorted({tuple(g[d] for d in dims) for g in groups})
        L = {m: chr(65+k+i) for i, m in enumerate(metrics)}
        first = start+1; end = start+len(keys)
        for r, key in enumerate(keys, first):
            for j, v in enumerate(key, 1): ws.cell(r, j, v)
            crit = ','.join(f'{rng(colmap[d])},{chr(65+j)}{r}' for j, d in enumerate(dims))
            sumf = lambda c: f'SUMIFS({rng(c)},{crit})'
            f = {'net_sales':'='+sumf('H'), 'cost':'='+sumf('I'),
                 'gross_profit':'='+sumf('J'),
                 'margin_pct':f'=IF({L["net_sales"]}{r}=0,"N/A",{L["gross_profit"]}{r}/{L["net_sales"]}{r})',
                 'valid_txns':'='+sumf('F'), 'returned_txns':'='+sumf('G'),
                 'return_rate':(f'=IF({L["valid_txns"]}{r}=0,"N/A",{L["returned_txns"]}{r}/{L["valid_txns"]}{r})' if full
                                else f'=IFERROR({sumf("G")}/{sumf("F")},"N/A")')}
            for m in metrics: ws[f'{L[m]}{r}'] = f[m]
        t = end+1 if keys else first
        ws.cell(t, 1, 'TOTAL').font = Font(name='Arial', bold=True)
        for m in metrics:
            c = L[m]
            if m in ('net_sales','cost','gross_profit','valid_txns','returned_txns'):
                ws[f'{c}{t}'] = f'=SUM({c}{first}:{c}{end})' if keys else 0
        ws[f'{L["margin_pct"]}{t}'] = f'=IF({L["net_sales"]}{t}=0,"N/A",{L["gross_profit"]}{t}/{L["net_sales"]}{t})'
        ws[f'{L["return_rate"]}{t}'] = (f'=IF({L["valid_txns"]}{t}=0,"N/A",{L["returned_txns"]}{t}/{L["valid_txns"]}{t})' if full
                                        else f'=IFERROR(SUM({rng("G")})/SUM({rng("F")}),"N/A")')
        for r in range(first, t+1):
            for m in metrics:
                ws[f'{L[m]}{r}'].number_format = '0.00%' if m in ('margin_pct','return_rate') else ('0' if 'txns' in m else '#,##0.00')
                ws[f'{L[m]}{r}'].alignment = Alignment(horizontal='right')
        return t

    summary(tpl, ['month','region','category'], 3, full=False); fmt(tpl, [12,12,16,15,15,13,13]); tpl.freeze_panes = 'A4'
    for name, dims in [('By_Month_Category',['month','category']),('By_Month',['month']),('By_Category',['category']),('By_Region',['region'])]:
        ws = wb.create_sheet(name); summary(ws, dims, 1); fmt(ws, [14]*9); ws.freeze_panes = 'A2'

    rec = wb.create_sheet('Reconciliation'); head(rec, 1, ['check','value','expected','result'])
    st = rng('B')
    lines = [['Raw rows', f'=COUNTA({rng("A")})' if n else 0]]
    for s in ['Valid','Exact duplicate','Conflicting order_id','Missing text field','Invalid date','Missing/invalid unit_price','Invalid quantity','Invalid unit_cost','Invalid returned flag']:
        lines.append([s, f'=COUNTIF({st},"{s}")'])
    for l in lines: rec.append(l)
    rec.append(['Rows accounted for', '=SUM(B3:B11)', '=B2'])
    for name, col, total in [('Net sales: By_Month_Category total','H','C'),('Gross profit: By_Month_Category total','J','E')]:
        sh = wb['By_Month_Category']; t = sh.max_row
        rec.append([name, f'=By_Month_Category!{total}{t}', f'=SUM({rng(col)})'])
    for sh in ['By_Month','By_Category','By_Region']:
        rec.append([f'Net sales: {sh} total', f'={sh}!B{wb[sh].max_row}', f'=SUM({rng("H")})'])
    rec.append(['Net sales: Template total', f'=Template!D{tpl.max_row}', f'=SUM({rng("H")})'])
    for r in range(12, rec.max_row+1):
        rec.cell(r, 4, f'=IF(ABS(B{r}-C{r})<0.005,"PASS","FAIL")')
        for c in (2, 3): rec.cell(r, c).number_format = '#,##0.00'
    fmt(rec, [42,18,18,10])
    wb.save(out)

if __name__ == '__main__':
    if len(sys.argv) != 3: raise SystemExit(__doc__)
    try: build(*sys.argv[1:])
    except FileNotFoundError as e: raise SystemExit(f'ERROR: input file not found: {e.filename}')
