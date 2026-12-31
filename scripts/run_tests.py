"""Runs the validation cases and adds Read_Me, Findings and Validation sheets. Run after build.py."""
import csv, glob, os, subprocess, sys, tempfile, datetime as dt
from decimal import Decimal as D
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

SRC = 'input/retail-sales-raw_task_2.csv'; MAIN = 'output/sales_margin_analysis.xlsx'
COLS = ['order_id','date','region','category','quantity','unit_price','unit_cost','returned']
os.makedirs('tests', exist_ok=True)

def calc(path):
    with tempfile.TemporaryDirectory() as t:
        subprocess.run(['soffice','--headless','--convert-to','xlsx','--outdir',t,path], check=True, capture_output=True)
        return openpyxl.load_workbook(os.path.join(t, os.path.basename(path)), data_only=True)

def totals(wb):
    ws = wb['By_Month_Category']; h = [c.value for c in ws[1]]
    v = dict(zip(h, [c.value for c in ws[ws.max_row]]))
    errs = sum(str(c.value).startswith('#') for s in wb for r in s.iter_rows() for c in r)
    r2 = lambda x: round(x, 4) if isinstance(x, float) else x
    return {'valid': wb['Reconciliation']['B3'].value, 'net_sales': r2(v['net_sales']), 'gross_profit': r2(v['gross_profit']),
            'margin': r2(v['margin_pct']), 'return_rate': r2(v['return_rate']), 'formula_errors': errs}

def independent():
    """Plain-Python recalculation that does not use the workbook."""
    seen=set(); n=ret=0; s=c=D(0)
    for r in csv.DictReader(open(SRC)):
        key=tuple(r.values())
        if key in seen: continue
        seen.add(key)
        try: dt.date.fromisoformat(r['date']); p=D(r['unit_price'])
        except Exception: continue
        n+=1
        if r['returned']=='1': ret+=1; continue
        q=int(r['quantity']); s+=q*p; c+=q*D(r['unit_cost'])
    return {'valid':n,'net_sales':float(s),'gross_profit':float(s-c),'margin':round(float((s-c)/s),4),'return_rate':round(ret/n,4),'formula_errors':0}

def case(name, rows):
    p=f'tests/{name}.csv'; o=f'tests/{name}_output.xlsx'
    with open(p,'w',newline='') as f: w=csv.writer(f); w.writerow(COLS); w.writerows(rows)
    subprocess.run([sys.executable,'scripts/build.py',p,o], check=True)
    return totals(calc(o))

res=[]
def add(i,name,exp,obs,ev): res.append([i,name,str(exp),str(obs),'PASS' if exp==obs else 'FAIL',ev])

add('T01','Normal input',independent(),totals(calc(MAIN)),'Plain-Python recalculation vs By_Month_Category TOTAL; see Reconciliation sheet')
zero={'valid':0,'net_sales':0,'gross_profit':0,'margin':'N/A','return_rate':'N/A','formula_errors':0}
add('T02','Empty input (header only)',zero,case('SYNTHETIC_T02_empty',[]),'tests/SYNTHETIC_T02_empty_output.xlsx')
good=['S-1','2026-01-05','North','Home',2,100,60,0]
bad=[good, good, ['S-2','invalid-date','North','Home',1,100,60,0], ['S-3','2026-01-05','North','Home',1,'',60,0],
     ['S-4','2026-01-05','North','Home',-1,100,60,0], ['S-5','2026-01-05','North','Home',1,100,60,2],
     ['S-1','2026-01-06','North','Home',1,100,60,0], ['S-6','2026-01-07','North','home ',1,100,60,1]]
add('T03','Constraint violations (duplicate, date, price, quantity, flag, repeated id)',
    {'valid':2,'net_sales':200,'gross_profit':80,'margin':0.4,'return_rate':0.5,'formula_errors':0},
    case('SYNTHETIC_T03_violations',bad),'tests/SYNTHETIC_T03_violations_output.xlsx')
add('T04','Zero net sales (all rows returned)',dict(zero,valid=1,return_rate=1),
    case('SYNTHETIC_T04_zero_sales',[['S-9','2026-01-05','North','Home',1,100,60,1]]),'tests/SYNTHETIC_T04_zero_sales_output.xlsx')
m=subprocess.run([sys.executable,'scripts/build.py','tests/does_not_exist.csv','tests/x.xlsx'],capture_output=True,text=True)
add('T05','Missing input file','ERROR: input file not found: tests/does_not_exist.csv',m.stderr.strip(),'tests/test_log.txt')

head=['test_id','test_case','expected','observed','pass_fail','evidence']
with open('tests/validation_results.csv','w',newline='') as f: w=csv.writer(f); w.writerow(head); w.writerows(res)
log=f'Run: {dt.datetime.now():%Y-%m-%d %H:%M}\n'+''.join('\n'+'\n'.join(f'{h}: {v}' for h,v in zip(head,r))+'\n' for r in res)
open('tests/test_log.txt','w').write(log); print(log)

wb=openpyxl.load_workbook(MAIN)
def sheet(title, rows, widths, pos=None):
    if title in wb.sheetnames: del wb[title]
    ws=wb.create_sheet(title,pos)
    for r in rows: ws.append(r)
    for i,w in enumerate(widths): ws.column_dimensions[chr(65+i)].width=w
    for row in ws.iter_rows():
        for c in row: c.font=Font(name='Arial',bold=c.row==1); c.alignment=Alignment(wrap_text=True,vertical='top')
    return ws
text=lambda p:[[l.lstrip('# ')] for l in open(p).read().splitlines()]
sheet('Read_Me',text('README.md'),[120],0); sheet('Findings',text('FINDINGS.md'),[120],1)
sheet('Validation',[head]+res,[9,32,55,55,11,45])
wb.active=0
for ws in wb: ws.sheet_view.tabSelected = ws.title=='Read_Me'; ws.page_setup.orientation='landscape'; ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.fitToHeight=0
wb.save(MAIN)
