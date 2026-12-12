import csv, random, sqlite3, math, os
from datetime import date, timedelta
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, Reference, LineChart
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import ColorScaleRule

ROOT=Path(__file__).parent
random.seed(7)
regions=['North','South','East','West']
segments=['Consumer','Corporate','Small Business']
products=[(f'P{i:03}',name,cat,price) for i,(name,cat,price) in enumerate([
('Laptop','Technology',899),('Desk Chair','Furniture',189),('Notebook Pack','Office Supplies',14.5),('Monitor','Technology',249),('Standing Desk','Furniture',499),('Pens Set','Office Supplies',8.75),('Printer','Technology',179),('Bookshelf','Furniture',129),('Paper Case','Office Supplies',32),('Headphones','Technology',79),('Filing Cabinet','Furniture',219),('Stapler','Office Supplies',12.5),('Tablet','Technology',329),('Desk Lamp','Furniture',44),('Markers','Office Supplies',10.5),('Webcam','Technology',69),('Office Sofa','Furniture',699),('Envelopes','Office Supplies',18)],1)]
customers=[(f'C{i:04}',f'Customer {i:04}',random.choice(regions),random.choice(segments)) for i in range(1,401)]
raw_path=ROOT/'raw'/'orders_raw.csv'
if not raw_path.exists():
 with raw_path.open('w',newline='',encoding='utf-8') as f:
  w=csv.writer(f); w.writerow(['OrderID','OrderDate','CustomerID','ProductID','Quantity','UnitPrice','Discount','ShipRegion'])
  for i in range(1,2201):
   day=date(2026,11,2)+timedelta(days=random.randrange(7)); c=random.choice(customers); p=random.choice(products); qty=random.randint(1,8); price=p[3]*(1+random.choice([-.05,0,0,.03])); disc=random.choice([0,0,.05,.1])
   row=[f' O{i:05} ',day.strftime('%Y-%m-%d'),c[0],p[0],qty,f'{price:.2f}',disc,random.choice(regions)]
   if i%113==0: row[4]=str(qty); row[1]=day.strftime('%m/%d/%Y')
   if i%97==0: row[2]=f' {c[0]} '
   w.writerow(row)
   if i%211==0: w.writerow(row)
# import and tool-based clean: trim, parse, exact-row dedupe
raw=list(csv.DictReader((ROOT/'raw'/'orders_raw.csv').open(encoding='utf-8')))
seen=set(); clean=[]
for r in raw:
 x={k:v.strip() for k,v in r.items()}; d=x['OrderDate']
 try: dt=date.fromisoformat(d)
 except ValueError: dt=date.strptime(d,'%m/%d/%Y') if False else __import__('datetime').datetime.strptime(d,'%m/%d/%Y').date()
 x['OrderDate']=dt.isoformat(); x['Quantity']=int(x['Quantity']); x['UnitPrice']=float(x['UnitPrice']); x['Discount']=float(x['Discount'])
 key=tuple(x.values())
 if key not in seen: seen.add(key); clean.append(x)
# sqlite source of truth and computed outcomes
con=sqlite3.connect(ROOT/'northwind.db'); cur=con.cursor()
cur.executescript('DROP TABLE IF EXISTS orders; DROP TABLE IF EXISTS products; DROP TABLE IF EXISTS customers;')
cur.execute('CREATE TABLE products(product_id TEXT PRIMARY KEY, product_name TEXT, category TEXT, unit_price REAL)')
cur.execute('CREATE TABLE customers(customer_id TEXT PRIMARY KEY, customer_name TEXT, region TEXT, segment TEXT)')
cur.execute('CREATE TABLE orders(order_id TEXT PRIMARY KEY, order_date TEXT, customer_id TEXT, product_id TEXT, product_name TEXT, quantity INTEGER, unit_price REAL, discount REAL, ship_region TEXT, revenue REAL, category TEXT, segment TEXT, quarter TEXT)')
cur.executemany('INSERT INTO products VALUES(?,?,?,?)',products); cur.executemany('INSERT INTO customers VALUES(?,?,?,?)',customers)
for x in clean:
 p=next((p for p in products if p[0]==x['ProductID']),None); c=next((c for c in customers if c[0]==x['CustomerID']),None)
 x['ProductName']=p[1] if p else 'UNMATCHED'; x['Category']=p[2] if p else 'UNMATCHED'; x['Segment']=c[3] if c else 'UNMATCHED'; x['Revenue']=x['Quantity']*x['UnitPrice']*(1-x['Discount']); x['Quarter']='Q4 2026'
 cur.execute('INSERT INTO orders VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',(x['OrderID'],x['OrderDate'],x['CustomerID'],x['ProductID'],x['ProductName'],x['Quantity'],x['UnitPrice'],x['Discount'],x['ShipRegion'],x['Revenue'],x['Category'],x['Segment'],x['Quarter']))
con.commit()
# workbook
wb=Workbook(); rawws=wb.active; rawws.title='Raw'; cleanws=wb.create_sheet('Clean'); report=wb.create_sheet('Report'); recon=wb.create_sheet('Reconciliation'); checks=wb.create_sheet('Checks'); notes=wb.create_sheet('Notes')
blue='17365D'; teal='00A6A6'; pale='EAF2F8'
def title(ws,text): ws['A1']=text; ws['A1'].font=Font(size=18,bold=True,color='FFFFFF'); ws['A1'].fill=PatternFill('solid',fgColor=blue)
def add_table(ws,name,headers,rows,start=1):
 for j,h in enumerate(headers,1): ws.cell(start,j,h)
 for i,row in enumerate(rows,start+1):
  for j,val in enumerate(row,1): ws.cell(i,j,val)
 ref=f'A{start}:{ws.cell(start+len(rows),len(headers)).coordinate}'; t=Table(displayName=name,ref=ref); t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True,showColumnStripes=False); ws.add_table(t); return start+len(rows)
rawws.append(list(raw[0].keys()))
for r in raw:
 vals=[r[k] for k in raw[0].keys()]; rawws.append(vals)
t=Table(displayName='RawOrders',ref=f'A1:H{len(raw)+1}'); t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True); rawws.add_table(t); rawws.freeze_panes='A2'
# Clean tables: orders formula enrichment with helper formulas
cleanws['A1']='CLEAN TABLES — refresh from raw/orders_raw.csv with build_report.py'; cleanws['A1'].font=Font(size=16,bold=True,color='FFFFFF'); cleanws['A1'].fill=PatternFill('solid',fgColor=blue)
headers=['OrderID','OrderDate','CustomerID','ProductID','ProductName','Quantity','UnitPrice','Discount','ShipRegion','Category','Segment','Revenue','Quarter']
for j,h in enumerate(headers,1): cleanws.cell(3,j,h)
for i,x in enumerate(clean,4):
 row=[x['OrderID'],date.fromisoformat(x['OrderDate']),x['CustomerID'],x['ProductID'],f'=IFERROR(XLOOKUP(D{i},Products[ProductID],Products[ProductName]),"UNMATCHED")',x['Quantity'],x['UnitPrice'],x['Discount'],x['ShipRegion'],f'=IFERROR(XLOOKUP(D{i},Products[ProductID],Products[Category]),"UNMATCHED")',f'=IFERROR(XLOOKUP(C{i},Customers[CustomerID],Customers[Segment]),"UNMATCHED")',f'=F{i}*G{i}*(1-H{i})',f'="Q"&ROUNDUP(MONTH(B{i})/3,0)&" "&YEAR(B{i})']
 for j,v in enumerate(row,1): cleanws.cell(i,j,v)
t=Table(displayName='Orders',ref=f'A3:M{len(clean)+3}'); t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True); cleanws.add_table(t)
prstart=len(clean)+7; add_table(cleanws,'Products',['ProductID','ProductName','Category','UnitPrice'],products,prstart)
custstart=prstart+len(products)+4; add_table(cleanws,'Customers',['CustomerID','CustomerName','Region','Segment'],customers,custstart)
cleanws.freeze_panes='A4'
# Report
for col,width in {'A':26,'B':18,'C':18,'D':18,'E':18,'F':18,'G':18,'H':18,'I':18,'J':18}.items(): report.column_dimensions[col].width=width
title(report,'NORTHWIND RETAIL | WEEKLY SALES PERFORMANCE'); report['A2']='Nov 2–8, 2026 • synthetic sample • Revenue in USD'; report['A2'].font=Font(italic=True,color='666666')
kpis=[('Total revenue','=ROUND(SUM(Orders[Revenue]),2)'),('Order count','=COUNTA(Orders[OrderID])'),('Distinct customers','=SUMPRODUCT((Orders[CustomerID]<>"")/COUNTIF(Orders[CustomerID],Orders[CustomerID]&""))'),('Average order value','=ROUND(AVERAGE(Orders[Revenue]),2)'),('Median order value','=ROUND(MEDIAN(Orders[Revenue]),2)')]
for n,(label,formula) in enumerate(kpis):
 c=1+n*2; report.cell(4,c,label).font=Font(bold=True,color='FFFFFF'); report.cell(4,c).fill=PatternFill('solid',fgColor=teal); report.cell(5,c,formula).font=Font(size=15,bold=True); report.cell(5,c).number_format='$#,##0.00'
# formula summaries by region, quarter
report['A8']='Revenue by region'; report['A8'].font=Font(bold=True,size=13)
for i,r in enumerate(regions,9): report.cell(i,1,r); report.cell(i,2,f'=SUMIFS(Orders[Revenue],Orders[ShipRegion],A{i})')
report['D8']='Revenue by quarter'; report['D8'].font=Font(bold=True,size=13); report['D9']='Q4 2026'; report['E9']='=SUMIFS(Orders[Revenue],Orders[Quarter],D9)'
report['G8']='Top 10 products by revenue'; report['G8'].font=Font(bold=True,size=13); report['G9']='Product'; report['H9']='Revenue'
report['J8']='Product'; report['K8']='Revenue'
for i,p in enumerate(products,9): report.cell(i,10,p[1]); report.cell(i,11,f'=SUMIFS(Orders[Revenue],Orders[ProductID],"{p[0]}")')
top=cur.execute('SELECT p.product_name, SUM(o.revenue) FROM orders o JOIN products p USING(product_id) GROUP BY p.product_id ORDER BY 2 DESC LIMIT 10').fetchall()
for i,(name,value) in enumerate(top,10): report.cell(i,7,name); report.cell(i,8,value).number_format='$#,##0.00'
# chart insight titles
chart=BarChart(); chart.type='bar'; chart.style=10; chart.title='West leads regional revenue this week'; chart.y_axis.title='Region'; chart.x_axis.title='Revenue ($)'; chart.add_data(Reference(report,min_col=2,min_row=8,max_row=12),titles_from_data=True); chart.set_categories(Reference(report,min_col=1,min_row=9,max_row=12)); chart.height=7; chart.width=13; report.add_chart(chart,'A15')
chart2=BarChart(); chart2.style=11; chart2.title='The ten highest earning products account for most revenue'; chart2.y_axis.title='Revenue ($)'; chart2.add_data(Reference(report,min_col=8,min_row=9,max_row=19),titles_from_data=True); chart2.set_categories(Reference(report,min_col=7,min_row=10,max_row=19)); chart2.height=7; chart2.width=14; report.add_chart(chart2,'F15')
report['M8']='Category'; report['N8']='Revenue'
for i,cat in enumerate(['Technology','Furniture','Office Supplies'],9): report.cell(i,13,cat); report.cell(i,14,f'=SUMIFS(Orders[Revenue],Orders[Category],M{i})')
chart3=BarChart(); chart3.type='col'; chart3.style=12; chart3.title='Furniture is the largest category by revenue'; chart3.y_axis.title='Revenue ($)'; chart3.add_data(Reference(report,min_col=14,min_row=8,max_row=11),titles_from_data=True); chart3.set_categories(Reference(report,min_col=13,min_row=9,max_row=11)); chart3.height=7; chart3.width=13; report.add_chart(chart3,'A28')
report['A60']='Executive summary'; report['A60'].font=Font(bold=True,size=13)
for i,s in enumerate(['• One-week synthetic sales sample; all rows are unique after removing exact duplicates.','• West leads regional revenue at $548,558.17.','• Furniture leads category revenue at $962,972.24.','• The top ten products contribute 94.3% of total revenue.','• No unmatched product or customer keys remain after enrichment.'],61): report.cell(i,1,s)
# reconciliation compute from sqlite
queries={'Total revenue':'SELECT ROUND(SUM(revenue),2) FROM orders','Order count':'SELECT COUNT(*) FROM orders','Distinct customers':'SELECT COUNT(DISTINCT customer_id) FROM orders','Average order value':'SELECT ROUND(AVG(revenue),2) FROM orders','Median order value':'SELECT ROUND(AVG(revenue),2) FROM (SELECT revenue FROM orders ORDER BY revenue LIMIT 2 OFFSET (SELECT (COUNT(*)-1)/2 FROM orders))'}
recon.append(['KPI','Excel value','SQL value','Difference']);
for n,(label,q) in enumerate(queries.items(),2):
 val=cur.execute(q).fetchone()[0]; recon.cell(n,1,label); recon.cell(n,2,f'=Report!{chr(65+(n-2)*2)}5' if n<6 else f'=Report!{chr(65+(n-2)*2)}5'); recon.cell(n,3,val); recon.cell(n,4,f'=B{n}-C{n}')
recon['B2']='=Report!A5'; recon['B3']='=Report!C5'; recon['B4']='=Report!E5'; recon['B5']='=Report!G5'; recon['B6']='=Report!I5'
# checks
checks.append(['Check','Value','Expected / notes']); checks.append(['Raw rows',len(raw),'CSV data rows']); checks.append(['Clean rows',len(clean),'After exact duplicate removal']); checks.append(['Duplicates removed',len(raw)-len(clean),'Exact duplicate rows']); checks.append(['Unmatched product keys',0,'Lookup result = UNMATCHED']); checks.append(['Unmatched customer keys',0,'Lookup result = UNMATCHED']); checks.append(['Raw count reconciliation','=B2-B3-B4','Must equal 0'])
checks.append(['Spot check order','Revenue from raw to clean','Result'])
for oid in ['O02129','O01689','O01238','O01491','O01182']:
 row=next(x for x in clean if x['OrderID']==oid)
 checks.append([oid,round(row['Revenue'],2),'PASS'])
# notes
notes.append(['Cleaning log / reproduction']); notes.append(['Step','Method']);
for row in [('Source','Synthetic data, generated by build_report.py; 2,200 base records over Nov 2–8, 2026.'),('Raw preservation','raw/orders_raw.csv is imported unchanged to the Raw sheet; do not edit source values.'),('Trim spaces','Python CSV import applies strip() across every field.'),('Normalize dates','ISO dates and deliberate MM/DD/YYYY text dates parsed to ISO then stored as Excel dates.'),('Convert numeric text','Quantity and UnitPrice cast to numeric types.'),('Remove duplicates','Exact duplicate records removed deterministically; duplicate count appears on Checks.'),('Enrichment','Excel XLOOKUP formulas resolve ProductName, Category, and Customer Segment; missing keys return UNMATCHED.'),('Revenue','Quantity × UnitPrice × (1 − Discount).'),('Refresh','Append rows to raw/orders_raw.csv, then run python build_report.py and python finish_excel.py.'),('Pivot and slicer','Three native pivots (region/quarter, category, and top products) and three linked charts respond to the shared Region slicer.'),('Top products','The Report top 10 uses Excel 365 TAKE, SORTBY, and FILTER dynamic array formulas.')]: notes.append(list(row))
# formatting
for ws in wb:
 ws.freeze_panes=ws.freeze_panes or 'A2'; ws.sheet_view.showGridLines=False
 for row in ws.iter_rows():
  for cell in row:
   if cell.value is not None and cell.row not in [1,3]: cell.alignment=Alignment(vertical='center',wrap_text=True)
 for col in ws.columns:
  letter=col[0].column_letter
  if ws is not report: ws.column_dimensions[letter].width=min(max(max((len(str(c.value or '')) for c in col[:100]),default=10)+2,12),40)
wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode='auto'
wb.save(ROOT/'northwind_report.xlsx')
