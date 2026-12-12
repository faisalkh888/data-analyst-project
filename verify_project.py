import win32com.client as win32, sqlite3, csv, random
from pathlib import Path
p=str(Path(__file__).parent/'northwind_report.xlsx')
ex=win32.DispatchEx('Excel.Application'); ex.Visible=False; ex.DisplayAlerts=False
try:
 wb=ex.Workbooks.Open(p); ex.Calculation=-4135; ex.EnableEvents=False
 rpt=wb.Worksheets('Report'); rec=wb.Worksheets('Reconciliation'); clean=wb.Worksheets('Clean')
 top=rpt.Range('G10:H19').Value; ranked=[row[1] for row in top]; print('top-10 rows',len(top),'dynamic formula',rpt.Range('G10').Formula2); assert len(top)==10 and ranked==sorted(ranked,reverse=True) and str(rpt.Range('G10').Formula2).startswith('=TAKE(')
 print('reconciliation',[(rec.Cells(r,1).Value,rec.Cells(r,2).Value,rec.Cells(r,3).Value,rec.Cells(r,4).Value) for r in range(2,7)])
 print('pivots',[(rpt.PivotTables(i).Name,rpt.PivotTables(i).TableRange1.Address) for i in range(1,rpt.PivotTables().Count+1)])
 assert rpt.PivotTables().Count==3 and rpt.ChartObjects().Count==3
 orders=clean.ListObjects('Orders')
 for field in ['ProductName','Category','Segment']:
  rng=orders.ListColumns(field).DataBodyRange
  assert ex.WorksheetFunction.CountIf(rng,'UNMATCHED')==0
 sc=wb.SlicerCaches('RegionFilter'); print('slicer connections',sc.PivotTables.Count); assert sc.PivotTables.Count==3
 # Apply one slicer selection and verify each pivot, then clear it.
 sc.ClearManualFilter(); items=sc.SlicerItems
 for i in range(1,items.Count+1): items(i).Selected=(items(i).Name=='West')
 pt=rpt.PivotTables('PT_RegionQuarter'); print('west slice region total',[(pt.TableRange1.Cells(i,1).Value,pt.TableRange1.Cells(i,2).Value) for i in range(2,pt.TableRange1.Rows.Count+1)])
 for name in ['PT_Category','PT_Product']:
  pvt=rpt.PivotTables(name); print('filtered',name,'rows',pvt.TableRange1.Rows.Count,'first labels',[pvt.TableRange1.Cells(j,1).Value for j in range(2,min(5,pvt.TableRange1.Rows.Count+1))])
 assert rpt.PivotTables('PT_Product').TableRange1.Rows.Count==12
 assert rpt.PivotTables('PT_Category').TableRange1.Rows.Count==5
 dbcheck=sqlite3.connect('northwind.db')
 west_total=dbcheck.execute("SELECT SUM(revenue) FROM orders WHERE ship_region='West'").fetchone()[0]
 cat_actual={rpt.PivotTables('PT_Category').TableRange1.Cells(i,1).Value:rpt.PivotTables('PT_Category').TableRange1.Cells(i,2).Value for i in range(2,5)}
 cat_expected=dict(dbcheck.execute("SELECT category,SUM(revenue) FROM orders WHERE ship_region='West' GROUP BY category"))
 assert set(cat_actual)==set(cat_expected) and all(abs(cat_actual[k]-cat_expected[k])<0.01 for k in cat_expected)
 cat_chart=list(rpt.ChartObjects('CategoryPivotChart').Chart.SeriesCollection(1).Values)
 assert len(cat_chart)==3 and abs(sum(cat_chart)-west_total)<0.01
 prod_actual={rpt.PivotTables('PT_Product').TableRange1.Cells(i,1).Value:rpt.PivotTables('PT_Product').TableRange1.Cells(i,2).Value for i in range(2,12)}
 global_top=[r[0] for r in dbcheck.execute('SELECT product_name FROM orders GROUP BY product_name ORDER BY SUM(revenue) DESC LIMIT 10')]
 prod_expected=dict(dbcheck.execute("SELECT product_name,SUM(revenue) FROM orders WHERE ship_region='West' AND product_name IN ("+','.join('?' for _ in global_top)+") GROUP BY product_name",global_top))
 assert set(prod_actual)==set(prod_expected) and all(abs(prod_actual[k]-prod_expected[k])<0.01 for k in prod_expected)
 region_chart=list(rpt.ChartObjects('RegionQuarterPivotChart').Chart.SeriesCollection(1).Values)
 product_chart=list(rpt.ChartObjects('ProductPivotChart').Chart.SeriesCollection(1).Values)
 assert len(region_chart)==1 and abs(region_chart[0]-west_total)<0.01
 assert len(product_chart)==10 and abs(sum(product_chart)-sum(prod_actual.values()))<0.01
 dbcheck.close(); print('category and top-10 pivot values match SQL West slice; region total',west_total)
 sc.ClearManualFilter(); ex.Calculation=-4105; wb.Save(); wb.Close(SaveChanges=True)
finally: ex.Quit()
# Spot-check five randomly selected source rows against normalized DB records.
random.seed(17); rows=list(csv.DictReader(open('raw/orders_raw.csv',encoding='utf-8-sig'))); chosen=random.sample(rows,5); db=sqlite3.connect('northwind.db')
for raw in chosen:
 oid=raw['OrderID'].strip(); result=db.execute('select order_date,customer_id,product_id,quantity,unit_price,discount,revenue from orders where order_id=?',(oid,)).fetchone()
 q=int(raw['Quantity'].strip()); price=float(raw['UnitPrice'].strip()); disc=float(raw['Discount'].strip()); assert abs(result[-1]-q*price*(1-disc))<0.0001
 print('spot-check',oid,'OK',result[-1])

