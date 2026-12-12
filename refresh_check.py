from pathlib import Path
import shutil,csv,subprocess,sys,sqlite3,openpyxl,win32com.client as win32,os,stat
root=Path.cwd(); tmp=root/'_refresh_check'
def remove(path):
 if path.exists(): shutil.rmtree(path,onerror=lambda fn,p,e:(os.chmod(p,stat.S_IWRITE|stat.S_IREAD|stat.S_IEXEC),fn(p)))
remove(tmp)
tmp.mkdir(); shutil.copy2(root/'build_report.py',tmp); shutil.copy2(root/'finish_excel.py',tmp); shutil.copytree(root/'raw',tmp/'raw'); shutil.copytree(root/'sql',tmp/'sql')
rows=list(csv.DictReader(open(tmp/'raw'/'orders_raw.csv',encoding='utf-8-sig')))
with open(tmp/'raw'/'orders_raw.csv','a',newline='',encoding='utf-8') as f:
 w=csv.writer(f)
 for i in range(100):
  r=rows[i]; w.writerow([f' OX{i+1:05} ',r['OrderDate'],r['CustomerID'].strip(),r['ProductID'],r['Quantity'],r['UnitPrice'],r['Discount'],r['ShipRegion']])
for script in ['build_report.py','finish_excel.py']:
 res=subprocess.run([sys.executable,script],cwd=tmp,capture_output=True,text=True); print(script,res.stdout,res.stderr); assert res.returncode==0
c=sqlite3.connect(tmp/'northwind.db'); assert c.execute('select count(*) from orders').fetchone()[0]==2300; c.close()
book=openpyxl.load_workbook(tmp/'northwind_report.xlsx',data_only=False); assert book['Checks']['B2'].value==2310 and book['Checks']['B3'].value==2300; book.close()
ex=win32.DispatchEx('Excel.Application'); ex.Visible=False; ex.DisplayAlerts=False
try:
 x=ex.Workbooks.Open(str(tmp/'northwind_report.xlsx')); ws=x.Worksheets('Report'); assert ws.PivotTables().Count==3 and ws.ChartObjects().Count==3; assert x.SlicerCaches('RegionFilter').PivotTables.Count==3; x.Close(False)
finally: ex.Quit()
print('100-row append refresh PASS: raw=2310, clean=2300, PivotTables=3, charts=3, shared slicer connections=3')
resolved=tmp.resolve(); assert resolved.parent==root.resolve() and resolved.name=='_refresh_check'; remove(resolved)


