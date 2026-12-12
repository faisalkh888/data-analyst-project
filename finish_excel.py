import win32com.client as win32
from pathlib import Path
path=str(Path(__file__).parent/'northwind_report.xlsx')
excel=win32.DispatchEx('Excel.Application'); excel.Visible=False; excel.DisplayAlerts=False
wb=None
try:
 wb=excel.Workbooks.Open(path)
 excel.CalculateFullRebuild()
 ws=wb.Worksheets('Report'); clean=wb.Worksheets('Clean')
 ws.Range('G10').Formula2='=TAKE(SORTBY(FILTER(J9:K26,K9:K26>0),FILTER(K9:K26,K9:K26>0),-1),10)'
 excel.CalculateFullRebuild()
 order_table=clean.ListObjects('Orders')
 first=order_table.Range.Row; last=first+order_table.Range.Rows.Count-1
 clean.Range(f'E4:E{last}').Formula2R1C1='=IFERROR(XLOOKUP(RC[-1],Products[ProductID],Products[ProductName]),"UNMATCHED")'
 clean.Range(f'J4:J{last}').Formula2R1C1='=IFERROR(XLOOKUP(RC[-6],Products[ProductID],Products[Category]),"UNMATCHED")'
 clean.Range(f'K4:K{last}').Formula2R1C1='=IFERROR(XLOOKUP(RC[-8],Customers[CustomerID],Customers[Segment]),"UNMATCHED")'
 excel.CalculateFullRebuild()
 source=f"'{clean.Name}'!R{first}C1:R{last}C13"
 cache=wb.PivotCaches().Create(SourceType=1,SourceData=source,Version=6)
 def create_pivot(name,anchor,rowfield,columnfield=None):
  pt=cache.CreatePivotTable(TableDestination=ws.Range(anchor),TableName=name)
  pt.PivotFields(rowfield).Orientation=1
  if columnfield: pt.PivotFields(columnfield).Orientation=2
  data=pt.AddDataField(pt.PivotFields('Revenue'),'Sum of Revenue',-4157); data.NumberFormat='$#,##0.00'
  return pt,data
 region_pivot,region_data=create_pivot('PT_RegionQuarter','A50','ShipRegion','Quarter')
 wb.SlicerCaches.Add2(region_pivot,'ShipRegion','RegionFilter')
 wb.SlicerCaches('RegionFilter').Slicers.Add(SlicerDestination=ws,Name='RegionFilter',Caption='Filter by region',Top=25,Left=480,Width=150,Height=190)
 category_pivot,category_data=create_pivot('PT_Category','G50','Category')
 wb.SlicerCaches('RegionFilter').PivotTables.AddPivotTable(PivotTable=category_pivot)
 product_pivot,product_data=create_pivot('PT_Product','M50','ProductName')
 wb.SlicerCaches('RegionFilter').PivotTables.AddPivotTable(PivotTable=product_pivot)
 product_pivot.PivotFields('ProductName').PivotFilters.Add2(Type=1,DataField=product_pivot.DataFields(1),Value1=10)
 pivots=[region_pivot,category_pivot,product_pivot]
 for idx in range(ws.ChartObjects().Count,0,-1): ws.ChartObjects(idx).Delete()
 chart_specs=[(pivots[0],20,235,440,280,'RegionQuarterPivotChart','West leads regional revenue this week'),(pivots[1],490,235,390,280,'CategoryPivotChart','Category revenue varies across regions'),(pivots[2],900,235,470,280,'ProductPivotChart','The top ten products dominate revenue')]
 for pt,left,top,width,height,name,title in chart_specs:
  obj=ws.ChartObjects().Add(left,top,width,height); obj.Name=name; obj.Chart.SetSourceData(pt.TableRange1); obj.Chart.ChartType=51; obj.Chart.HasTitle=True; obj.Chart.ChartTitle.Text=title
 wb.RefreshAll(); excel.CalculateFullRebuild(); wb.Save()
 print('PivotTables created:',len(pivots),'; slicer connections:',wb.SlicerCaches('RegionFilter').PivotTables.Count,'; slicer-linked charts:',ws.ChartObjects().Count)
finally:
 if wb is not None:
  try: wb.Close(SaveChanges=True)
  except: pass
 excel.Quit()

