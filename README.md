# Automated-Financial-Report-Generator-Excel-VBA-

Step 1: Clean & Format Data
Sub CleanData()
 Dim ws As Worksheet
 Set ws = ThisWorkbook.Sheets("RawData")

 ' Remove duplicates based on Order ID (column 2)
 ws.Range("A1").CurrentRegion.RemoveDuplicates Columns:=2, Header:=xlYes

 ' Fill missing Sales (column 18) and Profit (column 21) with 0
 Dim lastRow As Long
 lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
 Dim i As Long
 For i = 2 To lastRow
 If IsEmpty(ws.Cells(i, 18)) Then ws.Cells(i, 18) = 0
 If IsEmpty(ws.Cells(i, 21)) Then ws.Cells(i, 21) = 0
 Next i

 ' Format Order Date (column 3) as Date
 ws.Columns(3).NumberFormat = "mm/dd/yyyy"

 MsgBox "Data cleaned and formaƩed!"
End Sub
Step 2: Create Pivot Table
Sub CreatePivot()
 Dim ws As Worksheet
 Dim ptCache As PivotCache
 Dim pt As PivotTable

 ' Clear PivotReports sheet
 Set ws = ThisWorkbook.Sheets("PivotReports")
 ws.Cells.Clear

 ' Create Pivot Cache from RawData
 Set ptCache = ThisWorkbook.PivotCaches.Create( _
 SourceType:=xlDatabase, _
 SourceData:=ThisWorkbook.Sheets("RawData").Range("A1").CurrentRegion)

 ' Create Pivot Table
 Set pt = ptCache.CreatePivotTable( _
 TableDesƟnaƟon:=ws.Range("A3"), _
 TableName:="SalesPivot")

 ' Define Pivot Layout
 With pt
 .PivotFields("Region").OrientaƟon = xlRowField
 .PivotFields("Category").OrientaƟon = xlColumnField
 .AddDataField .PivotFields("Sales"), "Total Sales", xlSum
 End With

 MsgBox "Pivot Table created successfully!"
End Sub
Step 3: Create Chart (VisualizaƟon)
Sub CreateChart()
 Dim ws As Worksheet
 Dim chartObj As ChartObject
 Dim cht As Chart

 Set ws = ThisWorkbook.Sheets("PivotReports")

 ' Delete old chart if exists
 On Error Resume Next
 ws.ChartObjects("SalesChart").Delete
 On Error GoTo 0

 ' Add new chart
 Set chartObj = ws.ChartObjects.Add(LeŌ:=300, Top:=50, Width:=400, Height:=300)
 chartObj.Name = "SalesChart"
 Set cht = chartObj.Chart

 ' Set chart type and data range
 cht.ChartType = xlColumnClustered
 cht.SetSourceData Source:=ws.Range("A4:B10") ' Adjust range to your pivot table

 ' Add chart Ɵtle safely
 cht.HasTitle = True
 cht.ChartTitle.Text = "Sales by Category"

 ' Add axis Ɵtles
 cht.Axes(xlCategory).HasTitle = True
 cht.Axes(xlCategory).AxisTitle.Text = "Category"

 cht.Axes(xlValue).HasTitle = True
 cht.Axes(xlValue).AxisTitle.Text = "Sales"

 MsgBox "Chart created successfully!"
End Sub
Step 4: Scenario Analysis (Goal Seek / What-If)
Sub GoalSeekProfit()
 Dim ws As Worksheet
 Set ws = ThisWorkbook.Sheets("PivotReports")

 ' Run Goal Seek: Adjust Sales (F4) to hit Target Profit (F2)
 ws.Range("F5").GoalSeek Goal:=ws.Range("F2").Value, ChangingCell:=ws.Range("F4")

 MsgBox "Goal Seek completed! Adjusted Sales to meet target profit."
End Sub
Step 5: Export to PowerPoint
Sub ExportToPPT()
 Dim pptApp As Object
 Dim pptPres As Object
 Dim slide As Object
 Dim ws As Worksheet

 ' Use PivotReports sheet
 Set ws = ThisWorkbook.Sheets("PivotReports")

 ' Start PowerPoint
 On Error Resume Next
 Set pptApp = CreateObject("PowerPoint.ApplicaƟon")
 On Error GoTo 0

 If pptApp Is Nothing Then
 MsgBox "PowerPoint not found!", vbCriƟcal
 Exit Sub
 End If

 pptApp.Visible = True
 Set pptPres = pptApp.PresentaƟons.Add

 ' Add Title Slide
 Set slide = pptPres.Slides.Add(1, 1) ' ppLayoutTitle
 slide.Shapes(1).TextFrame.TextRange.Text = "Weekly Financial Report"
 slide.Shapes(2).TextFrame.TextRange.Text = "Generated AutomaƟcally via Excel VBA"

 ' Copy Pivot Table as Picture
 ws.Range("A3:D10").CopyPicture xlScreen, xlPicture
 slide.Shapes.Paste.Select
 pptApp.AcƟveWindow.SelecƟon.ShapeRange.Align 2, True ' Align center

 ' Copy Chart if exists
 If ws.ChartObjects.Count > 0 Then
 ws.ChartObjects("SalesChart").Copy
 Set slide = pptPres.Slides.Add(2, 12) ' ppLayoutBlank
 slide.Shapes.Paste.Select
 pptApp.AcƟveWindow.SelecƟon.ShapeRange.Align 2, True
 End If

 MsgBox "PowerPoint report generated!"
End Sub
Step 6: Master Macro (Run All Steps Together)
Sub GenerateFullReport()
 Call CleanData
 Call CreatePivot
 Call CreateChart
 Call GoalSeekProfit
 Call ExportToPPT
End Sub
 Run GenerateFullReport automaƟcally executes all steps:
1. Clean data
2. Generate pivot table
3. Create chart
4. Run goal seek
5. Export to PowerPoint 
