Attribute VB_Name = "modPareto"
Public Sub Pareto()

    Dim lastChart As String
    lastChart = ActiveSheet.Cells(Rows.Count, "E").End(xlUp).row
    
    Range("B1").CurrentRegion.Select
    ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select
    ActiveChart.SetSourceData Source:=Range("B1").CurrentRegion
    ActiveChart.FullSeriesCollection(1).ChartType = xlColumnClustered
    ActiveChart.FullSeriesCollection(1).AxisGroup = 1
    ActiveChart.FullSeriesCollection(2).ChartType = xlLine
    ActiveChart.FullSeriesCollection(2).AxisGroup = 1
    ActiveChart.FullSeriesCollection(2).AxisGroup = 2
    ActiveChart.ChartTitle.Text = "ST08 Delay Pareto"
    
    'Chart Size and Position
    ActiveSheet.ChartObjects("Chart 1").Activate
    ActiveSheet.Shapes("Chart 1").Height = 360
    ActiveSheet.Shapes("Chart 1").Width = 950
    ActiveSheet.Shapes("Chart 1").top = 10
    ActiveSheet.Shapes("Chart 1").Left = 420
    
    'line chart format
    ActiveSheet.ChartObjects("Chart 1").Activate
    ActiveChart.FullSeriesCollection(2).Select
    ActiveChart.FullSeriesCollection(2).ApplyDataLabels
    ActiveChart.FullSeriesCollection(2).DataLabels.Select
    Selection.Position = xlLabelPositionAbove
    ActiveChart.FullSeriesCollection(2).Select
    With Selection.Format.Line
        .ForeColor.RGB = RGB(255, 192, 0)
        .Transparency = 0
    End With
    
    'bar chart format
    ActiveSheet.ChartObjects("Chart 1").Activate
    ActiveChart.FullSeriesCollection(1).Select
    ActiveChart.FullSeriesCollection(1).ApplyDataLabels
    ActiveChart.FullSeriesCollection(1).DataLabels.Select
    Selection.Position = xlLabelPositionInsideBase
    Application.CommandBars("Format Object").Visible = False
    ActiveChart.FullSeriesCollection(1).Select
    With Selection.Format.Fill
        .ForeColor.ObjectThemeColor = msoThemeColorAccent5
        .ForeColor.TintAndShade = 0
        .ForeColor.Brightness = 0.6000000238
        .Transparency = 0
        .Solid
    
    End With
    
End Sub

