Attribute VB_Name = "Módulo1"
Sub AjustarAnchoColumnas()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Cells.EntireColumn.AutoFit
    Next ws
End Sub
