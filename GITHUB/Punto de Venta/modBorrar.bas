Attribute VB_Name = "modBorrar"
Sub LimpiarDatosDePrueba()
    Dim hojas, n, ws As Worksheet, r As Range
    hojas = Array("Inventario", "Ventas", "Detalle Ventas", "Caja Diaria", "Egresos", _
                  "Depositos", "Pagos Personal", "Resumen Diario", _
                  "Historico Detalle", "Movimientos Inventario")
    If MsgBox("¿Borrar TODOS los datos de prueba?", vbYesNo + vbCritical) <> vbYes Then Exit Sub
    For Each n In hojas
        Set ws = ThisWorkbook.Worksheets(n)
        Set r = ws.UsedRange
        If r.Rows.Count > 1 Then r.Offset(1, 0).Resize(r.Rows.Count - 1).ClearContents
    Next n
    MsgBox "Listo. Hojas en blanco (solo encabezados)."
End Sub

