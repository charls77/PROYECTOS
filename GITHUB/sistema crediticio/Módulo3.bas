Attribute VB_Name = "Módulo3"
' =========================
' RESTAURAR COLORES - se llama automáticamente con OnTime
' Debe estar en un Módulo estándar (no en el UserForm)
' =========================
Public Sub RestaurarColoresFechas()
    ' Accede a las variables del formulario a través del nombre del form
    ' Asegúrate de cambiar "frmBuscarFechas" por el nombre real de tu UserForm
    Dim ws As Worksheet
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(frmBuscarFechas.m_wsNombre)
    On Error GoTo 0
    
    If ws Is Nothing Then Exit Sub
    
    ws.Cells(frmBuscarFechas.m_filaInicio, 1).Interior.ColorIndex = xlNone
    
    If frmBuscarFechas.m_tieneUltima Then
        ws.Cells(frmBuscarFechas.m_filaUltima, 3).Interior.ColorIndex = xlNone
        ws.Cells(frmBuscarFechas.m_filaUltima, 4).Interior.ColorIndex = xlNone
    End If
    
    ws.Cells(frmBuscarFechas.m_filaInicio, 1).Select
End Sub
