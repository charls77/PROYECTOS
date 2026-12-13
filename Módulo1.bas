Attribute VB_Name = "Módulo1"
Sub AjustarAnchoColumnas()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Cells.EntireColumn.AutoFit
    Next ws
End Sub


Private Function SimilarityPercentage(s1 As String, s2 As String) As Double
    Dim distance As Long
    Dim maxLen As Long

    maxLen = Application.Max(Len(s1), Len(s2))
    If maxLen = 0 Then
        SimilarityPercentage = 100
        Exit Function
    End If

    distance = Levenshtein(s1, s2)
    SimilarityPercentage = (1 - (distance / maxLen)) * 100
End Function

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
Public SesionUsuario As String
Public SesionRol As String

Public SesionUsuario As String
Public SesionRol As String

Sub AsignarSesion(u As String, r As String)
    SesionUsuario = u
    SesionRol = r
End Sub

