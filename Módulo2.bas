Attribute VB_Name = "Módulo2"
Public Function CalcularSimilitud(ByVal texto1 As String, ByVal texto2 As String) As Double
    Dim longitudTexto1 As Long, longitudTexto2 As Long
    Dim matriz(0 To 100, 0 To 100) As Long
    Dim i As Long, j As Long

    longitudTexto1 = Len(texto1)
    longitudTexto2 = Len(texto2)

    ' Algoritmo de distancia de Levenshtein
    For i = 0 To longitudTexto1
        matriz(i, 0) = i
    Next i
    For j = 0 To longitudTexto2
        matriz(0, j) = j
    Next j
    For i = 1 To longitudTexto1
        For j = 1 To longitudTexto2
            If Mid(texto1, i, 1) = Mid(texto2, j, 1) Then
                matriz(i, j) = matriz(i - 1, j - 1)
            Else
                matriz(i, j) = Application.Min(Application.Min(matriz(i - 1, j) + 1, matriz(i, j - 1) + 1), matriz(i - 1, j - 1) + 1)
            End If
        Next j
    Next i

    ' Retornar la similitud como un valor entre 0 y 1
    CalcularSimilitud = 1 - (matriz(longitudTexto1, longitudTexto2) / Application.Max(longitudTexto1, longitudTexto2))
End Function

 ' ===============================
' FUNCIONES DE SIMILITUD DE TEXTO
' ===============================
Private Function LevenshteinDistance(ByVal s As String, ByVal t As String) As Integer
    Dim i As Long, j As Long, cost As Long
    Dim d() As Long
    Dim n As Long, m As Long
    
    n = Len(s)
    m = Len(t)
    ReDim d(0 To n, 0 To m)
    
    For i = 0 To n
        d(i, 0) = i
    Next i
    For j = 0 To m
        d(0, j) = j
    Next j
    
    For i = 1 To n
        For j = 1 To m
            If Mid(s, i, 1) = Mid(t, j, 1) Then
                cost = 0
            Else
                cost = 1
            End If
            d(i, j) = Application.Min(d(i - 1, j) + 1, _
                                      d(i, j - 1) + 1, _
                                      d(i - 1, j - 1) + cost)
        Next j
    Next i
    
    LevenshteinDistance = d(n, m)
End Function

Private Function SimilarityPercentage(ByVal s As String, ByVal t As String) As Double
    Dim distance As Long
    Dim maxLen As Long
    
    If Len(s) = 0 And Len(t) = 0 Then
        SimilarityPercentage = 1
        Exit Function
    End If
    
    maxLen = Application.Max(Len(s), Len(t))
    distance = LevenshteinDistance(s, t)
    
    SimilarityPercentage = 1 - (distance / maxLen)
End Function
' ===============================
' FUNCIÓN LEVENSHTEIN GLOBAL
' ===============================
Public Function Levenshtein(s1 As String, s2 As String) As Long
    Dim i As Long, j As Long, cost As Long
    Dim d() As Long
    ReDim d(0 To Len(s1), 0 To Len(s2))

    For i = 0 To Len(s1)
        d(i, 0) = i
    Next i
    For j = 0 To Len(s2)
        d(0, j) = j
    Next j

    For i = 1 To Len(s1)
        For j = 1 To Len(s2)
            cost = Abs(StrComp(Mid$(s1, i, 1), Mid$(s2, j, 1), vbTextCompare))
            d(i, j) = Application.Min( _
                d(i - 1, j) + 1, _
                d(i, j - 1) + 1, _
                d(i - 1, j - 1) + cost)
        Next j
    Next i

    Levenshtein = d(Len(s1), Len(s2))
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
