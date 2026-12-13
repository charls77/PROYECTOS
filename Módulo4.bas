Attribute VB_Name = "Módulo4"
' ===============================
' FUNCIONES DE SIMILITUD DE TEXTO
' ===============================
Public Function LevenshteinDistance(ByVal s As String, ByVal t As String) As Integer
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


Public Function SimilarityPercentage(ByVal s As String, ByVal t As String) As Double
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


