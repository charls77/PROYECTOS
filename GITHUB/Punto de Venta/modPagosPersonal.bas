Attribute VB_Name = "modPagosPersonal"
Option Explicit

'============================================================
' MÓDULO: modPagosPersonal  (MÓDULO ESTÁNDAR)
'============================================================

Public Function GenerarNumeroPagoPersonal() As String
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim ultimoNumero As Long
    Dim nuevoNumero As Long
    Dim texto As String
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Pagos Personal")
    On Error GoTo 0
    
    If ws Is Nothing Then
        GenerarNumeroPagoPersonal = "P0001"
        Exit Function
    End If
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If ultimaFila < 2 Then
        nuevoNumero = 1
    Else
        texto = Trim(CStr(ws.Cells(ultimaFila, "A").Value))
        On Error Resume Next
        If Left(texto, 1) = "P" Or Left(texto, 1) = "p" Then
            ultimoNumero = CLng(Mid(texto, 2))
        Else
            ultimoNumero = 0
        End If
        If Err.Number <> 0 Then ultimoNumero = 0
        On Error GoTo 0
        nuevoNumero = ultimoNumero + 1
    End If
    
    GenerarNumeroPagoPersonal = "P" & Format(nuevoNumero, "0000")
End Function

Public Sub ActualizarCajaPorPagoPersonal(ByVal fecha As Date, ByVal monto As Double, ByVal esEfectivo As Boolean)
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim filaEncontrada As Long
    
    If Not esEfectivo Then Exit Sub
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Caja Diaria")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    filaEncontrada = 0
    
    For i = 2 To ultimaFila
        If IsDate(ws.Cells(i, "A").Value) Then
            If CDate(ws.Cells(i, "A").Value) = fecha Then
                filaEncontrada = i
                Exit For
            End If
        End If
    Next i
    
    If filaEncontrada = 0 Then
        filaEncontrada = ultimaFila + 1
        If filaEncontrada < 2 Then filaEncontrada = 2
        With ws
            .Cells(filaEncontrada, "A").Value = fecha
            .Cells(filaEncontrada, "B").Value = 0
            .Cells(filaEncontrada, "C").Value = 0
            .Cells(filaEncontrada, "D").Value = monto
            .Cells(filaEncontrada, "E").Value = 0
            .Cells(filaEncontrada, "F").Value = -monto
        End With
    Else
        With ws
            .Cells(filaEncontrada, "D").Value = CDbl(Val(.Cells(filaEncontrada, "D").Value)) + monto
            .Cells(filaEncontrada, "F").Value = CDbl(Val(.Cells(filaEncontrada, "B").Value)) + _
                                                 CDbl(Val(.Cells(filaEncontrada, "C").Value)) - _
                                                 CDbl(Val(.Cells(filaEncontrada, "D").Value)) - _
                                                 CDbl(Val(.Cells(filaEncontrada, "E").Value))
        End With
    End If
End Sub

Public Sub ActualizarResumenDiarioPagoPersonal(ByVal fecha As Date, ByVal monto As Double)
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim filaEncontrada As Long
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Resumen Diario")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    filaEncontrada = 0
    
    For i = 2 To ultimaFila
        If IsDate(ws.Cells(i, "A").Value) Then
            If CDate(ws.Cells(i, "A").Value) = fecha Then
                filaEncontrada = i
                Exit For
            End If
        End If
    Next i
    
    If filaEncontrada = 0 Then
        filaEncontrada = ultimaFila + 1
        If filaEncontrada < 2 Then filaEncontrada = 2
        ws.Cells(filaEncontrada, "A").Value = fecha
        ws.Cells(filaEncontrada, "N").Value = monto
    Else
        On Error Resume Next
        ws.Cells(filaEncontrada, "N").Value = CDbl(Val(ws.Cells(filaEncontrada, "N").Value)) + monto
        If Err.Number <> 0 Then
            ws.Cells(filaEncontrada, "N").Value = monto
        End If
        On Error GoTo 0
    End If
End Sub

