Attribute VB_Name = "ModEgresos"
Option Explicit

'============================================================
' MÓDULO: modEgresos
' Responsabilidad: Registro de egresos y actualización de caja
'============================================================

Public Function GenerarNumeroEgreso() As String
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim ultimoNumero As Long
    Dim nuevoNumero As Long
    
    Set ws = ThisWorkbook.Worksheets("Egresos")
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If ultimaFila < 2 Then
        nuevoNumero = 1
    Else
        On Error Resume Next
        ultimoNumero = CLng(Mid(ws.Cells(ultimaFila, "A").Value, 2))
        If Err.Number <> 0 Then ultimoNumero = 0
        On Error GoTo 0
        nuevoNumero = ultimoNumero + 1
    End If
    
    GenerarNumeroEgreso = "E" & Format(nuevoNumero, "0000")
End Function

Public Sub ActualizarCajaPorEgreso(ByVal fecha As Date, _
                                   ByVal monto As Double, _
                                   ByVal esEfectivo As Boolean)

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim filaEncontrada As Long

    Dim saldoInicial As Double
    Dim ventasEfectivo As Double
    Dim egresos As Double
    Dim depositos As Double

    ' Los egresos que no son en efectivo no modifican la caja física.
    If Not esEfectivo Then Exit Sub

    Set ws = ThisWorkbook.Worksheets("Caja Diaria")

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    filaEncontrada = 0

    ' Buscar fecha.
    For i = 2 To ultimaFila

        If IsDate(ws.Cells(i, "A").Value) Then

            If CLng(CDate(ws.Cells(i, "A").Value)) = CLng(fecha) Then
                filaEncontrada = i
                Exit For
            End If

        End If

    Next i

    ' Crear registro si no existe.
    If filaEncontrada = 0 Then

        filaEncontrada = Application.Max(ultimaFila + 1, 2)

        ' Conservar el saldo inicial preparado por el cierre.
        If IsNumeric(ws.Cells(filaEncontrada, "B").Value) Then
            saldoInicial = CDbl(ws.Cells(filaEncontrada, "B").Value)
        Else
            saldoInicial = 0
        End If

        ws.Cells(filaEncontrada, "A").Value = fecha
        ws.Cells(filaEncontrada, "B").Value = saldoInicial

        ws.Cells(filaEncontrada, "C").Value = 0
        ws.Cells(filaEncontrada, "D").Value = 0
        ws.Cells(filaEncontrada, "E").Value = 0

    End If

    ' Recuperar valores actuales.
    saldoInicial = 0
    ventasEfectivo = 0
    egresos = 0
    depositos = 0

    If IsNumeric(ws.Cells(filaEncontrada, "B").Value) Then
        saldoInicial = CDbl(ws.Cells(filaEncontrada, "B").Value)
    End If

    If IsNumeric(ws.Cells(filaEncontrada, "C").Value) Then
        ventasEfectivo = CDbl(ws.Cells(filaEncontrada, "C").Value)
    End If

    If IsNumeric(ws.Cells(filaEncontrada, "D").Value) Then
        egresos = CDbl(ws.Cells(filaEncontrada, "D").Value)
    End If

    If IsNumeric(ws.Cells(filaEncontrada, "E").Value) Then
        depositos = CDbl(ws.Cells(filaEncontrada, "E").Value)
    End If

    ' Acumular egreso.
    egresos = egresos + monto

    ws.Cells(filaEncontrada, "D").Value = egresos

    ' Recalcular saldo final.
    ws.Cells(filaEncontrada, "F").Value = _
        saldoInicial + ventasEfectivo - egresos - depositos

    ws.Cells(filaEncontrada, "F").NumberFormat = "#,##0.00"

    ' Actualizar Resumen Diario.
    Call SincronizarSaldosResumenDiario(fecha)

End Sub

Public Sub ActualizarResumenDiarioEgreso(ByVal fecha As Date, _
                                         ByVal monto As Double)

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim filaEncontrada As Long

    Set ws = ThisWorkbook.Worksheets("Resumen Diario")

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    filaEncontrada = 0

    ' Buscar fecha.
    For i = 2 To ultimaFila

        If IsDate(ws.Cells(i, "A").Value) Then

            If CLng(CDate(ws.Cells(i, "A").Value)) = CLng(fecha) Then
                filaEncontrada = i
                Exit For
            End If

        End If

    Next i

    ' Crear registro si no existe.
    If filaEncontrada = 0 Then

        filaEncontrada = Application.Max(ultimaFila + 1, 2)

        With ws

            .Cells(filaEncontrada, "A").Value = fecha

            .Cells(filaEncontrada, "B").Value = 0
            .Cells(filaEncontrada, "C").Value = 0
            .Cells(filaEncontrada, "D").Value = 0
            .Cells(filaEncontrada, "E").Value = 0
            .Cells(filaEncontrada, "F").Value = 0

            .Cells(filaEncontrada, "G").Value = ""
            .Cells(filaEncontrada, "H").Value = 0

            .Cells(filaEncontrada, "I").Value = monto
            .Cells(filaEncontrada, "J").Value = 0

            .Cells(filaEncontrada, "K").Value = 0
            .Cells(filaEncontrada, "L").Value = 0
            .Cells(filaEncontrada, "M").Value = 0

        End With

    Else

        ws.Cells(filaEncontrada, "I").Value = _
            CDbl(Val(ws.Cells(filaEncontrada, "I").Value)) + monto

    End If

    ' Actualizar saldos desde Caja Diaria.
    Call SincronizarSaldosResumenDiario(fecha)

End Sub

