Attribute VB_Name = "modDepositos"
Option Explicit

'============================================================
' MÓDULO: modDepositos
' Responsabilidad: Registro de depósitos y actualización de caja
'============================================================


Public Function GenerarNumeroDeposito() As String

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long

    Dim valor As String
    Dim numero As Long
    Dim maximoNumero As Long

    Set ws = ThisWorkbook.Worksheets("Depositos")

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    maximoNumero = 0

    ' Buscar el consecutivo más alto.
    ' Ignorar filas divisorias y registros no válidos.

    For i = 2 To ultimaFila

        valor = UCase$(Trim$(CStr(ws.Cells(i, "A").Value)))

        If Len(valor) > 1 Then

            If Left$(valor, 1) = "D" Then

                If IsNumeric(Mid$(valor, 2)) Then

                    numero = CLng(Mid$(valor, 2))

                    If numero > maximoNumero Then
                        maximoNumero = numero
                    End If

                End If

            End If

        End If

    Next i

    GenerarNumeroDeposito = "D" & Format$(maximoNumero + 1, "0000")

End Function


Public Sub ActualizarCajaPorDeposito(ByVal fecha As Date, _
                                     ByVal monto As Double)

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim filaEncontrada As Long

    Dim saldoInicial As Double
    Dim ventasEfectivo As Double
    Dim egresos As Double
    Dim depositos As Double

    Set ws = ThisWorkbook.Worksheets("Caja Diaria")

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    filaEncontrada = 0

    ' Buscar la fecha sin intentar convertir los divisores de cierre.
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

        ' No sobrescribir el saldo inicial del cierre anterior.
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

    ' Acumular depósito.
    depositos = depositos + monto

    ws.Cells(filaEncontrada, "E").Value = depositos

    ' Recalcular saldo final.
    ws.Cells(filaEncontrada, "F").Value = _
        saldoInicial + ventasEfectivo - egresos - depositos

    ws.Cells(filaEncontrada, "F").NumberFormat = "#,##0.00"

    ' Actualizar Resumen Diario.
    Call SincronizarSaldosResumenDiario(fecha)

End Sub

Public Sub ActualizarResumenDiarioDeposito(ByVal fecha As Date, _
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

            .Cells(filaEncontrada, "I").Value = 0
            .Cells(filaEncontrada, "J").Value = monto

            .Cells(filaEncontrada, "K").Value = 0
            .Cells(filaEncontrada, "L").Value = 0
            .Cells(filaEncontrada, "M").Value = 0

        End With

    Else

        ws.Cells(filaEncontrada, "J").Value = _
            CDbl(Val(ws.Cells(filaEncontrada, "J").Value)) + monto

    End If

    ' Actualizar saldos desde Caja Diaria.
    Call SincronizarSaldosResumenDiario(fecha)

End Sub

