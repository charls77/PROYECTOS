Attribute VB_Name = "modCaja"
Option Explicit

'============================================================
' MÓDULO: modCaja
' Responsabilidad: Consultas y gestión de la Caja Diaria
'============================================================

Public Function BuscarRegistroCaja(ByVal fechaConsulta As Date) As Long
    ' Devuelve el número de fila si encuentra la fecha, o 0 si no existe
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    
    Set ws = ThisWorkbook.Worksheets("Caja Diaria")
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If ultimaFila < 2 Then
        BuscarRegistroCaja = 0
        Exit Function
    End If
    
    For i = 2 To ultimaFila
        If IsDate(ws.Cells(i, "A").Value) Then
            If CDate(ws.Cells(i, "A").Value) = fechaConsulta Then
                BuscarRegistroCaja = i
                Exit Function
            End If
        End If
    Next i
    
    BuscarRegistroCaja = 0
End Function

Public Sub ObtenerDatosCaja(ByVal fila As Long, _
                            ByRef saldoInicial As Double, _
                            ByRef ventasEfectivo As Double, _
                            ByRef egresosEfectivo As Double, _
                            ByRef depositos As Double, _
                            ByRef saldoFinal As Double)
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Caja Diaria")
    
    On Error Resume Next
    saldoInicial = CDbl(ws.Cells(fila, "B").Value)
    ventasEfectivo = CDbl(ws.Cells(fila, "C").Value)
    egresosEfectivo = CDbl(ws.Cells(fila, "D").Value)
    depositos = CDbl(ws.Cells(fila, "E").Value)
    saldoFinal = CDbl(ws.Cells(fila, "F").Value)
    On Error GoTo 0
End Sub


