Attribute VB_Name = "ModVentas"
Option Explicit

'============================================================
' MÓDULO: modVentas
' Responsabilidad: Lógica de ventas, carrito, precios y exportación
'============================================================


Public Function GenerarNumeroVenta() As String

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long

    Dim valor As String
    Dim numero As Long
    Dim maximoNumero As Long

    Set ws = ThisWorkbook.Worksheets("Ventas")

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    maximoNumero = 0

    ' Recorrer todos los registros de ventas.
    ' Ignorar divisores y registros que no sean números de venta.

    For i = 2 To ultimaFila

        valor = UCase$(Trim$(CStr(ws.Cells(i, "A").Value)))

        If Len(valor) > 1 Then

            If Left$(valor, 1) = "V" Then

                If IsNumeric(Mid$(valor, 2)) Then

                    numero = CLng(Mid$(valor, 2))

                    If numero > maximoNumero Then
                        maximoNumero = numero
                    End If

                End If

            End If

        End If

    Next i

    ' Generar el siguiente consecutivo.

    GenerarNumeroVenta = "V" & Format$(maximoNumero + 1, "0000")

End Function


Public Function ObtenerPrecioProducto(ByVal descripcion As String, ByVal esMayorista As Boolean) As Double
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    
    Set ws = ThisWorkbook.Worksheets("Inventario")
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To ultimaFila
        If StrComp(Trim(ws.Cells(i, "A").Value), Trim(descripcion), vbTextCompare) = 0 Then
            If esMayorista Then
                ObtenerPrecioProducto = CDbl(ws.Cells(i, "D").Value) ' Precio_Mayorista
            Else
                ObtenerPrecioProducto = CDbl(ws.Cells(i, "C").Value) ' Precio_Detalle
            End If
            Exit Function
        End If
    Next i
    
    ObtenerPrecioProducto = 0
End Function

Public Sub ActualizarExistenciasVenta(ByVal descripcion As String, ByVal cantidadVendida As Long)
    Dim fila As Long
    Dim existenciasActuales As Long
    Dim nuevasExistencias As Long
    
    fila = ObtenerFilaProducto(descripcion)
    If fila = 0 Then Exit Sub
    
    existenciasActuales = CLng(ThisWorkbook.Worksheets("Inventario").Cells(fila, "B").Value)
    nuevasExistencias = existenciasActuales - cantidadVendida
    
    ThisWorkbook.Worksheets("Inventario").Cells(fila, "B").Value = nuevasExistencias
    Call ActualizarEstadoProducto(fila)
End Sub

Public Sub ActualizarCajaDiaria(ByVal fecha As Date, ByVal montoEfectivo As Double)
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim filaEncontrada As Long
    Dim saldoIni As Double
    
    Set ws = ThisWorkbook.Worksheets("Caja Diaria")
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    filaEncontrada = 0
    
    For i = 2 To ultimaFila
        If CDate(ws.Cells(i, "A").Value) = fecha Then
            filaEncontrada = i
            Exit For
        End If
    Next i
    
    If filaEncontrada = 0 Then
        ' Día nuevo: la fila queda justo debajo del divisor (o de la última fila).
        ' Si el cierre de caja dejó un saldo inicial en B, se conserva.
        filaEncontrada = ultimaFila + 1
        saldoIni = 0
        If Not IsEmpty(ws.Cells(filaEncontrada, "B").Value) Then
            If IsNumeric(ws.Cells(filaEncontrada, "B").Value) Then
                saldoIni = CDbl(ws.Cells(filaEncontrada, "B").Value)
            End If
        End If
        
        ws.Cells(filaEncontrada, "A").Value = fecha
        ws.Cells(filaEncontrada, "B").Value = saldoIni
        ws.Cells(filaEncontrada, "C").Value = montoEfectivo
        ws.Cells(filaEncontrada, "D").Value = 0
        ws.Cells(filaEncontrada, "E").Value = 0
        ws.Cells(filaEncontrada, "F").Value = saldoIni + montoEfectivo
    Else
        ws.Cells(filaEncontrada, "C").Value = CDbl(ws.Cells(filaEncontrada, "C").Value) + montoEfectivo
        ws.Cells(filaEncontrada, "F").Value = CDbl(ws.Cells(filaEncontrada, "B").Value) + _
                                               CDbl(ws.Cells(filaEncontrada, "C").Value) - _
                                               CDbl(ws.Cells(filaEncontrada, "D").Value) - _
                                               CDbl(ws.Cells(filaEncontrada, "E").Value)
    End If
End Sub

Public Sub ActualizarResumenDiario(ByVal fecha As Date, _
                                   ByVal totalVenta As Double, _
                                   ByVal TotalRebajas As Double, _
                                   ByVal esEfectivo As Boolean, _
                                   ByVal Unidades As Long, _
                                   ByVal productoMasVendido As String, _
                                   ByVal cantidadMasVendida As Long)
    
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim filaEncontrada As Long
    
    Set ws = ThisWorkbook.Worksheets("Resumen Diario")
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    filaEncontrada = 0
    
    For i = 2 To ultimaFila
        If CDate(ws.Cells(i, "A").Value) = fecha Then
            filaEncontrada = i
            Exit For
        End If
    Next i
    
    If filaEncontrada = 0 Then
        filaEncontrada = ultimaFila + 1
        With ws
            .Cells(filaEncontrada, "A").Value = fecha
            .Cells(filaEncontrada, "B").Value = totalVenta
            .Cells(filaEncontrada, "C").Value = IIf(esEfectivo, totalVenta, 0)
            .Cells(filaEncontrada, "D").Value = IIf(esEfectivo, 0, totalVenta)
            .Cells(filaEncontrada, "E").Value = TotalRebajas
            .Cells(filaEncontrada, "F").Value = Unidades
            .Cells(filaEncontrada, "G").Value = productoMasVendido
            .Cells(filaEncontrada, "H").Value = cantidadMasVendida
            .Cells(filaEncontrada, "I").Value = 0
            .Cells(filaEncontrada, "J").Value = 0
            .Cells(filaEncontrada, "K").Value = 0
            .Cells(filaEncontrada, "L").Value = 0
            .Cells(filaEncontrada, "M").Value = 1
        End With
    Else
        With ws
            .Cells(filaEncontrada, "B").Value = CDbl(.Cells(filaEncontrada, "B").Value) + totalVenta
            If esEfectivo Then
                .Cells(filaEncontrada, "C").Value = CDbl(.Cells(filaEncontrada, "C").Value) + totalVenta
            Else
                .Cells(filaEncontrada, "D").Value = CDbl(.Cells(filaEncontrada, "D").Value) + totalVenta
            End If
            .Cells(filaEncontrada, "E").Value = CDbl(.Cells(filaEncontrada, "E").Value) + TotalRebajas
            .Cells(filaEncontrada, "F").Value = CLng(.Cells(filaEncontrada, "F").Value) + Unidades
            .Cells(filaEncontrada, "M").Value = CLng(.Cells(filaEncontrada, "M").Value) + 1
            
            If cantidadMasVendida > CLng(.Cells(filaEncontrada, "H").Value) Then
                .Cells(filaEncontrada, "G").Value = productoMasVendido
                .Cells(filaEncontrada, "H").Value = cantidadMasVendida
            End If
        End With
    End If
End Sub


