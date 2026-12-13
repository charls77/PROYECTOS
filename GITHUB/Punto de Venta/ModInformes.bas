Attribute VB_Name = "ModInformes"
Option Explicit

'============================================================
' MÓDULO: modInformes
' Periodicidad: Diario / Semanal / Quincenal / Mensual / Anual
' txtFechaInforme = INICIO  ?  fin = inicio + duración del periodo
'
' Pagos Personal: A Numero, B Fecha, C Hora, D Empleado,
'   E Concepto, F Periodo, G Metodo_Pago, H Importe
'============================================================

Public Type TipoTotalesPeriodo
    totalVentas As Double
    ventasEfectivo As Double
    VentasPOS As Double
    TotalRebajas As Double
    Unidades As Long
    ProductoTop As String
    CantTop As Long
    TotalEgresos As Double
    TotalDepositos As Double
    TotalPersonal As Double
    CantVentas As Long
    capital As Double
    ganancia As Double
    VentasSinCosto As Double
End Type

'------------------------------------------------------------
' Convierte fechas sin depender de la configuración regional.
' Acepta fechas reales de Excel y texto dd/mm/aaaa o dd-mm-aaaa.
'------------------------------------------------------------
Public Function IntentarConvertirFechaDMY(ByVal valor As Variant, ByRef fechaResultado As Date) As Boolean
    Dim texto As String
    Dim partes As Variant
    Dim dia As Long, mes As Long, anio As Long
    Dim fechaAux As Date

    On Error GoTo FechaInvalida
    If IsError(valor) Or IsEmpty(valor) Then Exit Function

    ' Las fechas reales de Excel llegan como número/Date; no reinterpretarlas.
    If VarType(valor) = vbDate Then
        fechaResultado = DateValue(CDate(valor))
        IntentarConvertirFechaDMY = True
        Exit Function
    End If

    If IsNumeric(valor) And VarType(valor) <> vbString Then
        If CDbl(valor) > 0 Then
            fechaResultado = DateValue(CDate(CDbl(valor)))
            IntentarConvertirFechaDMY = True
        End If
        Exit Function
    End If

    texto = Trim$(CStr(valor))
    If Len(texto) = 0 Then Exit Function
    texto = Replace(texto, "-", "/")
    texto = Replace(texto, ".", "/")
    partes = Split(texto, "/")

    If UBound(partes) <> 2 Then Exit Function
    If Not IsNumeric(partes(0)) Or Not IsNumeric(partes(1)) Or Not IsNumeric(partes(2)) Then Exit Function

    ' ISO yyyy/mm/dd se admite expresamente; los demás formatos son dd/mm/yyyy.
    If Len(Trim$(CStr(partes(0)))) = 4 Then
        anio = CLng(partes(0)): mes = CLng(partes(1)): dia = CLng(partes(2))
    Else
        dia = CLng(partes(0)): mes = CLng(partes(1)): anio = CLng(partes(2))
    End If

    If anio < 100 Then anio = IIf(anio < 30, 2000 + anio, 1900 + anio)
    If anio < 1900 Or anio > 9999 Then Exit Function
    If mes < 1 Or mes > 12 Or dia < 1 Or dia > 31 Then Exit Function

    fechaAux = DateSerial(anio, mes, dia)
    ' DateSerial normaliza fechas imposibles; se rechaza esa normalización.
    If Day(fechaAux) <> dia Or Month(fechaAux) <> mes Or Year(fechaAux) <> anio Then Exit Function

    fechaResultado = fechaAux
    IntentarConvertirFechaDMY = True
    Exit Function

FechaInvalida:
    IntentarConvertirFechaDMY = False
End Function

'------------------------------------------------------------
' Rango: fechaRef = INICIO; fin según duración fija
' Diario    : 1 día
' Semanal   : 7 días  (ini .. ini+6)
' Quincenal : 14 días (ini .. ini+13)
' Mensual   : 1 mes   (ini .. DateAdd("m",1,ini)-1)
' Anual     : 1 año   (ini .. DateAdd("yyyy",1,ini)-1)
'------------------------------------------------------------
Public Sub ObtenerRangoPeriodo(ByVal fechaRef As Date, ByVal tipo As String, _
                               ByRef fIni As Date, ByRef fFin As Date)
    fIni = fechaRef
    
    Select Case tipo
        Case "Informe Diario"
            fFin = fechaRef
            
        Case "Informe Semanal"
            fFin = DateAdd("d", 6, fechaRef)
            
        Case "Informe Quincenal"
            fFin = DateAdd("d", 13, fechaRef)
            
        Case "Informe Mensual"
            fFin = DateAdd("d", -1, DateAdd("m", 1, fechaRef))
            
        Case "Informe Anual"
            fFin = DateAdd("d", -1, DateAdd("yyyy", 1, fechaRef))
            
        Case Else
            fFin = fechaRef
    End Select
    
    ' No proyectar más allá de hoy (opcional; comenta si quieres rangos futuros)
    ' If fFin > Date Then fFin = Date
End Sub

Public Function ExisteResumenEnRango(ByVal fIni As Date, ByVal fFin As Date) As Boolean
    Dim ws As Worksheet
    Dim i As Long, ultima As Long
    Dim f As Date
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Resumen Diario")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    
    ultima = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For i = 2 To ultima
        If IntentarConvertirFechaDMY(ws.Cells(i, "A").Value, f) Then
            If f >= fIni And f <= fFin Then
                ExisteResumenEnRango = True
                Exit Function
            End If
        End If
    Next i
End Function

Public Function AcumularResumenRango(ByVal fIni As Date, ByVal fFin As Date) As TipoTotalesPeriodo
    Dim ws As Worksheet
    Dim i As Long, ultima As Long
    Dim f As Date
    Dim t As TipoTotalesPeriodo
    Dim cant As Long
    Dim prod As String
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Resumen Diario")
    On Error GoTo 0
    If ws Is Nothing Then
        AcumularResumenRango = t
        Exit Function
    End If
    
    ultima = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    t.ProductoTop = ""
    t.CantTop = 0
    
    For i = 2 To ultima
        If IntentarConvertirFechaDMY(ws.Cells(i, "A").Value, f) Then
            If f >= fIni And f <= fFin Then
                t.totalVentas = t.totalVentas + CDbl(Val(ws.Cells(i, "B").Value))
                t.ventasEfectivo = t.ventasEfectivo + CDbl(Val(ws.Cells(i, "C").Value))
                t.VentasPOS = t.VentasPOS + CDbl(Val(ws.Cells(i, "D").Value))
                t.TotalRebajas = t.TotalRebajas + CDbl(Val(ws.Cells(i, "E").Value))
                t.Unidades = t.Unidades + CLng(Val(ws.Cells(i, "F").Value))
                t.CantVentas = t.CantVentas + CLng(Val(ws.Cells(i, "M").Value))
                t.capital = t.capital + CDbl(Val(ws.Cells(i, "O").Value))
                t.ganancia = t.ganancia + CDbl(Val(ws.Cells(i, "P").Value))
                t.VentasSinCosto = t.VentasSinCosto + CDbl(Val(ws.Cells(i, "Q").Value))
                
                cant = CLng(Val(ws.Cells(i, "H").Value))
                prod = CStr(ws.Cells(i, "G").Value)
                If cant > t.CantTop Then
                    t.CantTop = cant
                    t.ProductoTop = prod
                End If
            End If
        End If
    Next i
    
    ' Siempre desde hojas de detalle (más fiable que columnas I/J del resumen)
    t.TotalEgresos = SumarEgresosRango(fIni, fFin)
    t.TotalDepositos = SumarDepositosRango(fIni, fFin)
    t.TotalPersonal = SumarPersonalRango(fIni, fFin)
    
    AcumularResumenRango = t
End Function

Public Function SumarEgresosRango(ByVal fIni As Date, ByVal fFin As Date) As Double
    Dim ws As Worksheet
    Dim i As Long, ultima As Long
    Dim f As Date
    Dim total As Double
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Egresos")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    
    ultima = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For i = 2 To ultima
        If IntentarConvertirFechaDMY(ws.Cells(i, "B").Value, f) Then
            If f >= fIni And f <= fFin Then
                total = total + CDbl(Val(ws.Cells(i, "G").Value))
            End If
        End If
    Next i
    SumarEgresosRango = total
End Function

Public Function SumarDepositosRango(ByVal fIni As Date, ByVal fFin As Date) As Double
    Dim ws As Worksheet
    Dim i As Long, ultima As Long
    Dim f As Date
    Dim total As Double
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Depositos")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    
    ultima = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For i = 2 To ultima
        If IntentarConvertirFechaDMY(ws.Cells(i, "B").Value, f) Then
            If f >= fIni And f <= fFin Then
                total = total + CDbl(Val(ws.Cells(i, "F").Value))
            End If
        End If
    Next i
    SumarDepositosRango = total
End Function

Public Function SumarPersonalRango(ByVal fIni As Date, ByVal fFin As Date) As Double
    Dim ws As Worksheet
    Dim i As Long, ultima As Long
    Dim f As Date
    Dim total As Double
    
    Set ws = ObtenerHojaPagoPersonal()
    If ws Is Nothing Then Exit Function
    
    ultima = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For i = 2 To ultima
        If IntentarConvertirFechaDMY(ws.Cells(i, "B").Value, f) Then
            If f >= fIni And f <= fFin Then
                total = total + CDbl(Val(ws.Cells(i, "H").Value)) ' Importe = H
            End If
        End If
    Next i
    SumarPersonalRango = total
End Function

Public Function ExisteResumenDiario(ByVal fecha As Date) As Boolean
    ExisteResumenDiario = ExisteResumenEnRango(fecha, fecha)
End Function

Public Function ObtenerFilaResumen(ByVal fecha As Date) As Long
    Dim ws As Worksheet
    Dim i As Long, ultimaFila As Long
    Dim f As Date
    
    Set ws = ThisWorkbook.Worksheets("Resumen Diario")
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To ultimaFila
        If IntentarConvertirFechaDMY(ws.Cells(i, "A").Value, f) Then
            If f = DateValue(fecha) Then
                ObtenerFilaResumen = i
                Exit Function
            End If
        End If
    Next i
    ObtenerFilaResumen = 0
End Function

Public Function ObtenerSaldoFinalCaja(ByVal fecha As Date) As Double
    Dim ws As Worksheet
    Dim i As Long, ultimaFila As Long
    Dim f As Date
    
    ObtenerSaldoFinalCaja = 0
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Caja Diaria")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For i = 2 To ultimaFila
        If IntentarConvertirFechaDMY(ws.Cells(i, "A").Value, f) Then
            If f = DateValue(fecha) Then
                ObtenerSaldoFinalCaja = CDbl(Val(ws.Cells(i, "F").Value))
                Exit Function
            End If
        End If
    Next i
End Function

Private Function ObtenerTotalVentasDia(ByVal fecha As Date) As Double
    Dim t As TipoTotalesPeriodo
    t = AcumularResumenRango(fecha, fecha)
    ObtenerTotalVentasDia = t.totalVentas
End Function

Private Function ObtenerCapitalDia(ByVal fecha As Date) As Double
    Dim t As TipoTotalesPeriodo
    t = AcumularResumenRango(fecha, fecha)
    ObtenerCapitalDia = t.capital
End Function

Private Function ObtenerGananciaDia(ByVal fecha As Date) As Double
    Dim t As TipoTotalesPeriodo
    t = AcumularResumenRango(fecha, fecha)
    ObtenerGananciaDia = t.ganancia
End Function

Private Function ExisteHojaInforme(ByVal nombre As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nombre)
    On Error GoTo 0
    ExisteHojaInforme = Not ws Is Nothing
End Function

Private Function ValorCeldaNum(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsNumeric(v) Then ValorCeldaNum = CDbl(v)
End Function

Private Sub EstiloTituloSeccion(ByVal celda As Range)
    celda.Font.Bold = True
    celda.Font.Size = 12
End Sub

Private Sub EstiloEncabezadoTabla(ByVal rng As Range)
    rng.Font.Bold = True
    rng.Interior.color = RGB(44, 82, 130)
    rng.Font.color = RGB(255, 255, 255)
End Sub

Private Function ObtenerHojaPagoPersonal() As Worksheet
    Dim nombres As Variant
    Dim i As Long
    Dim ws As Worksheet
    
    nombres = Array("Pagos Personal", "Pago Personal", "Pagos_Personal", "Pago_Personal", "Personal")
    
    For i = LBound(nombres) To UBound(nombres)
        On Error Resume Next
        Set ws = Nothing
        Set ws = ThisWorkbook.Worksheets(CStr(nombres(i)))
        On Error GoTo 0
        If Not ws Is Nothing Then
            Set ObtenerHojaPagoPersonal = ws
            Exit Function
        End If
    Next i
End Function

Public Sub GenerarHojaInforme(ByVal fechaRef As Date, Optional ByVal tipoInforme As String = "Informe Diario")
    Dim wsInforme As Worksheet
    Dim wsDetalle As Worksheet
    Dim wsEgresos As Worksheet
    Dim wsDepositos As Worksheet
    Dim wsPersonal As Worksheet
    
    Dim fIni As Date, fFin As Date
    Dim t As TipoTotalesPeriodo
    Dim margen As Double
    Dim saldoFinal As Double
    
    Dim i As Long, c As Long
    Dim ultimaFilaAux As Long
    Dim filaSeccion As Long
    Dim filaIniEgresos As Long, filaFinEgresos As Long
    Dim filaIniDepositos As Long, filaFinDepositos As Long
    Dim filaIniPersonal As Long, filaFinPersonal As Long
    Dim filaIniProd As Long
    
    Dim totalEgresosDet As Double, totalDepositosDet As Double, totalPersonalDet As Double
    Dim cantEgresos As Long, cantDepositos As Long, cantPersonal As Long, cantProductos As Long
    Dim importeFila As Double
    
    Dim cht As ChartObject
    Dim filaGrafico As Long, filaTabla As Long, filaDato As Long
    Dim anchoGrafico As Double
    Dim nPuntos As Long, p As Long
    Dim etiqueta As String
    Dim vVentas As Double, vCapital As Double, vGanancia As Double
    Dim fPunto As Date, fPuntoFin As Date
    Dim fechaRegistro As Date
    Dim tituloGraf As String
    Dim tm As TipoTotalesPeriodo
    
    If tipoInforme = "" Then tipoInforme = "Informe Diario"
    Call ObtenerRangoPeriodo(fechaRef, tipoInforme, fIni, fFin)
    
    If Not ExisteResumenEnRango(fIni, fFin) Then Exit Sub
    
    t = AcumularResumenRango(fIni, fFin)
    If t.totalVentas > 0 Then
        margen = t.ganancia / t.totalVentas
    Else
        margen = 0
    End If
    
    saldoFinal = ObtenerSaldoFinalCaja(fFin)
    
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets("Informe").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsInforme = ThisWorkbook.Worksheets.Add
    wsInforme.Name = "Informe"
    Set wsDetalle = ThisWorkbook.Worksheets("Detalle Ventas")
    
    With wsInforme
        .Range("A1").Value = UCase$(tipoInforme)
        .Range("A1").Font.Size = 16
        .Range("A1").Font.Bold = True
        
        .Range("A2").Value = "Desde: " & Format(fIni, "dd/mm/yyyy") & "    Hasta: " & Format(fFin, "dd/mm/yyyy")
        .Range("A3").Value = "Generado: " & Format(Now, "dd/mm/yyyy hh:mm")
        
        '===== RESUMEN (incluye egresos, depósitos y personal sumados) =====
        .Range("A5").Value = "RESUMEN GENERAL"
        .Range("B5").Value = "Valor"
        
        .Range("A6").Value = "Total Ventas:"
        .Range("B6").Value = t.totalVentas
        .Range("B6").NumberFormat = "#,##0"
        
        .Range("A7").Value = "Ventas Efectivo:"
        .Range("B7").Value = t.ventasEfectivo
        .Range("B7").NumberFormat = "#,##0"
        
        .Range("A8").Value = "Ventas POS:"
        .Range("B8").Value = t.VentasPOS
        .Range("B8").NumberFormat = "#,##0"
        
        .Range("A9").Value = "Total Rebajas:"
        .Range("B9").Value = t.TotalRebajas
        .Range("B9").NumberFormat = "#,##0"
        
        .Range("A10").Value = "Unidades Vendidas:"
        .Range("B10").Value = t.Unidades
        
        .Range("A11").Value = "Producto más vendido:"
        .Range("B11").Value = t.ProductoTop
        
        .Range("A12").Value = "Cantidad del más vendido:"
        .Range("B12").Value = t.CantTop
        
        .Range("A13").Value = "Total Egresos:"
        .Range("B13").Value = t.TotalEgresos
        .Range("B13").NumberFormat = "#,##0"
        
        .Range("A14").Value = "Total Depósitos:"
        .Range("B14").Value = t.TotalDepositos
        .Range("B14").NumberFormat = "#,##0"
        
        .Range("A15").Value = "Total Pago de Personal:"
        .Range("B15").Value = t.TotalPersonal
        .Range("B15").NumberFormat = "#,##0"
        
        .Range("A16").Value = "Cantidad de Ventas:"
        .Range("B16").Value = t.CantVentas
        
        .Range("A17").Value = "Saldo Final (caja al fin del periodo):"
        .Range("A17").Font.Bold = True
        .Range("B17").Value = saldoFinal
        .Range("B17").NumberFormat = "#,##0"
        .Range("B17").Font.Bold = True
        .Range("B17").Interior.color = RGB(198, 239, 206)
        
        .Range("A18").Value = "Capital recuperado:"
        .Range("B18").Value = t.capital
        .Range("B18").NumberFormat = "#,##0"
        
        .Range("A19").Value = "Ganancia bruta:"
        .Range("B19").Value = t.ganancia
        .Range("B19").NumberFormat = "#,##0"
        If t.ganancia < 0 Then .Range("B19").Font.color = RGB(192, 0, 0)
        
        .Range("A20").Value = "Margen sobre ventas:"
        .Range("B20").Value = margen
        .Range("B20").NumberFormat = "0.0%"
        
        .Range("A21").Value = "Ventas sin costo asignado:"
        .Range("B21").Value = t.VentasSinCosto
        .Range("B21").NumberFormat = "#,##0"
        
        .ListObjects.Add(xlSrcRange, .Range("A5:B21"), , xlYes).Name = "TablaResumenGeneral"
        .ListObjects("TablaResumenGeneral").TableStyle = "TableStyleMedium2"
        .Range("B5:B21").HorizontalAlignment = xlRight
        
        .Range("A23").Value = "Nota: Ganancia bruta = Total ventas - Capital recuperado (FIFO)."
        .Range("A23").Font.Italic = True
        .Range("A24").Value = "Egresos, depósitos y personal se suman de sus hojas en el rango del periodo."
        .Range("A24").Font.Italic = True
        
        filaSeccion = 26
        
        '===== EGRESOS =====
        .Cells(filaSeccion, "A").Value = "DETALLE DE EGRESOS"
        Call EstiloTituloSeccion(.Cells(filaSeccion, "A"))
        filaSeccion = filaSeccion + 1
        
        .Cells(filaSeccion, "A").Value = "Descripción"
        .Cells(filaSeccion, "B").Value = "Categoría"
        .Cells(filaSeccion, "C").Value = "Método"
        .Cells(filaSeccion, "D").Value = "N° Egreso"
        .Cells(filaSeccion, "E").Value = "Fecha"
        .Cells(filaSeccion, "F").Value = "Importe"
        Call EstiloEncabezadoTabla(.Range(.Cells(filaSeccion, "A"), .Cells(filaSeccion, "F")))
        filaSeccion = filaSeccion + 1
        filaIniEgresos = filaSeccion
        totalEgresosDet = 0
        cantEgresos = 0
        
        If ExisteHojaInforme("Egresos") Then
            Set wsEgresos = ThisWorkbook.Worksheets("Egresos")
            ultimaFilaAux = wsEgresos.Cells(wsEgresos.Rows.Count, "A").End(xlUp).Row
            For i = 2 To ultimaFilaAux
                If IntentarConvertirFechaDMY(wsEgresos.Cells(i, "B").Value, fechaRegistro) Then
                    If fechaRegistro >= fIni And fechaRegistro <= fFin Then
                        .Cells(filaSeccion, "A").Value = wsEgresos.Cells(i, "D").Value
                        .Cells(filaSeccion, "B").Value = wsEgresos.Cells(i, "E").Value
                        .Cells(filaSeccion, "C").Value = wsEgresos.Cells(i, "F").Value
                        .Cells(filaSeccion, "D").Value = wsEgresos.Cells(i, "A").Value
                        .Cells(filaSeccion, "E").NumberFormat = "dd/mm/yyyy"
                        .Cells(filaSeccion, "E").Value = fechaRegistro
                        .Cells(filaSeccion, "F").NumberFormat = "#,##0"
                        .Cells(filaSeccion, "F").Value = wsEgresos.Cells(i, "G").Value
                        totalEgresosDet = totalEgresosDet + CDbl(Val(wsEgresos.Cells(i, "G").Value))
                        cantEgresos = cantEgresos + 1
                        filaSeccion = filaSeccion + 1
                    End If
                End If
            Next i
        End If
        
        If cantEgresos = 0 Then
            .Cells(filaSeccion, "A").Value = "Sin egresos en el periodo"
            .Cells(filaSeccion, "A").Font.Italic = True
            filaSeccion = filaSeccion + 1
        End If
        filaFinEgresos = filaSeccion - 1
        
        .Cells(filaSeccion, "A").Value = "TOTAL EGRESOS"
        .Cells(filaSeccion, "F").NumberFormat = "#,##0"
        .Cells(filaSeccion, "F").Value = totalEgresosDet
        With .Range(.Cells(filaSeccion, "A"), .Cells(filaSeccion, "F"))
            .Font.Bold = True
            .Borders(xlEdgeTop).LineStyle = xlContinuous
            .Interior.color = RGB(221, 235, 247)
        End With
        filaSeccion = filaSeccion + 2
        
        '===== DEPÓSITOS =====
        .Cells(filaSeccion, "A").Value = "DETALLE DE DEPÓSITOS"
        Call EstiloTituloSeccion(.Cells(filaSeccion, "A"))
        filaSeccion = filaSeccion + 1
        
        .Cells(filaSeccion, "A").Value = "Banco"
        .Cells(filaSeccion, "B").Value = "Referencia"
        .Cells(filaSeccion, "C").Value = "N° Depósito"
        .Cells(filaSeccion, "D").Value = "Fecha"
        .Cells(filaSeccion, "E").Value = "Hora"
        .Cells(filaSeccion, "F").Value = "Importe"
        Call EstiloEncabezadoTabla(.Range(.Cells(filaSeccion, "A"), .Cells(filaSeccion, "F")))
        filaSeccion = filaSeccion + 1
        filaIniDepositos = filaSeccion
        totalDepositosDet = 0
        cantDepositos = 0
        
        If ExisteHojaInforme("Depositos") Then
            Set wsDepositos = ThisWorkbook.Worksheets("Depositos")
            ultimaFilaAux = wsDepositos.Cells(wsDepositos.Rows.Count, "A").End(xlUp).Row
            For i = 2 To ultimaFilaAux
                If IntentarConvertirFechaDMY(wsDepositos.Cells(i, "B").Value, fechaRegistro) Then
                    If fechaRegistro >= fIni And fechaRegistro <= fFin Then
                        .Cells(filaSeccion, "A").Value = wsDepositos.Cells(i, "D").Value
                        .Cells(filaSeccion, "B").NumberFormat = "@"
                        .Cells(filaSeccion, "B").Value = CStr(wsDepositos.Cells(i, "E").Value)
                        .Cells(filaSeccion, "C").Value = wsDepositos.Cells(i, "A").Value
                        .Cells(filaSeccion, "D").NumberFormat = "dd/mm/yyyy"
                        .Cells(filaSeccion, "D").Value = fechaRegistro
                        .Cells(filaSeccion, "E").NumberFormat = "hh:mm"
                        .Cells(filaSeccion, "E").Value = wsDepositos.Cells(i, "C").Value
                        .Cells(filaSeccion, "F").NumberFormat = "#,##0"
                        .Cells(filaSeccion, "F").Value = wsDepositos.Cells(i, "F").Value
                        totalDepositosDet = totalDepositosDet + CDbl(Val(wsDepositos.Cells(i, "F").Value))
                        cantDepositos = cantDepositos + 1
                        filaSeccion = filaSeccion + 1
                    End If
                End If
            Next i
        End If
        
        If cantDepositos = 0 Then
            .Cells(filaSeccion, "A").Value = "Sin depósitos en el periodo"
            .Cells(filaSeccion, "A").Font.Italic = True
            filaSeccion = filaSeccion + 1
        End If
        filaFinDepositos = filaSeccion - 1
        
        .Cells(filaSeccion, "A").Value = "TOTAL DEPÓSITOS"
        .Cells(filaSeccion, "F").NumberFormat = "#,##0"
        .Cells(filaSeccion, "F").Value = totalDepositosDet
        With .Range(.Cells(filaSeccion, "A"), .Cells(filaSeccion, "F"))
            .Font.Bold = True
            .Borders(xlEdgeTop).LineStyle = xlContinuous
            .Interior.color = RGB(221, 235, 247)
        End With
        filaSeccion = filaSeccion + 2
        
        '===== PERSONAL (Importe = H) =====
        .Cells(filaSeccion, "A").Value = "DETALLE DE PAGO DE PERSONAL"
        Call EstiloTituloSeccion(.Cells(filaSeccion, "A"))
        filaSeccion = filaSeccion + 1
        
        .Cells(filaSeccion, "A").Value = "Empleado"
        .Cells(filaSeccion, "B").Value = "Concepto"
        .Cells(filaSeccion, "C").Value = "Periodo"
        .Cells(filaSeccion, "D").Value = "Método de pago"
        .Cells(filaSeccion, "E").Value = "N° Pago"
        .Cells(filaSeccion, "F").Value = "Fecha"
        .Cells(filaSeccion, "G").Value = "Importe"
        Call EstiloEncabezadoTabla(.Range(.Cells(filaSeccion, "A"), .Cells(filaSeccion, "G")))
        filaSeccion = filaSeccion + 1
        filaIniPersonal = filaSeccion
        totalPersonalDet = 0
        cantPersonal = 0
        
        Set wsPersonal = ObtenerHojaPagoPersonal()
        If Not wsPersonal Is Nothing Then
            ultimaFilaAux = wsPersonal.Cells(wsPersonal.Rows.Count, "A").End(xlUp).Row
            For i = 2 To ultimaFilaAux
                If IntentarConvertirFechaDMY(wsPersonal.Cells(i, "B").Value, fechaRegistro) Then
                    If fechaRegistro >= fIni And fechaRegistro <= fFin Then
                        .Cells(filaSeccion, "A").Value = wsPersonal.Cells(i, "D").Value
                        .Cells(filaSeccion, "B").Value = wsPersonal.Cells(i, "E").Value
                        .Cells(filaSeccion, "C").Value = wsPersonal.Cells(i, "F").Value
                        .Cells(filaSeccion, "D").Value = wsPersonal.Cells(i, "G").Value
                        .Cells(filaSeccion, "E").Value = wsPersonal.Cells(i, "A").Value
                        .Cells(filaSeccion, "F").NumberFormat = "dd/mm/yyyy"
                        .Cells(filaSeccion, "F").Value = fechaRegistro
                        importeFila = ValorCeldaNum(wsPersonal.Cells(i, "H").Value)
                        .Cells(filaSeccion, "G").NumberFormat = "#,##0"
                        .Cells(filaSeccion, "G").Value = importeFila
                        totalPersonalDet = totalPersonalDet + importeFila
                        cantPersonal = cantPersonal + 1
                        filaSeccion = filaSeccion + 1
                    End If
                End If
            Next i
        End If
        
        If cantPersonal = 0 Then
            .Cells(filaSeccion, "A").Value = "Sin pagos de personal en el periodo"
            .Cells(filaSeccion, "A").Font.Italic = True
            filaSeccion = filaSeccion + 1
        End If
        filaFinPersonal = filaSeccion - 1
        
        .Cells(filaSeccion, "A").Value = "TOTAL PAGO DE PERSONAL"
        .Cells(filaSeccion, "G").NumberFormat = "#,##0"
        .Cells(filaSeccion, "G").Value = totalPersonalDet
        With .Range(.Cells(filaSeccion, "A"), .Cells(filaSeccion, "G"))
            .Font.Bold = True
            .Borders(xlEdgeTop).LineStyle = xlContinuous
            .Interior.color = RGB(221, 235, 247)
        End With
        filaSeccion = filaSeccion + 2
        
        '===== GRÁFICA =====
        Select Case tipoInforme
            Case "Informe Anual"
                nPuntos = 12
                tituloGraf = "Ventas por mes del periodo anual"
            Case "Informe Mensual"
                nPuntos = 4
                tituloGraf = "Ventas por semana del periodo mensual"
            Case "Informe Quincenal"
                nPuntos = 14
                tituloGraf = "Ventas diarias del periodo quincenal"
            Case "Informe Semanal"
                nPuntos = 7
                tituloGraf = "Ventas diarias del periodo semanal"
            Case Else
                nPuntos = 7
                tituloGraf = "Ventas últimos 7 días hasta " & Format(fFin, "dd/mm/yyyy")
        End Select
        
        filaGrafico = filaSeccion
        anchoGrafico = .Range("A1:H1").Width
        
        Set cht = .ChartObjects.Add( _
            Left:=.Range("A" & filaGrafico).Left, _
            Top:=.Range("A" & filaGrafico).Top, _
            Width:=anchoGrafico, _
            Height:=230)
        
        filaTabla = cht.BottomRightCell.Row + 2
        
        .Cells(filaTabla, "A").Value = "Periodo"
        .Cells(filaTabla, "B").Value = "Total Venta"
        .Cells(filaTabla, "C").Value = "Capital"
        .Cells(filaTabla, "D").Value = "Ganancia"
        Call EstiloEncabezadoTabla(.Range(.Cells(filaTabla, "A"), .Cells(filaTabla, "D")))
        
        filaDato = filaTabla + 1
        
        For p = 0 To nPuntos - 1
            Select Case tipoInforme
                Case "Informe Anual"
                    fPunto = DateAdd("m", p, fIni)
                    fPuntoFin = DateAdd("d", -1, DateAdd("m", 1, fPunto))
                    If fPuntoFin > fFin Then fPuntoFin = fFin
                    If fPunto > fFin Then
                        etiqueta = ""
                        vVentas = 0: vCapital = 0: vGanancia = 0
                    Else
                        etiqueta = MesEnEspanol(Month(fPunto)) & " " & CStr(Year(fPunto))
                        tm = AcumularResumenRango(fPunto, fPuntoFin)
                        vVentas = tm.totalVentas
                        vCapital = tm.capital
                        vGanancia = tm.ganancia
                    End If
                    
                Case "Informe Mensual"
                    fPunto = DateAdd("d", 7 * p, fIni)
                    fPuntoFin = DateAdd("d", 6, fPunto)
                    If fPuntoFin > fFin Then fPuntoFin = fFin
                    If fPunto > fFin Then
                        etiqueta = ""
                        vVentas = 0: vCapital = 0: vGanancia = 0
                    Else
                        etiqueta = Format$(Day(fPunto), "00") & "/" & Format$(Month(fPunto), "00") & "–" & Format$(Day(fPuntoFin), "00") & "/" & Format$(Month(fPuntoFin), "00")
                        tm = AcumularResumenRango(fPunto, fPuntoFin)
                        vVentas = tm.totalVentas
                        vCapital = tm.capital
                        vGanancia = tm.ganancia
                    End If
                    
                Case Else
                    fPunto = DateAdd("d", p, fIni)
                    If fPunto > fFin Then
                        etiqueta = ""
                        vVentas = 0: vCapital = 0: vGanancia = 0
                    Else
                        etiqueta = Format(fPunto, "dd/mm/yyyy")
                        vVentas = ObtenerTotalVentasDia(fPunto)
                        vCapital = ObtenerCapitalDia(fPunto)
                        vGanancia = ObtenerGananciaDia(fPunto)
                    End If
            End Select
            
            If tipoInforme = "Informe Anual" Or tipoInforme = "Informe Mensual" Then
                .Cells(filaDato, "A").NumberFormat = "@"
                .Cells(filaDato, "A").Value = etiqueta
            ElseIf etiqueta <> "" Then
                .Cells(filaDato, "A").Value = fPunto
                .Cells(filaDato, "A").NumberFormat = "dd/mm/yyyy"
            Else
                .Cells(filaDato, "A").ClearContents
            End If
            .Cells(filaDato, "B").Value = vVentas
            .Cells(filaDato, "B").NumberFormat = "#,##0"
            .Cells(filaDato, "C").Value = vCapital
            .Cells(filaDato, "C").NumberFormat = "#,##0"
            .Cells(filaDato, "D").Value = vGanancia
            .Cells(filaDato, "D").NumberFormat = "#,##0"
            filaDato = filaDato + 1
        Next p
        
        With .Range(.Cells(filaTabla, "A"), .Cells(filaTabla + nPuntos, "D"))
            .Borders.LineStyle = xlContinuous
            .Borders.color = RGB(166, 166, 166)
        End With
        
        With cht.Chart
            Do While .SeriesCollection.Count > 0
                .SeriesCollection(1).Delete
            Loop
            .ChartType = xlColumnClustered
            With .SeriesCollection.NewSeries
                .Name = "Total ventas"
                .Values = wsInforme.Range(wsInforme.Cells(filaTabla + 1, "B"), wsInforme.Cells(filaTabla + nPuntos, "B"))
                .XValues = wsInforme.Range(wsInforme.Cells(filaTabla + 1, "A"), wsInforme.Cells(filaTabla + nPuntos, "A"))
            End With
            .HasTitle = True
            .ChartTitle.Text = tituloGraf
            .HasLegend = False
            .Axes(xlValue).HasTitle = True
            .Axes(xlValue).AxisTitle.Text = "Total ventas"
            .Axes(xlCategory).CategoryType = xlCategoryScale
            .Axes(xlCategory).TickLabels.Orientation = xlUpward
            If tipoInforme <> "Informe Anual" And tipoInforme <> "Informe Mensual" Then
                .Axes(xlCategory).TickLabels.NumberFormat = "dd/mm/yyyy"
            End If
        End With
        
        filaSeccion = filaTabla + nPuntos + 2
        
        '===== PRODUCTOS AL FINAL =====
        .Cells(filaSeccion, "A").Value = "DETALLE DE PRODUCTOS VENDIDOS"
        Call EstiloTituloSeccion(.Cells(filaSeccion, "A"))
        filaSeccion = filaSeccion + 1
        
        .Cells(filaSeccion, "A").Value = "Producto"
        .Cells(filaSeccion, "B").Value = "Tipo"
        .Cells(filaSeccion, "C").Value = "Precio Orig."
        .Cells(filaSeccion, "D").Value = "Rebaja"
        .Cells(filaSeccion, "E").Value = "Cantidad"
        .Cells(filaSeccion, "F").Value = "Total"
        .Cells(filaSeccion, "G").Value = "Capital"
        .Cells(filaSeccion, "H").Value = "Ganancia"
        Call EstiloEncabezadoTabla(.Range(.Cells(filaSeccion, "A"), .Cells(filaSeccion, "H")))
        filaSeccion = filaSeccion + 1
        filaIniProd = filaSeccion
        cantProductos = 0
        
        ultimaFilaAux = wsDetalle.Cells(wsDetalle.Rows.Count, "A").End(xlUp).Row
        For i = 2 To ultimaFilaAux
            If IntentarConvertirFechaDMY(wsDetalle.Cells(i, "B").Value, fechaRegistro) Then
                If fechaRegistro >= fIni And fechaRegistro <= fFin Then
                    .Cells(filaSeccion, "A").Value = wsDetalle.Cells(i, "C").Value
                    .Cells(filaSeccion, "B").Value = wsDetalle.Cells(i, "D").Value
                    .Cells(filaSeccion, "C").Value = wsDetalle.Cells(i, "E").Value
                    .Cells(filaSeccion, "D").Value = wsDetalle.Cells(i, "F").Value
                    .Cells(filaSeccion, "E").Value = wsDetalle.Cells(i, "H").Value
                    .Cells(filaSeccion, "F").Value = wsDetalle.Cells(i, "K").Value
                    .Cells(filaSeccion, "G").Value = ValorCeldaNum(wsDetalle.Cells(i, "L").Value)
                    .Cells(filaSeccion, "H").Value = ValorCeldaNum(wsDetalle.Cells(i, "N").Value)
                    .Cells(filaSeccion, "C").NumberFormat = "#,##0"
                    .Cells(filaSeccion, "D").NumberFormat = "#,##0"
                    .Cells(filaSeccion, "F").NumberFormat = "#,##0"
                    .Cells(filaSeccion, "G").NumberFormat = "#,##0"
                    .Cells(filaSeccion, "H").NumberFormat = "#,##0"
                    cantProductos = cantProductos + 1
                    filaSeccion = filaSeccion + 1
                End If
            End If
        Next i
        
        If cantProductos = 0 Then
            .Cells(filaSeccion, "A").Value = "Sin productos vendidos en el periodo"
            .Cells(filaSeccion, "A").Font.Italic = True
            filaSeccion = filaSeccion + 1
        Else
            .ListObjects.Add(xlSrcRange, .Range(.Cells(filaIniProd - 1, "A"), .Cells(filaSeccion - 1, "H")), , xlYes).Name = "TablaProductosVendidos"
            .ListObjects("TablaProductosVendidos").TableStyle = "TableStyleMedium2"
        End If
        
        .Columns("A:H").AutoFit
        .Columns("A").ColumnWidth = 32
        For c = 2 To 8
            If .Columns(c).ColumnWidth < 12 Then .Columns(c).ColumnWidth = 12
        Next c
        
        With .PageSetup
            .PrintArea = "$A$1:$H$" & filaSeccion
            .Orientation = xlPortrait
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = False
            .CenterHorizontally = True
            .LeftMargin = Application.InchesToPoints(0.5)
            .RightMargin = Application.InchesToPoints(0.5)
            .TopMargin = Application.InchesToPoints(0.5)
            .BottomMargin = Application.InchesToPoints(0.5)
        End With
        
        .Range("A1").Select
    End With
End Sub

Private Function MesEnEspanol(ByVal numeroMes As Long) As String
    Dim meses As Variant
    meses = Array("enero", "febrero", "marzo", "abril", "mayo", "junio", _
                  "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre")
    If numeroMes >= 1 And numeroMes <= 12 Then MesEnEspanol = meses(numeroMes - 1)
End Function

Public Function FechaEnLetras(ByVal fecha As Date) As String
    Dim dias As Variant
    Dim meses As Variant
    
    dias = Array("", "primero", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", _
                 "nueve", "diez", "once", "doce", "trece", "catorce", "quince", "dieciséis", _
                 "diecisiete", "dieciocho", "diecinueve", "veinte", "veintiuno", "veintidós", _
                 "veintitrés", "veinticuatro", "veinticinco", "veintiséis", "veintisiete", _
                 "veintiocho", "veintinueve", "treinta", "treinta y uno")
    
    meses = Array("", "enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", _
                  "agosto", "septiembre", "octubre", "noviembre", "diciembre")
    
    FechaEnLetras = dias(Day(fecha)) & " de " & meses(Month(fecha)) & " " & Year(fecha)
End Function

Public Sub ExportarInformePDF(ByVal fechaRef As Date, Optional ByVal tipoInforme As String = "Informe Diario")
    Dim ruta As String
    Dim nombreArchivo As String
    Dim ws As Worksheet
    Dim fIni As Date, fFin As Date
    
    On Error GoTo ManejarError
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Informe")
    On Error GoTo ManejarError
    
    If ws Is Nothing Then
        MsgBox "No existe la hoja Informe. Genere el informe primero.", vbExclamation
        Exit Sub
    End If
    
    If tipoInforme = "" Then tipoInforme = "Informe Diario"
    Call ObtenerRangoPeriodo(fechaRef, tipoInforme, fIni, fFin)
    
    nombreArchivo = Replace(tipoInforme, " ", "") & "_" & Format(fIni, "ddmmyyyy") & "-" & Format(fFin, "ddmmyyyy") & ".pdf"
    
    If ThisWorkbook.Path = "" Then
        MsgBox "Guarde el libro en una carpeta antes de exportar a PDF.", vbExclamation
        Exit Sub
    End If
    
    ruta = ThisWorkbook.Path & "\" & nombreArchivo
    
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ruta, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    
    MsgBox "PDF exportado:" & vbCrLf & vbCrLf & ruta, vbInformation, "PDF generado"
    Exit Sub
    
ManejarError:
    MsgBox "Error al exportar el PDF:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "Error"
End Sub

