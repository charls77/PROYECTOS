Attribute VB_Name = "modConsultas"
Option Explicit

'============================================================
' MÓDULO: modConsultas
' Módulo ESTÁNDAR (Insertar > Módulo) — no dentro de un UserForm
'============================================================

Public g_RangoResaltado As Range

'------------------------------------------------------------
' Ventas por período (UserForm8)
'------------------------------------------------------------
'------------------------------------------------------------
' Ventas por período (UserForm8)
' Ventas: hoja Ventas | Capital y Ganancia: hoja Resumen Diario
'   (O = Capital_Recuperado, P = Ganancia_Bruta)
'------------------------------------------------------------
Public Sub CalcularVentasPorPeriodo(ByVal fechaDesde As Date, _
                                    ByVal fechaHasta As Date, _
                                    ByRef totalVentas As Double, _
                                    ByRef ventasEfectivo As Double, _
                                    ByRef VentasPOS As Double, _
                                    ByRef capitalRecuperado As Double, _
                                    ByRef gananciaBruta As Double)
    Dim ws As Worksheet
    Dim wsRes As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim fechaVenta As Long
    Dim importe As Double
    Dim metodo As String
    
    totalVentas = 0
    ventasEfectivo = 0
    VentasPOS = 0
    capitalRecuperado = 0
    gananciaBruta = 0
    
    '----- Ventas -----
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Ventas")
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "No se encontró la hoja Ventas.", vbExclamation, "Ventas por período"
        Exit Sub
    End If
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ultimaFila >= 2 Then
        For i = 2 To ultimaFila
            If IsDate(ws.Cells(i, "B").Value) Then
                fechaVenta = CLng(CDate(ws.Cells(i, "B").Value))
                
                If fechaVenta >= CLng(fechaDesde) And fechaVenta <= CLng(fechaHasta) Then
                    importe = 0
                    If IsNumeric(ws.Cells(i, "H").Value) Then importe = CDbl(ws.Cells(i, "H").Value)
                    
                    totalVentas = totalVentas + importe
                    
                    metodo = Trim(CStr(ws.Cells(i, "E").Value))
                    If StrComp(metodo, "Efectivo", vbTextCompare) = 0 Then
                        ventasEfectivo = ventasEfectivo + importe
                    ElseIf StrComp(metodo, "Terminal POS", vbTextCompare) = 0 Then
                        VentasPOS = VentasPOS + importe
                    End If
                End If
            End If
        Next i
    End If
    
    '----- Capital recuperado y ganancia (Resumen Diario) -----
    On Error Resume Next
    Set wsRes = ThisWorkbook.Worksheets("Resumen Diario")
    On Error GoTo 0
    If wsRes Is Nothing Then Exit Sub
    
    ultimaFila = wsRes.Cells(wsRes.Rows.Count, "A").End(xlUp).Row
    If ultimaFila < 2 Then Exit Sub
    
    For i = 2 To ultimaFila
        If IsDate(wsRes.Cells(i, "A").Value) Then
            fechaVenta = CLng(CDate(wsRes.Cells(i, "A").Value))
            
            If fechaVenta >= CLng(fechaDesde) And fechaVenta <= CLng(fechaHasta) Then
                If IsNumeric(wsRes.Cells(i, "O").Value) Then
                    capitalRecuperado = capitalRecuperado + CDbl(wsRes.Cells(i, "O").Value)
                End If
                If IsNumeric(wsRes.Cells(i, "P").Value) Then
                    gananciaBruta = gananciaBruta + CDbl(wsRes.Cells(i, "P").Value)
                End If
            End If
        End If
    Next i
End Sub

'------------------------------------------------------------
' Normalizar número de venta: 9 ? V0009 | V9 ? V0009 | V0009 ? V0009
'------------------------------------------------------------
Public Function NormalizarNumeroVenta(ByVal texto As String) As String
    Dim t As String
    Dim n As Long
    
    t = UCase(Trim(texto))
    If t = "" Then
        NormalizarNumeroVenta = ""
        Exit Function
    End If
    
    If Left(t, 1) = "V" Then t = Mid(t, 2)
    t = Trim(t)
    
    If Not IsNumeric(t) Then
        NormalizarNumeroVenta = UCase(Trim(texto))
        Exit Function
    End If
    
    n = CLng(t)
    NormalizarNumeroVenta = "V" & Format(n, "0000")
End Function

'------------------------------------------------------------
' Buscar ventas (UserForm9 - Historial)
'------------------------------------------------------------
Public Sub BuscarVentas(ByVal numeroVenta As String, _
                        ByVal fechaDesde As Date, _
                        ByVal fechaHasta As Date, _
                        ByVal metodoPago As String, _
                        ByRef listaResultados As Object)
    
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim cumpleFiltro As Boolean
    Dim fechaVenta As Date
    Dim metodo As String
    Dim numVenta As String
    Dim numBuscado As String
    
    listaResultados.Clear
    numBuscado = NormalizarNumeroVenta(numeroVenta)
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Ventas")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ultimaFila < 2 Then Exit Sub
    
    For i = 2 To ultimaFila
        cumpleFiltro = True
        numVenta = Trim(CStr(ws.Cells(i, "A").Value))
        
        ' Filtro por número (9 = V0009) — comparación normalizada
        If numBuscado <> "" Then
            If StrComp(NormalizarNumeroVenta(numVenta), numBuscado, vbTextCompare) <> 0 Then
                cumpleFiltro = False
            End If
        End If
        
        ' Filtro por fecha
        If cumpleFiltro Then
            If IsDate(ws.Cells(i, "B").Value) Then
                fechaVenta = CDate(ws.Cells(i, "B").Value)
                If fechaVenta < fechaDesde Or fechaVenta > fechaHasta Then
                    cumpleFiltro = False
                End If
            Else
                cumpleFiltro = False
            End If
        End If
        
        ' Filtro por método de pago
        If cumpleFiltro And metodoPago <> "" And metodoPago <> "(Todos)" Then
            metodo = Trim(CStr(ws.Cells(i, "E").Value))
            If StrComp(metodo, metodoPago, vbTextCompare) <> 0 Then
                cumpleFiltro = False
            End If
        End If
        
        If cumpleFiltro Then
            With listaResultados
                .AddItem
                .List(.ListCount - 1, 0) = ws.Cells(i, "A").Value
                .List(.ListCount - 1, 1) = Format(ws.Cells(i, "B").Value, "dd/mm/yyyy")
                .List(.ListCount - 1, 2) = Format(ws.Cells(i, "C").Value, "hh:mm")
                .List(.ListCount - 1, 3) = ws.Cells(i, "D").Value
                .List(.ListCount - 1, 4) = ws.Cells(i, "E").Value
                .List(.ListCount - 1, 5) = Format(ws.Cells(i, "H").Value, "#,##0.00")
            End With
        End If
    Next i
End Sub

'------------------------------------------------------------
' Detalle: primero Detalle Ventas, si no Historico Detalle
'------------------------------------------------------------
Public Sub CargarDetalleVenta(ByVal numeroVenta As String, ByRef listaDetalle As Object)
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim numNorm As String
    Dim nombreHoja As Variant
    Dim encontrado As Boolean
    
    listaDetalle.Clear
    numNorm = NormalizarNumeroVenta(numeroVenta)
    If numNorm = "" Then Exit Sub
    
    encontrado = False
    
    For Each nombreHoja In Array("Detalle Ventas", "Historico Detalle")
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nombreHoja))
        On Error GoTo 0
        If ws Is Nothing Then GoTo SiguienteHoja
        
        ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If ultimaFila < 2 Then GoTo SiguienteHoja
        
        For i = 2 To ultimaFila
            If StrComp(NormalizarNumeroVenta(CStr(ws.Cells(i, "A").Value)), numNorm, vbTextCompare) = 0 Then
                encontrado = True
                With listaDetalle
                    .AddItem
                    .List(.ListCount - 1, 0) = ws.Cells(i, "C").Value
                    .List(.ListCount - 1, 1) = ws.Cells(i, "D").Value
                    .List(.ListCount - 1, 2) = Format(ws.Cells(i, "E").Value, "#,##0.00")
                    .List(.ListCount - 1, 3) = Format(ws.Cells(i, "F").Value, "#,##0.00")
                    .List(.ListCount - 1, 4) = ws.Cells(i, "H").Value
                    .List(.ListCount - 1, 5) = Format(ws.Cells(i, "K").Value, "#,##0.00")
                End With
            End If
        Next i
        
        If encontrado Then Exit Sub
        
SiguienteHoja:
        Set ws = Nothing
    Next nombreHoja
End Sub

'------------------------------------------------------------
' Ubicar venta en Detalle Ventas o Historico Detalle
'------------------------------------------------------------
Public Function UbicarVentaEnHojas(ByVal numeroVenta As String, _
                                   ByRef primeraFila As Long, _
                                   ByRef cantidadFilas As Long) As String
    Dim numNorm As String
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim nombreHoja As Variant
    
    numNorm = NormalizarNumeroVenta(numeroVenta)
    primeraFila = 0
    cantidadFilas = 0
    UbicarVentaEnHojas = ""
    
    If numNorm = "" Then Exit Function
    
    For Each nombreHoja In Array("Detalle Ventas", "Historico Detalle")
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nombreHoja))
        On Error GoTo 0
        If ws Is Nothing Then GoTo SiguienteHoja
        
        ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If ultimaFila < 2 Then GoTo SiguienteHoja
        
        cantidadFilas = 0
        primeraFila = 0
        
        For i = 2 To ultimaFila
            If StrComp(NormalizarNumeroVenta(CStr(ws.Cells(i, "A").Value)), numNorm, vbTextCompare) = 0 Then
                If primeraFila = 0 Then primeraFila = i
                cantidadFilas = cantidadFilas + 1
            End If
        Next i
        
        If cantidadFilas > 0 Then
            UbicarVentaEnHojas = CStr(nombreHoja)
            Exit Function
        End If
        
SiguienteHoja:
        Set ws = Nothing
    Next nombreHoja
End Function

'------------------------------------------------------------
' Resaltar filas de la venta (5 segundos)
'------------------------------------------------------------
Public Sub ResaltarFilasVenta(ByVal nombreHoja As String, ByVal numeroVenta As String)
    Dim ws As Worksheet
    Dim numNorm As String
    Dim ultimaFila As Long
    Dim i As Long
    Dim rango As Range
    
    numNorm = NormalizarNumeroVenta(numeroVenta)
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nombreHoja)
    On Error GoTo 0
    If ws Is Nothing Or numNorm = "" Then Exit Sub
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Set rango = Nothing
    
    For i = 2 To ultimaFila
        If StrComp(NormalizarNumeroVenta(CStr(ws.Cells(i, "A").Value)), numNorm, vbTextCompare) = 0 Then
            If rango Is Nothing Then
                Set rango = ws.Rows(i)
            Else
                Set rango = Union(rango, ws.Rows(i))
            End If
        End If
    Next i
    
    If rango Is Nothing Then Exit Sub
    
    Set g_RangoResaltado = rango
    g_RangoResaltado.Interior.color = RGB(255, 255, 150)
    
    ws.Activate
    On Error Resume Next
    Application.GoTo rango.Cells(1, 1), True
    On Error GoTo 0
    
    Application.OnTime Now + TimeValue("00:00:05"), "QuitarResaltadoVenta"
End Sub

Public Sub QuitarResaltadoVenta()
    On Error Resume Next
    If Not g_RangoResaltado Is Nothing Then
        g_RangoResaltado.Interior.ColorIndex = xlNone
        Set g_RangoResaltado = Nothing
    End If
    On Error GoTo 0
End Sub

'============================================================
' DEPURACIÓN / ARCHIVADO (UserForm13)
'============================================================
Public Function ContarRegistrosAArchivar(ByVal fechaCorte As Date) As Long
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim contador As Long
    
    contador = 0
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Detalle Ventas")
    On Error GoTo 0
    If ws Is Nothing Then
        ContarRegistrosAArchivar = 0
        Exit Function
    End If
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ultimaFila < 2 Then
        ContarRegistrosAArchivar = 0
        Exit Function
    End If
    
    For i = 2 To ultimaFila
        If IsDate(ws.Cells(i, "B").Value) Then
            If CDate(ws.Cells(i, "B").Value) < fechaCorte Then
                contador = contador + 1
            End If
        End If
    Next i
    
    ContarRegistrosAArchivar = contador
End Function

Public Sub CargarVistaPreviaArchivo(ByVal fechaCorte As Date, ByRef lista As Object)
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim maxFilasVista As Long
    
    lista.Clear
    maxFilasVista = 500
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Detalle Ventas")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ultimaFila < 2 Then Exit Sub
    
    For i = 2 To ultimaFila
        If IsDate(ws.Cells(i, "B").Value) Then
            If CDate(ws.Cells(i, "B").Value) < fechaCorte Then
                If lista.ListCount >= maxFilasVista Then Exit For
                
                With lista
                    .AddItem
                    .List(.ListCount - 1, 0) = ws.Cells(i, "A").Value
                    .List(.ListCount - 1, 1) = Format(ws.Cells(i, "B").Value, "dd/mm/yyyy")
                    .List(.ListCount - 1, 2) = ws.Cells(i, "C").Value
                    .List(.ListCount - 1, 3) = ws.Cells(i, "H").Value
                    .List(.ListCount - 1, 4) = Format(ws.Cells(i, "K").Value, "#,##0.00")
                End With
            End If
        End If
    Next i
End Sub

Public Function EjecutarDepuracionDetalle(ByVal fechaCorte As Date) As Boolean
    Dim wsDetalle As Worksheet
    Dim wsHistorico As Worksheet
    Dim ultimaFilaDetalle As Long
    Dim ultimaFilaHistorico As Long
    Dim i As Long
    Dim filasAArchivar As Long
    Dim filasCopiadas As Long
    Dim col As Long
    
    On Error GoTo ManejarError
    
    On Error Resume Next
    Set wsDetalle = ThisWorkbook.Worksheets("Detalle Ventas")
    Set wsHistorico = ThisWorkbook.Worksheets("Historico Detalle")
    On Error GoTo ManejarError
    
    If wsDetalle Is Nothing Then
        MsgBox "No existe la hoja «Detalle Ventas».", vbCritical, "Error"
        EjecutarDepuracionDetalle = False
        Exit Function
    End If
    
    If wsHistorico Is Nothing Then
        MsgBox "No existe la hoja «Historico Detalle»." & vbCrLf & _
               "Créela con los mismos encabezados que Detalle Ventas (A a K).", vbCritical, "Error"
        EjecutarDepuracionDetalle = False
        Exit Function
    End If
    
    If Trim(CStr(wsHistorico.Cells(1, 1).Value)) = "" Then
        wsHistorico.Cells(1, 1).Value = "Numero_Venta"
        wsHistorico.Cells(1, 2).Value = "Fecha"
        wsHistorico.Cells(1, 3).Value = "Descripcion"
        wsHistorico.Cells(1, 4).Value = "Tipo_Compra"
        wsHistorico.Cells(1, 5).Value = "Precio_Original"
        wsHistorico.Cells(1, 6).Value = "Rebaja_Unitaria"
        wsHistorico.Cells(1, 7).Value = "Precio_Aplicado"
        wsHistorico.Cells(1, 8).Value = "Cantidad"
        wsHistorico.Cells(1, 9).Value = "Subtotal_Original"
        wsHistorico.Cells(1, 10).Value = "Total_Rebaja"
        wsHistorico.Cells(1, 11).Value = "Total_Articulo"
    End If
    
    ultimaFilaDetalle = wsDetalle.Cells(wsDetalle.Rows.Count, "A").End(xlUp).Row
    ultimaFilaHistorico = wsHistorico.Cells(wsHistorico.Rows.Count, "A").End(xlUp).Row
    
    If ultimaFilaDetalle < 2 Then
        EjecutarDepuracionDetalle = False
        Exit Function
    End If
    
    filasAArchivar = ContarRegistrosAArchivar(fechaCorte)
    If filasAArchivar = 0 Then
        EjecutarDepuracionDetalle = False
        Exit Function
    End If
    
    Application.ScreenUpdating = False
    
    filasCopiadas = 0
    For i = 2 To ultimaFilaDetalle
        If IsDate(wsDetalle.Cells(i, "B").Value) Then
            If CDate(wsDetalle.Cells(i, "B").Value) < fechaCorte Then
                ultimaFilaHistorico = ultimaFilaHistorico + 1
                For col = 1 To 11
                    wsHistorico.Cells(ultimaFilaHistorico, col).Value = wsDetalle.Cells(i, col).Value
                Next col
                filasCopiadas = filasCopiadas + 1
            End If
        End If
    Next i
    
    If filasCopiadas <> filasAArchivar Then
        Application.ScreenUpdating = True
        MsgBox "Error de verificación: se esperaban " & filasAArchivar & _
               " y se copiaron " & filasCopiadas & "." & vbCrLf & _
               "No se eliminará nada de Detalle Ventas.", vbCritical, "Verificación fallida"
        EjecutarDepuracionDetalle = False
        Exit Function
    End If
    
    For i = ultimaFilaDetalle To 2 Step -1
        If IsDate(wsDetalle.Cells(i, "B").Value) Then
            If CDate(wsDetalle.Cells(i, "B").Value) < fechaCorte Then
                wsDetalle.Rows(i).Delete
            End If
        End If
    Next i
    
    Application.ScreenUpdating = True
    EjecutarDepuracionDetalle = True
    Exit Function
    
ManejarError:
    Application.ScreenUpdating = True
    MsgBox "Error durante la depuración:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "Error"
    EjecutarDepuracionDetalle = False
End Function

