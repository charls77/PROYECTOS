Attribute VB_Name = "modLotes"
 
Option Explicit

'============================================================
' MÓDULO: modLotes
' Responsabilidad: lotes de costo (FIFO), capital y ganancia
'
' HOJA "Lotes_Inventario" (se crea sola si no existe):
'   A Id_Lote
'   B Descripcion
'   C Fecha_Ingreso
'   D Cantidad_Inicial
'   E Cantidad_Restante
'   F Costo_Unitario      (0 o vacío = sin costo real)
'   G Costo_Total
'   H Origen              ALTA INICIAL / REPOSICION / AJUSTE / INVENTARIO_INICIAL
'   I Referencia
'   J Estado              ABIERTO / AGOTADO
'   K Usuario
'   L Observaciones
'
' REGLAS:
'   - Cada entrada de stock crea un lote.
'   - Las ventas consumen primero el lote más antiguo con saldo (FIFO).
'   - Costo 0 o vacío = unidades "sin costo" (capital 0 en esa parte).
'   - La existencia de Inventario debe cuadrar con la suma de
'     Cantidad_Restante de lotes ABIERTO del producto.
'============================================================

Public Const HOJA_LOTES As String = "Lotes_Inventario"

'------------------------------------------------------------
' HOJA
'------------------------------------------------------------
Public Function ExisteHojaLotes() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HOJA_LOTES)
    On Error GoTo 0
    ExisteHojaLotes = Not ws Is Nothing
End Function

Public Sub AsegurarHojaLotes()
    Dim ws As Worksheet
    
    If ExisteHojaLotes() Then Exit Sub
    
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = HOJA_LOTES
    
    ws.Range("A1:L1").Value = Array( _
        "Id_Lote", "Descripcion", "Fecha_Ingreso", "Cantidad_Inicial", _
        "Cantidad_Restante", "Costo_Unitario", "Costo_Total", "Origen", _
        "Referencia", "Estado", "Usuario", "Observaciones")
    
    ws.Range("A1:L1").Font.Bold = True
    ws.Columns("A").ColumnWidth = 12
    ws.Columns("B").ColumnWidth = 35
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D:G").ColumnWidth = 14
    ws.Columns("H").ColumnWidth = 18
    ws.Columns("I").ColumnWidth = 16
    ws.Columns("J").ColumnWidth = 12
    ws.Columns("K").ColumnWidth = 14
    ws.Columns("L").ColumnWidth = 22
    ws.Columns("C").NumberFormat = "dd/mm/yyyy"
End Sub

'------------------------------------------------------------
' AUXILIARES
'------------------------------------------------------------
Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
End Function

Private Function texto(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    texto = Trim(CStr(v))
End Function

Private Function UsuarioActual() As String
    On Error Resume Next
    If Len(SesionUsuario) > 0 Then
        UsuarioActual = SesionUsuario
    ElseIf Len(UsuarioActivo) > 0 Then
        UsuarioActual = UsuarioActivo
    Else
        UsuarioActual = Environ$("USERNAME")
    End If
    On Error GoTo 0
End Function

'------------------------------------------------------------
' ID DE LOTE: L0001, L0002, ...
'------------------------------------------------------------
Public Function GenerarIdLote() As String
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim maxNum As Long
    Dim t As String
    Dim n As Long
    
    Call AsegurarHojaLotes
    Set ws = ThisWorkbook.Worksheets(HOJA_LOTES)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    maxNum = 0
    
    For i = 2 To ultimaFila
        t = UCase$(texto(ws.Cells(i, "A").Value))
        If Left$(t, 1) = "L" Then
            If IsNumeric(Mid$(t, 2)) Then
                n = CLng(Mid$(t, 2))
                If n > maxNum Then maxNum = n
            End If
        End If
    Next i
    
    GenerarIdLote = "L" & Format(maxNum + 1, "0000")
End Function

'------------------------------------------------------------
' CREAR LOTE
' costoUnitario <= 0  => se guarda como sin costo real (0)
' Devuelve el Id_Lote o "" si falla (mensajeError con el motivo)
'------------------------------------------------------------
Public Function CrearLote(ByVal descripcion As String, _
                          ByVal cantidad As Long, _
                          ByVal costoUnitario As Double, _
                          ByVal origen As String, _
                          ByVal referencia As String, _
                          ByVal observaciones As String, _
                          ByRef mensajeError As String) As String
    Dim ws As Worksheet
    Dim fila As Long
    Dim idLote As String
    Dim costoTotal As Double
    Dim obs As String
    
    mensajeError = ""
    CrearLote = ""
    
    descripcion = Trim$(descripcion)
    If descripcion = "" Then
        mensajeError = "La descripción del producto es obligatoria para crear el lote."
        Exit Function
    End If
    
    If cantidad <= 0 Then
        mensajeError = "La cantidad del lote debe ser mayor que cero."
        Exit Function
    End If
    
    If costoUnitario < 0 Then
        mensajeError = "El costo unitario no puede ser negativo."
        Exit Function
    End If
    
    Call AsegurarHojaLotes
    Set ws = ThisWorkbook.Worksheets(HOJA_LOTES)
    
    idLote = GenerarIdLote()
    costoTotal = costoUnitario * cantidad
    
    obs = Trim$(observaciones)
    If costoUnitario <= 0 Then
        If obs = "" Then
            obs = "SIN_COSTO"
        ElseIf InStr(1, obs, "SIN_COSTO", vbTextCompare) = 0 Then
            obs = "SIN_COSTO | " & obs
        End If
    End If
    
    fila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    If fila < 2 Then fila = 2
    
    With ws
        .Cells(fila, "A").Value = idLote
        .Cells(fila, "B").Value = descripcion
         .Cells(fila, "C").Value = FechaOperativa()
        .Cells(fila, "D").Value = cantidad
        .Cells(fila, "E").Value = cantidad
        .Cells(fila, "F").Value = IIf(costoUnitario > 0, costoUnitario, 0)
        .Cells(fila, "G").Value = IIf(costoUnitario > 0, costoTotal, 0)
        .Cells(fila, "H").Value = UCase$(Trim$(origen))
        .Cells(fila, "I").Value = Trim$(referencia)
        .Cells(fila, "J").Value = "ABIERTO"
        .Cells(fila, "K").Value = UsuarioActual()
        .Cells(fila, "L").Value = obs
    End With
    
    CrearLote = idLote
End Function

'------------------------------------------------------------
' SUMA DE CANTIDAD RESTANTE (lotes abiertos del producto)
'------------------------------------------------------------
Public Function SumaRestanteLotes(ByVal descripcion As String) As Long
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim total As Long
    
    If Not ExisteHojaLotes() Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets(HOJA_LOTES)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To ultimaFila
        If StrComp(texto(ws.Cells(i, "B").Value), Trim$(descripcion), vbTextCompare) = 0 Then
            If StrComp(texto(ws.Cells(i, "J").Value), "ABIERTO", vbTextCompare) = 0 Then
                total = total + CLng(Num(ws.Cells(i, "E").Value))
            End If
        End If
    Next i
    
    SumaRestanteLotes = total
End Function

'------------------------------------------------------------
' ¿El producto tiene al menos un lote con costo real (> 0)?
'------------------------------------------------------------
Public Function ProductoTieneCosto(ByVal descripcion As String) As Boolean
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    
    If Not ExisteHojaLotes() Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets(HOJA_LOTES)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To ultimaFila
        If StrComp(texto(ws.Cells(i, "B").Value), Trim$(descripcion), vbTextCompare) = 0 Then
            If StrComp(texto(ws.Cells(i, "J").Value), "ABIERTO", vbTextCompare) = 0 Then
                If Num(ws.Cells(i, "F").Value) > 0 And CLng(Num(ws.Cells(i, "E").Value)) > 0 Then
                    ProductoTieneCosto = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

'------------------------------------------------------------
' CONSUMO FIFO
' Descuenta "cantidad" de los lotes más antiguos del producto.
' Devuelve:
'   capital          = suma (uds_con_costo * costo_unitario)
'   unidadesSinCosto = uds tomadas de lotes con costo 0 / vacío
'   ok               = True si pudo descontar toda la cantidad
'   mensajeError     = detalle si no alcanza saldo en lotes
'
' IMPORTANTE: esta función SOLO mueve lotes. El descuento de
' Existencias en la hoja Inventario lo sigue haciendo el POS.
'------------------------------------------------------------
Public Function ConsumirFIFO(ByVal descripcion As String, _
                             ByVal cantidad As Long, _
                             ByRef capital As Double, _
                             ByRef unidadesSinCosto As Long, _
                             ByRef mensajeError As String) As Boolean
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim pendiente As Long
    Dim restante As Long
    Dim tomar As Long
    Dim costoU As Double
    Dim arrFilas() As Long
    Dim arrFechas() As Date
    Dim n As Long
    Dim a As Long, b As Long
    Dim tmpL As Long
    Dim tmpD As Date
    Dim f As Long
    
    capital = 0
    unidadesSinCosto = 0
    mensajeError = ""
    ConsumirFIFO = False
    
    descripcion = Trim$(descripcion)
    If descripcion = "" Or cantidad <= 0 Then
        mensajeError = "Producto o cantidad inválidos para consumir lotes."
        Exit Function
    End If
    
    If Not ExisteHojaLotes() Then
        ' No hay hoja de lotes: se considera todo sin costo
        unidadesSinCosto = cantidad
        ConsumirFIFO = True
        Exit Function
    End If
    
    Set ws = ThisWorkbook.Worksheets(HOJA_LOTES)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Recolectar filas ABIERTO del producto
    n = 0
    ReDim arrFilas(1 To 1)
    ReDim arrFechas(1 To 1)
    
    For i = 2 To ultimaFila
        If StrComp(texto(ws.Cells(i, "B").Value), descripcion, vbTextCompare) = 0 Then
            If StrComp(texto(ws.Cells(i, "J").Value), "ABIERTO", vbTextCompare) = 0 Then
                If CLng(Num(ws.Cells(i, "E").Value)) > 0 Then
                    n = n + 1
                    ReDim Preserve arrFilas(1 To n)
                    ReDim Preserve arrFechas(1 To n)
                    arrFilas(n) = i
                    If IsDate(ws.Cells(i, "C").Value) Then
                        arrFechas(n) = CDate(ws.Cells(i, "C").Value)
                    Else
                        arrFechas(n) = DateSerial(1900, 1, 1)
                    End If
                End If
            End If
        End If
    Next i
    
    If n = 0 Then
        ' Sin lotes abiertos: todo sin costo (legacy / descuadre)
        unidadesSinCosto = cantidad
        ConsumirFIFO = True
        Exit Function
    End If
    
    ' Ordenar por fecha ASC (FIFO) - burbuja simple
    For a = 1 To n - 1
        For b = a + 1 To n
            If arrFechas(b) < arrFechas(a) Or _
               (arrFechas(b) = arrFechas(a) And arrFilas(b) < arrFilas(a)) Then
                tmpD = arrFechas(a): arrFechas(a) = arrFechas(b): arrFechas(b) = tmpD
                tmpL = arrFilas(a): arrFilas(a) = arrFilas(b): arrFilas(b) = tmpL
            End If
        Next b
    Next a
    
    pendiente = cantidad
    
    For a = 1 To n
        If pendiente <= 0 Then Exit For
        
        f = arrFilas(a)
        restante = CLng(Num(ws.Cells(f, "E").Value))
        If restante <= 0 Then GoTo SiguienteLote
        
        If restante >= pendiente Then
            tomar = pendiente
        Else
            tomar = restante
        End If
        
        costoU = Num(ws.Cells(f, "F").Value)
        If costoU > 0 Then
            capital = capital + (tomar * costoU)
        Else
            unidadesSinCosto = unidadesSinCosto + tomar
        End If
        
        ws.Cells(f, "E").Value = restante - tomar
        If CLng(Num(ws.Cells(f, "E").Value)) <= 0 Then
            ws.Cells(f, "E").Value = 0
            ws.Cells(f, "J").Value = "AGOTADO"
        End If
        
        pendiente = pendiente - tomar
SiguienteLote:
    Next a
    
    If pendiente > 0 Then
        ' Se vendió más de lo que había en lotes: el sobrante va sin costo
        unidadesSinCosto = unidadesSinCosto + pendiente
        pendiente = 0
    End If
    
    ConsumirFIFO = True
End Function

'------------------------------------------------------------
' SOLO CALCULA capital / sin costo SIN modificar lotes
' (útil para previsualizar antes de exportar)
'------------------------------------------------------------
Public Sub CalcularCapitalFIFO(ByVal descripcion As String, _
                               ByVal cantidad As Long, _
                               ByRef capital As Double, _
                               ByRef unidadesSinCosto As Long)
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim pendiente As Long
    Dim restante As Long
    Dim tomar As Long
    Dim costoU As Double
    Dim arrFilas() As Long
    Dim arrFechas() As Date
    Dim arrRest() As Long
    Dim n As Long
    Dim a As Long, b As Long
    Dim tmpL As Long
    Dim tmpD As Date
    Dim f As Long
    
    capital = 0
    unidadesSinCosto = 0
    
    If cantidad <= 0 Or Trim$(descripcion) = "" Then Exit Sub
    If Not ExisteHojaLotes() Then
        unidadesSinCosto = cantidad
        Exit Sub
    End If
    
    Set ws = ThisWorkbook.Worksheets(HOJA_LOTES)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    n = 0
    ReDim arrFilas(1 To 1)
    ReDim arrFechas(1 To 1)
    ReDim arrRest(1 To 1)
    
    For i = 2 To ultimaFila
        If StrComp(texto(ws.Cells(i, "B").Value), Trim$(descripcion), vbTextCompare) = 0 Then
            If StrComp(texto(ws.Cells(i, "J").Value), "ABIERTO", vbTextCompare) = 0 Then
                restante = CLng(Num(ws.Cells(i, "E").Value))
                If restante > 0 Then
                    n = n + 1
                    ReDim Preserve arrFilas(1 To n)
                    ReDim Preserve arrFechas(1 To n)
                    ReDim Preserve arrRest(1 To n)
                    arrFilas(n) = i
                    arrRest(n) = restante
                    If IsDate(ws.Cells(i, "C").Value) Then
                        arrFechas(n) = CDate(ws.Cells(i, "C").Value)
                    Else
                        arrFechas(n) = DateSerial(1900, 1, 1)
                    End If
                End If
            End If
        End If
    Next i
    
    If n = 0 Then
        unidadesSinCosto = cantidad
        Exit Sub
    End If
    
    For a = 1 To n - 1
        For b = a + 1 To n
            If arrFechas(b) < arrFechas(a) Or _
               (arrFechas(b) = arrFechas(a) And arrFilas(b) < arrFilas(a)) Then
                tmpD = arrFechas(a): arrFechas(a) = arrFechas(b): arrFechas(b) = tmpD
                tmpL = arrFilas(a): arrFilas(a) = arrFilas(b): arrFilas(b) = tmpL
                tmpL = arrRest(a): arrRest(a) = arrRest(b): arrRest(b) = tmpL
            End If
        Next b
    Next a
    
    pendiente = cantidad
    For a = 1 To n
        If pendiente <= 0 Then Exit For
        If arrRest(a) >= pendiente Then
            tomar = pendiente
        Else
            tomar = arrRest(a)
        End If
        f = arrFilas(a)
        costoU = Num(ws.Cells(f, "F").Value)
        If costoU > 0 Then
            capital = capital + (tomar * costoU)
        Else
            unidadesSinCosto = unidadesSinCosto + tomar
        End If
        pendiente = pendiente - tomar
    Next a
    
    If pendiente > 0 Then unidadesSinCosto = unidadesSinCosto + pendiente
End Sub

'------------------------------------------------------------
' CAPITAL Y GANANCIA DE UNA LÍNEA DE VENTA (sin descontar)
' ingresoLinea = precio aplicado * cantidad
'------------------------------------------------------------
Public Sub CalcularCapitalYGananciaLinea(ByVal descripcion As String, _
                                         ByVal cantidad As Long, _
                                         ByVal ingresoLinea As Double, _
                                         ByRef capital As Double, _
                                         ByRef unidadesSinCosto As Long, _
                                         ByRef ganancia As Double)
    Call CalcularCapitalFIFO(descripcion, cantidad, capital, unidadesSinCosto)
    ganancia = ingresoLinea - capital
End Sub

'------------------------------------------------------------
' VERIFICAR CUADRE: Existencias vs suma de lotes abiertos
' Devuelve "" si cuadra, o mensaje del descuadre
'------------------------------------------------------------
Public Function VerificarCuadreProducto(ByVal descripcion As String) As String
    Dim filaInv As Long
    Dim existencias As Long
    Dim enLotes As Long
    
    descripcion = Trim$(descripcion)
    enLotes = SumaRestanteLotes(descripcion)
    
    On Error Resume Next
    filaInv = ObtenerFilaProducto(descripcion)   ' de modInventario
    On Error GoTo 0
    
    If filaInv = 0 Then
        If enLotes > 0 Then
            VerificarCuadreProducto = "Hay lotes de """ & descripcion & """ pero no existe en Inventario."
        End If
        Exit Function
    End If
    
    existencias = CLng(Num(ThisWorkbook.Worksheets("Inventario").Cells(filaInv, "B").Value))
    
    If existencias <> enLotes Then
        VerificarCuadreProducto = """" & descripcion & """: Inventario=" & existencias & _
                                  " | Lotes abiertos=" & enLotes
    End If
End Function

'------------------------------------------------------------
' ACTUALIZAR COLUMNA DE REFERENCIA EN INVENTARIO (opcional)
' M = Costo_Unitario_Ref (último lote con costo > 0)
' N = Tiene_Costo (Sí/No)
' Solo si esas columnas existen; no falla si no están.
'------------------------------------------------------------
Public Sub ActualizarReferenciaCostoInventario(ByVal descripcion As String)
    Dim wsInv As Worksheet
    Dim wsLot As Worksheet
    Dim filaInv As Long
    Dim ultimaFila As Long
    Dim i As Long
    Dim mejorFecha As Date
    Dim costoRef As Double
    Dim tiene As Boolean
    Dim f As Date
    Dim c As Double
    
    On Error Resume Next
    Set wsInv = ThisWorkbook.Worksheets("Inventario")
    On Error GoTo 0
    If wsInv Is Nothing Then Exit Sub
    
    On Error Resume Next
    filaInv = ObtenerFilaProducto(descripcion)
    On Error GoTo 0
    If filaInv = 0 Then Exit Sub
    
    tiene = False
    costoRef = 0
    mejorFecha = DateSerial(1900, 1, 1)
    
    If ExisteHojaLotes() Then
        Set wsLot = ThisWorkbook.Worksheets(HOJA_LOTES)
        ultimaFila = wsLot.Cells(wsLot.Rows.Count, "A").End(xlUp).Row
        For i = 2 To ultimaFila
            If StrComp(texto(wsLot.Cells(i, "B").Value), Trim$(descripcion), vbTextCompare) = 0 Then
                If StrComp(texto(wsLot.Cells(i, "J").Value), "ABIERTO", vbTextCompare) = 0 Then
                    c = Num(wsLot.Cells(i, "F").Value)
                    If c > 0 And CLng(Num(wsLot.Cells(i, "E").Value)) > 0 Then
                        tiene = True
                        If IsDate(wsLot.Cells(i, "C").Value) Then
                            f = CDate(wsLot.Cells(i, "C").Value)
                        Else
                            f = Date
                        End If
                        If f >= mejorFecha Then
                            mejorFecha = f
                            costoRef = c
                        End If
                    End If
                End If
            End If
        Next i
    End If
    
    On Error Resume Next
    wsInv.Cells(filaInv, "M").Value = IIf(tiene, costoRef, Empty)
    wsInv.Cells(filaInv, "N").Value = IIf(tiene, "Sí", "No")
    On Error GoTo 0
End Sub

