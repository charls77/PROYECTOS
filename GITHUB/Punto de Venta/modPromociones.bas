Attribute VB_Name = "modPromociones"
Option Explicit

'============================================================
' MÓDULO: modPromociones  (MÓDULO ESTÁNDAR)
' Responsabilidad: manejo de la hoja "Promociones".
' La usan UserForm2 (consulta de precios) y UserForm15 (crear,
' editar y borrar promociones).
'
' HOJA "Promociones" (se crea sola si no existe):
'   A Descripcion          Producto (clave única, igual que Inventario)
'   B Precio_Original      Copia del Precio_Detalle de Inventario
'   C Precio_Promocion     Nuevo precio de la promoción normal
'                          (0 o vacío = no hay promoción normal)
'   D Cantidad_Condicion   Cantidad mínima para el precio por cantidad
'   E Precio_Condicion     Precio por pieza al llevar esa cantidad o más
'                          (0 o vacío = no hay promoción por cantidad)
'   F Fecha_Registro       Fecha en que se creó la promoción
'
' REGLAS:
'   - Una sola promoción por producto.
'   - Toda promoción es SOLO para compra al detalle.
'   - Borrar la promoción = borrar su fila en la hoja, así
'     UserForm2 vuelve de inmediato al precio de Inventario.
'   - No se copian las existencias: el stock vive únicamente en
'     la hoja Inventario (evita datos desactualizados).
'============================================================

Public Const HOJA_PROMOCIONES As String = "Promociones"

'------------------------------------------------------------
' Hoja
'------------------------------------------------------------
Public Function ExisteHojaPromociones() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HOJA_PROMOCIONES)
    On Error GoTo 0
    ExisteHojaPromociones = Not ws Is Nothing
End Function

' Crea la hoja con sus encabezados si todavía no existe
Public Sub AsegurarHojaPromociones()
    Dim ws As Worksheet
    
    If ExisteHojaPromociones() Then Exit Sub
    
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = HOJA_PROMOCIONES
    
    ws.Range("A1:F1").Value = Array("Descripcion", "Precio_Original", "Precio_Promocion", _
                                    "Cantidad_Condicion", "Precio_Condicion", "Fecha_Registro")
    ws.Range("A1:F1").Font.Bold = True
    ws.Columns("A").ColumnWidth = 35
    ws.Columns("B:F").ColumnWidth = 20
    ws.Columns("F").NumberFormat = "dd/mm/yyyy"
End Sub

'------------------------------------------------------------
' Búsquedas
'------------------------------------------------------------

' Fila del producto en Promociones (0 si no tiene promoción)
Public Function ObtenerFilaPromocion(ByVal descripcion As String) As Long
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    
    If Not ExisteHojaPromociones() Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets(HOJA_PROMOCIONES)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To ultimaFila
        If StrComp(Trim(CStr(ws.Cells(i, "A").Value)), Trim(descripcion), vbTextCompare) = 0 Then
            ObtenerFilaPromocion = i
            Exit Function
        End If
    Next i
End Function

Public Function ProductoTienePromocion(ByVal descripcion As String) As Boolean
    ProductoTienePromocion = (ObtenerFilaPromocion(descripcion) > 0)
End Function

' Precio de detalle actual del producto en Inventario (0 si no existe)
Public Function ObtenerPrecioDetalleInventario(ByVal descripcion As String) As Double
    Dim fila As Long
    Dim v As Variant
    
    fila = ObtenerFilaProducto(descripcion)      ' modInventario
    If fila = 0 Then Exit Function
    
    v = ThisWorkbook.Worksheets("Inventario").Cells(fila, "C").Value
    If IsNumeric(v) Then ObtenerPrecioDetalleInventario = CDbl(v)
End Function

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
End Function

'------------------------------------------------------------
' PRECIO PARA USERFORM2 (solo compra al detalle)
'
' Devuelve el precio por pieza que corresponde a la cantidad:
'   - Si hay promoción por cantidad y cantidad >= Cantidad_Condicion
'       -> Precio_Condicion
'   - Si no, y hay promoción normal  -> Precio_Promocion
'   - Si no aplica ninguna           -> 0  (usar precio de Inventario)
'
' precioOriginal : se devuelve el Precio_Original guardado en Promociones
' textoPromo     : descripción corta para mostrar en pantalla
'                  ("" si el producto no tiene promoción)
'------------------------------------------------------------
Public Function ObtenerPrecioPromocion(ByVal descripcion As String, _
                                       ByVal cantidad As Long, _
                                       ByRef precioOriginal As Double, _
                                       ByRef textoPromo As String) As Double
    Dim ws As Worksheet
    Dim fila As Long
    Dim precioPromo As Double
    Dim cantCond As Long
    Dim precioCond As Double
    
    precioOriginal = 0
    textoPromo = ""
    ObtenerPrecioPromocion = 0
    
    fila = ObtenerFilaPromocion(descripcion)
    If fila = 0 Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets(HOJA_PROMOCIONES)
    precioOriginal = Num(ws.Cells(fila, "B").Value)
    precioPromo = Num(ws.Cells(fila, "C").Value)
    cantCond = CLng(Num(ws.Cells(fila, "D").Value))
    precioCond = Num(ws.Cells(fila, "E").Value)
    
    ' Texto informativo
    If precioPromo > 0 Then
        textoPromo = "PROMOCIÓN: L " & Format(precioPromo, "0") & " c/u"
    End If
    If cantCond > 0 And precioCond > 0 Then
        If textoPromo <> "" Then textoPromo = textoPromo & "  |  "
        textoPromo = textoPromo & cantCond & " por L " & Format(precioCond, "0")
    End If
    
    ' ---- Lógica de precio ----
    ' 1) Promoción por cantidad (paquete): solo si cantidad es múltiplo exacto de cantCond
    If cantCond > 0 And precioCond > 0 And cantidad >= cantCond Then
        If (cantidad Mod cantCond) = 0 Then
            ' Precio unitario efectivo del paquete (ej. 450 / 2 = 225)
            ObtenerPrecioPromocion = precioCond / cantCond
            Exit Function
        End If
    End If
    
    ' 2) Promoción normal (precio unitario fijo)
    If precioPromo > 0 Then
        ObtenerPrecioPromocion = precioPromo
    End If
End Function
'------------------------------------------------------------
' VALIDACIÓN (la usa UserForm15 al crear y al actualizar)
' Devuelve "" si todo está bien, o el texto del problema.
'------------------------------------------------------------
Public Function ValidarDatosPromocion(ByVal precioOriginal As Double, _
                                      ByVal precioPromo As Double, _
                                      ByVal cantCond As Long, _
                                      ByVal precioCond As Double) As String
    If precioPromo <= 0 And precioCond <= 0 Then
        ValidarDatosPromocion = "Debe indicar el precio de promoción, el precio por cantidad, o ambos."
        Exit Function
    End If
    
    If precioPromo < 0 Or precioCond < 0 Or cantCond < 0 Then
        ValidarDatosPromocion = "No se permiten valores negativos."
        Exit Function
    End If
    
    If precioPromo > 0 And precioPromo >= precioOriginal Then
        ValidarDatosPromocion = "El precio de promoción debe ser menor que el precio original (L " & _
                                Format(precioOriginal, "0.00") & ")."
        Exit Function
    End If
    
    If precioCond > 0 Then
        If cantCond < 2 Then
            ValidarDatosPromocion = "La cantidad para el precio condicionado debe ser 2 o más."
            Exit Function
        End If
        ' (Se eliminaron las restricciones de precioCond vs precioOriginal y vs precioPromo)
    ElseIf cantCond > 0 Then
        ValidarDatosPromocion = "Indicó una cantidad pero no el precio por cantidad."
        Exit Function
    End If
End Function

'------------------------------------------------------------
' CREAR: copia los datos del producto desde Inventario a Promociones
'------------------------------------------------------------
Public Function CrearPromocion(ByVal descripcion As String, _
                               ByVal precioPromo As Double, _
                               ByVal cantCond As Long, _
                               ByVal precioCond As Double, _
                               ByRef mensajeError As String) As Boolean
    Dim ws As Worksheet
    Dim filaInv As Long
    Dim fila As Long
    Dim precioOriginal As Double
    
    mensajeError = ""
    Call AsegurarHojaPromociones
    
    filaInv = ObtenerFilaProducto(descripcion)
    If filaInv = 0 Then
        mensajeError = "El producto no existe en Inventario."
        Exit Function
    End If
    
    If ObtenerFilaPromocion(descripcion) > 0 Then
        mensajeError = "Este producto ya tiene una promoción. Edítela o bórrela desde la otra pestaña."
        Exit Function
    End If
    
    precioOriginal = ObtenerPrecioDetalleInventario(descripcion)
    mensajeError = ValidarDatosPromocion(precioOriginal, precioPromo, cantCond, precioCond)
    If mensajeError <> "" Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets(HOJA_PROMOCIONES)
    fila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    If fila < 2 Then fila = 2
    
    ' Descripción tomada tal cual está en Inventario
    ws.Cells(fila, "A").Value = ThisWorkbook.Worksheets("Inventario").Cells(filaInv, "A").Value
    ws.Cells(fila, "B").Value = precioOriginal
    ws.Cells(fila, "C").Value = IIf(precioPromo > 0, precioPromo, Empty)
    ws.Cells(fila, "D").Value = IIf(precioCond > 0, cantCond, Empty)
    ws.Cells(fila, "E").Value = IIf(precioCond > 0, precioCond, Empty)
    ws.Cells(fila, "F").Value = Date
    
    CrearPromocion = True
End Function

'------------------------------------------------------------
' ACTUALIZAR: modifica una promoción existente.
' También refresca Precio_Original con el precio actual de Inventario.
'------------------------------------------------------------
Public Function ActualizarPromocion(ByVal descripcion As String, _
                                    ByVal precioPromo As Double, _
                                    ByVal cantCond As Long, _
                                    ByVal precioCond As Double, _
                                    ByRef mensajeError As String) As Boolean
    Dim ws As Worksheet
    Dim fila As Long
    Dim precioOriginal As Double
    
    mensajeError = ""
    
    fila = ObtenerFilaPromocion(descripcion)
    If fila = 0 Then
        mensajeError = "La promoción no existe (pudo haber sido borrada)."
        Exit Function
    End If
    
    precioOriginal = ObtenerPrecioDetalleInventario(descripcion)
    If precioOriginal <= 0 Then
        mensajeError = "No se pudo leer el precio actual del producto en Inventario."
        Exit Function
    End If
    
    mensajeError = ValidarDatosPromocion(precioOriginal, precioPromo, cantCond, precioCond)
    If mensajeError <> "" Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets(HOJA_PROMOCIONES)
    ws.Cells(fila, "B").Value = precioOriginal
    ws.Cells(fila, "C").Value = IIf(precioPromo > 0, precioPromo, Empty)
    ws.Cells(fila, "D").Value = IIf(precioCond > 0, cantCond, Empty)
    ws.Cells(fila, "E").Value = IIf(precioCond > 0, precioCond, Empty)
    
    ActualizarPromocion = True
End Function

'------------------------------------------------------------
' BORRAR: elimina la FILA completa, así no queda ningún precio
' viejo que pueda chocar con UserForm2.
'------------------------------------------------------------
Public Function EliminarPromocion(ByVal descripcion As String) As Boolean
    Dim fila As Long
    
    fila = ObtenerFilaPromocion(descripcion)
    If fila = 0 Then Exit Function
    
    ThisWorkbook.Worksheets(HOJA_PROMOCIONES).Rows(fila).Delete
    EliminarPromocion = True
End Function

'------------------------------------------------------------
' LISTA para UserForm15 (pestaña 2)
' El ListBox debe tener ColumnCount = 6
'   0 Descripción | 1 Precio original | 2 Precio promoción |
'   3 Cantidad condición | 4 Precio condición | 5 Fecha
'------------------------------------------------------------
Public Sub CargarListaPromociones(ByRef lista As Object)
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    
    lista.Clear
    If Not ExisteHojaPromociones() Then Exit Sub
    
    Set ws = ThisWorkbook.Worksheets(HOJA_PROMOCIONES)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To ultimaFila
        If Trim(CStr(ws.Cells(i, "A").Value)) <> "" Then
            With lista
                .AddItem
                .List(.ListCount - 1, 0) = CStr(ws.Cells(i, "A").Value)
                .List(.ListCount - 1, 1) = Format(Num(ws.Cells(i, "B").Value), "0")
                .List(.ListCount - 1, 2) = IIf(Num(ws.Cells(i, "C").Value) > 0, Format(Num(ws.Cells(i, "C").Value), "0"), "")
                .List(.ListCount - 1, 3) = IIf(Num(ws.Cells(i, "D").Value) > 0, CStr(CLng(Num(ws.Cells(i, "D").Value))), "")
                .List(.ListCount - 1, 4) = IIf(Num(ws.Cells(i, "E").Value) > 0, Format(Num(ws.Cells(i, "E").Value), "0"), "")
                If IsDate(ws.Cells(i, "F").Value) Then
                    .List(.ListCount - 1, 5) = Format(CDate(ws.Cells(i, "F").Value), "dd/mm/yyyy")
                End If
            End With
        End If
    Next i
End Sub

