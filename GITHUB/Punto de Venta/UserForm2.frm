VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm2 
   Caption         =   "Punto De Venta"
   ClientHeight    =   10620
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   16710
   OleObjectBlob   =   "UserForm2.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM2 - PUNTO DE VENTA
' Escalas mayoristas + promociones + FIFO (capital / ganancia)
'
' Opciones predeterminadas al abrir: optCompraDetalle y optEfectivo
'
' Inventario: A-L (precios) + M Costo_Unitario_Ref + N Tiene_Costo
' Detalle Ventas (nuevas):
'   L Capital_Linea | M Unidades_Sin_Costo | N Ganancia_Linea
' Resumen Diario (nuevas):
'   O Capital_Recuperado | P Ganancia_Bruta | Q Ventas_Sin_Costo
'
' Requiere: modPromociones, modLotes, modInventario / modVentas
'============================================================

Private indiceEdicion As Long
Private cargandoProducto As Boolean
Private ultimoPrecioEscala As Double

Private Const CANT_3_PIEZAS As Long = 3
Private Const CANT_MEDIA_DOCENA As Long = 6
Private Const CANT_1_DOCENA As Long = 12
Private Const CANT_3_DOCENAS As Long = 36
Private Const CANT_5_DOCENAS As Long = 60

'------------------------------------------------------------
' INICIALIZACIÓN
'------------------------------------------------------------
Private Sub UserForm_Initialize()
    indiceEdicion = -1
    cargandoProducto = False
    
    Call ConfigurarListBox
    Call CargarProductosCombo
    Call LimpiarFormularioCompleto
    
    Call EstablecerOpcionesPredeterminadas
    Me.cmbProducto.SetFocus
End Sub

'------------------------------------------------------------
' Cada vez que se muestra el formulario: si no hay nada en curso,
' vuelve a dejar Detalle y Efectivo seleccionados
'------------------------------------------------------------
Private Sub UserForm_Activate()
    If Me.lstCompra.ListCount = 0 And Me.cmbProducto.ListIndex = -1 Then
        Call EstablecerOpcionesPredeterminadas
    End If
End Sub

Public Sub EstablecerOpcionesPredeterminadas()
    Dim estadoPrevio As Boolean
    
    ' Evita que los eventos _Click recalculen precios mientras se marcan
    estadoPrevio = cargandoProducto
    cargandoProducto = True
    
    Me.optCompraDetalle.Value = True
    Me.optCompraMayorista.Value = False
    
    Me.optEfectivo.Value = True
    Me.optTerminalPOS.Value = False
    
    Me.txtPagoCliente.Enabled = True
    Me.txtCambio.Enabled = True
    
    cargandoProducto = estadoPrevio
End Sub

Private Sub ConfigurarListBox()
    With Me.lstCompra
        .Clear
        .ColumnCount = 7
        .ColumnWidths = "120;55;55;50;55;40;60"
        .ColumnHeads = False
    End With
End Sub

Private Sub CargarProductosCombo()
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    
    Me.cmbProducto.Clear
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Inventario")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ultimaFila < 2 Then Exit Sub
    
    For i = 2 To ultimaFila
        If Trim(CStr(ws.Cells(i, "A").Value)) <> "" Then
            Me.cmbProducto.AddItem Trim(CStr(ws.Cells(i, "A").Value))
        End If
    Next i
End Sub

'------------------------------------------------------------
' SOLO NÚMEROS ENTEROS
'------------------------------------------------------------
Private Sub txtRebaja_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtPrecioAplicado_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtCantidad_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtPagoCliente_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

'------------------------------------------------------------
' TIPO DE COMPRA
'------------------------------------------------------------
Private Sub optCompraDetalle_Click()
    Call ActualizarPrecioSegunTipo
End Sub

Private Sub optCompraMayorista_Click()
    Call ActualizarPrecioSegunTipo
End Sub

Private Sub ActualizarPrecioSegunTipo()
    If cargandoProducto Then Exit Sub
    If Me.cmbProducto.ListIndex = -1 Then Exit Sub
    Call CargarDatosProducto(True)
End Sub

'------------------------------------------------------------
' PRODUCTO
'------------------------------------------------------------
Private Sub cmbProducto_Change()
    If cargandoProducto Then Exit Sub
    If Me.cmbProducto.ListIndex = -1 Then Exit Sub
    Call CargarDatosProducto(False)
End Sub

Private Sub CargarDatosProducto(Optional ByVal conservarCantidad As Boolean = False)
    Dim esMayorista As Boolean
    Dim cantidad As Long
    
    If Me.cmbProducto.ListIndex = -1 Then Exit Sub
    
    esMayorista = Me.optCompraMayorista.Value
    
    cantidad = 1
    If conservarCantidad Then
        If IsNumeric(Me.txtCantidad.Value) Then
            If CLng(Val(Me.txtCantidad.Value)) > 0 Then cantidad = CLng(Val(Me.txtCantidad.Value))
        End If
    End If
    
    Call AplicarPreciosSegunEscala(Me.cmbProducto.Value, cantidad, esMayorista)
    Me.txtCantidad.Value = CStr(cantidad)
    
    Call CalcularSubtotalArticulo
End Sub

Private Sub AplicarPreciosSegunEscala(ByVal producto As String, _
                                      ByVal cantidad As Long, _
                                      ByVal esMayorista As Boolean)
    Dim precioDetalle As Double
    Dim precioEscala As Double
    Dim precioBase As Double
    Dim rebajaPorPieza As Double
    Dim precioPromo As Double
    Dim precioOrigPromo As Double
    Dim textoPromo As String
    
    precioDetalle = ObtenerPrecioDetalle(producto)
    textoPromo = ""
    
    If esMayorista Then
        precioEscala = ObtenerPrecioPorCantidad(producto, cantidad, True)
        precioBase = precioDetalle
        If precioEscala > precioBase Then precioBase = precioEscala
    Else
        precioBase = precioDetalle
        precioPromo = ObtenerPrecioPromocion(producto, cantidad, precioOrigPromo, textoPromo)
        If precioPromo > 0 Then
            precioEscala = precioPromo
        Else
            precioEscala = precioDetalle
        End If
    End If
    
    rebajaPorPieza = precioBase - precioEscala
    If rebajaPorPieza < 0 Then rebajaPorPieza = 0
    
    ultimoPrecioEscala = precioEscala
    
    Me.lblPromocion.Caption = textoPromo
    Me.txtPrecioOriginal.Value = Format(precioBase, "0")
    Me.txtRebaja.Value = Format(rebajaPorPieza, "0")
    Me.txtPrecioAplicado.Value = Format(precioEscala, "0")
End Sub

'------------------------------------------------------------
' PRECIOS MAYORISTAS / DETALLE
'------------------------------------------------------------
Private Function BuscarFilaInventario(ByVal producto As String) As Long
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim f As Long
    
    If Not ExisteHoja("Inventario") Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets("Inventario")
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For f = 2 To ultimaFila
        If StrComp(Trim(CStr(ws.Cells(f, "A").Value)), Trim(producto), vbTextCompare) = 0 Then
            BuscarFilaInventario = f
            Exit Function
        End If
    Next f
End Function

Private Function LeerNumero(ByVal valor As Variant) As Double
    If IsError(valor) Then Exit Function
    If IsNumeric(valor) Then LeerNumero = CDbl(valor)
End Function

Private Function ObtenerPrecioDetalle(ByVal producto As String) As Double
    Dim fila As Long
    fila = BuscarFilaInventario(producto)
    If fila = 0 Then Exit Function
    ObtenerPrecioDetalle = LeerNumero(ThisWorkbook.Worksheets("Inventario").Cells(fila, "C").Value)
End Function

Private Function ObtenerPrecioPorCantidad(ByVal producto As String, _
                                          ByVal cantidad As Long, _
                                          ByVal esMayorista As Boolean) As Double
    Dim ws As Worksheet
    Dim fila As Long
    Dim precioDetalle As Double
    Dim precioEscala As Double
    Dim umbrales As Variant
    Dim columnas As Variant
    Dim inicio As Long
    Dim i As Long
    
    fila = BuscarFilaInventario(producto)
    If fila = 0 Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets("Inventario")
    precioDetalle = LeerNumero(ws.Cells(fila, "C").Value)
    
    If Not esMayorista Then
        ObtenerPrecioPorCantidad = precioDetalle
        Exit Function
    End If
    
    umbrales = Array(CANT_5_DOCENAS, CANT_3_DOCENAS, CANT_1_DOCENA, CANT_MEDIA_DOCENA, CANT_3_PIEZAS)
    columnas = Array("L", "K", "J", "E", "D")
    
    inicio = -1
    For i = 0 To 4
        If cantidad >= umbrales(i) Then
            inicio = i
            Exit For
        End If
    Next i
    
    If inicio = -1 Then
        ObtenerPrecioPorCantidad = precioDetalle
        Exit Function
    End If
    
    For i = inicio To 4
        precioEscala = LeerNumero(ws.Cells(fila, columnas(i)).Value)
        If precioEscala > 0 Then
            ObtenerPrecioPorCantidad = precioEscala
            Exit Function
        End If
    Next i
    
    ObtenerPrecioPorCantidad = precioDetalle
End Function

Private Function PrecioEscalaVigente(ByVal producto As String, _
                                     ByVal cantidad As Long, _
                                     ByVal esMayorista As Boolean) As Double
    Dim precioPromo As Double
    Dim precioOrigPromo As Double
    Dim textoPromo As String
    
    If esMayorista Then
        PrecioEscalaVigente = ObtenerPrecioPorCantidad(producto, cantidad, True)
        Exit Function
    End If
    
    precioPromo = ObtenerPrecioPromocion(producto, cantidad, precioOrigPromo, textoPromo)
    If precioPromo > 0 Then
        PrecioEscalaVigente = precioPromo
    Else
        PrecioEscalaVigente = ObtenerPrecioDetalle(producto)
    End If
End Function

Private Sub ActualizarPrecioPorCantidad()
    Dim cantidad As Long
    Dim precio As Double
    Dim esMayorista As Boolean
    
    If Me.cmbProducto.ListIndex = -1 Then Exit Sub
    
    esMayorista = Me.optCompraMayorista.Value
    
    cantidad = 0
    If IsNumeric(Me.txtCantidad.Value) Then cantidad = CLng(Val(Me.txtCantidad.Value))
    
    precio = PrecioEscalaVigente(Me.cmbProducto.Value, cantidad, esMayorista)
    If precio <= 0 Then Exit Sub
    
    If precio <> ultimoPrecioEscala Then
        Call AplicarPreciosSegunEscala(Me.cmbProducto.Value, cantidad, esMayorista)
    End If
End Sub

'------------------------------------------------------------
' CÁLCULOS AUTOMÁTICOS
'------------------------------------------------------------
Private Sub txtRebaja_Change()
    Call CalcularPrecioAplicado
End Sub

Private Sub txtPrecioAplicado_Change()
    Call CalcularRebajaDesdePrecioAplicado
End Sub

Private Sub txtCantidad_Change()
    If cargandoProducto Then Exit Sub
    Call ActualizarPrecioPorCantidad
    Call CalcularSubtotalArticulo
End Sub

Private Sub CalcularPrecioAplicado()
    Dim precioOrig As Double
    Dim rebaja As Double
    Dim precioAplicado As Double
    
    On Error Resume Next
    precioOrig = CDbl(Me.txtPrecioOriginal.Value)
    rebaja = CDbl(Me.txtRebaja.Value)
    On Error GoTo 0
    
    If rebaja < 0 Then rebaja = 0
    If rebaja > precioOrig Then rebaja = precioOrig
    
    precioAplicado = precioOrig - rebaja
    Me.txtPrecioAplicado.Value = Format(precioAplicado, "0")
    Call CalcularSubtotalArticulo
End Sub

Private Sub CalcularRebajaDesdePrecioAplicado()
    Dim precioOrig As Double
    Dim precioAplicado As Double
    Dim rebaja As Double
    
    On Error Resume Next
    precioOrig = CDbl(Me.txtPrecioOriginal.Value)
    precioAplicado = CDbl(Me.txtPrecioAplicado.Value)
    On Error GoTo 0
    
    If precioAplicado < 0 Then precioAplicado = 0
    If precioAplicado > precioOrig Then precioAplicado = precioOrig
    
    rebaja = precioOrig - precioAplicado
    Me.txtRebaja.Value = Format(rebaja, "0")
    Call CalcularSubtotalArticulo
End Sub

Private Sub CalcularSubtotalArticulo()
    Dim precioAplicado As Double
    Dim cantidad As Long
    Dim subtotal As Double
    
    On Error Resume Next
    precioAplicado = CDbl(Me.txtPrecioAplicado.Value)
    cantidad = CLng(Me.txtCantidad.Value)
    On Error GoTo 0
    
    If cantidad < 0 Then cantidad = 0
    subtotal = precioAplicado * cantidad
    Me.txtSubtotal.Value = Format(subtotal, "0")
End Sub

'------------------------------------------------------------
' AGREGAR A LA COMPRA
'------------------------------------------------------------
Private Sub btnAgregarCompra_Click()
    Dim producto As String
    Dim tipoCompra As String
    Dim precioOrig As Double
    Dim rebaja As Double
    Dim precioAplicado As Double
    Dim cantidad As Long
    Dim subtotal As Double
    Dim existencias As Long
    Dim cantidadYaEnCarrito As Long
    Dim i As Long
    Dim maxRebajaPermitida As Double
    Dim esDetalle As Boolean
    
    If Me.cmbProducto.ListIndex = -1 Then
        MsgBox "Seleccione un producto.", vbExclamation, "Validación"
        Me.cmbProducto.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtCantidad.Value) Or CLng(Val(Me.txtCantidad.Value)) <= 0 Then
        MsgBox "La cantidad debe ser un número mayor que cero.", vbExclamation, "Validación"
        Me.txtCantidad.SetFocus
        Exit Sub
    End If
    
    producto = Trim(Me.cmbProducto.Value)
    tipoCompra = IIf(Me.optCompraMayorista.Value, "Mayorista", "Detalle")
    esDetalle = Me.optCompraDetalle.Value
    
    On Error Resume Next
    precioOrig = CDbl(Me.txtPrecioOriginal.Value)
    rebaja = CDbl(Me.txtRebaja.Value)
    precioAplicado = CDbl(Me.txtPrecioAplicado.Value)
    cantidad = CLng(Me.txtCantidad.Value)
    On Error GoTo 0
    
    subtotal = precioAplicado * cantidad
    
    ' Máx. rebaja SOLO en Detalle y SOLO si NO hay promoción activa
    If esDetalle Then
        If Not ProductoTienePromocion(producto) Then
            maxRebajaPermitida = ObtenerMaxRebaja(producto)
            If rebaja > maxRebajaPermitida Then
                MsgBox "No se puede aplicar esa rebaja." & vbCrLf & vbCrLf & _
                       "Producto: " & producto & vbCrLf & _
                       "Rebaja solicitada: L " & Format(rebaja, "0") & vbCrLf & _
                       "Máxima permitida: L " & Format(maxRebajaPermitida, "0") & vbCrLf & _
                       "Precio mínimo: L " & Format(precioOrig - maxRebajaPermitida, "0"), _
                       vbExclamation, "Restricción de rebaja (Detalle)"
                Me.txtRebaja.SetFocus
                Exit Sub
            End If
        End If
    End If
    
    existencias = ObtenerExistencias(producto)
    cantidadYaEnCarrito = 0
    
    For i = 0 To Me.lstCompra.ListCount - 1
        If StrComp(Me.lstCompra.List(i, 0), producto, vbTextCompare) = 0 Then
            If Not (indiceEdicion >= 0 And i = indiceEdicion) Then
                cantidadYaEnCarrito = cantidadYaEnCarrito + CLng(Me.lstCompra.List(i, 5))
            End If
        End If
    Next i
    
    If (cantidadYaEnCarrito + cantidad) > existencias Then
        MsgBox "Existencias insuficientes." & vbCrLf & vbCrLf & _
               "Disponibles: " & existencias & vbCrLf & _
               "Ya en carrito: " & cantidadYaEnCarrito & vbCrLf & _
               "Solicitadas: " & cantidad, vbExclamation, "Stock insuficiente"
        Exit Sub
    End If
    
    If indiceEdicion >= 0 Then
        With Me.lstCompra
            .List(indiceEdicion, 0) = producto
            .List(indiceEdicion, 1) = tipoCompra
            .List(indiceEdicion, 2) = Format(precioOrig, "0")
            .List(indiceEdicion, 3) = Format(rebaja, "0")
            .List(indiceEdicion, 4) = Format(precioAplicado, "0")
            .List(indiceEdicion, 5) = cantidad
            .List(indiceEdicion, 6) = Format(subtotal, "0")
        End With
        indiceEdicion = -1
        Me.btnAgregarCompra.Caption = "Agregar a la compra"
    Else
        Dim encontrado As Boolean
        encontrado = False
        
        For i = 0 To Me.lstCompra.ListCount - 1
            If StrComp(Me.lstCompra.List(i, 0), producto, vbTextCompare) = 0 And _
               Me.lstCompra.List(i, 1) = tipoCompra And _
               CDbl(Me.lstCompra.List(i, 2)) = precioOrig And _
               CDbl(Me.lstCompra.List(i, 3)) = rebaja Then
                
                Dim nuevaCant As Long
                nuevaCant = CLng(Me.lstCompra.List(i, 5)) + cantidad
                Me.lstCompra.List(i, 5) = nuevaCant
                Me.lstCompra.List(i, 6) = Format(precioAplicado * nuevaCant, "0")
                encontrado = True
                Exit For
            End If
        Next i
        
        If Not encontrado Then
            With Me.lstCompra
                .AddItem
                .List(.ListCount - 1, 0) = producto
                .List(.ListCount - 1, 1) = tipoCompra
                .List(.ListCount - 1, 2) = Format(precioOrig, "0")
                .List(.ListCount - 1, 3) = Format(rebaja, "0")
                .List(.ListCount - 1, 4) = Format(precioAplicado, "0")
                .List(.ListCount - 1, 5) = cantidad
                .List(.ListCount - 1, 6) = Format(subtotal, "0")
            End With
        End If
    End If
    
    Call CalcularTotales
    Call LimpiarCamposProducto
    Me.cmbProducto.SetFocus
End Sub

'------------------------------------------------------------
' EDITAR / ELIMINAR DEL CARRITO
'------------------------------------------------------------
Private Sub btnEliminarArticulo_Click()
    Dim idx As Long
    
    If Me.lstCompra.ListIndex = -1 Then
        MsgBox "Seleccione un artículo del carrito.", vbExclamation
        Exit Sub
    End If
    
    idx = Me.lstCompra.ListIndex
    Me.lstCompra.RemoveItem idx
    
    If indiceEdicion = idx Then
        indiceEdicion = -1
        Me.btnAgregarCompra.Caption = "Agregar a la compra"
        Call LimpiarCamposProducto
    ElseIf indiceEdicion > idx Then
        indiceEdicion = indiceEdicion - 1
    End If
    
    Call CalcularTotales
End Sub

Private Sub btnLimpiarCampos_Click()
    Call LimpiarCamposProducto
    indiceEdicion = -1
    Me.btnAgregarCompra.Caption = "Agregar a la compra"
    Me.cmbProducto.SetFocus
End Sub

Private Sub lstCompra_Click()
    Dim idx As Long
    If Me.lstCompra.ListIndex = -1 Then Exit Sub
    
    idx = Me.lstCompra.ListIndex
    indiceEdicion = idx
    Me.btnAgregarCompra.Caption = "Actualizar artículo"
    
    cargandoProducto = True
    Me.cmbProducto.Value = Me.lstCompra.List(idx, 0)
    
    If Me.lstCompra.List(idx, 1) = "Mayorista" Then
        Me.optCompraMayorista.Value = True
    Else
        Me.optCompraDetalle.Value = True
    End If
    
    Me.txtPrecioOriginal.Value = Me.lstCompra.List(idx, 2)
    Me.txtRebaja.Value = Me.lstCompra.List(idx, 3)
    Me.txtPrecioAplicado.Value = Me.lstCompra.List(idx, 4)
    Me.txtCantidad.Value = Me.lstCompra.List(idx, 5)
    Me.txtSubtotal.Value = Me.lstCompra.List(idx, 6)
    
    ultimoPrecioEscala = PrecioEscalaVigente(CStr(Me.lstCompra.List(idx, 0)), _
                         CLng(Val(Me.lstCompra.List(idx, 5))), Me.optCompraMayorista.Value)
    Call MostrarPromocionActiva(CStr(Me.lstCompra.List(idx, 0)), _
                         CLng(Val(Me.lstCompra.List(idx, 5))), Me.optCompraMayorista.Value)
    cargandoProducto = False
End Sub

'------------------------------------------------------------
' TOTALES
'------------------------------------------------------------
Private Sub CalcularTotales()
    Dim i As Long
    Dim totalCompra As Double
    Dim TotalRebajas As Double
    
    totalCompra = 0
    TotalRebajas = 0
    
    For i = 0 To Me.lstCompra.ListCount - 1
        totalCompra = totalCompra + CDbl(Me.lstCompra.List(i, 6))
        TotalRebajas = TotalRebajas + (CDbl(Me.lstCompra.List(i, 3)) * CLng(Me.lstCompra.List(i, 5)))
    Next i
    
    Me.txtTotalCompra.Value = Format(totalCompra, "0")
    Me.txtTotalRebajas.Value = Format(TotalRebajas, "0")
    Call CalcularCambio
End Sub

'------------------------------------------------------------
' PAGO Y CAMBIO
'------------------------------------------------------------
Private Sub optEfectivo_Click()
    Me.txtPagoCliente.Enabled = True
    Me.txtCambio.Enabled = True
End Sub

Private Sub optTerminalPOS_Click()
    Me.txtPagoCliente.Value = ""
    Me.txtCambio.Value = ""
    Me.txtPagoCliente.Enabled = False
    Me.txtCambio.Enabled = False
End Sub

Private Sub txtPagoCliente_Change()
    Call CalcularCambio
End Sub

Private Sub CalcularCambio()
    Dim total As Double
    Dim pago As Double
    Dim cambio As Double
    
    On Error Resume Next
    total = CDbl(Me.txtTotalCompra.Value)
    pago = CDbl(Me.txtPagoCliente.Value)
    On Error GoTo 0
    
    If Me.optTerminalPOS.Value Then
        Me.txtCambio.Value = ""
        Exit Sub
    End If
    
    If pago = 0 Then
        Me.txtCambio.Value = ""
        Exit Sub
    End If
    
    cambio = pago - total
    If cambio < 0 Then
        Me.txtCambio.Value = "Faltan " & Format(Abs(cambio), "0")
    Else
        Me.txtCambio.Value = Format(cambio, "0")
    End If
End Sub

'------------------------------------------------------------
' EXPORTAR VENTA (+ FIFO capital / ganancia)
'------------------------------------------------------------
Private Sub btnExportarVenta_Click()
    Dim numeroVenta As String
    Dim fechaVenta As Date
    Dim horaVenta As Date
    Dim tipoCompra As String
    Dim metodoPago As String
    Dim totalCompra As Double
    Dim TotalRebajas As Double
    Dim subtotalOriginal As Double
    Dim i As Long, f As Long
    Dim unidadesTotales As Long
    Dim productoMasVendido As String
    Dim maxCantidad As Long, cantTemp As Long
    Dim wsVentas As Worksheet, wsDetalle As Worksheet, wsInv As Worksheet
    Dim filaVenta As Long, filaDetalle As Long, filaInv As Long
    Dim existAnt As Long, existNueva As Long, cantVendida As Long, stockMin As Long
    Dim producto As String
    Dim nombreCliente As String, telefonoCliente As String, productoInteresado As String
    
    ' FIFO / costos
    Dim capitalLinea As Double
    Dim udsSinCosto As Long
    Dim gananciaLinea As Double
    Dim ingresoLinea As Double
    Dim msgFIFO As String
    Dim capitalVenta As Double
    Dim gananciaVenta As Double
    Dim montoSinCostoVenta As Double
    Dim precioAplicadoLinea As Double
    
    On Error GoTo ManejarError
    
    If Me.lstCompra.ListCount = 0 Then
        MsgBox "El carrito está vacío.", vbExclamation, "Validación"
        Exit Sub
    End If
    
    If Not Me.optEfectivo.Value And Not Me.optTerminalPOS.Value Then
        MsgBox "Seleccione el método de pago.", vbExclamation, "Validación"
        Exit Sub
    End If
    
    On Error Resume Next
    totalCompra = CDbl(Me.txtTotalCompra.Value)
    TotalRebajas = CDbl(Me.txtTotalRebajas.Value)
    On Error GoTo ManejarError
    
    If totalCompra <= 0 Then
        MsgBox "El total debe ser mayor que cero.", vbExclamation, "Validación"
        Exit Sub
    End If
    
    If Me.optEfectivo.Value Then
        If Not IsNumeric(Me.txtPagoCliente.Value) Or CDbl(Val(Me.txtPagoCliente.Value)) < totalCompra Then
            MsgBox "El pago del cliente es insuficiente o no es válido.", vbExclamation, "Validación"
            Me.txtPagoCliente.SetFocus
            Exit Sub
        End If
    End If
    
    If Not ExisteHoja("Inventario") Then MsgBox "Falta hoja Inventario.", vbCritical: Exit Sub
    If Not ExisteHoja("Ventas") Then MsgBox "Falta hoja Ventas.", vbCritical: Exit Sub
    If Not ExisteHoja("Detalle Ventas") Then MsgBox "Falta hoja Detalle Ventas.", vbCritical: Exit Sub
    
    For i = 0 To Me.lstCompra.ListCount - 1
        producto = CStr(Me.lstCompra.List(i, 0))
        cantVendida = CLng(Me.lstCompra.List(i, 5))
        If cantVendida > ObtenerExistencias(producto) Then
            MsgBox "Stock insuficiente para: " & producto, vbExclamation, "Stock"
            Exit Sub
        End If
    Next i
    
    Application.ScreenUpdating = False
    
    numeroVenta = GenerarNumeroVenta()
    fechaVenta = FechaOperativa()
    horaVenta = Time
    tipoCompra = IIf(Me.optCompraMayorista.Value, "Mayorista", "Detalle")
    metodoPago = IIf(Me.optEfectivo.Value, "Efectivo", "Terminal POS")
    
    nombreCliente = Trim(Me.txtNombreCliente.Value)
    telefonoCliente = Trim(Me.txtTelefonoCliente.Value)
    productoInteresado = Trim(Me.txtProductoInteresado.Value)
    
    subtotalOriginal = 0
    unidadesTotales = 0
    maxCantidad = 0
    productoMasVendido = ""
    capitalVenta = 0
    gananciaVenta = 0
    montoSinCostoVenta = 0
    
    For i = 0 To Me.lstCompra.ListCount - 1
        subtotalOriginal = subtotalOriginal + (CDbl(Me.lstCompra.List(i, 2)) * CLng(Me.lstCompra.List(i, 5)))
        unidadesTotales = unidadesTotales + CLng(Me.lstCompra.List(i, 5))
        cantTemp = CLng(Me.lstCompra.List(i, 5))
        If cantTemp > maxCantidad Then
            maxCantidad = cantTemp
            productoMasVendido = CStr(Me.lstCompra.List(i, 0))
        End If
    Next i
    
    '----- 1. VENTAS -----
    Set wsVentas = ThisWorkbook.Worksheets("Ventas")
    filaVenta = wsVentas.Cells(wsVentas.Rows.Count, "A").End(xlUp).Row + 1
    If filaVenta < 2 Then filaVenta = 2
    
    wsVentas.Cells(filaVenta, "A").Value = numeroVenta
    wsVentas.Cells(filaVenta, "B").Value = fechaVenta
    wsVentas.Cells(filaVenta, "C").Value = horaVenta
    wsVentas.Cells(filaVenta, "D").Value = tipoCompra
    wsVentas.Cells(filaVenta, "E").Value = metodoPago
    wsVentas.Cells(filaVenta, "F").Value = subtotalOriginal
    wsVentas.Cells(filaVenta, "G").Value = TotalRebajas
    wsVentas.Cells(filaVenta, "H").Value = totalCompra
    
    '----- 2. DETALLE + INVENTARIO + FIFO -----
    Set wsDetalle = ThisWorkbook.Worksheets("Detalle Ventas")
    Set wsInv = ThisWorkbook.Worksheets("Inventario")
    
    For i = 0 To Me.lstCompra.ListCount - 1
        producto = CStr(Me.lstCompra.List(i, 0))
        cantVendida = CLng(Me.lstCompra.List(i, 5))
        precioAplicadoLinea = CDbl(Me.lstCompra.List(i, 4))
        ingresoLinea = CDbl(Me.lstCompra.List(i, 6))
        
        ' Consumir lotes FIFO y obtener capital de la línea
        capitalLinea = 0
        udsSinCosto = 0
        msgFIFO = ""
        On Error Resume Next
        Call ConsumirFIFO(producto, cantVendida, capitalLinea, udsSinCosto, msgFIFO)
        On Error GoTo ManejarError
        
        gananciaLinea = ingresoLinea - capitalLinea
        
        capitalVenta = capitalVenta + capitalLinea
        gananciaVenta = gananciaVenta + gananciaLinea
        If udsSinCosto > 0 Then
            montoSinCostoVenta = montoSinCostoVenta + (precioAplicadoLinea * udsSinCosto)
        End If
        
        filaDetalle = wsDetalle.Cells(wsDetalle.Rows.Count, "A").End(xlUp).Row + 1
        If filaDetalle < 2 Then filaDetalle = 2
        
        wsDetalle.Cells(filaDetalle, "A").Value = numeroVenta
        wsDetalle.Cells(filaDetalle, "B").Value = fechaVenta
        wsDetalle.Cells(filaDetalle, "C").Value = producto
        wsDetalle.Cells(filaDetalle, "D").Value = Me.lstCompra.List(i, 1)
        wsDetalle.Cells(filaDetalle, "E").Value = CDbl(Me.lstCompra.List(i, 2))
        wsDetalle.Cells(filaDetalle, "F").Value = CDbl(Me.lstCompra.List(i, 3))
        wsDetalle.Cells(filaDetalle, "G").Value = precioAplicadoLinea
        wsDetalle.Cells(filaDetalle, "H").Value = cantVendida
        wsDetalle.Cells(filaDetalle, "I").Value = CDbl(Me.lstCompra.List(i, 2)) * cantVendida
        wsDetalle.Cells(filaDetalle, "J").Value = CDbl(Me.lstCompra.List(i, 3)) * cantVendida
        wsDetalle.Cells(filaDetalle, "K").Value = ingresoLinea
        ' Nuevas columnas de costo / ganancia
        wsDetalle.Cells(filaDetalle, "L").Value = capitalLinea
        wsDetalle.Cells(filaDetalle, "M").Value = udsSinCosto
        wsDetalle.Cells(filaDetalle, "N").Value = gananciaLinea
        
        filaInv = 0
        For f = 2 To wsInv.Cells(wsInv.Rows.Count, "A").End(xlUp).Row
            If StrComp(Trim(CStr(wsInv.Cells(f, "A").Value)), Trim(producto), vbTextCompare) = 0 Then
                filaInv = f
                Exit For
            End If
        Next f
        
        If filaInv = 0 Then
            Err.Raise 1001, , "Producto no encontrado en Inventario: " & producto
        End If
        
        existAnt = CLng(Val(wsInv.Cells(filaInv, "B").Value))
        existNueva = existAnt - cantVendida
        If existNueva < 0 Then existNueva = 0
        wsInv.Cells(filaInv, "B").Value = existNueva
        
        stockMin = 0
        On Error Resume Next
        stockMin = CLng(Val(wsInv.Cells(filaInv, "F").Value))
        On Error GoTo ManejarError
        
        If existNueva <= 0 Then
            wsInv.Cells(filaInv, "H").Value = "AGOTADO"
        ElseIf existNueva <= stockMin Then
            wsInv.Cells(filaInv, "H").Value = "STOCK BAJO"
        Else
            wsInv.Cells(filaInv, "H").Value = "ACTIVO"
        End If
        
        On Error Resume Next
        Call RegistrarMovimientoInventario(producto, "VENTA", 0, cantVendida, existAnt, existNueva, "Venta " & numeroVenta, numeroVenta)
        Call ActualizarReferenciaCostoInventario(producto)
        On Error GoTo ManejarError
    Next i
    
    '----- 3. CAJA DIARIA -----
    Call GuardarEnCajaDiaria(fechaVenta, IIf(Me.optEfectivo.Value, totalCompra, 0))
    
    '----- 4. RESUMEN DIARIO (incluye capital y ganancia) -----
    Call GuardarEnResumenDiario(fechaVenta, totalCompra, TotalRebajas, Me.optEfectivo.Value, _
                                unidadesTotales, productoMasVendido, maxCantidad, _
                                capitalVenta, gananciaVenta, montoSinCostoVenta)
    
    '----- 5. NÚMEROS CLIENTES -----
    If nombreCliente <> "" Or telefonoCliente <> "" Or productoInteresado <> "" Then
        Call GuardarNumeroCliente(nombreCliente, telefonoCliente, productoInteresado)
    End If
    
    Application.ScreenUpdating = True
    
    MsgBox "Venta registrada correctamente." & vbCrLf & vbCrLf & _
           "Número: " & numeroVenta & vbCrLf & _
           "Total: L " & Format(totalCompra, "#,##0") & vbCrLf & _
           "Capital recuperado: L " & Format(capitalVenta, "#,##0") & vbCrLf & _
           "Ganancia bruta: L " & Format(gananciaVenta, "#,##0") & vbCrLf & _
           "Método: " & metodoPago, vbInformation, "Venta exitosa"
    
    Call LimpiarFormularioCompleto
    Exit Sub
    
ManejarError:
    Application.ScreenUpdating = True
    MsgBox "Error al exportar la venta:" & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical, "Error"
End Sub

'------------------------------------------------------------
' AUXILIARES LOCALES
'------------------------------------------------------------
Private Function ExisteHoja(ByVal nombre As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nombre)
    On Error GoTo 0
    ExisteHoja = Not ws Is Nothing
End Function

Private Sub GuardarEnCajaDiaria(ByVal fecha As Date, _
                                ByVal montoEfectivo As Double)

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim fila As Long
    Dim saldoInicial As Double
    Dim ventasEfectivo As Double
    Dim egresos As Double
    Dim depositos As Double

    If Not ExisteHoja("Caja Diaria") Then Exit Sub

    Set ws = ThisWorkbook.Worksheets("Caja Diaria")

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    fila = 0

    ' Buscar el registro correspondiente a la fecha.
    For i = 2 To ultimaFila

        If IsDate(ws.Cells(i, "A").Value) Then

            If CLng(CDate(ws.Cells(i, "A").Value)) = CLng(fecha) Then
                fila = i
                Exit For
            End If

        End If

    Next i

    ' Si no existe, utilizar la siguiente fila.
    If fila = 0 Then

        fila = Application.Max(ultimaFila + 1, 2)

        ' Conservar el saldo inicial preparado por CierreDeCaja.
        If IsNumeric(ws.Cells(fila, "B").Value) Then
            saldoInicial = CDbl(ws.Cells(fila, "B").Value)
        Else
            saldoInicial = 0
        End If

        ws.Cells(fila, "A").Value = fecha
        ws.Cells(fila, "B").Value = saldoInicial

        ws.Cells(fila, "C").Value = 0
        ws.Cells(fila, "D").Value = 0
        ws.Cells(fila, "E").Value = 0

    End If

    ' Recuperar los valores existentes.
    saldoInicial = 0
    ventasEfectivo = 0
    egresos = 0
    depositos = 0

    If IsNumeric(ws.Cells(fila, "B").Value) Then
        saldoInicial = CDbl(ws.Cells(fila, "B").Value)
    End If

    If IsNumeric(ws.Cells(fila, "C").Value) Then
        ventasEfectivo = CDbl(ws.Cells(fila, "C").Value)
    End If

    If IsNumeric(ws.Cells(fila, "D").Value) Then
        egresos = CDbl(ws.Cells(fila, "D").Value)
    End If

    If IsNumeric(ws.Cells(fila, "E").Value) Then
        depositos = CDbl(ws.Cells(fila, "E").Value)
    End If

    ' Acumular la venta en efectivo.
    ventasEfectivo = ventasEfectivo + montoEfectivo

    ws.Cells(fila, "C").Value = ventasEfectivo

    ' Recalcular saldo final.
    ws.Cells(fila, "F").Value = _
        saldoInicial + ventasEfectivo - egresos - depositos

    ws.Cells(fila, "F").NumberFormat = "#,##0.00"

End Sub
Private Sub GuardarEnResumenDiario(ByVal fecha As Date, _
                                   ByVal totalVenta As Double, _
                                   ByVal TotalRebajas As Double, _
                                   ByVal esEfectivo As Boolean, _
                                   ByVal Unidades As Long, _
                                   ByVal ProductoTop As String, _
                                   ByVal CantTop As Long, _
                                   Optional ByVal capital As Double = 0, _
                                   Optional ByVal ganancia As Double = 0, _
                                   Optional ByVal VentasSinCosto As Double = 0)

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim fila As Long

    If Not ExisteHoja("Resumen Diario") Then Exit Sub

    Set ws = ThisWorkbook.Worksheets("Resumen Diario")

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    fila = 0

    ' Buscar fecha existente.
    For i = 2 To ultimaFila

        If IsDate(ws.Cells(i, "A").Value) Then

            If CLng(CDate(ws.Cells(i, "A").Value)) = CLng(fecha) Then
                fila = i
                Exit For
            End If

        End If

    Next i

    ' Crear registro del día.
    If fila = 0 Then

        fila = Application.Max(ultimaFila + 1, 2)

        With ws

            .Cells(fila, "A").Value = fecha
            .Cells(fila, "B").Value = totalVenta

            .Cells(fila, "C").Value = IIf(esEfectivo, totalVenta, 0)
            .Cells(fila, "D").Value = IIf(esEfectivo, 0, totalVenta)

            .Cells(fila, "E").Value = TotalRebajas
            .Cells(fila, "F").Value = Unidades

            .Cells(fila, "G").Value = ProductoTop
            .Cells(fila, "H").Value = CantTop

            .Cells(fila, "I").Value = 0
            .Cells(fila, "J").Value = 0

            .Cells(fila, "K").Value = 0
            .Cells(fila, "L").Value = 0

            .Cells(fila, "M").Value = 1

            .Cells(fila, "O").Value = capital
            .Cells(fila, "P").Value = ganancia
            .Cells(fila, "Q").Value = VentasSinCosto

        End With

    Else

        ' Actualizar registro existente.
        With ws

            .Cells(fila, "B").Value = _
                CDbl(Val(.Cells(fila, "B").Value)) + totalVenta

            If esEfectivo Then

                .Cells(fila, "C").Value = _
                    CDbl(Val(.Cells(fila, "C").Value)) + totalVenta

            Else

                .Cells(fila, "D").Value = _
                    CDbl(Val(.Cells(fila, "D").Value)) + totalVenta

            End If

            .Cells(fila, "E").Value = _
                CDbl(Val(.Cells(fila, "E").Value)) + TotalRebajas

            .Cells(fila, "F").Value = _
                CLng(Val(.Cells(fila, "F").Value)) + Unidades

            .Cells(fila, "M").Value = _
                CLng(Val(.Cells(fila, "M").Value)) + 1

            If CantTop > CLng(Val(.Cells(fila, "H").Value)) Then

                .Cells(fila, "G").Value = ProductoTop
                .Cells(fila, "H").Value = CantTop

            End If

            .Cells(fila, "O").Value = _
                CDbl(Val(.Cells(fila, "O").Value)) + capital

            .Cells(fila, "P").Value = _
                CDbl(Val(.Cells(fila, "P").Value)) + ganancia

            .Cells(fila, "Q").Value = _
                CDbl(Val(.Cells(fila, "Q").Value)) + VentasSinCosto

        End With

    End If

    ' Sincronizar saldos desde Caja Diaria.
    Call SincronizarSaldosResumenDiario(fecha)

End Sub

Private Function ObtenerHojaClientes() As Worksheet
    Dim ws As Worksheet
    Dim nombreHoja As String
    
    For Each ws In ThisWorkbook.Worksheets
        nombreHoja = Trim(ws.Name)
        If StrComp(nombreHoja, "Números Clientes", vbTextCompare) = 0 Or _
           StrComp(nombreHoja, "Numeros Clientes", vbTextCompare) = 0 Then
            Set ObtenerHojaClientes = ws
            Exit Function
        End If
    Next ws
End Function

Private Sub GuardarNumeroCliente(ByVal nombre As String, ByVal telefono As String, ByVal producto As String)
    Dim ws As Worksheet
    Dim fila As Long
    Dim filaA As Long, filaB As Long, filaC As Long
    
    Set ws = ObtenerHojaClientes()
    
    If ws Is Nothing Then
        MsgBox "No se encontró la hoja ""Números Clientes"". " & _
               "Los datos del cliente no se guardaron.", vbExclamation, "Clientes"
        Exit Sub
    End If
    
    If Trim(CStr(ws.Cells(1, 1).Value)) = "" Then
        ws.Cells(1, 1).Value = "Nombre de cliente"
        ws.Cells(1, 2).Value = "Número de teléfono"
        ws.Cells(1, 3).Value = "Producto interesado"
    End If
    
    filaA = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    filaB = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    filaC = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    fila = Application.Max(filaA, filaB, filaC) + 1
    If fila < 2 Then fila = 2
    
    ws.Cells(fila, 2).NumberFormat = "@"
    
    ws.Cells(fila, 1).Value = nombre
    ws.Cells(fila, 2).Value = telefono
    ws.Cells(fila, 3).Value = producto
End Sub

Private Sub MostrarPromocionActiva(ByVal producto As String, _
                                   ByVal cantidad As Long, _
                                   ByVal esMayorista As Boolean)
    Dim precioOrigPromo As Double
    Dim textoPromo As String
    
    If esMayorista Then
        Me.lblPromocion.Caption = ""
        Exit Sub
    End If
    
    Call ObtenerPrecioPromocion(producto, cantidad, precioOrigPromo, textoPromo)
    Me.lblPromocion.Caption = textoPromo
End Sub

'------------------------------------------------------------
' LIMPIEZA
'------------------------------------------------------------
Private Sub LimpiarCamposProducto()
    Me.lblPromocion.Caption = ""
    Me.cmbProducto.ListIndex = -1
    Me.txtPrecioOriginal.Value = ""
    Me.txtRebaja.Value = ""
    Me.txtPrecioAplicado.Value = ""
    Me.txtCantidad.Value = ""
    Me.txtSubtotal.Value = ""
End Sub

Private Sub LimpiarFormularioCompleto()
    Call LimpiarCamposProducto
    Me.lstCompra.Clear
    Me.txtTotalCompra.Value = "0"
    Me.txtTotalRebajas.Value = "0"
    Me.txtPagoCliente.Value = ""
    Me.txtCambio.Value = ""
    Me.txtNombreCliente.Value = ""
    Me.txtTelefonoCliente.Value = ""
    Me.txtProductoInteresado.Value = ""
    indiceEdicion = -1
    Me.btnAgregarCompra.Caption = "Agregar a la compra"
    Call EstablecerOpcionesPredeterminadas
End Sub

