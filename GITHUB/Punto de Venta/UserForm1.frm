VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "Registro de Productos"
   ClientHeight    =   9750.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   16665
   OleObjectBlob   =   "UserForm1.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM1 - REGISTRO DE PRODUCTOS
' Versión con precios mayoristas por escala + costo de lote (FIFO)
'
' COLUMNAS HOJA "Inventario":
'   A Descripción          G Fecha_Registro
'   B Existencias          H Estado
'   C Precio_Detalle       I Max_Rebaja
'   D PrecioM_3 Piezas     J PrecioM_1 Docena   (12+)
'   E PrecioM_Media Docena K PrecioM_3 Docenas  (36+)
'   F Stock_Minimo         L PrecioM_5 Docenas  (60+)
'   M Costo_Unitario_Ref   N Tiene_Costo         (opcionales)
'
' Controles:
'   txtDescripcion, txtCantidad, txtPrecioDetalle,
'   txtPrecioM_3Piezas, txtPrecioM_MediaDocena, txtPrecioM_1Docena,
'   txtPrecioM_3Docenas, txtPrecioM_5Docenas,
'   txtStockMinimo, txtMaxRebaja (OPCIONAL: vacío o 0 = sin rebaja),
'   txtCostoLote, txtCostoUnitario, chkSinCosto,
'   lblGananciaUnitaria (opcional),
'   btnIngresarProducto, btnLimpiar
'
' Requiere: modLotes (CrearLote, ActualizarReferenciaCostoInventario)
'============================================================

Private Sub UserForm_Initialize()
    Call LimpiarCampos
    Me.txtDescripcion.SetFocus
End Sub

Private Sub btnIngresarProducto_Click()
    Dim ws As Worksheet
    Dim fila As Long
    Dim descripcion As String
    Dim cantidad As Long
    Dim precioDetalle As Double
    Dim precio3Piezas As Double
    Dim precioMediaDocena As Double
    Dim precio1Docena As Double
    Dim precio3Docenas As Double
    Dim precio5Docenas As Double
    Dim stockMinimo As Long
    Dim maxRebaja As Double
    Dim costoUnitario As Double
    Dim costoLote As Double
    Dim sinCosto As Boolean
    Dim idLote As String
    Dim msgLote As String
    Dim textoCosto As String
    Dim textoGanancia As String
    
    On Error GoTo ManejarError
    
    If Not ValidarCampos() Then Exit Sub
    
    descripcion = Trim(Me.txtDescripcion.Value)
    cantidad = CLng(Me.txtCantidad.Value)
    precioDetalle = CDbl(Me.txtPrecioDetalle.Value)
    precio3Piezas = LeerPrecioOpc(Me.txtPrecioM_3Piezas)
    precioMediaDocena = LeerPrecioOpc(Me.txtPrecioM_MediaDocena)
    precio1Docena = LeerPrecioOpc(Me.txtPrecioM_1Docena)
    precio3Docenas = LeerPrecioOpc(Me.txtPrecioM_3Docenas)
    precio5Docenas = LeerPrecioOpc(Me.txtPrecioM_5Docenas)
    stockMinimo = CLng(Me.txtStockMinimo.Value)
    maxRebaja = LeerPrecioOpc(Me.txtMaxRebaja)   ' opcional: vacío = 0 (sin rebaja)
    
    sinCosto = Me.chkSinCosto.Value
    costoUnitario = 0
    costoLote = 0
    
    If Not sinCosto Then
        If Trim(Me.txtCostoUnitario.Value) <> "" And IsNumeric(Me.txtCostoUnitario.Value) Then
            costoUnitario = CDbl(Me.txtCostoUnitario.Value)
        ElseIf Trim(Me.txtCostoLote.Value) <> "" And IsNumeric(Me.txtCostoLote.Value) And cantidad > 0 Then
            costoLote = CDbl(Me.txtCostoLote.Value)
            costoUnitario = costoLote / cantidad
        End If
    End If
    
    If ProductoExiste(descripcion) Then
        MsgBox "Ya existe un producto con la descripción:" & vbCrLf & vbCrLf & _
               """" & descripcion & """" & vbCrLf & vbCrLf & _
               "No se permiten descripciones duplicadas." & vbCrLf & _
               "Si desea agregar más unidades, use el formulario de Reposición.", _
               vbExclamation, "Producto duplicado"
        Me.txtDescripcion.SetFocus
        Exit Sub
    End If
    
    If Not PreciosCoherentes(precioDetalle, precio3Piezas, precioMediaDocena, _
                             precio1Docena, precio3Docenas, precio5Docenas) Then
        
        If MsgBox("Los precios mayoristas no siguen el orden esperado:" & vbCrLf & vbCrLf & _
                  "Detalle >= 3 piezas >= Media docena >= 1 docena >= 3 docenas >= 5 docenas" & vbCrLf & _
                  "(los precios en 0 o vacíos no se comparan)" & vbCrLf & vbCrLf & _
                  "Detalle: L " & Format(precioDetalle, "0.00") & vbCrLf & _
                  "3 piezas: " & TextoPrecio(precio3Piezas) & vbCrLf & _
                  "Media docena: " & TextoPrecio(precioMediaDocena) & vbCrLf & _
                  "1 docena: " & TextoPrecio(precio1Docena) & vbCrLf & _
                  "3 docenas: " & TextoPrecio(precio3Docenas) & vbCrLf & _
                  "5 docenas: " & TextoPrecio(precio5Docenas) & vbCrLf & vbCrLf & _
                  "¿Desea continuar de todos modos?", _
                  vbYesNo + vbQuestion, "Advertencia de precios") = vbNo Then
            Me.txtPrecioM_3Piezas.SetFocus
            Exit Sub
        End If
    End If
    
    If maxRebaja > precioDetalle Then
        MsgBox "La máxima rebaja no puede ser mayor que el precio al detalle.", vbExclamation, "Validación"
        Me.txtMaxRebaja.SetFocus
        Exit Sub
    End If
    
    ' Advertencia si vende por debajo del costo
    If Not sinCosto And costoUnitario > 0 And precioDetalle < costoUnitario Then
        If MsgBox("El precio al detalle (L " & Format(precioDetalle, "0.00") & _
                  ") es menor que el costo unitario (L " & Format(costoUnitario, "0.00") & ")." & vbCrLf & vbCrLf & _
                  "¿Desea registrar el producto de todos modos?", _
                  vbYesNo + vbExclamation, "Precio bajo el costo") = vbNo Then
            Me.txtPrecioDetalle.SetFocus
            Exit Sub
        End If
    End If
    
    Application.ScreenUpdating = False
    
    Set ws = ThisWorkbook.Worksheets("Inventario")
    fila = SiguienteFilaDisponible("Inventario", "A")
    
    With ws
        .Cells(fila, "A").Value = descripcion
        .Cells(fila, "B").Value = cantidad
        .Cells(fila, "C").Value = precioDetalle
        .Cells(fila, "D").Value = ValorParaHoja(Me.txtPrecioM_3Piezas)
        .Cells(fila, "E").Value = ValorParaHoja(Me.txtPrecioM_MediaDocena)
        .Cells(fila, "F").Value = stockMinimo
        .Cells(fila, "G").Value = FechaOperativa()
        .Cells(fila, "H").Value = ObtenerEstadoProducto(cantidad, stockMinimo)
        .Cells(fila, "I").Value = maxRebaja
        .Cells(fila, "J").Value = ValorParaHoja(Me.txtPrecioM_1Docena)
        .Cells(fila, "K").Value = ValorParaHoja(Me.txtPrecioM_3Docenas)
        .Cells(fila, "L").Value = ValorParaHoja(Me.txtPrecioM_5Docenas)
        ' M y N (si existen las columnas)
        On Error Resume Next
        .Cells(fila, "M").Value = IIf(costoUnitario > 0, costoUnitario, Empty)
        .Cells(fila, "N").Value = IIf(costoUnitario > 0, "Sí", "No")
        On Error GoTo ManejarError
    End With
    
    ' Primer lote FIFO (siempre, aunque el costo sea 0)
    If cantidad > 0 Then
        idLote = CrearLote( _
            descripcion:=descripcion, _
            cantidad:=cantidad, _
            costoUnitario:=costoUnitario, _
            origen:="ALTA INICIAL", _
            referencia:="", _
            observaciones:=IIf(sinCosto, "SIN_COSTO", ""), _
            mensajeError:=msgLote)
        
        If idLote = "" Then
            Application.ScreenUpdating = True
            MsgBox "El producto se guardó en Inventario, pero no se pudo crear el lote:" & vbCrLf & vbCrLf & _
                   msgLote, vbExclamation, "Aviso de lote"
        Else
            Call ActualizarReferenciaCostoInventario(descripcion)
        End If
    End If
    
    Call RegistrarMovimientoInventario( _
        descripcion:=descripcion, _
        tipoMovimiento:="ALTA INICIAL", _
        cantidadEntrada:=cantidad, _
        cantidadSalida:=0, _
        existenciaAnterior:=0, _
        existenciaNueva:=cantidad, _
        motivo:="Registro de producto nuevo" & IIf(idLote <> "", " | Lote " & idLote, ""))
    
    Application.ScreenUpdating = True
    
    If sinCosto Or costoUnitario <= 0 Then
        textoCosto = "Sin costo de proveedor"
        textoGanancia = "N/D"
    Else
        textoCosto = "L " & Format(costoUnitario, "0.00") & " c/u"
        textoGanancia = "L " & Format(precioDetalle - costoUnitario, "0.00") & " c/u"
    End If
    
    MsgBox "Producto registrado correctamente." & vbCrLf & vbCrLf & _
           "Descripción: " & descripcion & vbCrLf & _
           "Existencias: " & cantidad & vbCrLf & _
           "Precio detalle: L " & Format(precioDetalle, "0.00") & vbCrLf & _
           "Costo unitario: " & textoCosto & vbCrLf & _
           "Ganancia unitaria: " & textoGanancia & vbCrLf & _
           "3 piezas (3+): " & TextoPrecio(precio3Piezas) & vbCrLf & _
           "Media docena (6+): " & TextoPrecio(precioMediaDocena) & vbCrLf & _
           "1 docena (12+): " & TextoPrecio(precio1Docena) & vbCrLf & _
           "3 docenas (36+): " & TextoPrecio(precio3Docenas) & vbCrLf & _
           "5 docenas (60+): " & TextoPrecio(precio5Docenas) & vbCrLf & _
           "Máx. Rebaja (Detalle): " & TextoPrecio(maxRebaja) & vbCrLf & _
           "Estado: " & ObtenerEstadoProducto(cantidad, stockMinimo) & _
           IIf(idLote <> "", vbCrLf & "Lote: " & idLote, ""), _
           vbInformation, "Registro exitoso"
    
    Call LimpiarCampos
    Me.txtDescripcion.SetFocus
    Exit Sub
    
ManejarError:
    Application.ScreenUpdating = True
    MsgBox "Ocurrió un error al registrar el producto:" & vbCrLf & vbCrLf & _
           Err.Description, vbCritical, "Error"
End Sub

Private Sub btnLimpiar_Click()
    Call LimpiarCampos
    Me.txtDescripcion.SetFocus
End Sub

'------------------------------------------------------------
' Costo: cálculos automáticos
'------------------------------------------------------------
Private Sub chkSinCosto_Click()
    If Me.chkSinCosto.Value Then
        Me.txtCostoLote.Value = ""
        Me.txtCostoUnitario.Value = ""
        Me.txtCostoLote.Enabled = False
        Me.txtCostoUnitario.Enabled = False
        On Error Resume Next
        Me.lblGananciaUnitaria.Caption = "Ganancia: N/D (sin costo)"
        On Error GoTo 0
    Else
        Me.txtCostoLote.Enabled = True
        Me.txtCostoUnitario.Enabled = True
        Call ActualizarCostoYGanancia
    End If
End Sub

Private Sub txtCostoLote_Change()
    If Me.chkSinCosto.Value Then Exit Sub
    If Trim(Me.txtCostoLote.Value) = "" Then
        Call ActualizarCostoYGanancia
        Exit Sub
    End If
    If Not IsNumeric(Me.txtCostoLote.Value) Then Exit Sub
    If Not IsNumeric(Me.txtCantidad.Value) Then Exit Sub
    If CLng(Val(Me.txtCantidad.Value)) <= 0 Then Exit Sub
    
    Me.txtCostoUnitario.Value = Format(CDbl(Me.txtCostoLote.Value) / CLng(Me.txtCantidad.Value), "0.00")
    Call ActualizarCostoYGanancia
End Sub

Private Sub txtCostoUnitario_Change()
    If Me.chkSinCosto.Value Then Exit Sub
    Call ActualizarCostoYGanancia
End Sub

Private Sub txtCantidad_Change()
    If Me.chkSinCosto.Value Then Exit Sub
    ' Si hay costo de lote, recalcular unitario
    If Trim(Me.txtCostoLote.Value) <> "" And IsNumeric(Me.txtCostoLote.Value) Then
        If IsNumeric(Me.txtCantidad.Value) Then
            If CLng(Val(Me.txtCantidad.Value)) > 0 Then
                Me.txtCostoUnitario.Value = Format(CDbl(Me.txtCostoLote.Value) / CLng(Me.txtCantidad.Value), "0.00")
            End If
        End If
    End If
    Call ActualizarCostoYGanancia
End Sub

Private Sub txtPrecioDetalle_Change()
    Call ActualizarCostoYGanancia
End Sub

Private Sub ActualizarCostoYGanancia()
    Dim costoU As Double
    Dim precio As Double
    Dim texto As String
    
    On Error Resume Next
    If Me.chkSinCosto.Value Then
        Me.lblGananciaUnitaria.Caption = "Ganancia: N/D (sin costo)"
        Exit Sub
    End If
    
    costoU = 0
    precio = 0
    If IsNumeric(Me.txtCostoUnitario.Value) Then costoU = CDbl(Me.txtCostoUnitario.Value)
    If IsNumeric(Me.txtPrecioDetalle.Value) Then precio = CDbl(Me.txtPrecioDetalle.Value)
    
    If costoU > 0 And precio > 0 Then
        texto = "Ganancia unitaria: L " & Format(precio - costoU, "0.00")
        If precio < costoU Then texto = texto & "  ? bajo costo"
        Me.lblGananciaUnitaria.Caption = texto
    ElseIf costoU > 0 Then
        Me.lblGananciaUnitaria.Caption = "Costo: L " & Format(costoU, "0.00") & " c/u"
    Else
        Me.lblGananciaUnitaria.Caption = "Ganancia: —"
    End If
    On Error GoTo 0
End Sub

'------------------------------------------------------------
' Validaciones de campos
'------------------------------------------------------------
Private Function ValidarCampos() As Boolean
    Dim valor As String
    
    valor = Trim(Me.txtDescripcion.Value)
    If valor = "" Then
        MsgBox "Debe ingresar la descripción del producto.", vbExclamation, "Campo obligatorio"
        Me.txtDescripcion.SetFocus
        ValidarCampos = False
        Exit Function
    End If
    
    If Len(valor) < 3 Then
        MsgBox "La descripción debe tener al menos 3 caracteres.", vbExclamation, "Descripción muy corta"
        Me.txtDescripcion.SetFocus
        ValidarCampos = False
        Exit Function
    End If
    
    If Trim(Me.txtCantidad.Value) = "" Then
        MsgBox "Debe ingresar la cantidad de unidades.", vbExclamation, "Campo obligatorio"
        Me.txtCantidad.SetFocus
        ValidarCampos = False
        Exit Function
    End If
    
    If Not IsNumeric(Me.txtCantidad.Value) Then
        MsgBox "La cantidad debe ser un número entero.", vbExclamation, "Dato inválido"
        Me.txtCantidad.SetFocus
        ValidarCampos = False
        Exit Function
    End If
    
    If CLng(Me.txtCantidad.Value) < 0 Then
        MsgBox "La cantidad no puede ser negativa.", vbExclamation, "Dato inválido"
        Me.txtCantidad.SetFocus
        ValidarCampos = False
        Exit Function
    End If
    
    If Not ValidarPrecio(Me.txtPrecioDetalle, "el precio al detalle", "El precio al detalle") Then
        ValidarCampos = False
        Exit Function
    End If
    
    If Not ValidarPrecioOpc(Me.txtPrecioM_3Piezas, "el precio mayorista desde 3 piezas", "El precio de 3 piezas") Then
        ValidarCampos = False
        Exit Function
    End If
    
    If Not ValidarPrecioOpc(Me.txtPrecioM_MediaDocena, "el precio mayorista de media docena (6 piezas)", "El precio de media docena") Then
        ValidarCampos = False
        Exit Function
    End If
    
    If Not ValidarPrecioOpc(Me.txtPrecioM_1Docena, "el precio mayorista de 1 docena (12 piezas)", "El precio de 1 docena") Then
        ValidarCampos = False
        Exit Function
    End If
    
    If Not ValidarPrecioOpc(Me.txtPrecioM_3Docenas, "el precio mayorista de 3 docenas (36 piezas)", "El precio de 3 docenas") Then
        ValidarCampos = False
        Exit Function
    End If
    
    If Not ValidarPrecioOpc(Me.txtPrecioM_5Docenas, "el precio mayorista de 5 docenas (60 piezas)", "El precio de 5 docenas") Then
        ValidarCampos = False
        Exit Function
    End If
    
    If Trim(Me.txtStockMinimo.Value) = "" Then
        MsgBox "Debe ingresar el stock mínimo.", vbExclamation, "Campo obligatorio"
        Me.txtStockMinimo.SetFocus
        ValidarCampos = False
        Exit Function
    End If
    
    If Not IsNumeric(Me.txtStockMinimo.Value) Then
        MsgBox "El stock mínimo debe ser un número entero.", vbExclamation, "Dato inválido"
        Me.txtStockMinimo.SetFocus
        ValidarCampos = False
        Exit Function
    End If
    
    If CLng(Me.txtStockMinimo.Value) < 0 Then
        MsgBox "El stock mínimo no puede ser negativo.", vbExclamation, "Dato inválido"
        Me.txtStockMinimo.SetFocus
        ValidarCampos = False
        Exit Function
    End If
    
    ' Máxima rebaja: OPCIONAL (vacío o 0 = el producto no admite rebaja)
    If Trim(Me.txtMaxRebaja.Value) <> "" Then
        If Not IsNumeric(Me.txtMaxRebaja.Value) Then
            MsgBox "La máxima rebaja debe ser un valor numérico (o déjela en blanco si el producto no admite rebaja).", vbExclamation, "Dato inválido"
            Me.txtMaxRebaja.SetFocus
            ValidarCampos = False
            Exit Function
        End If
        
        If CDbl(Me.txtMaxRebaja.Value) < 0 Then
            MsgBox "La máxima rebaja no puede ser negativa.", vbExclamation, "Dato inválido"
            Me.txtMaxRebaja.SetFocus
            ValidarCampos = False
            Exit Function
        End If
    End If
    
    ' Costo (opcional si chkSinCosto)
    If Not Me.chkSinCosto.Value Then
        If Trim(Me.txtCostoLote.Value) = "" And Trim(Me.txtCostoUnitario.Value) = "" Then
            MsgBox "Indique el costo del lote o el costo unitario," & vbCrLf & _
                   "o marque ""Sin costo de proveedor"".", vbExclamation, "Costo"
            Me.txtCostoLote.SetFocus
            ValidarCampos = False
            Exit Function
        End If
        
        If Trim(Me.txtCostoLote.Value) <> "" Then
            If Not IsNumeric(Me.txtCostoLote.Value) Then
                MsgBox "El costo del lote debe ser numérico.", vbExclamation, "Dato inválido"
                Me.txtCostoLote.SetFocus
                ValidarCampos = False
                Exit Function
            End If
            If CDbl(Me.txtCostoLote.Value) < 0 Then
                MsgBox "El costo del lote no puede ser negativo.", vbExclamation, "Dato inválido"
                Me.txtCostoLote.SetFocus
                ValidarCampos = False
                Exit Function
            End If
        End If
        
        If Trim(Me.txtCostoUnitario.Value) <> "" Then
            If Not IsNumeric(Me.txtCostoUnitario.Value) Then
                MsgBox "El costo unitario debe ser numérico.", vbExclamation, "Dato inválido"
                Me.txtCostoUnitario.SetFocus
                ValidarCampos = False
                Exit Function
            End If
            If CDbl(Me.txtCostoUnitario.Value) < 0 Then
                MsgBox "El costo unitario no puede ser negativo.", vbExclamation, "Dato inválido"
                Me.txtCostoUnitario.SetFocus
                ValidarCampos = False
                Exit Function
            End If
        End If
    End If
    
    ValidarCampos = True
End Function

Private Function ValidarPrecio(ByVal ctl As MSForms.TextBox, _
                               ByVal textoObligar As String, _
                               ByVal textoSujeto As String) As Boolean
    If Trim(ctl.Value) = "" Then
        MsgBox "Debe ingresar " & textoObligar & ".", vbExclamation, "Campo obligatorio"
        ctl.SetFocus
        ValidarPrecio = False
        Exit Function
    End If
    
    If Not IsNumeric(ctl.Value) Then
        MsgBox textoSujeto & " debe ser un valor numérico.", vbExclamation, "Dato inválido"
        ctl.SetFocus
        ValidarPrecio = False
        Exit Function
    End If
    
    If CDbl(ctl.Value) <= 0 Then
        MsgBox textoSujeto & " debe ser mayor que cero.", vbExclamation, "Dato inválido"
        ctl.SetFocus
        ValidarPrecio = False
        Exit Function
    End If
    
    ValidarPrecio = True
End Function

Private Function ValidarPrecioOpc(ByVal ctl As MSForms.TextBox, _
                                  ByVal textoObligar As String, _
                                  ByVal textoSujeto As String) As Boolean
    If Trim(ctl.Value) = "" Then
        ValidarPrecioOpc = True
        Exit Function
    End If
    
    If Not IsNumeric(ctl.Value) Then
        MsgBox textoSujeto & " debe ser un valor numérico (o déjelo en blanco si no aplica).", vbExclamation, "Dato inválido"
        ctl.SetFocus
        ValidarPrecioOpc = False
        Exit Function
    End If
    
    If CDbl(ctl.Value) < 0 Then
        MsgBox textoSujeto & " no puede ser negativo.", vbExclamation, "Dato inválido"
        ctl.SetFocus
        ValidarPrecioOpc = False
        Exit Function
    End If
    
    ValidarPrecioOpc = True
End Function

Private Function LeerPrecioOpc(ByVal ctl As MSForms.TextBox) As Double
    If Trim(ctl.Value) = "" Then
        LeerPrecioOpc = 0
    Else
        LeerPrecioOpc = CDbl(ctl.Value)
    End If
End Function

Private Function ValorParaHoja(ByVal ctl As MSForms.TextBox) As Variant
    If Trim(ctl.Value) = "" Then
        ValorParaHoja = Empty
    Else
        ValorParaHoja = CDbl(ctl.Value)
    End If
End Function

Private Function TextoPrecio(ByVal valor As Double) As String
    If valor <= 0 Then
        TextoPrecio = "Sin rebaja"
    Else
        TextoPrecio = "L " & Format(valor, "0.00")
    End If
End Function

Private Function PreciosCoherentes(ByVal detalle As Double, ParamArray escalas() As Variant) As Boolean
    Dim i As Long
    Dim anterior As Double
    
    anterior = detalle
    For i = LBound(escalas) To UBound(escalas)
        If CDbl(escalas(i)) > 0 Then
            If CDbl(escalas(i)) > anterior Then
                PreciosCoherentes = False
                Exit Function
            End If
            anterior = CDbl(escalas(i))
        End If
    Next i
    PreciosCoherentes = True
End Function

Private Sub LimpiarCampos()
    Me.txtDescripcion.Value = ""
    Me.txtCantidad.Value = ""
    Me.txtPrecioDetalle.Value = ""
    Me.txtPrecioM_3Piezas.Value = ""
    Me.txtPrecioM_MediaDocena.Value = ""
    Me.txtPrecioM_1Docena.Value = ""
    Me.txtPrecioM_3Docenas.Value = ""
    Me.txtPrecioM_5Docenas.Value = ""
    Me.txtStockMinimo.Value = ""
    Me.txtMaxRebaja.Value = ""
    Me.txtCostoLote.Value = ""
    Me.txtCostoUnitario.Value = ""
    Me.chkSinCosto.Value = False
    Me.txtCostoLote.Enabled = True
    Me.txtCostoUnitario.Enabled = True
    On Error Resume Next
    Me.lblGananciaUnitaria.Caption = "Ganancia: —"
    On Error GoTo 0
End Sub

'------------------------------------------------------------
' Navegación con Enter
'------------------------------------------------------------
Private Sub txtDescripcion_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtCantidad.SetFocus
    End If
End Sub

Private Sub txtCantidad_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtPrecioDetalle.SetFocus
    End If
End Sub

Private Sub txtPrecioDetalle_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtPrecioM_3Piezas.SetFocus
    End If
End Sub

Private Sub txtPrecioM_3Piezas_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtPrecioM_MediaDocena.SetFocus
    End If
End Sub

Private Sub txtPrecioM_MediaDocena_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtPrecioM_1Docena.SetFocus
    End If
End Sub

Private Sub txtPrecioM_1Docena_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtPrecioM_3Docenas.SetFocus
    End If
End Sub

Private Sub txtPrecioM_3Docenas_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtPrecioM_5Docenas.SetFocus
    End If
End Sub

Private Sub txtPrecioM_5Docenas_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtStockMinimo.SetFocus
    End If
End Sub

Private Sub txtStockMinimo_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtMaxRebaja.SetFocus
    End If
End Sub

Private Sub txtMaxRebaja_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtCostoLote.SetFocus
    End If
End Sub

Private Sub txtCostoLote_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtCostoUnitario.SetFocus
    End If
End Sub

Private Sub txtCostoUnitario_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.btnIngresarProducto.SetFocus
    End If
End Sub


