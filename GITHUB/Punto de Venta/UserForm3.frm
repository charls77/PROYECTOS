VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm3 
   Caption         =   "Gestión Y Reposición De Inventario"
   ClientHeight    =   7680
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11595
   OleObjectBlob   =   "UserForm3.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

'============================================================
' USERFORM3 - GESTIÓN Y REPOSICIÓN DE INVENTARIO
' Con costos de lote (FIFO)
'
' Controles existentes:
'   cmbProducto, txtExistenciasActuales, txtCantidadEntrada,
'   txtNuevaExistencia, txtMotivo,
'   btnRegistrarEntrada, btnActualizar, btnCerrar
'
' Controles NUEVOS:
'   txtCostoLote, txtCostoUnitario, chkSinCosto
'   lblCostoInfo (opcional)
'
' Requiere: modLotes (CrearLote, ConsumirFIFO, ActualizarReferenciaCostoInventario)
'============================================================

Private Sub UserForm_Initialize()
    Call CargarProductos
    Call LimpiarCampos
    Me.cmbProducto.SetFocus
End Sub

'------------------------------------------------------------
' Cargar lista de productos
'------------------------------------------------------------
Private Sub CargarProductos()
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    
    Me.cmbProducto.Clear
    
    Set ws = ThisWorkbook.Worksheets("Inventario")
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If ultimaFila < 2 Then Exit Sub
    
    For i = 2 To ultimaFila
        If Trim(ws.Cells(i, "A").Value) <> "" Then
            Me.cmbProducto.AddItem Trim(ws.Cells(i, "A").Value)
        End If
    Next i
End Sub

'------------------------------------------------------------
' Al seleccionar un producto
'------------------------------------------------------------
Private Sub cmbProducto_Change()
    If Me.cmbProducto.ListIndex = -1 Then
        Call LimpiarCamposParcial
        Exit Sub
    End If
    
    Call MostrarDatosProducto
End Sub

Private Sub MostrarDatosProducto()
    Dim existencias As Long
    
    existencias = ObtenerExistencias(Me.cmbProducto.Value)
    
    Me.txtExistenciasActuales.Value = existencias
    Me.txtCantidadEntrada.Value = ""
    Me.txtNuevaExistencia.Value = existencias
    Me.txtMotivo.Value = ""
    Me.txtCostoLote.Value = ""
    Me.txtCostoUnitario.Value = ""
    Me.chkSinCosto.Value = False
    Me.txtCostoLote.Enabled = True
    Me.txtCostoUnitario.Enabled = True
    On Error Resume Next
    Me.lblCostoInfo.Caption = "Costo solo aplica si la cantidad es positiva (reposición)."
    On Error GoTo 0
End Sub

'------------------------------------------------------------
' Cálculo automático de nueva existencia
'------------------------------------------------------------
Private Sub txtCantidadEntrada_Change()
    Call CalcularNuevaExistencia
    Call ActualizarEstadoCamposCosto
End Sub

Private Sub CalcularNuevaExistencia()
    Dim actuales As Long
    Dim entrada As Long
    Dim nueva As Long
    
    On Error Resume Next
    actuales = CLng(Me.txtExistenciasActuales.Value)
    entrada = CLng(Me.txtCantidadEntrada.Value)
    On Error GoTo 0
    
    nueva = actuales + entrada
    
    If nueva < 0 Then
        Me.txtNuevaExistencia.Value = "ERROR (<0)"
    Else
        Me.txtNuevaExistencia.Value = nueva
    End If
End Sub

'------------------------------------------------------------
' Costo: habilitar solo en reposición (cantidad > 0)
'------------------------------------------------------------
Private Sub ActualizarEstadoCamposCosto()
    Dim cant As Long
    
    On Error Resume Next
    cant = CLng(Val(Me.txtCantidadEntrada.Value))
    On Error GoTo 0
    
    If cant > 0 Then
        ' Reposición: se puede capturar costo
        If Not Me.chkSinCosto.Value Then
            Me.txtCostoLote.Enabled = True
            Me.txtCostoUnitario.Enabled = True
        End If
        Me.chkSinCosto.Enabled = True
        On Error Resume Next
        Me.lblCostoInfo.Caption = "Reposición: indique costo del lote o marque Sin costo."
        On Error GoTo 0
    Else
        ' Ajuste negativo o vacío: no se pide costo de entrada
        Me.txtCostoLote.Value = ""
        Me.txtCostoUnitario.Value = ""
        Me.chkSinCosto.Value = False
        Me.txtCostoLote.Enabled = False
        Me.txtCostoUnitario.Enabled = False
        Me.chkSinCosto.Enabled = False
        On Error Resume Next
        If cant < 0 Then
            Me.lblCostoInfo.Caption = "Ajuste de salida: se descontará de lotes (FIFO)."
        Else
            Me.lblCostoInfo.Caption = "Indique cantidad (positiva = reposición, negativa = ajuste)."
        End If
        On Error GoTo 0
    End If
End Sub

Private Sub chkSinCosto_Click()
    If Me.chkSinCosto.Value Then
        Me.txtCostoLote.Value = ""
        Me.txtCostoUnitario.Value = ""
        Me.txtCostoLote.Enabled = False
        Me.txtCostoUnitario.Enabled = False
    Else
        If CLng(Val(Me.txtCantidadEntrada.Value)) > 0 Then
            Me.txtCostoLote.Enabled = True
            Me.txtCostoUnitario.Enabled = True
        End If
    End If
End Sub

Private Sub txtCostoLote_Change()
    If Me.chkSinCosto.Value Then Exit Sub
    If Trim(Me.txtCostoLote.Value) = "" Then Exit Sub
    If Not IsNumeric(Me.txtCostoLote.Value) Then Exit Sub
    If Not IsNumeric(Me.txtCantidadEntrada.Value) Then Exit Sub
    If CLng(Val(Me.txtCantidadEntrada.Value)) <= 0 Then Exit Sub
    
    Me.txtCostoUnitario.Value = Format( _
        CDbl(Me.txtCostoLote.Value) / CLng(Me.txtCantidadEntrada.Value), "0.00")
End Sub

'------------------------------------------------------------
' Botón Actualizar
'------------------------------------------------------------
Private Sub btnActualizar_Click()
    If Me.cmbProducto.ListIndex = -1 Then
        MsgBox "Seleccione un producto primero.", vbExclamation, "Actualizar"
        Exit Sub
    End If
    
    Call MostrarDatosProducto
    MsgBox "Datos actualizados.", vbInformation, "Inventario"
End Sub

'------------------------------------------------------------
' Registrar reposición o ajuste
'------------------------------------------------------------
Private Sub btnRegistrarEntrada_Click()
    Dim producto As String
    Dim existenciasActuales As Long
    Dim cantidad As Long
    Dim nuevaExistencia As Long
    Dim motivo As String
    Dim fila As Long
    Dim tipoMovimiento As String
    Dim costoUnitario As Double
    Dim sinCosto As Boolean
    Dim idLote As String
    Dim msgLote As String
    Dim capitalSalida As Double
    Dim udsSinCosto As Long
    Dim textoExtra As String
    
    '----- Validaciones -----
    If Me.cmbProducto.ListIndex = -1 Then
        MsgBox "Debe seleccionar un producto.", vbExclamation, "Validación"
        Me.cmbProducto.SetFocus
        Exit Sub
    End If
    
    If Trim(Me.txtCantidadEntrada.Value) = "" Then
        MsgBox "Debe indicar la cantidad de entrada o ajuste.", vbExclamation, "Validación"
        Me.txtCantidadEntrada.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtCantidadEntrada.Value) Then
        MsgBox "La cantidad debe ser un valor numérico.", vbExclamation, "Validación"
        Me.txtCantidadEntrada.SetFocus
        Exit Sub
    End If
    
    cantidad = CLng(Me.txtCantidadEntrada.Value)
    
    If cantidad = 0 Then
        MsgBox "La cantidad no puede ser cero.", vbExclamation, "Validación"
        Me.txtCantidadEntrada.SetFocus
        Exit Sub
    End If
    
    motivo = Trim(Me.txtMotivo.Value)
    If motivo = "" Then
        MsgBox "Debe indicar el motivo del movimiento.", vbExclamation, "Validación"
        Me.txtMotivo.SetFocus
        Exit Sub
    End If
    
    producto = Trim(Me.cmbProducto.Value)
    existenciasActuales = ObtenerExistencias(producto)
    nuevaExistencia = existenciasActuales + cantidad
    
    If nuevaExistencia < 0 Then
        MsgBox "No se puede dejar el inventario en negativo." & vbCrLf & _
               "Existencias actuales: " & existenciasActuales, vbExclamation, "Error"
        Exit Sub
    End If
    
    ' Validar costo solo en reposición (cantidad > 0)
    costoUnitario = 0
    sinCosto = False
    idLote = ""
    textoExtra = ""
    
    If cantidad > 0 Then
        sinCosto = Me.chkSinCosto.Value
        If Not sinCosto Then
            If Trim(Me.txtCostoLote.Value) = "" And Trim(Me.txtCostoUnitario.Value) = "" Then
                MsgBox "Indique el costo del lote o el costo unitario," & vbCrLf & _
                       "o marque ""Sin costo de proveedor"".", vbExclamation, "Costo"
                Me.txtCostoLote.SetFocus
                Exit Sub
            End If
            
            If Trim(Me.txtCostoUnitario.Value) <> "" Then
                If Not IsNumeric(Me.txtCostoUnitario.Value) Then
                    MsgBox "El costo unitario debe ser numérico.", vbExclamation, "Dato inválido"
                    Me.txtCostoUnitario.SetFocus
                    Exit Sub
                End If
                If CDbl(Me.txtCostoUnitario.Value) < 0 Then
                    MsgBox "El costo unitario no puede ser negativo.", vbExclamation, "Dato inválido"
                    Me.txtCostoUnitario.SetFocus
                    Exit Sub
                End If
                costoUnitario = CDbl(Me.txtCostoUnitario.Value)
            ElseIf Trim(Me.txtCostoLote.Value) <> "" Then
                If Not IsNumeric(Me.txtCostoLote.Value) Then
                    MsgBox "El costo del lote debe ser numérico.", vbExclamation, "Dato inválido"
                    Me.txtCostoLote.SetFocus
                    Exit Sub
                End If
                If CDbl(Me.txtCostoLote.Value) < 0 Then
                    MsgBox "El costo del lote no puede ser negativo.", vbExclamation, "Dato inválido"
                    Me.txtCostoLote.SetFocus
                    Exit Sub
                End If
                costoUnitario = CDbl(Me.txtCostoLote.Value) / cantidad
            End If
        End If
    End If
    
    ' Confirmación
    Dim mensaje As String
    mensaje = "Producto: " & producto & vbCrLf & _
              "Existencias actuales: " & existenciasActuales & vbCrLf & _
              "Cantidad a aplicar: " & cantidad & vbCrLf & _
              "Nueva existencia: " & nuevaExistencia & vbCrLf
    
    If cantidad > 0 Then
        If sinCosto Or costoUnitario <= 0 Then
            mensaje = mensaje & "Costo: Sin costo de proveedor" & vbCrLf
        Else
            mensaje = mensaje & "Costo unitario: L " & Format(costoUnitario, "0.00") & vbCrLf
        End If
    Else
        mensaje = mensaje & "(Salida: se descontará de lotes FIFO)" & vbCrLf
    End If
    
    mensaje = mensaje & vbCrLf & "Motivo: " & motivo & vbCrLf & vbCrLf & _
              "¿Confirma el movimiento?"
    
    If MsgBox(mensaje, vbYesNo + vbQuestion, "Confirmar movimiento") = vbNo Then Exit Sub
    
    '----- Escritura -----
    On Error GoTo ManejarError
    
    Application.ScreenUpdating = False
    
    fila = ObtenerFilaProducto(producto)
    If fila = 0 Then
        MsgBox "No se encontró el producto en el inventario.", vbCritical, "Error"
        GoTo Salir
    End If
    
    ' Actualizar existencias
    ThisWorkbook.Worksheets("Inventario").Cells(fila, "B").Value = nuevaExistencia
    
    ' Actualizar estado (columna H en el diseño actual)
    Call ActualizarEstadoProducto(fila)
    
    ' Determinar tipo de movimiento y manejar lotes
    If cantidad > 0 Then
        tipoMovimiento = "REPOSICIÓN"
        
        ' Crear lote nuevo
        idLote = CrearLote( _
            descripcion:=producto, _
            cantidad:=cantidad, _
            costoUnitario:=costoUnitario, _
            origen:="REPOSICION", _
            referencia:="", _
            observaciones:=IIf(sinCosto Or costoUnitario <= 0, "SIN_COSTO", ""), _
            mensajeError:=msgLote)
        
        If idLote = "" Then
            Application.ScreenUpdating = True
            MsgBox "Las existencias se actualizaron, pero no se pudo crear el lote:" & vbCrLf & vbCrLf & _
                   msgLote, vbExclamation, "Aviso de lote"
        Else
            Call ActualizarReferenciaCostoInventario(producto)
            textoExtra = vbCrLf & "Lote creado: " & idLote
        End If
        
    Else
        tipoMovimiento = "AJUSTE"
        
        ' Descontar de lotes FIFO (salida)
        capitalSalida = 0
        udsSinCosto = 0
        msgLote = ""
        If Not ConsumirFIFO(producto, Abs(cantidad), capitalSalida, udsSinCosto, msgLote) Then
            ' El módulo igual marca sobrante como sin costo; solo avisamos si hay mensaje
            If msgLote <> "" Then
                Application.ScreenUpdating = True
                MsgBox "Aviso al descontar lotes:" & vbCrLf & msgLote, vbExclamation, "Lotes"
                Application.ScreenUpdating = False
            End If
        End If
        Call ActualizarReferenciaCostoInventario(producto)
        textoExtra = vbCrLf & "Capital descontado de lotes: L " & Format(capitalSalida, "0.00")
        If udsSinCosto > 0 Then
            textoExtra = textoExtra & vbCrLf & "Unidades sin costo: " & udsSinCosto
        End If
    End If
    
    ' Registrar en Movimientos Inventario
    Call RegistrarMovimientoInventario( _
        descripcion:=producto, _
        tipoMovimiento:=tipoMovimiento, _
        cantidadEntrada:=IIf(cantidad > 0, cantidad, 0), _
        cantidadSalida:=IIf(cantidad < 0, Abs(cantidad), 0), _
        existenciaAnterior:=existenciasActuales, _
        existenciaNueva:=nuevaExistencia, _
        motivo:=motivo & IIf(idLote <> "", " | Lote " & idLote, ""))
    
    Application.ScreenUpdating = True
    
    Dim estadoActual As String
    On Error Resume Next
    ' Estado está en columna H (diseño actual A-L)
    estadoActual = CStr(ThisWorkbook.Worksheets("Inventario").Cells(fila, "H").Value)
    On Error GoTo 0
    
    MsgBox "Movimiento registrado correctamente." & vbCrLf & vbCrLf & _
           "Producto: " & producto & vbCrLf & _
           "Nueva existencia: " & nuevaExistencia & vbCrLf & _
           "Estado: " & estadoActual & textoExtra, _
           vbInformation, "Éxito"
    
    ' Refrescar
    Call MostrarDatosProducto
    Me.txtCantidadEntrada.SetFocus
    Exit Sub
    
ManejarError:
    Application.ScreenUpdating = True
    MsgBox "Error al registrar el movimiento:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "Error"
    
Salir:
    Application.ScreenUpdating = True
End Sub

'------------------------------------------------------------
' Cerrar
'------------------------------------------------------------
Private Sub btnCerrar_Click()
    Unload Me
End Sub

'------------------------------------------------------------
' Limpieza
'------------------------------------------------------------
Private Sub LimpiarCampos()
    Me.cmbProducto.ListIndex = -1
    Call LimpiarCamposParcial
End Sub

Private Sub LimpiarCamposParcial()
    Me.txtExistenciasActuales.Value = ""
    Me.txtCantidadEntrada.Value = ""
    Me.txtNuevaExistencia.Value = ""
    Me.txtMotivo.Value = ""
    Me.txtCostoLote.Value = ""
    Me.txtCostoUnitario.Value = ""
    Me.chkSinCosto.Value = False
    Me.txtCostoLote.Enabled = False
    Me.txtCostoUnitario.Enabled = False
    Me.chkSinCosto.Enabled = False
    On Error Resume Next
    Me.lblCostoInfo.Caption = ""
    On Error GoTo 0
End Sub

'------------------------------------------------------------
' Navegación con Enter
'------------------------------------------------------------
Private Sub txtCantidadEntrada_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        If CLng(Val(Me.txtCantidadEntrada.Value)) > 0 Then
            Me.txtCostoLote.SetFocus
        Else
            Me.txtMotivo.SetFocus
        End If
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
        Me.txtMotivo.SetFocus
    End If
End Sub

Private Sub txtMotivo_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.btnRegistrarEntrada.SetFocus
    End If
End Sub

