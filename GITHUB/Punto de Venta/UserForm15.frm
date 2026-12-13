VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm15 
   Caption         =   "Promociones"
   ClientHeight    =   7905
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13710
   OleObjectBlob   =   "UserForm15.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm15"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


'============================================================
' USERFORM15 - GESTIÓN DE PROMOCIONES
' Pestaña 1: Crear promoción
' Pestaña 2: Listar / Editar / Borrar
' Requiere módulo: modPromociones
'============================================================

Private Sub UserForm_Initialize()
    Call ConfigurarListBox
    Call CargarProductosCombo
    Call LimpiarPestanaCrear
    Call CargarListaPromociones(Me.lstPromociones)
    Me.mpPromociones.Value = 0
    Me.cmbProducto.SetFocus
End Sub

'------------------------------------------------------------
' CONFIGURACIÓN
'------------------------------------------------------------
Private Sub ConfigurarListBox()
    With Me.lstPromociones
        .Clear
        .ColumnCount = 6
        .ColumnWidths = "160;55;55;50;55;70"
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
' PESTAÑA 1 – CREAR
'------------------------------------------------------------
Private Sub cmbProducto_Change()
    Dim precio As Double
    
    If Me.cmbProducto.ListIndex = -1 Then
        Me.txtPrecioOriginal.Value = ""
        Exit Sub
    End If
    
    precio = ObtenerPrecioDetalleInventario(Me.cmbProducto.Value)
    If precio > 0 Then
        Me.txtPrecioOriginal.Value = Format(precio, "0")
    Else
        Me.txtPrecioOriginal.Value = ""
        MsgBox "No se pudo leer el precio del producto en Inventario.", vbExclamation
    End If
End Sub

Private Sub btnCrearPromocion_Click()
    Dim descripcion As String
    Dim precioPromo As Double
    Dim cantCond As Long
    Dim precioCond As Double
    Dim mensajeError As String
    Dim ok As Boolean
    
    If Me.cmbProducto.ListIndex = -1 Then
        MsgBox "Seleccione un producto.", vbExclamation, "Validación"
        Me.cmbProducto.SetFocus
        Exit Sub
    End If
    
    descripcion = Trim(Me.cmbProducto.Value)
    
    ' Leer valores (vacío o 0 = no aplica esa parte)
    precioPromo = 0
    If IsNumeric(Me.txtPrecioPromocion.Value) Then
        precioPromo = CDbl(Val(Me.txtPrecioPromocion.Value))
    End If
    
    cantCond = 0
    If IsNumeric(Me.txtCantidadCondicion.Value) Then
        cantCond = CLng(Val(Me.txtCantidadCondicion.Value))
    End If
    
    precioCond = 0
    If IsNumeric(Me.txtPrecioCondicion.Value) Then
        precioCond = CDbl(Val(Me.txtPrecioCondicion.Value))
    End If
    
    ok = CrearPromocion(descripcion, precioPromo, cantCond, precioCond, mensajeError)
    
    If Not ok Then
        MsgBox mensajeError, vbExclamation, "No se pudo crear la promoción"
        Exit Sub
    End If
    
    MsgBox "Promoción creada correctamente para:" & vbCrLf & vbCrLf & _
           descripcion, vbInformation, "Promoción aplicada"
    
    Call LimpiarPestanaCrear
    Call CargarListaPromociones(Me.lstPromociones)
    Me.cmbProducto.SetFocus
End Sub

Private Sub btnLimpiarCrear_Click()
    Call LimpiarPestanaCrear
    Me.cmbProducto.SetFocus
End Sub

Private Sub LimpiarPestanaCrear()
    Me.cmbProducto.ListIndex = -1
    Me.txtPrecioOriginal.Value = ""
    Me.txtPrecioPromocion.Value = ""
    Me.txtCantidadCondicion.Value = ""
    Me.txtPrecioCondicion.Value = ""
End Sub

'------------------------------------------------------------
' PESTAÑA 2 – ADMINISTRAR
'------------------------------------------------------------
Private Sub lstPromociones_Click()
    Dim idx As Long
    
    If Me.lstPromociones.ListIndex = -1 Then Exit Sub
    
    idx = Me.lstPromociones.ListIndex
    
    Me.txtEditDescripcion.Value = Me.lstPromociones.List(idx, 0)
    Me.txtEditPrecioOriginal.Value = Me.lstPromociones.List(idx, 1)
    Me.txtEditPrecioPromocion.Value = Me.lstPromociones.List(idx, 2)
    Me.txtEditCantidad.Value = Me.lstPromociones.List(idx, 3)
    Me.txtEditPrecioCondicion.Value = Me.lstPromociones.List(idx, 4)
End Sub

Private Sub btnActualizar_Click()
    Dim descripcion As String
    Dim precioPromo As Double
    Dim cantCond As Long
    Dim precioCond As Double
    Dim mensajeError As String
    Dim ok As Boolean
    
    If Me.lstPromociones.ListIndex = -1 Then
        MsgBox "Seleccione una promoción de la lista.", vbExclamation
        Exit Sub
    End If
    
    descripcion = Trim(Me.txtEditDescripcion.Value)
    If descripcion = "" Then Exit Sub
    
    precioPromo = 0
    If IsNumeric(Me.txtEditPrecioPromocion.Value) Then
        precioPromo = CDbl(Val(Me.txtEditPrecioPromocion.Value))
    End If
    
    cantCond = 0
    If IsNumeric(Me.txtEditCantidad.Value) Then
        cantCond = CLng(Val(Me.txtEditCantidad.Value))
    End If
    
    precioCond = 0
    If IsNumeric(Me.txtEditPrecioCondicion.Value) Then
        precioCond = CDbl(Val(Me.txtEditPrecioCondicion.Value))
    End If
    
    ok = ActualizarPromocion(descripcion, precioPromo, cantCond, precioCond, mensajeError)
    
    If Not ok Then
        MsgBox mensajeError, vbExclamation, "No se pudo actualizar"
        Exit Sub
    End If
    
    MsgBox "Promoción actualizada correctamente.", vbInformation
    Call CargarListaPromociones(Me.lstPromociones)
    Call LimpiarPestanaEditar
End Sub

Private Sub btnEliminar_Click()
    Dim descripcion As String
    
    If Me.lstPromociones.ListIndex = -1 Then
        MsgBox "Seleccione una promoción de la lista.", vbExclamation
        Exit Sub
    End If
    
    descripcion = Trim(Me.lstPromociones.List(Me.lstPromociones.ListIndex, 0))
    
    If MsgBox("¿Eliminar la promoción de:" & vbCrLf & vbCrLf & _
              """" & descripcion & """" & vbCrLf & vbCrLf & _
              "Al borrarla, UserForm2 volverá a usar el precio de Inventario.", _
              vbYesNo + vbQuestion, "Confirmar eliminación") = vbNo Then Exit Sub
    
    If EliminarPromocion(descripcion) Then
        MsgBox "Promoción eliminada.", vbInformation
        Call CargarListaPromociones(Me.lstPromociones)
        Call LimpiarPestanaEditar
    Else
        MsgBox "No se pudo eliminar la promoción (quizá ya no existía).", vbExclamation
    End If
End Sub

Private Sub LimpiarPestanaEditar()
    Me.txtEditDescripcion.Value = ""
    Me.txtEditPrecioOriginal.Value = ""
    Me.txtEditPrecioPromocion.Value = ""
    Me.txtEditCantidad.Value = ""
    Me.txtEditPrecioCondicion.Value = ""
End Sub

'------------------------------------------------------------
' CERRAR
'------------------------------------------------------------
Private Sub btnCerrar_Click()
    Unload Me
End Sub

'------------------------------------------------------------
' Solo números enteros (opcional, por consistencia con el resto del sistema)
'------------------------------------------------------------
Private Sub txtPrecioPromocion_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtCantidadCondicion_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtPrecioCondicion_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtEditPrecioPromocion_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtEditCantidad_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtEditPrecioCondicion_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

