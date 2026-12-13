VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm4 
   Caption         =   "Egresos"
   ClientHeight    =   6735
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11925
   OleObjectBlob   =   "UserForm4.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM4 - REGISTRO DE EGRESOS
'============================================================

Private Sub UserForm_Initialize()
    Call CargarCategorias
    Call CargarMetodosPago
    Call MostrarFechaHora
    Call LimpiarCampos
    Me.txtDescripcionGasto.SetFocus
End Sub

'------------------------------------------------------------
' Cargar listas
'------------------------------------------------------------
Private Sub CargarCategorias()
    With Me.cmbCategoria
        .Clear
        .AddItem "Alquiler"
        .AddItem "Servicios públicos"
        .AddItem "Transporte"
        .AddItem "Alimentación"
        .AddItem "Mantenimiento"
        .AddItem "Papelería"
        .AddItem "Compra de mercancía"
        .AddItem "Otros"
    End With
End Sub

Private Sub CargarMetodosPago()
    With Me.cmbMetodoPago
        .Clear
        .AddItem "Efectivo"
        .AddItem "Transferencia"
        .AddItem "Tarjeta"
        .AddItem "Cheque"
    End With
End Sub

Private Sub MostrarFechaHora()
  
  MostrarFechaEnEtiqueta Me.lblFechaValor

    Me.lblHoraValor.Caption = Format(Time, "hh:mm:ss")
End Sub

'------------------------------------------------------------
' Botón Registrar
'------------------------------------------------------------
Private Sub btnRegistrarEgreso_Click()
    Dim numeroEgreso As String
    Dim descripcion As String
    Dim categoria As String
    Dim metodoPago As String
    Dim monto As Double
    Dim fechaEgreso As Date
    Dim horaEgreso As Date
    Dim ws As Worksheet
    Dim fila As Long
    Dim esEfectivo As Boolean
    
    '----- Validaciones -----
    If Trim(Me.txtDescripcionGasto.Value) = "" Then
        MsgBox "Debe ingresar la descripción del gasto.", vbExclamation, "Validación"
        Me.txtDescripcionGasto.SetFocus
        Exit Sub
    End If
    
    If Me.cmbCategoria.ListIndex = -1 Then
        MsgBox "Debe seleccionar una categoría.", vbExclamation, "Validación"
        Me.cmbCategoria.SetFocus
        Exit Sub
    End If
    
    If Me.cmbMetodoPago.ListIndex = -1 Then
        MsgBox "Debe seleccionar el método de pago.", vbExclamation, "Validación"
        Me.cmbMetodoPago.SetFocus
        Exit Sub
    End If
    
    If Trim(Me.txtMonto.Value) = "" Then
        MsgBox "Debe ingresar el importe.", vbExclamation, "Validación"
        Me.txtMonto.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtMonto.Value) Then
        MsgBox "El importe debe ser un valor numérico.", vbExclamation, "Validación"
        Me.txtMonto.SetFocus
        Exit Sub
    End If
    
    monto = CDbl(Me.txtMonto.Value)
    
    If monto <= 0 Then
        MsgBox "El importe debe ser mayor que cero.", vbExclamation, "Validación"
        Me.txtMonto.SetFocus
        Exit Sub
    End If
    
    ' Confirmación
    Dim mensaje As String
    mensaje = "¿Confirma el registro del egreso?" & vbCrLf & vbCrLf & _
              "Descripción: " & Trim(Me.txtDescripcionGasto.Value) & vbCrLf & _
              "Categoría: " & Me.cmbCategoria.Value & vbCrLf & _
              "Método: " & Me.cmbMetodoPago.Value & vbCrLf & _
              "Importe: L " & Format(monto, "#,##0.00")
    
    If MsgBox(mensaje, vbYesNo + vbQuestion, "Confirmar egreso") = vbNo Then Exit Sub
    
    '----- Guardar -----
    On Error GoTo ManejarError
    
    Application.ScreenUpdating = False
    
    numeroEgreso = GenerarNumeroEgreso()
    descripcion = Trim(Me.txtDescripcionGasto.Value)
    categoria = Me.cmbCategoria.Value
    metodoPago = Me.cmbMetodoPago.Value
    fechaEgreso = FechaOperativa()
    horaEgreso = Time
    esEfectivo = (StrComp(metodoPago, "Efectivo", vbTextCompare) = 0)
    
    Set ws = ThisWorkbook.Worksheets("Egresos")
    fila = SiguienteFilaDisponible("Egresos", "A")
    
    With ws
        .Cells(fila, "A").Value = numeroEgreso
        .Cells(fila, "B").Value = fechaEgreso
        .Cells(fila, "C").Value = horaEgreso
        .Cells(fila, "D").Value = descripcion
        .Cells(fila, "E").Value = categoria
        .Cells(fila, "F").Value = metodoPago
        .Cells(fila, "G").Value = monto
    End With
    
    ' Actualizar Caja Diaria (solo si es efectivo)
    Call ActualizarCajaPorEgreso(fechaEgreso, monto, esEfectivo)
    
    ' Actualizar Resumen Diario
    Call ActualizarResumenDiarioEgreso(fechaEgreso, monto)
    
    Application.ScreenUpdating = True
    
    MsgBox "Egreso registrado correctamente." & vbCrLf & vbCrLf & _
           "Número: " & numeroEgreso & vbCrLf & _
           "Importe: L " & Format(monto, "#,##0.00"), _
           vbInformation, "Registro exitoso"
    
    Call LimpiarCampos
    Me.txtDescripcionGasto.SetFocus
    Exit Sub
    
ManejarError:
    Application.ScreenUpdating = True
    MsgBox "Error al registrar el egreso:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "Error"
End Sub

'------------------------------------------------------------
' Botón Limpiar
'------------------------------------------------------------
Private Sub btnLimpiar_Click()
    Call LimpiarCampos
    Me.txtDescripcionGasto.SetFocus
End Sub

'------------------------------------------------------------
' Botón Cerrar
'------------------------------------------------------------
Private Sub btnCerrar_Click()
    Unload Me
End Sub

'------------------------------------------------------------
' Limpieza de campos
'------------------------------------------------------------
Private Sub LimpiarCampos()
    Me.txtDescripcionGasto.Value = ""
    Me.cmbCategoria.ListIndex = -1
    Me.cmbMetodoPago.ListIndex = -1
    Me.txtMonto.Value = ""
    Call MostrarFechaHora
End Sub

'------------------------------------------------------------
' Navegación con Enter
'------------------------------------------------------------
Private Sub txtDescripcionGasto_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.cmbCategoria.SetFocus
    End If
End Sub

Private Sub txtMonto_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.btnRegistrarEgreso.SetFocus
    End If
End Sub
