VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm5 
   Caption         =   "Registro de Depositos"
   ClientHeight    =   6810
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11730
   OleObjectBlob   =   "UserForm5.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

'============================================================
' USERFORM5 - REGISTRO DE DEPÓSITOS
'============================================================

Private Sub UserForm_Initialize()
    Call CargarBancos
    Call MostrarFechaHora
    Call LimpiarCampos
    Me.txtMontoDeposito.SetFocus
End Sub

'------------------------------------------------------------
' Cargar lista de bancos
'------------------------------------------------------------
Private Sub CargarBancos()
    With Me.cmbBanco
        .Clear
        .AddItem "Banco Atlántida"
        .AddItem "Banco de Occidente"
        .AddItem "BAC Credomatic"
        .AddItem "Banpaís"
        .AddItem "Ficohsa"
        .AddItem "Davivienda"
        .AddItem "Banco Popular"
        .AddItem "Otro"
    End With
End Sub

Private Sub MostrarFechaHora()
    MostrarFechaEnEtiqueta Me.lblFechaValor

    Me.lblHoraValor.Caption = Format(Time, "hh:mm:ss")
End Sub

'------------------------------------------------------------
' Botón Registrar Depósito
'------------------------------------------------------------
Private Sub btnRegistrarDeposito_Click()
    Dim numeroDeposito As String
    Dim monto As Double
    Dim banco As String
    Dim referencia As String
    Dim fechaDeposito As Date
    Dim horaDeposito As Date
    Dim ws As Worksheet
    Dim fila As Long
    
    '----- Validaciones -----
    If Trim(Me.txtMontoDeposito.Value) = "" Then
        MsgBox "Debe ingresar el importe del depósito.", vbExclamation, "Validación"
        Me.txtMontoDeposito.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtMontoDeposito.Value) Then
        MsgBox "El importe debe ser un valor numérico.", vbExclamation, "Validación"
        Me.txtMontoDeposito.SetFocus
        Exit Sub
    End If
    
    monto = CDbl(Me.txtMontoDeposito.Value)
    
    If monto <= 0 Then
        MsgBox "El importe debe ser mayor que cero.", vbExclamation, "Validación"
        Me.txtMontoDeposito.SetFocus
        Exit Sub
    End If
    
    If Me.cmbBanco.ListIndex = -1 Then
        MsgBox "Debe seleccionar el banco.", vbExclamation, "Validación"
        Me.cmbBanco.SetFocus
        Exit Sub
    End If
    
    If Trim(Me.txtReferencia.Value) = "" Then
        MsgBox "Debe ingresar la referencia o número de depósito.", vbExclamation, "Validación"
        Me.txtReferencia.SetFocus
        Exit Sub
    End If
    
    ' Confirmación
    Dim mensaje As String
    mensaje = "¿Confirma el registro del depósito?" & vbCrLf & vbCrLf & _
              "Importe: L " & Format(monto, "#,##0.00") & vbCrLf & _
              "Banco: " & Me.cmbBanco.Value & vbCrLf & _
              "Referencia: " & Trim(Me.txtReferencia.Value)
    
    If MsgBox(mensaje, vbYesNo + vbQuestion, "Confirmar depósito") = vbNo Then Exit Sub
    
    '----- Guardar -----
    On Error GoTo ManejarError
    
    Application.ScreenUpdating = False
    
    numeroDeposito = GenerarNumeroDeposito()
    banco = Me.cmbBanco.Value
    referencia = Trim(Me.txtReferencia.Value)
    fechaDeposito = FechaOperativa()
    horaDeposito = Time
    
    Set ws = ThisWorkbook.Worksheets("Depositos")
    fila = SiguienteFilaDisponible("Depositos", "A")
    
    With ws
        .Cells(fila, "A").Value = numeroDeposito
        .Cells(fila, "B").Value = fechaDeposito
        .Cells(fila, "C").Value = horaDeposito
        .Cells(fila, "D").Value = banco
        .Cells(fila, "E").Value = referencia
        .Cells(fila, "F").Value = monto
    End With
    
    ' Actualizar Caja Diaria (reduce el efectivo)
    Call ActualizarCajaPorDeposito(fechaDeposito, monto)
    
    ' Actualizar Resumen Diario
    Call ActualizarResumenDiarioDeposito(fechaDeposito, monto)
    
    Application.ScreenUpdating = True
    
    MsgBox "Depósito registrado correctamente." & vbCrLf & vbCrLf & _
           "Número: " & numeroDeposito & vbCrLf & _
           "Importe: L " & Format(monto, "#,##0.00") & vbCrLf & _
           "Banco: " & banco, _
           vbInformation, "Registro exitoso"
    
    Call LimpiarCampos
    Me.txtMontoDeposito.SetFocus
    Exit Sub
    
ManejarError:
    Application.ScreenUpdating = True
    MsgBox "Error al registrar el depósito:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "Error"
End Sub

'------------------------------------------------------------
' Botón Limpiar
'------------------------------------------------------------
Private Sub btnLimpiar_Click()
    Call LimpiarCampos
    Me.txtMontoDeposito.SetFocus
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
    Me.txtMontoDeposito.Value = ""
    Me.cmbBanco.ListIndex = -1
    Me.txtReferencia.Value = ""
    Call MostrarFechaHora
End Sub

'------------------------------------------------------------
' Navegación con Enter
'------------------------------------------------------------
Private Sub txtMontoDeposito_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.cmbBanco.SetFocus
    End If
End Sub

Private Sub txtReferencia_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.btnRegistrarDeposito.SetFocus
    End If
End Sub

