VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm16 
   Caption         =   "EMPLEADOS"
   ClientHeight    =   5970
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10110
   OleObjectBlob   =   "UserForm16.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm16"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM16 - REGISTRO DE EMPLEADOS (NÓMINA)
' Controles: txtNombreCompleto, txtDNI, txtTelefono, cmbPeriodicidad,
'            btnGuardar, btnLimpiar, btnCerrar
' Requiere: modEmpleados
'============================================================

Private Sub UserForm_Initialize()
    Call CargarPeriodicidades(Me.cmbPeriodicidad)
    Me.txtDNI.MaxLength = 15          ' 0000-0000-00000
    Me.txtTelefono.MaxLength = 14     ' admite +504 0000-0000
    Call LimpiarCampos
    Me.txtNombreCompleto.SetFocus
End Sub

'------------------------------------------------------------
' GUARDAR
'------------------------------------------------------------
Private Sub btnGuardar_Click()
    Dim nombre As String
    Dim dni As String
    Dim tel As String
    Dim periodicidad As String
    Dim numeroEmpleado As String
    
    nombre = NormalizarNombre(Me.txtNombreCompleto.Value)
    dni = NormalizarDNI(Me.txtDNI.Value)
    tel = NormalizarTelefono(Me.txtTelefono.Value)
    periodicidad = Trim(Me.cmbPeriodicidad.Value)
    
    '----- Nombre (obligatorio, mínimo nombre y apellido) -----
    If nombre = "" Then
        MsgBox "Ingrese el nombre completo del empleado.", vbExclamation, "Campo requerido"
        Me.txtNombreCompleto.SetFocus
        Exit Sub
    End If
    
    If InStr(nombre, " ") = 0 Then
        MsgBox "Escriba el nombre completo (nombre y apellido).", vbExclamation, "Nombre incompleto"
        Me.txtNombreCompleto.SetFocus
        Exit Sub
    End If
    
    '----- DNI (opcional, pero si se escribe debe ser válido) -----
    If dni <> "" Then
        If Not DNIValido(dni) Then
            MsgBox "El DNI debe tener 13 dígitos (ejemplo: 0801-1990-12345)." & vbCrLf & _
                   "Si no tiene el dato, deje el campo vacío.", vbExclamation, "DNI inválido"
            Me.txtDNI.SetFocus
            Exit Sub
        End If
        
        If ExisteDNI(dni) Then
            MsgBox "Ya existe un empleado registrado con ese DNI.", vbExclamation, "DNI duplicado"
            Me.txtDNI.SetFocus
            Exit Sub
        End If
    End If
    
    '----- Teléfono (opcional, pero si se escribe debe ser válido) -----
    If tel <> "" Then
        If Not TelefonoValido(tel) Then
            MsgBox "El teléfono debe tener 8 dígitos (ejemplo: 9999-9999)." & vbCrLf & _
                   "Si no tiene el dato, deje el campo vacío.", vbExclamation, "Teléfono inválido"
            Me.txtTelefono.SetFocus
            Exit Sub
        End If
    End If
    
    '----- Periodicidad (obligatoria) -----
    If periodicidad = "" Then
        MsgBox "Seleccione la periodicidad de pago.", vbExclamation, "Campo requerido"
        Me.cmbPeriodicidad.SetFocus
        Exit Sub
    End If
    
    '----- Nombre repetido: avisar, pero permitir (puede haber homónimos) -----
    If ExisteNombre(nombre) Then
        If MsgBox("Ya existe un empleado con el nombre:" & vbCrLf & vbCrLf & nombre & vbCrLf & vbCrLf & _
                  "¿Desea registrarlo de todos modos?", _
                  vbYesNo + vbQuestion, "Nombre repetido") = vbNo Then
            Me.txtNombreCompleto.SetFocus
            Exit Sub
        End If
    End If
    
    '----- Guardar -----
    If RegistrarEmpleado(nombre, dni, tel, periodicidad, numeroEmpleado) Then
        MsgBox "Empleado registrado correctamente." & vbCrLf & vbCrLf & _
               "Número: " & numeroEmpleado & vbCrLf & _
               "Nombre: " & nombre & vbCrLf & _
               "Pago: " & periodicidad, vbInformation, "Empleados"
        Call LimpiarCampos
        Me.txtNombreCompleto.SetFocus
    End If
End Sub

'------------------------------------------------------------
' LIMPIAR / CERRAR
'------------------------------------------------------------
Private Sub btnLimpiar_Click()
    Call LimpiarCampos
    Me.txtNombreCompleto.SetFocus
End Sub

Private Sub btnCerrar_Click()
    Unload Me
End Sub

Private Sub LimpiarCampos()
    Me.txtNombreCompleto.Value = ""
    Me.txtDNI.Value = ""
    Me.txtTelefono.Value = ""
    Me.cmbPeriodicidad.ListIndex = -1
End Sub

'------------------------------------------------------------
' SOLO DÍGITOS Y GUIÓN EN DNI Y TELÉFONO
'------------------------------------------------------------
Private Sub txtDNI_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Or KeyAscii = 45 Then Exit Sub        ' retroceso y "-"
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtTelefono_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 43 Or KeyAscii = 32 Then Exit Sub  ' retroceso, "-", "+", espacio
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

'------------------------------------------------------------
' NAVEGACIÓN CON ENTER
'------------------------------------------------------------
Private Sub txtNombreCompleto_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtDNI.SetFocus
    End If
End Sub

Private Sub txtDNI_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtTelefono.SetFocus
    End If
End Sub

Private Sub txtTelefono_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.cmbPeriodicidad.SetFocus
    End If
End Sub

