VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm11 
   Caption         =   "EDICIÓN DE USUARIOS"
   ClientHeight    =   9330.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15150
   OleObjectBlob   =   "UserForm11.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM11 - ADMINISTRACIÓN DE USUARIOS (Sistema POS)
' Solo rol: desarrollador
'============================================================

Private Sub UserForm_Initialize()
    ' Solo desarrollador
    If LCase(SesionRol) <> "desarrollador" And LCase(RolActivo) <> "desarrollador" Then
        If SesionRol <> "" Or RolActivo <> "" Then
            MsgBox "Acceso denegado. Solo el desarrollador puede gestionar usuarios.", _
                   vbCritical, "Acceso denegado"
            Unload Me
            Exit Sub
        End If
    End If
    
    ' Roles del sistema POS
    cboRol.Clear
    cboEditRol.Clear
    
    Dim roles As Variant
    Dim v As Variant
    roles = Array("desarrollador", "Administrador", "Encargado", "Vendedor")
    
    For Each v In roles
        cboRol.AddItem CStr(v)
        cboEditRol.AddItem CStr(v)
    Next v
    
    Call ConfigurarListBox
    Call CargarUsuarios
    
    mpAdmin.Value = 0
End Sub

Private Sub ConfigurarListBox()
    With lstUsuarios
        .Clear
        .ColumnCount = 4
        .ColumnWidths = "100;90;80;70"
        .ColumnHeads = False
    End With
End Sub

Private Sub mpAdmin_Change()
    If mpAdmin.Value = 0 Then
        txtNuevoUser.Value = ""
        txtNuevaPass.Value = ""
        cboRol.Value = ""
    ElseIf mpAdmin.Value = 1 Then
        Call CargarUsuarios
    End If
End Sub

Private Sub CargarUsuarios()
    Call CargarListaUsuarios(lstUsuarios)
End Sub

' --- Guardar nuevo usuario (con HASH) ---
Private Sub btnGuardar_Click()
    If Trim(txtNuevoUser.Value) = "" Then
        MsgBox "Ingrese un nombre de usuario.", vbExclamation, "Campo requerido"
        txtNuevoUser.SetFocus
        Exit Sub
    End If
    
    If Trim(txtNuevaPass.Value) = "" Then
        MsgBox "Ingrese una contraseña.", vbExclamation, "Campo requerido"
        txtNuevaPass.SetFocus
        Exit Sub
    End If
    
    If Len(Trim(txtNuevaPass.Value)) < 4 Then
        MsgBox "La contraseña debe tener al menos 4 caracteres.", vbExclamation
        txtNuevaPass.SetFocus
        Exit Sub
    End If
    
    If cboRol.Value = "" Then
        MsgBox "Seleccione un rol.", vbExclamation, "Campo requerido"
        cboRol.SetFocus
        Exit Sub
    End If
    
    If UsuarioExiste(txtNuevoUser.Value) Then
        MsgBox "El usuario '" & txtNuevoUser.Value & "' ya existe.", _
               vbExclamation, "Usuario duplicado"
        Exit Sub
    End If
    
    Dim ws As Worksheet
    Dim fila As Long
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    fila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If fila < 2 Then fila = 2
    
    ws.Cells(fila, 1).Value = Trim(txtNuevoUser.Value)
    ws.Cells(fila, 2).Value = GenerarHash(Trim(txtNuevaPass.Value))  ' HASH
    ws.Cells(fila, 3).Value = cboRol.Value
    ws.Cells(fila, 4).Value = "ACTIVO"
    
    MsgBox "Usuario '" & txtNuevoUser.Value & "' registrado correctamente.", _
           vbInformation, "Registro exitoso"
    
    txtNuevoUser.Value = ""
    txtNuevaPass.Value = ""
    cboRol.Value = ""
    Call CargarUsuarios
End Sub

' --- Seleccionar en lista ---
Private Sub lstUsuarios_Click()
    If lstUsuarios.ListIndex = -1 Then Exit Sub
    
    txtEditUser.Value = lstUsuarios.List(lstUsuarios.ListIndex, 0)
    txtEditPass.Value = ""   ' No mostrar el hash
    cboEditRol.Value = lstUsuarios.List(lstUsuarios.ListIndex, 1)
End Sub

' --- Actualizar ---
Private Sub btnActualizar_Click()
    If lstUsuarios.ListIndex = -1 Then
        MsgBox "Seleccione un usuario de la lista.", vbExclamation, "Sin selección"
        Exit Sub
    End If
    
    If Trim(txtEditUser.Value) = "" Or cboEditRol.Value = "" Then
        MsgBox "Complete usuario y rol antes de actualizar.", vbExclamation
        Exit Sub
    End If
    
    Dim usuarioOriginal As String
    Dim fila As Long
    Dim ws As Worksheet
    
    usuarioOriginal = lstUsuarios.List(lstUsuarios.ListIndex, 0)
    fila = ObtenerFilaUsuario(usuarioOriginal)
    
    If fila = 0 Then
        MsgBox "No se encontró el usuario.", vbCritical
        Exit Sub
    End If
    
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    ws.Cells(fila, 1).Value = Trim(txtEditUser.Value)
    ws.Cells(fila, 3).Value = cboEditRol.Value
    
    ' Solo cambiar contraseña si escribieron una nueva
    If Trim(txtEditPass.Value) <> "" Then
        If Len(Trim(txtEditPass.Value)) < 4 Then
            MsgBox "La nueva contraseña debe tener al menos 4 caracteres.", vbExclamation
            Exit Sub
        End If
        ws.Cells(fila, 2).Value = GenerarHash(Trim(txtEditPass.Value))
    End If
    
    MsgBox "Usuario actualizado correctamente.", vbInformation, "Actualización exitosa"
    Call CargarUsuarios
    txtEditUser.Value = ""
    txtEditPass.Value = ""
    cboEditRol.Value = ""
End Sub

' --- Activar / Desactivar ---
Private Sub btnCambiarEstado_Click()
    If lstUsuarios.ListIndex = -1 Then
        MsgBox "Seleccione un usuario de la lista.", vbExclamation
        Exit Sub
    End If
    
    Dim Usuario As String
    Dim estadoActual As String
    Dim nuevoEstado As String
    Dim fila As Long
    Dim ws As Worksheet
    
    Usuario = lstUsuarios.List(lstUsuarios.ListIndex, 0)
    estadoActual = UCase(lstUsuarios.List(lstUsuarios.ListIndex, 2))
    
    If LCase(Usuario) = LCase(SesionUsuario) Or LCase(Usuario) = LCase(UsuarioActivo) Then
        MsgBox "No puede cambiar el estado de su propia cuenta mientras tiene la sesión activa.", _
               vbExclamation, "Restricción"
        Exit Sub
    End If
    
    If estadoActual = "ACTIVO" Then
        nuevoEstado = "INACTIVO"
    Else
        nuevoEstado = "ACTIVO"
    End If
    
    If MsgBox("¿Cambiar el estado de '" & Usuario & "' a " & nuevoEstado & "?", _
              vbYesNo + vbQuestion, "Confirmar") = vbNo Then Exit Sub
    
    fila = ObtenerFilaUsuario(Usuario)
    If fila = 0 Then Exit Sub
    
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    ws.Cells(fila, 4).Value = nuevoEstado
    
    MsgBox "Estado actualizado a: " & nuevoEstado, vbInformation
    Call CargarUsuarios
End Sub

Private Sub CommandButton1_Click()
    mpAdmin.Value = 1
End Sub

Private Sub btnCerrar_Click()
    Unload Me
End Sub

