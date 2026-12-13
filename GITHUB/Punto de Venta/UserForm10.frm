VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm10 
   Caption         =   "Ecomodas M & B INICIO DE SESIÓN"
   ClientHeight    =   4335
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11775
   OleObjectBlob   =   "UserForm10.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub CheckBox1_Click()
    If CheckBox1.Value Then
        txtPass.PasswordChar = ""          ' Mostrar contraseña
    Else
        txtPass.PasswordChar = "*"         ' Ocultar contraseña
    End If
End Sub

' --- Bloquear la X -----------------------------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        MsgBox "Debe iniciar sesión para usar el sistema.", vbExclamation, "Acceso requerido"
    End If
End Sub

' --- Botón Ingresar ----------------------------------------------------------
Private Sub btnIngresar_Click()
    Dim rol As String
    
    If Trim(txtUser.Value) = "" Or Trim(txtPass.Value) = "" Then
        MsgBox "Ingrese usuario y contraseña.", vbExclamation, "Campos vacíos"
        Exit Sub
    End If
    
    rol = ValidarUsuario(txtUser.Value, txtPass.Value)
    
    If rol = "" Then
        MsgBox "Credenciales incorrectas. Intente nuevamente.", vbCritical, "Acceso denegado"
        txtPass.Value = ""
        txtPass.SetFocus
        Exit Sub
    End If
    
    ' Guardar sesión
    SesionUsuario = Trim(txtUser.Value)
    SesionRol = rol
    
    ' El desarrollador puede ver la hoja BD_Usuarios
    If rol = "desarrollador" Then
        ThisWorkbook.Sheets("BD_Usuarios").Visible = xlSheetVisible
    End If
    
    ' Mensaje de bienvenida
    MsgBox "¡Inicio de sesión exitoso!" & vbNewLine & _
           "Usuario: " & SesionUsuario & vbNewLine & _
           "Rol: " & SesionRol, vbInformation, "Bienvenido"
    
    ' Limpiar campos y cerrar
    txtUser.Value = ""
    txtPass.Value = ""
    Unload Me
End Sub

' --- Botón Admin (sin UserFormPassword, usa InputBox seguro) -----------------
Private Sub btnMostrar_Click()
    ' Como UserFormPassword no existe, usamos InputBox estándar
    ' La clave de desarrollador no es sensible en pantalla en este contexto
    Dim pass As String
    pass = InputBox("Ingrese la contraseña de desarrollador:", "Acceso Administrador")
    
    ' Si presionó Cancelar
    If pass = "" Then
        MsgBox "Acceso cancelado.", vbInformation, "Cancelado"
        Exit Sub
    End If
    
    If pass = "CharlesRivers00998" Then
        ' Abrir Admin sin necesidad de iniciar sesión normal
        ' Asignamos sesión temporal de desarrollador
        If SesionRol = "" Then
            SesionUsuario = "desarrollador"
            SesionRol = "desarrollador"
        End If
        UserForm11.Show
    Else
        MsgBox "Acceso denegado. Contraseña incorrecta.", vbCritical, "Acceso denegado"
    End If
End Sub

Private Sub UserForm_Click()
End Sub

Private Sub UserForm_Initialize()
    CheckBox1.Value = False           ' Asegura que inicie desmarcado
    txtPass.PasswordChar = "*"        ' Inicia oculto
End Sub
