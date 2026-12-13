VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormAdmin 
   Caption         =   "UserForm10"
   ClientHeight    =   9330.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15150
   OleObjectBlob   =   "UserFormAdmin.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserFormAdmin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' --- Inicialización -----------------------------------------------------------
Private Sub UserForm_Initialize()
    ' Solo el desarrollador puede abrir este form directamente desde Admin
    ' (si viene desde login normal, también debe ser desarrollador)
    If SesionRol <> "desarrollador" And SesionRol <> "" Then
        MsgBox "Acceso denegado. Solo el desarrollador puede gestionar usuarios.", _
               vbCritical, "Acceso denegado"
        Unload Me
        Exit Sub
    End If
    
    ' Cargar roles en ambos ComboBox
    cboRol.Clear
    cboEditRol.Clear
    
    Dim roles As Variant
    roles = Array("desarrollador", "admin", "cobrador")
    
    Dim v As Variant
    For Each v In roles
        cboRol.AddItem v
        cboEditRol.AddItem v
    Next v
    
    ' Cargar lista de usuarios
    Call CargarUsuarios
    
    ' Mostrar primera página
    mpAdmin.Value = 0
End Sub

' --- Cambio de página ---------------------------------------------------------
Private Sub mpAdmin_Change()
    If mpAdmin.Value = 0 Then
        ' Página Registro: limpiar campos
        txtNuevoUser.Value = ""
        txtNuevaPass.Value = ""
        cboRol.Value = ""
    ElseIf mpAdmin.Value = 1 Then
        ' Página Edición: refrescar lista
        Call CargarUsuarios
    End If
End Sub

' --- Cargar usuarios en ListBox -----------------------------------------------
Private Sub CargarUsuarios()
    Dim ws As Worksheet
    Dim i As Long
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    
    lstUsuarios.Clear
    
    Dim ultimaFila As Long
    ultimaFila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To ultimaFila
        If Trim(CStr(ws.Cells(i, 1).Value)) <> "" Then
            lstUsuarios.AddItem ws.Cells(i, 1).Value
        End If
    Next i
End Sub

' --- Guardar nuevo usuario ----------------------------------------------------
Private Sub btnGuardar_Click()
    ' Validaciones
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
    
    If cboRol.Value = "" Then
        MsgBox "Seleccione un rol.", vbExclamation, "Campo requerido"
        cboRol.SetFocus
        Exit Sub
    End If
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    
    ' Verificar que el usuario no exista ya
    Dim i As Long
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If LCase(Trim(ws.Cells(i, 1).Value)) = LCase(Trim(txtNuevoUser.Value)) Then
            MsgBox "El usuario '" & txtNuevoUser.Value & "' ya existe.", _
                   vbExclamation, "Usuario duplicado"
            Exit Sub
        End If
    Next i
    
    ' Insertar en la siguiente fila libre
    Dim fila As Long
    fila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    ws.Cells(fila, 1).Value = Trim(txtNuevoUser.Value)
    ws.Cells(fila, 2).Value = Trim(txtNuevaPass.Value)
    ws.Cells(fila, 3).Value = cboRol.Value
    ws.Cells(fila, 4).Value = "activo"
    
    MsgBox "Usuario '" & txtNuevoUser.Value & "' registrado correctamente.", _
           vbInformation, "Registro exitoso"
    
    ' Limpiar y refrescar
    txtNuevoUser.Value = ""
    txtNuevaPass.Value = ""
    cboRol.Value = ""
    Call CargarUsuarios
End Sub

' --- Seleccionar usuario en lista para editar ---------------------------------
Private Sub lstUsuarios_Click()
    If lstUsuarios.ListIndex = -1 Then Exit Sub
    
    Dim ws As Worksheet
    Dim i As Long
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If ws.Cells(i, 1).Value = lstUsuarios.Value Then
            txtEditUser.Value = ws.Cells(i, 1).Value
            txtEditPass.Value = ws.Cells(i, 2).Value
            cboEditRol.Value = ws.Cells(i, 3).Value
            Exit For
        End If
    Next i
End Sub

' --- Actualizar usuario editado -----------------------------------------------
Private Sub btnActualizar_Click()
    If lstUsuarios.ListIndex = -1 Then
        MsgBox "Seleccione un usuario de la lista.", vbExclamation, "Sin selección"
        Exit Sub
    End If
    
    If Trim(txtEditUser.Value) = "" Or Trim(txtEditPass.Value) = "" Or cboEditRol.Value = "" Then
        MsgBox "Complete todos los campos antes de actualizar.", vbExclamation, "Campos incompletos"
        Exit Sub
    End If
    
    Dim ws As Worksheet
    Dim i As Long
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    
    ' Buscar por el valor original seleccionado en la lista
    Dim usuarioOriginal As String
    usuarioOriginal = lstUsuarios.Value
    
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If ws.Cells(i, 1).Value = usuarioOriginal Then
            ws.Cells(i, 1).Value = Trim(txtEditUser.Value)
            ws.Cells(i, 2).Value = Trim(txtEditPass.Value)
            ws.Cells(i, 3).Value = cboEditRol.Value
            Exit For
        End If
    Next i
    
    MsgBox "Usuario actualizado correctamente.", vbInformation, "Actualización exitosa"
    Call CargarUsuarios
    
    ' Limpiar campos de edición
    txtEditUser.Value = ""
    txtEditPass.Value = ""
    cboEditRol.Value = ""
End Sub

' --- Botón para ir a página Edición (CommandButton1) -------------------------
Private Sub CommandButton1_Click()
    mpAdmin.Value = 1
End Sub

Private Sub UserForm_Click()
End Sub

