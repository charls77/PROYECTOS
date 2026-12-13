Attribute VB_Name = "modSeguridad"
Option Explicit

'============================================================
' MÓDULO: modSeguridad
' Sistema POS - Autenticación, hash, sesión y control de hojas
'============================================================

Public SesionUsuario As String
Public SesionRol As String
Public UsuarioActivo As String
Public RolActivo As String
Public SesionIniciada As Boolean

'------------------------------------------------------------
' Hash (mismo algoritmo que ya usamos en el proyecto)
'------------------------------------------------------------
Public Function GenerarHash(ByVal texto As String) As String
    Dim i As Long
    Dim hash As Double
    Dim caracter As Long
    Dim resultado As Long
    
    hash = 5381
    
    For i = 1 To Len(texto)
        caracter = Asc(Mid$(texto, i, 1))
        ' Multiplicar en Double para evitar desbordamiento
        hash = hash * 33# + caracter
        ' Mantener el valor en un rango manejable (31 bits positivos)
        hash = hash - (Fix(hash / 2147483647#) * 2147483647#)
        If hash < 0 Then hash = hash + 2147483647#
    Next i
    
    resultado = CLng(hash)
    GenerarHash = Right$("00000000" & Hex$(resultado), 8)
End Function

'------------------------------------------------------------
' Validar usuario (devuelve el ROL o "" si falla)
' Compatible con tu función antigua ValidarUsuario
'------------------------------------------------------------
Public Function ValidarUsuario(ByVal user As String, ByVal pass As String) As String
    Dim ws As Worksheet
    Dim i As Long
    Dim u As String
    Dim hashAlmacenado As String
    Dim r As String
    Dim estado As String
    Dim hashIngresado As String
    
    ValidarUsuario = ""
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    On Error GoTo 0
    
    If ws Is Nothing Then Exit Function
    
    user = LCase(Trim(user))
    pass = Trim(pass)
    hashIngresado = GenerarHash(pass)
    
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        u = LCase(Trim(CStr(ws.Cells(i, 1).Value)))
        hashAlmacenado = Trim(CStr(ws.Cells(i, 2).Value))
        r = Trim(CStr(ws.Cells(i, 3).Value))
        estado = UCase(Trim(CStr(ws.Cells(i, 4).Value)))
        
        If u = user Then
            If estado <> "ACTIVO" Then
                MsgBox "La cuenta está inactiva. Contacte al administrador.", _
                       vbExclamation, "Cuenta inactiva"
                Exit Function
            End If
            
            If hashAlmacenado = hashIngresado Then
                ValidarUsuario = r
                Exit Function
            Else
                Exit Function
            End If
        End If
    Next i
End Function

'------------------------------------------------------------
' ValidarCredenciales (versión con variables de sesión del POS)
'------------------------------------------------------------
Public Function ValidarCredenciales(ByVal Usuario As String, ByVal contrasena As String) As Boolean
    Dim rol As String
    
    rol = ValidarUsuario(Usuario, contrasena)
    
    If rol = "" Then
        ValidarCredenciales = False
        UsuarioActivo = ""
        RolActivo = ""
        SesionUsuario = ""
        SesionRol = ""
        SesionIniciada = False
        Exit Function
    End If
    
    UsuarioActivo = Trim(Usuario)
    RolActivo = rol
    SesionUsuario = Trim(Usuario)
    SesionRol = rol
    SesionIniciada = True
    ValidarCredenciales = True
End Function

Public Sub CerrarSesion()
    UsuarioActivo = ""
    RolActivo = ""
    SesionUsuario = ""
    SesionRol = ""
    SesionIniciada = False
End Sub

Public Function HaySesionActiva() As Boolean
    HaySesionActiva = SesionIniciada
End Function

'------------------------------------------------------------
' Visibilidad de BD_Usuarios
'------------------------------------------------------------
Public Sub AplicarSeguridadHojas()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    If LCase(RolActivo) = "desarrollador" Or LCase(SesionRol) = "desarrollador" Then
        ws.Visible = xlSheetVisible
    Else
        ws.Visible = xlSheetVeryHidden
    End If
End Sub

Public Sub OcultarHojaUsuarios()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    On Error GoTo 0
    If Not ws Is Nothing Then
        ws.Visible = xlSheetVeryHidden
    End If
End Sub

'------------------------------------------------------------
' Administración de usuarios
'------------------------------------------------------------
Public Function UsuarioExiste(ByVal nombreUsuario As String) As Boolean
    Dim ws As Worksheet
    Dim i As Long
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    On Error GoTo 0
    If ws Is Nothing Then
        UsuarioExiste = False
        Exit Function
    End If
    
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If LCase(Trim(CStr(ws.Cells(i, 1).Value))) = LCase(Trim(nombreUsuario)) Then
            UsuarioExiste = True
            Exit Function
        End If
    Next i
    UsuarioExiste = False
End Function

Public Sub CargarListaUsuarios(ByRef lista As Object)
    Dim ws As Worksheet
    Dim i As Long
    Dim ultimaFila As Long
    
    lista.Clear
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    ultimaFila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultimaFila < 2 Then Exit Sub
    
    For i = 2 To ultimaFila
        If Trim(CStr(ws.Cells(i, 1).Value)) <> "" Then
            With lista
                .AddItem
                .List(.ListCount - 1, 0) = ws.Cells(i, 1).Value ' Usuario
                .List(.ListCount - 1, 1) = ws.Cells(i, 3).Value ' Rol
                .List(.ListCount - 1, 2) = ws.Cells(i, 4).Value ' Estado
                .List(.ListCount - 1, 3) = Left(CStr(ws.Cells(i, 2).Value), 8)
            End With
        End If
    Next i
End Sub

Public Function ObtenerFilaUsuario(ByVal nombreUsuario As String) As Long
    Dim ws As Worksheet
    Dim i As Long
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    On Error GoTo 0
    If ws Is Nothing Then
        ObtenerFilaUsuario = 0
        Exit Function
    End If
    
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If LCase(Trim(CStr(ws.Cells(i, 1).Value))) = LCase(Trim(nombreUsuario)) Then
            ObtenerFilaUsuario = i
            Exit Function
        End If
    Next i
    ObtenerFilaUsuario = 0
End Function

'------------------------------------------------------------
' Crear primer usuario desarrollador (ejecutar UNA vez)
'------------------------------------------------------------
Public Sub CrearUsuarioDesarrollador()
    Dim ws As Worksheet
    Dim fila As Long
    
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    
    ' Encabezados si la hoja está vacía
    If Trim(CStr(ws.Cells(1, 1).Value)) = "" Then
        ws.Cells(1, 1).Value = "Usuario"
        ws.Cells(1, 2).Value = "Hash_Contrasena"
        ws.Cells(1, 3).Value = "Rol"
        ws.Cells(1, 4).Value = "Estado"
    End If
    
    If UsuarioExiste("desarrollador") Then
        MsgBox "El usuario 'desarrollador' ya existe.", vbInformation
        Exit Sub
    End If
    
    fila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If fila < 2 Then fila = 2
    
    ws.Cells(fila, 1).Value = "desarrollador"
    ws.Cells(fila, 2).Value = GenerarHash("CharlesRivers00998")
    ws.Cells(fila, 3).Value = "desarrollador"
    ws.Cells(fila, 4).Value = "ACTIVO"
    
    MsgBox "Usuario desarrollador creado." & vbCrLf & _
           "Usuario: desarrollador" & vbCrLf & _
           "Contraseña: CharlesRivers00998", vbInformation
           CrearUsuarioDesarrollador
End Sub

