Attribute VB_Name = "modSeguridad"
Public SesionUsuario As String
Public SesionRol As String

Function ValidarUsuario(user As String, pass As String) As String
    Dim ws As Worksheet
    Dim i As Long
    Dim u As String, p As String, r As String
    
    Set ws = ThisWorkbook.Sheets("BD_Usuarios")
    
    user = LCase(Trim(user))
    pass = Trim(pass)
    
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        u = LCase(Trim(CStr(ws.Cells(i, 1).Value)))
        p = Trim(CStr(ws.Cells(i, 2).Value))
        r = Trim(CStr(ws.Cells(i, 3).Value))
        If u = user And p = pass Then
            ValidarUsuario = r
            Exit Function
        End If
    Next i
    
    ValidarUsuario = ""
End Function
