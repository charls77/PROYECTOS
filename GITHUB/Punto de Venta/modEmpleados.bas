Attribute VB_Name = "modEmpleados"
Option Explicit

'============================================================
' MÓDULO: modEmpleados
' Responsabilidad: alta de empleados para nómina (UserForm16)
'
' HOJA "Empleados" (se crea sola si no existe):
'   A Numero_Empleado     (EMP0001)
'   B Nombre_Completo
'   C DNI                 (opcional, texto)
'   D Telefono            (opcional, texto)
'   E Periodicidad_Pago   (Semanal / Catorcenal / Quincenal / Mensual)
'   F Fecha_Registro
'   G Estado              (ACTIVO / INACTIVO)
'============================================================

Public Const HOJA_EMPLEADOS As String = "Empleados"

'------------------------------------------------------------
' HOJA
'------------------------------------------------------------
Public Function ExisteHojaEmpleados() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HOJA_EMPLEADOS)
    On Error GoTo 0
    ExisteHojaEmpleados = Not ws Is Nothing
End Function

Public Sub AsegurarHojaEmpleados()
    Dim ws As Worksheet
    
    If ExisteHojaEmpleados() Then Exit Sub
    
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = HOJA_EMPLEADOS
    
    ws.Range("A1:G1").Value = Array("Numero_Empleado", "Nombre_Completo", "DNI", _
                                    "Telefono", "Periodicidad_Pago", "Fecha_Registro", "Estado")
    ws.Range("A1:G1").Font.Bold = True
    
    ws.Columns("A").ColumnWidth = 16
    ws.Columns("B").ColumnWidth = 36
    ws.Columns("C").ColumnWidth = 18
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 18
    ws.Columns("F").ColumnWidth = 14
    ws.Columns("G").ColumnWidth = 12
    
    ' DNI y teléfono siempre como texto (conserva ceros iniciales)
    ws.Columns("C:D").NumberFormat = "@"
    ws.Columns("F").NumberFormat = "dd/mm/yyyy"
End Sub

'------------------------------------------------------------
' LISTA DE PERIODICIDADES
'------------------------------------------------------------
Public Sub CargarPeriodicidades(ByRef combo As Object)
    combo.Clear
    combo.AddItem "Semanal"
    combo.AddItem "Catorcenal"
    combo.AddItem "Quincenal"
    combo.AddItem "Mensual"
End Sub

'------------------------------------------------------------
' LIMPIEZA Y NORMALIZACIÓN
'------------------------------------------------------------
Public Function NormalizarNombre(ByVal texto As String) As String
    Dim t As String
    t = Trim$(texto)
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    NormalizarNombre = t
End Function

' Deja solo dígitos
Public Function SoloDigitos(ByVal texto As String) As String
    Dim i As Long
    Dim c As String
    Dim r As String
    
    For i = 1 To Len(texto)
        c = Mid$(texto, i, 1)
        If c >= "0" And c <= "9" Then r = r & c
    Next i
    SoloDigitos = r
End Function

' DNI hondureño: 13 dígitos. Devuelve "" si no hay DNI.
Public Function NormalizarDNI(ByVal texto As String) As String
    NormalizarDNI = SoloDigitos(texto)
End Function

Public Function DNIValido(ByVal dniDigitos As String) As Boolean
    DNIValido = (Len(dniDigitos) = 13)
End Function

' DNI con guiones para guardar/mostrar: 0000-0000-00000
Public Function FormatearDNI(ByVal dniDigitos As String) As String
    If Len(dniDigitos) = 13 Then
        FormatearDNI = Left$(dniDigitos, 4) & "-" & Mid$(dniDigitos, 5, 4) & "-" & Right$(dniDigitos, 5)
    Else
        FormatearDNI = dniDigitos
    End If
End Function

' Teléfono: 8 dígitos (acepta prefijo 504 si viene con 11 dígitos)
Public Function NormalizarTelefono(ByVal texto As String) As String
    Dim d As String
    d = SoloDigitos(texto)
    If Len(d) = 11 And Left$(d, 3) = "504" Then d = Mid$(d, 4)
    NormalizarTelefono = d
End Function

Public Function TelefonoValido(ByVal telDigitos As String) As Boolean
    TelefonoValido = (Len(telDigitos) = 8)
End Function

Public Function FormatearTelefono(ByVal telDigitos As String) As String
    If Len(telDigitos) = 8 Then
        FormatearTelefono = Left$(telDigitos, 4) & "-" & Right$(telDigitos, 4)
    Else
        FormatearTelefono = telDigitos
    End If
End Function

'------------------------------------------------------------
' NUMERACIÓN
'------------------------------------------------------------
Public Function GenerarNumeroEmpleado() As String
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim ultimoNumero As Long
    
    Call AsegurarHojaEmpleados
    Set ws = ThisWorkbook.Worksheets(HOJA_EMPLEADOS)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ultimoNumero = 0
    If ultimaFila >= 2 Then
        On Error Resume Next
        ultimoNumero = CLng(Mid$(CStr(ws.Cells(ultimaFila, "A").Value), 4))
        If Err.Number <> 0 Then ultimoNumero = 0
        On Error GoTo 0
    End If
    
    GenerarNumeroEmpleado = "EMP" & Format(ultimoNumero + 1, "0000")
End Function

'------------------------------------------------------------
' DUPLICADOS
'------------------------------------------------------------
Public Function ExisteDNI(ByVal dniDigitos As String) As Boolean
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    
    If dniDigitos = "" Then Exit Function
    If Not ExisteHojaEmpleados() Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets(HOJA_EMPLEADOS)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To ultimaFila
        If SoloDigitos(CStr(ws.Cells(i, "C").Value)) = dniDigitos Then
            ExisteDNI = True
            Exit Function
        End If
    Next i
End Function

Public Function ExisteNombre(ByVal nombre As String) As Boolean
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    
    If Not ExisteHojaEmpleados() Then Exit Function
    
    Set ws = ThisWorkbook.Worksheets(HOJA_EMPLEADOS)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To ultimaFila
        If StrComp(NormalizarNombre(CStr(ws.Cells(i, "B").Value)), nombre, vbTextCompare) = 0 Then
            ExisteNombre = True
            Exit Function
        End If
    Next i
End Function

'------------------------------------------------------------
' REGISTRAR EMPLEADO
' dniDigitos y telDigitos pueden venir vacíos (campos opcionales)
'------------------------------------------------------------
Public Function RegistrarEmpleado(ByVal nombre As String, _
                                  ByVal dniDigitos As String, _
                                  ByVal telDigitos As String, _
                                  ByVal periodicidad As String, _
                                  ByRef numeroEmpleado As String) As Boolean
    Dim ws As Worksheet
    Dim fila As Long
    
    On Error GoTo ManejarError
    
    Call AsegurarHojaEmpleados
    Set ws = ThisWorkbook.Worksheets(HOJA_EMPLEADOS)
    
    numeroEmpleado = GenerarNumeroEmpleado()
    
    fila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    If fila < 2 Then fila = 2
    
    ' Texto para conservar formato y ceros iniciales
    ws.Cells(fila, "C").NumberFormat = "@"
    ws.Cells(fila, "D").NumberFormat = "@"
    
    ws.Cells(fila, "A").Value = numeroEmpleado
    ws.Cells(fila, "B").Value = nombre
    
    If dniDigitos <> "" Then
        ws.Cells(fila, "C").Value = FormatearDNI(dniDigitos)
    End If
    If telDigitos <> "" Then
        ws.Cells(fila, "D").Value = FormatearTelefono(telDigitos)
    End If
    
    ws.Cells(fila, "E").Value = periodicidad
    ws.Cells(fila, "F").NumberFormat = "dd/mm/yyyy"
    ws.Cells(fila, "F").Value = Date
    ws.Cells(fila, "G").Value = "ACTIVO"
    
    RegistrarEmpleado = True
    Exit Function
    
ManejarError:
    MsgBox "No se pudo registrar al empleado:" & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical, "Empleados"
    RegistrarEmpleado = False
End Function

