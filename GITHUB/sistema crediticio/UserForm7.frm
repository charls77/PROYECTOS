VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm7 
   Caption         =   "UserForm7"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8880.001
   OleObjectBlob   =   "UserForm7.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =========================
' FUNCIONES DE SIMILITUD
' =========================
Private Function SimilarityPercentage(ByVal s1 As String, ByVal s2 As String) As Double
    Dim dist As Long
    dist = LevenshteinDistance(s1, s2)
   
    If Len(s1) = 0 And Len(s2) = 0 Then
        SimilarityPercentage = 1
    Else
        SimilarityPercentage = 1 - dist / Application.Max(Len(s1), Len(s2))
    End If
End Function

Private Function LevenshteinDistance(ByVal s1 As String, ByVal s2 As String) As Long
    Dim i As Long, j As Long
    Dim d() As Long
    ReDim d(0 To Len(s1), 0 To Len(s2))
   
    For i = 0 To Len(s1): d(i, 0) = i: Next
    For j = 0 To Len(s2): d(0, j) = j: Next
   
    For i = 1 To Len(s1)
        For j = 1 To Len(s2)
            d(i, j) = Application.Min( _
                d(i - 1, j) + 1, _
                d(i, j - 1) + 1, _
                d(i - 1, j - 1) + IIf(Mid(s1, i, 1) = Mid(s2, j, 1), 0, 1))
        Next j
    Next i
   
    LevenshteinDistance = d(Len(s1), Len(s2))
End Function

' =========================
Private Function ObtenerHoja7(ByVal nombre As String) As Worksheet
    Dim sh As Worksheet
    For Each sh In ThisWorkbook.Sheets
        If LCase(Trim(sh.Name)) = LCase(Trim(nombre)) Then
            Set ObtenerHoja7 = sh
            Exit Function
        End If
    Next sh
End Function

' =========================
' BOTÓN PRINCIPAL
' =========================
Private Sub btnLiquidarPrestamo_Click()
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet, wsF As Worksheet
    Dim wsHP As Worksheet, wsHF As Worksheet
    Dim nombreInput As String
    Dim nombreReal As String
    Dim i As Long, ultimaFila As Long
    Dim mejorSimilitud As Double
    Dim indiceCliente As Long
    
    If Trim(txtNombre.Value) = "" Then
        MsgBox "Por favor, ingrese el nombre del cliente.", vbExclamation
        Exit Sub
    End If
    
    Set ws = ObtenerHoja7("Préstamos")
    Set wsF = ObtenerHoja7("fechas")
    Set wsHP = ObtenerHoja7("Histórico Préstamos")
    Set wsHF = ObtenerHoja7("Histórico Fechas")
    
    If ws Is Nothing Or wsF Is Nothing Or wsHP Is Nothing Or wsHF Is Nothing Then
        MsgBox "Error: No se encontraron todas las hojas requeridas.", vbCritical
        Exit Sub
    End If
    
    nombreInput = LCase(Trim(txtNombre.Value))
    ultimaFila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    mejorSimilitud = 0
    indiceCliente = 0
    
    For i = 2 To ultimaFila
        Dim sim As Double
        sim = SimilarityPercentage(LCase(Trim(ws.Cells(i, 1).Value)), nombreInput)
        If sim > mejorSimilitud Then
            mejorSimilitud = sim
            indiceCliente = i
        End If
    Next i
    
    If mejorSimilitud < 0.5 Then
        MsgBox "Cliente no encontrado.", vbExclamation
        Exit Sub
    End If
    
    nombreReal = ws.Cells(indiceCliente, 1).Value
    
    If ws.Cells(indiceCliente, 14).Value <> 0 Then
        MsgBox "El cliente aún tiene saldo pendiente. No se puede liquidar.", vbExclamation
        Exit Sub
    End If
    
    If MsgBox("¿Está seguro de liquidar el préstamo de " & nombreReal & "?", _
              vbYesNo + vbQuestion, "Confirmar Liquidación") = vbNo Then Exit Sub
    
    Call LiquidarPrestamo7(nombreReal, indiceCliente, ws, wsF, wsHP, wsHF)
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub

' =========================
' LIQUIDACIÓN CORREGIDA - COPIA ENCABEZADOS + BLOQUE
' =========================
Private Sub LiquidarPrestamo7(ByVal nombreCliente As String, _
                             ByVal indiceCliente As Long, _
                             ByVal wsP As Worksheet, _
                             ByVal wsF As Worksheet, _
                             ByVal wsHP As Worksheet, _
                             ByVal wsHF As Worksheet)

    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    
    Dim destP As Long, destF As Long
    Dim filaEncontrada As Long
    Dim filaInicioBloque As Long
    Dim celda As Range
    
    ' 1. Copiar préstamo a Histórico Préstamos
    destP = wsHP.Cells(wsHP.Rows.Count, 1).End(xlUp).Row + 1
    wsP.Rows(indiceCliente).Copy
    wsHP.Rows(destP).PasteSpecial xlPasteAll
    wsP.Rows(indiceCliente).Delete
    
    ' =========================
    ' BUSCAR Y COPIAR BLOQUE CON ENCABEZADOS
    ' =========================
    filaEncontrada = 0
    
    ' Buscar la primera aparición del nombre del cliente
    For Each celda In wsF.Columns(1).Cells
        If Trim(LCase(celda.Value)) = Trim(LCase(nombreCliente)) Then
            filaEncontrada = celda.Row
            Exit For
        End If
    Next celda
    
    If filaEncontrada = 0 Then GoTo Salida
    
    ' === CORRECCIÓN PRINCIPAL: Encontrar la fila de ENCABEZADOS ===
    filaInicioBloque = filaEncontrada
    
    ' Retroceder hasta encontrar la fila donde aparece "N.O" en columna B (encabezados)
    Do While filaInicioBloque > 1
        If Trim(wsF.Cells(filaInicioBloque, 2).Value) = "N.O" Then
            Exit Do
        End If
        filaInicioBloque = filaInicioBloque - 1
    Loop
    
    ' Si no encontramos "N.O", retrocedemos una fila más (por si el nombre está en la fila siguiente)
    If Trim(wsF.Cells(filaInicioBloque, 2).Value) <> "N.O" Then
        filaInicioBloque = filaInicioBloque - 1
    End If
    
    ' 3. Copiar bloque completo: 11 filas × 61 columnas (A:BI)
    destF = wsHF.Cells(wsHF.Rows.Count, 1).End(xlUp).Row + 1
    
    wsF.Range("A" & filaInicioBloque & ":BI" & filaInicioBloque + 10).Copy
    wsHF.Range("A" & destF).PasteSpecial xlPasteAll
    
    ' 4. Eliminar el bloque original completo
    wsF.Rows(filaInicioBloque & ":" & filaInicioBloque + 10).Delete
    
Salida:
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    
    wsHF.Activate
    wsHF.Range("A1").Select
    
    ThisWorkbook.Save
    
    MsgBox "Préstamo liquidado correctamente:" & vbCrLf & nombreCliente, vbInformation
    
    txtNombre.Value = ""
    Unload Me
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    Application.CutCopyMode = False
    MsgBox "Error durante la liquidación: " & Err.Description, vbCritical
End Sub

Private Sub UserForm_Click()
End Sub

Private Sub UserForm_Activate()
    If SesionRol = "cobrador" Then
        Me.Hide
        MsgBox "Acceso denegado. Su rol no tiene permiso para este módulo.", _
               vbCritical, "Acceso denegado"
        Unload Me
        Exit Sub
    End If
End Sub
