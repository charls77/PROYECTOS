VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm5 
   Caption         =   "UserForm5"
   ClientHeight    =   5115
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11505
   OleObjectBlob   =   "UserForm5.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =========================
' BOTÓN 1 - BUSCAR EN HOJA "Fechas"
' =========================
Private Sub btnBuscarEnFechas_Click()
    Dim ws As Worksheet
    Dim ultimaFila As Long, i As Long
    Dim nombreCliente As String
    Dim mejorCoincidencia As String
    Dim maxSimilitud As Double, tolerancia As Double
    Dim filaEncontrada As Long, Similitud As Double
    
    If Trim(txtBuscarClienteFechas.Value) = "" Then
        MsgBox "Por favor, ingrese un nombre de cliente para buscar.", vbExclamation
        Exit Sub
    End If
    
    Set ws = ObtenerHojaSegura("Fechas")
    If ws Is Nothing Then
        MsgBox "Error: No se encontró la hoja 'Fechas'", vbCritical
        Exit Sub
    End If
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    nombreCliente = LCase(Trim(txtBuscarClienteFechas.Value))
    tolerancia = 0.8
    maxSimilitud = 0
    filaEncontrada = 0
    
    For i = 2 To ultimaFila
        If ws.Cells(i, 1).Value <> "" Then
            Similitud = CalcularSimilitud(nombreCliente, LCase(ws.Cells(i, 1).Value))
            If Similitud > maxSimilitud Then
                maxSimilitud = Similitud
                mejorCoincidencia = ws.Cells(i, 1).Value
                filaEncontrada = i
            End If
        End If
    Next i
    
    If maxSimilitud < tolerancia Then
        MsgBox "Cliente no encontrado en la hoja 'Fechas'.", vbExclamation
        Exit Sub
    End If
    
    ' Limpiar textbox ANTES de ocultar
    txtBuscarClienteFechas.Value = ""
    
    ' Ocultar formulario
    Me.Hide
    DoEvents
    
    ' Activar hoja y posicionarse
    ws.Activate
    ws.Cells(filaEncontrada, 1).Select
    ActiveWindow.ScrollRow = filaEncontrada
    
End Sub

' =========================
' BOTÓN 2 - BUSCAR EN HOJA "Histórico Fechas"
' =========================
Private Sub btnBuscarEnFechasHistorico_Click()
    Dim ws As Worksheet
    Dim ultimaFila As Long, i As Long
    Dim nombreCliente As String
    Dim mejorCoincidencia As String
    Dim maxSimilitud As Double, tolerancia As Double
    Dim filaEncontrada As Long, Similitud As Double
    Dim filaInicio As Long
    
    If Trim(txtBuscarClienteFechas.Value) = "" Then
        MsgBox "Por favor, ingrese un nombre de cliente para buscar.", vbExclamation
        Exit Sub
    End If
    
    Set ws = ObtenerHojaSegura("Histórico Fechas")
    If ws Is Nothing Then
        MsgBox "Error: No se encontró la hoja 'Histórico Fechas'", vbCritical
        Exit Sub
    End If
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    nombreCliente = LCase(Trim(txtBuscarClienteFechas.Value))
    tolerancia = 0.8
    maxSimilitud = 0
    filaEncontrada = 0
    
    ' Búsqueda desde abajo en TODA la columna A sin Exit For
    ' para garantizar que encuentra la coincidencia más reciente
    ' aunque el cliente esté en cualquier parte de la hoja
    For i = ultimaFila To 2 Step -1
        If ws.Cells(i, 1).Value <> "" Then
            Similitud = CalcularSimilitud(nombreCliente, LCase(ws.Cells(i, 1).Value))
            If Similitud > maxSimilitud Then
                maxSimilitud = Similitud
                mejorCoincidencia = ws.Cells(i, 1).Value
                filaEncontrada = i
            End If
        End If
    Next i
    
    If maxSimilitud < tolerancia Then
        MsgBox "Cliente no encontrado en la hoja 'Histórico Fechas'.", vbExclamation
        Exit Sub
    End If
    
    ' Determinar la primera fila del bloque subiendo desde filaEncontrada
    filaInicio = filaEncontrada
    Do While filaInicio > 1
        If QuitarTildes(LCase(ws.Cells(filaInicio - 1, 1).Value)) <> QuitarTildes(LCase(mejorCoincidencia)) Then Exit Do
        filaInicio = filaInicio - 1
    Loop
    
    ' Limpiar textbox ANTES de ocultar
    txtBuscarClienteFechas.Value = ""
    
    ' Ocultar formulario
    Me.Hide
    DoEvents
    
    ' Activar hoja
    ' ScrollRow en filaInicio para que el bloque se vea desde arriba
    ' Select en filaInicio que es donde está el nombre en negro
    ws.Activate
    ActiveWindow.ScrollRow = filaInicio
    ws.Cells(filaInicio, 1).Select
    
End Sub

' =========================
' Función de similitud (Levenshtein)
' =========================
Private Function CalcularSimilitud(ByVal texto1 As String, ByVal texto2 As String) As Double
    Dim longitud1 As Long, longitud2 As Long
    Dim matriz() As Long
    Dim i As Long, j As Long, costo As Long
    
    longitud1 = Len(texto1)
    longitud2 = Len(texto2)
    If longitud1 = 0 Or longitud2 = 0 Then
        CalcularSimilitud = 0
        Exit Function
    End If
    
    ReDim matriz(0 To longitud1, 0 To longitud2)
    For i = 0 To longitud1: matriz(i, 0) = i: Next i
    For j = 0 To longitud2: matriz(0, j) = j: Next j
    
    For i = 1 To longitud1
        For j = 1 To longitud2
            costo = IIf(Mid(texto1, i, 1) = Mid(texto2, j, 1), 0, 1)
            matriz(i, j) = Application.Min(Application.Min(matriz(i - 1, j) + 1, matriz(i, j - 1) + 1), matriz(i - 1, j - 1) + costo)
        Next j
    Next i
    
    CalcularSimilitud = 1 - (matriz(longitud1, longitud2) / Application.Max(longitud1, longitud2))
End Function

' =========================
' Funciones auxiliares
' =========================
Private Function ObtenerHojaSegura(ByVal nombreBuscado As String) As Worksheet
    Dim ws As Worksheet
    Dim nb As String, nr As String
    nb = QuitarTildes(LCase(Trim(nombreBuscado)))
    For Each ws In ThisWorkbook.Sheets
        nr = QuitarTildes(LCase(Trim(ws.Name)))
        If nr = nb Then
            Set ObtenerHojaSegura = ws
            Exit Function
        End If
    Next ws
End Function

Private Function QuitarTildes(ByVal texto As String) As String
    texto = Replace(texto, "á", "a")
    texto = Replace(texto, "é", "e")
    texto = Replace(texto, "í", "i")
    texto = Replace(texto, "ó", "o")
    texto = Replace(texto, "ú", "u")
    QuitarTildes = texto
End Function

Private Sub UserForm_Click()
End Sub
