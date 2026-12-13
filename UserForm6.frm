VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm6 
   Caption         =   "UserForm6"
   ClientHeight    =   9585.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15705
   OleObjectBlob   =   "UserForm6.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim ws As Worksheet
Dim wsRespaldo As Worksheet
Dim filaCliente As Long

Private Sub txtPeriodicidadActual_Change()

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
' =========================
' INICIALIZAR
' =========================
Private Sub UserForm_Initialize()

    With cmbNuevaPerioricidad
        .Clear
        .AddItem "Diario"
        .AddItem "Semanal"
        .AddItem "Quincenal"
        .AddItem "Mensual"
        .AddItem "Anual"
    End With

    With cmbTipoPrestamo
        .Clear
        .AddItem "Préstamo sin garantía"
        .AddItem "Préstamo Hipotecario"
        .AddItem "Préstamo Prendario"
        .AddItem "Préstamo con Garantía (Aval)"
    End With

End Sub

' =========================
' SIMILITUD (LEVENSHTEIN)
' =========================
Private Function Similitud(ByVal s1 As String, ByVal s2 As String) As Double

    Dim i As Long, j As Long
    Dim d() As Long
    Dim cost As Long

    ReDim d(0 To Len(s1), 0 To Len(s2))

    For i = 0 To Len(s1): d(i, 0) = i: Next
    For j = 0 To Len(s2): d(0, j) = j: Next

    For i = 1 To Len(s1)
        For j = 1 To Len(s2)
            If Mid(s1, i, 1) = Mid(s2, j, 1) Then cost = 0 Else cost = 1
            d(i, j) = Application.Min( _
                Application.Min(d(i - 1, j) + 1, d(i, j - 1) + 1), _
                d(i - 1, j - 1) + cost)
        Next j
    Next i

    Similitud = 1 - (d(Len(s1), Len(s2)) / Application.Max(Len(s1), Len(s2)))

End Function

' =========================
' BUSCAR CLIENTE (50%)
' =========================
Private Sub btnBuscarCliente_Click()

    Dim ultimaFila As Long, i As Long
    Dim nombreBuscado As String
    Dim mejorSimilitud As Double, simActual As Double
    Dim indice As Long

    Set ws = ThisWorkbook.Sheets("Préstamos")

    nombreBuscado = LCase(Trim(txtNombreCliente.Value))
    If nombreBuscado = "" Then Exit Sub

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    mejorSimilitud = 0
    indice = -1

    For i = 2 To ultimaFila
        simActual = Similitud(nombreBuscado, LCase(ws.Cells(i, 1).Value))
        If simActual > mejorSimilitud Then
            mejorSimilitud = simActual
            indice = i
        End If
    Next i

    If mejorSimilitud < 0.5 Then
        MsgBox "Cliente no encontrado", vbExclamation
        Exit Sub
    End If

    filaCliente = indice

    txtNombreCliente.Value = ws.Cells(indice, 1).Value
    txtMontoActual.Value = ws.Cells(indice, 5).Value
    txtTasaActual.Value = ws.Cells(indice, 6).Value
    txtPeriodicidadActual.Value = ws.Cells(indice, 4).Value
    txtCuotasRestantes.Value = ws.Cells(indice, 15).Value
    txtMontoRestante.Value = ws.Cells(indice, 14).Value
    txtCuotaActual.Value = ws.Cells(indice, 12).Value
    txtCicloActual.Value = ws.Cells(indice, 18).Value

End Sub

' =========================
' CALCULAR
' =========================
Private Sub btnCalcular_Click()

    Dim base As Double, tasa As Double, ganancia As Double

    tasa = CDbl(txtNuevaTasa.Value) / 100
    ganancia = CDbl(txtNuevoPrestamo.Value) * tasa

    base = CDbl(txtMontoRestante.Value) + CDbl(txtNuevoPrestamo.Value) + ganancia

    txtGanancia.Value = Round(ganancia, 0)
    txtNuevaBase.Value = Round(base, 0)

    txtTotalCuotas.Value = CLng(txtCuotasRestantes.Value) + CLng(txtNuevaCantidadCuotas.Value)

    txtNuevaCuota.Value = Round(base / txtTotalCuotas.Value, 0)

End Sub

' =========================
' CREAR / REEMPLAZAR RESPALDO
' =========================
Private Sub CrearRespaldo()

    Dim filaR As Long, i As Long
    Dim nombreCliente As String
    Dim filaExistente As Long

    nombreCliente = ws.Cells(filaCliente, 1).Value

    On Error Resume Next
    Set wsRespaldo = ThisWorkbook.Sheets("Respaldo")
    On Error GoTo 0

    If wsRespaldo Is Nothing Then
        Set wsRespaldo = ThisWorkbook.Sheets.Add
        wsRespaldo.Name = "Respaldo"
        ws.Rows(1).Copy wsRespaldo.Rows(1)
    End If

    filaExistente = 0

    For i = 2 To wsRespaldo.Cells(wsRespaldo.Rows.Count, "A").End(xlUp).Row
        If wsRespaldo.Cells(i, 1).Value = nombreCliente Then
            filaExistente = i
            Exit For
        End If
    Next i

    If filaExistente > 0 Then
        ws.Rows(filaCliente).Copy wsRespaldo.Rows(filaExistente)
    Else
        filaR = wsRespaldo.Cells(wsRespaldo.Rows.Count, "A").End(xlUp).Row + 1
        ws.Rows(filaCliente).Copy wsRespaldo.Rows(filaR)
    End If

End Sub

' =========================
' REFINANCIAR
' =========================
Private Sub btnRefinanciar_Click()

    Dim r As VbMsgBoxResult
    Dim nuevaBase As Double
    Dim ciclo As Long

    r = MsgBox("¿Confirmar refinanciamiento?", vbYesNo + vbQuestion)
    If r = vbNo Then Exit Sub

    Set ws = ThisWorkbook.Sheets("Préstamos")

    Call CrearRespaldo

    nuevaBase = CDbl(txtNuevaBase.Value)

    ws.Cells(filaCliente, 5).Value = ws.Cells(filaCliente, 5).Value + CDbl(txtNuevoPrestamo.Value)
    ws.Cells(filaCliente, 6).Value = txtNuevaTasa.Value
    ws.Cells(filaCliente, 4).Value = cmbNuevaPerioricidad.Value
    ws.Cells(filaCliente, 3).Value = cmbTipoPrestamo.Value

    ws.Cells(filaCliente, 7).Value = nuevaBase
    ws.Cells(filaCliente, 14).Value = nuevaBase

    ws.Cells(filaCliente, 11).Value = txtTotalCuotas.Value
    ws.Cells(filaCliente, 15).Value = txtTotalCuotas.Value

    ws.Cells(filaCliente, 12).Value = txtNuevaCuota.Value

    ws.Cells(filaCliente, 13).Value = ws.Cells(filaCliente, 13).Value + CDbl(txtGanancia.Value)

    ciclo = ws.Cells(filaCliente, 18).Value + 1
    ws.Cells(filaCliente, 18).Value = ciclo

    ws.Cells(filaCliente, 19).Value = txtFechaRefinanciamiento.Value

    If ciclo = 1 Then
        ws.Cells(filaCliente, 20).Value = "Activo"
    Else
        ws.Cells(filaCliente, 20).Value = "Refinanciado"
    End If

    ThisWorkbook.Save

    MsgBox "Refinanciamiento aplicado", vbInformation

    Unload Me

End Sub

' =========================
' DESHACER (CORREGIDO)
' =========================
Private Sub btnDeshacer_Click()

    Dim ws As Worksheet, wsRespaldo As Worksheet
    Dim ultimaFila As Long
    Dim nombre As String
    Dim i As Long, filaDestino As Long
    Dim col As Long
    Dim r As VbMsgBoxResult

    r = MsgBox("¿Desea deshacer el último refinanciamiento?", vbYesNo + vbQuestion)
    If r = vbNo Then Exit Sub

    Set ws = ThisWorkbook.Sheets("Préstamos")
    Set wsRespaldo = ThisWorkbook.Sheets("Respaldo")

    ultimaFila = wsRespaldo.Cells(wsRespaldo.Rows.Count, "A").End(xlUp).Row

    If ultimaFila < 2 Then
        MsgBox "No hay respaldo disponible", vbExclamation
        Exit Sub
    End If

    nombre = wsRespaldo.Cells(ultimaFila, 1).Value

    filaDestino = 0
    For i = 2 To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If ws.Cells(i, 1).Value = nombre Then
            filaDestino = i
            Exit For
        End If
    Next i

    If filaDestino = 0 Then
        MsgBox "Cliente no encontrado", vbExclamation
        Exit Sub
    End If

    ' Restaurar hasta columna T (20)
    For col = 1 To 20
        ws.Cells(filaDestino, col).Value = wsRespaldo.Cells(ultimaFila, col).Value
    Next col

    wsRespaldo.Rows(ultimaFila).Delete

    ThisWorkbook.Save

    MsgBox "Refinanciamiento revertido", vbInformation

End Sub


