VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} userform4 
   Caption         =   "UserForm4"
   ClientHeight    =   9975.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   20250
   OleObjectBlob   =   "userform4.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "userform4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

' =========================
' BOTON 1 - ESTADO NORMAL
' =========================
Private Sub btnMostrarEstado_Click()
    On Error GoTo ErrorHandler
    Dim ws As Worksheet, wsFechas As Worksheet
    Dim i As Long, ultimaFila As Long
    Dim nombreCliente As String
    Dim tolerancia As Double
    Dim encontrado As Boolean
    Dim ultimaFechaPagoValor As Variant
    Dim ultimoAbonoValor As Variant
    Dim rawMontoRestante As Variant
    Dim rawCuotasPorPagar As Variant
    Dim totalPagar As Variant
    Dim cantidadCuotas As Variant
    
    Set ws = ObtenerHojaSegura("Préstamos")
    Set wsFechas = ObtenerHojaSegura("fechas")
    If ws Is Nothing Or wsFechas Is Nothing Then
        MsgBox "Error: hojas no encontradas", vbCritical
        Exit Sub
    End If
    
    nombreCliente = LCase(Trim(txtNombreCliente.Value))
    If nombreCliente = "" Then Exit Sub
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    tolerancia = Len(nombreCliente) * 0.2
    encontrado = False
    
    For i = 2 To ultimaFila
        If Levenshtein(LCase(ws.Cells(i, 1).Value), nombreCliente) <= tolerancia Then
            
            txtNombreCliente.Value = ws.Cells(i, 1).Value
            
            ' === ASIGNACIÓN CORRECTA POR COLUMNA ===
            txtDNI.Value = ws.Cells(i, 2).Value                    ' B
            txtTipoPrestamo.Value = ws.Cells(i, 3).Value           ' C
            txtPeriodicidad.Value = ws.Cells(i, 4).Value           ' D
            txtMontoPrestamo.Value = ws.Cells(i, 5).Value          ' E
            txtTasaInteres.Value = ws.Cells(i, 6).Value            ' F
            txtTotalPagar.Value = ws.Cells(i, 7).Value             ' G
            
            If IsDate(ws.Cells(i, 8).Value) Then
                txtFechaInicio.Value = Format(ws.Cells(i, 8).Value, "dd/mm/yyyy")
            Else
                txtFechaInicio.Value = ws.Cells(i, 8).Value
            End If
            
            txtDireccion.Value = ws.Cells(i, 9).Value              ' I
            txtTelefono.Value = ws.Cells(i, 10).Value              ' J
            txtCantidadCuotas.Value = ws.Cells(i, 11).Value        ' K
            txtMontoPorCuota.Value = ws.Cells(i, 12).Value         ' L
            txtGananciaPrestamo.Value = ws.Cells(i, 13).Value      ' M
            
            txtMontoRestante.Value = ws.Cells(i, 14).Value         ' N
            txtCuotasPorPagar.Value = ws.Cells(i, 15).Value        ' O
            
            ' ======================== CÁLCULOS CORREGIDOS ========================
            totalPagar = ws.Cells(i, 7).Value                      ' Columna G
            cantidadCuotas = ws.Cells(i, 11).Value                 ' Columna K
            rawMontoRestante = ws.Cells(i, 14).Value               ' Columna N
            rawCuotasPorPagar = ws.Cells(i, 15).Value              ' Columna O
            
            ' txtMontoPagado
            If IsEmpty(rawMontoRestante) Or rawMontoRestante = 0 Then
                txtMontoPagado.Value = totalPagar                  ' Si Monto Restante = 0 ? Total a Pagar
            Else
                txtMontoPagado.Value = totalPagar - rawMontoRestante   ' Total - Restante
            End If
            
            ' txtCuotasPagadas
            If IsEmpty(rawCuotasPorPagar) Or rawCuotasPorPagar = 0 Then
                txtCuotasPagadas.Value = cantidadCuotas            ' Si Cuotas por Pagar = 0 ? Cantidad Total de Cuotas
            Else
                txtCuotasPagadas.Value = cantidadCuotas - rawCuotasPorPagar ' Total Cuotas - Cuotas por Pagar
            End If
            
            ' Resto de campos
            txtExcedente.Value = ws.Cells(i, 16).Value             ' P
            txtFaltante.Value = ws.Cells(i, 17).Value              ' Q
            txtCiclo.Value = ws.Cells(i, 18).Value                 ' R
            txtEstado.Value = ws.Cells(i, 20).Value                ' T
            
            If IsDate(ws.Cells(i, 19).Value) Then                  ' S
                txtFechaRefinanciamiento.Value = Format(ws.Cells(i, 19).Value, "dd/mm/yyyy")
            Else
                txtFechaRefinanciamiento.Value = ws.Cells(i, 19).Value
            End If
            
            ' === NUEVOS CAMPOS: Capital Recuperado (V) e Interés Cobrado (W) ===
            txtCapitalRecuperado.Value = ws.Cells(i, 22).Value     ' V
            txtInteresCobrado.Value = ws.Cells(i, 23).Value        ' W
            
            ' Última fecha de pago y último abono (monto)
            Call BuscarUltimoPago(wsFechas, ws.Cells(i, 1).Value, ultimaFechaPagoValor, ultimoAbonoValor)
            If IsDate(ultimaFechaPagoValor) Then
                txtUltimoPago.Value = Format(ultimaFechaPagoValor, "dd/mm/yyyy")
            Else
                txtUltimoPago.Value = "Sin registro"
            End If
            
            If Not IsEmpty(ultimoAbonoValor) Then
                txtUltimoAbono.Value = ultimoAbonoValor
            Else
                txtUltimoAbono.Value = "Sin registro"
            End If
            
            encontrado = True
            Exit For
        End If
    Next i
    
    If Not encontrado Then MsgBox "Cliente no encontrado", vbInformation
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub

' =========================
' BOTON 2 - HISTORICO
' =========================
Private Sub btnMostrarEstadoHistorico_Click()
    On Error GoTo ErrorHandler
    Dim ws As Worksheet, wsFechas As Worksheet
    Dim i As Long, ultimaFila As Long
    Dim nombreCliente As String
    Dim tolerancia As Double
    Dim encontrado As Boolean
    Dim ultimaFechaPagoValor As Variant
    Dim ultimoAbonoValor As Variant
    Dim rawMontoRestante As Variant
    Dim rawCuotasPorPagar As Variant
    Dim totalPagar As Variant
    Dim cantidadCuotas As Variant
    
    Set ws = ObtenerHojaSegura("Histórico Préstamos")
    Set wsFechas = ObtenerHojaSegura("Histórico Fechas")
    If ws Is Nothing Or wsFechas Is Nothing Then
        MsgBox "Error: hojas histórico no encontradas", vbCritical
        Exit Sub
    End If
    
    nombreCliente = LCase(Trim(txtNombreCliente.Value))
    If nombreCliente = "" Then Exit Sub
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    tolerancia = Len(nombreCliente) * 0.2
    encontrado = False
    
    For i = ultimaFila To 2 Step -1
        If Levenshtein(LCase(ws.Cells(i, 1).Value), nombreCliente) <= tolerancia Then
            
            txtNombreCliente.Value = ws.Cells(i, 1).Value
            
            txtDNI.Value = ws.Cells(i, 2).Value
            txtTipoPrestamo.Value = ws.Cells(i, 3).Value
            txtPeriodicidad.Value = ws.Cells(i, 4).Value
            txtMontoPrestamo.Value = ws.Cells(i, 5).Value
            txtTasaInteres.Value = ws.Cells(i, 6).Value
            txtTotalPagar.Value = ws.Cells(i, 7).Value
            
            If IsDate(ws.Cells(i, 8).Value) Then
                txtFechaInicio.Value = Format(ws.Cells(i, 8).Value, "dd/mm/yyyy")
            Else
                txtFechaInicio.Value = ws.Cells(i, 8).Value
            End If
            
            txtDireccion.Value = ws.Cells(i, 9).Value
            txtTelefono.Value = ws.Cells(i, 10).Value
            txtCantidadCuotas.Value = ws.Cells(i, 11).Value
            txtMontoPorCuota.Value = ws.Cells(i, 12).Value
            txtGananciaPrestamo.Value = ws.Cells(i, 13).Value
            
            txtMontoRestante.Value = ws.Cells(i, 14).Value
            txtCuotasPorPagar.Value = ws.Cells(i, 15).Value
            
            ' ======================== CÁLCULOS CORREGIDOS ========================
            totalPagar = ws.Cells(i, 7).Value
            cantidadCuotas = ws.Cells(i, 11).Value
            rawMontoRestante = ws.Cells(i, 14).Value
            rawCuotasPorPagar = ws.Cells(i, 15).Value
            
            ' txtMontoPagado
            If IsEmpty(rawMontoRestante) Or rawMontoRestante = 0 Then
                txtMontoPagado.Value = totalPagar
            Else
                txtMontoPagado.Value = totalPagar - rawMontoRestante
            End If
            
            ' txtCuotasPagadas
            If IsEmpty(rawCuotasPorPagar) Or rawCuotasPorPagar = 0 Then
                txtCuotasPagadas.Value = cantidadCuotas
            Else
                txtCuotasPagadas.Value = cantidadCuotas - rawCuotasPorPagar
            End If
            
            txtExcedente.Value = ws.Cells(i, 16).Value
            txtFaltante.Value = ws.Cells(i, 17).Value
            txtCiclo.Value = ws.Cells(i, 18).Value
            txtEstado.Value = ws.Cells(i, 20).Value
            
            If IsDate(ws.Cells(i, 19).Value) Then
                txtFechaRefinanciamiento.Value = Format(ws.Cells(i, 19).Value, "dd/mm/yyyy")
            Else
                txtFechaRefinanciamiento.Value = ws.Cells(i, 19).Value
            End If
            
            ' === NUEVOS CAMPOS: Capital Recuperado (V) e Interés Cobrado (W) ===
            txtCapitalRecuperado.Value = ws.Cells(i, 22).Value     ' V
            txtInteresCobrado.Value = ws.Cells(i, 23).Value        ' W
            
            Call BuscarUltimoPagoHistorico(wsFechas, ws.Cells(i, 1).Value, ultimaFechaPagoValor, ultimoAbonoValor)
            If IsDate(ultimaFechaPagoValor) Then
                txtUltimoPago.Value = Format(ultimaFechaPagoValor, "dd/mm/yyyy")
            Else
                txtUltimoPago.Value = "Sin registro"
            End If
            
            If Not IsEmpty(ultimoAbonoValor) Then
                txtUltimoAbono.Value = ultimoAbonoValor
            Else
                txtUltimoAbono.Value = "Sin registro"
            End If
            
            encontrado = True
            Exit For
        End If
    Next i
    
    If Not encontrado Then MsgBox "Cliente no encontrado en histórico", vbInformation
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub

' =========================
' LIMPIAR
' =========================
Private Sub btnLimpiar_Click()
    ClearTextBoxes
End Sub

' =========================
' FUNCIONES AUXILIARES (PUBLIC para ser visibles desde cualquier módulo)
' =========================

Public Sub BuscarUltimoPago(wsFechas As Worksheet, cliente As String, ByRef fechaOut As Variant, ByRef montoOut As Variant)
    Dim i As Long, ultimaFila As Long, filaInicio As Long
    Dim g As Long, r As Long, valorFecha As Variant, valorMonto As Variant
   
    fechaOut = Empty
    montoOut = Empty
   
    ultimaFila = wsFechas.Cells(wsFechas.Rows.Count, "A").End(xlUp).Row
    filaInicio = 0
    For i = 1 To ultimaFila
        If QuitarTildes(LCase(Trim(wsFechas.Cells(i, 1).Value))) = QuitarTildes(LCase(Trim(cliente))) Then
            filaInicio = i: Exit For
        End If
    Next i
    If filaInicio = 0 Then Exit Sub
   
    For g = 0 To 19
        For r = filaInicio To filaInicio + 10
            valorFecha = wsFechas.Cells(r, 3 + g * 3).Value
            If Not IsEmpty(valorFecha) Then
                fechaOut = valorFecha
                valorMonto = wsFechas.Cells(r, 4 + g * 3).Value  ' columna a la derecha de la fecha
                montoOut = valorMonto
            End If
        Next r
    Next g
End Sub

Public Sub BuscarUltimoPagoHistorico(wsFechas As Worksheet, cliente As String, ByRef fechaOut As Variant, ByRef montoOut As Variant)
    Dim i As Long, ultimaFila As Long, filaInicio As Long, blockStart As Long
    Dim g As Long, r As Long, valorFecha As Variant, valorMonto As Variant
   
    fechaOut = Empty
    montoOut = Empty
   
    ultimaFila = wsFechas.Cells(wsFechas.Rows.Count, "A").End(xlUp).Row
    filaInicio = 0
    For i = ultimaFila To 1 Step -1
        If QuitarTildes(LCase(Trim(wsFechas.Cells(i, 1).Value))) = QuitarTildes(LCase(Trim(cliente))) Then
            filaInicio = i: Exit For
        End If
    Next i
    If filaInicio = 0 Then Exit Sub
   
    blockStart = filaInicio
    Do While blockStart > 1
        If QuitarTildes(LCase(Trim(wsFechas.Cells(blockStart - 1, 1).Value))) <> QuitarTildes(LCase(Trim(cliente))) Then Exit Do
        blockStart = blockStart - 1
    Loop
    filaInicio = blockStart
   
    For g = 0 To 19
        For r = filaInicio To filaInicio + 10
            valorFecha = wsFechas.Cells(r, 3 + g * 3).Value
            If Not IsEmpty(valorFecha) Then
                fechaOut = valorFecha
                valorMonto = wsFechas.Cells(r, 4 + g * 3).Value  ' columna a la derecha de la fecha
                montoOut = valorMonto
            End If
        Next r
    Next g
End Sub

Public Function Levenshtein(s1 As String, s2 As String) As Long
    Dim i As Long, j As Long
    Dim d() As Long
    ReDim d(0 To Len(s1), 0 To Len(s2))
    For i = 0 To Len(s1): d(i, 0) = i: Next
    For j = 0 To Len(s2): d(0, j) = j: Next
    For i = 1 To Len(s1)
        For j = 1 To Len(s2)
            d(i, j) = Application.Min(d(i - 1, j) + 1, d(i, j - 1) + 1, d(i - 1, j - 1) + IIf(Mid(s1, i, 1) = Mid(s2, j, 1), 0, 1))
        Next j
    Next i
    Levenshtein = d(Len(s1), Len(s2))
End Function

Public Function ObtenerHojaSegura(ByVal nombreBuscado As String) As Worksheet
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

Public Function QuitarTildes(ByVal texto As String) As String
    texto = Replace(texto, "á", "a")
    texto = Replace(texto, "é", "e")
    texto = Replace(texto, "í", "i")
    texto = Replace(texto, "ó", "o")
    texto = Replace(texto, "ú", "u")
    QuitarTildes = texto
End Function

Private Sub ClearTextBoxes()
    txtDNI.Value = ""
    txtTipoPrestamo.Value = ""
    txtMontoPrestamo.Value = ""
    txtTasaInteres.Value = ""
    txtTotalPagar.Value = ""
    txtFechaInicio.Value = ""
    txtDireccion.Value = ""
    txtTelefono.Value = ""
    txtCantidadCuotas.Value = ""
    txtMontoPorCuota.Value = ""
    txtGananciaPrestamo.Value = ""
    txtMontoRestante.Value = ""
    txtCuotasPorPagar.Value = ""
    txtMontoPagado.Value = ""
    txtCuotasPagadas.Value = ""
    txtExcedente.Value = ""
    txtFaltante.Value = ""
    txtPeriodicidad.Value = ""
    txtUltimoPago.Value = ""
    txtUltimoAbono.Value = ""
    txtCiclo.Value = ""
    txtFechaRefinanciamiento.Value = ""
    txtEstado.Value = ""
    txtCapitalRecuperado.Value = ""
    txtInteresCobrado.Value = ""
End Sub

Private Sub Label20_Click()

End Sub

Private Sub txtCuotasPagadas_Change()
End Sub

Private Sub txtUltimoAbono_Change()

End Sub

Private Sub UserForm_Click()
End Sub
