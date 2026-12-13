VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm2 
   Caption         =   "UserForm2"
   ClientHeight    =   6030
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14250
   OleObjectBlob   =   "UserForm2.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' === Limpiar campos ===
Private Sub btnLimpiarGeneral_Click()
    ClearTextBoxes
    txtNombreCobro.Value = ""
End Sub

Private Sub ClearTextBoxes()
    txtAbono.Value = ""
    txtFechaAbono.Value = ""
End Sub

Private Sub btnRegistrarCobro_Click()
    Dim ws As Worksheet, wsFechas As Worksheet
    Dim ultimaFila As Long, i As Long
    Dim nombreCliente As String, nombreOriginal As String
    Dim mejorSimilitud As Double, similitudActual As Double
    Dim abono As Double, encontrado As Boolean
    Dim montoCuota As Double, montoRestante As Double
    Dim cuotasRestantes As Double, excedentePrevio As Double
    Dim excedenteActual As Double, faltante As Double
    Dim cuotasCubiertas As Double, montoTotalDisponible As Double
    Dim indiceCliente As Long
    Dim filaCliente As Variant
    Dim headerRow As Long
    Dim colInicio As Long, group As Long, filaOffset As Long
    Dim encontradoLibre As Boolean
    Dim fechaAbono As Variant
    Dim mensajeEstado As String
    Dim ciclo As Long
    Dim colorFondo As Long
    Dim colorTexto As Long

    ' Validaciones
    If Trim(txtNombreCobro.Value) = "" Or Trim(txtAbono.Value) = "" Then
        MsgBox "Por favor, complete Nombre y Abono.", vbExclamation
        Exit Sub
    End If
    If Trim(txtFechaAbono.Value) = "" Then
        MsgBox "Por favor, indique la fecha del abono.", vbExclamation
        Exit Sub
    End If
    If Not IsNumeric(txtAbono.Value) Then
        MsgBox "El abono debe ser numerico.", vbExclamation
        Exit Sub
    End If

    ' --- Procesar fecha ---
    On Error Resume Next
    Dim dia As Integer, mes As Integer, anio As Integer
    Dim partes() As String
    Dim entradaFecha As String

    entradaFecha = Trim(txtFechaAbono.Value)
    partes = Split(entradaFecha, "/")

    If UBound(partes) >= 2 Then
        dia = Val(partes(0))
        mes = Val(partes(1))
        anio = Val(partes(2))
        If anio < 100 And anio > 0 Then anio = anio + 2000

        If dia > 0 And dia <= 31 And mes > 0 And mes <= 12 Then
            fechaAbono = DateSerial(anio, mes, dia)
        Else
            fechaAbono = entradaFecha
        End If
    Else
        fechaAbono = entradaFecha
    End If
    On Error GoTo 0

    nombreCliente = Trim(txtNombreCobro.Value)
    abono = CDbl(txtAbono.Value)

    ' Hojas
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Préstamos")
    Set wsFechas = ThisWorkbook.Sheets("fechas")
    On Error GoTo 0

    If ws Is Nothing Or wsFechas Is Nothing Then
        MsgBox "Faltan hojas requeridas.", vbExclamation
        Exit Sub
    End If

    ' Buscar cliente
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    encontrado = False
    mejorSimilitud = 0
    indiceCliente = -1

    For i = 2 To ultimaFila
        If LCase(Trim(ws.Cells(i, 1).Value)) = LCase(nombreCliente) Then
            encontrado = True
            indiceCliente = i
            Exit For
        Else
            similitudActual = SimilarityPercentage(LCase(Trim(ws.Cells(i, 1).Value)), LCase(nombreCliente))
            If similitudActual > mejorSimilitud Then
                mejorSimilitud = similitudActual
                indiceCliente = i
            End If
        End If
    Next i

    If Not encontrado And mejorSimilitud < 0.7 Then
        MsgBox "Cliente no encontrado.", vbExclamation
        Exit Sub
    End If

    nombreOriginal = ws.Cells(indiceCliente, 1).Value
    nombreCliente = nombreOriginal

    ' === Obtener ciclo ===
    ciclo = ws.Cells(indiceCliente, 18).Value

    If ciclo Mod 2 = 0 Then
        colorFondo = RGB(0, 0, 0)
        colorTexto = RGB(255, 255, 255)
    Else
        colorFondo = RGB(255, 255, 255)
        colorTexto = RGB(0, 0, 0)
    End If

    ' Datos financieros
    montoCuota = CDbl(ws.Cells(indiceCliente, 12).Value)
    montoRestante = CDbl(ws.Cells(indiceCliente, 14).Value)
    cuotasRestantes = CDbl(ws.Cells(indiceCliente, 15).Value)
    excedentePrevio = IIf(IsNumeric(ws.Cells(indiceCliente, 16).Value), ws.Cells(indiceCliente, 16).Value, 0)
    faltante = IIf(IsNumeric(ws.Cells(indiceCliente, 17).Value), ws.Cells(indiceCliente, 17).Value, 0)

    ' Calculos
    excedenteActual = excedentePrevio
    montoTotalDisponible = abono + excedentePrevio

    If montoTotalDisponible >= montoCuota Then
        cuotasCubiertas = Int(montoTotalDisponible / montoCuota)
        excedenteActual = montoTotalDisponible Mod montoCuota
        cuotasRestantes = Application.Max(cuotasRestantes - cuotasCubiertas, 0)
    Else
        cuotasCubiertas = 0
        excedenteActual = montoTotalDisponible
    End If

    montoRestante = montoRestante - abono

    If cuotasRestantes > 0 Then
        If excedenteActual > 0 And excedenteActual < montoCuota Then
            faltante = montoCuota - excedenteActual
        Else
            faltante = 0
        End If
    Else
        faltante = 0
    End If

    ' Actualizar Prestamos
    ws.Cells(indiceCliente, 14).Value = Application.RoundDown(montoRestante, 0)
    ws.Cells(indiceCliente, 14).NumberFormat = """L ""#,##0"

    ws.Cells(indiceCliente, 15).Value = cuotasRestantes

    ws.Cells(indiceCliente, 16).Value = Application.RoundDown(excedenteActual, 0)
    ws.Cells(indiceCliente, 16).NumberFormat = """L ""#,##0"

    ws.Cells(indiceCliente, 17).Value = Application.RoundDown(faltante, 0)
    ws.Cells(indiceCliente, 17).NumberFormat = """L ""#,##0"

    ' Registrar en Fechas con colores dinamicos
    filaCliente = Application.Match(nombreCliente, wsFechas.Columns(1), 0)
    If IsError(filaCliente) Then Exit Sub

    headerRow = filaCliente - 1
    colInicio = 2
    encontradoLibre = False

    For group = 0 To 19
        Dim fechaCol As Long, abonoCol As Long
        fechaCol = colInicio + group * 3 + 1
        abonoCol = fechaCol + 1

        For filaOffset = 1 To 10
            If Trim(wsFechas.Cells(headerRow + filaOffset, fechaCol).Value & "") = "" Then

                wsFechas.Cells(headerRow + filaOffset, fechaCol).Value = fechaAbono

                If IsDate(fechaAbono) Then
                    wsFechas.Cells(headerRow + filaOffset, fechaCol).NumberFormat = "dd/mm/yyyy"
                End If

                wsFechas.Cells(headerRow + filaOffset, abonoCol).Value = Round(abono, 0)
                wsFechas.Cells(headerRow + filaOffset, abonoCol).NumberFormat = """L ""#,##0"

                wsFechas.Cells(headerRow + filaOffset, fechaCol).Interior.Color = colorFondo
                wsFechas.Cells(headerRow + filaOffset, fechaCol).Font.Color = colorTexto

                wsFechas.Cells(headerRow + filaOffset, abonoCol).Interior.Color = colorFondo
                wsFechas.Cells(headerRow + filaOffset, abonoCol).Font.Color = colorTexto

                encontradoLibre = True
                Exit For
            End If
        Next filaOffset

        If encontradoLibre Then Exit For
    Next group

    If Not encontradoLibre Then
        MsgBox "El cliente ya tiene 200 abonos registrados.", vbExclamation
        Exit Sub
    End If

    ThisWorkbook.Save

    ' =====================================================
    ' Detectar prestamo cancelado
    ' =====================================================
    If cuotasRestantes = 0 Then

        Dim colA As String, colB As String, colC As String, colD As String
        Dim colE As String, colF As String, colG As String, colH As String
        Dim colI As String, colJ As String, colK As String, colL As String
        Dim colM As String, colR As String, colS As String, colT As String
        Dim fechaInicioStr As String, fechaRefinStr As String

        colA = ws.Cells(indiceCliente, 1).Value
        colB = ws.Cells(indiceCliente, 2).Value
        colC = ws.Cells(indiceCliente, 3).Value
        colD = ws.Cells(indiceCliente, 4).Value
        colE = ws.Cells(indiceCliente, 5).Value
        colF = ws.Cells(indiceCliente, 6).Value
        colG = ws.Cells(indiceCliente, 7).Value
        colH = ws.Cells(indiceCliente, 8).Value
        colI = ws.Cells(indiceCliente, 9).Value
        colJ = ws.Cells(indiceCliente, 10).Value
        colK = ws.Cells(indiceCliente, 11).Value
        colL = ws.Cells(indiceCliente, 12).Value
        colM = ws.Cells(indiceCliente, 13).Value
        colR = ws.Cells(indiceCliente, 18).Value
        colS = ws.Cells(indiceCliente, 19).Value
        colT = ws.Cells(indiceCliente, 20).Value

        If IsDate(colH) Then
            fechaInicioStr = Format(CDate(colH), "dd/mm/yyyy")
        Else
            fechaInicioStr = CStr(colH)
        End If

        If IsDate(colS) Then
            fechaRefinStr = Format(CDate(colS), "dd/mm/yyyy")
        ElseIf Trim(CStr(colS)) = "" Then
            fechaRefinStr = "N/A"
        Else
            fechaRefinStr = CStr(colS)
        End If

        Dim msg As String
        msg = "================================" & vbCrLf
        msg = msg & "      PRESTAMO CANCELADO        " & vbCrLf
        msg = msg & "================================" & vbCrLf
        msg = msg & vbCrLf
        msg = msg & "--- DATOS DEL CLIENTE ---" & vbCrLf
        msg = msg & "Nombre:               " & colA & vbCrLf
        msg = msg & "DNI:                  " & colB & vbCrLf
        msg = msg & "Direccion:            " & colI & vbCrLf
        msg = msg & "Telefono:             " & colJ & vbCrLf
        msg = msg & vbCrLf
        msg = msg & "--- DETALLE DEL PRESTAMO ---" & vbCrLf
        msg = msg & "Tipo:                 " & colC & vbCrLf
        msg = msg & "Periodicidad:         " & colD & vbCrLf
        msg = msg & "Fecha de Inicio:      " & fechaInicioStr & vbCrLf
        msg = msg & "Fecha Refinanc.:      " & fechaRefinStr & vbCrLf
        msg = msg & "Ciclo:                " & colR & vbCrLf
        msg = msg & "Estado:               " & colT & vbCrLf
        msg = msg & vbCrLf
        msg = msg & "--- RESUMEN FINANCIERO ---" & vbCrLf
        msg = msg & "Monto Prestado:       L " & Format(CDbl(colE), "#,##0") & vbCrLf
        msg = msg & "Tasa de Interes:      " & colF & "%" & vbCrLf
        msg = msg & "Total Pagado:         L " & Format(CDbl(colG), "#,##0") & vbCrLf
        msg = msg & "Ganancia Generada:    L " & Format(CDbl(colM), "#,##0") & vbCrLf
        msg = msg & "Cantidad de Cuotas:   " & colK & vbCrLf
        msg = msg & "Monto por Cuota:      L " & Format(CDbl(colL), "#,##0") & vbCrLf
        msg = msg & vbCrLf
        msg = msg & "Cuotas Pendientes:    0" & vbCrLf
        msg = msg & "Monto Pendiente:      L 0" & vbCrLf
        msg = msg & vbCrLf
        msg = msg & "================================" & vbCrLf
        msg = msg & " El prestamo fue cancelado exitosamente!" & vbCrLf
        msg = msg & "================================"

        MsgBox msg, vbInformation, "Prestamo Cancelado - " & colA

    Else

        mensajeEstado = "Cliente: " & nombreCliente & vbCrLf
        mensajeEstado = mensajeEstado & "Monto pagado: L " & Format(Round(abono, 0), "#,##0") & vbCrLf
        mensajeEstado = mensajeEstado & "Cuotas ajustadas: " & cuotasCubiertas & vbCrLf
        mensajeEstado = mensajeEstado & "Monto restante: L " & Format(Round(montoRestante, 0), "#,##0") & vbCrLf
        mensajeEstado = mensajeEstado & "Excedente: L " & Format(Round(excedenteActual, 0), "#,##0") & vbCrLf
        mensajeEstado = mensajeEstado & "Faltante: L " & Format(Round(faltante, 0), "#,##0") & vbCrLf
        mensajeEstado = mensajeEstado & "Cuotas por pagar: " & cuotasRestantes

        MsgBox mensajeEstado, vbInformation, "Registro exitoso"

    End If

    ' Se conserva el abono y la fecha para permitir revisarlos o reutilizarlos.
    ' Solo se corrige/actualiza el nombre con el valor encontrado en la busqueda.
    txtNombreCobro.Value = nombreOriginal
End Sub

Private Sub txtFechaAbono_Change()

End Sub

Private Sub UserForm_Click()

End Sub
