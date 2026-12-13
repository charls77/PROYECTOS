VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm3 
   Caption         =   "UserForm3"
   ClientHeight    =   4845
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14070
   OleObjectBlob   =   "UserForm3.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 Public RangoTemporal As Range

Private Sub btnBuscarCliente_Click()
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim nombreCliente As String
    Dim mejorCoincidencia As String
    Dim maxSimilitud As Double
    Dim tolerancia As Double
    Dim filaEncontrada As Long
    Dim Similitud As Double

    ' Usamos la nueva función para buscar la hoja sin problemas de tildes
    Set ws = ObtenerHojaSegura("Prestamos")
    
    If ws Is Nothing Then
        MsgBox "Error: La hoja 'Préstamos' no existe o no se detecta.", vbCritical
        Exit Sub
    End If

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    tolerancia = 0.8

    If Trim(txtBuscarCliente.Value) = "" Then
        MsgBox "Por favor, ingrese un nombre de cliente para buscar.", vbExclamation
        Exit Sub
    End If

    nombreCliente = LCase(Trim(txtBuscarCliente.Value))
    maxSimilitud = 0
    filaEncontrada = 0

    For i = 2 To ultimaFila
        Similitud = CalcularSimilitud(nombreCliente, LCase(ws.Cells(i, 1).Value))
        If Similitud > maxSimilitud Then
            maxSimilitud = Similitud
            mejorCoincidencia = ws.Cells(i, 1).Value
            filaEncontrada = i
        End If
    Next i

    If maxSimilitud >= tolerancia Then
        Call MostrarEstadoDeCuenta(ws, filaEncontrada)
        ws.Activate
        Application.GoTo ws.Cells(filaEncontrada, 1), True
        Unload Me
    Else
        MsgBox "Cliente no encontrado. Intente nuevamente.", vbExclamation
    End If
End Sub

Private Sub btnBuscarUltimoHistorico_Click()
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim nombreCliente As String
    Dim mejorCoincidencia As String
    Dim maxSimilitud As Double
    Dim tolerancia As Double
    Dim filaEncontrada As Long
    Dim Similitud As Double

    ' Usamos la nueva función para buscar la hoja sin problemas de tildes
    Set ws = ObtenerHojaSegura("Historico Prestamos")
    
    If ws Is Nothing Then
        MsgBox "Error: La hoja 'Histórico Préstamos' no existe o no se detecta.", vbCritical
        Exit Sub
    End If

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    tolerancia = 0.8

    If Trim(txtBuscarCliente.Value) = "" Then
        MsgBox "Ingrese un nombre.", vbExclamation
        Exit Sub
    End If

    nombreCliente = LCase(Trim(txtBuscarCliente.Value))
    maxSimilitud = 0
    filaEncontrada = 0

    For i = ultimaFila To 2 Step -1
        Similitud = CalcularSimilitud(nombreCliente, LCase(ws.Cells(i, 1).Value))
        If Similitud > maxSimilitud Then
            maxSimilitud = Similitud
            mejorCoincidencia = ws.Cells(i, 1).Value
            filaEncontrada = i
        End If
        If maxSimilitud >= tolerancia Then Exit For
    Next i

    If filaEncontrada = 0 Or maxSimilitud < tolerancia Then
        MsgBox "No se encontró en Histórico Préstamos." & vbCrLf & _
               "Probablemente se confundió de botón, pruebe con 'Buscar Cliente'.", vbExclamation
        Exit Sub
    End If

    ws.Activate
    Application.GoTo ws.Cells(filaEncontrada, 1), True
    Unload Me
End Sub

Private Sub MostrarEstadoDeCuenta(ws As Worksheet, fila As Long)
    Dim nombreCliente As String
    Dim dni As String
    Dim tipoPrestamo As String
    Dim periodicidad As String
    Dim montoPrestamo As Double
    Dim tasaInteres As Double
    Dim totalPagar As Double
    Dim fechaInicio As String
    Dim direccion As String
    Dim telefono As String
    Dim cantidadCuotas As Long
    Dim montoPorCuota As Double
    Dim gananciaPrestamo As Double
    Dim montoRestante As Double
    Dim cuotasPorPagar As Long
    Dim cuotasPagadas As Long
    Dim montoPagado As Double

    nombreCliente = ws.Cells(fila, 1).Value
    dni = ws.Cells(fila, 2).Value
    tipoPrestamo = ws.Cells(fila, 3).Value
    periodicidad = ws.Cells(fila, 4).Value
    montoPrestamo = ws.Cells(fila, 5).Value
    tasaInteres = ws.Cells(fila, 6).Value
    totalPagar = ws.Cells(fila, 7).Value
    fechaInicio = ws.Cells(fila, 8).Value
    direccion = ws.Cells(fila, 9).Value
    telefono = ws.Cells(fila, 10).Value
    cantidadCuotas = ws.Cells(fila, 11).Value
    montoPorCuota = ws.Cells(fila, 12).Value
    gananciaPrestamo = ws.Cells(fila, 13).Value
    montoRestante = ws.Cells(fila, 14).Value
    cuotasPorPagar = ws.Cells(fila, 15).Value

    cuotasPagadas = cantidadCuotas - cuotasPorPagar
    montoPagado = totalPagar - montoRestante

    Dim mensajeEstado As String
    mensajeEstado = "Información del Cliente" & vbCrLf & String(40, "-") & vbCrLf & _
                    "Cliente: " & nombreCliente & vbCrLf & _
                    "DNI: " & dni & vbCrLf & _
                    "Tipo de Préstamo: " & tipoPrestamo & vbCrLf & _
                    "Periodicidad: " & periodicidad & vbCrLf & _
                    "Monto del Préstamo: L " & Format(Round(montoPrestamo, 0), "#,##0") & vbCrLf & _
                    "Tasa de Interés: " & tasaInteres & "%" & vbCrLf & _
                    "Total a Pagar: L " & Format(Round(totalPagar, 0), "#,##0") & vbCrLf & _
                    "Fecha de Inicio: " & fechaInicio & vbCrLf & _
                    "Dirección: " & direccion & vbCrLf & _
                    "Teléfono: " & telefono & vbCrLf & _
                    "Cantidad de Cuotas: " & cantidadCuotas & vbCrLf & _
                    "Monto por Cuota: L " & Format(Round(montoPorCuota, 0), "#,##0") & vbCrLf & _
                    "Ganancia del Préstamo: L " & Format(Round(gananciaPrestamo, 0), "#,##0") & vbCrLf & _
                    "Monto Restante: L " & Format(Round(montoRestante, 0), "#,##0") & vbCrLf & _
                    "Cuotas Pagadas: " & cuotasPagadas & vbCrLf & _
                    "Cuotas por Pagar: " & cuotasPorPagar & vbCrLf & _
                    "Monto Pagado: L " & Format(Round(montoPagado, 0), "#,##0")

    MsgBox mensajeEstado, vbInformation, "Información del cliente - " & nombreCliente
End Sub

Private Function CalcularSimilitud(ByVal texto1 As String, ByVal texto2 As String) As Double
    Dim longitudTexto1 As Long, longitudTexto2 As Long
    Dim matriz() As Long
    Dim i As Long, j As Long, costo As Long

    longitudTexto1 = Len(texto1)
    longitudTexto2 = Len(texto2)

    ReDim matriz(0 To longitudTexto1, 0 To longitudTexto2)

    For i = 0 To longitudTexto1
        matriz(i, 0) = i
    Next i

    For j = 0 To longitudTexto2
        matriz(0, j) = j
    Next j

    For i = 1 To longitudTexto1
        For j = 1 To longitudTexto2
            If Mid(texto1, i, 1) = Mid(texto2, j, 1) Then
                costo = 0
            Else
                costo = 1
            End If
            matriz(i, j) = Application.Min(Application.Min(matriz(i - 1, j) + 1, matriz(i, j - 1) + 1), matriz(i - 1, j - 1) + costo)
        Next j
    Next i

    CalcularSimilitud = 1 - (matriz(longitudTexto1, longitudTexto2) / Application.Max(longitudTexto1, longitudTexto2))
End Function

' === NUEVAS FUNCIONES PARA EVITAR ERRORES DE TILDES ===

Private Function ObtenerHojaSegura(ByVal nombreBuscado As String) As Worksheet
    Dim ws As Worksheet
    Dim nombreReal As String
    
    ' Limpiamos el nombre que enviamos a buscar
    nombreBuscado = QuitarTildes(LCase(Trim(nombreBuscado)))
    
    For Each ws In ThisWorkbook.Sheets
        ' Limpiamos el nombre de cada hoja en Excel para compararlas
        nombreReal = QuitarTildes(LCase(Trim(ws.Name)))
        
        If nombreReal = nombreBuscado Then
            Set ObtenerHojaSegura = ws
            Exit Function
        End If
    Next ws
    
    Set ObtenerHojaSegura = Nothing
End Function

Private Function QuitarTildes(ByVal texto As String) As String
    Dim t As String
    t = texto
    t = Replace(t, "á", "a")
    t = Replace(t, "é", "e")
    t = Replace(t, "í", "i")
    t = Replace(t, "ó", "o")
    t = Replace(t, "ú", "u")
    QuitarTildes = t
End Function

Private Sub UserForm_Click()

End Sub
