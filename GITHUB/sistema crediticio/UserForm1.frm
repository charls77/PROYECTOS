VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "UserForm1"
   ClientHeight    =   8760.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   19815
   OleObjectBlob   =   "UserForm1.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub UserForm_Activate()
    If SesionRol = "cobrador" Then
        Me.Hide
        MsgBox "Acceso denegado. Su rol no tiene permiso para este módulo.", _
               vbCritical, "Acceso denegado"
        Unload Me
        Exit Sub
    End If
End Sub
Private Sub UserForm_Initialize()
    

    With cmbTipoPrestamoGeneral
        .Clear
        .AddItem "Préstamo sin garantía"
        .AddItem "Préstamo Hipotecario"
        .AddItem "Préstamo Prendario"
        .AddItem "Préstamo con Garantía (Aval)"
    End With
    
    With cmbTipoPrestamo
        .Clear
        .AddItem "Diario"
        .AddItem "Semanal"
        .AddItem "Quincenal"
        .AddItem "Mensual"
        .AddItem "Anual"
    End With
End Sub

Private Sub btnIngresarPrestamo_Click()
    Dim ws As Worksheet
    Dim wsFechas As Worksheet
    Dim ultimaFila As Long
    Dim bloqueInicio As Long
    Dim totalPagar As Double
    Dim montoCuota As Double
    Dim tasaInteresDecimal As Double
    Dim i As Long, j As Long
    Dim colInicio As Long
    Dim nombreCliente As String
    Dim filaExistente As Variant
    Dim dni As String
    
    If Trim(txtNombre.Value) = "" Or _
       Trim(txtDNI.Value) = "" Or _
       Trim(txtMontoPrestamo.Value) = "" Or _
       Trim(txtTasaInteres.Value) = "" Then
        MsgBox "Por favor, complete todos los campos obligatorios.", vbExclamation
        Exit Sub
    End If
    
    nombreCliente = Trim(txtNombre.Value)
    dni = Trim(txtDNI.Value)
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Préstamos")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add
        ws.Name = "Préstamos"
    End If
    
    On Error Resume Next
    Set wsFechas = ThisWorkbook.Sheets("Fechas")
    On Error GoTo 0
    If wsFechas Is Nothing Then
        Set wsFechas = ThisWorkbook.Sheets.Add
        wsFechas.Name = "Fechas"
    End If
    
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    
    If ultimaFila = 2 Then
        With ws
            .Cells(1, 1).Value = "Nombre del Cliente"
            .Cells(1, 2).Value = "DNI"
            .Cells(1, 3).Value = "Tipo de Préstamo"
            .Cells(1, 4).Value = "Periodicidad del Préstamo"
            .Cells(1, 5).Value = "Monto del Préstamo"
            .Cells(1, 6).Value = "Tasa de Interés"
            .Cells(1, 7).Value = "Total a Pagar"
            .Cells(1, 8).Value = "Fecha de Inicio"
            .Cells(1, 9).Value = "Dirección"
            .Cells(1, 10).Value = "Teléfono"
            .Cells(1, 11).Value = "Cantidad de Cuotas"
            .Cells(1, 12).Value = "Monto de la Cuota"
            .Cells(1, 13).Value = "Ganancia del Préstamo"
            .Cells(1, 14).Value = "Monto Restante"
            .Cells(1, 15).Value = "Cuotas por Pagar"
            .Cells(1, 16).Value = "Excedente"
            .Cells(1, 17).Value = "Faltante"
            .Cells(1, 18).Value = "Ciclo"
            .Cells(1, 19).Value = "Fecha Refinanciamiento"
            .Cells(1, 20).Value = "Estado"
            
            With .Range("A1:T1")
                .Font.Bold = True
                .Font.Size = 14
                .Font.Name = "Times New Roman"
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous
            End With
        End With
    End If
    
    tasaInteresDecimal = CDbl(txtTasaInteres.Value) / 100
    totalPagar = CDbl(txtMontoPrestamo.Value) * (1 + tasaInteresDecimal)
    montoCuota = Round(totalPagar / CDbl(txtCantidadCuotas.Value), 0)
    
    With ws
        .Cells(ultimaFila, 1).Value = nombreCliente
        .Cells(ultimaFila, 2).Value = dni
        .Cells(ultimaFila, 3).Value = cmbTipoPrestamoGeneral.Value
        .Cells(ultimaFila, 4).Value = cmbTipoPrestamo.Value
        
        .Cells(ultimaFila, 5).Value = Round(CDbl(txtMontoPrestamo.Value), 0)
        .Cells(ultimaFila, 5).NumberFormat = """L ""#,##0"
        
        .Cells(ultimaFila, 6).Value = Round(CDbl(txtTasaInteres.Value), 0)
        
        .Cells(ultimaFila, 7).Value = Round(totalPagar, 0)
        .Cells(ultimaFila, 7).NumberFormat = """L ""#,##0"
        
        .Cells(ultimaFila, 8).Value = txtFechaInicio.Value
        .Cells(ultimaFila, 9).Value = txtDireccion.Value
        .Cells(ultimaFila, 10).Value = txtTelefono.Value
        
        .Cells(ultimaFila, 11).Value = Round(CDbl(txtCantidadCuotas.Value), 0)
        
        .Cells(ultimaFila, 12).Value = montoCuota
        .Cells(ultimaFila, 12).NumberFormat = """L ""#,##0"
        
        .Cells(ultimaFila, 13).Value = Round(totalPagar - CDbl(txtMontoPrestamo.Value), 0)
        .Cells(ultimaFila, 13).NumberFormat = """L ""#,##0"
        
        .Cells(ultimaFila, 14).Value = Round(totalPagar, 0)
        .Cells(ultimaFila, 14).NumberFormat = """L ""#,##0"
        
        .Cells(ultimaFila, 15).Value = Round(CDbl(txtCantidadCuotas.Value), 0)
        
        .Cells(ultimaFila, 16).Value = 0
        .Cells(ultimaFila, 16).NumberFormat = """L ""#,##0"
        
        .Cells(ultimaFila, 17).Value = 0
        .Cells(ultimaFila, 17).NumberFormat = """L ""#,##0"
        
        ' NUEVAS COLUMNAS
        .Cells(ultimaFila, 18).Value = 1 ' Ciclo inicial
        .Cells(ultimaFila, 19).Value = "" ' Fecha refinanciamiento
        .Cells(ultimaFila, 20).Value = "Activo"
        
        With .Range(.Cells(ultimaFila, 1), .Cells(ultimaFila, 20))
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
        End With
    End With
    
    On Error Resume Next
    filaExistente = Application.Match(nombreCliente, wsFechas.Columns(1), 0)
    On Error GoTo 0
    
    If Not IsError(filaExistente) Then
        MsgBox "El cliente ya tiene bloque en 'Fechas'.", vbInformation
        Unload Me
        Exit Sub
    End If
    
    With wsFechas
        bloqueInicio = .Cells(.Rows.Count, "A").End(xlUp).Row + 1
        
        .Cells(bloqueInicio, 1).Value = "Nombre del Cliente"
        
        colInicio = 2
        
        For j = 0 To 19
            .Cells(bloqueInicio, colInicio + j * 3).Value = "N.O"
            .Cells(bloqueInicio, colInicio + j * 3 + 1).Value = "Fecha"
            .Cells(bloqueInicio, colInicio + j * 3 + 2).Value = "Abono"
        Next j
        
        For i = 1 To 10
            .Cells(bloqueInicio + i, 1).Value = nombreCliente
        Next i
        
        For j = 0 To 19
            For i = 1 To 10
                .Cells(bloqueInicio + i, colInicio + j * 3).Value = j * 10 + i
            Next i
        Next j
        
        With .Range(.Cells(bloqueInicio, 1), .Cells(bloqueInicio + 10, colInicio + 60))
            .Font.Name = "Times New Roman"
            .Font.Size = 14
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
        End With
        
        .Cells(bloqueInicio + 1, 1).Font.Color = RGB(0, 0, 0)
        For i = 2 To 10
            .Cells(bloqueInicio + i, 1).Font.Color = RGB(255, 255, 255)
        Next i
    End With
    
    txtNombre.Value = ""
    txtDNI.Value = ""
    cmbTipoPrestamoGeneral.Value = ""
    cmbTipoPrestamo.Value = ""
    txtMontoPrestamo.Value = ""
    txtTasaInteres.Value = ""
    txtFechaInicio.Value = ""
    txtDireccion.Value = ""
    txtTelefono.Value = ""
    txtCantidadCuotas.Value = ""
    
    MsgBox "Préstamo registrado correctamente.", vbInformation
    Unload Me
End Sub
