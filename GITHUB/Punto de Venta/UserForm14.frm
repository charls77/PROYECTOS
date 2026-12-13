VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm14 
   Caption         =   "PAGO DE PERSONAL"
   ClientHeight    =   8115
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10545
   OleObjectBlob   =   "UserForm14.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm14"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM14 - PAGO DE PERSONAL
' No es egreso operativo: se guarda en hoja "Pagos Personal"
' Si es Efectivo, sí baja el efectivo de Caja Diaria
'
' El empleado se elige en cmbEmpleado (hoja "Empleados"):
'   B Nombre_Completo -> lo que se ve y se guarda en Pagos Personal
'   E Periodicidad_Pago -> se coloca en txtPeriodo al seleccionar
'   G Estado -> los INACTIVO no aparecen en la lista
'
' Requiere: modEmpleados, modPagosPersonal
'============================================================

Private Sub UserForm_Initialize()
    Call ConfigurarComboEmpleado
    Call CargarEmpleados
    Call CargarConceptos
    Call CargarMetodosPago
    Call MostrarFechaHora
    Call LimpiarCampos
    Me.cmbEmpleado.SetFocus
End Sub

'------------------------------------------------------------
' EMPLEADOS (desde la hoja Empleados)
'------------------------------------------------------------
Private Sub ConfigurarComboEmpleado()
    With Me.cmbEmpleado
        .Style = fmStyleDropDownList          ' solo empleados existentes
        .ColumnCount = 3                      ' 0 Nombre | 1 Numero | 2 Periodicidad
        .ColumnWidths = "200 pt;0 pt;0 pt"    ' solo se ve el nombre
        .TextColumn = 1
    End With
End Sub

Private Sub CargarEmpleados()
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim nombre As String
    Dim estado As String
    Dim n As Long
    
    Me.cmbEmpleado.Clear
    
    If Not ExisteHojaEmpleados() Then
        MsgBox "No existe la hoja «Empleados»." & vbCrLf & _
               "Registre primero a los empleados desde el formulario de Registro de Empleados.", _
               vbExclamation, "Pago de personal"
        Exit Sub
    End If
    
    Set ws = ThisWorkbook.Worksheets(HOJA_EMPLEADOS)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To ultimaFila
        nombre = Trim(CStr(ws.Cells(i, "B").Value))
        estado = UCase(Trim(CStr(ws.Cells(i, "G").Value)))
        
        If nombre <> "" And estado <> "INACTIVO" Then
            Me.cmbEmpleado.AddItem nombre
            n = Me.cmbEmpleado.ListCount - 1
            Me.cmbEmpleado.List(n, 1) = Trim(CStr(ws.Cells(i, "A").Value))   ' Numero_Empleado
            Me.cmbEmpleado.List(n, 2) = Trim(CStr(ws.Cells(i, "E").Value))   ' Periodicidad_Pago
        End If
    Next i
    
    If Me.cmbEmpleado.ListCount = 0 Then
        MsgBox "No hay empleados activos registrados en la hoja «Empleados».", _
               vbExclamation, "Pago de personal"
    End If
End Sub

' Al elegir un empleado: coloca su periodicidad de pago en txtPeriodo
Private Sub cmbEmpleado_Change()
    If Me.cmbEmpleado.ListIndex = -1 Then
        Me.txtPeriodo.Value = ""
        Exit Sub
    End If
    
    Me.txtPeriodo.Value = CStr(Me.cmbEmpleado.List(Me.cmbEmpleado.ListIndex, 2))
End Sub

Private Sub CargarConceptos()
    With Me.cmbConcepto
        .Clear
        .AddItem "Salario"
        .AddItem "Quincena"
        .AddItem "Bono"
        .AddItem "Comisión"
        .AddItem "Adelanto"
        .AddItem "Vale"
        .AddItem "Horas extra"
        .AddItem "Liquidación"
        .AddItem "Otro"
    End With
End Sub

Private Sub CargarMetodosPago()
    With Me.cmbMetodoPago
        .Clear
        .AddItem "Efectivo"
        .AddItem "Transferencia"
        .AddItem "Cheque"
        .AddItem "Depósito bancario"
    End With
End Sub

Private Sub MostrarFechaHora()
    MostrarFechaEnEtiqueta Me.lblFechaValor

    Me.lblHoraValor.Caption = Format(Time, "hh:mm:ss")
End Sub

'------------------------------------------------------------
' Registrar pago
'------------------------------------------------------------
Private Sub btnRegistrarPago_Click()
    Dim numeroPago As String
    Dim empleado As String
    Dim concepto As String
    Dim periodo As String
    Dim metodoPago As String
    Dim importe As Double
    Dim observaciones As String
    Dim fechaPago As Date
    Dim horaPago As Date
    Dim ws As Worksheet
    Dim fila As Long
    Dim esEfectivo As Boolean
    Dim mensaje As String
    
    '----- Validaciones -----
    If Me.cmbEmpleado.ListIndex = -1 Then
        MsgBox "Debe seleccionar al empleado.", vbExclamation, "Validación"
        Me.cmbEmpleado.SetFocus
        Exit Sub
    End If
    
    If Me.cmbConcepto.ListIndex = -1 Then
        MsgBox "Debe seleccionar el concepto del pago.", vbExclamation, "Validación"
        Me.cmbConcepto.SetFocus
        Exit Sub
    End If
    
    If Trim(Me.txtPeriodo.Value) = "" Then
        MsgBox "Debe indicar el período que cubre el pago" & vbCrLf & _
               "(ej. Quincenal, o Quincena 1-15 noviembre).", vbExclamation, "Validación"
        Me.txtPeriodo.SetFocus
        Exit Sub
    End If
    
    If Trim(Me.txtImporte.Value) = "" Then
        MsgBox "Debe ingresar el importe.", vbExclamation, "Validación"
        Me.txtImporte.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(Me.txtImporte.Value) Then
        MsgBox "El importe debe ser un valor numérico.", vbExclamation, "Validación"
        Me.txtImporte.SetFocus
        Exit Sub
    End If
    
    importe = CDbl(Me.txtImporte.Value)
    
    If importe <= 0 Then
        MsgBox "El importe debe ser mayor que cero.", vbExclamation, "Validación"
        Me.txtImporte.SetFocus
        Exit Sub
    End If
    
    If Me.cmbMetodoPago.ListIndex = -1 Then
        MsgBox "Debe seleccionar el método de pago.", vbExclamation, "Validación"
        Me.cmbMetodoPago.SetFocus
        Exit Sub
    End If
    
    empleado = Trim(CStr(Me.cmbEmpleado.List(Me.cmbEmpleado.ListIndex, 0)))
    concepto = Me.cmbConcepto.Value
    periodo = Trim(Me.txtPeriodo.Value)
    metodoPago = Me.cmbMetodoPago.Value
    observaciones = Trim(Me.txtObservaciones.Value)
    esEfectivo = (StrComp(metodoPago, "Efectivo", vbTextCompare) = 0)
    
    mensaje = "¿Confirma el registro del pago de personal?" & vbCrLf & vbCrLf & _
              "Empleado: " & empleado & vbCrLf & _
              "Concepto: " & concepto & vbCrLf & _
              "Período: " & periodo & vbCrLf & _
              "Método: " & metodoPago & vbCrLf & _
              "Importe: L " & Format(importe, "#,##0.00") & vbCrLf & vbCrLf & _
              "(Este pago NO se registra como egreso operativo.)"
    
    If MsgBox(mensaje, vbYesNo + vbQuestion, "Confirmar pago de personal") = vbNo Then Exit Sub
    
    On Error GoTo ManejarError
    Application.ScreenUpdating = False
    
    numeroPago = GenerarNumeroPagoPersonal()
    fechaPago = FechaOperativa()
    horaPago = Time
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Pagos Personal")
    On Error GoTo ManejarError
    
    If ws Is Nothing Then
        MsgBox "No existe la hoja «Pagos Personal»." & vbCrLf & _
               "Créela con encabezados:" & vbCrLf & _
               "Numero_Pago | Fecha | Hora | Empleado | Concepto |" & vbCrLf & _
               "Periodo | Metodo_Pago | Importe | Observaciones", vbCritical, "Error"
        GoTo Salir
    End If
    
    ' Encabezados si faltan
    If Trim(CStr(ws.Cells(1, 1).Value)) = "" Then
        ws.Cells(1, 1).Value = "Numero_Pago"
        ws.Cells(1, 2).Value = "Fecha"
        ws.Cells(1, 3).Value = "Hora"
        ws.Cells(1, 4).Value = "Empleado"
        ws.Cells(1, 5).Value = "Concepto"
        ws.Cells(1, 6).Value = "Periodo"
        ws.Cells(1, 7).Value = "Metodo_Pago"
        ws.Cells(1, 8).Value = "Importe"
        ws.Cells(1, 9).Value = "Observaciones"
    End If
    
    fila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    If fila < 2 Then fila = 2
    
    With ws
        .Cells(fila, "A").Value = numeroPago
        .Cells(fila, "B").Value = fechaPago
        .Cells(fila, "C").Value = horaPago
        .Cells(fila, "D").Value = empleado
        .Cells(fila, "E").Value = concepto
        .Cells(fila, "F").Value = periodo
        .Cells(fila, "G").Value = metodoPago
        .Cells(fila, "H").Value = importe
        .Cells(fila, "I").Value = observaciones
    End With
    
    ' Solo si es efectivo: sale dinero de caja
    Call ActualizarCajaPorPagoPersonal(fechaPago, importe, esEfectivo)
    
    ' Resumen Diario (columna N = Total_Pagos_Personal)
    Call ActualizarResumenDiarioPagoPersonal(fechaPago, importe)
    
    Application.ScreenUpdating = True
    
    MsgBox "Pago de personal registrado correctamente." & vbCrLf & vbCrLf & _
           "Número: " & numeroPago & vbCrLf & _
           "Empleado: " & empleado & vbCrLf & _
           "Importe: L " & Format(importe, "#,##0.00") & vbCrLf & _
           "Método: " & metodoPago, _
           vbInformation, "Registro exitoso"
    
    Call LimpiarCampos
    Me.cmbEmpleado.SetFocus
    Exit Sub
    
ManejarError:
    Application.ScreenUpdating = True
    MsgBox "Error al registrar el pago:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "Error"
    
Salir:
    Application.ScreenUpdating = True
End Sub

'------------------------------------------------------------
' Limpiar / Cerrar
'------------------------------------------------------------
Private Sub btnLimpiar_Click()
    Call LimpiarCampos
    Me.cmbEmpleado.SetFocus
End Sub

Private Sub btnCerrar_Click()
    Unload Me
End Sub

Private Sub LimpiarCampos()
    Me.cmbEmpleado.ListIndex = -1
    Me.cmbConcepto.ListIndex = -1
    Me.txtPeriodo.Value = ""
    Me.txtImporte.Value = ""
    Me.cmbMetodoPago.ListIndex = -1
    Me.txtObservaciones.Value = ""
    Call MostrarFechaHora
End Sub

'------------------------------------------------------------
' Navegación con Enter
'------------------------------------------------------------
Private Sub cmbEmpleado_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.cmbConcepto.SetFocus
    End If
End Sub

Private Sub txtPeriodo_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtImporte.SetFocus
    End If
End Sub

Private Sub txtImporte_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.cmbMetodoPago.SetFocus
    End If
End Sub

