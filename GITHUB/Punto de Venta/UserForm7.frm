VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm7 
   Caption         =   "INFORME"
   ClientHeight    =   7035
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11730
   OleObjectBlob   =   "UserForm7.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM7 - INFORMES POR PERIODICIDAD
' txtFechaInforme = fecha inicio (dd/mm/yyyy)
' lblFechaFinal   = fecha fin calculada según cmbPerioricidad
'
' Requiere en modInformes la función pública:
' IntentarConvertirFechaDMY(valor, fechaResultado)
'============================================================

Private Sub UserForm_Initialize()
    Me.txtFechaInforme.Value = Format$(Date, "dd/mm/yyyy")

    With Me.cmbPerioricidad
        .Clear
        .AddItem "Informe Diario"
        .AddItem "Informe Semanal"
        .AddItem "Informe Quincenal"
        .AddItem "Informe Mensual"
        .AddItem "Informe Anual"
        .ListIndex = 0
    End With

    ActualizarFechaFinal
    LimpiarIndicadores
    Me.txtFechaInforme.SetFocus
End Sub

Private Sub cmbPerioricidad_Change()
    ActualizarFechaFinal
    MostrarTotalesResumen
End Sub

Private Sub txtFechaInforme_Change()
    ActualizarFechaFinal
End Sub

Private Sub txtFechaInforme_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ActualizarFechaFinal
    MostrarTotalesResumen
End Sub

Private Sub txtFechaInforme_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        ActualizarFechaFinal
        MostrarTotalesResumen
        btnGenerarInforme_Click
    End If
End Sub

'------------------------------------------------------------
' Calcula y muestra lblFechaFinal según inicio + periodicidad
'------------------------------------------------------------
Private Sub ActualizarFechaFinal()
    Dim fIni As Date, fFin As Date
    Dim tipo As String

    Me.lblFechaFinal.Caption = "—"
    If Trim$(Me.txtFechaInforme.Value) = "" Then Exit Sub
    If Me.cmbPerioricidad.ListIndex < 0 Then Exit Sub
    If Not IntentarConvertirFechaDMY(Me.txtFechaInforme.Value, fIni) Then Exit Sub

    tipo = Trim$(Me.cmbPerioricidad.Value)
    ObtenerRangoPeriodo fIni, tipo, fIni, fFin
    Me.lblFechaFinal.Caption = Format$(fFin, "dd/mm/yyyy")
End Sub

Private Sub btnGenerarInforme_Click()
    Dim fechaIni As Date
    Dim tipo As String
    Dim fIni As Date, fFin As Date

    If Trim$(Me.txtFechaInforme.Value) = "" Then
        MsgBox "Debe ingresar la fecha de inicio del informe.", vbExclamation, "Validación"
        Me.txtFechaInforme.SetFocus
        Exit Sub
    End If

    If Not IntentarConvertirFechaDMY(Me.txtFechaInforme.Value, fechaIni) Then
        MsgBox "La fecha no es válida. Use dd/mm/aaaa.", vbExclamation, "Fecha inválida"
        Me.txtFechaInforme.SetFocus
        Exit Sub
    End If

    If Me.cmbPerioricidad.ListIndex < 0 Then
        MsgBox "Seleccione el tipo de informe (periodicidad).", vbExclamation, "Validación"
        Me.cmbPerioricidad.SetFocus
        Exit Sub
    End If

    tipo = Trim$(Me.cmbPerioricidad.Value)
    ObtenerRangoPeriodo fechaIni, tipo, fIni, fFin

    If fIni > Date Then
        MsgBox "La fecha de inicio no puede ser futura.", vbExclamation, "Validación"
        Exit Sub
    End If

    If Not ExisteResumenEnRango(fIni, fFin) Then
        MsgBox "No hay datos en Resumen Diario para el periodo:" & vbCrLf & vbCrLf & _
               Format$(fIni, "dd/mm/yyyy") & " — " & Format$(fFin, "dd/mm/yyyy"), _
               vbInformation, "Sin datos"
        LimpiarIndicadores
        Exit Sub
    End If

    On Error GoTo ManejarError
    Application.ScreenUpdating = False

    GenerarHojaInforme fechaIni, tipo
    MostrarTotalesResumen

    Application.ScreenUpdating = True
    MsgBox "Informe generado (" & tipo & ")" & vbCrLf & vbCrLf & _
           "Desde: " & Format$(fIni, "dd/mm/yyyy") & vbCrLf & _
           "Hasta: " & Format$(fFin, "dd/mm/yyyy") & vbCrLf & vbCrLf & _
           "Ya puede exportarlo a PDF.", vbInformation, "Informe listo"
    Exit Sub

ManejarError:
    Application.ScreenUpdating = True
    MsgBox "Error al generar el informe:" & vbCrLf & vbCrLf & Err.Description, vbCritical, "Error"
End Sub

Private Sub btnExportarPDF_Click()
    Dim fechaIni As Date
    Dim tipo As String
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Informe")
    On Error GoTo 0

    If ws Is Nothing Then
        MsgBox "Primero debe generar el informe.", vbExclamation, "Sin informe"
        Exit Sub
    End If

    If Not IntentarConvertirFechaDMY(Me.txtFechaInforme.Value, fechaIni) Then
        MsgBox "La fecha del informe no es válida. Use dd/mm/aaaa.", vbExclamation, "Validación"
        Exit Sub
    End If

    tipo = Trim$(Me.cmbPerioricidad.Value)
    If tipo = "" Then tipo = "Informe Diario"

    ExportarInformePDF fechaIni, tipo

    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets("Informe").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
End Sub

Private Sub btnCerrar_Click()
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets("Informe").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Unload Me
End Sub

Private Sub MostrarTotalesResumen()
    Dim fechaIni As Date
    Dim tipo As String
    Dim fIni As Date, fFin As Date
    Dim capital As Double, ganancia As Double, sinCosto As Double
    Dim totalVentas As Double, margen As Double
    Dim t As TipoTotalesPeriodo

    LimpiarIndicadores
    If Not IntentarConvertirFechaDMY(Me.txtFechaInforme.Value, fechaIni) Then Exit Sub
    If Me.cmbPerioricidad.ListIndex < 0 Then Exit Sub

    tipo = Trim$(Me.cmbPerioricidad.Value)
    ObtenerRangoPeriodo fechaIni, tipo, fIni, fFin

    t = AcumularResumenRango(fIni, fFin)
    t.TotalEgresos = SumarEgresosRango(fIni, fFin)
    t.TotalDepositos = SumarDepositosRango(fIni, fFin)

    totalVentas = t.totalVentas
    capital = t.capital
    ganancia = t.ganancia
    sinCosto = t.VentasSinCosto

    Me.lblCapitalRecuperado.Caption = "Capital recuperado: L " & Format$(capital, "#,##0")
    Me.lblGananciaBruta.Caption = "Ganancia bruta: L " & Format$(ganancia, "#,##0")
    Me.lblVentasSinCosto.Caption = "Ventas sin costo: L " & Format$(sinCosto, "#,##0")

    If totalVentas > 0 Then
        margen = (ganancia / totalVentas) * 100
        Me.lblMargen.Caption = "Margen: " & Format$(margen, "0.0") & "%"
    Else
        Me.lblMargen.Caption = "Margen: —"
    End If
End Sub

Private Sub LimpiarIndicadores()
    Me.lblCapitalRecuperado.Caption = "Capital recuperado: —"
    Me.lblGananciaBruta.Caption = "Ganancia bruta: —"
    Me.lblVentasSinCosto.Caption = "Ventas sin costo: —"
    Me.lblMargen.Caption = "Margen: —"
End Sub

