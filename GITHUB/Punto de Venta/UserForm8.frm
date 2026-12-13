VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm8 
   Caption         =   " Consulta de Ventas por Período"
   ClientHeight    =   8370.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8370.001
   OleObjectBlob   =   "UserForm8.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm8"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM8 - CONSULTA DE VENTAS POR PERÍODO
' Controles: txtFechaA, txtFechaB, txtTotalVentas, txtVentasEfectivo,
'            txtVentasPOS, txtCapitalRecuperado, txtGananciaBruta,
'            btnCalcular, btnLimpiar, btnCerrar
'============================================================

Private Sub UserForm_Initialize()
    ' Por defecto: primer día del mes actual hasta hoy
    Me.txtFechaA.Value = Format(DateSerial(Year(Date), Month(Date), 1), "dd/mm/yyyy")
    Me.txtFechaB.Value = Format(Date, "dd/mm/yyyy")
    Call LimpiarResultados
    Me.txtFechaA.SetFocus
End Sub

'------------------------------------------------------------
' Botón Calcular
'------------------------------------------------------------
Private Sub btnCalcular_Click()
    Dim fechaDesde As Date
    Dim fechaHasta As Date
    Dim totalVentas As Double
    Dim ventasEfectivo As Double
    Dim VentasPOS As Double
    Dim capitalRecuperado As Double
    Dim gananciaBruta As Double
    
    '----- Validaciones -----
    If Trim(Me.txtFechaA.Value) = "" Then
        MsgBox "Debe ingresar la fecha inicial (Desde).", vbExclamation, "Validación"
        Me.txtFechaA.SetFocus
        Exit Sub
    End If
    
    If Trim(Me.txtFechaB.Value) = "" Then
        MsgBox "Debe ingresar la fecha final (Hasta).", vbExclamation, "Validación"
        Me.txtFechaB.SetFocus
        Exit Sub
    End If
    
    If Not IsDate(Me.txtFechaA.Value) Then
        MsgBox "La fecha inicial no es válida." & vbCrLf & "Use el formato dd/mm/aaaa", vbExclamation, "Fecha inválida"
        Me.txtFechaA.SetFocus
        Exit Sub
    End If
    
    If Not IsDate(Me.txtFechaB.Value) Then
        MsgBox "La fecha final no es válida." & vbCrLf & "Use el formato dd/mm/aaaa", vbExclamation, "Fecha inválida"
        Me.txtFechaB.SetFocus
        Exit Sub
    End If
    
    fechaDesde = CDate(Me.txtFechaA.Value)
    fechaHasta = CDate(Me.txtFechaB.Value)
    
    ' Validaciones de lógica de fechas
    If fechaDesde > Date Then
        MsgBox "La fecha inicial no puede ser posterior a hoy.", vbExclamation, "Validación"
        Me.txtFechaA.SetFocus
        Exit Sub
    End If
    
    If fechaHasta > Date Then
        MsgBox "La fecha final no puede ser posterior a hoy.", vbExclamation, "Validación"
        Me.txtFechaB.SetFocus
        Exit Sub
    End If
    
    If fechaHasta < fechaDesde Then
        MsgBox "La fecha final debe ser posterior o igual a la fecha inicial.", vbExclamation, "Validación"
        Me.txtFechaB.SetFocus
        Exit Sub
    End If
    
    '----- Calcular -----
    Call CalcularVentasPorPeriodo(fechaDesde, fechaHasta, totalVentas, ventasEfectivo, _
                                  VentasPOS, capitalRecuperado, gananciaBruta)
    
    ' Mostrar resultados
    Me.txtTotalVentas.Value = Format(totalVentas, "#,##0.00")
    Me.txtVentasEfectivo.Value = Format(ventasEfectivo, "#,##0.00")
    Me.txtVentasPOS.Value = Format(VentasPOS, "#,##0.00")
    Me.txtCapitalRecuperado.Value = Format(capitalRecuperado, "#,##0.00")
    Me.txtGananciaBruta.Value = Format(gananciaBruta, "#,##0.00")
    
    If totalVentas = 0 Then
        MsgBox "No se encontraron ventas en el período seleccionado." & vbCrLf & vbCrLf & _
               "Desde: " & Format(fechaDesde, "dd/mm/yyyy") & vbCrLf & _
               "Hasta: " & Format(fechaHasta, "dd/mm/yyyy"), vbInformation, "Sin resultados"
    End If
End Sub

'------------------------------------------------------------
' Botón Limpiar
'------------------------------------------------------------
Private Sub btnLimpiar_Click()
    Me.txtFechaA.Value = Format(DateSerial(Year(Date), Month(Date), 1), "dd/mm/yyyy")
    Me.txtFechaB.Value = Format(Date, "dd/mm/yyyy")
    Call LimpiarResultados
    Me.txtFechaA.SetFocus
End Sub

'------------------------------------------------------------
' Botón Cerrar
'------------------------------------------------------------
Private Sub btnCerrar_Click()
    Unload Me
End Sub

'------------------------------------------------------------
' Limpiar solo los resultados
'------------------------------------------------------------
Private Sub LimpiarResultados()
    Me.txtTotalVentas.Value = ""
    Me.txtVentasEfectivo.Value = ""
    Me.txtVentasPOS.Value = ""
    Me.txtCapitalRecuperado.Value = ""
    Me.txtGananciaBruta.Value = ""
End Sub

'------------------------------------------------------------
' Navegación con Enter
'------------------------------------------------------------
Private Sub txtFechaA_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Me.txtFechaB.SetFocus
    End If
End Sub

Private Sub txtFechaB_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Call btnCalcular_Click
    End If
End Sub

