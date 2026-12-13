VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm6 
   Caption         =   "CONSULTA DE CAJA"
   ClientHeight    =   8250.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12465
   OleObjectBlob   =   "UserForm6.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

'============================================================
' USERFORM6 - CONSULTA DE CAJA
'
' CONTROLES:
' txtFechaConsulta
' txtSaldoInicial
' txtVentasEfectivo
' txtEgresosEfectivo
' txtDepositos
' txtPagoPersonal
' txtCapital
' txtGanancia
' txtSaldoFinal
'
' BOTONES:
' btnConsultar
' btnCerrar
'
' FUENTES DE DATOS:
' Caja Diaria:
'   Datos de caja del día.
'
' Pagos Personal:
'   B = Fecha
'   G = Metodo_Pago
'   H = Importe
'
' Resumen Diario:
'   A = Fecha
'   O = Capital recuperado
'   P = Ganancia bruta
'
' SALDO FINAL:
' Saldo inicial + Ventas efectivo
' - Egresos - Depósitos - Pago personal
'
' Capital y ganancia son indicadores informativos.
'============================================================

Private Const SOLO_PAGOS_EN_EFECTIVO As Boolean = False

'============================================================
' INICIALIZACIÓN
'============================================================

Private Sub UserForm_Initialize()

    Me.txtFechaConsulta.Value = Format(Date, "dd/mm/yyyy")

    Call LimpiarResultados

    Me.txtFechaConsulta.SetFocus

End Sub

'============================================================
' BOTÓN CONSULTAR
'============================================================

Private Sub btnConsultar_Click()

    Dim fechaConsulta As Date
    Dim fila As Long

    Dim saldoInicial As Double
    Dim ventasEfectivo As Double
    Dim egresosEfectivo As Double
    Dim depositos As Double
    Dim pagoPersonal As Double

    Dim saldoFinal As Double

    Dim capital As Double
    Dim ganancia As Double

    '--------------------------------------------------------
    ' VALIDAR FECHA
    '--------------------------------------------------------

    If Trim(Me.txtFechaConsulta.Value) = "" Then

        MsgBox "Debe ingresar una fecha para consultar.", _
               vbExclamation, "Validación"

        Me.txtFechaConsulta.SetFocus
        Exit Sub

    End If

    If Not IntentarFechaDMY(Me.txtFechaConsulta.Value, fechaConsulta) Then

        MsgBox "La fecha ingresada no es válida." & vbCrLf & _
               "Use el formato dd/mm/aaaa.", _
               vbExclamation, "Fecha inválida"

        Me.txtFechaConsulta.SetFocus
        Exit Sub

    End If

    If fechaConsulta > Date Then

        MsgBox "No se puede consultar una fecha futura.", _
               vbExclamation, "Validación"

        Me.txtFechaConsulta.SetFocus
        Exit Sub

    End If

    '--------------------------------------------------------
    ' BUSCAR REGISTRO EN CAJA DIARIA
    '--------------------------------------------------------

    fila = BuscarRegistroCaja(fechaConsulta)

    If fila = 0 Then

        Call LimpiarResultados

        MsgBox "No se encontraron registros de caja para la fecha:" & _
               vbCrLf & vbCrLf & _
               Format(fechaConsulta, "dd/mm/yyyy"), _
               vbInformation, "Sin datos"

        Exit Sub

    End If

    '--------------------------------------------------------
    ' OBTENER DATOS DE CAJA DIARIA
    '--------------------------------------------------------

    Call ObtenerDatosCaja( _
        fila, _
        saldoInicial, _
        ventasEfectivo, _
        egresosEfectivo, _
        depositos, _
        saldoFinal)

    '--------------------------------------------------------
    ' OBTENER PAGO DE PERSONAL
    '--------------------------------------------------------

    pagoPersonal = ObtenerPagoPersonalDelDia(fechaConsulta)

    '--------------------------------------------------------
    ' OBTENER CAPITAL Y GANANCIA
    ' DESDE RESUMEN DIARIO
    '--------------------------------------------------------

    Call ObtenerCapitalGananciaDelDia( _
        fechaConsulta, _
        capital, _
        ganancia)

    '--------------------------------------------------------
    ' CALCULAR SALDO FINAL
    '--------------------------------------------------------

    saldoFinal = saldoInicial _
               + ventasEfectivo _
               - egresosEfectivo _
               - depositos _
               - pagoPersonal

    '--------------------------------------------------------
    ' MOSTRAR RESULTADOS
    '--------------------------------------------------------

    Me.txtSaldoInicial.Value = Format(saldoInicial, "#,##0.00")

    Me.txtVentasEfectivo.Value = Format(ventasEfectivo, "#,##0.00")

    Me.txtEgresosEfectivo.Value = Format(egresosEfectivo, "#,##0.00")

    Me.txtDepositos.Value = Format(depositos, "#,##0.00")

    Me.txtPagoPersonal.Value = Format(pagoPersonal, "#,##0.00")

    Me.txtCapital.Value = Format(capital, "#,##0.00")

    Me.txtGanancia.Value = Format(ganancia, "#,##0.00")

    Me.txtSaldoFinal.Value = Format(saldoFinal, "#,##0.00")

End Sub

'============================================================
' CAPITAL RECUPERADO Y GANANCIA BRUTA
'
' HOJA: Resumen Diario
'
' A = Fecha
' O = Capital recuperado
' P = Ganancia bruta
'
' Se acumulan todos los registros correspondientes
' a la fecha consultada.
'============================================================

Private Sub ObtenerCapitalGananciaDelDia( _
    ByVal fecha As Date, _
    ByRef capital As Double, _
    ByRef ganancia As Double)

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long

    Dim fechaFila As Date

    capital = 0
    ganancia = 0

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Resumen Diario")
    On Error GoTo 0

    If ws Is Nothing Then

        MsgBox "No se encontró la hoja Resumen Diario.", _
               vbExclamation, "Consulta de capital"

        Exit Sub

    End If

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If ultimaFila < 2 Then Exit Sub

    For i = 2 To ultimaFila

        If IntentarFechaDMY(ws.Cells(i, "A").Value, fechaFila) Then

            If CLng(fechaFila) = CLng(fecha) Then

                ' Capital recuperado: columna O

                If Not IsError(ws.Cells(i, "O").Value) Then

                    If IsNumeric(ws.Cells(i, "O").Value) Then

                        capital = capital + _
                                  CDbl(ws.Cells(i, "O").Value)

                    End If

                End If

                ' Ganancia bruta: columna P

                If Not IsError(ws.Cells(i, "P").Value) Then

                    If IsNumeric(ws.Cells(i, "P").Value) Then

                        ganancia = ganancia + _
                                   CDbl(ws.Cells(i, "P").Value)

                    End If

                End If

            End If

        End If

    Next i

End Sub

'============================================================
' SUMAR PAGO DE PERSONAL DEL DÍA
'
' HOJA: Pagos Personal
'
' B = Fecha
' G = Método de pago
' H = Importe
'============================================================

Private Function ObtenerPagoPersonalDelDia( _
    ByVal fecha As Date) As Double

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long

    Dim total As Double
    Dim fechaFila As Date

    total = 0

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Pagos Personal")
    On Error GoTo 0

    If ws Is Nothing Then Exit Function

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If ultimaFila < 2 Then Exit Function

    For i = 2 To ultimaFila

        If IntentarFechaDMY(ws.Cells(i, "B").Value, fechaFila) Then

            If CLng(fechaFila) = CLng(fecha) Then

                If PagoCuentaParaCaja(ws, i) Then

                    If Not IsError(ws.Cells(i, "H").Value) Then

                        If IsNumeric(ws.Cells(i, "H").Value) Then

                            total = total + _
                                    CDbl(ws.Cells(i, "H").Value)

                        End If

                    End If

                End If

            End If

        End If

    Next i

    ObtenerPagoPersonalDelDia = total

End Function

'============================================================
' DETERMINAR SI EL PAGO CUENTA PARA CAJA
'============================================================

Private Function PagoCuentaParaCaja( _
    ByVal ws As Worksheet, _
    ByVal fila As Long) As Boolean

    If SOLO_PAGOS_EN_EFECTIVO Then

        PagoCuentaParaCaja = _
            (StrComp( _
                Trim(CStr(ws.Cells(fila, "G").Value)), _
                "Efectivo", _
                vbTextCompare) = 0)

    Else

        PagoCuentaParaCaja = True

    End If

End Function

'============================================================
' INTERPRETAR FECHAS EN FORMATO DÍA/MES/AÑO
'
' Admite:
'   12/11/2026
'   12-11-2026
'   Fechas reales de Excel
'
' Evita depender de la configuración regional
' de Windows para las fechas escritas como texto.
'============================================================

Private Function IntentarFechaDMY( _
    ByVal valor As Variant, _
    ByRef fechaResultado As Date) As Boolean

    Dim texto As String
    Dim partes() As String

    Dim dia As Long
    Dim mes As Long
    Dim anio As Long

    Dim fechaTemporal As Date

    On Error GoTo FechaInvalida

    IntentarFechaDMY = False

    If IsError(valor) Or IsNull(valor) Or IsEmpty(valor) Then
        Exit Function
    End If

    ' Fecha almacenada como valor numérico de Excel

    If VarType(valor) <> vbString Then

        If IsNumeric(valor) Then

            If CDbl(valor) > 0 Then

                fechaResultado = DateValue(CDate(CDbl(valor)))

                IntentarFechaDMY = True

                Exit Function

            End If

        End If

    End If

    texto = Trim(CStr(valor))

    If texto = "" Then Exit Function

    texto = Replace(texto, "-", "/")
    texto = Replace(texto, ".", "/")

    partes = Split(texto, "/")

    If UBound(partes) <> 2 Then Exit Function

    If Not IsNumeric(partes(0)) Then Exit Function
    If Not IsNumeric(partes(1)) Then Exit Function
    If Not IsNumeric(partes(2)) Then Exit Function

    dia = CLng(partes(0))
    mes = CLng(partes(1))
    anio = CLng(partes(2))

    If anio < 1000 Or anio > 9999 Then Exit Function

    If mes < 1 Or mes > 12 Then Exit Function

    If dia < 1 Or dia > 31 Then Exit Function

    fechaTemporal = DateSerial(anio, mes, dia)

    ' Evitar que DateSerial normalice fechas inexistentes.

    If Day(fechaTemporal) <> dia Then Exit Function
    If Month(fechaTemporal) <> mes Then Exit Function
    If Year(fechaTemporal) <> anio Then Exit Function

    fechaResultado = fechaTemporal

    IntentarFechaDMY = True

    Exit Function

FechaInvalida:

    IntentarFechaDMY = False

End Function

'============================================================
' BOTÓN CERRAR
'============================================================

Private Sub btnCerrar_Click()

    Unload Me

End Sub

'============================================================
' LIMPIAR CAMPOS
'============================================================

Private Sub LimpiarResultados()

    Me.txtSaldoInicial.Value = ""

    Me.txtVentasEfectivo.Value = ""

    Me.txtEgresosEfectivo.Value = ""

    Me.txtDepositos.Value = ""

    Me.txtPagoPersonal.Value = ""

    Me.txtCapital.Value = ""

    Me.txtGanancia.Value = ""

    Me.txtSaldoFinal.Value = ""

End Sub

'============================================================
' NAVEGACIÓN CON ENTER
'============================================================

Private Sub txtFechaConsulta_KeyDown( _
    ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)

    If KeyCode = vbKeyReturn Then

        KeyCode = 0

        Call btnConsultar_Click

    End If

End Sub


