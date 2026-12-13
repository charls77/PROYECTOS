Attribute VB_Name = "modDashboard"
Option Explicit

'============================================================
' MODULO: modDashboard
' Dashboard dinamico (hoja "Dashboard") sin UserForm.
'
' ACTUALIZACION:
'   - La tabla principal contiene un registro por cada dia del rango.
'   - Incluye todos los indicadores diarios de Resumen Diario.
'   - Incluye saldo inicial y saldo final de Caja Diaria.
'   - Incluye inversion diaria y capital pendiente acumulado por producto.
'   - El capital pendiente se calcula por producto:
'       inversion de lotes - capital recuperado en Detalle Ventas.
'   - Encabezados con autofiltro y filas 1:8 inmovilizadas.
'   - Cuerpo de tablas: Calibri 14. Titulos: 16 negrita.
'
' ESTRUCTURA UTILIZADA:
'   Resumen Diario: A fecha, B ventas, C efectivo, D POS, E rebajas,
'       F unidades, G producto top, H cantidad top, M facturas,
'       O capital recuperado, P ganancia, Q ventas sin costo.
'   Caja Diaria: fecha en A; saldo inicial/final por encabezado.
'       Si no encuentra los encabezados, utiliza E y F respectivamente.
'   HOJA_LOTES: fecha C, cantidad D, costo unitario F, costo total G.
'       La columna del producto se busca por encabezado; si no se encuentra,
'       se utiliza B.
'   Detalle Ventas: fecha B, producto C, capital recuperado L.
'
' Requiere modInformes:
'   IntentarConvertirFechaDMY, ObtenerRangoPeriodo,
'   ExisteResumenEnRango, AcumularResumenRango, TipoTotalesPeriodo.
'
' Requiere modLotes:
'   HOJA_LOTES
'============================================================

Private Const HOJA_DASH As String = "Dashboard"
Private Const COL_DATOS As Long = 18          ' R
Private Const FILA_TABLA As Long = 8
Private Const FMT_MONEDA As String = """L ""#,##0.00"

Private mN As Long
Private mModo As Long

Private mEtiq() As String
Private mVen() As Double
Private mEfe() As Double
Private mPOS() As Double
Private mReb() As Double
Private mUnid() As Double
Private mProdTop() As String
Private mCantTop() As Long
Private mFacturas() As Double
Private mCap() As Double
Private mGan() As Double
Private mSinCosto() As Double
Private mEgr() As Double
Private mDep() As Double
Private mPer() As Double
Private mInv() As Double
Private mPend() As Double
Private mSaldoIni() As Double
Private mSaldoFin() As Double

'------------------------------------------------------------
' COLORES DE LAS TABLAS
'------------------------------------------------------------

Private Const COLOR_ENCABEZADO As Long = 8547884
Private Const COLOR_FILA_CLARA As Long = 16514043
Private Const COLOR_FILA_OSCURA As Long = 15987699
Private Const COLOR_BORDE As Long = 12632256
Private Const COLOR_TEXTO As Long = 4210752

'------------------------------------------------------------
' PUNTO DE ENTRADA
'------------------------------------------------------------

Public Sub AbrirDashboard()

    Dim ws As Worksheet
    Dim nueva As Boolean
    Dim tipo As String
    Dim fIni As Date, fFin As Date

    On Error GoTo ManejarError
    Application.ScreenUpdating = False

    Set ws = ObtenerHojaDash()

    If ws Is Nothing Then
        Set ws = CrearHojaDash()
        nueva = True
    End If

    ws.Activate

    If nueva Or Not LeerParametros(ws, tipo, fIni, fFin) Then
        tipo = "Informe Diario"
        fIni = Date
        fFin = Date
    End If

    ws.Range("D7").Value = fIni
    ws.Range("H7").Value = fFin

    Call GenerarDashboard(ws, tipo, fIni, fFin)

    Application.ScreenUpdating = True
    ws.Range("D7").Select
    Exit Sub

ManejarError:
    Application.ScreenUpdating = True
    MsgBox "No se pudo abrir el dashboard:" & vbCrLf & vbCrLf & _
           Err.Description, vbCritical, "Dashboard"

End Sub

'------------------------------------------------------------
' MACROS DE LOS BOTONES
'------------------------------------------------------------

Public Sub DashDiario()
    Call GenerarPorTipo("Informe Diario")
End Sub

Public Sub DashSemanal()
    Call GenerarPorTipo("Informe Semanal")
End Sub

Public Sub DashQuincenal()
    Call GenerarPorTipo("Informe Quincenal")
End Sub

Public Sub DashMensual()
    Call GenerarPorTipo("Informe Mensual")
End Sub

Public Sub DashAnual()
    Call GenerarPorTipo("Informe Anual")
End Sub

Public Sub DashActualizar()

    Dim ws As Worksheet
    Dim tipo As String
    Dim fIni As Date, fFin As Date

    Set ws = ObtenerHojaDash()
    If ws Is Nothing Then Exit Sub

    If Not LeerParametros(ws, tipo, fIni, fFin) Then
        tipo = "Informe Diario"
        fIni = Date
        fFin = Date
    End If

    Call EjecutarGeneracion(ws, tipo, fIni, fFin)

End Sub

Public Sub DashGenerarRango()

    Dim ws As Worksheet
    Dim fA As Date, fB As Date
    Dim eA As Long, eB As Long

    Set ws = ObtenerHojaDash()
    If ws Is Nothing Then Exit Sub

    eA = EstadoFecha(ws.Range("D7"), fA)
    eB = EstadoFecha(ws.Range("H7"), fB)

    If eA <> 1 Then
        MsgBox "Ingrese una Fecha A v" & ChrW(225) & "lida (dd/mm/aaaa).", _
               vbExclamation, "Dashboard"
        ws.Range("D7").Select
        Exit Sub
    End If

    If eB <> 1 Then
        MsgBox "Ingrese una Fecha B v" & ChrW(225) & "lida (dd/mm/aaaa).", _
               vbExclamation, "Dashboard"
        ws.Range("H7").Select
        Exit Sub
    End If

    If fA > fB Then
        MsgBox "La Fecha A no puede ser posterior a la Fecha B.", _
               vbExclamation, "Dashboard"
        ws.Range("D7").Select
        Exit Sub
    End If

    Call EjecutarGeneracion(ws, "Rango personalizado", fA, fB)

End Sub

Private Sub GenerarPorTipo(ByVal tipo As String)

    Dim ws As Worksheet
    Dim fA As Date
    Dim fIni As Date, fFin As Date
    Dim eA As Long

    Set ws = ObtenerHojaDash()
    If ws Is Nothing Then Exit Sub

    eA = EstadoFecha(ws.Range("D7"), fA)

    Select Case eA
        Case 0
            Call RangoTerminaHoy(tipo, fIni, fFin)
        Case 1
            Call ObtenerRangoPeriodo(fA, tipo, fIni, fFin)
        Case Else
            MsgBox "La Fecha A no es v" & ChrW(225) & "lida. Use dd/mm/aaaa.", _
                   vbExclamation, "Dashboard"
            ws.Range("D7").Select
            Exit Sub
    End Select

    ws.Range("D7").Value = fIni
    ws.Range("H7").Value = fFin

    Call EjecutarGeneracion(ws, tipo, fIni, fFin)

End Sub

Private Sub EjecutarGeneracion(ByVal ws As Worksheet, _
                               ByVal tipo As String, _
                               ByVal fIni As Date, _
                               ByVal fFin As Date)

    On Error GoTo ManejarError
    Application.ScreenUpdating = False

    Call GenerarDashboard(ws, tipo, fIni, fFin)

    Application.ScreenUpdating = True
    Exit Sub

ManejarError:
    Application.ScreenUpdating = True
    MsgBox "No se pudo generar el dashboard:" & vbCrLf & vbCrLf & _
           Err.Description, vbCritical, "Dashboard"

End Sub

Private Sub RangoTerminaHoy(ByVal tipo As String, _
                            ByRef fIni As Date, _
                            ByRef fFin As Date)

    fFin = Date

    Select Case tipo
        Case "Informe Semanal"
            fIni = fFin - 6
        Case "Informe Quincenal"
            fIni = fFin - 13
        Case "Informe Mensual"
            fIni = DateAdd("m", -1, fFin) + 1
        Case "Informe Anual"
            fIni = DateAdd("yyyy", -1, fFin) + 1
        Case Else
            fIni = fFin
    End Select

End Sub

' 0 = vacia, 1 = valida, 2 = invalida
Private Function EstadoFecha(ByVal rng As Range, _
                             ByRef f As Date) As Long

    Dim v As Variant
    v = rng.Value

    If IsError(v) Then
        EstadoFecha = 2
        Exit Function
    End If

    If IsEmpty(v) Then
        EstadoFecha = 0
        Exit Function
    End If

    If VarType(v) = vbString Then
        If Trim$(CStr(v)) = "" Then
            EstadoFecha = 0
            Exit Function
        End If
    End If

    If IntentarConvertirFechaDMY(v, f) Then
        EstadoFecha = 1
    Else
        EstadoFecha = 2
    End If

End Function

'------------------------------------------------------------
' GENERACION DEL DASHBOARD
'------------------------------------------------------------

Private Sub GenerarDashboard(ByVal ws As Worksheet, _
                             ByVal tipo As String, _
                             ByVal fIni As Date, _
                             ByVal fFin As Date)

    Dim t As TipoTotalesPeriodo
    Dim invertido As Double
    Dim i As Long
    Dim hayDatos As Boolean
    Dim margen As Double
    Dim texto As String

    If fIni > fFin Then
        MsgBox "El rango de fechas no es v" & ChrW(225) & "lido.", _
               vbExclamation, "Dashboard"
        Exit Sub
    End If

    If fFin - fIni > 3660 Then
        MsgBox "El rango m" & ChrW(225) & "ximo permitido es de 10 a" & ChrW(241) & "os.", _
               vbExclamation, "Dashboard"
        Exit Sub
    End If

    hayDatos = ExisteResumenEnRango(fIni, fFin)
    t = AcumularResumenRango(fIni, fFin)

    Call PrepararSeries(fIni, fFin)
    Call CargarSeries(fIni, fFin)

    For i = 1 To mN
        invertido = invertido + mInv(i)
    Next i

    If t.totalVentas > 0 Then margen = t.ganancia / t.totalVentas

    ws.Cells(3, COL_DATOS + 1).Value = tipo
    ws.Cells(4, COL_DATOS + 1).Value = CDbl(fIni)
    ws.Cells(5, COL_DATOS + 1).Value = CDbl(fFin)
    ws.Cells(4, COL_DATOS + 1).NumberFormat = "dd/mm/yyyy"
    ws.Cells(5, COL_DATOS + 1).NumberFormat = "dd/mm/yyyy"

    texto = UCase$(Left$(tipo, 1)) & Mid$(tipo, 2) & ":  " & _
            Format(fIni, "dd/mm/yyyy") & "  al  " & _
            Format(fFin, "dd/mm/yyyy") & _
            "     |     Actualizado: " & _
            Format(Now, "dd/mm/yyyy hh:nn")

    If Not hayDatos Then
        texto = texto & "     |     Sin ventas registradas en este per" & ChrW(237) & "odo"
    End If

    ws.Range("B3").Value = texto

    ' TARJETAS KPI
    ws.Range("B11").Value = t.totalVentas
    ws.Range("D11").Value = t.capital
    ws.Range("F11").Value = invertido
    ws.Range("H11").Value = t.ganancia
    ws.Range("J11").Value = t.TotalDepositos
    ws.Range("L11").Value = t.TotalEgresos
    ws.Range("N11").Value = t.TotalPersonal

    ws.Range("B13").Value = _
        "Margen de ganancia: " & Format(margen, "0.0%") & _
        "     |     Ventas en efectivo: L " & _
        Format(t.ventasEfectivo, "#,##0.00") & _
        "     |     Ventas por Terminal POS: L " & _
        Format(t.VentasPOS, "#,##0.00") & _
        "     |     Facturas: " & t.CantVentas

    Call EscribirTablas(ws, t, invertido)
    Call CrearGraficos(ws)
    Call ConfigurarVistaTablaDiaria(ws)
    Call ResaltarBotones(ws, tipo)

End Sub

'------------------------------------------------------------
' PREPARACION DE SERIES: SIEMPRE UNA FILA POR DIA
'------------------------------------------------------------

Private Sub PrepararSeries(ByVal fIni As Date, _
                           ByVal fFin As Date)

    Dim i As Long
    Dim dias As Long

    dias = DateDiff("d", fIni, fFin) + 1
    If dias < 1 Then dias = 1

    mModo = 1
    mN = dias

    ReDim mEtiq(1 To mN)
    ReDim mVen(1 To mN)
    ReDim mEfe(1 To mN)
    ReDim mPOS(1 To mN)
    ReDim mReb(1 To mN)
    ReDim mUnid(1 To mN)
    ReDim mProdTop(1 To mN)
    ReDim mCantTop(1 To mN)
    ReDim mFacturas(1 To mN)
    ReDim mCap(1 To mN)
    ReDim mGan(1 To mN)
    ReDim mSinCosto(1 To mN)
    ReDim mEgr(1 To mN)
    ReDim mDep(1 To mN)
    ReDim mPer(1 To mN)
    ReDim mInv(1 To mN)
    ReDim mPend(1 To mN)
    ReDim mSaldoIni(1 To mN)
    ReDim mSaldoFin(1 To mN)

    For i = 1 To mN
        mEtiq(i) = Format$(DateAdd("d", i - 1, fIni), "dd/mm/yyyy")
    Next i

End Sub

Private Function IndiceBucket(ByVal f As Date, _
                              ByVal fIni As Date) As Long

    IndiceBucket = DateDiff("d", fIni, f) + 1

End Function

'------------------------------------------------------------
' CARGA DE SERIES DIARIAS
'------------------------------------------------------------

Private Sub CargarSeries(ByVal fIni As Date, _
                         ByVal fFin As Date)

    Call CargarResumenDiario(fIni, fFin)

    Call SumarSerie(HojaPorNombre("Egresos"), 2, 7, _
                    mEgr, fIni, fFin)

    Call SumarSerie(HojaPorNombre("Depositos"), 2, 6, _
                    mDep, fIni, fFin)

    Call SumarSerie(HojaPagos(), 2, 8, _
                    mPer, fIni, fFin)

    Call CargarInvertido(fIni, fFin)
    Call CargarSaldosCaja(fIni, fFin)
    Call CargarCapitalPendientePorProducto(fIni, fFin)

End Sub

' Carga los campos diarios de Resumen Diario segun la estructura de modInformes.
Private Sub CargarResumenDiario(ByVal fIni As Date, _
                                ByVal fFin As Date)

    Dim ws As Worksheet
    Dim ultima As Long
    Dim datos As Variant
    Dim i As Long, idx As Long
    Dim f As Date
    Dim cantidadTop As Long

    Set ws = HojaPorNombre("Resumen Diario")
    If ws Is Nothing Then Exit Sub

    ultima = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ultima < 2 Then Exit Sub

    datos = ws.Range(ws.Cells(2, 1), ws.Cells(ultima, 17)).Value

    For i = 1 To UBound(datos, 1)
        If IntentarConvertirFechaDMY(datos(i, 1), f) Then
            If f >= fIni And f <= fFin Then
                idx = IndiceBucket(f, fIni)

                If idx >= 1 And idx <= mN Then
                    mVen(idx) = mVen(idx) + Num(datos(i, 2))
                    mEfe(idx) = mEfe(idx) + Num(datos(i, 3))
                    mPOS(idx) = mPOS(idx) + Num(datos(i, 4))
                    mReb(idx) = mReb(idx) + Num(datos(i, 5))
                    mUnid(idx) = mUnid(idx) + Num(datos(i, 6))
                    mFacturas(idx) = mFacturas(idx) + Num(datos(i, 13))
                    mCap(idx) = mCap(idx) + Num(datos(i, 15))
                    mGan(idx) = mGan(idx) + Num(datos(i, 16))
                    mSinCosto(idx) = mSinCosto(idx) + Num(datos(i, 17))

                    cantidadTop = CLng(Num(datos(i, 8)))
                    If cantidadTop > mCantTop(idx) Then
                        mCantTop(idx) = cantidadTop
                        mProdTop(idx) = CStr(datos(i, 7))
                    End If
                End If
            End If
        End If
    Next i

End Sub

Private Sub SumarSerie(ByVal ws As Worksheet, _
                       ByVal colF As Long, _
                       ByVal colV As Long, _
                       ByRef serie() As Double, _
                       ByVal fIni As Date, _
                       ByVal fFin As Date)

    Dim ultima As Long
    Dim maxCol As Long
    Dim i As Long
    Dim idx As Long
    Dim datos As Variant
    Dim f As Date

    If ws Is Nothing Then Exit Sub

    ultima = ws.Cells(ws.Rows.Count, colF).End(xlUp).Row
    If ultima < 2 Then Exit Sub

    maxCol = colF
    If colV > maxCol Then maxCol = colV

    datos = ws.Range(ws.Cells(2, 1), _
                     ws.Cells(ultima, maxCol)).Value

    For i = 1 To UBound(datos, 1)
        If IntentarConvertirFechaDMY(datos(i, colF), f) Then
            If f >= fIni And f <= fFin Then
                idx = IndiceBucket(f, fIni)
                If idx >= 1 And idx <= mN Then
                    serie(idx) = serie(idx) + Num(datos(i, colV))
                End If
            End If
        End If
    Next i

End Sub

'------------------------------------------------------------
' CAPITAL INVERTIDO POR FECHA DE INGRESO DEL LOTE
'------------------------------------------------------------

Private Sub CargarInvertido(ByVal fIni As Date, _
                            ByVal fFin As Date)

    Dim ws As Worksheet
    Dim ultima As Long
    Dim i As Long
    Dim idx As Long
    Dim datos As Variant
    Dim f As Date
    Dim costo As Double

    Set ws = HojaPorNombre(HOJA_LOTES)
    If ws Is Nothing Then Exit Sub

    ultima = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultima < 2 Then Exit Sub

    datos = ws.Range(ws.Cells(2, 1), _
                     ws.Cells(ultima, 7)).Value

    For i = 1 To UBound(datos, 1)
        If IntentarConvertirFechaDMY(datos(i, 3), f) Then
            If f >= fIni And f <= fFin Then
                costo = Num(datos(i, 7))
                If costo = 0 Then
                    costo = Num(datos(i, 4)) * Num(datos(i, 6))
                End If

                idx = IndiceBucket(f, fIni)
                If idx >= 1 And idx <= mN Then
                    mInv(idx) = mInv(idx) + costo
                End If
            End If
        End If
    Next i

End Sub

'------------------------------------------------------------
' SALDOS INICIAL Y FINAL DE CAJA DIARIA
'------------------------------------------------------------

Private Sub CargarSaldosCaja(ByVal fIni As Date, _
                             ByVal fFin As Date)

    Dim ws As Worksheet
    Dim ultima As Long
    Dim colFecha As Long
    Dim colInicial As Long
    Dim colFinal As Long
    Dim i As Long, idx As Long
    Dim f As Date

    Set ws = HojaPorNombre("Caja Diaria")
    If ws Is Nothing Then Exit Sub

    colFecha = 1
    colInicial = BuscarColumnaEncabezado(ws, "saldo inicial")
    colFinal = BuscarColumnaEncabezado(ws, "saldo final")

    ' Compatibilidad con la estructura usada por modInformes:
    ' fecha A y saldo final F. Se espera saldo inicial en E.
    If colInicial = 0 Then colInicial = 5
    If colFinal = 0 Then colFinal = 6

    ultima = ws.Cells(ws.Rows.Count, colFecha).End(xlUp).Row
    If ultima < 2 Then Exit Sub

    For i = 2 To ultima
        If IntentarConvertirFechaDMY(ws.Cells(i, colFecha).Value, f) Then
            If f >= fIni And f <= fFin Then
                idx = IndiceBucket(f, fIni)
                If idx >= 1 And idx <= mN Then
                    mSaldoIni(idx) = Num(ws.Cells(i, colInicial).Value)
                    mSaldoFin(idx) = Num(ws.Cells(i, colFinal).Value)
                End If
            End If
        End If
    Next i

End Sub

Private Function BuscarColumnaEncabezado(ByVal ws As Worksheet, _
                                         ByVal textoBuscado As String) As Long

    Dim fila As Long, col As Long
    Dim ultimaCol As Long
    Dim encabezado As String
    Dim buscado As String

    buscado = NormalizarTexto(textoBuscado)

    For fila = 1 To 5
        ultimaCol = ws.Cells(fila, ws.Columns.Count).End(xlToLeft).Column
        If ultimaCol < 1 Then ultimaCol = 1

        For col = 1 To ultimaCol
            encabezado = NormalizarTexto(CStr(ws.Cells(fila, col).Value))
            If Len(encabezado) > 0 Then
                If InStr(1, encabezado, buscado, vbTextCompare) > 0 Then
                    BuscarColumnaEncabezado = col
                    Exit Function
                End If
            End If
        Next col
    Next fila

End Function

Private Function NormalizarTexto(ByVal texto As String) As String
    texto = LCase$(Trim$(texto))
    texto = Replace(texto, ChrW(225), "a")
    texto = Replace(texto, ChrW(233), "e")
    texto = Replace(texto, ChrW(237), "i")
    texto = Replace(texto, ChrW(243), "o")
    texto = Replace(texto, ChrW(250), "u")
    texto = Replace(texto, ChrW(241), "n")
    texto = Replace(texto, " ", "")
    texto = Replace(texto, "_", "")
    texto = Replace(texto, "-", "")
    NormalizarTexto = texto
End Function

'------------------------------------------------------------
' CAPITAL PENDIENTE ACUMULADO POR PRODUCTO
'
' Se construye un saldo independiente para cada producto:
'   saldo del producto = lotes ingresados - capital recuperado en ventas.
'
' Se incluye el historial anterior a fIni para que el primer dia del
' informe no comience artificialmente desde cero.
'------------------------------------------------------------

Private Sub CargarCapitalPendientePorProducto(ByVal fIni As Date, _
                                               ByVal fFin As Date)

    Dim wsLotes As Worksheet
    Dim wsDetalle As Worksheet
    Dim dictSaldo As Object
    Dim dictMov As Object
    Dim dictDia As Object

    Dim datos As Variant
    Dim ultima As Long
    Dim colProducto As Long
    Dim i As Long, j As Long
    Dim f As Date
    Dim producto As String
    Dim clave As Variant
    Dim importe As Double
    Dim costo As Double
    Dim saldoTotal As Double
    Dim mov As Variant
    Dim claveDia As String

    Set wsLotes = HojaPorNombre(HOJA_LOTES)
    Set wsDetalle = HojaPorNombre("Detalle Ventas")

    Set dictSaldo = CreateObject("Scripting.Dictionary")
    Set dictMov = CreateObject("Scripting.Dictionary")
    dictSaldo.CompareMode = vbTextCompare
    dictMov.CompareMode = vbTextCompare

    ' 1. Cargar inversion historica y movimientos de lotes del rango.
    If Not wsLotes Is Nothing Then
        ultima = wsLotes.Cells(wsLotes.Rows.Count, "A").End(xlUp).Row
        colProducto = BuscarColumnaEncabezado(wsLotes, "producto")
        If colProducto < 1 Or colProducto > 7 Then colProducto = 2

        If ultima >= 2 Then
            datos = wsLotes.Range(wsLotes.Cells(2, 1), _
                                  wsLotes.Cells(ultima, 7)).Value

            For i = 1 To UBound(datos, 1)
                If IntentarConvertirFechaDMY(datos(i, 3), f) Then
                    If f <= fFin Then
                        producto = CStr(datos(i, colProducto))
                        clave = ClaveProducto(producto)

                        If Len(clave) > 0 Then
                            costo = Num(datos(i, 7))
                            If costo = 0 Then
                                costo = Num(datos(i, 4)) * Num(datos(i, 6))
                            End If

                            If f < fIni Then
                                If Not dictSaldo.Exists(clave) Then dictSaldo.Add clave, 0#
                                dictSaldo(clave) = CDbl(dictSaldo(clave)) + costo
                            Else
                                Call AgregarMovimientoCapital(dictMov, f, clave, 1, costo)
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If

    ' 2. Restar capital recuperado por producto desde Detalle Ventas.
    '    Segun modInformes: fecha B, producto C y capital L.
    If Not wsDetalle Is Nothing Then
        ultima = wsDetalle.Cells(wsDetalle.Rows.Count, "A").End(xlUp).Row

        If ultima >= 2 Then
            datos = wsDetalle.Range(wsDetalle.Cells(2, 2), _
                                    wsDetalle.Cells(ultima, 12)).Value

            For i = 1 To UBound(datos, 1)
                If IntentarConvertirFechaDMY(datos(i, 1), f) Then
                    If f <= fFin Then
                        producto = CStr(datos(i, 2))
                        clave = ClaveProducto(producto)
                        importe = Num(datos(i, 11))

                        If Len(clave) > 0 And importe <> 0 Then
                            If f < fIni Then
                                If Not dictSaldo.Exists(clave) Then dictSaldo.Add clave, 0#
                                dictSaldo(clave) = CDbl(dictSaldo(clave)) - importe
                            Else
                                Call AgregarMovimientoCapital(dictMov, f, clave, 2, importe)
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If

    ' 3. Obtener el capital pendiente inicial acumulado de todos los productos.
    saldoTotal = 0
    For Each clave In dictSaldo.Keys
        saldoTotal = saldoTotal + CDbl(dictSaldo(clave))
    Next clave

    ' 4. Aplicar los movimientos de cada fecha, producto por producto.
    For j = 1 To mN
        f = DateAdd("d", j - 1, fIni)
        claveDia = CStr(CLng(f))

        If dictMov.Exists(claveDia) Then
            Set dictDia = dictMov(claveDia)

            For Each clave In dictDia.Keys
                mov = dictDia(clave)
                importe = CDbl(mov(0)) - CDbl(mov(1))

                If Not dictSaldo.Exists(clave) Then dictSaldo.Add clave, 0#
                dictSaldo(clave) = CDbl(dictSaldo(clave)) + importe
                saldoTotal = saldoTotal + importe
            Next clave
        End If

        mPend(j) = saldoTotal
    Next j

End Sub

Private Sub AgregarMovimientoCapital(ByRef dictMov As Object, _
                                     ByVal fecha As Date, _
                                     ByVal producto As String, _
                                     ByVal tipoMovimiento As Long, _
                                     ByVal importe As Double)

    Dim claveDia As String
    Dim dictDia As Object
    Dim mov As Variant

    claveDia = CStr(CLng(DateValue(fecha)))

    If Not dictMov.Exists(claveDia) Then
        Set dictDia = CreateObject("Scripting.Dictionary")
        dictDia.CompareMode = vbTextCompare
        dictMov.Add claveDia, dictDia
    Else
        Set dictDia = dictMov(claveDia)
    End If

    If dictDia.Exists(producto) Then
        mov = dictDia(producto)
    Else
        mov = Array(0#, 0#)
    End If

    If tipoMovimiento = 1 Then
        mov(0) = CDbl(mov(0)) + importe
    ElseIf tipoMovimiento = 2 Then
        mov(1) = CDbl(mov(1)) + importe
    End If

    dictDia(producto) = mov

End Sub

Private Function ClaveProducto(ByVal producto As String) As String
    ClaveProducto = UCase$(Trim$(Replace(producto, ChrW(160), " ")))
End Function

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
End Function

'------------------------------------------------------------
' TABLAS BASE: REGISTRO DIARIO COMPLETO
'------------------------------------------------------------

Private Sub EscribirTablas(ByVal ws As Worksheet, _
                           ByRef t As TipoTotalesPeriodo, _
                           ByVal invertido As Double)

    Dim arr() As Variant
    Dim i As Long
    Dim fil As Long
    Dim ultimaFila As Long
    Dim colResumen As Long
    Dim colMetodo As Long
    Dim rngPrincipal As Range
    Dim rngResumen As Range
    Dim rngMetodo As Range
    Dim pendientes As Double

    fil = FILA_TABLA
    colResumen = COL_DATOS + 20       ' AL:AM
    colMetodo = COL_DATOS + 23        ' AO:AP

    ultimaFila = fil + mN + 20
    If ultimaFila < fil + 400 Then ultimaFila = fil + 400
    If ws.Cells(ws.Rows.Count, COL_DATOS).End(xlUp).Row > ultimaFila Then
        ultimaFila = ws.Cells(ws.Rows.Count, COL_DATOS).End(xlUp).Row
    End If

    If ws.AutoFilterMode Then ws.AutoFilterMode = False

    ' Descombinar titulos anteriores antes de limpiar y regenerar.
    On Error Resume Next
    ws.Range(ws.Cells(7, COL_DATOS), _
             ws.Cells(7, COL_DATOS + 18)).UnMerge
    ws.Range(ws.Cells(7, colResumen), _
             ws.Cells(7, colResumen + 1)).UnMerge
    ws.Range(ws.Cells(7, colMetodo), _
             ws.Cells(7, colMetodo + 1)).UnMerge
    On Error GoTo 0

    ws.Range(ws.Cells(fil, COL_DATOS), _
             ws.Cells(ultimaFila, COL_DATOS + 24)).Clear

    ' TITULOS DE LOS BLOQUES
    Call EscribirTituloTabla(ws.Range(ws.Cells(7, COL_DATOS), _
                                      ws.Cells(7, COL_DATOS + 18)), _
        "DATOS BASE DE LOS GR" & ChrW(193) & "FICOS (REGISTRO DIARIO)")

    Call EscribirTituloTabla(ws.Range(ws.Cells(7, colResumen), _
                                      ws.Cells(7, colResumen + 1)), _
        "RESUMEN DEL PER" & ChrW(205) & "ODO")

    Call EscribirTituloTabla(ws.Range(ws.Cells(7, colMetodo), _
                                      ws.Cells(7, colMetodo + 1)), _
        "VENTAS POR M" & ChrW(201) & "TODO DE PAGO")

    ' TABLA 1: UNA FILA POR CADA DIA DEL RANGO.
    ws.Cells(fil, COL_DATOS).Resize(1, 19).Value = Array( _
        "Fecha", "Ventas", "Ventas efectivo", "Ventas POS", _
        "Rebajas", "Unidades", "Producto m" & ChrW(225) & "s vendido", _
        "Cantidad producto top", "Cantidad de ventas", _
        "Capital recuperado", "Ganancia bruta", _
        "Ventas sin costo asignado", "Egresos", "Dep" & ChrW(243) & "sitos", _
        "Pagos de personal", "Saldo inicial", "Saldo final", _
        "Capital invertido del d" & ChrW(237) & "a", "Capital pendiente acumulado")

    ReDim arr(1 To mN, 1 To 19)

    For i = 1 To mN
        arr(i, 1) = DateAdd("d", i - 1, CDate(CDbl(ws.Cells(4, COL_DATOS + 1).Value)))
        arr(i, 2) = mVen(i)
        arr(i, 3) = mEfe(i)
        arr(i, 4) = mPOS(i)
        arr(i, 5) = mReb(i)
        arr(i, 6) = mUnid(i)
        arr(i, 7) = mProdTop(i)
        arr(i, 8) = mCantTop(i)
        arr(i, 9) = mFacturas(i)
        arr(i, 10) = mCap(i)
        arr(i, 11) = mGan(i)
        arr(i, 12) = mSinCosto(i)
        arr(i, 13) = mEgr(i)
        arr(i, 14) = mDep(i)
        arr(i, 15) = mPer(i)
        arr(i, 16) = mSaldoIni(i)
        arr(i, 17) = mSaldoFin(i)
        arr(i, 18) = mInv(i)
        arr(i, 19) = mPend(i)
    Next i

    ws.Range(ws.Cells(fil + 1, COL_DATOS), _
             ws.Cells(fil + mN, COL_DATOS + 18)).Value = arr

    ws.Range(ws.Cells(fil + 1, COL_DATOS), _
             ws.Cells(fil + mN, COL_DATOS)).NumberFormat = "dd/mm/yyyy"

    ' Importes monetarios.
    ws.Range(ws.Cells(fil + 1, COL_DATOS + 1), _
             ws.Cells(fil + mN, COL_DATOS + 4)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(fil + 1, COL_DATOS + 9), _
             ws.Cells(fil + mN, COL_DATOS + 18)).NumberFormat = "#,##0.00"

    ' Unidades, cantidad del producto top y numero de ventas.
    ws.Range(ws.Cells(fil + 1, COL_DATOS + 5), _
             ws.Cells(fil + mN, COL_DATOS + 5)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(fil + 1, COL_DATOS + 7), _
             ws.Cells(fil + mN, COL_DATOS + 8)).NumberFormat = "#,##0"

    Set rngPrincipal = ws.Range(ws.Cells(fil, COL_DATOS), _
                                ws.Cells(fil + mN, COL_DATOS + 18))
    Call FormatearTablaBase(rngPrincipal)

    ' TABLA 2: TOTALES DEL PERIODO.
    ws.Cells(fil, colResumen).Resize(1, 2).Value = _
        Array("Concepto", "Importe")

    pendientes = 0
    If mN > 0 Then pendientes = mPend(mN)

    ws.Cells(fil + 1, colResumen).Value = "Ventas"
    ws.Cells(fil + 1, colResumen + 1).Value = t.totalVentas

    ws.Cells(fil + 2, colResumen).Value = "Ventas en efectivo"
    ws.Cells(fil + 2, colResumen + 1).Value = t.ventasEfectivo

    ws.Cells(fil + 3, colResumen).Value = "Ventas Terminal POS"
    ws.Cells(fil + 3, colResumen + 1).Value = t.VentasPOS

    ws.Cells(fil + 4, colResumen).Value = "Total rebajas"
    ws.Cells(fil + 4, colResumen + 1).Value = t.TotalRebajas

    ws.Cells(fil + 5, colResumen).Value = "Unidades vendidas"
    ws.Cells(fil + 5, colResumen + 1).Value = t.Unidades

    ws.Cells(fil + 6, colResumen).Value = "Cantidad de ventas"
    ws.Cells(fil + 6, colResumen + 1).Value = t.CantVentas

    ws.Cells(fil + 7, colResumen).Value = "Capital recuperado"
    ws.Cells(fil + 7, colResumen + 1).Value = t.capital

    ws.Cells(fil + 8, colResumen).Value = "Capital invertido del per" & ChrW(237) & "odo"
    ws.Cells(fil + 8, colResumen + 1).Value = invertido

    ws.Cells(fil + 9, colResumen).Value = "Capital pendiente al cierre"
    ws.Cells(fil + 9, colResumen + 1).Value = pendientes

    ws.Cells(fil + 10, colResumen).Value = "Ganancia bruta"
    ws.Cells(fil + 10, colResumen + 1).Value = t.ganancia

    ws.Cells(fil + 11, colResumen).Value = "Ventas sin costo asignado"
    ws.Cells(fil + 11, colResumen + 1).Value = t.VentasSinCosto

    ws.Cells(fil + 12, colResumen).Value = "Egresos"
    ws.Cells(fil + 12, colResumen + 1).Value = t.TotalEgresos

    ws.Cells(fil + 13, colResumen).Value = "Dep" & ChrW(243) & "sitos"
    ws.Cells(fil + 13, colResumen + 1).Value = t.TotalDepositos

    ws.Cells(fil + 14, colResumen).Value = "Pagos de personal"
    ws.Cells(fil + 14, colResumen + 1).Value = t.TotalPersonal

    ws.Cells(fil + 15, colResumen).Value = "Saldo inicial del primer d" & ChrW(237) & "a"
    If mN > 0 Then ws.Cells(fil + 15, colResumen + 1).Value = mSaldoIni(1)

    ws.Cells(fil + 16, colResumen).Value = "Saldo final del " & ChrW(250) & "ltimo d" & ChrW(237) & "a"
    If mN > 0 Then ws.Cells(fil + 16, colResumen + 1).Value = mSaldoFin(mN)

    ws.Range(ws.Cells(fil + 1, colResumen + 1), _
             ws.Cells(fil + 16, colResumen + 1)).NumberFormat = "#,##0.00"
    ws.Cells(fil + 5, colResumen + 1).NumberFormat = "#,##0"
    ws.Cells(fil + 6, colResumen + 1).NumberFormat = "#,##0"

    Set rngResumen = ws.Range(ws.Cells(fil, colResumen), _
                              ws.Cells(fil + 16, colResumen + 1))
    Call FormatearTablaBase(rngResumen)

    ' TABLA 3: METODOS DE PAGO.
    ws.Cells(fil, colMetodo).Resize(1, 2).Value = _
        Array("M" & ChrW(233) & "todo de pago", "Ventas")

    ws.Cells(fil + 1, colMetodo).Value = "Efectivo"
    ws.Cells(fil + 1, colMetodo + 1).Value = t.ventasEfectivo
    ws.Cells(fil + 2, colMetodo).Value = "Terminal POS"
    ws.Cells(fil + 2, colMetodo + 1).Value = t.VentasPOS

    ws.Range(ws.Cells(fil + 1, colMetodo + 1), _
             ws.Cells(fil + 2, colMetodo + 1)).NumberFormat = "#,##0.00"

    Set rngMetodo = ws.Range(ws.Cells(fil, colMetodo), _
                             ws.Cells(fil + 2, colMetodo + 1))
    Call FormatearTablaBase(rngMetodo)

    ' ANCHOS DE LAS 19 COLUMNAS DIARIAS.
    ws.Columns(COL_DATOS).ColumnWidth = 13
    ws.Columns(COL_DATOS + 1).ColumnWidth = 15
    ws.Columns(COL_DATOS + 2).ColumnWidth = 16
    ws.Columns(COL_DATOS + 3).ColumnWidth = 14
    ws.Columns(COL_DATOS + 4).ColumnWidth = 13
    ws.Columns(COL_DATOS + 5).ColumnWidth = 12
    ws.Columns(COL_DATOS + 6).ColumnWidth = 27
    ws.Columns(COL_DATOS + 7).ColumnWidth = 17
    ws.Columns(COL_DATOS + 8).ColumnWidth = 16
    ws.Columns(COL_DATOS + 9).ColumnWidth = 19
    ws.Columns(COL_DATOS + 10).ColumnWidth = 16
    ws.Columns(COL_DATOS + 11).ColumnWidth = 21
    ws.Columns(COL_DATOS + 12).ColumnWidth = 14
    ws.Columns(COL_DATOS + 13).ColumnWidth = 14
    ws.Columns(COL_DATOS + 14).ColumnWidth = 19
    ws.Columns(COL_DATOS + 15).ColumnWidth = 16
    ws.Columns(COL_DATOS + 16).ColumnWidth = 16
    ws.Columns(COL_DATOS + 17).ColumnWidth = 19
    ws.Columns(COL_DATOS + 18).ColumnWidth = 25

    ws.Columns(colResumen).ColumnWidth = 30
    ws.Columns(colResumen + 1).ColumnWidth = 17
    ws.Columns(colMetodo).ColumnWidth = 22
    ws.Columns(colMetodo + 1).ColumnWidth = 16

End Sub

'------------------------------------------------------------
' FORMATO DE TITULOS Y TABLAS BASE
'------------------------------------------------------------

Private Sub EscribirTituloTabla(ByVal rng As Range, _
                                ByVal titulo As String)

    If rng.MergeCells Then rng.UnMerge
    rng.Merge

    With rng
        .Value = titulo
        .Font.Name = "Calibri"
        .Font.Size = 16
        .Font.Bold = True
        .Font.color = RGB(44, 82, 130)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .WrapText = False
    End With

End Sub

Private Sub FormatearTablaBase(ByVal rng As Range)

    Dim i As Long
    Dim fila As Range
    Dim encabezado As Range

    If rng Is Nothing Then Exit Sub

    Set encabezado = rng.Rows(1)

    With rng
        .Font.Name = "Calibri"
        .Font.Size = 14
        .Font.color = COLOR_TEXTO
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.color = COLOR_BORDE
        .Borders.Weight = xlThin
    End With

    With encabezado
        .Interior.color = RGB(44, 82, 130)
        .Font.Name = "Calibri"
        .Font.Size = 14
        .Font.Bold = True
        .Font.color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Borders.LineStyle = xlContinuous
        .Borders.color = RGB(31, 56, 100)
        .Borders.Weight = xlThin
    End With

    For i = 2 To rng.Rows.Count
        Set fila = rng.Rows(i)
        If i Mod 2 = 0 Then
            fila.Interior.color = RGB(235, 242, 250)
        Else
            fila.Interior.color = RGB(248, 250, 253)
        End If
        fila.Font.Size = 14
    Next i

    With rng.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .color = RGB(100, 116, 139)
        .Weight = xlMedium
    End With

    With rng.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .color = RGB(100, 116, 139)
        .Weight = xlMedium
    End With

    With rng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .color = RGB(31, 56, 100)
        .Weight = xlMedium
    End With

    With rng.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .color = RGB(100, 116, 139)
        .Weight = xlMedium
    End With

    rng.Rows.RowHeight = 27
    encabezado.RowHeight = 58

End Sub

Private Sub EstiloEncabezado(ByVal rng As Range)

    With rng
        .Font.Bold = True
        .Font.Size = 14
        .Interior.color = RGB(44, 82, 130)
        .Font.color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With

End Sub

'------------------------------------------------------------
' INMOVILIZAR ENCABEZADOS Y ACTIVAR FILTRO DIARIO
'------------------------------------------------------------

Private Sub ConfigurarVistaTablaDiaria(ByVal ws As Worksheet)

    Dim ultimaFila As Long
    Dim rngFiltro As Range

    ultimaFila = FILA_TABLA + mN
    If ultimaFila < FILA_TABLA + 1 Then Exit Sub

    On Error Resume Next
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    Set rngFiltro = ws.Range(ws.Cells(FILA_TABLA, COL_DATOS), _
                             ws.Cells(ultimaFila, COL_DATOS + 18))
    rngFiltro.AutoFilter

    ws.Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitColumn = 0
    ActiveWindow.SplitRow = FILA_TABLA
    ActiveWindow.FreezePanes = True
    ActiveWindow.ScrollRow = 1
    On Error GoTo 0

End Sub

'------------------------------------------------------------
' GRAFICOS NATIVOS
'------------------------------------------------------------

Private Sub CrearGraficos(ByVal ws As Worksheet)

    Dim ch As Chart
    Dim i As Long
    Dim f1 As Long, f2 As Long
    Dim rCat As Range
    Dim colores As Variant
    Dim colResumen As Long
    Dim colMetodo As Long

    colResumen = COL_DATOS + 20
    colMetodo = COL_DATOS + 23

    For i = ws.ChartObjects.Count To 1 Step -1
        ws.ChartObjects(i).Delete
    Next i

    f1 = FILA_TABLA + 1
    f2 = FILA_TABLA + mN

    Set rCat = ws.Range(ws.Cells(f1, COL_DATOS), _
                        ws.Cells(f2, COL_DATOS))

    ' 1. VENTAS, CAPITAL RECUPERADO Y GANANCIA, DIA A DIA.
    Set ch = NuevoGrafico(ws, "chtVentas", "B", "H", 15, 31, _
                          "Ventas, capital recuperado y ganancia diaria", _
                          xlColumnClustered)

    Call AgregarSerie(ch, "Ventas", _
        ws.Range(ws.Cells(f1, COL_DATOS + 1), _
                 ws.Cells(f2, COL_DATOS + 1)), _
        rCat, RGB(44, 82, 130), 0)

    Call AgregarSerie(ch, "Capital recuperado", _
        ws.Range(ws.Cells(f1, COL_DATOS + 9), _
                 ws.Cells(f2, COL_DATOS + 9)), _
        rCat, RGB(237, 125, 49), 0)

    Call AgregarSerie(ch, "Ganancia", _
        ws.Range(ws.Cells(f1, COL_DATOS + 10), _
                 ws.Cells(f2, COL_DATOS + 10)), _
        rCat, RGB(84, 130, 53), 0)

    Call AgregarSerie(ch, "Capital invertido", _
        ws.Range(ws.Cells(f1, COL_DATOS + 17), _
                 ws.Cells(f2, COL_DATOS + 17)), _
        rCat, RGB(127, 127, 127), xlLine)

    Call FormatoEjes(ch, True)

    ' 2. EGRESOS, DEPOSITOS Y PERSONAL, DIA A DIA.
    Set ch = NuevoGrafico(ws, "chtSalidas", "I", "O", 15, 31, _
                          "Egresos, dep" & ChrW(243) & "sitos y pagos de personal", _
                          xlColumnClustered)

    Call AgregarSerie(ch, "Egresos", _
        ws.Range(ws.Cells(f1, COL_DATOS + 12), _
                 ws.Cells(f2, COL_DATOS + 12)), _
        rCat, RGB(192, 57, 43), 0)

    Call AgregarSerie(ch, "Dep" & ChrW(243) & "sitos", _
        ws.Range(ws.Cells(f1, COL_DATOS + 13), _
                 ws.Cells(f2, COL_DATOS + 13)), _
        rCat, RGB(23, 162, 184), 0)

    Call AgregarSerie(ch, "Pagos de personal", _
        ws.Range(ws.Cells(f1, COL_DATOS + 14), _
                 ws.Cells(f2, COL_DATOS + 14)), _
        rCat, RGB(112, 48, 160), 0)

    Call FormatoEjes(ch, True)

    ' 3. RESUMEN CONSOLIDADO DEL PERIODO.
    colores = Array( _
        RGB(44, 82, 130), RGB(237, 125, 49), RGB(127, 127, 127), _
        RGB(84, 130, 53), RGB(23, 162, 184), RGB(112, 48, 160), _
        RGB(192, 57, 43), RGB(91, 125, 177), RGB(0, 128, 96), _
        RGB(153, 102, 0), RGB(102, 102, 153), RGB(0, 153, 153), _
        RGB(153, 51, 102), RGB(102, 102, 102), RGB(0, 102, 204), _
        RGB(204, 102, 0))

    Set ch = NuevoGrafico(ws, "chtTotales", "B", "H", 33, 49, _
                          "Resumen del per" & ChrW(237) & "odo", xlBarClustered)

    Call AgregarSerie(ch, "Importe", _
        ws.Range(ws.Cells(FILA_TABLA + 1, colResumen + 1), _
                 ws.Cells(FILA_TABLA + 16, colResumen + 1)), _
        ws.Range(ws.Cells(FILA_TABLA + 1, colResumen), _
                 ws.Cells(FILA_TABLA + 16, colResumen)), _
        RGB(44, 82, 130), 0)

    On Error Resume Next
    ch.HasLegend = False
    ch.Axes(xlCategory).ReversePlotOrder = True
    ch.SeriesCollection(1).HasDataLabels = True
    ch.SeriesCollection(1).DataLabels.NumberFormat = FMT_MONEDA
    ch.SeriesCollection(1).DataLabels.Font.Size = 8

    For i = 1 To 16
        ch.SeriesCollection(1).Points(i).Format.Fill.ForeColor.RGB = _
            colores(i - 1)
    Next i

    ch.ChartGroups(1).GapWidth = 60
    On Error GoTo 0
    Call FormatoEjes(ch)

    ' 4. VENTAS POR METODO DE PAGO.
    Set ch = NuevoGrafico(ws, "chtMetodos", "I", "O", 33, 49, _
                          "Ventas por m" & ChrW(233) & "todo de pago", xlDoughnut)

    Call AgregarSerie(ch, "Ventas", _
        ws.Range(ws.Cells(FILA_TABLA + 1, colMetodo + 1), _
                 ws.Cells(FILA_TABLA + 2, colMetodo + 1)), _
        ws.Range(ws.Cells(FILA_TABLA + 1, colMetodo), _
                 ws.Cells(FILA_TABLA + 2, colMetodo)), _
        RGB(44, 82, 130), 0)

    On Error Resume Next
    ch.SeriesCollection(1).Points(1).Format.Fill.ForeColor.RGB = _
        RGB(44, 82, 130)
    ch.SeriesCollection(1).Points(2).Format.Fill.ForeColor.RGB = _
        RGB(237, 125, 49)
    ch.SeriesCollection(1).HasDataLabels = True
    ch.SeriesCollection(1).DataLabels.ShowPercentage = True
    ch.SeriesCollection(1).DataLabels.ShowValue = False
    ch.SeriesCollection(1).DataLabels.Font.Size = 10
    ch.ChartGroups(1).DoughnutHoleSize = 55
    On Error GoTo 0

End Sub

Private Function NuevoGrafico(ByVal ws As Worksheet, _
                              ByVal nombre As String, _
                              ByVal colIni As String, _
                              ByVal colFin As String, _
                              ByVal filaIni As Long, _
                              ByVal filaFin As Long, _
                              ByVal titulo As String, _
                              ByVal tipo As Long) As Chart

    Dim co As ChartObject
    Dim area As Range

    Set area = ws.Range(colIni & filaIni & ":" & colFin & filaFin)

    Set co = ws.ChartObjects.Add( _
        area.Left + 3, area.Top + 3, _
        area.Width - 6, area.Height - 6)

    co.Name = nombre
    co.Placement = xlFreeFloating

    With co.Chart
        .ChartType = tipo
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        .HasTitle = True
        .ChartTitle.Text = titulo
        .ChartTitle.Font.Size = 12
        .ChartTitle.Font.Bold = True
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom

        On Error Resume Next
        .ChartArea.Font.Size = 9
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ChartArea.Format.Line.ForeColor.RGB = RGB(210, 218, 230)
        On Error GoTo 0
    End With

    Set NuevoGrafico = co.Chart

End Function

Private Sub AgregarSerie(ByVal ch As Chart, _
                         ByVal nombre As String, _
                         ByVal rVal As Range, _
                         ByVal rCat As Range, _
                         ByVal col As Long, _
                         ByVal tipoSerie As Long)

    Dim s As Series

    Set s = ch.SeriesCollection.NewSeries
    s.Name = nombre
    s.Values = rVal
    s.XValues = rCat

    If tipoSerie <> 0 Then s.ChartType = tipoSerie

    On Error Resume Next
    If tipoSerie = xlLine Then
        s.Format.Line.ForeColor.RGB = col
        s.Format.Line.Weight = 2.25
        s.MarkerStyle = xlMarkerStyleCircle
        s.MarkerSize = 5
    Else
        s.Format.Fill.ForeColor.RGB = col
    End If
    On Error GoTo 0

End Sub

Private Sub FormatoEjes(ByVal ch As Chart, _
                        Optional ByVal diario As Boolean = False)

    Dim espacio As Long

    espacio = 1
    If diario And mN > 30 Then espacio = (mN + 14) \ 15

    On Error Resume Next
    ch.Axes(xlValue).TickLabels.NumberFormat = "#,##0"
    ch.Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = _
        RGB(225, 225, 225)
    ch.ChartGroups(1).GapWidth = 80
    ch.Axes(xlCategory).TickLabelSpacing = espacio
    ch.Axes(xlCategory).TickLabels.Orientation = xlUpward
    On Error GoTo 0

End Sub

'------------------------------------------------------------
' CREACION DE HOJA DASHBOARD
'------------------------------------------------------------

Private Function CrearHojaDash() As Worksheet

    Dim ws As Worksheet
    Dim i As Long, c As Long
    Dim etiquetas As Variant
    Dim colores As Variant

    Set ws = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))

    ws.Name = HOJA_DASH
    ws.Activate
    ActiveWindow.DisplayGridlines = False

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10

    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B:O").ColumnWidth = 11.5
    ws.Columns("P:Q").ColumnWidth = 3

    ws.Range(ws.Columns(COL_DATOS), _
             ws.Columns(COL_DATOS + 24)).ColumnWidth = 16

    ws.Rows("1:2").RowHeight = 20
    ws.Rows("3").RowHeight = 20
    ws.Rows("5").RowHeight = 28
    ws.Rows("7").RowHeight = 28
    ws.Rows("10").RowHeight = 20
    ws.Rows("11:12").RowHeight = 17
    ws.Rows("13").RowHeight = 20
    ws.Rows("15:50").RowHeight = 18

    ' TITULO GENERAL.
    With ws.Range("B1:O2")
        .Merge
        .Value = "ECOMODAS M&B  |  DASHBOARD DE GESTI" & ChrW(211) & "N"
        .Font.Size = 20
        .Font.Bold = True
        .Font.color = RGB(255, 255, 255)
        .Interior.color = RGB(31, 56, 100)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    With ws.Range("B3:O3")
        .Merge
        .Font.Italic = True
        .Interior.color = RGB(221, 230, 243)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' BOTONES DE PERIODO.
    Call AgregarBoton(ws, "B5:C5", "Diario", _
        "DashDiario", "btnDashDiario", RGB(91, 125, 177))
    Call AgregarBoton(ws, "D5:E5", "Semanal", _
        "DashSemanal", "btnDashSemanal", RGB(91, 125, 177))
    Call AgregarBoton(ws, "F5:G5", "Quincenal", _
        "DashQuincenal", "btnDashQuincenal", RGB(91, 125, 177))
    Call AgregarBoton(ws, "H5:I5", "Mensual", _
        "DashMensual", "btnDashMensual", RGB(91, 125, 177))
    Call AgregarBoton(ws, "J5:K5", "Anual", _
        "DashAnual", "btnDashAnual", RGB(91, 125, 177))

    ' FECHAS.
    With ws.Range("B7:C7")
        .Merge
        .Value = "Fecha A (inicio)"
        .Font.Bold = True
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
    End With

    With ws.Range("F7:G7")
        .Merge
        .Value = "Fecha B (fin)"
        .Font.Bold = True
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
    End With

    Call EstiloEntradaFecha(ws.Range("D7:E7"))
    Call EstiloEntradaFecha(ws.Range("H7:I7"))

    Call AgregarBoton(ws, "J7:K7", "Generar", _
        "DashGenerarRango", "btnDashGenerar", RGB(84, 130, 53))
    Call AgregarBoton(ws, "L7:M7", "Actualizar", _
        "DashActualizar", "btnDashActualizar", RGB(127, 127, 127))

    With ws.Range("B8:O8")
        .Merge
        .Value = "Los botones de per" & ChrW(237) & "odo parten de la Fecha A (si est" & ChrW(225) & " vac" & ChrW(237) & "a, terminan hoy). " & _
                 ChrW(171) & "Generar" & ChrW(187) & " usa el rango Fecha A - Fecha B. " & ChrW(171) & "Actualizar" & ChrW(187) & " recalcula el per" & ChrW(237) & "odo actual."
        .Font.Size = 8
        .Font.Italic = True
        .Font.color = RGB(110, 110, 110)
        .HorizontalAlignment = xlCenter
    End With

    ' TARJETAS KPI.
    etiquetas = Array( _
        "Total de ventas", "Capital recuperado", "Capital invertido", _
        "Ganancia recuperada", "Total de dep" & ChrW(243) & "sitos", "Total de egresos", _
        "Pagos de personal")

    colores = Array( _
        RGB(44, 82, 130), RGB(237, 125, 49), RGB(127, 127, 127), _
        RGB(84, 130, 53), RGB(23, 162, 184), RGB(192, 57, 43), _
        RGB(112, 48, 160))

    For i = 0 To 6
        c = 2 + i * 2

        With ws.Range(ws.Cells(10, c), ws.Cells(10, c + 1))
            .Merge
            .Value = etiquetas(i)
            .Font.Size = 9
            .Font.Bold = True
            .Font.color = RGB(89, 89, 89)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Interior.color = RGB(242, 245, 250)
            .Borders(xlEdgeTop).color = colores(i)
            .Borders(xlEdgeTop).Weight = xlThick
            .Borders(xlEdgeLeft).color = RGB(255, 255, 255)
            .Borders(xlEdgeLeft).Weight = xlThick
            .Borders(xlEdgeRight).color = RGB(255, 255, 255)
            .Borders(xlEdgeRight).Weight = xlThick
        End With

        With ws.Range(ws.Cells(11, c), ws.Cells(12, c + 1))
            .Merge
            .NumberFormat = FMT_MONEDA
            .Font.Size = 13
            .Font.Bold = True
            .Font.color = colores(i)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .ShrinkToFit = True
            .Interior.color = RGB(242, 245, 250)
            .Borders(xlEdgeLeft).color = RGB(255, 255, 255)
            .Borders(xlEdgeLeft).Weight = xlThick
            .Borders(xlEdgeRight).color = RGB(255, 255, 255)
            .Borders(xlEdgeRight).Weight = xlThick
        End With
    Next i

    With ws.Range("B13:O13")
        .Merge
        .Font.Size = 9
        .Font.color = RGB(89, 89, 89)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' DATOS AUXILIARES DEL DASHBOARD.
    ws.Cells(3, COL_DATOS).Value = "Tipo de per" & ChrW(237) & "odo"
    ws.Cells(4, COL_DATOS).Value = "Inicio"
    ws.Cells(5, COL_DATOS).Value = "Fin"
    ws.Range(ws.Cells(3, COL_DATOS), _
             ws.Cells(5, COL_DATOS)).Font.Bold = True

    With ws.Cells(7, COL_DATOS)
        .Value = "DATOS BASE DE LOS GR" & ChrW(193) & "FICOS (REGISTRO DIARIO)"
        .Font.Bold = True
        .Font.Size = 16
        .Font.color = RGB(44, 82, 130)
    End With

    On Error Resume Next
    With ws.PageSetup
        .PrintArea = "$B$1:$O$50"
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
    On Error GoTo 0

    Set CrearHojaDash = ws

End Function

'------------------------------------------------------------
' ESTILO DE ENTRADA DE FECHAS
'------------------------------------------------------------

Private Sub EstiloEntradaFecha(ByVal rng As Range)

    With rng
        .Merge
        .NumberFormat = "dd/mm/yyyy"
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.color = RGB(255, 250, 220)
        .Borders.LineStyle = xlContinuous
        .Borders.color = RGB(180, 180, 180)
        .Font.Bold = True
    End With

End Sub

'------------------------------------------------------------
' CREACION DE BOTONES
'------------------------------------------------------------

Private Sub AgregarBoton(ByVal ws As Worksheet, _
                         ByVal direccion As String, _
                         ByVal texto As String, _
                         ByVal macro As String, _
                         ByVal nombre As String, _
                         ByVal color As Long)

    Dim rng As Range
    Dim shp As Shape

    Set rng = ws.Range(direccion)
    Set shp = ws.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        rng.Left + 2, rng.Top + 3, rng.Width - 4, rng.Height - 6)

    shp.Name = nombre
    shp.Fill.ForeColor.RGB = color
    shp.Line.Visible = msoFalse
    shp.Placement = xlFreeFloating

    With shp.TextFrame2
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = texto
        .TextRange.Font.Size = 10
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With

    shp.OnAction = "'" & ThisWorkbook.Name & "'!" & macro

End Sub

'------------------------------------------------------------
' RESALTAR BOTONES
'------------------------------------------------------------

Private Sub ResaltarBotones(ByVal ws As Worksheet, _
                            ByVal tipo As String)

    Dim nombres As Variant
    Dim tipos As Variant
    Dim i As Long

    nombres = Array( _
        "btnDashDiario", "btnDashSemanal", "btnDashQuincenal", _
        "btnDashMensual", "btnDashAnual")

    tipos = Array( _
        "Informe Diario", "Informe Semanal", "Informe Quincenal", _
        "Informe Mensual", "Informe Anual")

    On Error Resume Next
    For i = 0 To 4
        If tipos(i) = tipo Then
            ws.Shapes(nombres(i)).Fill.ForeColor.RGB = RGB(31, 56, 100)
        Else
            ws.Shapes(nombres(i)).Fill.ForeColor.RGB = RGB(91, 125, 177)
        End If
    Next i
    On Error GoTo 0

End Sub

'------------------------------------------------------------
' UTILIDADES
'------------------------------------------------------------

Private Function ObtenerHojaDash() As Worksheet

    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = HOJA_DASH Then
            Set ObtenerHojaDash = ws
            Exit Function
        End If
    Next ws

End Function

Private Function HojaPorNombre(ByVal nombre As String) As Worksheet

    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = nombre Then
            Set HojaPorNombre = ws
            Exit Function
        End If
    Next ws

End Function

Private Function HojaPagos() As Worksheet

    Dim nombres As Variant
    Dim i As Long
    Dim ws As Worksheet

    nombres = Array( _
        "Pagos Personal", "Pago Personal", "Pagos_Personal", _
        "Pago_Personal", "Personal")

    For i = LBound(nombres) To UBound(nombres)
        Set ws = HojaPorNombre(CStr(nombres(i)))
        If Not ws Is Nothing Then
            Set HojaPagos = ws
            Exit Function
        End If
    Next i

End Function

Private Function LeerParametros(ByVal ws As Worksheet, _
                                ByRef tipo As String, _
                                ByRef fIni As Date, _
                                ByRef fFin As Date) As Boolean

    Dim v1 As Variant
    Dim v2 As Variant
    Dim v3 As Variant

    v1 = ws.Cells(3, COL_DATOS + 1).Value
    v2 = ws.Cells(4, COL_DATOS + 1).Value
    v3 = ws.Cells(5, COL_DATOS + 1).Value

    If IsError(v1) Or IsError(v2) Or IsError(v3) Then Exit Function
    If Trim$(CStr(v1)) = "" Then Exit Function
    If Not IsNumeric(v2) Or Not IsNumeric(v3) Then Exit Function
    If CDbl(v2) <= 0 Or CDbl(v3) < CDbl(v2) Then Exit Function

    tipo = CStr(v1)
    fIni = CDate(CDbl(v2))
    fFin = CDate(CDbl(v3))
    LeerParametros = True

End Function
