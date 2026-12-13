Attribute VB_Name = "ModCierre"

Option Explicit

'============================================================
' MODULO: modCierreCaja
' SISTEMA: ECOMODAS M&B
'
' FUNCIONES:
'   1. Cierre de caja diario.
'   2. Actualización de Resumen Diario.
'   3. Traspaso de saldo al día siguiente.
'   4. Inserción de divisores.
'   5. Registro de auditoría.
'   6. Prevención de cierres duplicados.
'   7. Validación de hojas y fechas.
'
' HOJAS NECESARIAS:
'   Ventas
'   Detalle Ventas
'   Caja Diaria
'   Egresos
'   Depositos
'   Movimientos Inventario
'   Resumen Diario
'
' CAJA DIARIA:
'   A = Fecha
'   B = Saldo inicial
'   F = Saldo final
'
' RESUMEN DIARIO:
'   A = Fecha
'   K = Saldo inicial
'   L = Saldo final
'
' HISTORIAL CIERRES:
'   A = ID_Cierre
'   B = Fecha_Cierre
'   C = Fecha_Hora
'   D = Saldo_Inicial
'   E = Saldo_Final
'   F = Estado
'============================================================


Private Const MARCADOR_CIERRE As String = "CIERRE"

Private Const NOMBRE_HISTORIAL As String = "Historial Cierres"


'============================================================
' 1. PROCEDIMIENTO PRINCIPAL
'============================================================

Public Sub CierreDeCaja()

    Dim wsCaja As Worksheet
    Dim wsRes As Worksheet
    Dim ws As Worksheet

    Dim filaCaja As Long
    Dim saldoInicial As Double
    Dim saldoFinal As Double

    Dim fechaCierre As Date
    Dim formatoNumero As String

    Dim nombre As Variant
    Dim hojasNecesarias As Variant

    Dim respuesta As VbMsgBoxResult

    Dim eventosAnteriores As Boolean
    Dim pantallaAnterior As Boolean
    Dim alertasAnteriores As Boolean

    Dim configuracionGuardada As Boolean

    On Error GoTo ManejarError

    '--------------------------------------------------------
    ' GUARDAR CONFIGURACIÓN DE EXCEL
    '--------------------------------------------------------

    eventosAnteriores = Application.EnableEvents
    pantallaAnterior = Application.ScreenUpdating
    alertasAnteriores = Application.DisplayAlerts

    configuracionGuardada = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    '--------------------------------------------------------
    ' HOJAS NECESARIAS
    '--------------------------------------------------------

    hojasNecesarias = Array( _
        "Ventas", _
        "Detalle Ventas", _
        "Caja Diaria", _
        "Egresos", _
        "Depositos", _
        "Movimientos Inventario", _
        "Resumen Diario")

    For Each nombre In hojasNecesarias

        Set ws = ObtenerHoja(CStr(nombre))

        If ws Is Nothing Then

            Err.Raise vbObjectError + 100, _
                      "CierreDeCaja", _
                      "No se encontró la hoja: " & CStr(nombre)

        End If

        Set ws = Nothing

    Next nombre

    Set wsCaja = ObtenerHoja("Caja Diaria")
    Set wsRes = ObtenerHoja("Resumen Diario")

    '--------------------------------------------------------
    ' IDENTIFICAR ÚLTIMA FILA DE CAJA
    '--------------------------------------------------------

    filaCaja = wsCaja.Cells(wsCaja.Rows.Count, "A").End(xlUp).Row

    If filaCaja < 2 Then

        MsgBox "No hay datos en Caja Diaria.", _
               vbExclamation, "Cierre de caja"

        GoTo SalidaSegura

    End If

    '--------------------------------------------------------
    ' COMPROBAR SI YA ESTÁ CERRADA
    '--------------------------------------------------------

    If EsDivisor(wsCaja, filaCaja) Then

        MsgBox "La caja ya fue cerrada." & vbCrLf & _
               "No se puede realizar otro cierre sobre el mismo registro.", _
               vbInformation, "Cierre de caja"

        GoTo SalidaSegura

    End If

    '--------------------------------------------------------
    ' VALIDAR FECHA
    '--------------------------------------------------------

    If Not IntentarFechaDMY(wsCaja.Cells(filaCaja, "A").Value, fechaCierre) Then

        MsgBox "La fecha de la última fila de Caja Diaria no es válida." & _
               vbCrLf & "Formato esperado: dd/mm/aaaa.", _
               vbExclamation, "Fecha inválida"

        GoTo SalidaSegura

    End If

    If fechaCierre > Date Then

        MsgBox "No se puede cerrar una caja correspondiente a una fecha futura.", _
               vbExclamation, "Validación"

        GoTo SalidaSegura

    End If

    '--------------------------------------------------------
    ' COMPROBAR SI YA EXISTE CIERRE EN HISTORIAL
    '--------------------------------------------------------

    If CierreRegistrado(fechaCierre) Then

        MsgBox "Ya existe un cierre registrado para el día " & _
               Format(fechaCierre, "dd/mm/yyyy") & "." & vbCrLf & vbCrLf & _
               "Se cancela la operación para evitar duplicados.", _
               vbExclamation, "Cierre duplicado"

        GoTo SalidaSegura

    End If

    '--------------------------------------------------------
    ' OBTENER SALDOS
    '--------------------------------------------------------

    saldoInicial = ValorNumerico(wsCaja.Cells(filaCaja, "B").Value)

    saldoFinal = ValorNumerico(wsCaja.Cells(filaCaja, "F").Value)

    formatoNumero = wsCaja.Cells(filaCaja, "F").NumberFormat

    '--------------------------------------------------------
    ' VALIDAR SALDO DEL SIGUIENTE DÍA
    '--------------------------------------------------------

    If Not ValidarSaldoSiguienteDia( _
        wsRes, fechaCierre, saldoFinal) Then

        GoTo SalidaSegura

    End If

    '--------------------------------------------------------
    ' CONFIRMACIÓN DEL USUARIO
    '--------------------------------------------------------

    respuesta = MsgBox( _
        "¿Desea cerrar la caja correspondiente al día " & _
        Format(fechaCierre, "dd/mm/yyyy") & "?" & _
        vbCrLf & vbCrLf & _
        "Saldo inicial: L " & Format(saldoInicial, "#,##0.00") & _
        vbCrLf & _
        "Saldo final: L " & Format(saldoFinal, "#,##0.00") & _
        vbCrLf & vbCrLf & _
        "El saldo final se trasladará a la apertura del siguiente día.", _
        vbYesNo + vbQuestion + vbDefaultButton2, _
        "Confirmación de cierre")

    If respuesta = vbNo Then

        GoTo SalidaSegura

    End If

    '--------------------------------------------------------
    ' 1. ACTUALIZAR RESUMEN DIARIO
    '--------------------------------------------------------

    If Not ActualizarResumenSaldos( _
        fechaCierre, _
        saldoInicial, _
        saldoFinal, _
        formatoNumero) Then

        Err.Raise vbObjectError + 101, _
                  "CierreDeCaja", _
                  "No se pudo actualizar Resumen Diario."

    End If

    '--------------------------------------------------------
    ' 2. INSERTAR DIVISORES
    '--------------------------------------------------------

    For Each nombre In Array( _
        "Ventas", _
        "Detalle Ventas", _
        "Caja Diaria", _
        "Egresos", _
        "Depositos", _
        "Movimientos Inventario")

        Set ws = ObtenerHoja(CStr(nombre))

        PonerDivisor ws

        Set ws = Nothing

    Next nombre

    '--------------------------------------------------------
    ' 3. TRASPASAR SALDO AL SIGUIENTE DÍA
    '
    ' La fila inmediatamente posterior al divisor
    ' conserva el saldo inicial en columna B.
    '
    ' La columna A permanece vacía hasta el primer
    ' registro del siguiente día.
    '--------------------------------------------------------

    With wsCaja.Cells(filaCaja + 2, "B")

        .NumberFormat = formatoNumero
        .Value = saldoFinal

    End With

    '--------------------------------------------------------
    ' 4. REGISTRAR AUDITORÍA
    '--------------------------------------------------------

    If Not RegistrarHistorialCierre( _
        fechaCierre, _
        saldoInicial, _
        saldoFinal) Then

        Err.Raise vbObjectError + 102, _
                  "CierreDeCaja", _
                  "No se pudo registrar el cierre en Historial Cierres."

    End If

    '--------------------------------------------------------
    ' RESTAURAR CONFIGURACIÓN
    '--------------------------------------------------------

    Application.EnableEvents = eventosAnteriores
    Application.ScreenUpdating = pantallaAnterior
    Application.DisplayAlerts = alertasAnteriores

    configuracionGuardada = False

    '--------------------------------------------------------
    ' CONFIRMACIÓN FINAL
    '--------------------------------------------------------

    MsgBox "CIERRE DE CAJA COMPLETADO" & _
           vbCrLf & vbCrLf & _
           "Fecha: " & Format(fechaCierre, "dd/mm/yyyy") & _
           vbCrLf & _
           "Saldo inicial: L " & Format(saldoInicial, "#,##0.00") & _
           vbCrLf & _
           "Saldo final: L " & Format(saldoFinal, "#,##0.00") & _
           vbCrLf & vbCrLf & _
           "Saldo inicial del siguiente día: L " & _
           Format(saldoFinal, "#,##0.00") & _
           vbCrLf & vbCrLf & _
           "Registro guardado en Historial Cierres.", _
           vbInformation, "Cierre exitoso"

    Exit Sub


'============================================================
' CONTROL DE ERRORES
'============================================================

ManejarError:

    If configuracionGuardada Then

        Application.EnableEvents = eventosAnteriores
        Application.ScreenUpdating = pantallaAnterior
        Application.DisplayAlerts = alertasAnteriores

    End If

    MsgBox "Se produjo un error durante el cierre de caja." & _
           vbCrLf & vbCrLf & _
           "Descripción: " & Err.Description & _
           vbCrLf & _
           "Código: " & Err.Number & _
           vbCrLf & vbCrLf & _
           "Verifique las hojas antes de volver a ejecutar el cierre.", _
           vbCritical, "Error de cierre"

    Exit Sub


'============================================================
' SALIDA CONTROLADA
'============================================================

SalidaSegura:

    If configuracionGuardada Then

        Application.EnableEvents = eventosAnteriores
        Application.ScreenUpdating = pantallaAnterior
        Application.DisplayAlerts = alertasAnteriores

        configuracionGuardada = False

    End If

End Sub


'============================================================
' 2. ACTUALIZAR RESUMEN DIARIO
'
' K = Saldo inicial
' L = Saldo final
'
' El saldo final se traslada a K del siguiente día.
'============================================================

Private Function ActualizarResumenSaldos( _
    ByVal fecha As Date, _
    ByVal saldoInicial As Double, _
    ByVal saldoFinal As Double, _
    ByVal formatoNumero As String) As Boolean

    Dim wsRes As Worksheet

    Dim i As Long
    Dim ultima As Long
    Dim fila As Long
    Dim filaSiguiente As Long

    Dim fechaFila As Date

    Dim col As Variant

    On Error GoTo ErrorActualizar

    Set wsRes = ObtenerHoja("Resumen Diario")

    If wsRes Is Nothing Then Exit Function

    ultima = wsRes.Cells(wsRes.Rows.Count, "A").End(xlUp).Row

    fila = 0

    '--------------------------------------------------------
    ' BUSCAR FECHA EXISTENTE
    '--------------------------------------------------------

    For i = 2 To ultima

        If IntentarFechaDMY(wsRes.Cells(i, "A").Value, fechaFila) Then

            If CLng(fechaFila) = CLng(fecha) Then

                fila = i
                Exit For

            End If

        End If

    Next i

    '--------------------------------------------------------
    ' CREAR FILA SI NO EXISTE
    '--------------------------------------------------------

    If fila = 0 Then

        fila = Application.Max(ultima + 1, 2)

        With wsRes.Cells(fila, "A")

            .NumberFormat = "dd/mm/yyyy"
            .Value = fecha

        End With

        For Each col In Array( _
            "B", "C", "D", "E", "F", _
            "H", "I", "J", "M", "N")

            wsRes.Cells(fila, CStr(col)).Value = 0

        Next col

    End If

    '--------------------------------------------------------
    ' GUARDAR SALDOS DEL DÍA CERRADO
    '--------------------------------------------------------

    With wsRes.Cells(fila, "K")

        .NumberFormat = formatoNumero
        .Value = saldoInicial

    End With

    With wsRes.Cells(fila, "L")

        .NumberFormat = formatoNumero
        .Value = saldoFinal

    End With

    '--------------------------------------------------------
    ' IDENTIFICAR FILA DEL SIGUIENTE DÍA
    '--------------------------------------------------------

    ultima = wsRes.Cells(wsRes.Rows.Count, "A").End(xlUp).Row

    filaSiguiente = Application.Max(ultima, fila) + 1

    '--------------------------------------------------------
    ' COMPROBAR QUE NO SE SOBRESCRIBA OTRO SALDO
    '--------------------------------------------------------

    If Len(Trim(CStr(wsRes.Cells(filaSiguiente, "K").Value))) > 0 Then

        If Not IsNumeric(wsRes.Cells(filaSiguiente, "K").Value) Then

            MsgBox "La celda de saldo inicial del siguiente día " & _
                   "contiene un valor no numérico." & vbCrLf & _
                   "Celda: K" & filaSiguiente, _
                   vbExclamation, "Validación de saldo"

            Exit Function

        End If

        If Abs(CDbl(wsRes.Cells(filaSiguiente, "K").Value) - saldoFinal) > 0.005 Then

            MsgBox "Existe un saldo inicial diferente en el siguiente registro." & _
                   vbCrLf & vbCrLf & _
                   "Saldo de cierre: L " & Format(saldoFinal, "#,##0.00") & _
                   vbCrLf & _
                   "Saldo existente: L " & _
                   Format(CDbl(wsRes.Cells(filaSiguiente, "K").Value), "#,##0.00") & _
                   vbCrLf & vbCrLf & _
                   "No se sobrescribirá ese valor.", _
                   vbExclamation, "Conflicto de saldo"

            Exit Function

        End If

    End If

    '--------------------------------------------------------
    ' TRASPASAR SALDO FINAL
    '--------------------------------------------------------

    With wsRes.Cells(filaSiguiente, "K")

        .NumberFormat = formatoNumero
        .Value = saldoFinal

    End With

    ActualizarResumenSaldos = True

    Exit Function


ErrorActualizar:

    ActualizarResumenSaldos = False

    MsgBox "Error actualizando Resumen Diario:" & _
           vbCrLf & Err.Description, _
           vbCritical, "Error de actualización"

End Function


'============================================================
' 3. VALIDAR SALDO DEL SIGUIENTE DÍA
'
' Evita que el cierre sobrescriba un saldo incompatible.
'============================================================

Private Function ValidarSaldoSiguienteDia( _
    ByVal wsRes As Worksheet, _
    ByVal fecha As Date, _
    ByVal saldoFinal As Double) As Boolean

    Dim ultima As Long
    Dim fila As Long
    Dim filaSiguiente As Long

    Dim i As Long
    Dim fechaFila As Date

    ValidarSaldoSiguienteDia = False

    ultima = wsRes.Cells(wsRes.Rows.Count, "A").End(xlUp).Row

    fila = 0

    For i = 2 To ultima

        If IntentarFechaDMY(wsRes.Cells(i, "A").Value, fechaFila) Then

            If CLng(fechaFila) = CLng(fecha) Then

                fila = i
                Exit For

            End If

        End If

    Next i

    If fila = 0 Then

        fila = Application.Max(ultima + 1, 2)

    End If

    filaSiguiente = Application.Max(ultima, fila) + 1

    If Len(Trim(CStr(wsRes.Cells(filaSiguiente, "K").Value))) > 0 Then

        If Not IsNumeric(wsRes.Cells(filaSiguiente, "K").Value) Then

            MsgBox "El saldo inicial del siguiente día contiene " & _
                   "un valor no numérico.", _
                   vbExclamation, "Validación"

            Exit Function

        End If

        If Abs(CDbl(wsRes.Cells(filaSiguiente, "K").Value) - saldoFinal) > 0.005 Then

            MsgBox "El saldo inicial existente no coincide con el saldo final." & _
                   vbCrLf & vbCrLf & _
                   "Saldo final actual: L " & Format(saldoFinal, "#,##0.00") & _
                   vbCrLf & _
                   "Saldo siguiente: L " & _
                   Format(CDbl(wsRes.Cells(filaSiguiente, "K").Value), "#,##0.00"), _
                   vbExclamation, "Conflicto de saldo"

            Exit Function

        End If

    End If

    ValidarSaldoSiguienteDia = True

End Function


'============================================================
' 4. REGISTRAR HISTORIAL DE CIERRES
'
' CREA AUTOMÁTICAMENTE LA HOJA SI NO EXISTE.
'
' A = ID_Cierre
' B = Fecha_Cierre
' C = Fecha_Hora
' D = Saldo_Inicial
' E = Saldo_Final
' F = Estado
'============================================================

Private Function RegistrarHistorialCierre( _
    ByVal fecha As Date, _
    ByVal saldoInicial As Double, _
    ByVal saldoFinal As Double) As Boolean

    Dim ws As Worksheet

    Dim ultima As Long
    Dim nuevaFila As Long

    Dim idCierre As String

    On Error GoTo ErrorHistorial

    Set ws = ObtenerHoja(NOMBRE_HISTORIAL)

    '--------------------------------------------------------
    ' CREAR HOJA SI NO EXISTE
    '--------------------------------------------------------

    If ws Is Nothing Then

        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))

        ws.Name = NOMBRE_HISTORIAL

    End If

    '--------------------------------------------------------
    ' CREAR ENCABEZADOS
    '--------------------------------------------------------

    If Trim(CStr(ws.Cells(1, "A").Value)) = "" Then

        ws.Cells(1, "A").Value = "ID_Cierre"
        ws.Cells(1, "B").Value = "Fecha_Cierre"
        ws.Cells(1, "C").Value = "Fecha_Hora"
        ws.Cells(1, "D").Value = "Saldo_Inicial"
        ws.Cells(1, "E").Value = "Saldo_Final"
        ws.Cells(1, "F").Value = "Estado"

        With ws.Range("A1:F1")

            .Font.Bold = True
            .Font.color = vbWhite
            .Interior.color = RGB(46, 85, 132)

        End With

    End If

    '--------------------------------------------------------
    ' PREVENIR REGISTROS DUPLICADOS
    '--------------------------------------------------------

    If CierreRegistrado(fecha) Then

        RegistrarHistorialCierre = False

        Exit Function

    End If

    '--------------------------------------------------------
    ' IDENTIFICAR NUEVO REGISTRO
    '--------------------------------------------------------

    ultima = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    nuevaFila = Application.Max(ultima + 1, 2)

    idCierre = "CIERRE-" & Format(nuevaFila - 1, "000000")

    '--------------------------------------------------------
    ' GUARDAR INFORMACIÓN
    '--------------------------------------------------------

    With ws

        .Cells(nuevaFila, "A").Value = idCierre

        .Cells(nuevaFila, "B").Value = fecha
        .Cells(nuevaFila, "B").NumberFormat = "dd/mm/yyyy"

        .Cells(nuevaFila, "C").Value = Now
        .Cells(nuevaFila, "C").NumberFormat = "dd/mm/yyyy hh:mm:ss"

        .Cells(nuevaFila, "D").Value = saldoInicial
        .Cells(nuevaFila, "E").Value = saldoFinal

        .Cells(nuevaFila, "D").NumberFormat = "#,##0.00"
        .Cells(nuevaFila, "E").NumberFormat = "#,##0.00"

        .Cells(nuevaFila, "F").Value = "CERRADO"

        .Columns("A:F").AutoFit

    End With

    RegistrarHistorialCierre = True

    Exit Function


ErrorHistorial:

    RegistrarHistorialCierre = False

End Function


'============================================================
' 5. COMPROBAR SI YA EXISTE UN CIERRE
'============================================================

Private Function CierreRegistrado( _
    ByVal fecha As Date) As Boolean

    Dim ws As Worksheet

    Dim ultima As Long
    Dim i As Long

    Dim fechaFila As Date

    CierreRegistrado = False

    Set ws = ObtenerHoja(NOMBRE_HISTORIAL)

    If ws Is Nothing Then Exit Function

    ultima = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    If ultima < 2 Then Exit Function

    For i = 2 To ultima

        If IntentarFechaDMY(ws.Cells(i, "B").Value, fechaFila) Then

            If CLng(fechaFila) = CLng(fecha) Then

                CierreRegistrado = True

                Exit Function

            End If

        End If

    Next i

End Function


'============================================================
' 6. INSERTAR DIVISOR
'
' Compatible con los divisores anteriores.
'
' Nuevo marcador:
'   CIERRE
'
' Fondo negro y texto negro.
'============================================================

Private Sub PonerDivisor(ByVal ws As Worksheet)

    Dim ultimaFila As Long
    Dim ultimaCol As Long

    Dim filaDivisor As Long

    If ws Is Nothing Then Exit Sub

    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If ultimaFila < 2 Then Exit Sub

    If EsDivisor(ws, ultimaFila) Then Exit Sub

    filaDivisor = ultimaFila + 1

    ultimaCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    If ultimaCol < 1 Then ultimaCol = 1

    '--------------------------------------------------------
    ' FORMATO DEL DIVISOR
    '--------------------------------------------------------

    With ws.Range(ws.Cells(filaDivisor, 1), _
                  ws.Cells(filaDivisor, ultimaCol))

        .Interior.color = vbBlack
        .Font.color = vbBlack

    End With

    '--------------------------------------------------------
    ' MARCADOR DE CIERRE
    '--------------------------------------------------------

    With ws.Cells(filaDivisor, "A")

        .NumberFormat = "@"
        .Value = MARCADOR_CIERRE
        .Interior.color = vbBlack
        .Font.color = vbBlack

    End With

End Sub


'============================================================
' 7. IDENTIFICAR DIVISOR
'
' Reconoce:
'   A) Marcador CIERRE.
'   B) Divisores antiguos con fondo negro.
'============================================================

Private Function EsDivisor( _
    ByVal ws As Worksheet, _
    ByVal fila As Long) As Boolean

    Dim valor As String

    If ws Is Nothing Then Exit Function

    valor = UCase(Trim(CStr(ws.Cells(fila, "A").Value)))

    If valor = MARCADOR_CIERRE Then

        EsDivisor = True

        Exit Function

    End If

    If ws.Cells(fila, "A").Interior.color = vbBlack Then

        EsDivisor = True

        Exit Function

    End If

    EsDivisor = False

End Function


'============================================================
' 8. OBTENER HOJA POR NOMBRE
'============================================================

Private Function ObtenerHoja( _
    ByVal nombreHoja As String) As Worksheet

    On Error Resume Next

    Set ObtenerHoja = ThisWorkbook.Worksheets(nombreHoja)

    On Error GoTo 0

End Function


'============================================================
' 9. CONVERTIR VALOR A NÚMERO
'============================================================

Private Function ValorNumerico( _
    ByVal valor As Variant) As Double

    If IsError(valor) Or IsNull(valor) Or IsEmpty(valor) Then

        ValorNumerico = 0

    ElseIf IsNumeric(valor) Then

        ValorNumerico = CDbl(valor)

    Else

        ValorNumerico = 0

    End If

End Function


'============================================================
' 10. INTERPRETACIÓN DE FECHAS DÍA/MES/AÑO
'
' Admite:
'   12/11/2026
'   12-11-2026
'   Fechas reales de Excel
'
' No depende de la configuración regional de Windows
' para fechas almacenadas como texto.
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

    '--------------------------------------------------------
    ' FECHA REAL ALMACENADA POR EXCEL
    '--------------------------------------------------------

    If VarType(valor) <> vbString Then

        If IsNumeric(valor) Then

            If CDbl(valor) > 0 Then

                fechaResultado = DateValue(CDate(CDbl(valor)))

                IntentarFechaDMY = True

                Exit Function

            End If

        End If

    End If

    '--------------------------------------------------------
    ' FECHA ALMACENADA COMO TEXTO
    '--------------------------------------------------------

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

    '--------------------------------------------------------
    ' VALIDAR FECHA REAL
    '--------------------------------------------------------

    If Day(fechaTemporal) <> dia Then Exit Function

    If Month(fechaTemporal) <> mes Then Exit Function

    If Year(fechaTemporal) <> anio Then Exit Function

    fechaResultado = fechaTemporal

    IntentarFechaDMY = True

    Exit Function


FechaInvalida:

    IntentarFechaDMY = False

End Function


