Attribute VB_Name = "modFechaOperativa"

Option Explicit

' ============================================================
' MODULO: modFechaOperativa  (MODULO ESTANDAR)
' Permite registrar operaciones con una fecha distinta a la de hoy
' (carga de movimientos atrasados) y volver luego al modo normal.
' El estado vive solo en memoria: al cerrar el libro o reiniciar
' el proyecto VBA siempre se vuelve a la fecha real.
' ============================================================

' Primer dia de la carga atrasada.
Private Const FECHA_INICIO_CARGA As Date = #10/27/2026#

Private mFechaManualActiva As Boolean
Private mFechaManual As Date

' Fecha que deben usar todos los registros operativos.
Public Function FechaOperativa() As Date
    If mFechaManualActiva Then
        FechaOperativa = mFechaManual
    Else
        FechaOperativa = Date
    End If
End Function

Public Function FechaManualActiva() As Boolean
    FechaManualActiva = mFechaManualActiva
End Function

' --- Macro del boton "Activar fecha manual" ---
Public Sub ActivarFechaManual()
    Dim texto As String
    Dim partes() As String
    Dim f As Date
    Dim ultimoCierre As Date
    Dim pendiente As Date
    Dim sugerida As Date
    Dim faltantes As String

    faltantes = HojasFaltantes()
    If Len(faltantes) > 0 Then
        MsgBox "No se encontraron estas hojas:" & vbCrLf & faltantes & vbCrLf & vbCrLf & _
               "Sin ellas no se puede validar el cierre de caja. " & _
               "Revise los nombres en el modulo modFechaOperativa.", _
               vbCritical, "Fecha manual"
        Exit Sub
    End If

    ultimoCierre = UltimaFechaCerrada()
    If ultimoCierre > 0 Then sugerida = ultimoCierre + 1 Else sugerida = FECHA_INICIO_CARGA
    If mFechaManualActiva Then sugerida = mFechaManual

    texto = InputBox("Escriba la fecha de las operaciones (dd/mm/aaaa)." & vbCrLf & vbCrLf & _
                     "No se puede pasar al dia siguiente sin cerrar la caja del anterior.", _
                     "Registro con fecha manual", Format$(sugerida, "dd/mm/yyyy"))
    texto = Trim$(texto)
    If Len(texto) = 0 Then Exit Sub

    partes = Split(texto, "/")
    If UBound(partes) <> 2 Then GoTo FechaInvalida
    If Not (IsNumeric(partes(0)) And IsNumeric(partes(1)) And IsNumeric(partes(2))) Then GoTo FechaInvalida

    On Error GoTo FechaInvalida
    f = DateSerial(CInt(partes(2)), CInt(partes(1)), CInt(partes(0)))
    On Error GoTo 0

    If Day(f) <> CInt(partes(0)) Or Month(f) <> CInt(partes(1)) Then GoTo FechaInvalida

    If f > Date Then
        MsgBox "La fecha no puede ser posterior a hoy.", vbExclamation, "Fecha manual"
        Exit Sub
    End If

    If f < FECHA_INICIO_CARGA Then
        MsgBox "La carga comienza el " & Format$(FECHA_INICIO_CARGA, "dd/mm/yyyy") & _
               ". No se permiten fechas anteriores.", vbExclamation, "Fecha manual"
        Exit Sub
    End If

    ' No permitir dias cuya caja ya fue cerrada.
    If ultimoCierre > 0 And f <= ultimoCierre Then
        MsgBox "La caja del " & Format$(ultimoCierre, "dd/mm/yyyy") & " ya esta cerrada." & vbCrLf & _
               "Elija una fecha posterior al ultimo cierre.", vbExclamation, "Fecha manual"
        Exit Sub
    End If

    ' Condicion: no se avanza si hay un dia con movimientos sin cierre de caja.
    pendiente = UltimaFechaMovimiento()
    If pendiente > ultimoCierre And f <> pendiente Then
        MsgBox "El dia " & Format$(pendiente, "dd/mm/yyyy") & " tiene movimientos y su caja NO esta cerrada." & _
               vbCrLf & vbCrLf & "Haga primero el cierre de caja de ese dia; despues podra activar otra fecha.", _
               vbExclamation, "Cierre de caja pendiente"
        Exit Sub
    End If

    mFechaManual = f
    mFechaManualActiva = True
    ActualizarAvisoFecha

    MsgBox "Fecha manual ACTIVA: " & Format$(f, "dd/mm/yyyy") & vbCrLf & vbCrLf & _
           "Todo lo que registre usara esta fecha." & vbCrLf & _
           "Al terminar use el boton 'Volver a fecha normal'.", _
           vbInformation, "Fecha manual"
    Exit Sub

FechaInvalida:
    MsgBox "Fecha no valida. Use el formato dd/mm/aaaa.", vbExclamation, "Fecha manual"
End Sub

' --- Macro del boton "Volver a fecha normal" ---
Public Sub DesactivarFechaManual()
    Dim estabaActiva As Boolean
    Dim pendiente As Date
    estabaActiva = mFechaManualActiva

    If estabaActiva Then
        pendiente = UltimaFechaMovimiento()
        If pendiente > UltimaFechaCerrada() Then
            MsgBox "El dia " & Format$(pendiente, "dd/mm/yyyy") & " tiene movimientos y su caja NO esta cerrada." & _
                   vbCrLf & vbCrLf & "Haga primero el cierre de caja; despues podra volver a la fecha normal.", _
                   vbExclamation, "Cierre de caja pendiente"
            Exit Sub
        End If
    End If

    RestablecerFechaOperativa
    If estabaActiva Then
        MsgBox "Modo normal. Las operaciones se registraran con la fecha de hoy (" & _
               Format$(Date, "dd/mm/yyyy") & ").", vbInformation, "Fecha manual"
    Else
        MsgBox "La fecha manual no estaba activa.", vbInformation, "Fecha manual"
    End If
End Sub

' Restablece sin mensajes (se usa tambien al cerrar el libro).
Public Sub RestablecerFechaOperativa()
    mFechaManualActiva = False
    mFechaManual = 0
    Application.StatusBar = False
End Sub

' Muestra la fecha operativa en la etiqueta de un formulario;
' en modo manual la pone en rojo para que no pase desapercibida.
Public Sub MostrarFechaEnEtiqueta(ByVal lbl As Object)
    If mFechaManualActiva Then
        lbl.Caption = Format$(FechaOperativa(), "dd/mm/yyyy") & " (MANUAL)"
        lbl.ForeColor = vbRed
    Else
        lbl.Caption = Format$(FechaOperativa(), "dd/mm/yyyy")
        lbl.ForeColor = vbButtonText
    End If
End Sub

Private Sub ActualizarAvisoFecha()
    If mFechaManualActiva Then
        Application.StatusBar = "FECHA MANUAL ACTIVA: " & Format$(mFechaManual, "dd/mm/yyyy") & _
                                " - use 'Volver a fecha normal' al terminar"
    Else
        Application.StatusBar = False
    End If
End Sub

' Devuelve los nombres de las hojas requeridas que no existen.
Private Function HojasFaltantes() As String
    Dim hojas As Variant
    Dim k As Long
    Dim ws As Worksheet

    hojas = Array("Historial Cierres", "Caja Diaria", "Ventas", "Egresos", "Depositos", "Pagos Personal")

    For k = LBound(hojas) To UBound(hojas)
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(hojas(k)))
        On Error GoTo 0
        If ws Is Nothing Then HojasFaltantes = HojasFaltantes & " - " & CStr(hojas(k)) & vbCrLf
    Next k
End Function

' CORREGIDO: usa variable local maxF (antes se llamaba a si misma).
Private Function UltimaFechaCerrada() As Date
    Dim ws As Worksheet
    Dim i As Long, ult As Long
    Dim f As Date, maxF As Date

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Historial Cierres")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function

    ult = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For i = 2 To ult
        If IsDate(ws.Cells(i, "B").Value) Then
            f = DateValue(CDate(ws.Cells(i, "B").Value))
            If f > maxF Then maxF = f
        End If
    Next i

    UltimaFechaCerrada = maxF
End Function

' Fecha mas reciente con movimientos en cualquier hoja operativa.
' CORREGIDO: usa variable local maxF (antes se llamaba a si misma).
Private Function UltimaFechaMovimiento() As Date
    Dim hojas As Variant, cols As Variant
    Dim k As Long, i As Long, ult As Long
    Dim ws As Worksheet
    Dim f As Date, maxF As Date

    hojas = Array("Caja Diaria", "Ventas", "Egresos", "Depositos", "Pagos Personal")
    cols = Array("A", "B", "B", "B", "B")

    For k = LBound(hojas) To UBound(hojas)
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(hojas(k)))
        On Error GoTo 0
        If Not ws Is Nothing Then
            ult = ws.Cells(ws.Rows.Count, CStr(cols(k))).End(xlUp).Row
            For i = 2 To ult
                If IsDate(ws.Cells(i, CStr(cols(k))).Value) Then
                    f = DateValue(CDate(ws.Cells(i, CStr(cols(k))).Value))
                    If f > maxF Then maxF = f
                End If
            Next i
        End If
    Next k

    UltimaFechaMovimiento = maxF
End Function


