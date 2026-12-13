Attribute VB_Name = "modResumen"
Public Sub SincronizarSaldosResumenDiario(ByVal fecha As Date)

    Dim wsCaja As Worksheet
    Dim wsRes As Worksheet

    Dim ultimaCaja As Long
    Dim ultimaResumen As Long

    Dim filaCaja As Long
    Dim filaResumen As Long

    Dim i As Long
    Dim col As Variant

    Dim saldoInicial As Double
    Dim saldoFinal As Double

    Dim fechaFila As Date
    Dim formatoNumero As String

    On Error GoTo ManejarError

    Set wsCaja = ThisWorkbook.Worksheets("Caja Diaria")
    Set wsRes = ThisWorkbook.Worksheets("Resumen Diario")

    '====================================================
    ' 1. BUSCAR FECHA EN CAJA DIARIA
    '====================================================

    ultimaCaja = wsCaja.Cells(wsCaja.Rows.Count, "A").End(xlUp).Row

    filaCaja = 0

    For i = 2 To ultimaCaja

        ' Ignorar divisores y filas sin fecha.
        If IsDate(wsCaja.Cells(i, "A").Value) Then

            fechaFila = CDate(wsCaja.Cells(i, "A").Value)

            If CLng(fechaFila) = CLng(fecha) Then

                filaCaja = i

            End If

        End If

    Next i

    ' Si no hay registro de caja, no hay saldos que sincronizar.
    If filaCaja = 0 Then Exit Sub

    '====================================================
    ' 2. OBTENER SALDOS DE CAJA DIARIA
    '====================================================

    saldoInicial = 0
    saldoFinal = 0

    If IsNumeric(wsCaja.Cells(filaCaja, "B").Value) Then

        saldoInicial = CDbl(wsCaja.Cells(filaCaja, "B").Value)

    End If

    If IsNumeric(wsCaja.Cells(filaCaja, "F").Value) Then

        saldoFinal = CDbl(wsCaja.Cells(filaCaja, "F").Value)

    End If

    formatoNumero = wsCaja.Cells(filaCaja, "F").NumberFormat

    If formatoNumero = "General" Or formatoNumero = "" Then

        formatoNumero = "#,##0.00"

    End If

    '====================================================
    ' 3. BUSCAR FECHA EN RESUMEN DIARIO
    '====================================================

    ultimaResumen = wsRes.Cells(wsRes.Rows.Count, "A").End(xlUp).Row

    filaResumen = 0

    For i = 2 To ultimaResumen

        If IsDate(wsRes.Cells(i, "A").Value) Then

            fechaFila = CDate(wsRes.Cells(i, "A").Value)

            If CLng(fechaFila) = CLng(fecha) Then

                filaResumen = i
                Exit For

            End If

        End If

    Next i

    '====================================================
    ' 4. CREAR O UTILIZAR FILA DEL DÍA
    '====================================================

    If filaResumen = 0 Then

        ' La siguiente fila puede contener el saldo inicial
        ' preparado previamente por CierreDeCaja.
        filaResumen = Application.Max(ultimaResumen + 1, 2)

        wsRes.Cells(filaResumen, "A").NumberFormat = "dd/mm/yyyy"
        wsRes.Cells(filaResumen, "A").Value = fecha

        ' Inicializar únicamente celdas vacías.
        ' No sobrescribir el saldo inicial previamente guardado.
        For Each col In Array( _
            "B", "C", "D", "E", "F", _
            "H", "I", "J", "M", "N", _
            "O", "P", "Q")

            If Len(Trim(CStr(wsRes.Cells(filaResumen, CStr(col)).Value))) = 0 Then

                wsRes.Cells(filaResumen, CStr(col)).Value = 0

            End If

        Next col

    End If

    '====================================================
    ' 5. ACTUALIZAR SALDOS
    '====================================================

    With wsRes

        .Cells(filaResumen, "K").NumberFormat = formatoNumero
        .Cells(filaResumen, "K").Value = saldoInicial

        .Cells(filaResumen, "L").NumberFormat = formatoNumero
        .Cells(filaResumen, "L").Value = saldoFinal

    End With

    Exit Sub

ManejarError:

    MsgBox "Error al sincronizar los saldos de Resumen Diario." & _
           vbCrLf & vbCrLf & _
           "Fecha: " & Format(fecha, "dd/mm/yyyy") & _
           vbCrLf & _
           "Descripción: " & Err.Description, _
           vbCritical, "Error de sincronización"

End Sub

