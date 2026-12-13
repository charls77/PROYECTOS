Attribute VB_Name = "ModInventario"

Option Explicit

'============================================================
' MODULO: modInventario
' Responsabilidad:
' Gestión de productos, existencias, estados, movimientos,
' máximas rebajas y alertas de inventario.
'
' ESTRUCTURA ACTUAL DE INVENTARIO:
' A = Producto
' B = Existencias
' F = Stock_Minimo
' H = Estado
' I = Max_Rebaja
'============================================================

Private Const HOJA_INVENTARIO As String = "Inventario"
Private Const COL_PRODUCTO As String = "A"
Private Const COL_EXISTENCIAS As String = "B"
Private Const COL_STOCK_MINIMO As String = "F"
Private Const COL_ESTADO As String = "H"
Private Const COL_MAX_REBAJA As String = "I"


'============================================================
' CONVERSION SEGURA DE VALORES NUMERICOS
'============================================================

Private Function NumeroSeguro(ByVal valor As Variant, _
                              Optional ByVal predeterminado As Double = 0) As Double

    Dim texto As String

    NumeroSeguro = predeterminado

    If IsError(valor) Or IsEmpty(valor) Then Exit Function

    If IsNumeric(valor) Then
        NumeroSeguro = CDbl(valor)
        Exit Function
    End If

    texto = Trim$(CStr(valor))

    ' Permite interpretar valores almacenados como texto:
    ' L 10, L10, etc.
    texto = Replace(texto, "L", "", 1, -1, vbTextCompare)
    texto = Replace(texto, " ", "")

    If IsNumeric(texto) Then
        NumeroSeguro = CDbl(texto)
    End If

End Function


'============================================================
' VERIFICAR EXISTENCIA DE PRODUCTO
'============================================================

Public Function ProductoExiste(ByVal descripcion As String) As Boolean

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long

    Set ws = ThisWorkbook.Worksheets(HOJA_INVENTARIO)

    ultimaFila = ws.Cells(ws.Rows.Count, COL_PRODUCTO).End(xlUp).Row

    If ultimaFila < 2 Then
        ProductoExiste = False
        Exit Function
    End If

    For i = 2 To ultimaFila

        If StrComp(Trim$(CStr(ws.Cells(i, COL_PRODUCTO).Value)), _
                   Trim$(descripcion), vbTextCompare) = 0 Then

            ProductoExiste = True
            Exit Function

        End If

    Next i

    ProductoExiste = False

End Function


'============================================================
' OBTENER ESTADO DEL PRODUCTO
'============================================================

Public Function ObtenerEstadoProducto(ByVal existencias As Long, _
                                      ByVal stockMinimo As Long) As String

    If existencias <= 0 Then

        ObtenerEstadoProducto = "AGOTADO"

    ElseIf existencias <= stockMinimo Then

        ObtenerEstadoProducto = "STOCK BAJO"

    Else

        ObtenerEstadoProducto = "ACTIVO"

    End If

End Function


'============================================================
' SIGUIENTE FILA DISPONIBLE
'============================================================

Public Function SiguienteFilaDisponible(ByVal nombreHoja As String, _
                                        ByVal columna As String) As Long

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets(nombreHoja)

    SiguienteFilaDisponible = _
        ws.Cells(ws.Rows.Count, columna).End(xlUp).Row + 1

End Function


'============================================================
' REGISTRAR MOVIMIENTO DE INVENTARIO
'============================================================

Public Sub RegistrarMovimientoInventario( _
    ByVal descripcion As String, _
    ByVal tipoMovimiento As String, _
    ByVal cantidadEntrada As Long, _
    ByVal cantidadSalida As Long, _
    ByVal existenciaAnterior As Long, _
    ByVal existenciaNueva As Long, _
    ByVal motivo As String, _
    Optional ByVal numeroReferencia As String = "")

    Dim ws As Worksheet
    Dim fila As Long
    Dim UsuarioActual As String

    On Error Resume Next
    UsuarioActual = Environ$("USERNAME")
    On Error GoTo 0

    If UsuarioActual = "" Then UsuarioActual = "SISTEMA"

    Set ws = ThisWorkbook.Worksheets("Movimientos Inventario")

    fila = SiguienteFilaDisponible("Movimientos Inventario", "A")

    With ws

        .Cells(fila, "A").Value = FechaOperativa()
        .Cells(fila, "B").Value = Time
        .Cells(fila, "C").Value = descripcion
        .Cells(fila, "D").Value = tipoMovimiento
        .Cells(fila, "E").Value = cantidadEntrada
        .Cells(fila, "F").Value = cantidadSalida
        .Cells(fila, "G").Value = existenciaAnterior
        .Cells(fila, "H").Value = existenciaNueva
        .Cells(fila, "I").Value = motivo
        .Cells(fila, "J").Value = UsuarioActual
        .Cells(fila, "K").Value = numeroReferencia

    End With

End Sub


'============================================================
' ACTUALIZAR ESTADO DE UN PRODUCTO
'============================================================

Public Sub ActualizarEstadoProducto(ByVal filaProducto As Long)

    Dim ws As Worksheet
    Dim existencias As Long
    Dim stockMinimo As Long

    Set ws = ThisWorkbook.Worksheets(HOJA_INVENTARIO)

    If filaProducto < 2 Then Exit Sub

    existencias = CLng(NumeroSeguro( _
        ws.Cells(filaProducto, COL_EXISTENCIAS).Value))

    stockMinimo = CLng(NumeroSeguro( _
        ws.Cells(filaProducto, COL_STOCK_MINIMO).Value))

    ws.Cells(filaProducto, COL_ESTADO).Value = _
        ObtenerEstadoProducto(existencias, stockMinimo)

End Sub


'============================================================
' OBTENER EXISTENCIAS DE UN PRODUCTO
'============================================================

Public Function ObtenerExistencias(ByVal descripcion As String) As Long

    Dim ws As Worksheet
    Dim fila As Long

    Set ws = ThisWorkbook.Worksheets(HOJA_INVENTARIO)

    fila = ObtenerFilaProducto(descripcion)

    If fila = 0 Then
        ObtenerExistencias = 0
        Exit Function
    End If

    ObtenerExistencias = CLng(NumeroSeguro( _
        ws.Cells(fila, COL_EXISTENCIAS).Value))

End Function


'============================================================
' OBTENER FILA DE UN PRODUCTO
'============================================================

Public Function ObtenerFilaProducto(ByVal descripcion As String) As Long

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long

    Set ws = ThisWorkbook.Worksheets(HOJA_INVENTARIO)

    ultimaFila = ws.Cells(ws.Rows.Count, COL_PRODUCTO).End(xlUp).Row

    If ultimaFila < 2 Then
        ObtenerFilaProducto = 0
        Exit Function
    End If

    For i = 2 To ultimaFila

        If StrComp(Trim$(CStr(ws.Cells(i, COL_PRODUCTO).Value)), _
                   Trim$(descripcion), vbTextCompare) = 0 Then

            ObtenerFilaProducto = i
            Exit Function

        End If

    Next i

    ObtenerFilaProducto = 0

End Function


'============================================================
' OBTENER MAXIMA REBAJA PERMITIDA POR PRODUCTO
'
' IMPORTANTE:
' La máxima rebaja se consulta en la columna I.
' No se debe utilizar la columna H porque contiene Estado.
'
' La cantidad comprada NO modifica el límite individual
' de rebaja configurado para el producto.
'============================================================

Public Function ObtenerMaxRebaja(ByVal descripcion As String) As Double

    Dim ws As Worksheet
    Dim fila As Long
    Dim valor As Double

    Set ws = ThisWorkbook.Worksheets(HOJA_INVENTARIO)

    fila = ObtenerFilaProducto(descripcion)

    If fila = 0 Then
        ObtenerMaxRebaja = 0
        Exit Function
    End If

    valor = NumeroSeguro(ws.Cells(fila, COL_MAX_REBAJA).Value)

    If valor < 0 Then valor = 0

    ObtenerMaxRebaja = valor

End Function


'============================================================
' ACTUALIZAR ESTADOS DE TODOS LOS PRODUCTOS
'============================================================

Public Sub ActualizarTodosLosEstados()

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim existencias As Long
    Dim stockMinimo As Long

    Set ws = ThisWorkbook.Worksheets(HOJA_INVENTARIO)

    ultimaFila = ws.Cells(ws.Rows.Count, COL_PRODUCTO).End(xlUp).Row

    If ultimaFila < 2 Then Exit Sub

    For i = 2 To ultimaFila

        If Trim$(CStr(ws.Cells(i, COL_PRODUCTO).Value)) <> "" Then

            existencias = CLng(NumeroSeguro( _
                ws.Cells(i, COL_EXISTENCIAS).Value))

            stockMinimo = CLng(NumeroSeguro( _
                ws.Cells(i, COL_STOCK_MINIMO).Value))

            ws.Cells(i, COL_ESTADO).Value = _
                ObtenerEstadoProducto(existencias, stockMinimo)

        End If

    Next i

End Sub


'============================================================
' CARGAR ALERTAS DE INVENTARIO EN UN LISTBOX
'
' Columna 0 = Producto
' Columna 1 = Existencias
' Columna 2 = Stock mínimo
' Columna 3 = Estado
'============================================================

Public Sub CargarAlertasInventario(ByRef lista As Object, _
                                   ByRef totalAlertas As Long)

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim estado As String

    lista.Clear
    totalAlertas = 0

    Set ws = ThisWorkbook.Worksheets(HOJA_INVENTARIO)

    ultimaFila = ws.Cells(ws.Rows.Count, COL_PRODUCTO).End(xlUp).Row

    If ultimaFila < 2 Then Exit Sub

    For i = 2 To ultimaFila

        If Trim$(CStr(ws.Cells(i, COL_PRODUCTO).Value)) <> "" Then

            estado = UCase$(Trim$( _
                CStr(ws.Cells(i, COL_ESTADO).Value)))

            If estado = "STOCK BAJO" Or estado = "AGOTADO" Then

                With lista

                    .AddItem

                    .List(.ListCount - 1, 0) = _
                        ws.Cells(i, COL_PRODUCTO).Value

                    .List(.ListCount - 1, 1) = _
                        ws.Cells(i, COL_EXISTENCIAS).Value

                    .List(.ListCount - 1, 2) = _
                        ws.Cells(i, COL_STOCK_MINIMO).Value

                    .List(.ListCount - 1, 3) = _
                        ws.Cells(i, COL_ESTADO).Value

                End With

                totalAlertas = totalAlertas + 1

            End If

        End If

    Next i

End Sub


'============================================================
' CONTAR ALERTAS DE INVENTARIO
'============================================================

Public Function ContarAlertasInventario() As Long

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim contador As Long
    Dim estado As String

    contador = 0

    Set ws = ThisWorkbook.Worksheets(HOJA_INVENTARIO)

    ultimaFila = ws.Cells(ws.Rows.Count, COL_PRODUCTO).End(xlUp).Row

    If ultimaFila < 2 Then
        ContarAlertasInventario = 0
        Exit Function
    End If

    For i = 2 To ultimaFila

        estado = UCase$(Trim$( _
            CStr(ws.Cells(i, COL_ESTADO).Value)))

        If estado = "STOCK BAJO" Or estado = "AGOTADO" Then

            contador = contador + 1

        End If

    Next i

    ContarAlertasInventario = contador

End Function


