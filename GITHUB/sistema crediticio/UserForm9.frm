VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm9 
   Caption         =   "UserForm9"
   ClientHeight    =   4995
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12750
   OleObjectBlob   =   "UserForm9.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm9"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnCalcular_Click()
    Dim wsFechas As Worksheet
    Dim fechaInicio As Date, fechaFinal As Date
    Dim ultimaFila As Long, i As Long, g As Long, r As Long
    Dim filaInicio As Long
    Dim capitalRecaudado As Double
    Dim valorFecha As Variant
    Dim valorAbono As Variant
    Dim nombreCliente As String
    
    ' Validaciones
    If Trim(txtFechaInicio.Value) = "" Or Trim(txtFechaFinal.Value) = "" Then
        MsgBox "Por favor, ingrese tanto la Fecha de Inicio como la Fecha Final.", vbExclamation
        Exit Sub
    End If
    
    ' Convertir fechas (formato dd/mm/yyyy)
    On Error GoTo ErrorFecha
    fechaInicio = CDate(txtFechaInicio.Value)
    fechaFinal = CDate(txtFechaFinal.Value)
    On Error GoTo 0
    
    If fechaInicio > fechaFinal Then
        MsgBox "La Fecha de Inicio no puede ser mayor que la Fecha Final.", vbExclamation
        Exit Sub
    End If
    
    Set wsFechas = ObtenerHojaSegura("fechas")
    If wsFechas Is Nothing Then
        MsgBox "Error: No se encontró la hoja 'fechas'.", vbCritical
        Exit Sub
    End If
    
    ultimaFila = wsFechas.Cells(wsFechas.Rows.Count, "A").End(xlUp).Row
    capitalRecaudado = 0
    
    ' Recorrer toda la hoja "fechas"
    For i = 2 To ultimaFila
        If Trim(wsFechas.Cells(i, 1).Value) <> "" Then
            nombreCliente = wsFechas.Cells(i, 1).Value
            filaInicio = i
            
            ' Buscar dentro del bloque del cliente (11 filas)
            For g = 0 To 19                  ' 20 grupos de columnas
                For r = filaInicio To filaInicio + 10
                    
                    valorFecha = wsFechas.Cells(r, 3 + g * 3).Value     ' Columna de Fecha
                    valorAbono = wsFechas.Cells(r, 4 + g * 3).Value     ' Columna de Abono
                    
                    If IsDate(valorFecha) And IsNumeric(valorAbono) Then
                        If valorFecha >= fechaInicio And valorFecha <= fechaFinal Then
                            capitalRecaudado = capitalRecaudado + CDbl(valorAbono)
                        End If
                    End If
                    
                Next r
            Next g
            
            ' Saltar al siguiente cliente (evitar procesar las 11 filas repetidas)
            i = filaInicio + 10
        End If
    Next i
    
    ' Mostrar resultado
    txtCapitalRecaudado.Value = Format(capitalRecaudado, "#,##0.00") & " L"
    
    MsgBox "Cálculo completado exitosamente." & vbCrLf & _
           "Período: " & Format(fechaInicio, "dd/mm/yyyy") & " al " & Format(fechaFinal, "dd/mm/yyyy") & vbCrLf & _
           "Capital Recaudado: L " & Format(capitalRecaudado, "#,##0.00"), vbInformation, "Reporte de Recaudación"
    
    Exit Sub
    
ErrorFecha:
    MsgBox "Formato de fecha incorrecto. Use el formato: dd/mm/yyyy", vbExclamation
End Sub

' =========================
' LIMPIAR
' =========================
Private Sub btnLimpiar_Click()
    txtFechaInicio.Value = ""
    txtFechaFinal.Value = ""
    txtCapitalRecaudado.Value = ""
    txtFechaInicio.SetFocus
End Sub

' =========================
' FUNCIONES AUXILIARES (necesarias)
' =========================
Private Function ObtenerHojaSegura(ByVal nombreBuscado As String) As Worksheet
    Dim ws As Worksheet
    Dim nb As String, nr As String
    nb = QuitarTildes(LCase(Trim(nombreBuscado)))
    For Each ws In ThisWorkbook.Sheets
        nr = QuitarTildes(LCase(Trim(ws.Name)))
        If nr = nb Then
            Set ObtenerHojaSegura = ws
            Exit Function
        End If
    Next ws
End Function

Private Function QuitarTildes(ByVal texto As String) As String
    texto = Replace(texto, "á", "a")
    texto = Replace(texto, "é", "e")
    texto = Replace(texto, "í", "i")
    texto = Replace(texto, "ó", "o")
    texto = Replace(texto, "ú", "u")
    QuitarTildes = texto
End Function

Private Sub UserForm_Click()
End Sub

