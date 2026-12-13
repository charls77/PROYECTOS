VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm10 
   Caption         =   "UserForm10"
   ClientHeight    =   9450.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10830
   OleObjectBlob   =   "UserForm10.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnMostrar_Click()
    On Error GoTo ErrorHandler
    Dim ws As Worksheet
    
    Set ws = ObtenerHojaSegura("Préstamos")
    If ws Is Nothing Then
        MsgBox "Error: hoja 'Préstamos' no encontrada", vbCritical
        Exit Sub
    End If
    
    txtPrestamosActivos.Value = ws.Range("A1").Value
    txtCapitalInvertido.Value = FormatLempiras(ws.Range("C1").Value)
    txtCapitalConGanancias.Value = FormatLempiras(ws.Range("D1").Value)
    txtTotalGanancia.Value = FormatLempiras(ws.Range("F1").Value)
    txtPendienteCobrar.Value = FormatLempiras(ws.Range("N1").Value)
    txtDineroRecuperado.Value = FormatLempiras(ws.Range("U1").Value)
    txtCapitalRecuperado.Value = FormatLempiras(ws.Range("V1").Value)
    txtInteresesCobrados.Value = FormatLempiras(ws.Range("W1").Value)
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub

' =========================
' FUNCIONES AUXILIARES (PUBLIC para ser visibles desde cualquier módulo)
' =========================

Public Function FormatLempiras(ByVal valor As Variant) As String
    If IsEmpty(valor) Or Not IsNumeric(valor) Then
        FormatLempiras = "L 0"
    Else
        FormatLempiras = "L " & Format(valor, "#,##0")
    End If
End Function

Public Function ObtenerHojaSegura(ByVal nombreBuscado As String) As Worksheet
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

Public Function QuitarTildes(ByVal texto As String) As String
    texto = Replace(texto, "á", "a")
    texto = Replace(texto, "é", "e")
    texto = Replace(texto, "í", "i")
    texto = Replace(texto, "ó", "o")
    texto = Replace(texto, "ú", "u")
    QuitarTildes = texto
End Function

Private Sub UserForm_Click()
End Sub
