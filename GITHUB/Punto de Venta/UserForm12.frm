VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm12 
   Caption         =   "ALERTAS DE INVENTARIO"
   ClientHeight    =   8220.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14835
   OleObjectBlob   =   "UserForm12.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm12"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM12 - ALERTAS DE INVENTARIO
'============================================================

Private Sub UserForm_Initialize()
    Call ConfigurarListBox
    Call ActualizarAlertas
End Sub

Private Sub ConfigurarListBox()
    With Me.lstAlertas
        .Clear
        .ColumnCount = 4
        .ColumnWidths = "160;80;90;90"
        .ColumnHeads = False
    End With
End Sub

'------------------------------------------------------------
' Actualizar lista de alertas
'------------------------------------------------------------
Private Sub ActualizarAlertas()
    Dim totalAlertas As Long
    
    ' Primero actualizamos todos los estados del inventario
    Call ActualizarTodosLosEstados
    
    ' Luego cargamos solo los que tienen problemas
    Call CargarAlertasInventario(Me.lstAlertas, totalAlertas)
    
    ' Actualizar etiqueta
    If totalAlertas = 0 Then
        Me.lblTotalAlertas.Caption = "Total de alertas: 0  –  Inventario en buen estado"
    ElseIf totalAlertas = 1 Then
        Me.lblTotalAlertas.Caption = "Total de alertas: 1  –  Se requiere atención"
    Else
        Me.lblTotalAlertas.Caption = "Total de alertas: " & totalAlertas & "  –  Se requiere atención"
    End If
End Sub

'------------------------------------------------------------
' Botón Actualizar
'------------------------------------------------------------
Private Sub btnActualizar_Click()
    Call ActualizarAlertas
    MsgBox "Lista de alertas actualizada.", vbInformation, "Inventario"
End Sub

'------------------------------------------------------------
' Botón Cerrar
'------------------------------------------------------------
Private Sub btnCerrar_Click()
    Unload Me
End Sub
