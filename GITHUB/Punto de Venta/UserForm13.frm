VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm13 
   Caption         =   "DEPURACIÓN"
   ClientHeight    =   7935
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   16005
   OleObjectBlob   =   "UserForm13.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm13"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' USERFORM13 - DEPURACIÓN / ARCHIVADO DE DETALLE VENTAS
' Copia a Historico Detalle y luego elimina de Detalle Ventas
'============================================================

Private Sub UserForm_Initialize()
    Call ConfigurarListBox
    
    ' Por defecto: hace 3 meses
    Me.txtFechaCorte.Value = Format(DateAdd("m", -3, Date), "dd/mm/yyyy")
    Me.lblInfo.Caption = "Se archivarán los registros de Detalle Ventas con fecha ANTERIOR a la fecha de corte." & vbCrLf & _
                         "Luego se eliminarán de Detalle Ventas. Las hojas Ventas y Resumen Diario NO se modifican."
    
    Me.lstVistaPrevia.Clear
    Me.txtFechaCorte.SetFocus
End Sub

Private Sub ConfigurarListBox()
    With Me.lstVistaPrevia
        .Clear
        .ColumnCount = 5
        .ColumnWidths = "80;70;140;50;70"
        .ColumnHeads = False
    End With
End Sub

'------------------------------------------------------------
' Vista previa
'------------------------------------------------------------
Private Sub btnVistaPrevia_Click()
    Dim fechaCorte As Date
    Dim total As Long
    
    If Not ValidarFechaCorte(fechaCorte) Then Exit Sub
    
    total = ContarRegistrosAArchivar(fechaCorte)
    Call CargarVistaPreviaArchivo(fechaCorte, Me.lstVistaPrevia)
    
    If total = 0 Then
        MsgBox "No hay registros anteriores a " & Format(fechaCorte, "dd/mm/yyyy") & " para archivar.", _
               vbInformation, "Sin datos"
        Me.lblInfo.Caption = "No hay registros a archivar con la fecha de corte indicada."
    Else
        Me.lblInfo.Caption = "Registros a archivar: " & total & vbCrLf & _
                             "(La vista previa muestra como máximo 500 filas)"
        MsgBox "Se encontraron " & total & " registro(s) anteriores a " & Format(fechaCorte, "dd/mm/yyyy") & "." & vbCrLf & vbCrLf & _
               "Revise la vista previa y, si está de acuerdo, pulse «Ejecutar depuración».", _
               vbInformation, "Vista previa"
    End If
End Sub

'------------------------------------------------------------
' Ejecutar depuración
'------------------------------------------------------------
Private Sub btnDepurar_Click()
    Dim fechaCorte As Date
    Dim total As Long
    Dim mensaje As String
    Dim resultado As Boolean
    
    If Not ValidarFechaCorte(fechaCorte) Then Exit Sub
    
    total = ContarRegistrosAArchivar(fechaCorte)
    
    If total = 0 Then
        MsgBox "No hay registros anteriores a " & Format(fechaCorte, "dd/mm/yyyy") & " para archivar.", _
               vbInformation, "Sin datos"
        Exit Sub
    End If
    
    mensaje = "ATENCIÓN: Esta operación es irreversible sobre Detalle Ventas." & vbCrLf & vbCrLf & _
              "Fecha de corte: " & Format(fechaCorte, "dd/mm/yyyy") & vbCrLf & _
              "Registros a archivar: " & total & vbCrLf & vbCrLf & _
              "Se copiarán a «Historico Detalle» y luego se eliminarán de «Detalle Ventas»." & vbCrLf & _
              "Las hojas Ventas y Resumen Diario NO se modifican." & vbCrLf & vbCrLf & _
              "¿Desea continuar?"
    
    If MsgBox(mensaje, vbYesNo + vbExclamation, "Confirmar depuración") = vbNo Then Exit Sub
    
    If MsgBox("Confirme de nuevo: se archivarán " & total & " registro(s)." & vbCrLf & _
              "¿Ejecutar ahora?", vbYesNo + vbQuestion, "Confirmación final") = vbNo Then Exit Sub
    
    resultado = EjecutarDepuracionDetalle(fechaCorte)
    
    If resultado Then
        MsgBox "Depuración completada correctamente." & vbCrLf & vbCrLf & _
               "Registros archivados en «Historico Detalle»: " & total & vbCrLf & _
               "Esos registros ya no están en «Detalle Ventas».", _
               vbInformation, "Éxito"
        
        Me.lstVistaPrevia.Clear
        Me.lblInfo.Caption = "Última depuración: " & total & " registro(s) archivados (corte: " & _
                             Format(fechaCorte, "dd/mm/yyyy") & ")."
    Else
        MsgBox "La depuración no se completó. Revise los mensajes anteriores.", vbExclamation, "No completado"
    End If
End Sub

'------------------------------------------------------------
' Validar fecha de corte
'------------------------------------------------------------
Private Function ValidarFechaCorte(ByRef fechaCorte As Date) As Boolean
    If Trim(Me.txtFechaCorte.Value) = "" Then
        MsgBox "Debe indicar la fecha de corte.", vbExclamation, "Validación"
        Me.txtFechaCorte.SetFocus
        ValidarFechaCorte = False
        Exit Function
    End If
    
    If Not IsDate(Me.txtFechaCorte.Value) Then
        MsgBox "La fecha de corte no es válida. Use el formato dd/mm/aaaa.", vbExclamation, "Fecha inválida"
        Me.txtFechaCorte.SetFocus
        ValidarFechaCorte = False
        Exit Function
    End If
    
    fechaCorte = CDate(Me.txtFechaCorte.Value)
    
    If fechaCorte > Date Then
        MsgBox "La fecha de corte no puede ser futura.", vbExclamation, "Validación"
        Me.txtFechaCorte.SetFocus
        ValidarFechaCorte = False
        Exit Function
    End If
    
    ValidarFechaCorte = True
End Function

'------------------------------------------------------------
' Cerrar
'------------------------------------------------------------
Private Sub btnCerrar_Click()
    Unload Me
End Sub

