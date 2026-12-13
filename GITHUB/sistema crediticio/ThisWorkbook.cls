VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Workbook_Open()
    ' Asegurar que BD_Usuarios esté oculta al abrir
    On Error Resume Next
    ThisWorkbook.Sheets("BD_Usuarios").Visible = xlSheetVeryHidden
    On Error GoTo 0
    
    ' Mostrar login obligatorio
    UserFormLogin.Show
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' Ocultar BD_Usuarios antes de cerrar
    On Error Resume Next
    ThisWorkbook.Sheets("BD_Usuarios").Visible = xlSheetVeryHidden
    On Error GoTo 0
End Sub

