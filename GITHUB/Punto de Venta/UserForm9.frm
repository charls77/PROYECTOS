VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm9 
   ClientHeight    =   4470
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6645
   OleObjectBlob   =   "UserForm9.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm9"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnUbicarVenta_Click()
    Dim numeroIngresado As String
    Dim numNorm As String
    Dim ubicacion As String
    Dim primeraFila As Long
    Dim cantidadFilas As Long
    Dim mensaje As String
    
    numeroIngresado = Trim(Me.txtNumeroVenta.Value)
    
    If numeroIngresado = "" Then
        MsgBox "Escriba el número de venta (ej. 9 o V0009).", vbExclamation, "Validación"
        Me.txtNumeroVenta.SetFocus
        Exit Sub
    End If
    
    numNorm = NormalizarNumeroVenta(numeroIngresado)
    ubicacion = UbicarVentaEnHojas(numeroIngresado, primeraFila, cantidadFilas)
    
    If ubicacion = "" Then
        MsgBox "No se encontró la venta " & numNorm & vbCrLf & vbCrLf & _
               "Ni en «Detalle Ventas» ni en «Historico Detalle».", _
               vbExclamation, "No encontrada"
        Exit Sub
    End If
    
    mensaje = "Venta encontrada: " & numNorm & vbCrLf & vbCrLf & _
              "Ubicación: hoja «" & ubicacion & "»" & vbCrLf & _
              "Primera fila: " & primeraFila & vbCrLf & _
              "Filas de detalle: " & cantidadFilas & vbCrLf & vbCrLf & _
              "Al cerrar este mensaje se resaltarán las filas durante 5 segundos."
    
    MsgBox mensaje, vbInformation, "Ubicación de la venta"
    
    ' Cerrar formulario y resaltar
    Unload Me
    Call ResaltarFilasVenta(ubicacion, numNorm)
End Sub



Private Sub UserForm_Click()

End Sub
