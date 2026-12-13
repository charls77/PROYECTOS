VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm8 
   Caption         =   "UserForm8"
   ClientHeight    =   5895
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11610
   OleObjectBlob   =   "UserForm8.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm8"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =========================
' INICIALIZAR
' =========================
Private Sub UserForm_Initialize()
    
    ' Limpiar todos los campos al abrir el formulario
    Call btnLimpiar_Click
    
    ' Opcional: puedes agregar aquí combobox si los necesitas en el futuro
    ' Por ahora solo usamos los TextBox que mencionaste
    
End Sub

' =========================
' BOTÓN CALCULAR
' =========================
Private Sub btnCalcular_Click()
    
    Dim prestamo As Double
    Dim tasa As Double
    Dim cuotas As Long
    Dim ganancia As Double
    Dim base As Double
    Dim cuota As Double
    
    ' Validar que los campos no estén vacíos
    If Trim(txtNuevoPrestamo.Value) = "" Or _
       Trim(txtNuevaTasa.Value) = "" Or _
       Trim(txtNuevaCantidadCuotas.Value) = "" Then
       
        MsgBox "Por favor complete los campos: Monto del préstamo, Tasa y Cantidad de cuotas.", vbExclamation
        Exit Sub
    End If
    
    ' Convertir valores
    prestamo = CDbl(txtNuevoPrestamo.Value)
    tasa = CDbl(txtNuevaTasa.Value) / 100          ' convertir porcentaje a decimal
    cuotas = CLng(txtNuevaCantidadCuotas.Value)
    
    ' Cálculos
    ganancia = prestamo * tasa                     ' Interés total simple
    base = prestamo + ganancia                     ' Monto total a pagar (base)
    cuota = base / cuotas                          ' Cuota mensual/semanal/etc.
    
    ' Mostrar resultados redondeados
    txtGanancia.Value = Format(Round(ganancia, 0), "#,##0")
    txtNuevaBase.Value = Format(Round(base, 0), "#,##0")
    txtNuevaCuota.Value = Format(Round(cuota, 0), "#,##0")
    
End Sub

' =========================
' BOTÓN LIMPIAR
' =========================
Private Sub btnLimpiar_Click()
    
    txtNuevoPrestamo.Value = ""
    txtNuevaTasa.Value = ""
    txtNuevaCantidadCuotas.Value = ""
    txtNuevaBase.Value = ""
    txtNuevaCuota.Value = ""
    txtGanancia.Value = ""
    
    ' Opcional: poner el foco en el primer campo
    txtNuevoPrestamo.SetFocus
    
End Sub

' =========================
' OPCIONAL: Mejorar experiencia del usuario
' =========================

' Permitir calcular presionando ENTER en el último campo
Private Sub txtNuevaCantidadCuotas_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        btnCalcular_Click
    End If
End Sub

' Limpiar resultados cuando el usuario cambie algún valor del préstamo
Private Sub txtNuevoPrestamo_Change()
    If txtNuevaBase.Value <> "" Then Call LimpiarResultados
End Sub

Private Sub txtNuevaTasa_Change()
    If txtNuevaBase.Value <> "" Then Call LimpiarResultados
End Sub

Private Sub txtNuevaCantidadCuotas_Change()
    If txtNuevaBase.Value <> "" Then Call LimpiarResultados
End Sub

Private Sub LimpiarResultados()
    txtGanancia.Value = ""
    txtNuevaBase.Value = ""
    txtNuevaCuota.Value = ""
End Sub

