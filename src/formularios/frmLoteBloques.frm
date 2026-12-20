VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLoteBloques 
   Caption         =   "Insertar Bloques"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmLoteBloques.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmLoteBloques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents txtVeces As MSForms.TextBox
Attribute txtVeces.VB_VarHelpID = -1
Private WithEvents btnEjecutar As MSForms.CommandButton
Attribute btnEjecutar.VB_VarHelpID = -1
Private WithEvents btnCancelar As MSForms.CommandButton
Attribute btnCancelar.VB_VarHelpID = -1
Private mBtnEjecutar As clsBotonUI
Private mBtnCancelar As clsBotonUI

Private Sub UserForm_Initialize()
    EstilosUI.ConfigurarVentana Me, "Insertar Bloques", 340, 220
    EstilosUI.CrearEncabezadoMenu Me, "Insertar múltiples bloques de registro en lote", 300, 285
    Set txtVeces = Me.Controls.Add("Forms.TextBox.1", "txtVeces", True)
    With txtVeces
        .Font.Name = "Segoe UI"
        .Font.Size = 11
        .BackColor = RGB(45, 45, 45)
        .ForeColor = RGB(255, 255, 255)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(100, 100, 100)
        .Width = 285
        .Height = 22
        .Top = 90
        .Left = 20
        .Text = "5"
    End With
    Set btnEjecutar = Me.Controls.Add("Forms.CommandButton.1", "btnEjecutar", True)
    Set btnCancelar = Me.Controls.Add("Forms.CommandButton.1", "btnCancelar", True)
    Set mBtnEjecutar = EstilosUI.RegistrarBoton(Me, btnEjecutar, "EJECUTAR", "PRIMARIO", 20, 130, 135, 35, True, False)
    Set mBtnCancelar = EstilosUI.RegistrarBoton(Me, btnCancelar, "CANCELAR", "SECUNDARIO", 170, 130, 135, 35, False, True)
End Sub
Private Sub UserForm_Activate()
    EstilosUI.AplicarFocoInicial Me, txtVeces
End Sub
Private Sub txtVeces_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtVeces_Enter()
    EstilosUI.SincronizarFocoForm Me
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub
Private Sub UserForm_Terminate()
    EstilosUI.LimpiarRegistroForm Me
End Sub
Public Sub btnEjecutar_Click()
    Dim veces As Long
    If Trim$(txtVeces.Text) = "" Or Not IsNumeric(txtVeces.Text) Then
        EstilosUI.AplicarFocoInicial Me, txtVeces
        Exit Sub
    End If
    veces = CLng(txtVeces.Text)
    If veces <= 0 Or veces > 1000 Then
        EstilosUI.AplicarFocoInicial Me, txtVeces
        Exit Sub
    End If
    Me.Hide
    InsertarFormatos veces
    Unload Me
End Sub
Public Sub btnCancelar_Click()
    Unload Me
End Sub
