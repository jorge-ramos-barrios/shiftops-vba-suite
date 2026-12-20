VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSelectorSeccion 
   Caption         =   "Gestión de Secciones"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmSelectorSeccion.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmSelectorSeccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents cmdSeccionA As MSForms.CommandButton
Attribute cmdSeccionA.VB_VarHelpID = -1
Private WithEvents cmdBloques As MSForms.CommandButton
Attribute cmdBloques.VB_VarHelpID = -1
Private WithEvents cmdSeccionB As MSForms.CommandButton
Attribute cmdSeccionB.VB_VarHelpID = -1
Private WithEvents cmdCerrar As MSForms.CommandButton
Attribute cmdCerrar.VB_VarHelpID = -1
Private mBtnSeccionA As clsBotonUI
Private mBtnBloques As clsBotonUI
Private mBtnSeccionB As clsBotonUI
Private mBtnCerrar As clsBotonUI

Private Sub UserForm_Initialize()
    EstilosUI.ConfigurarVentana Me, "Gestión de Secciones", 340, 220
    EstilosUI.CrearEncabezadoMenu Me, "Insertar bloques estructurados en la hoja activa", 300, 285
    Set cmdSeccionA = Me.Controls.Add("Forms.CommandButton.1", "cmdSeccionA", True)
    Set cmdBloques = Me.Controls.Add("Forms.CommandButton.1", "cmdBloques", True)
    Set cmdSeccionB = Me.Controls.Add("Forms.CommandButton.1", "cmdSeccionB", True)
    Set cmdCerrar = Me.Controls.Add("Forms.CommandButton.1", "cmdCerrar", True)
    Set mBtnSeccionA = EstilosUI.RegistrarBoton(Me, cmdSeccionA, "SECCIÓN A", "PRIMARIO", 20, 85, 135, 35, False, False)
    Set mBtnBloques = EstilosUI.RegistrarBoton(Me, cmdBloques, "BLOQUES EXTRA", "PRIMARIO", 170, 85, 135, 35, False, False)
    Set mBtnSeccionB = EstilosUI.RegistrarBoton(Me, cmdSeccionB, "SECCIÓN B", "PRIMARIO", 20, 130, 135, 35, False, False)
    Set mBtnCerrar = EstilosUI.RegistrarBoton(Me, cmdCerrar, "CERRAR", "SECUNDARIO", 170, 130, 135, 35, False, True)
End Sub
Private Sub UserForm_Activate()
    EstilosUI.AplicarFocoInicial Me, cmdSeccionA
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub
Private Sub UserForm_Terminate()
    EstilosUI.LimpiarRegistroForm Me
End Sub
Public Sub cmdSeccionA_Click()
    Me.Hide
    InsertarSeccionA
    Unload Me
End Sub
Public Sub cmdBloques_Click()
    Me.Hide
    frmLoteBloques.Show
    Unload Me
End Sub
Public Sub cmdSeccionB_Click()
    Me.Hide
    InsertarSeccionB
    Unload Me
End Sub
Public Sub cmdCerrar_Click()
    Unload Me
End Sub
