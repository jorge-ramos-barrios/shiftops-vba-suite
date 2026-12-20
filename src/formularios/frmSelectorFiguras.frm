VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSelectorFiguras 
   Caption         =   "Seleccionar figura"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmSelectorFiguras.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmSelectorFiguras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents cmdRectangulo As MSForms.CommandButton
Attribute cmdRectangulo.VB_VarHelpID = -1
Private WithEvents cmdElipse As MSForms.CommandButton
Attribute cmdElipse.VB_VarHelpID = -1
Private WithEvents cmdFlecha As MSForms.CommandButton
Attribute cmdFlecha.VB_VarHelpID = -1
Private WithEvents cmdCerrar As MSForms.CommandButton
Attribute cmdCerrar.VB_VarHelpID = -1
Private mBtnRectangulo As clsBotonUI
Private mBtnElipse As clsBotonUI
Private mBtnFlecha As clsBotonUI
Private mBtnCerrar As clsBotonUI

Private Sub UserForm_Initialize()
    EstilosUI.ConfigurarVentana Me, "Herramientas de Señalización", 340, 220
    EstilosUI.CrearEncabezadoMenu Me, "Insertar figuras vectoriales en la hoja activa", 300, 285
    Set cmdRectangulo = Me.Controls.Add("Forms.CommandButton.1", "cmdRectangulo", True)
    Set cmdElipse = Me.Controls.Add("Forms.CommandButton.1", "cmdElipse", True)
    Set cmdFlecha = Me.Controls.Add("Forms.CommandButton.1", "cmdFlecha", True)
    Set cmdCerrar = Me.Controls.Add("Forms.CommandButton.1", "cmdCerrar", True)
    Set mBtnRectangulo = EstilosUI.RegistrarBoton(Me, cmdRectangulo, "RECTÁNGULO", "PRIMARIO", 20, 85, 135, 35, False, False)
    Set mBtnElipse = EstilosUI.RegistrarBoton(Me, cmdElipse, "ELIPSE", "PRIMARIO", 170, 85, 135, 35, False, False)
    Set mBtnFlecha = EstilosUI.RegistrarBoton(Me, cmdFlecha, "FLECHA", "PRIMARIO", 20, 130, 135, 35, False, False)
    Set mBtnCerrar = EstilosUI.RegistrarBoton(Me, cmdCerrar, "CERRAR", "SECUNDARIO", 170, 130, 135, 35, False, True)
End Sub
Private Sub UserForm_Activate()
    EstilosUI.AplicarFocoInicial Me, cmdRectangulo
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub
Private Sub UserForm_Terminate()
    EstilosUI.LimpiarRegistroForm Me
End Sub
Public Sub cmdRectangulo_Click()
    Me.Hide
    CrearRectangulo
    Unload Me
End Sub
Public Sub cmdElipse_Click()
    Me.Hide
    CrearElipse
    Unload Me
End Sub
Public Sub cmdFlecha_Click()
    Me.Hide
    CrearFlecha
    Unload Me
End Sub
Public Sub cmdCerrar_Click()
    Unload Me
End Sub
