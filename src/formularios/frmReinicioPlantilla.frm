VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmReinicioPlantilla 
   Caption         =   "Gestión de Plantilla"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmReinicioPlantilla.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmReinicioPlantilla"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents cmdLimpiar As MSForms.CommandButton
Attribute cmdLimpiar.VB_VarHelpID = -1
Private WithEvents cmdPlantillaAlterna As MSForms.CommandButton
Attribute cmdPlantillaAlterna.VB_VarHelpID = -1
Private WithEvents cmdCerrar As MSForms.CommandButton
Attribute cmdCerrar.VB_VarHelpID = -1
Private mBtnLimpiar As clsBotonUI
Private mBtnAlterna As clsBotonUI
Private mBtnCerrar As clsBotonUI

Private Sub UserForm_Initialize()
    Dim mostrarExtra As Boolean
    mostrarExtra = Mantenimiento.ObtenerModoExtendidoLibro()
    EstilosUI.ConfigurarVentana Me, "Gestión de Plantilla", 340, IIf(mostrarExtra, 220, 175)
    EstilosUI.CrearEncabezadoMenu Me, "Limpieza y reinicio automatizado de plantilla", 300, 285
    Set cmdLimpiar = Me.Controls.Add("Forms.CommandButton.1", "cmdLimpiar", True)
    Set cmdCerrar = Me.Controls.Add("Forms.CommandButton.1", "cmdCerrar", True)
    Set mBtnLimpiar = EstilosUI.RegistrarBoton(Me, cmdLimpiar, "LIMPIAR FORMATO", "PRIMARIO", 20, 85, 135, 35, False, False)
    Set mBtnCerrar = EstilosUI.RegistrarBoton(Me, cmdCerrar, "CERRAR", "SECUNDARIO", 170, 85, 135, 35, False, True)
    If mostrarExtra Then
        Set cmdPlantillaAlterna = Me.Controls.Add("Forms.CommandButton.1", "cmdPlantillaAlterna", True)
        Set mBtnAlterna = EstilosUI.RegistrarBoton(Me, cmdPlantillaAlterna, "PLANTILLA ALTERNA", "PRIMARIO", 20, 130, 285, 35, False, False)
    End If
End Sub
Private Sub UserForm_Activate()
    EstilosUI.AplicarFocoInicial Me, cmdCerrar
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub
Private Sub UserForm_Terminate()
    EstilosUI.LimpiarRegistroForm Me
End Sub
Public Sub cmdLimpiar_Click()
    If frmDialogoConfirmar.Preguntar("Limpiar plantilla", "¿Deseas limpiar el formato y los datos de '" & ThisWorkbook.Name & "'?", "SÍ, LIMPIAR", "CANCELAR", True) Then
        Me.Hide
        Limpiar False
        Unload Me
    End If
End Sub
Public Sub cmdPlantillaAlterna_Click()
    If frmDialogoConfirmar.Preguntar("Limpiar (Plantilla Alterna)", "¿Deseas limpiar el formato y cargar la plantilla alterna en '" & ThisWorkbook.Name & "'?", "SÍ, LIMPIAR", "CANCELAR", True) Then
        Me.Hide
        Limpiar True
        Unload Me
    End If
End Sub
Public Sub cmdCerrar_Click()
    Unload Me
End Sub
