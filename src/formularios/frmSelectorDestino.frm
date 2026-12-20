VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSelectorDestino 
   Caption         =   "Guardar Documento"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmSelectorDestino.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmSelectorDestino"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents cmdPerfil1 As MSForms.CommandButton
Attribute cmdPerfil1.VB_VarHelpID = -1
Private WithEvents cmdPerfil2 As MSForms.CommandButton
Attribute cmdPerfil2.VB_VarHelpID = -1
Private WithEvents cmdPerfil3 As MSForms.CommandButton
Attribute cmdPerfil3.VB_VarHelpID = -1
Private WithEvents cmdPerfilExtra As MSForms.CommandButton
Attribute cmdPerfilExtra.VB_VarHelpID = -1
Private WithEvents cmdCancelar As MSForms.CommandButton
Attribute cmdCancelar.VB_VarHelpID = -1
Private mModoExtendido As Boolean
Private mBtn1 As clsBotonUI
Private mBtn2 As clsBotonUI
Private mBtn3 As clsBotonUI
Private mBtnExtra As clsBotonUI
Private mBtnCancelar As clsBotonUI

Private Sub UserForm_Initialize()
    Dim wsPlantilla As Worksheet
    Dim altoVentana As Single
    Dim topCancelar As Single
    mModoExtendido = Mantenimiento.ObtenerModoExtendidoLibro()
    altoVentana = IIf(mModoExtendido, 315, 275)
    topCancelar = IIf(mModoExtendido, 245, 205)
    EstilosUI.ConfigurarVentana Me, "Guardar Documento", 220, altoVentana
    EstilosUI.CrearEncabezadoMenu Me, "Selecciona el perfil de destino:", 180, 160, 65
    Set wsPlantilla = ThisWorkbook.Worksheets("Plantilla")
    Set cmdPerfil1 = Me.Controls.Add("Forms.CommandButton.1", "cmdPerfil1", True)
    Set cmdPerfil2 = Me.Controls.Add("Forms.CommandButton.1", "cmdPerfil2", True)
    Set cmdPerfil3 = Me.Controls.Add("Forms.CommandButton.1", "cmdPerfil3", True)
    Set cmdCancelar = Me.Controls.Add("Forms.CommandButton.1", "cmdCancelar", True)
    Set mBtn1 = EstilosUI.RegistrarBoton(Me, cmdPerfil1, wsPlantilla.Range("W15").Text, "PRIMARIO", 20, 85, 160, 30, False, False)
    Set mBtn2 = EstilosUI.RegistrarBoton(Me, cmdPerfil2, wsPlantilla.Range("W16").Text, "PRIMARIO", 20, 125, 160, 30, False, False)
    Set mBtn3 = EstilosUI.RegistrarBoton(Me, cmdPerfil3, wsPlantilla.Range("W17").Text, "PRIMARIO", 20, 165, 160, 30, False, False)
    If mModoExtendido Then
        Set cmdPerfilExtra = Me.Controls.Add("Forms.CommandButton.1", "cmdPerfilExtra", True)
        Set mBtnExtra = EstilosUI.RegistrarBoton(Me, cmdPerfilExtra, wsPlantilla.Range("W18").Text, "PRIMARIO", 20, 205, 160, 30, False, False)
    End If
    Set mBtnCancelar = EstilosUI.RegistrarBoton(Me, cmdCancelar, "CANCELAR", "SECUNDARIO", 20, topCancelar, 160, 30, False, True)
End Sub
Private Sub UserForm_Activate()
    EstilosUI.AplicarBarraOscura Me, EstilosUI.COLOR_LINEA
    EstilosUI.AplicarFocoInicial Me, cmdPerfil1
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub
Private Sub UserForm_Terminate()
    EstilosUI.LimpiarRegistroForm Me
    Set mBtn1 = Nothing
    Set mBtn2 = Nothing
    Set mBtn3 = Nothing
    Set mBtnExtra = Nothing
    Set mBtnCancelar = Nothing
End Sub
Private Sub ConfirmarYGuardar(ByVal indicePerfil As Long, ByVal nombrePerfil As String)
    Dim ciclo As String
    Dim nombreArchivo As String
    Dim nombreAnterior As String
    Dim cicloAnterior As String
    Dim fechaAnterior As Date
    Dim perfilAnterior As String
    Dim txtRespaldo As String
    Dim mensaje As String
    Dim objetivoReal As String
    objetivoReal = Trim$(nombrePerfil)
    If Len(objetivoReal) = 0 Then objetivoReal = Mantenimiento.ObtenerNombrePerfil(indicePerfil)
    If Len(objetivoReal) = 0 Then objetivoReal = CStr(indicePerfil)
    nombreArchivo = ObtenerNombreArchivoActual(ciclo)
    ObtenerDatosDocumentoAnterior nombreAnterior, cicloAnterior, fechaAnterior, perfilAnterior
    If Len(perfilAnterior) > 0 Then
        txtRespaldo = "Respaldo anterior: " & perfilAnterior & " (" & cicloAnterior & ")" & vbCrLf & nombreAnterior
    Else
        txtRespaldo = "Respaldo anterior: No detectado (solo se guardará el nuevo)"
    End If
    mensaje = "Nuevo (Principal): " & objetivoReal & " (" & ciclo & ")" & vbCrLf & nombreArchivo & vbCrLf & vbCrLf & txtRespaldo
    If frmDialogoConfirmar.Preguntar("Confirmar guardado", mensaje, "SÍ, GUARDAR") Then
        Me.Hide
        EjecutarAutosave objetivoReal
        Unload Me
    End If
End Sub
Public Sub cmdPerfil1_Click()
    ConfirmarYGuardar 1, cmdPerfil1.Caption
End Sub
Public Sub cmdPerfil2_Click()
    ConfirmarYGuardar 2, cmdPerfil2.Caption
End Sub
Public Sub cmdPerfil3_Click()
    ConfirmarYGuardar 3, cmdPerfil3.Caption
End Sub
Public Sub cmdPerfilExtra_Click()
    If Not mModoExtendido Then Exit Sub
    ConfirmarYGuardar 4, cmdPerfilExtra.Caption
End Sub
Public Sub cmdCancelar_Click()
    Unload Me
End Sub
