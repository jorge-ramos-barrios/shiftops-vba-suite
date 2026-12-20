VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPanelControl 
   Caption         =   "frmPanelControl"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmPanelControl.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmPanelControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
#If VBA7 Then
    Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
    Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
    Private Declare PtrSafe Function MonitorFromWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal dwFlags As Long) As LongPtr
    Private Declare PtrSafe Function GetMonitorInfoA Lib "user32" (ByVal hMonitor As LongPtr, ByRef lpmi As MONITORINFO) As Long
    Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As RECT) As Long
    Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
#Else
    Private Declare Function GetActiveWindow Lib "user32" () As Long
    Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Private Declare Function MonitorFromWindow Lib "user32" (ByVal hwnd As Long, ByVal dwFlags As Long) As Long
    Private Declare Function GetMonitorInfoA Lib "user32" (ByVal hMonitor As Long, ByRef lpmi As MONITORINFO) As Long
    Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, ByRef lpRect As RECT) As Long
    Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
#End If
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Type MONITORINFO
    cbSize As Long
    rcMonitor As RECT
    rcWork As RECT
    dwFlags As Long
End Type
Private Const MONITOR_DEFAULTTONEAREST As Long = 2&
Private Const SWP_NOSIZE As Long = &H1&
Private Const SWP_NOZORDER As Long = &H4&
Private Const SWP_NOACTIVATE As Long = &H10&
Private Const ALTO_COMPACTO As Single = 336
Private Const ALTO_ADMIN As Single = 552
Private WithEvents txtResp1 As MSForms.TextBox
Attribute txtResp1.VB_VarHelpID = -1
Private WithEvents txtResp2 As MSForms.TextBox
Attribute txtResp2.VB_VarHelpID = -1
Private WithEvents txtResp3 As MSForms.TextBox
Attribute txtResp3.VB_VarHelpID = -1
Private WithEvents txtResp4 As MSForms.TextBox
Attribute txtResp4.VB_VarHelpID = -1
Private WithEvents txtMaxRuta As MSForms.TextBox
Attribute txtMaxRuta.VB_VarHelpID = -1
Private WithEvents txtCorteFila As MSForms.TextBox
Attribute txtCorteFila.VB_VarHelpID = -1
Private WithEvents txtAlto12 As MSForms.TextBox
Attribute txtAlto12.VB_VarHelpID = -1
Private WithEvents txtAncho12 As MSForms.TextBox
Attribute txtAncho12.VB_VarHelpID = -1
Private WithEvents txtAlto4 As MSForms.TextBox
Attribute txtAlto4.VB_VarHelpID = -1
Private WithEvents txtAncho4 As MSForms.TextBox
Attribute txtAncho4.VB_VarHelpID = -1
Private WithEvents txtClaveAdv As MSForms.TextBox
Attribute txtClaveAdv.VB_VarHelpID = -1
Private WithEvents mFondoResp1 As MSForms.Image
Attribute mFondoResp1.VB_VarHelpID = -1
Private WithEvents mFondoResp2 As MSForms.Image
Attribute mFondoResp2.VB_VarHelpID = -1
Private WithEvents mFondoResp3 As MSForms.Image
Attribute mFondoResp3.VB_VarHelpID = -1
Private WithEvents mFondoResp4 As MSForms.Image
Attribute mFondoResp4.VB_VarHelpID = -1
Private WithEvents mFondoMaxRuta As MSForms.Image
Attribute mFondoMaxRuta.VB_VarHelpID = -1
Private WithEvents mFondoCorteFila As MSForms.Image
Attribute mFondoCorteFila.VB_VarHelpID = -1
Private WithEvents mFondoAlto12 As MSForms.Image
Attribute mFondoAlto12.VB_VarHelpID = -1
Private WithEvents mFondoAncho12 As MSForms.Image
Attribute mFondoAncho12.VB_VarHelpID = -1
Private WithEvents mFondoAlto4 As MSForms.Image
Attribute mFondoAlto4.VB_VarHelpID = -1
Private WithEvents mFondoAncho4 As MSForms.Image
Attribute mFondoAncho4.VB_VarHelpID = -1
Private WithEvents cmdTabAjustes As MSForms.CommandButton
Attribute cmdTabAjustes.VB_VarHelpID = -1
Private WithEvents cmdTabOperacion As MSForms.CommandButton
Attribute cmdTabOperacion.VB_VarHelpID = -1
Private WithEvents cmdTabAuditoria As MSForms.CommandButton
Attribute cmdTabAuditoria.VB_VarHelpID = -1
Private WithEvents cmdCtrlV As MSForms.CommandButton
Attribute cmdCtrlV.VB_VarHelpID = -1
Private WithEvents cmdSubcarpeta As MSForms.CommandButton
Attribute cmdSubcarpeta.VB_VarHelpID = -1
Private WithEvents cmdVerificar As MSForms.CommandButton
Attribute cmdVerificar.VB_VarHelpID = -1
Private WithEvents cmdDuotone As MSForms.CommandButton
Attribute cmdDuotone.VB_VarHelpID = -1
Private WithEvents cmdSeguroLimpieza As MSForms.CommandButton
Attribute cmdSeguroLimpieza.VB_VarHelpID = -1
Private WithEvents cmdModoExtendido As MSForms.CommandButton
Attribute cmdModoExtendido.VB_VarHelpID = -1
Private WithEvents cmdCicloForz As MSForms.CommandButton
Attribute cmdCicloForz.VB_VarHelpID = -1
Private WithEvents cmdPlantillaVis As MSForms.CommandButton
Attribute cmdPlantillaVis.VB_VarHelpID = -1
Private WithEvents cmdPerfilActual As MSForms.CommandButton
Attribute cmdPerfilActual.VB_VarHelpID = -1
Private WithEvents cmdExpPerfil As MSForms.CommandButton
Attribute cmdExpPerfil.VB_VarHelpID = -1
Private WithEvents cmdImpPerfil As MSForms.CommandButton
Attribute cmdImpPerfil.VB_VarHelpID = -1
Private WithEvents cmdProbarRutas As MSForms.CommandButton
Attribute cmdProbarRutas.VB_VarHelpID = -1
Private WithEvents cmdCambiarClave As MSForms.CommandButton
Attribute cmdCambiarClave.VB_VarHelpID = -1
Private WithEvents cmdClaveRutas As MSForms.CommandButton
Attribute cmdClaveRutas.VB_VarHelpID = -1
Private WithEvents cmdImgSeguirFila As MSForms.CommandButton
Attribute cmdImgSeguirFila.VB_VarHelpID = -1
Private WithEvents cmdModoAdmin As MSForms.CommandButton
Attribute cmdModoAdmin.VB_VarHelpID = -1
Private WithEvents cmdGuardar As MSForms.CommandButton
Attribute cmdGuardar.VB_VarHelpID = -1
Private WithEvents cmdReparar As MSForms.CommandButton
Attribute cmdReparar.VB_VarHelpID = -1
Private WithEvents cmdDiagnostico As MSForms.CommandButton
Attribute cmdDiagnostico.VB_VarHelpID = -1
Private WithEvents cmdLimpiarFormas As MSForms.CommandButton
Attribute cmdLimpiarFormas.VB_VarHelpID = -1
Private WithEvents cmdExpDic As MSForms.CommandButton
Attribute cmdExpDic.VB_VarHelpID = -1
Private WithEvents cmdImpDic As MSForms.CommandButton
Attribute cmdImpDic.VB_VarHelpID = -1
Private WithEvents cmdQuitarPalabra As MSForms.CommandButton
Attribute cmdQuitarPalabra.VB_VarHelpID = -1
Private WithEvents cmdBitacora As MSForms.CommandButton
Attribute cmdBitacora.VB_VarHelpID = -1
Private WithEvents cmdLimpiarBitacora As MSForms.CommandButton
Attribute cmdLimpiarBitacora.VB_VarHelpID = -1
Private WithEvents cmdBitacoraPDF As MSForms.CommandButton
Attribute cmdBitacoraPDF.VB_VarHelpID = -1
Private WithEvents cmdExpDiag As MSForms.CommandButton
Attribute cmdExpDiag.VB_VarHelpID = -1
Private WithEvents cmdDiagAvanzado As MSForms.CommandButton
Attribute cmdDiagAvanzado.VB_VarHelpID = -1
Private WithEvents cmdExpModulos As MSForms.CommandButton
Attribute cmdExpModulos.VB_VarHelpID = -1
Private WithEvents cmdFabrica As MSForms.CommandButton
Attribute cmdFabrica.VB_VarHelpID = -1
Private WithEvents cmdCerrar As MSForms.CommandButton
Attribute cmdCerrar.VB_VarHelpID = -1
Private mLblClaveAdv As MSForms.Label
Private mCmdFocoNeutro As MSForms.CommandButton
Private mBtnTabAjustes As clsBotonUI
Private mBtnTabOperacion As clsBotonUI
Private mBtnTabAuditoria As clsBotonUI
Private mBtnCtrlV As clsBotonUI
Private mBtnSubcarpeta As clsBotonUI
Private mBtnVerificar As clsBotonUI
Private mBtnDuotone As clsBotonUI
Private mBtnSeguroLimpieza As clsBotonUI
Private mBtnModoExtendido As clsBotonUI
Private mBtnCicloForz As clsBotonUI
Private mBtnPlantillaVis As clsBotonUI
Private mBtnPerfilActual As clsBotonUI
Private mBtnExpPerfil As clsBotonUI
Private mBtnImpPerfil As clsBotonUI
Private mBtnProbarRutas As clsBotonUI
Private mBtnCambiarClave As clsBotonUI
Private mBtnClaveRutas As clsBotonUI
Private mBtnImgSeguirFila As clsBotonUI
Private mBtnModoAdmin As clsBotonUI
Private mBtnGuardar As clsBotonUI
Private mBtnReparar As clsBotonUI
Private mBtnDiagnostico As clsBotonUI
Private mBtnLimpiarFormas As clsBotonUI
Private mBtnExpDic As clsBotonUI
Private mBtnImpDic As clsBotonUI
Private mBtnQuitarPalabra As clsBotonUI
Private mBtnBitacora As clsBotonUI
Private mBtnLimpiarBitacora As clsBotonUI
Private mBtnBitacoraPDF As clsBotonUI
Private mBtnExpDiag As clsBotonUI
Private mBtnDiagAvanzado As clsBotonUI
Private mBtnExpModulos As clsBotonUI
Private mBtnFabrica As clsBotonUI
Private mBtnCerrar As clsBotonUI
Private mCtrlVActivo As Boolean
Private mSubcarpetaActiva As Boolean
Private mVerificarActivo As Boolean
Private mDuotoneActivo As Boolean
Private mSeguroLimpiezaActivo As Boolean
Private mModoExtendidoActivo As Boolean
Private mIdxCicloForzado As Long
Private mPlantillaVisible As Boolean
Private mIdxPerfilForzado As Long
Private mImgSeguirFilaActiva As Boolean
Private mModoAdmin As Boolean
Private mAdminCreado As Boolean
Private mTabAdmin As Long
Private mTab1Ini As Long
Private mTab1Fin As Long
Private mTab2Ini As Long
Private mTab2Fin As Long
Private mTab3Ini As Long
Private mTab3Fin As Long
Private mCentradoInicial As Boolean
Private mExtraAlto As Single
Private mCampoActivo As String
Private mBordesCampo As Object
Private mCargandoValores As Boolean
#If VBA7 Then
    Private mHwndForm As LongPtr
#Else
    Private mHwndForm As Long
#End If
Private Sub UserForm_Initialize()
    Dim anchoInterno As Single
    Dim Y As Single
    Dim nom1 As String, nom2 As String, nom3 As String, nom4 As String
    Set mBordesCampo = CreateObject("Scripting.Dictionary")
    mModoAdmin = False
    mAdminCreado = False
    mTabAdmin = 1
    mCentradoInicial = False
    mCargandoValores = True
    EstilosUI.ConfigurarVentana Me, "Panel de Control y Configuración", 640, ALTO_COMPACTO
    anchoInterno = Me.InsideWidth
    mExtraAlto = Me.Height - Me.InsideHeight
    EstilosUI.CrearEncabezadoMenu Me, "Respaldos por perfil y configuración general", anchoInterno - 40, anchoInterno - 40, 64
    Set mCmdFocoNeutro = Me.Controls.Add("Forms.CommandButton.1", "cmdFocoNeutro", True)
    With mCmdFocoNeutro
        .Left = -2000
        .Top = -2000
        .Width = 10
        .Height = 10
        .TabStop = False
    End With
    nom1 = Mantenimiento.ObtenerNombrePerfil(1)
    nom2 = Mantenimiento.ObtenerNombrePerfil(2)
    nom3 = Mantenimiento.ObtenerNombrePerfil(3)
    nom4 = Mantenimiento.ObtenerNombrePerfil(4)
    If Len(nom1) = 0 Then nom1 = "Perfil 1"
    If Len(nom2) = 0 Then nom2 = "Perfil 2"
    If Len(nom3) = 0 Then nom3 = "Perfil 3"
    If Len(nom4) = 0 Then nom4 = "Perfil 4"
    Y = 74
    CrearSeccion "lblSec_Respaldo", "RESPALDO LOCAL POR PERFIL", 20, Y, 370
    Y = Y + 18
    Set txtResp1 = CrearCampoRedondeado("lblR1", "Respaldo " & nom1, "txtResp1", 20, Y, 370, 24, mFondoResp1)
    Y = Y + 42
    Set txtResp2 = CrearCampoRedondeado("lblR2", "Respaldo " & nom2, "txtResp2", 20, Y, 370, 24, mFondoResp2)
    Y = Y + 42
    Set txtResp3 = CrearCampoRedondeado("lblR3", "Respaldo " & nom3, "txtResp3", 20, Y, 370, 24, mFondoResp3)
    Y = Y + 42
    Set txtResp4 = CrearCampoRedondeado("lblR4", "Respaldo " & nom4, "txtResp4", 20, Y, 370, 24, mFondoResp4)
    Set cmdImgSeguirFila = Me.Controls.Add("Forms.CommandButton.1", "cmdImgSeguirFila", True)
    Set mBtnImgSeguirFila = EstilosUI.RegistrarBoton(Me, cmdImgSeguirFila, "IMÁGENES SIGUEN FILA: SÍ", "EXITO", 20, 266, 370, 28, False, False)
    Set cmdModoAdmin = Me.Controls.Add("Forms.CommandButton.1", "cmdModoAdmin", True)
    Set mBtnModoAdmin = EstilosUI.RegistrarBoton(Me, cmdModoAdmin, "Modo Admin", "SECUNDARIO", 20, 302, 105, 22, False, False)
    Set txtClaveAdv = Me.Controls.Add("Forms.TextBox.1", "txtClaveAdv", True)
    With txtClaveAdv
        .Left = 133
        .Top = 302
        .Width = 195
        .Height = 22
        .BackColor = RGB(38, 38, 38)
        .ForeColor = RGB(245, 245, 245)
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(140, 80, 190)
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .PasswordChar = "*"
        .TabStop = False
        .visible = False
    End With
    Set mLblClaveAdv = Me.Controls.Add("Forms.Label.1", "lblClaveAdv", True)
    With mLblClaveAdv
        .Caption = "Enter"
        .Left = 334
        .Top = 306
        .Width = 56
        .Height = 14
        .BackStyle = fmBackStyleTransparent
        .ForeColor = RGB(190, 150, 225)
        .Font.Name = "Segoe UI"
        .Font.Size = 8
        .visible = False
    End With
    CrearSeccion "lblSec_Acciones", "ACCIONES Y RESCATE", 410, 74, 210
    Set cmdGuardar = Me.Controls.Add("Forms.CommandButton.1", "cmdGuardar", True)
    Set cmdReparar = Me.Controls.Add("Forms.CommandButton.1", "cmdReparar", True)
    Set cmdDiagnostico = Me.Controls.Add("Forms.CommandButton.1", "cmdDiagnostico", True)
    Set cmdLimpiarFormas = Me.Controls.Add("Forms.CommandButton.1", "cmdLimpiarFormas", True)
    Set cmdCerrar = Me.Controls.Add("Forms.CommandButton.1", "cmdCerrar", True)
    Set mBtnGuardar = EstilosUI.RegistrarBoton(Me, cmdGuardar, "GUARDAR AJUSTES", "EXITO", 410, 96, 210, 30, True, False)
    Set mBtnReparar = EstilosUI.RegistrarBoton(Me, cmdReparar, "REPARAR ENTORNO", "PRIMARIO", 410, 134, 210, 30, False, False)
    Set mBtnDiagnostico = EstilosUI.RegistrarBoton(Me, cmdDiagnostico, "DIAGNÓSTICO", "SECUNDARIO", 410, 172, 210, 30, False, False)
    Set mBtnLimpiarFormas = EstilosUI.RegistrarBoton(Me, cmdLimpiarFormas, "LIMPIAR FORMAS", "SECUNDARIO", 410, 210, 210, 30, False, False)
    Set mBtnCerrar = EstilosUI.RegistrarBoton(Me, cmdCerrar, "CERRAR", "SECUNDARIO", 410, 294, 210, 30, False, True)
    CargarValoresActuales
    ActualizarEstadosCampos ""
    mCargandoValores = False
    Me.Height = ALTO_COMPACTO + mExtraAlto
End Sub
Private Sub CrearSeccionAdmin()
    Dim sep As MSForms.Label
    If mAdminCreado Then Exit Sub
    Set sep = Me.Controls.Add("Forms.Label.1", "lblSepAdmin", True)
    With sep
        .Caption = ""
        .Left = 20
        .Top = 340
        .Width = 600
        .Height = 1
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(85, 50, 115)
    End With
    Set cmdTabAjustes = Me.Controls.Add("Forms.CommandButton.1", "cmdTabAjustes", True)
    Set cmdTabOperacion = Me.Controls.Add("Forms.CommandButton.1", "cmdTabOperacion", True)
    Set cmdTabAuditoria = Me.Controls.Add("Forms.CommandButton.1", "cmdTabAuditoria", True)
    Set mBtnTabAjustes = EstilosUI.RegistrarBoton(Me, cmdTabAjustes, "1. AJUSTES", "PRIMARIO", 20, 348, 194, 24, False, False)
    Set mBtnTabOperacion = EstilosUI.RegistrarBoton(Me, cmdTabOperacion, "2. PERFILES", "SECUNDARIO", 223, 348, 194, 24, False, False)
    Set mBtnTabAuditoria = EstilosUI.RegistrarBoton(Me, cmdTabAuditoria, "3. AUDITORÍA", "SECUNDARIO", 426, 348, 194, 24, False, False)
    mTab1Ini = Me.Controls.Count
    CrearSeccion "lblSec_Param", "PARÁMETROS DE GUARDADO Y LIMPIEZA", 20, 382, 370
    Set txtMaxRuta = CrearCampoRedondeado("lblMaxR", "Máx. caracteres ruta", "txtMaxRuta", 20, 398, 175, 24, mFondoMaxRuta)
    Set txtCorteFila = CrearCampoRedondeado("lblCort", "Fila corte limpieza", "txtCorteFila", 215, 398, 175, 24, mFondoCorteFila)
    CrearSeccion "lblSec_Img", "MEDIDAS DE IMÁGENES (CM)", 20, 446, 370
    Set txtAlto12 = CrearCampoRedondeado("lblA12", "Alto estándar (cm)", "txtAlto12", 20, 462, 82, 24, mFondoAlto12)
    Set txtAncho12 = CrearCampoRedondeado("lblW12", "Ancho estándar (cm)", "txtAncho12", 112, 462, 83, 24, mFondoAncho12)
    Set txtAlto4 = CrearCampoRedondeado("lblA4", "Alto pequeño (cm)", "txtAlto4", 215, 462, 82, 24, mFondoAlto4)
    Set txtAncho4 = CrearCampoRedondeado("lblW4", "Ancho pequeño (cm)", "txtAncho4", 307, 462, 83, 24, mFondoAncho4)
    CrearSeccion "lblSec_Sw", "COMPORTAMIENTO", 410, 382, 210
    Set cmdCtrlV = Me.Controls.Add("Forms.CommandButton.1", "cmdCtrlV", True)
    Set cmdSubcarpeta = Me.Controls.Add("Forms.CommandButton.1", "cmdSubcarpeta", True)
    Set cmdVerificar = Me.Controls.Add("Forms.CommandButton.1", "cmdVerificar", True)
    Set cmdDuotone = Me.Controls.Add("Forms.CommandButton.1", "cmdDuotone", True)
    Set mBtnCtrlV = EstilosUI.RegistrarBoton(Me, cmdCtrlV, "CTRL + V: ACTIVO", "EXITO", 410, 400, 210, 24, False, False)
    Set mBtnSubcarpeta = EstilosUI.RegistrarBoton(Me, cmdSubcarpeta, "SUBCARPETA: SÍ", "EXITO", 410, 428, 210, 24, False, False)
    Set mBtnVerificar = EstilosUI.RegistrarBoton(Me, cmdVerificar, "VERIF. GUARDADO: SÍ", "EXITO", 410, 456, 210, 24, False, False)
    Set mBtnDuotone = EstilosUI.RegistrarBoton(Me, cmdDuotone, "ICONOS DUOTONE: SÍ", "EXITO", 410, 484, 210, 24, False, False)
    Set cmdSeguroLimpieza = Me.Controls.Add("Forms.CommandButton.1", "cmdSeguroLimpieza", True)
    Set mBtnSeguroLimpieza = EstilosUI.RegistrarBoton(Me, cmdSeguroLimpieza, "SEGURO LIMPIEZA: SÍ", "EXITO", 410, 512, 210, 24, False, False)
    mTab1Fin = Me.Controls.Count - 1
    mTab2Ini = Me.Controls.Count
    CrearSeccion "lblSec_Op", "CICLOS Y PERFILES", 20, 382, 370
    Set cmdModoExtendido = Me.Controls.Add("Forms.CommandButton.1", "cmdModoExtendido", True)
    Set cmdPlantillaVis = Me.Controls.Add("Forms.CommandButton.1", "cmdPlantillaVis", True)
    Set cmdCicloForz = Me.Controls.Add("Forms.CommandButton.1", "cmdCicloForz", True)
    Set cmdPerfilActual = Me.Controls.Add("Forms.CommandButton.1", "cmdPerfilActual", True)
    Set cmdClaveRutas = Me.Controls.Add("Forms.CommandButton.1", "cmdClaveRutas", True)
    Set mBtnModoExtendido = EstilosUI.RegistrarBoton(Me, cmdModoExtendido, "MODO EXTENDIDO: NO", "PELIGRO", 20, 400, 180, 24, False, False)
    Set mBtnPlantillaVis = EstilosUI.RegistrarBoton(Me, cmdPlantillaVis, "PLANTILLA: VISIBLE", "EXITO", 210, 400, 180, 24, False, False)
    Set mBtnCicloForz = EstilosUI.RegistrarBoton(Me, cmdCicloForz, "FORZAR CICLO: AUTO", "SECUNDARIO", 20, 428, 370, 24, False, False)
    Set mBtnPerfilActual = EstilosUI.RegistrarBoton(Me, cmdPerfilActual, "PERFIL ACTIVO: AUTO", "SECUNDARIO", 20, 456, 370, 24, False, False)
    Set mBtnClaveRutas = EstilosUI.RegistrarBoton(Me, cmdClaveRutas, "CLAVE RUTAS: " & Mantenimiento.ObtenerClaveHojaPlantilla(), "SECUNDARIO", 20, 484, 370, 24, False, False)
    CrearSeccion "lblSec_Perf", "PERFILES Y SEGURIDAD", 410, 382, 210
    Set cmdExpPerfil = Me.Controls.Add("Forms.CommandButton.1", "cmdExpPerfil", True)
    Set cmdImpPerfil = Me.Controls.Add("Forms.CommandButton.1", "cmdImpPerfil", True)
    Set cmdProbarRutas = Me.Controls.Add("Forms.CommandButton.1", "cmdProbarRutas", True)
    Set cmdCambiarClave = Me.Controls.Add("Forms.CommandButton.1", "cmdCambiarClave", True)
    Set mBtnExpPerfil = EstilosUI.RegistrarBoton(Me, cmdExpPerfil, "EXPORTAR PERFIL", "SECUNDARIO", 410, 400, 210, 24, False, False)
    Set mBtnImpPerfil = EstilosUI.RegistrarBoton(Me, cmdImpPerfil, "IMPORTAR PERFIL", "SECUNDARIO", 410, 428, 210, 24, False, False)
    Set mBtnProbarRutas = EstilosUI.RegistrarBoton(Me, cmdProbarRutas, "PROBAR RUTAS/PERMISOS", "SECUNDARIO", 410, 456, 210, 24, False, False)
    Set mBtnCambiarClave = EstilosUI.RegistrarBoton(Me, cmdCambiarClave, "CAMBIAR CONTRASEÑA", "SECUNDARIO", 410, 484, 210, 24, False, False)
    mTab2Fin = Me.Controls.Count - 1
    mTab3Ini = Me.Controls.Count
    CrearSeccion "lblSec_Bit", "REGISTRO Y DIAGNÓSTICO", 20, 382, 370
    Set cmdBitacora = Me.Controls.Add("Forms.CommandButton.1", "cmdBitacora", True)
    Set cmdLimpiarBitacora = Me.Controls.Add("Forms.CommandButton.1", "cmdLimpiarBitacora", True)
    Set cmdBitacoraPDF = Me.Controls.Add("Forms.CommandButton.1", "cmdBitacoraPDF", True)
    Set cmdExpDiag = Me.Controls.Add("Forms.CommandButton.1", "cmdExpDiag", True)
    Set cmdDiagAvanzado = Me.Controls.Add("Forms.CommandButton.1", "cmdDiagAvanzado", True)
    Set cmdExpModulos = Me.Controls.Add("Forms.CommandButton.1", "cmdExpModulos", True)
    Set mBtnBitacora = EstilosUI.RegistrarBoton(Me, cmdBitacora, "VER HISTORIAL", "SECUNDARIO", 20, 400, 180, 24, False, False)
    Set mBtnLimpiarBitacora = EstilosUI.RegistrarBoton(Me, cmdLimpiarBitacora, "LIMPIAR LOG", "PELIGRO", 210, 400, 180, 24, False, False)
    Set mBtnBitacoraPDF = EstilosUI.RegistrarBoton(Me, cmdBitacoraPDF, "EXPORTAR HISTORIAL PDF", "SECUNDARIO", 20, 428, 180, 24, False, False)
    Set mBtnExpDiag = EstilosUI.RegistrarBoton(Me, cmdExpDiag, "EXPORTAR DIAG. + LOG", "SECUNDARIO", 210, 428, 180, 24, False, False)
    Set mBtnDiagAvanzado = EstilosUI.RegistrarBoton(Me, cmdDiagAvanzado, "ADVANCED DIAGNOSIS", "PRIMARIO", 20, 456, 370, 24, False, False)
    Set mBtnExpModulos = EstilosUI.RegistrarBoton(Me, cmdExpModulos, "EXPORTAR MÓDULOS ZIP", "SECUNDARIO", 20, 484, 370, 24, False, False)
    CrearSeccion "lblSec_Dic", "DICCIONARIO Y FÁBRICA", 410, 382, 210
    Set cmdExpDic = Me.Controls.Add("Forms.CommandButton.1", "cmdExpDic", True)
    Set cmdImpDic = Me.Controls.Add("Forms.CommandButton.1", "cmdImpDic", True)
    Set cmdQuitarPalabra = Me.Controls.Add("Forms.CommandButton.1", "cmdQuitarPalabra", True)
    Set cmdFabrica = Me.Controls.Add("Forms.CommandButton.1", "cmdFabrica", True)
    Set mBtnExpDic = EstilosUI.RegistrarBoton(Me, cmdExpDic, "EXPORTAR DICC. UTF-8", "SECUNDARIO", 410, 400, 210, 24, False, False)
    Set mBtnImpDic = EstilosUI.RegistrarBoton(Me, cmdImpDic, "IMPORTAR DICC. UTF-8", "SECUNDARIO", 410, 428, 210, 24, False, False)
    Set mBtnQuitarPalabra = EstilosUI.RegistrarBoton(Me, cmdQuitarPalabra, "QUITAR PALABRA DICC.", "SECUNDARIO", 410, 456, 210, 24, False, False)
    Set mBtnFabrica = EstilosUI.RegistrarBoton(Me, cmdFabrica, "RESTABLECER FÁBRICA", "PELIGRO", 410, 484, 210, 24, False, False)
    mTab3Fin = Me.Controls.Count - 1
    mAdminCreado = True
End Sub
Private Sub AplicarRangoControles(ByVal idxIni As Long, ByVal idxFin As Long, ByVal mostrar As Boolean)
    Dim i As Long
    Dim ctrl As MSForms.Control
    For i = idxIni To idxFin
        Set ctrl = Me.Controls(i)
        On Error Resume Next
        ctrl.visible = mostrar
        ctrl.Enabled = mostrar
        ctrl.TabStop = mostrar
        On Error GoTo 0
    Next i
End Sub
Private Sub MostrarTabAdmin(ByVal numTab As Long)
    If Not mAdminCreado Then Exit Sub
    If numTab < 1 Or numTab > 3 Then numTab = 1
    mTabAdmin = numTab
    SoltarFocoTexto
    EstilosUI.LimpiarHoverForm Me
    AplicarRangoControles mTab1Ini, mTab1Fin, (mModoAdmin And mTabAdmin = 1)
    AplicarRangoControles mTab2Ini, mTab2Fin, (mModoAdmin And mTabAdmin = 2)
    AplicarRangoControles mTab3Ini, mTab3Fin, (mModoAdmin And mTabAdmin = 3)
    ActualizarBotonesEstado
    Me.Repaint
End Sub
Private Sub EstablecerEstadoControlesAdmin(ByVal activo As Boolean)
    If Not mAdminCreado Then Exit Sub
    cmdTabAjustes.Enabled = activo
    cmdTabAjustes.TabStop = activo
    cmdTabOperacion.Enabled = activo
    cmdTabOperacion.TabStop = activo
    cmdTabAuditoria.Enabled = activo
    cmdTabAuditoria.TabStop = activo
    AplicarRangoControles mTab1Ini, mTab1Fin, (activo And mTabAdmin = 1)
    AplicarRangoControles mTab2Ini, mTab2Fin, (activo And mTabAdmin = 2)
    AplicarRangoControles mTab3Ini, mTab3Fin, (activo And mTabAdmin = 3)
End Sub
Private Sub CentrarEnMonitorActual(ByVal usarMonitorExcel As Boolean)
    #If VBA7 Then
        Dim hForm As LongPtr
        Dim hRef As LongPtr
        Dim hMon As LongPtr
    #Else
        Dim hForm As Long
        Dim hRef As Long
        Dim hMon As Long
    #End If
    Dim mi As MONITORINFO
    Dim rWin As RECT
    Dim wPx As Long
    Dim hPx As Long
    Dim nuevoX As Long
    Dim nuevoY As Long
    DoEvents
    hForm = FindWindowA("ThunderDFrame", Me.Caption)
    If hForm = 0 Then hForm = mHwndForm
    If hForm = 0 Then hForm = GetActiveWindow()
    If hForm = 0 Then Exit Sub
    mHwndForm = hForm
    If usarMonitorExcel Then
        #If VBA7 Then
            hRef = CLngPtr(Application.hwnd)
        #Else
            hRef = Application.hwnd
        #End If
    Else
        hRef = hForm
    End If
    hMon = MonitorFromWindow(hRef, MONITOR_DEFAULTTONEAREST)
    If hMon = 0 Then Exit Sub
    mi.cbSize = Len(mi)
    If GetMonitorInfoA(hMon, mi) = 0 Then Exit Sub
    If GetWindowRect(hForm, rWin) = 0 Then Exit Sub
    wPx = rWin.Right - rWin.Left
    hPx = rWin.Bottom - rWin.Top
    nuevoX = mi.rcWork.Left + (mi.rcWork.Right - mi.rcWork.Left - wPx) \ 2
    nuevoY = mi.rcWork.Top + (mi.rcWork.Bottom - mi.rcWork.Top - hPx) \ 2
    If nuevoX + wPx > mi.rcWork.Right Then nuevoX = mi.rcWork.Right - wPx
    If nuevoY + hPx > mi.rcWork.Bottom Then nuevoY = mi.rcWork.Bottom - hPx
    If nuevoX < mi.rcWork.Left Then nuevoX = mi.rcWork.Left
    If nuevoY < mi.rcWork.Top Then nuevoY = mi.rcWork.Top
    SetWindowPos hForm, 0, nuevoX, nuevoY, 0, 0, SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE
End Sub
Private Sub UserForm_Activate()
    On Error Resume Next
    EstilosUI.AplicarBarraOscura Me, EstilosUI.COLOR_LINEA
    mHwndForm = FindWindowA("ThunderDFrame", Me.Caption)
    If Not mCentradoInicial Then
        mCentradoInicial = True
        CentrarEnMonitorActual True
    End If
    EstilosUI.AplicarFocoInicial Me, txtResp1
    On Error GoTo 0
    ActualizarEstadosCampos "txtResp1"
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub
Private Sub UserForm_Click()
    SoltarFocoTexto
End Sub
Private Sub MostrarClaveAvanzada()
    If txtClaveAdv Is Nothing Then Exit Sub
    txtClaveAdv.Text = ""
    mLblClaveAdv.visible = True
    txtClaveAdv.visible = True
    cmdGuardar.Default = False
    cmdCerrar.Cancel = False
    ActualizarEstadosCampos ""
    On Error Resume Next
    txtClaveAdv.SetFocus
    On Error GoTo 0
End Sub
Private Sub OcultarClaveAvanzada()
    If txtClaveAdv Is Nothing Then Exit Sub
    If txtClaveAdv.visible Then
        txtClaveAdv.Text = ""
        txtClaveAdv.visible = False
        mLblClaveAdv.visible = False
        cmdGuardar.Default = True
        cmdCerrar.Cancel = True
    End If
End Sub
Private Sub ValidarYDesbloquearAdmin()
    Dim clave As String
    clave = txtClaveAdv.Text
    OcultarClaveAvanzada
    SoltarFocoTexto
    If Mantenimiento.ValidarClaveAvanzada(clave) Then
        mModoAdmin = True
        mCargandoValores = True
        CrearSeccionAdmin
        EstablecerEstadoControlesAdmin True
        CargarValoresActuales
        ActualizarEstadosCampos ""
        mCargandoValores = False
        Me.Height = ALTO_ADMIN + mExtraAlto
        CentrarEnMonitorActual False
        Me.Repaint
    Else
        frmDialogoEstado.LanzarMensaje "¡ACCESO DENEGADO!", "CONTRASEÑA INCORRECTA", True
    End If
End Sub
Private Sub ReplegarModoAdmin()
    SoltarFocoTexto
    mModoAdmin = False
    EstablecerEstadoControlesAdmin False
    ActualizarBotonesEstado
    Me.Height = ALTO_COMPACTO + mExtraAlto
    CentrarEnMonitorActual False
    Me.Repaint
End Sub
Private Function EsRutaCarpetaValida(ByVal ruta As String) As Boolean
    Dim r As String
    r = Mantenimiento.NormalizarRutaLocal(ruta)
    If Len(r) = 0 Then
        EsRutaCarpetaValida = True
        Exit Function
    End If
    EsRutaCarpetaValida = Mantenimiento.ExisteCarpetaLocal(r)
End Function
Private Sub SeleccionarCarpetaCampo(ByVal tb As MSForms.TextBox, ByVal nombreCampo As String, ByVal tituloDialogo As String)
    Dim dlg As FileDialog
    Dim rutaActual As String
    If tb Is Nothing Then Exit Sub
    Set dlg = Application.FileDialog(msoFileDialogFolderPicker)
    dlg.Title = tituloDialogo
    dlg.AllowMultiSelect = False
    rutaActual = Mantenimiento.NormalizarRutaLocal(CStr(tb.Text))
    If Len(rutaActual) > 0 Then
        If EsRutaCarpetaValida(rutaActual) Then
            dlg.InitialFileName = rutaActual & IIf(Right$(rutaActual, 1) = "\", "", "\")
        End If
    End If
    If dlg.Show = -1 Then
        tb.Text = dlg.SelectedItems(1)
    End If
    Set dlg = Nothing
    EnfocarDesdeFondo tb, nombreCampo
End Sub
Private Sub CargarValoresActuales()
    Dim nom1 As String, nom2 As String, nom3 As String, nom4 As String
    Dim perfilForz As String
    Dim cicloForz As String
    Dim i As Long
    nom1 = Mantenimiento.ObtenerNombrePerfil(1)
    nom2 = Mantenimiento.ObtenerNombrePerfil(2)
    nom3 = Mantenimiento.ObtenerNombrePerfil(3)
    nom4 = Mantenimiento.ObtenerNombrePerfil(4)
    If Len(nom1) > 0 Then txtResp1.Text = Mantenimiento.ObtenerRespaldoPerfil(nom1)
    If Len(nom2) > 0 Then txtResp2.Text = Mantenimiento.ObtenerRespaldoPerfil(nom2)
    If Len(nom3) > 0 Then txtResp3.Text = Mantenimiento.ObtenerRespaldoPerfil(nom3)
    If Len(nom4) > 0 Then txtResp4.Text = Mantenimiento.ObtenerRespaldoPerfil(nom4)
    If mAdminCreado Then
        txtMaxRuta.Text = CStr(Mantenimiento.ObtenerMaxLongitudRutaLibro())
        txtCorteFila.Text = CStr(Mantenimiento.ObtenerFilaCorteLimpiezaLibro())
        txtAlto12.Text = Replace(CStr(Mantenimiento.ObtenerAltoImg12Cm()), ",", ".")
        txtAncho12.Text = Replace(CStr(Mantenimiento.ObtenerAnchoImg12Cm()), ",", ".")
        txtAlto4.Text = Replace(CStr(Mantenimiento.ObtenerAltoImg4Cm()), ",", ".")
        txtAncho4.Text = Replace(CStr(Mantenimiento.ObtenerAnchoImg4Cm()), ",", ".")
    End If
    mCtrlVActivo = Mantenimiento.ObtenerCtrlVActivoEquipo()
    mSubcarpetaActiva = Mantenimiento.ObtenerCrearSubcarpetaReporteLibro()
    mVerificarActivo = Mantenimiento.ObtenerVerificarPostGuardadoLibro()
    mDuotoneActivo = Mantenimiento.ObtenerIconosDuotoneEquipo()
    mSeguroLimpiezaActivo = Mantenimiento.ObtenerExigirAutosaveLimpiarLibro()
    mModoExtendidoActivo = Mantenimiento.ObtenerModoExtendidoLibro()
    cicloForz = Mantenimiento.ObtenerCicloForzadoLibro()
    If StrComp(cicloForz, "CicloA", vbTextCompare) = 0 Then
        mIdxCicloForzado = 1
    ElseIf StrComp(cicloForz, "CicloB", vbTextCompare) = 0 Then
        mIdxCicloForzado = 2
    Else
        mIdxCicloForzado = 0
    End If
    mPlantillaVisible = Mantenimiento.EsPlantillaVisible()
    mImgSeguirFilaActiva = Mantenimiento.ObtenerImgSeguirFilaLibro()
    mIdxPerfilForzado = 0
    perfilForz = Mantenimiento.ObtenerPerfilForzadoLibro()
    If Len(perfilForz) > 0 Then
        For i = 1 To 4
            If StrComp(Mantenimiento.ObtenerNombrePerfil(i), perfilForz, vbTextCompare) = 0 Then
                mIdxPerfilForzado = i
                Exit For
            End If
        Next i
    End If
    ActualizarBotonesEstado
End Sub
Private Sub ActualizarBotonesEstado()
    Dim nomForz As String
    If Not mBtnTabAjustes Is Nothing Then
        mBtnTabAjustes.SetVariante IIf(mTabAdmin = 1, "PRIMARIO", "SECUNDARIO")
    End If
    If Not mBtnTabOperacion Is Nothing Then
        mBtnTabOperacion.SetVariante IIf(mTabAdmin = 2, "PRIMARIO", "SECUNDARIO")
    End If
    If Not mBtnTabAuditoria Is Nothing Then
        mBtnTabAuditoria.SetVariante IIf(mTabAdmin = 3, "PRIMARIO", "SECUNDARIO")
    End If
    If Not mBtnCtrlV Is Nothing Then
        mBtnCtrlV.SetTexto IIf(mCtrlVActivo, "CTRL + V: ACTIVO", "CTRL + V: PAUSADO")
        mBtnCtrlV.SetVariante IIf(mCtrlVActivo, "EXITO", "PELIGRO")
    End If
    If Not mBtnSubcarpeta Is Nothing Then
        mBtnSubcarpeta.SetTexto IIf(mSubcarpetaActiva, "SUBCARPETA: SÍ", "SUBCARPETA: NO")
        mBtnSubcarpeta.SetVariante IIf(mSubcarpetaActiva, "EXITO", "PELIGRO")
    End If
    If Not mBtnVerificar Is Nothing Then
        mBtnVerificar.SetTexto IIf(mVerificarActivo, "VERIF. GUARDADO: SÍ", "VERIF. GUARDADO: NO")
        mBtnVerificar.SetVariante IIf(mVerificarActivo, "EXITO", "PELIGRO")
    End If
    If Not mBtnDuotone Is Nothing Then
        mBtnDuotone.SetTexto IIf(mDuotoneActivo, "ICONOS DUOTONE: SÍ", "ICONOS DUOTONE: NO")
        mBtnDuotone.SetVariante IIf(mDuotoneActivo, "EXITO", "PELIGRO")
    End If
    If Not mBtnSeguroLimpieza Is Nothing Then
        mBtnSeguroLimpieza.SetTexto IIf(mSeguroLimpiezaActivo, "SEGURO LIMPIEZA: SÍ", "SEGURO LIMPIEZA: NO")
        mBtnSeguroLimpieza.SetVariante IIf(mSeguroLimpiezaActivo, "EXITO", "PELIGRO")
    End If
    If Not mBtnModoExtendido Is Nothing Then
        mBtnModoExtendido.SetTexto IIf(mModoExtendidoActivo, "MODO EXTENDIDO: SÍ", "MODO EXTENDIDO: NO")
        mBtnModoExtendido.SetVariante IIf(mModoExtendidoActivo, "EXITO", "PELIGRO")
    End If
    If Not mBtnCicloForz Is Nothing Then
        Select Case mIdxCicloForzado
            Case 1
                mBtnCicloForz.SetTexto "FORZAR CICLO: CICLO A"
                mBtnCicloForz.SetVariante "PRIMARIO"
            Case 2
                mBtnCicloForz.SetTexto "FORZAR CICLO: CICLO B"
                mBtnCicloForz.SetVariante "PRIMARIO"
            Case Else
                mBtnCicloForz.SetTexto "FORZAR CICLO: AUTO"
                mBtnCicloForz.SetVariante "SECUNDARIO"
        End Select
    End If
    If Not mBtnPlantillaVis Is Nothing Then
        mBtnPlantillaVis.SetTexto IIf(mPlantillaVisible, "PLANTILLA: VISIBLE", "PLANTILLA: OCULTA")
        mBtnPlantillaVis.SetVariante IIf(mPlantillaVisible, "EXITO", "PELIGRO")
    End If
    If Not mBtnPerfilActual Is Nothing Then
        If mIdxPerfilForzado >= 1 And mIdxPerfilForzado <= 4 Then
            nomForz = Mantenimiento.ObtenerNombrePerfil(mIdxPerfilForzado)
        End If
        If Len(nomForz) > 0 Then
            mBtnPerfilActual.SetTexto "PERFIL ACTIVO: " & UCase$(nomForz)
            mBtnPerfilActual.SetVariante "PRIMARIO"
        Else
            mBtnPerfilActual.SetTexto "PERFIL ACTIVO: AUTO"
            mBtnPerfilActual.SetVariante "SECUNDARIO"
        End If
    End If
    If Not mBtnImgSeguirFila Is Nothing Then
        mBtnImgSeguirFila.SetTexto IIf(mImgSeguirFilaActiva, "IMÁGENES SIGUEN FILA: SÍ", "IMÁGENES SIGUEN FILA: NO")
        mBtnImgSeguirFila.SetVariante IIf(mImgSeguirFilaActiva, "EXITO", "PELIGRO")
    End If
    If Not mBtnModoAdmin Is Nothing Then
        mBtnModoAdmin.SetTexto IIf(mModoAdmin, "Admin: ON", "Modo Admin")
        mBtnModoAdmin.SetVariante IIf(mModoAdmin, "EXITO", "SECUNDARIO")
    End If
    If Not mBtnClaveRutas Is Nothing Then
        mBtnClaveRutas.SetTexto "CLAVE RUTAS: " & Mantenimiento.ObtenerClaveHojaPlantilla()
    End If
End Sub
Private Sub ActualizarEstadosCampos(Optional ByVal nombreCampoActivo As String = "")
    Dim clave As Variant
    Dim ctrlFondo As MSForms.Image
    Dim ctrlCampo As MSForms.TextBox
    Dim textoCampo As String
    Dim esCampoRuta As Boolean
    Dim Estado As String
    Dim huboCambio As Boolean
    If mBordesCampo Is Nothing Then Exit Sub
    mCampoActivo = Trim$(nombreCampoActivo)
    For Each clave In mBordesCampo.Keys
        Set ctrlFondo = mBordesCampo.item(clave)
        Set ctrlCampo = Nothing
        On Error Resume Next
        Set ctrlCampo = Me.Controls(CStr(clave))
        On Error GoTo 0
        If Not ctrlCampo Is Nothing And Not ctrlFondo Is Nothing Then
            textoCampo = Trim$(CStr(ctrlCampo.Text))
            esCampoRuta = (Left$(ctrlCampo.Name, 7) = "txtResp")
            If esCampoRuta And Len(textoCampo) > 0 And Not EsRutaCarpetaValida(textoCampo) Then
                Estado = "ERROR"
            ElseIf Len(mCampoActivo) > 0 And StrComp(mCampoActivo, ctrlCampo.Name, vbTextCompare) = 0 Then
                Estado = "FOCUSED"
            ElseIf Len(textoCampo) > 0 Then
                Estado = "FILLED"
            Else
                Estado = "NORMAL"
            End If
            If StrComp(CStr(ctrlFondo.Tag), Estado, vbTextCompare) <> 0 Then
                EstilosUI.AplicarEstadoCampoRedondeado ctrlFondo, Estado, False
                huboCambio = True
            End If
        End If
    Next clave
    If huboCambio Then Me.Repaint
End Sub
Private Sub EnfocarDesdeFondo(ByVal tb As MSForms.TextBox, ByVal nombreCampo As String)
    OcultarClaveAvanzada
    EstilosUI.AplicarFocoInicial Me, tb
    ActualizarEstadosCampos nombreCampo
End Sub
Private Sub EnfocarDesdeEvento(ByVal nombreCampo As String)
    OcultarClaveAvanzada
    ActualizarEstadosCampos nombreCampo
    EstilosUI.SincronizarFocoForm Me
End Sub
Private Sub SoltarFocoTexto()
    OcultarClaveAvanzada
    On Error Resume Next
    If Not mCmdFocoNeutro Is Nothing Then mCmdFocoNeutro.SetFocus
    On Error GoTo 0
    ActualizarEstadosCampos ""
    EstilosUI.SincronizarFocoForm Me
End Sub
Private Sub ProcesarKeyUpBoton(ByVal KeyCode As Long)
    If KeyCode = vbKeyTab Then
        ActualizarEstadosCampos ""
        EstilosUI.SincronizarFocoForm Me
    End If
End Sub
Private Function CrearCampoRedondeado(ByVal nombreLbl As String, ByVal textoLbl As String, ByVal nombreTxt As String, ByVal izq As Single, ByVal arr As Single, ByVal ancho As Single, ByVal alto As Single, ByRef ctrlFondoOut As MSForms.Image) As MSForms.TextBox
    Dim lbl As MSForms.Label
    Dim ctrlFondo As MSForms.Image
    Dim tb As MSForms.TextBox
    Dim topCaja As Single
    Dim altoCaja As Single
    Set lbl = Me.Controls.Add("Forms.Label.1", nombreLbl, True)
    With lbl
        .Caption = textoLbl
        .Left = izq
        .Top = arr
        .Width = ancho
        .Height = 13
        .BackStyle = fmBackStyleTransparent
        .ForeColor = RGB(175, 175, 175)
        .Font.Name = "Segoe UI"
        .Font.Size = 8
    End With
    topCaja = arr + 14
    altoCaja = alto
    If altoCaja < 24 Then altoCaja = 24
    Set ctrlFondo = EstilosUI.CrearControlCampoRedondeado(Me, "img_" & nombreTxt, izq, topCaja, ancho, altoCaja)
    Set tb = Me.Controls.Add("Forms.TextBox.1", nombreTxt, True)
    With tb
        .Left = izq + 4
        .Top = topCaja + 4
        .Width = ancho - 8
        .Height = altoCaja - 8
        .BackColor = RGB(38, 38, 38)
        .ForeColor = RGB(245, 245, 245)
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .ZOrder 0
    End With
    ctrlFondo.ZOrder 1
    Set ctrlFondoOut = ctrlFondo
    mBordesCampo.Add nombreTxt, ctrlFondo
    Set CrearCampoRedondeado = tb
End Function
Private Function CrearSeccion(ByVal nombreCtrl As String, ByVal titulo As String, ByVal izq As Single, ByVal arr As Single, ByVal ancho As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", nombreCtrl, True)
    With lbl
        .Caption = titulo
        .Left = izq
        .Top = arr
        .Width = ancho
        .Height = 14
        .BackStyle = fmBackStyleTransparent
        .ForeColor = RGB(235, 110, 65)
        .Font.Name = "Segoe UI Semibold"
        .Font.Size = 8.5
    End With
    Set CrearSeccion = lbl
End Function
Public Sub cmdTabAjustes_Click()
    If Not mModoAdmin Then Exit Sub
    MostrarTabAdmin 1
End Sub
Public Sub cmdTabOperacion_Click()
    If Not mModoAdmin Then Exit Sub
    MostrarTabAdmin 2
End Sub
Public Sub cmdTabAuditoria_Click()
    If Not mModoAdmin Then Exit Sub
    MostrarTabAdmin 3
End Sub
Public Sub cmdCtrlV_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    mCtrlVActivo = Not mCtrlVActivo
    ActualizarBotonesEstado
End Sub
Public Sub cmdSubcarpeta_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    mSubcarpetaActiva = Not mSubcarpetaActiva
    ActualizarBotonesEstado
End Sub
Public Sub cmdVerificar_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    mVerificarActivo = Not mVerificarActivo
    ActualizarBotonesEstado
End Sub
Public Sub cmdDuotone_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    mDuotoneActivo = Not mDuotoneActivo
    ActualizarBotonesEstado
End Sub
Public Sub cmdSeguroLimpieza_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    mSeguroLimpiezaActivo = Not mSeguroLimpiezaActivo
    ActualizarBotonesEstado
End Sub
Public Sub cmdModoExtendido_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    mModoExtendidoActivo = Not mModoExtendidoActivo
    ActualizarBotonesEstado
End Sub
Public Sub cmdCicloForz_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    mIdxCicloForzado = (mIdxCicloForzado + 1) Mod 3
    ActualizarBotonesEstado
End Sub
Public Sub cmdPlantillaVis_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    mPlantillaVisible = Not mPlantillaVisible
    ActualizarBotonesEstado
End Sub
Public Sub cmdPerfilActual_Click()
    Dim intentos As Long
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    For intentos = 1 To 5
        mIdxPerfilForzado = (mIdxPerfilForzado + 1) Mod 5
        If mIdxPerfilForzado = 0 Then Exit For
        If Len(Mantenimiento.ObtenerNombrePerfil(mIdxPerfilForzado)) > 0 Then Exit For
    Next intentos
    ActualizarBotonesEstado
End Sub
Public Sub cmdExpPerfil_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.ExportarPerfilConfiguracion
End Sub
Public Sub cmdImpPerfil_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    If Mantenimiento.ImportarPerfilConfiguracion() Then
        mCargandoValores = True
        CargarValoresActuales
        ActualizarEstadosCampos ""
        mCargandoValores = False
    End If
End Sub
Public Sub cmdProbarRutas_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.ProbarRutasYPermisos
End Sub
Public Sub cmdCambiarClave_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.CambiarClaveAdmin
End Sub
Public Sub cmdClaveRutas_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.CambiarClavePlantilla
    ActualizarBotonesEstado
End Sub
Public Sub cmdImgSeguirFila_Click()
    SoltarFocoTexto
    mImgSeguirFilaActiva = Not mImgSeguirFilaActiva
    ActualizarBotonesEstado
End Sub
Public Sub cmdModoAdmin_Click()
    If mModoAdmin Then
        ReplegarModoAdmin
    ElseIf Not txtClaveAdv.visible Then
        MostrarClaveAvanzada
    ElseIf Len(Trim$(txtClaveAdv.Text)) = 0 Then
        OcultarClaveAvanzada
    Else
        ValidarYDesbloquearAdmin
    End If
End Sub
Public Sub cmdGuardar_Click()
    Dim nom1 As String, nom2 As String, nom3 As String, nom4 As String
    Dim maxR As Long
    Dim corteF As Long
    Dim a12 As Double, w12 As Double, a4 As Double, w4 As Double
    Dim nomForz As String
    SoltarFocoTexto
    nom1 = Mantenimiento.ObtenerNombrePerfil(1)
    nom2 = Mantenimiento.ObtenerNombrePerfil(2)
    nom3 = Mantenimiento.ObtenerNombrePerfil(3)
    nom4 = Mantenimiento.ObtenerNombrePerfil(4)
    If Len(nom1) > 0 Then Mantenimiento.GuardarRespaldoPerfil nom1, txtResp1.Text
    If Len(nom2) > 0 Then Mantenimiento.GuardarRespaldoPerfil nom2, txtResp2.Text
    If Len(nom3) > 0 Then Mantenimiento.GuardarRespaldoPerfil nom3, txtResp3.Text
    If Len(nom4) > 0 Then Mantenimiento.GuardarRespaldoPerfil nom4, txtResp4.Text
    Mantenimiento.GuardarImgSeguirFilaLibro mImgSeguirFilaActiva
    If mModoAdmin And mAdminCreado Then
        maxR = CLng(Val(Trim$(txtMaxRuta.Text)))
        If maxR < 50 Then maxR = Mantenimiento.DEF_MAX_RUTA
        Mantenimiento.GuardarMaxLongitudRutaLibro maxR
        corteF = CLng(Val(Trim$(txtCorteFila.Text)))
        If corteF < 14 Then corteF = Mantenimiento.DEF_FILA_CORTE_LIMPIEZA
        Mantenimiento.GuardarFilaCorteLimpiezaLibro corteF
        a12 = CDbl(Val(Replace(Trim$(txtAlto12.Text), ",", ".")))
        w12 = CDbl(Val(Replace(Trim$(txtAncho12.Text), ",", ".")))
        a4 = CDbl(Val(Replace(Trim$(txtAlto4.Text), ",", ".")))
        w4 = CDbl(Val(Replace(Trim$(txtAncho4.Text), ",", ".")))
        Mantenimiento.GuardarAltoImg12Cm a12
        Mantenimiento.GuardarAnchoImg12Cm w12
        Mantenimiento.GuardarAltoImg4Cm a4
        Mantenimiento.GuardarAnchoImg4Cm w4
        Mantenimiento.GuardarCrearSubcarpetaReporteLibro mSubcarpetaActiva
        Mantenimiento.GuardarVerificarPostGuardadoLibro mVerificarActivo
        Mantenimiento.GuardarCtrlVActivoEquipo mCtrlVActivo
        Mantenimiento.GuardarIconosDuotoneEquipo mDuotoneActivo
        Mantenimiento.GuardarExigirAutosaveLimpiarLibro mSeguroLimpiezaActivo
        Mantenimiento.GuardarModoExtendidoLibro mModoExtendidoActivo
        Select Case mIdxCicloForzado
            Case 1: Mantenimiento.EstablecerCicloForzadoLibro "CicloA"
            Case 2: Mantenimiento.EstablecerCicloForzadoLibro "CicloB"
            Case Else: Mantenimiento.LimpiarCicloForzadoLibro
        End Select
        Mantenimiento.EstablecerVisibilidadPlantilla mPlantillaVisible
        If mIdxPerfilForzado >= 1 And mIdxPerfilForzado <= 4 Then
            nomForz = Mantenimiento.ObtenerNombrePerfil(mIdxPerfilForzado)
        End If
        Mantenimiento.EstablecerPerfilForzadoLibro nomForz
    End If
    mCargandoValores = True
    CargarValoresActuales
    ActualizarEstadosCampos ""
    mCargandoValores = False
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "CONFIGURACIÓN GUARDADA CORRECTAMENTE", False
End Sub
Public Sub cmdReparar_Click()
    SoltarFocoTexto
    Mantenimiento.RepararEntorno
    mCargandoValores = True
    mCtrlVActivo = Mantenimiento.ObtenerCtrlVActivoEquipo()
    mDuotoneActivo = Mantenimiento.ObtenerIconosDuotoneEquipo()
    mImgSeguirFilaActiva = Mantenimiento.ObtenerImgSeguirFilaLibro()
    ActualizarBotonesEstado
    mCargandoValores = False
End Sub
Public Sub cmdDiagnostico_Click()
    SoltarFocoTexto
    Mantenimiento.DiagnosticoRapido
End Sub
Public Sub cmdLimpiarFormas_Click()
    SoltarFocoTexto
    Mantenimiento.LimpiarFormasResiduales
End Sub
Public Sub cmdExpDic_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Extra.ExportarDiccionarioUTF8
End Sub
Public Sub cmdImpDic_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Extra.ImportarDiccionarioUTF8
End Sub
Public Sub cmdQuitarPalabra_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Extra.EliminarPalabraDiccionario
End Sub
Public Sub cmdBitacora_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.MostrarBitacoraAutosave
End Sub
Public Sub cmdLimpiarBitacora_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.ConfirmarLimpiarBitacora
End Sub
Public Sub cmdBitacoraPDF_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.ExportarBitacoraAutosavePDF
End Sub
Public Sub cmdExpDiag_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.ExportarDiagnosticoYBitacoraTXT
End Sub
Public Sub cmdDiagAvanzado_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.DiagnosticoAvanzado True
End Sub
Public Sub cmdExpModulos_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.ExportarModulosVBAZip
End Sub
Public Sub cmdFabrica_Click()
    If Not mModoAdmin Then Exit Sub
    SoltarFocoTexto
    Mantenimiento.RestablecerValoresFabrica
    mCargandoValores = True
    txtResp1.Text = ""
    txtResp2.Text = ""
    txtResp3.Text = ""
    txtResp4.Text = ""
    CargarValoresActuales
    ActualizarEstadosCampos ""
    mCargandoValores = False
End Sub
Public Sub cmdCerrar_Click()
    Unload Me
End Sub
Private Sub txtClaveAdv_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        ValidarYDesbloquearAdmin
    ElseIf KeyCode = vbKeyEscape Then
        KeyCode = 0
        OcultarClaveAvanzada
    End If
End Sub
Private Sub txtClaveAdv_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub UserForm_Terminate()
    EstilosUI.LimpiarRegistroForm Me
    mModoAdmin = False
    mAdminCreado = False
    mTabAdmin = 1
    mCentradoInicial = False
    mHwndForm = 0
    mCampoActivo = ""
    Set mLblClaveAdv = Nothing
    Set txtClaveAdv = Nothing
    Set mCmdFocoNeutro = Nothing
    Set mBtnTabAjustes = Nothing
    Set mBtnTabOperacion = Nothing
    Set mBtnTabAuditoria = Nothing
    Set mBtnCtrlV = Nothing
    Set mBtnSubcarpeta = Nothing
    Set mBtnVerificar = Nothing
    Set mBtnDuotone = Nothing
    Set mBtnSeguroLimpieza = Nothing
    Set mBtnModoExtendido = Nothing
    Set mBtnCicloForz = Nothing
    Set mBtnPlantillaVis = Nothing
    Set mBtnPerfilActual = Nothing
    Set mBtnExpPerfil = Nothing
    Set mBtnImpPerfil = Nothing
    Set mBtnProbarRutas = Nothing
    Set mBtnCambiarClave = Nothing
    Set mBtnClaveRutas = Nothing
    Set mBtnImgSeguirFila = Nothing
    Set mBtnModoAdmin = Nothing
    Set mBtnGuardar = Nothing
    Set mBtnReparar = Nothing
    Set mBtnDiagnostico = Nothing
    Set mBtnLimpiarFormas = Nothing
    Set mBtnExpDic = Nothing
    Set mBtnImpDic = Nothing
    Set mBtnQuitarPalabra = Nothing
    Set mBtnBitacora = Nothing
    Set mBtnLimpiarBitacora = Nothing
    Set mBtnBitacoraPDF = Nothing
    Set mBtnExpDiag = Nothing
    Set mBtnDiagAvanzado = Nothing
    Set mBtnExpModulos = Nothing
    Set mBtnFabrica = Nothing
    Set mBtnCerrar = Nothing
    Set mFondoResp1 = Nothing
    Set mFondoResp2 = Nothing
    Set mFondoResp3 = Nothing
    Set mFondoResp4 = Nothing
    Set mFondoMaxRuta = Nothing
    Set mFondoCorteFila = Nothing
    Set mFondoAlto12 = Nothing
    Set mFondoAncho12 = Nothing
    Set mFondoAlto4 = Nothing
    Set mFondoAncho4 = Nothing
    Set mBordesCampo = Nothing
End Sub
Private Sub mFondoResp1_Click()
    EnfocarDesdeFondo txtResp1, "txtResp1"
End Sub
Private Sub mFondoResp2_Click()
    EnfocarDesdeFondo txtResp2, "txtResp2"
End Sub
Private Sub mFondoResp3_Click()
    EnfocarDesdeFondo txtResp3, "txtResp3"
End Sub
Private Sub mFondoResp4_Click()
    EnfocarDesdeFondo txtResp4, "txtResp4"
End Sub
Private Sub mFondoResp1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    SeleccionarCarpetaCampo txtResp1, "txtResp1", "Seleccionar carpeta de respaldo 1"
End Sub
Private Sub mFondoResp2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    SeleccionarCarpetaCampo txtResp2, "txtResp2", "Seleccionar carpeta de respaldo 2"
End Sub
Private Sub mFondoResp3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    SeleccionarCarpetaCampo txtResp3, "txtResp3", "Seleccionar carpeta de respaldo 3"
End Sub
Private Sub mFondoResp4_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    SeleccionarCarpetaCampo txtResp4, "txtResp4", "Seleccionar carpeta de respaldo 4"
End Sub
Private Sub mFondoMaxRuta_Click()
    EnfocarDesdeFondo txtMaxRuta, "txtMaxRuta"
End Sub
Private Sub mFondoCorteFila_Click()
    EnfocarDesdeFondo txtCorteFila, "txtCorteFila"
End Sub
Private Sub mFondoAlto12_Click()
    EnfocarDesdeFondo txtAlto12, "txtAlto12"
End Sub
Private Sub mFondoAncho12_Click()
    EnfocarDesdeFondo txtAncho12, "txtAncho12"
End Sub
Private Sub mFondoAlto4_Click()
    EnfocarDesdeFondo txtAlto4, "txtAlto4"
End Sub
Private Sub mFondoAncho4_Click()
    EnfocarDesdeFondo txtAncho4, "txtAncho4"
End Sub
Private Sub mFondoResp1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub mFondoResp2_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub mFondoResp3_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub mFondoResp4_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub mFondoMaxRuta_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub mFondoCorteFila_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub mFondoAlto12_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub mFondoAncho12_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub mFondoAlto4_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub mFondoAncho4_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtResp1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtResp1"
End Sub
Private Sub txtResp1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    SeleccionarCarpetaCampo txtResp1, "txtResp1", "Seleccionar carpeta de respaldo 1"
End Sub
Private Sub txtResp1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtResp1"
End Sub
Private Sub txtResp1_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtResp1"
End Sub
Private Sub txtResp1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtResp2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtResp2"
End Sub
Private Sub txtResp2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    SeleccionarCarpetaCampo txtResp2, "txtResp2", "Seleccionar carpeta de respaldo 2"
End Sub
Private Sub txtResp2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtResp2"
End Sub
Private Sub txtResp2_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtResp2"
End Sub
Private Sub txtResp2_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtResp3_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtResp3"
End Sub
Private Sub txtResp3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    SeleccionarCarpetaCampo txtResp3, "txtResp3", "Seleccionar carpeta de respaldo 3"
End Sub
Private Sub txtResp3_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtResp3"
End Sub
Private Sub txtResp3_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtResp3"
End Sub
Private Sub txtResp3_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtResp4_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtResp4"
End Sub
Private Sub txtResp4_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    SeleccionarCarpetaCampo txtResp4, "txtResp4", "Seleccionar carpeta de respaldo 4"
End Sub
Private Sub txtResp4_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtResp4"
End Sub
Private Sub txtResp4_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtResp4"
End Sub
Private Sub txtResp4_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtMaxRuta_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtMaxRuta"
End Sub
Private Sub txtMaxRuta_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtMaxRuta"
End Sub
Private Sub txtMaxRuta_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtMaxRuta"
End Sub
Private Sub txtMaxRuta_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtCorteFila_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtCorteFila"
End Sub
Private Sub txtCorteFila_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtCorteFila"
End Sub
Private Sub txtCorteFila_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtCorteFila"
End Sub
Private Sub txtCorteFila_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtAlto12_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtAlto12"
End Sub
Private Sub txtAlto12_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtAlto12"
End Sub
Private Sub txtAlto12_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtAlto12"
End Sub
Private Sub txtAlto12_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtAncho12_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtAncho12"
End Sub
Private Sub txtAncho12_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtAncho12"
End Sub
Private Sub txtAncho12_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtAncho12"
End Sub
Private Sub txtAncho12_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtAlto4_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtAlto4"
End Sub
Private Sub txtAlto4_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtAlto4"
End Sub
Private Sub txtAlto4_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtAlto4"
End Sub
Private Sub txtAlto4_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub txtAncho4_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EnfocarDesdeEvento "txtAncho4"
End Sub
Private Sub txtAncho4_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EnfocarDesdeEvento "txtAncho4"
End Sub
Private Sub txtAncho4_Change()
    If Not mCargandoValores Then ActualizarEstadosCampos "txtAncho4"
End Sub
Private Sub txtAncho4_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub
Private Sub cmdTabAjustes_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdTabOperacion_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdTabAuditoria_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdCtrlV_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdSubcarpeta_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdVerificar_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdDuotone_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdSeguroLimpieza_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdModoExtendido_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdCicloForz_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdPlantillaVis_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdPerfilActual_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdExpPerfil_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdImpPerfil_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdProbarRutas_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdCambiarClave_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdClaveRutas_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdImgSeguirFila_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdModoAdmin_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdGuardar_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdReparar_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdDiagnostico_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdLimpiarFormas_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdExpDic_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdImpDic_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdQuitarPalabra_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdBitacora_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdLimpiarBitacora_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdBitacoraPDF_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdExpDiag_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdDiagAvanzado_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdExpModulos_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdFabrica_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub
Private Sub cmdCerrar_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ProcesarKeyUpBoton KeyCode
End Sub

