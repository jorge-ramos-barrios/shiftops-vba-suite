VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsItemAtajo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mImgTecla As MSForms.Image
Attribute mImgTecla.VB_VarHelpID = -1
Private WithEvents mLblTecla As MSForms.Label
Attribute mLblTecla.VB_VarHelpID = -1
Private WithEvents mLblDesc As MSForms.Label
Attribute mLblDesc.VB_VarHelpID = -1
Private mPadre As frmPaletaComandos
Private mMacro As String
Private mAncho As Single
Private mAlto As Single
Private mEstado As String
Public Sub Configurar( _
    ByVal padre As frmPaletaComandos, _
    ByVal imgTecla As MSForms.Image, _
    ByVal lblTecla As MSForms.Label, _
    ByVal lblDesc As MSForms.Label, _
    ByVal anchoPill As Single, _
    ByVal altoPill As Single, _
    ByVal nombreMacro As String)

    Set mPadre = padre
    Set mImgTecla = imgTecla
    Set mLblTecla = lblTecla
    Set mLblDesc = lblDesc
    mAncho = anchoPill
    mAlto = altoPill
    mMacro = nombreMacro
    mEstado = ""

    mImgTecla.ZOrder 1
    mLblTecla.ZOrder 0

    SetEstado "NORMAL"
End Sub
Public Sub SetEstado(ByVal NuevoEstado As String)
    Dim est As String
    Dim pic As StdPicture

    est = UCase$(Trim$(NuevoEstado))
    If mEstado = est Then Exit Sub
    mEstado = est

    If Not mImgTecla Is Nothing Then
        Set pic = EstilosUI.ObtenerBitmapBoton("PRIMARIO", mEstado, mAncho, mAlto)
        If Not pic Is Nothing Then Set mImgTecla.Picture = pic
    End If

    If Not mLblTecla Is Nothing Then
        If mEstado = "HOVER" Or mEstado = "PRESSED" Then
            mLblTecla.ForeColor = RGB(255, 255, 255)
        Else
            mLblTecla.ForeColor = RGB(242, 242, 242)
        End If
    End If

    If Not mLblDesc Is Nothing Then
        If mEstado = "HOVER" Or mEstado = "PRESSED" Then
            mLblDesc.ForeColor = RGB(255, 255, 255)
            mLblDesc.Font.Underline = True
        Else
            mLblDesc.ForeColor = RGB(205, 205, 205)
            mLblDesc.Font.Underline = False
        End If
    End If
End Sub
Public Sub Liberar()
    Set mPadre = Nothing
    Set mImgTecla = Nothing
    Set mLblTecla = Nothing
    Set mLblDesc = Nothing
End Sub
Private Sub mImgTecla_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mPadre Is Nothing Then mPadre.MarcarHover Me
End Sub
Private Sub mLblTecla_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mPadre Is Nothing Then mPadre.MarcarHover Me
End Sub
Private Sub mLblDesc_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mPadre Is Nothing Then mPadre.MarcarHover Me
End Sub
Private Sub mImgTecla_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then SetEstado "PRESSED"
End Sub
Private Sub mLblTecla_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then SetEstado "PRESSED"
End Sub
Private Sub mLblDesc_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then SetEstado "PRESSED"
End Sub
Private Sub mImgTecla_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then ManejarSoltar mImgTecla, X, Y
End Sub
Private Sub mLblTecla_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then ManejarSoltar mLblTecla, X, Y
End Sub
Private Sub mLblDesc_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then ManejarSoltar mLblDesc, X, Y
End Sub
Private Sub ManejarSoltar(ByVal ctrl As MSForms.Control, ByVal X As Single, ByVal Y As Single)
    If X >= 0 And X <= ctrl.Width And Y >= 0 And Y <= ctrl.Height Then
        SetEstado "HOVER"
        If Not mPadre Is Nothing Then mPadre.EjecutarAtajoDesdeUI mMacro
    Else
        SetEstado "NORMAL"
    End If
End Sub
