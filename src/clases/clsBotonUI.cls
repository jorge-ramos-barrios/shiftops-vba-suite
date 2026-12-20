VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsBotonUI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents imgFondo As MSForms.Image
Attribute imgFondo.VB_VarHelpID = -1
Public WithEvents lblTexto As MSForms.Label
Attribute lblTexto.VB_VarHelpID = -1
Public WithEvents cmdOriginal As MSForms.CommandButton
Attribute cmdOriginal.VB_VarHelpID = -1
Private mHostForm As Object
Private mVariante As String
Private mTexto As String
Private mIzq As Single
Private mSup As Single
Private mAncho As Single
Private mAlto As Single
Private mEstado As String
Private mTieneFocoTeclado As Boolean
Private mActivo As Boolean
Public Property Get nombreCmd() As String
    If Not cmdOriginal Is Nothing Then nombreCmd = cmdOriginal.Name
End Property
Public Property Get CmdControl() As MSForms.CommandButton
    Set CmdControl = cmdOriginal
End Property
Public Property Get EstadoActual() As String
    EstadoActual = mEstado
End Property
Public Sub Inicializar( _
    ByVal HostForm As Object, _
    ByVal CmdBase As MSForms.CommandButton, _
    ByVal imgControl As MSForms.Image, _
    ByVal lblControl As MSForms.Label, _
    ByVal texto As String, _
    ByVal Variante As String, _
    ByVal izq As Single, _
    ByVal Sup As Single, _
    ByVal ancho As Single, _
    ByVal alto As Single)
    Set mHostForm = HostForm
    Set cmdOriginal = CmdBase
    Set imgFondo = imgControl
    Set lblTexto = lblControl
    mTexto = texto
    mVariante = UCase$(Trim$(Variante))
    mIzq = izq
    mSup = Sup
    mAncho = ancho
    mAlto = alto
    mEstado = "NORMAL"
    mTieneFocoTeclado = False
    mActivo = True
    If Not cmdOriginal Is Nothing Then
        cmdOriginal.Left = -2000
        cmdOriginal.Top = -2000
        cmdOriginal.Width = 10
        cmdOriginal.Height = 10
        cmdOriginal.TabStop = True
        cmdOriginal.TakeFocusOnClick = False
    End If
    If Not imgFondo Is Nothing Then
        imgFondo.Left = mIzq
        imgFondo.Top = mSup
        imgFondo.Width = mAncho
        imgFondo.Height = mAlto
        imgFondo.PictureSizeMode = fmPictureSizeModeStretch
        imgFondo.BorderStyle = fmBorderStyleNone
        imgFondo.BackStyle = fmBackStyleOpaque
        imgFondo.BackColor = EstilosUI.COLOR_FONDO
        imgFondo.ZOrder 1
    End If
    If Not lblTexto Is Nothing Then
        Dim altoTexto As Single
        altoTexto = 15
        lblTexto.Left = mIzq
        lblTexto.Top = mSup + (mAlto - altoTexto) / 2
        lblTexto.Width = mAncho
        lblTexto.Height = altoTexto
        lblTexto.Caption = mTexto
        lblTexto.BackStyle = fmBackStyleTransparent
        lblTexto.BorderStyle = fmBorderStyleNone
        lblTexto.TextAlign = fmTextAlignCenter
        lblTexto.Font.Name = "Segoe UI Semibold"
        lblTexto.Font.Size = 10
        lblTexto.Font.Bold = False
        lblTexto.ForeColor = RGB(245, 245, 245)
        lblTexto.ZOrder 0
    End If
    Renderizar
End Sub
Public Sub SetTexto(ByVal NuevoTexto As String)
    If mTexto = NuevoTexto Then Exit Sub
    mTexto = NuevoTexto
    If Not cmdOriginal Is Nothing Then cmdOriginal.Caption = NuevoTexto
    Renderizar
End Sub
Public Sub SetVariante(ByVal NuevaVariante As String)
    Dim v As String
    v = UCase$(Trim$(NuevaVariante))
    If mVariante = v Then Exit Sub
    mVariante = v
    Renderizar
End Sub
Public Sub SetEstado(ByVal NuevoEstado As String)
    If Not mActivo Then Exit Sub
    Dim est As String
    est = UCase$(Trim$(NuevoEstado))
    If mEstado = est Then Exit Sub
    mEstado = est
    Renderizar
End Sub
Public Sub RefrescarEstadoDesdeFoco()
    If Not mActivo Then Exit Sub
    If mTieneFocoTeclado Then
        SetEstado "FOCUSED"
    Else
        SetEstado "NORMAL"
    End If
End Sub
Public Sub SalirDeHover(ByVal nombreControlActivo As String)
    On Error GoTo SalirSeguro
    If Not mActivo Then Exit Sub
    If Not cmdOriginal Is Nothing And Len(nombreControlActivo) > 0 Then
        mTieneFocoTeclado = (StrComp(cmdOriginal.Name, nombreControlActivo, vbTextCompare) = 0)
    Else
        mTieneFocoTeclado = False
    End If
    RefrescarEstadoDesdeFoco
SalirSeguro:
End Sub
Public Sub ActualizarFocoPorNombre(ByVal nombreControlActivo As String)
    On Error GoTo SalirSeguro
    If Not mActivo Then Exit Sub
    If mEstado = "PRESSED" Then Exit Sub
    If Not cmdOriginal Is Nothing And Len(nombreControlActivo) > 0 Then
        mTieneFocoTeclado = (StrComp(cmdOriginal.Name, nombreControlActivo, vbTextCompare) = 0)
    Else
        mTieneFocoTeclado = False
    End If
    If mEstado = "HOVER" Then Exit Sub
    RefrescarEstadoDesdeFoco
SalirSeguro:
End Sub
Public Function ContienePunto(ByVal X As Single, ByVal Y As Single) As Boolean
    ContienePunto = (X >= mIzq And X <= (mIzq + mAncho) And Y >= mSup And Y <= (mSup + mAlto))
End Function
Public Sub Renderizar()
    If imgFondo Is Nothing Then Exit Sub
    Dim pic As StdPicture
    Dim nuevoColor As Long
    Set pic = EstilosUI.ObtenerBitmapBoton(mVariante, mEstado, mAncho, mAlto)
    If Not pic Is Nothing Then
        Set imgFondo.Picture = pic
    End If
    If Not lblTexto Is Nothing Then
        If lblTexto.Caption <> mTexto Then
            lblTexto.Caption = mTexto
        End If
        If mEstado = "HOVER" Or mEstado = "PRESSED" Or mEstado = "FOCUSED" Then
            nuevoColor = RGB(255, 255, 255)
        Else
            Select Case mVariante
                Case "SECUNDARIO"
                    nuevoColor = RGB(226, 214, 242)
                Case "EXITO"
                    nuevoColor = RGB(220, 252, 231)
                Case "PELIGRO"
                    nuevoColor = RGB(254, 226, 226)
                Case Else
                    nuevoColor = RGB(242, 242, 242)
            End Select
        End If
        If lblTexto.ForeColor <> nuevoColor Then
            lblTexto.ForeColor = nuevoColor
        End If
    End If
End Sub
Private Sub cmdOriginal_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Dim k As Long
    k = KeyCode
    If k = vbKeyLeft Or k = vbKeyRight Or k = vbKeyUp Or k = vbKeyDown Then
        KeyCode = 0
        EstilosUI.MoverFocoPorFlecha mHostForm, cmdOriginal, k, Shift
    End If
End Sub
Private Sub imgFondo_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 0 Then EstilosUI.NotificarHoverBoton Me
End Sub
Private Sub lblTexto_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 0 Then EstilosUI.NotificarHoverBoton Me
End Sub
Private Sub imgFondo_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then SetEstado "PRESSED"
End Sub
Private Sub lblTexto_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then SetEstado "PRESSED"
End Sub
Private Sub imgFondo_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then
        ResolverEstadoTrasSoltar mIzq + X, mSup + Y
        DispararClick
    End If
End Sub
Private Sub lblTexto_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then
        ResolverEstadoTrasSoltar mIzq + X, mSup + Y
        DispararClick
    End If
End Sub
Private Sub ResolverEstadoTrasSoltar(ByVal absX As Single, ByVal absY As Single)
    If ContienePunto(absX, absY) Then
        SetEstado "HOVER"
    Else
        If Not mHostForm Is Nothing Then
            EstilosUI.LimpiarHoverForm mHostForm
        Else
            mEstado = "NORMAL"
            RefrescarEstadoDesdeFoco
        End If
    End If
End Sub
Private Sub DispararClick()
    If Not mHostForm Is Nothing And Not cmdOriginal Is Nothing Then
        On Error Resume Next
        CallByName mHostForm, cmdOriginal.Name & "_Click", VbMethod
        On Error GoTo 0
    End If
End Sub


