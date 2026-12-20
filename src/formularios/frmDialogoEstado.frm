VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDialogoEstado 
   Caption         =   "UserForm1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmDialogoEstado.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmDialogoEstado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private WithEvents cmdAceptar As MSForms.CommandButton
Attribute cmdAceptar.VB_VarHelpID = -1
Private mBtnAceptar As clsBotonUI
Private lblBrand As MSForms.Label
Private lblTitle As MSForms.Label
Private lblLine As MSForms.Label
Private lblMensaje As MSForms.Label
Private mEsError As Boolean
Private Sub UserForm_Initialize()
    EstilosUI.ConfigurarVentana Me, "Notificación del Sistema", 445, 210
    EstilosUI.CrearEncabezadoDialogo Me, lblBrand, lblTitle, lblLine, lblMensaje
    Set cmdAceptar = Me.Controls.Add("Forms.CommandButton.1", "cmdAceptar", True)
    Set mBtnAceptar = EstilosUI.RegistrarBoton(Me, cmdAceptar, "ACEPTAR", "EXITO", 275, 130, 135, 32, True, True)
    cmdAceptar.visible = False
End Sub
Private Sub UserForm_Activate()
    Dim colorBarra As Long
    If mEsError Then
        colorBarra = EstilosUI.COLOR_ERROR_HOVER
    Else
        colorBarra = EstilosUI.COLOR_EXITO_HOVER
    End If
    EstilosUI.AplicarBarraOscura Me, colorBarra
    EstilosUI.PosicionarIconoDialogo Me
    EstilosUI.AplicarFocoInicial Me, cmdAceptar
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub
Private Function OptimizarTexto(ByVal texto As String) As String
    Dim s As String
    Dim partes() As String
    Dim i As Long
    Dim res As String
    s = Replace(texto, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    partes = Split(s, vbLf)
    For i = LBound(partes) To UBound(partes)
        partes(i) = Trim$(partes(i))
        Do While InStr(1, partes(i), "  ", vbBinaryCompare) > 0
            partes(i) = Replace(partes(i), "  ", " ")
        Loop
        If Len(partes(i)) > 0 Then
            If Len(res) > 0 Then res = res & vbLf
            res = res & partes(i)
        ElseIf Len(res) > 0 Then
            If Right$(res, 1) <> vbLf Then res = res & vbLf
        End If
    Next i
    Do While Len(res) > 0 And Right$(res, 1) = vbLf
        res = Left$(res, Len(res) - 1)
    Loop
    OptimizarTexto = res
End Function
Public Sub LanzarMensaje(ByVal titulo As String, ByVal texto As String, ByVal EsError As Boolean)
    Dim textoLimpio As String
    Dim tituloLimpio As String
    Dim anchoTitulo As Single
    Dim anchoNatural As Single
    Dim anchoContenido As Single
    Dim anchoUtil As Single
    Dim altoTexto As Single
    Dim topBtn As Single
    Dim extraAncho As Single
    Dim extraAlto As Single
    Dim margen As Single
    Dim izqBtn As Single
    Dim imgBtn As MSForms.Image
    Dim lblBtn As MSForms.Label
    mEsError = EsError
    margen = 20!
    tituloLimpio = Trim$(titulo)
    textoLimpio = OptimizarTexto(texto)
    lblBrand.ForeColor = RGB(245, 245, 245)
    lblLine.Height = 2
    With lblTitle
        .AutoSize = False
        .WordWrap = False
        .Caption = tituloLimpio
        .AutoSize = True
        anchoTitulo = .Width
        .AutoSize = False
    End With
    With lblMensaje
        .AutoSize = False
        .WordWrap = False
        .Caption = textoLimpio
        .AutoSize = True
        anchoNatural = .Width
    End With
    If InStr(1, textoLimpio, vbLf, vbBinaryCompare) > 0 Then
        anchoContenido = anchoNatural + 10!
    ElseIf anchoNatural <= 310! Then
        anchoContenido = anchoNatural + 10!
    ElseIf anchoNatural <= 680! Then
        anchoContenido = (anchoNatural / 2!) + 48!
    Else
        anchoContenido = 460!
    End If
    If anchoContenido < anchoTitulo + 56! Then anchoContenido = anchoTitulo + 56!
    If anchoContenido < 300! Then anchoContenido = 300!
    If anchoContenido > 480! Then anchoContenido = 480!
    With lblMensaje
        .AutoSize = False
        .WordWrap = True
        .Width = anchoContenido
        .Height = 14!
        .Caption = textoLimpio
        .AutoSize = True
        If .Width > anchoContenido Then
            anchoContenido = .Width
            If anchoContenido > 540! Then anchoContenido = 540!
        End If
        altoTexto = .Height + 6!
        If altoTexto < 28! Then altoTexto = 28!
        .AutoSize = False
        .Width = anchoContenido
        .Height = altoTexto
    End With
    extraAncho = Me.Width - Me.InsideWidth
    extraAlto = Me.Height - Me.InsideHeight
    If extraAncho < 0! Then extraAncho = 0!
    If extraAlto < 0! Then extraAlto = 0!
    Me.Width = anchoContenido + (margen * 2!) + extraAncho
    anchoUtil = Me.InsideWidth - (margen * 2!)
    If anchoUtil < 260! Then anchoUtil = anchoContenido
    lblTitle.Left = margen
    lblTitle.Width = anchoUtil - 52!
    lblLine.Left = margen
    lblLine.Width = anchoUtil
    lblMensaje.Left = margen
    lblMensaje.Top = 72!
    lblMensaje.Width = anchoUtil
    lblMensaje.Height = altoTexto
    topBtn = lblMensaje.Top + lblMensaje.Height + 16!
    Me.Height = topBtn + 32! + 18! + extraAlto
    If EsError Then
        Me.Caption = "Error del Sistema"
        lblTitle.ForeColor = EstilosUI.COLOR_ERROR_TEXTO
        lblLine.BackColor = EstilosUI.COLOR_ERROR_HOVER
        If Not mBtnAceptar Is Nothing Then mBtnAceptar.SetVariante "PELIGRO"
    Else
        Me.Caption = "Notificación del Sistema"
        lblTitle.ForeColor = EstilosUI.COLOR_EXITO_TEXTO
        lblLine.BackColor = EstilosUI.COLOR_EXITO_HOVER
        If Not mBtnAceptar Is Nothing Then mBtnAceptar.SetVariante "EXITO"
    End If
    EstilosUI.EstablecerIconoEstado Me, EsError
    EstilosUI.PosicionarIconoDialogo Me
    izqBtn = Me.InsideWidth - margen - 135!
    If izqBtn < margen Then izqBtn = margen
    On Error Resume Next
    If Not cmdAceptar Is Nothing Then
        cmdAceptar.Left = izqBtn
        cmdAceptar.Top = topBtn
        cmdAceptar.visible = False
    End If
    Set imgBtn = Me.Controls("imgBtn_cmdAceptar")
    Set lblBtn = Me.Controls("lblBtn_cmdAceptar")
    If Not imgBtn Is Nothing Then
        imgBtn.Left = izqBtn
        imgBtn.Top = topBtn
        imgBtn.ZOrder 1
    End If
    If Not lblBtn Is Nothing Then
        lblBtn.Left = izqBtn
        lblBtn.Top = topBtn + (32! - 15!) / 2!
        lblBtn.ZOrder 0
    End If
    If Not mBtnAceptar Is Nothing Then mBtnAceptar.Renderizar
    On Error GoTo 0
    Me.Show
End Sub
Public Sub cmdAceptar_Click()
    Me.Hide
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
Private Sub UserForm_Terminate()
    EstilosUI.LimpiarRegistroForm Me
    Set mBtnAceptar = Nothing
End Sub

