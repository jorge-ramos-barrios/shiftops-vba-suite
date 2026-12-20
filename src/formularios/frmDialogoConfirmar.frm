VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDialogoConfirmar 
   Caption         =   "frmDialogoConfirmar"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmDialogoConfirmar.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmDialogoConfirmar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private WithEvents cmdSi As MSForms.CommandButton
Attribute cmdSi.VB_VarHelpID = -1
Private WithEvents cmdNo As MSForms.CommandButton
Attribute cmdNo.VB_VarHelpID = -1
Private lblBrand As MSForms.Label
Private lblTitle As MSForms.Label
Private lblLine As MSForms.Label
Private lblMensaje As MSForms.Label
Private mEsDestructiva As Boolean
Private mBtnSi As clsBotonUI
Private mBtnNo As clsBotonUI
Public Respuesta As Boolean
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
Private Sub PosicionarIcono()
    EstilosUI.PosicionarIconoDialogo Me
End Sub
Public Function Preguntar(ByVal titulo As String, ByVal texto As String, _
                          Optional ByVal TextoBotonSi As String = "SÍ, CONTINUAR", _
                          Optional ByVal TextoBotonNo As String = "CANCELAR", _
                          Optional ByVal EsDestructiva As Boolean = False) As Boolean
    Dim tituloLimpio As String
    Dim textoLimpio As String
    Dim txtSi As String
    Dim txtNo As String
    Dim anchoTitulo As Single
    Dim anchoNatural As Single
    Dim anchoContenido As Single
    Dim anchoUtil As Single
    Dim altoTexto As Single
    Dim extraAncho As Single
    Dim extraAlto As Single
    Dim margen As Single
    Dim topBtn As Single
    Dim anchoBtn As Single
    Dim izqSi As Single
    Dim izqNo As Single
    Dim varianteSi As String
    Respuesta = False
    mEsDestructiva = EsDestructiva
    margen = 20!
    tituloLimpio = Trim$(titulo)
    textoLimpio = OptimizarTexto(texto)
    txtSi = UCase$(Trim$(TextoBotonSi))
    txtNo = UCase$(Trim$(TextoBotonNo))
    lblBrand.ForeColor = RGB(245, 245, 245)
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
        anchoContenido = anchoNatural + 14!
    ElseIf anchoNatural <= 320! Then
        anchoContenido = anchoNatural + 14!
    ElseIf anchoNatural <= 720! Then
        anchoContenido = (anchoNatural / 2!) + 52!
    Else
        anchoContenido = 460!
    End If
    If anchoContenido < anchoTitulo + 56! Then anchoContenido = anchoTitulo + 56!
    If anchoContenido < 310! Then anchoContenido = 310!
    If anchoContenido > 480! Then anchoContenido = 480!
    With lblMensaje
        .AutoSize = False
        .WordWrap = True
        .Width = anchoContenido
        .Height = 14!
        .Caption = textoLimpio
        .AutoSize = True
        If .Width > anchoContenido Then
            anchoContenido = .Width + 12!
            If anchoContenido > 540! Then anchoContenido = 540!
        End If
        altoTexto = .Height + 10!
        If altoTexto < 30! Then altoTexto = 30!
        .AutoSize = False
    End With
    extraAncho = Me.Width - Me.InsideWidth
    extraAlto = Me.Height - Me.InsideHeight
    If extraAncho < 0! Then extraAncho = 0!
    If extraAlto < 0! Then extraAlto = 0!
    Me.Width = anchoContenido + 12! + (margen * 2!) + extraAncho
    anchoUtil = Me.InsideWidth - (margen * 2!)
    If anchoUtil < 310! Then anchoUtil = anchoContenido + 12!
    lblTitle.Left = margen
    lblTitle.Width = anchoUtil - 52!
    lblLine.Left = margen
    lblLine.Width = anchoUtil
    lblMensaje.Left = margen
    lblMensaje.Top = 72!
    lblMensaje.Width = anchoUtil
    lblMensaje.Height = altoTexto
    topBtn = lblMensaje.Top + lblMensaje.Height + 18!
    Me.Height = topBtn + 32! + 20! + extraAlto
    anchoBtn = (anchoUtil - 14!) / 2!
    If anchoBtn > 190! Then anchoBtn = 190!
    If anchoBtn < 135! Then anchoBtn = 135!
    izqNo = margen + anchoUtil - anchoBtn
    izqSi = izqNo - 14! - anchoBtn
    If EsDestructiva Then
        Me.Caption = "Advertencia"
        lblTitle.ForeColor = EstilosUI.COLOR_ADVERTENCIA_TEXTO
        lblLine.BackColor = EstilosUI.COLOR_ADVERTENCIA
        lblLine.Height = 2
        varianteSi = "PELIGRO"
    Else
        Me.Caption = "Confirmación"
        lblTitle.ForeColor = RGB(240, 240, 240)
        lblLine.BackColor = EstilosUI.COLOR_LINEA
        lblLine.Height = 1
        varianteSi = "PRIMARIO"
    End If
    Set mBtnSi = EstilosUI.RegistrarBoton(Me, cmdSi, txtSi, varianteSi, izqSi, topBtn, anchoBtn, 32, Not EsDestructiva, False)
    Set mBtnNo = EstilosUI.RegistrarBoton(Me, cmdNo, txtNo, "SECUNDARIO", izqNo, topBtn, anchoBtn, 32, EsDestructiva, True)
    If EsDestructiva Then
        cmdNo.TabIndex = 0
        cmdSi.TabIndex = 1
    Else
        cmdSi.TabIndex = 0
        cmdNo.TabIndex = 1
    End If
    EstilosUI.EstablecerIconoAdvertencia Me, EsDestructiva
    PosicionarIcono
    Me.Show
    Preguntar = Respuesta
    Unload Me
End Function
Private Sub UserForm_Initialize()
    EstilosUI.ConfigurarVentana Me, "Confirmación", 360, 195
    EstilosUI.CrearEncabezadoDialogo Me, lblBrand, lblTitle, lblLine, lblMensaje
    Set cmdSi = Me.Controls.Add("Forms.CommandButton.1", "cmdSi", True)
    Set cmdNo = Me.Controls.Add("Forms.CommandButton.1", "cmdNo", True)
End Sub
Private Sub UserForm_Activate()
    EstilosUI.AplicarBarraOscura Me, IIf(mEsDestructiva, EstilosUI.COLOR_ADVERTENCIA, EstilosUI.COLOR_LINEA)
    PosicionarIcono
    If mEsDestructiva Then
        EstilosUI.AplicarFocoInicial Me, cmdNo
    Else
        EstilosUI.AplicarFocoInicial Me, cmdSi
    End If
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Respuesta = False
        Me.Hide
    End If
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub
Private Sub UserForm_Terminate()
    EstilosUI.LimpiarRegistroForm Me
    Set mBtnSi = Nothing
    Set mBtnNo = Nothing
End Sub
Public Sub cmdSi_Click()
    Respuesta = True
    Me.Hide
End Sub
Public Sub cmdNo_Click()
    Respuesta = False
    Me.Hide
End Sub


