Attribute VB_Name = "EstilosUI"
Option Explicit
#If VBA7 Then
    Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
    Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As LongPtr, ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
    Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long
    Private Declare PtrSafe Function OleCreatePictureIndirect Lib "oleaut32" (ByRef lpPictDesc As PictDescBmp, ByRef riid As GUID, ByVal fOwn As Long, ByRef lplpvObj As StdPicture) As Long
    Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus" (ByRef token As LongPtr, ByRef inputbuf As GdiplusStartupInput, Optional ByVal outputbuf As LongPtr = 0) As Long
    Private Declare PtrSafe Sub GdiplusShutdown Lib "gdiplus" (ByVal token As LongPtr)
    Private Declare PtrSafe Function GdipCreateBitmapFromScan0 Lib "gdiplus" (ByVal Width As Long, ByVal Height As Long, ByVal Stride As Long, ByVal PixelFormat As Long, ByVal Scan0 As LongPtr, ByRef Bitmap As LongPtr) As Long
    Private Declare PtrSafe Function GdipGetImageGraphicsContext Lib "gdiplus" (ByVal Image As LongPtr, ByRef Graphics As LongPtr) As Long
    Private Declare PtrSafe Function GdipSetSmoothingMode Lib "gdiplus" (ByVal Graphics As LongPtr, ByVal SmoothingMode As Long) As Long
    Private Declare PtrSafe Function GdipGraphicsClear Lib "gdiplus" (ByVal Graphics As LongPtr, ByVal Color As Long) As Long
    Private Declare PtrSafe Function GdipCreatePath Lib "gdiplus" (ByVal FillMode As Long, ByRef Path As LongPtr) As Long
    Private Declare PtrSafe Function GdipStartPathFigure Lib "gdiplus" (ByVal Path As LongPtr) As Long
    Private Declare PtrSafe Function GdipAddPathArc Lib "gdiplus" (ByVal Path As LongPtr, ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single, ByVal startAngle As Single, ByVal sweepAngle As Single) As Long
    Private Declare PtrSafe Function GdipAddPathBezier Lib "gdiplus" (ByVal Path As LongPtr, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single, ByVal x3 As Single, ByVal y3 As Single, ByVal x4 As Single, ByVal y4 As Single) As Long
    Private Declare PtrSafe Function GdipAddPathLine Lib "gdiplus" (ByVal Path As LongPtr, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single) As Long
    Private Declare PtrSafe Function GdipClosePathFigure Lib "gdiplus" (ByVal Path As LongPtr) As Long
    Private Declare PtrSafe Function GdipCreateLineBrush Lib "gdiplus" (ByRef Point1 As PointF, ByRef Point2 As PointF, ByVal Color1 As Long, ByVal Color2 As Long, ByVal WrapMode As Long, ByRef LineGradient As LongPtr) As Long
    Private Declare PtrSafe Function GdipCreateSolidFill Lib "gdiplus" (ByVal Color As Long, ByRef Brush As LongPtr) As Long
    Private Declare PtrSafe Function GdipCreatePen1 Lib "gdiplus" (ByVal Color As Long, ByVal Width As Single, ByVal Unit As Long, ByRef Pen As LongPtr) As Long
    Private Declare PtrSafe Function GdipCreatePen2 Lib "gdiplus" (ByVal Brush As LongPtr, ByVal Width As Single, ByVal Unit As Long, ByRef Pen As LongPtr) As Long
    Private Declare PtrSafe Function GdipSetPenStartCap Lib "gdiplus" (ByVal Pen As LongPtr, ByVal startCap As Long) As Long
    Private Declare PtrSafe Function GdipSetPenEndCap Lib "gdiplus" (ByVal Pen As LongPtr, ByVal endCap As Long) As Long
    Private Declare PtrSafe Function GdipFillPath Lib "gdiplus" (ByVal Graphics As LongPtr, ByVal Brush As LongPtr, ByVal Path As LongPtr) As Long
    Private Declare PtrSafe Function GdipDrawPath Lib "gdiplus" (ByVal Graphics As LongPtr, ByVal Pen As LongPtr, ByVal Path As LongPtr) As Long
    Private Declare PtrSafe Function GdipFillRectangle Lib "gdiplus" (ByVal Graphics As LongPtr, ByVal Brush As LongPtr, ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single) As Long
    Private Declare PtrSafe Function GdipFillEllipse Lib "gdiplus" (ByVal Graphics As LongPtr, ByVal Brush As LongPtr, ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single) As Long
    Private Declare PtrSafe Function GdipDrawLine Lib "gdiplus" (ByVal Graphics As LongPtr, ByVal Pen As LongPtr, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single) As Long
    Private Declare PtrSafe Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal Bitmap As LongPtr, ByRef hbmReturn As LongPtr, ByVal background As Long) As Long
    Private Declare PtrSafe Function GdipDeletePath Lib "gdiplus" (ByVal Path As LongPtr) As Long
    Private Declare PtrSafe Function GdipDeleteBrush Lib "gdiplus" (ByVal Brush As LongPtr) As Long
    Private Declare PtrSafe Function GdipDeletePen Lib "gdiplus" (ByVal Pen As LongPtr) As Long
    Private Declare PtrSafe Function GdipDeleteGraphics Lib "gdiplus" (ByVal Graphics As LongPtr) As Long
    Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus" (ByVal Image As LongPtr) As Long
#Else
    Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Private Declare Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As Long, ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
    Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
    Private Declare Function OleCreatePictureIndirect Lib "oleaut32" (ByRef lpPictDesc As PictDescBmp, ByRef riid As GUID, ByVal fOwn As Long, ByRef lplpvObj As StdPicture) As Long
    Private Declare Function GdiplusStartup Lib "gdiplus" (ByRef token As Long, ByRef inputbuf As GdiplusStartupInput, Optional ByVal outputbuf As Long = 0) As Long
    Private Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal token As Long)
    Private Declare Function GdipCreateBitmapFromScan0 Lib "gdiplus" (ByVal Width As Long, ByVal Height As Long, ByVal Stride As Long, ByVal PixelFormat As Long, ByVal Scan0 As Long, ByRef Bitmap As Long) As Long
    Private Declare Function GdipGetImageGraphicsContext Lib "gdiplus" (ByVal Image As Long, ByRef Graphics As Long) As Long
    Private Declare Function GdipSetSmoothingMode Lib "gdiplus" (ByVal Graphics As Long, ByVal SmoothingMode As Long) As Long
    Private Declare Function GdipGraphicsClear Lib "gdiplus" (ByVal Graphics As Long, ByVal Color As Long) As Long
    Private Declare Function GdipCreatePath Lib "gdiplus" (ByVal FillMode As Long, ByRef Path As Long) As Long
    Private Declare Function GdipStartPathFigure Lib "gdiplus" (ByVal Path As Long) As Long
    Private Declare Function GdipAddPathArc Lib "gdiplus" (ByVal Path As Long, ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single, ByVal startAngle As Single, ByVal sweepAngle As Single) As Long
    Private Declare Function GdipAddPathBezier Lib "gdiplus" (ByVal Path As Long, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single, ByVal x3 As Single, ByVal y3 As Single, ByVal x4 As Single, ByVal y4 As Single) As Long
    Private Declare Function GdipAddPathLine Lib "gdiplus" (ByVal Path As Long, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single) As Long
    Private Declare Function GdipClosePathFigure Lib "gdiplus" (ByVal Path As Long) As Long
    Private Declare Function GdipCreateLineBrush Lib "gdiplus" (ByRef Point1 As PointF, ByRef Point2 As PointF, ByVal Color1 As Long, ByVal Color2 As Long, ByVal WrapMode As Long, ByRef LineGradient As Long) As Long
    Private Declare Function GdipCreateSolidFill Lib "gdiplus" (ByVal Color As Long, ByRef Brush As Long) As Long
    Private Declare Function GdipCreatePen1 Lib "gdiplus" (ByVal Color As Long, ByVal Width As Single, ByVal Unit As Long, ByRef Pen As Long) As Long
    Private Declare Function GdipCreatePen2 Lib "gdiplus" (ByVal Brush As Long, ByVal Width As Single, ByVal Unit As Long, ByRef Pen As Long) As Long
    Private Declare Function GdipSetPenStartCap Lib "gdiplus" (ByVal Pen As Long, ByVal startCap As Long) As Long
    Private Declare Function GdipSetPenEndCap Lib "gdiplus" (ByVal Pen As Long, ByVal endCap As Long) As Long
    Private Declare Function GdipFillPath Lib "gdiplus" (ByVal Graphics As Long, ByVal Brush As Long, ByVal Path As Long) As Long
    Private Declare Function GdipDrawPath Lib "gdiplus" (ByVal Graphics As Long, ByVal Pen As Long, ByVal Path As Long) As Long
    Private Declare Function GdipFillRectangle Lib "gdiplus" (ByVal Graphics As Long, ByVal Brush As Long, ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single) As Long
    Private Declare Function GdipFillEllipse Lib "gdiplus" (ByVal Graphics As Long, ByVal Brush As Long, ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single) As Long
    Private Declare Function GdipDrawLine Lib "gdiplus" (ByVal Graphics As Long, ByVal Pen As Long, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single) As Long
    Private Declare Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal Bitmap As Long, ByRef hbmReturn As Long, ByVal background As Long) As Long
    Private Declare Function GdipDeletePath Lib "gdiplus" (ByVal Path As Long) As Long
    Private Declare Function GdipDeleteBrush Lib "gdiplus" (ByVal Brush As Long) As Long
    Private Declare Function GdipDeletePen Lib "gdiplus" (ByVal Pen As Long) As Long
    Private Declare Function GdipDeleteGraphics Lib "gdiplus" (ByVal Graphics As Long) As Long
    Private Declare Function GdipDisposeImage Lib "gdiplus" (ByVal Image As Long) As Long
#End If
Private Type GdiplusStartupInput
    GdiplusVersion As Long
#If VBA7 Then
    DebugEventCallback As LongPtr
#Else
    DebugEventCallback As Long
#End If
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type
Private Type PointF
    X As Single
    Y As Single
End Type
Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type
Private Type PictDescBmp
    cbSizeOfStruct As Long
    picType As Long
#If VBA7 Then
    hBitmap As LongPtr
    hPal As LongPtr
#Else
    hBitmap As Long
    hPal As Long
#End If
End Type
Private Const DWMWA_USE_IMMERSIVE_DARK_MODE As Long = 20
Private Const DWMWA_USE_IMMERSIVE_DARK_MODE_OLD As Long = 19
Private Const DWMWA_BORDER_COLOR As Long = 34
Private Const DWMWA_CAPTION_COLOR As Long = 35
Private Const DWMWA_TEXT_COLOR As Long = 36
Private Const PIXEL_FORMAT_32BPP_ARGB As Long = &H26200A
Private Const SMOOTHING_ANTIALIAS As Long = 4
Private Const ARGB_FONDO As Long = &HFF1E1E1E
Private Const ARGB_SEC_BTN As Long = &HFF222222
Private Const ARGB_NARANJA As Long = &HFFFF5B00
Private Const ARGB_MAGENTA_MORADO As Long = &HFFA2309E
Private Const ARGB_MORADO As Long = &HFF59288B
Private Const ARGB_EXITO As Long = &HFF16A34A
Private Const ARGB_EXITO_BORDE As Long = &HFF22C55E
Private Const ARGB_ERROR As Long = &HFFEF4444
Private Const ARGB_ADVERTENCIA As Long = &HFFF59E0B
Private Const ARGB_OSCURO_SIMBOLO As Long = &HFF181818
Private Const ARGB_BLANCO As Long = &HFFFFFFFF
Public Const COLOR_FONDO As Long = &H1E1E1E
Public Const COLOR_NARANJA As Long = &H5BFF&
Public Const COLOR_NARANJA_HOVER As Long = &H2878FF
Public Const COLOR_MORADO As Long = &H8B2859
Public Const COLOR_MORADO_HOVER As Long = &HAA3C73
Public Const COLOR_ERROR As Long = &H3C3CFF
Public Const COLOR_LINEA As Long = &H464646
Public Const COLOR_LINEA_ERROR As Long = &H2D2D8C
Public Const COLOR_EXITO_BTN As Long = &H4AA316
Public Const COLOR_EXITO_HOVER As Long = &H5EC522
Public Const COLOR_EXITO_TEXTO As Long = &H80DE4A
Public Const COLOR_ERROR_BTN As Long = &H2626DC
Public Const COLOR_ERROR_HOVER As Long = &H4444EF
Public Const COLOR_ERROR_TEXTO As Long = &H6464FF
Public Const COLOR_ADVERTENCIA As Long = &HB9EF5
Public Const COLOR_ADVERTENCIA_TEXTO As Long = &H24BFFB
Private mLogoCache As StdPicture
Private mIconoExitoCache As StdPicture
Private mIconoErrorCache As StdPicture
Private mIconoAdvertenciaCache As StdPicture
Private mCacheBotones As Object
Private mRegistroForms As Object
Private mHoverActivo As clsBotonUI
Private Sub AsegurarCacheUI()
    If mCacheBotones Is Nothing Then Set mCacheBotones = CreateObject("Scripting.Dictionary")
    If mRegistroForms Is Nothing Then Set mRegistroForms = CreateObject("Scripting.Dictionary")
End Sub
Private Function ClaveForm(ByVal frm As Object) As String
    Dim cap As String
    On Error Resume Next
    cap = CStr(frm.Caption)
    On Error GoTo 0
    ClaveForm = CStr(ObjPtr(frm)) & "|" & cap
End Function
Public Sub ConfigurarVentana(ByVal frm As Object, ByVal tituloVentana As String, ByVal ancho As Single, ByVal alto As Single)
    AsegurarCacheUI
    With frm
        .Caption = tituloVentana
        .BackColor = COLOR_FONDO
        .Width = ancho
        .Height = alto
    End With
    AplicarBarraOscura frm, COLOR_LINEA
End Sub
Public Sub AplicarBarraOscura(ByVal frm As Object, Optional ByVal colorBorde As Long = COLOR_LINEA)
    #If VBA7 Then
        Dim hwnd As LongPtr
    #Else
        Dim hwnd As Long
    #End If
    Dim modoOscuro As Long
    Dim colorBarra As Long
    Dim colorTexto As Long
    On Error Resume Next
    hwnd = FindWindowA("ThunderDFrame", frm.Caption)
    If hwnd = 0 Then Exit Sub
    modoOscuro = 1
    colorBarra = COLOR_FONDO
    colorTexto = RGB(180, 180, 180)
    DwmSetWindowAttribute hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE, modoOscuro, 4
    DwmSetWindowAttribute hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE_OLD, modoOscuro, 4
    DwmSetWindowAttribute hwnd, DWMWA_CAPTION_COLOR, colorBarra, 4
    DwmSetWindowAttribute hwnd, DWMWA_TEXT_COLOR, colorTexto, 4
    DwmSetWindowAttribute hwnd, DWMWA_BORDER_COLOR, colorBorde, 4
    On Error GoTo 0
End Sub
Public Function RegistrarBoton( _
    ByVal frm As Object, _
    ByVal cmd As MSForms.CommandButton, _
    ByVal texto As String, _
    ByVal Variante As String, _
    ByVal izq As Single, _
    ByVal Sup As Single, _
    ByVal ancho As Single, _
    ByVal alto As Single, _
    Optional ByVal esDefault As Boolean = False, _
    Optional ByVal esCancel As Boolean = False) As clsBotonUI
    AsegurarCacheUI
    If Not cmd Is Nothing Then
        cmd.Caption = texto
        cmd.Default = esDefault
        cmd.Cancel = esCancel
        cmd.TabStop = True
    End If
    Dim sufijo As String
    sufijo = IIf(cmd Is Nothing, CStr(Int(Timer * 1000)), cmd.Name)
    Dim img As MSForms.Image
    Set img = frm.Controls.Add("Forms.Image.1", "imgBtn_" & sufijo, True)
    Dim lbl As MSForms.Label
    Set lbl = frm.Controls.Add("Forms.Label.1", "lblBtn_" & sufijo, True)
    Dim btnUI As New clsBotonUI
    btnUI.Inicializar frm, cmd, img, lbl, texto, Variante, izq, Sup, ancho, alto
    Dim keyF As String: keyF = ClaveForm(frm)
    Dim col As Collection
    If mRegistroForms.Exists(keyF) Then
        Set col = mRegistroForms(keyF)
    Else
        Set col = New Collection
        mRegistroForms.Add keyF, col
    End If
    col.Add btnUI
    Set RegistrarBoton = btnUI
End Function
Public Sub NotificarHoverBoton(ByVal btn As clsBotonUI)
    AsegurarCacheUI
    If btn Is Nothing Then Exit Sub
    If (mHoverActivo Is btn) And (btn.EstadoActual = "HOVER") Then Exit Sub
    If Not mHoverActivo Is Nothing And Not (mHoverActivo Is btn) Then
        On Error Resume Next
        mHoverActivo.RefrescarEstadoDesdeFoco
        If Err.Number <> 0 Then
            Err.Clear
            Set mHoverActivo = Nothing
        End If
        On Error GoTo 0
    End If
    Set mHoverActivo = btn
    On Error Resume Next
    btn.SetEstado "HOVER"
    On Error GoTo 0
End Sub
Public Sub ActualizarHoverPorCoordenadas(ByVal frm As Object, ByVal X As Single, ByVal Y As Single)
    AsegurarCacheUI
    If frm Is Nothing Then Exit Sub
    Dim keyF As String: keyF = ClaveForm(frm)
    If Not mRegistroForms.Exists(keyF) Then Exit Sub
    Dim col As Collection: Set col = mRegistroForms(keyF)
    Dim b As clsBotonUI, encontrado As clsBotonUI
    Dim activeName As String
    On Error Resume Next
    activeName = frm.ActiveControl.Name
    On Error GoTo 0
    For Each b In col
        If b.ContienePunto(X, Y) Then
            Set encontrado = b
        ElseIf b.EstadoActual = "HOVER" Then
            b.SalirDeHover activeName
        End If
    Next b
    If encontrado Is Nothing Then
        Set mHoverActivo = Nothing
    ElseIf Not (mHoverActivo Is encontrado) Or encontrado.EstadoActual <> "HOVER" Then
        NotificarHoverBoton encontrado
    End If
End Sub
Public Sub LimpiarHoverForm(ByVal frm As Object)
    AsegurarCacheUI
    If frm Is Nothing Then Exit Sub
    If mHoverActivo Is Nothing Then Exit Sub
    Dim keyF As String: keyF = ClaveForm(frm)
    If Not mRegistroForms.Exists(keyF) Then
        Set mHoverActivo = Nothing
        Exit Sub
    End If
    Dim col As Collection: Set col = mRegistroForms(keyF)
    Dim activeName As String
    On Error Resume Next
    activeName = frm.ActiveControl.Name
    On Error GoTo 0
    Dim b As clsBotonUI
    For Each b In col
        If b.EstadoActual = "HOVER" Then
            b.SalirDeHover activeName
        End If
    Next b
    Set mHoverActivo = Nothing
End Sub
Public Sub SincronizarFocoForm(ByVal frm As Object)
    AsegurarCacheUI
    Dim keyF As String: keyF = ClaveForm(frm)
    If Not mRegistroForms.Exists(keyF) Then Exit Sub
    Dim col As Collection: Set col = mRegistroForms(keyF)
    Dim activeName As String
    On Error Resume Next
    activeName = frm.ActiveControl.Name
    On Error GoTo 0
    Dim b As clsBotonUI
    For Each b In col
        b.ActualizarFocoPorNombre activeName
    Next b
End Sub
Public Sub AplicarFocoInicial(ByVal frm As Object, ByVal ctrlObjetivo As Object)
    On Error Resume Next
    If Not ctrlObjetivo Is Nothing Then
        ctrlObjetivo.SetFocus
        If TypeName(ctrlObjetivo) = "TextBox" Then
            ctrlObjetivo.SelStart = 0
            ctrlObjetivo.SelLength = Len(ctrlObjetivo.Text)
        End If
    End If
    On Error GoTo 0
    SincronizarFocoForm frm
End Sub
Public Sub MoverFocoPorFlecha(ByVal frm As Object, ByVal cmdActual As MSForms.CommandButton, ByVal KeyCode As Long, ByVal Shift As Integer)
    If Shift <> 0 Then Exit Sub
    If frm Is Nothing Or cmdActual Is Nothing Then Exit Sub
    Dim dir As Long
    Select Case KeyCode
        Case vbKeyRight, vbKeyDown: dir = 1
        Case vbKeyLeft, vbKeyUp: dir = -1
        Case Else: Exit Sub
    End Select
    Dim keyF As String: keyF = ClaveForm(frm)
    If Not mRegistroForms.Exists(keyF) Then Exit Sub
    Dim col As Collection: Set col = mRegistroForms(keyF)
    If col.Count <= 1 Then Exit Sub
    Dim idxActual As Long, i As Long
    idxActual = 1
    For i = 1 To col.Count
        If col(i).nombreCmd = cmdActual.Name Then
            idxActual = i
            Exit For
        End If
    Next i
    Dim idxDestino As Long
    idxDestino = ((idxActual - 1 + dir + col.Count) Mod col.Count) + 1
    Dim destinoCmd As MSForms.CommandButton
    Set destinoCmd = col(idxDestino).CmdControl
    If Not destinoCmd Is Nothing Then
        On Error Resume Next
        destinoCmd.SetFocus
        On Error GoTo 0
        SincronizarFocoForm frm
    End If
End Sub
Public Sub LimpiarRegistroForm(ByVal frm As Object)
    If mRegistroForms Is Nothing Then Exit Sub
    Dim keyF As String: keyF = ClaveForm(frm)
    If mRegistroForms.Exists(keyF) Then mRegistroForms.Remove keyF
    Set mHoverActivo = Nothing
End Sub
Public Sub ResetCacheUI()
    Set mCacheBotones = Nothing
    Set mRegistroForms = Nothing
    Set mHoverActivo = Nothing
    Set mLogoCache = Nothing
    Set mIconoExitoCache = Nothing
    Set mIconoErrorCache = Nothing
    Set mIconoAdvertenciaCache = Nothing
End Sub
Public Sub ResetCacheIconos()
    Set mIconoExitoCache = Nothing
    Set mIconoErrorCache = Nothing
    Set mIconoAdvertenciaCache = Nothing
End Sub
Private Function UsarIconosDuotone() As Boolean
    UsarIconosDuotone = True
    On Error Resume Next
    UsarIconosDuotone = Mantenimiento.ObtenerIconosDuotoneEquipo()
    On Error GoTo 0
End Function
Public Function ObtenerBitmapBoton(ByVal Variante As String, ByVal Estado As String, ByVal anchoPt As Single, ByVal altoPt As Single) As StdPicture
    AsegurarCacheUI
    Dim v As String: v = UCase$(Trim$(Variante))
    Dim e As String: e = UCase$(Trim$(Estado))
    Dim wPx As Long: wPx = Application.Max(24&, CLng(anchoPt * 1.3333))
    Dim hPx As Long: hPx = Application.Max(20&, CLng(altoPt * 1.3333))
    Dim clave As String: clave = v & "|" & e & "|" & wPx & "x" & hPx
    If mCacheBotones.Exists(clave) Then
        Set ObtenerBitmapBoton = mCacheBotones(clave)
        Exit Function
    End If
    Dim gdiInput As GdiplusStartupInput
    Dim pt1 As PointF, pt2 As PointF
    #If VBA7 Then
        Dim token As LongPtr, pBmp As LongPtr, pGfx As LongPtr
        Dim pPath As LongPtr, pBrush As LongPtr, pGrad As LongPtr, pGradBorde As LongPtr
        Dim pPen As LongPtr, hBmp As LongPtr
    #Else
        Dim token As Long, pBmp As Long, pGfx As Long
        Dim pPath As Long, pBrush As Long, pGrad As Long, pGradBorde As Long
        Dim pPen As Long, hBmp As Long
    #End If
    On Error GoTo Limpieza
    gdiInput.GdiplusVersion = 1
    If GdiplusStartup(token, gdiInput) <> 0 Then Exit Function
    If GdipCreateBitmapFromScan0(wPx, hPx, 0, PIXEL_FORMAT_32BPP_ARGB, 0, pBmp) <> 0 Then GoTo Limpieza
    If GdipGetImageGraphicsContext(pBmp, pGfx) <> 0 Then GoTo Limpieza
    GdipSetSmoothingMode pGfx, SMOOTHING_ANTIALIAS
    GdipGraphicsClear pGfx, ARGB_FONDO
    Dim radio As Single: radio = Application.Min(10!, hPx * 0.28!)
    CrearPathRedondeado 1.5!, 1.5!, wPx - 3!, hPx - 3!, radio, pPath
    pt1.X = 0: pt1.Y = 0
    pt2.X = wPx: pt2.Y = 0
    Select Case v
        Case "SECUNDARIO"
            If e = "PRESSED" Then
                GdipCreateSolidFill &HFF221A2E, pBrush
                GdipCreatePen1 &HFF8A52C4, 1.5!, 2, pPen
            ElseIf e = "HOVER" Then
                GdipCreateSolidFill &HFF3B2854, pBrush
                GdipCreatePen1 &HFFA86EE0, 1.6!, 2, pPen
            ElseIf e = "FOCUSED" Then
                GdipCreateSolidFill &HFF2E2240, pBrush
                GdipCreatePen1 &HFFE9D5FF, 2.2!, 2, pPen
            Else
                GdipCreateSolidFill ARGB_SEC_BTN, pBrush
                GdipCreatePen1 &HFF6B3AA3, 1.4!, 2, pPen
            End If
            GdipFillPath pGfx, pBrush, pPath
            GdipDrawPath pGfx, pPen, pPath
        Case "EXITO"
            If e = "PRESSED" Then
                GdipCreateSolidFill &HFF12291B, pBrush
                GdipCreatePen1 &HFF4ADE80, 1.5!, 2, pPen
            ElseIf e = "HOVER" Then
                GdipCreateSolidFill &HFF1E4D31, pBrush
                GdipCreatePen1 &HFF4ADE80, 1.6!, 2, pPen
            ElseIf e = "FOCUSED" Then
                GdipCreateSolidFill &HFF1A3B28, pBrush
                GdipCreatePen1 &HFFDCFCE7, 2.2!, 2, pPen
            Else
                GdipCreateSolidFill &HFF182E21, pBrush
                GdipCreatePen1 &HFF22C55E, 1.4!, 2, pPen
            End If
            GdipFillPath pGfx, pBrush, pPath
            GdipDrawPath pGfx, pPen, pPath
        Case "PELIGRO"
            If e = "PRESSED" Then
                GdipCreateSolidFill &HFF331418, pBrush
                GdipCreatePen1 &HFFF87171, 1.5!, 2, pPen
            ElseIf e = "HOVER" Then
                GdipCreateSolidFill &HFF5C2128, pBrush
                GdipCreatePen1 &HFFF87171, 1.6!, 2, pPen
            ElseIf e = "FOCUSED" Then
                GdipCreateSolidFill &HFF471C22, pBrush
                GdipCreatePen1 &HFFFEE2E2, 2.2!, 2, pPen
            Else
                GdipCreateSolidFill &HFF361A1E, pBrush
                GdipCreatePen1 &HFFEF4444, 1.4!, 2, pPen
            End If
            GdipFillPath pGfx, pBrush, pPath
            GdipDrawPath pGfx, pPen, pPath
        Case Else
            If e = "PRESSED" Then
                GdipCreateLineBrush pt1, pt2, &HFF6E2A06, &HFF4E1652, 1, pGrad
                GdipCreateLineBrush pt1, pt2, &HFFFF8A3D, &HFFD946EF, 1, pGradBorde
                GdipCreatePen2 pGradBorde, 1.8!, 2, pPen
            ElseIf e = "HOVER" Then
                GdipCreateLineBrush pt1, pt2, &HFFFF5B00, &HFFA2309E, 1, pGrad
                GdipCreateLineBrush pt1, pt2, &HFFFFB07A, &HFFE879F9, 1, pGradBorde
                GdipCreatePen2 pGradBorde, 2.2!, 2, pPen
            ElseIf e = "FOCUSED" Then
                GdipCreateLineBrush pt1, pt2, &HFF9E3E09, &HFF6B2073, 1, pGrad
                GdipCreateLineBrush pt1, pt2, &HFFFFF0E5, &HFFF5D0FE, 1, pGradBorde
                GdipCreatePen2 pGradBorde, 2.4!, 2, pPen
            Else
                GdipCreateLineBrush pt1, pt2, &HFF8A3608, &HFF5B1B61, 1, pGrad
                GdipCreateLineBrush pt1, pt2, &HFFFF6A1A, &HFFB838B4, 1, pGradBorde
                GdipCreatePen2 pGradBorde, 1.8!, 2, pPen
            End If
            GdipFillPath pGfx, pGrad, pPath
            GdipDrawPath pGfx, pPen, pPath
    End Select
    If GdipCreateHBITMAPFromBitmap(pBmp, hBmp, ARGB_FONDO) = 0 Then
        Dim pic As StdPicture
        Set pic = HBitmapAStdPicture(hBmp)
        If Not pic Is Nothing Then
            mCacheBotones.Add clave, pic
            Set ObtenerBitmapBoton = pic
        End If
    End If
Limpieza:
    If pPen <> 0 Then GdipDeletePen pPen
    If pGradBorde <> 0 Then GdipDeleteBrush pGradBorde
    If pGrad <> 0 Then GdipDeleteBrush pGrad
    If pBrush <> 0 Then GdipDeleteBrush pBrush
    If pPath <> 0 Then GdipDeletePath pPath
    If pGfx <> 0 Then GdipDeleteGraphics pGfx
    If pBmp <> 0 Then GdipDisposeImage pBmp
    If token <> 0 Then GdiplusShutdown token
End Function
Public Function ObtenerBitmapCampoTexto(ByVal Estado As String, ByVal anchoPt As Single, ByVal altoPt As Single) As StdPicture
    AsegurarCacheUI
    Dim e As String: e = UCase$(Trim$(Estado))
    Dim wPx As Long: wPx = Application.Max(24&, CLng(anchoPt * 1.3333))
    Dim hPx As Long: hPx = Application.Max(18&, CLng(altoPt * 1.3333))
    Dim clave As String: clave = "CAMPO|" & e & "|" & wPx & "x" & hPx
    If mCacheBotones.Exists(clave) Then
        Set ObtenerBitmapCampoTexto = mCacheBotones(clave)
        Exit Function
    End If
    Dim gdiInput As GdiplusStartupInput
    #If VBA7 Then
        Dim token As LongPtr, pBmp As LongPtr, pGfx As LongPtr
        Dim pPath As LongPtr, pBrush As LongPtr, pPen As LongPtr, hBmp As LongPtr
    #Else
        Dim token As Long, pBmp As Long, pGfx As Long
        Dim pPath As Long, pBrush As Long, pPen As Long, hBmp As Long
    #End If
    On Error GoTo Limpieza
    gdiInput.GdiplusVersion = 1
    If GdiplusStartup(token, gdiInput) <> 0 Then Exit Function
    If GdipCreateBitmapFromScan0(wPx, hPx, 0, PIXEL_FORMAT_32BPP_ARGB, 0, pBmp) <> 0 Then GoTo Limpieza
    If GdipGetImageGraphicsContext(pBmp, pGfx) <> 0 Then GoTo Limpieza
    GdipSetSmoothingMode pGfx, SMOOTHING_ANTIALIAS
    GdipGraphicsClear pGfx, ARGB_FONDO
    Dim radio As Single: radio = Application.Min(8!, hPx * 0.32!)
    CrearPathRedondeado 1.5!, 1.5!, wPx - 3!, hPx - 3!, radio, pPath
    GdipCreateSolidFill &HFF262626, pBrush
    Select Case e
        Case "ERROR"
            GdipCreatePen1 ARGB_ERROR, 1.8!, 2, pPen
        Case "FOCUSED"
            GdipCreatePen1 &HFFA86EE0, 1.8!, 2, pPen
        Case "FILLED"
            GdipCreatePen1 ARGB_NARANJA, 1.6!, 2, pPen
        Case Else
            GdipCreatePen1 &HFF525252, 1.3!, 2, pPen
    End Select
    GdipFillPath pGfx, pBrush, pPath
    GdipDrawPath pGfx, pPen, pPath
    If GdipCreateHBITMAPFromBitmap(pBmp, hBmp, ARGB_FONDO) = 0 Then
        Dim pic As StdPicture
        Set pic = HBitmapAStdPicture(hBmp)
        If Not pic Is Nothing Then
            mCacheBotones.Add clave, pic
            Set ObtenerBitmapCampoTexto = pic
        End If
    End If
Limpieza:
    If pPen <> 0 Then GdipDeletePen pPen
    If pBrush <> 0 Then GdipDeleteBrush pBrush
    If pPath <> 0 Then GdipDeletePath pPath
    If pGfx <> 0 Then GdipDeleteGraphics pGfx
    If pBmp <> 0 Then GdipDisposeImage pBmp
    If token <> 0 Then GdiplusShutdown token
End Function
Public Function CrearControlCampoRedondeado( _
    ByVal frm As Object, _
    ByVal nombreCtrl As String, _
    ByVal izq As Single, _
    ByVal arriba As Single, _
    ByVal ancho As Single, _
    ByVal alto As Single) As MSForms.Image
    Dim img As MSForms.Image
    Dim pic As StdPicture
    Set img = frm.Controls.Add("Forms.Image.1", nombreCtrl, True)
    With img
        .Left = izq
        .Top = arriba
        .Width = ancho
        .Height = alto
        .PictureSizeMode = fmPictureSizeModeStretch
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = COLOR_FONDO
        .Tag = ""
        .ZOrder 1
    End With
    Set pic = ObtenerBitmapCampoTexto("NORMAL", ancho, alto)
    If Not pic Is Nothing Then
        Set img.Picture = pic
        img.Tag = "NORMAL"
    End If
    Set CrearControlCampoRedondeado = img
End Function
Public Sub AplicarEstadoCampoRedondeado(ByVal ctrlFondo As MSForms.Image, ByVal Estado As String, Optional ByVal repintar As Boolean = True)
    Dim est As String
    Dim pic As StdPicture
    If ctrlFondo Is Nothing Then Exit Sub
    est = UCase$(Trim$(Estado))
    If StrComp(CStr(ctrlFondo.Tag), est, vbTextCompare) = 0 Then Exit Sub
    Set pic = ObtenerBitmapCampoTexto(est, ctrlFondo.Width, ctrlFondo.Height)
    If Not pic Is Nothing Then
        Set ctrlFondo.Picture = pic
        ctrlFondo.Tag = est
        If repintar Then
            On Error Resume Next
            ctrlFondo.Parent.Repaint
            On Error GoTo 0
        End If
    End If
End Sub
#If VBA7 Then
    Private Sub CrearPathRedondeado(ByVal X As Single, ByVal Y As Single, ByVal w As Single, ByVal h As Single, ByVal r As Single, ByRef Path As LongPtr)
#Else
    Private Sub CrearPathRedondeado(ByVal X As Single, ByVal Y As Single, ByVal w As Single, ByVal h As Single, ByVal r As Single, ByRef Path As Long)
#End If
    GdipCreatePath 0, Path
    Dim d As Single: d = r * 2!
    GdipAddPathArc Path, X, Y, d, d, 180!, 90!
    GdipAddPathArc Path, X + w - d, Y, d, d, 270!, 90!
    GdipAddPathArc Path, X + w - d, Y + h - d, d, d, 0!, 90!
    GdipAddPathArc Path, X, Y + h - d, d, d, 90!, 90!
    GdipClosePathFigure Path
End Sub
Public Sub EstablecerIconoEstado(ByVal frm As Object, ByVal EsError As Boolean)
    Dim pic As StdPicture
    Set pic = ObtenerIconoEstado(EsError)
    If Not pic Is Nothing Then MostrarIconoDialogo frm, pic, True
End Sub
Public Sub EstablecerIconoAdvertencia(ByVal frm As Object, ByVal mostrar As Boolean)
    Dim pic As StdPicture
    If mostrar Then
        Set pic = ObtenerIconoAdvertencia()
        If Not pic Is Nothing Then MostrarIconoDialogo frm, pic, True
    Else
        MostrarIconoDialogo frm, Nothing, False
    End If
End Sub
Public Sub PosicionarIconoDialogo(ByVal frm As Object)
    Dim img As MSForms.Image
    Dim ctrlLinea As Object
    Dim ctrlTitulo As Object
    Dim derechaRef As Single
    Dim anchoRef As Single
    Dim altoRef As Single
    Dim topLinea As Single
    Dim tam As Single
    Dim tamMaxAlto As Single
    Dim maxAnchoTit As Single
    On Error Resume Next
    Set img = frm.Controls("imgEstado")
    If img Is Nothing Then Exit Sub
    Set ctrlLinea = frm.Controls("lblLine")
    If Not ctrlLinea Is Nothing Then
        derechaRef = ctrlLinea.Left + ctrlLinea.Width
        anchoRef = ctrlLinea.Width
        topLinea = ctrlLinea.Top
    Else
        derechaRef = frm.InsideWidth - 20!
        anchoRef = frm.InsideWidth - 40!
        topLinea = 62!
    End If
    If derechaRef < 100! Then derechaRef = frm.Width - 36!
    If anchoRef < 220! Then anchoRef = frm.Width - 50!
    altoRef = frm.InsideHeight
    If altoRef < 120! Then altoRef = frm.Height - 30!
    tam = (anchoRef * 0.062!) + (altoRef * 0.068!)
    If tam < 34! Then tam = 34!
    tamMaxAlto = topLinea - 14!
    If tamMaxAlto > 46! Then tamMaxAlto = 46!
    If tamMaxAlto < 32! Then tamMaxAlto = 32!
    If tam > tamMaxAlto Then tam = tamMaxAlto
    img.Width = tam
    img.Height = tam
    img.Left = derechaRef - tam
    img.Top = (topLinea - tam) / 2! + 2!
    If img.Top < 8! Then img.Top = 8!
    img.ZOrder 0
    Set ctrlTitulo = frm.Controls("lblTitle")
    If Not ctrlTitulo Is Nothing Then
        maxAnchoTit = img.Left - ctrlTitulo.Left - 8!
        If maxAnchoTit > 80! And ctrlTitulo.Width > maxAnchoTit Then
            ctrlTitulo.Width = maxAnchoTit
        End If
    End If
    On Error GoTo 0
End Sub
Private Sub MostrarIconoDialogo(ByVal frm As Object, ByVal pic As StdPicture, ByVal visible As Boolean)
    Dim img As MSForms.Image
    On Error Resume Next
    Set img = frm.Controls("imgEstado")
    On Error GoTo 0
    If Not visible Then
        If Not img Is Nothing Then img.visible = False
        Exit Sub
    End If
    If img Is Nothing Then
        Set img = frm.Controls.Add("Forms.Image.1", "imgEstado", True)
        With img
            .PictureSizeMode = fmPictureSizeModeZoom
            .BorderStyle = fmBorderStyleNone
            .BackStyle = fmBackStyleOpaque
            .BackColor = COLOR_FONDO
        End With
    End If
    img.Picture = pic
    img.visible = True
    PosicionarIconoDialogo frm
End Sub
Public Sub CrearEncabezadoMenu(ByVal frm As Object, ByVal subtitulo As String, ByVal anchoTexto As Single, ByVal anchoLinea As Single, Optional ByVal topLinea As Single = 68)
    Dim ctrl As Object
    Dim picLogo As StdPicture
    Dim picLinea As StdPicture
    Dim izqTexto As Single
    Set picLogo = ObtenerLogoVectorial()
    If Not picLogo Is Nothing Then
        InsertarImagenDibujada frm, "imgLogo", picLogo, 15, 20, 28, 20
        izqTexto = 52
    Else
        izqTexto = 20
    End If
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblBrand", True)
    With ctrl
        .Caption = "SHIFTOPS"
        .Font.Name = "Segoe UI"
        .Font.Size = 14
        .Font.Bold = True
        .ForeColor = RGB(245, 245, 245)
        .BackColor = COLOR_FONDO
        .Top = 15
        .Left = izqTexto
        .Width = 180
        .Height = 24
    End With
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblSub", True)
    With ctrl
        .Caption = subtitulo
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .ForeColor = RGB(170, 170, 170)
        .BackColor = COLOR_FONDO
        .Top = 44
        .Left = 20
        .Width = anchoTexto
        .Height = 15
    End With
    Set picLinea = CrearBarraDegradada(CLng(anchoLinea * 2), 4, ARGB_NARANJA, ARGB_MORADO)
    If Not picLinea Is Nothing Then
        InsertarImagenDibujada frm, "imgLinea", picLinea, topLinea, 20, anchoLinea, 2
    Else
        Set ctrl = frm.Controls.Add("Forms.Label.1", "lblLine", True)
        With ctrl
            .BackColor = COLOR_LINEA
            .Top = topLinea
            .Left = 20
            .Width = anchoLinea
            .Height = 1
        End With
    End If
End Sub
Public Sub CrearEncabezadoDialogo(ByVal frm As Object, ByRef lblBrand As MSForms.Label, ByRef lblTitle As MSForms.Label, ByRef lblLine As MSForms.Label, ByRef lblMensaje As MSForms.Label)
    Dim ctrl As Object
    Dim picLogo As StdPicture
    Dim izqTexto As Single
    Set picLogo = ObtenerLogoVectorial()
    If Not picLogo Is Nothing Then
        InsertarImagenDibujada frm, "imgLogo", picLogo, 14, 20, 26, 19
        izqTexto = 52
    Else
        izqTexto = 20
    End If
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblBrand", True)
    With ctrl
        .Caption = "SHIFTOPS"
        .Font.Name = "Segoe UI"
        .Font.Bold = True
        .Font.Size = 14
        .ForeColor = IIf(picLogo Is Nothing, COLOR_NARANJA, RGB(245, 245, 245))
        .BackColor = COLOR_FONDO
        .Top = 13
        .Left = izqTexto
        .Width = 220 - (izqTexto - 20)
        .Height = 22
    End With
    Set lblBrand = ctrl
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblTitle", True)
    With ctrl
        .Font.Name = "Segoe UI Semibold"
        .Font.Size = 10
        .ForeColor = RGB(240, 240, 240)
        .BackColor = COLOR_FONDO
        .Top = 38
        .Left = 20
        .Width = 250
        .Height = 18
    End With
    Set lblTitle = ctrl
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblLine", True)
    With ctrl
        .BackColor = COLOR_LINEA
        .Top = 62
        .Left = 20
        .Width = 380
        .Height = 1
    End With
    Set lblLine = ctrl
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblMensaje", True)
    With ctrl
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .ForeColor = RGB(190, 190, 190)
        .BackColor = COLOR_FONDO
        .Top = 70
        .Left = 20
        .Width = 380
        .Height = 40
        .WordWrap = True
    End With
    Set lblMensaje = ctrl
End Sub
Private Sub InsertarImagenDibujada(ByVal frm As Object, ByVal nombreCtrl As String, ByVal pic As StdPicture, ByVal Sup As Single, ByVal izq As Single, ByVal ancho As Single, ByVal alto As Single)
    Dim img As MSForms.Image
    Set img = frm.Controls.Add("Forms.Image.1", nombreCtrl, True)
    With img
        .Picture = pic
        .PictureSizeMode = fmPictureSizeModeZoom
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = COLOR_FONDO
        .Top = Sup
        .Left = izq
        .Width = ancho
        .Height = alto
    End With
End Sub
Private Function ObtenerLogoVectorial() As StdPicture
    If mLogoCache Is Nothing Then Set mLogoCache = DibujarLogoShiftOps()
    Set ObtenerLogoVectorial = mLogoCache
End Function
Private Function ObtenerIconoEstado(ByVal EsError As Boolean) As StdPicture
    If EsError Then
        If mIconoErrorCache Is Nothing Then Set mIconoErrorCache = DibujarIconoEstado(True)
        Set ObtenerIconoEstado = mIconoErrorCache
    Else
        If mIconoExitoCache Is Nothing Then Set mIconoExitoCache = DibujarIconoEstado(False)
        Set ObtenerIconoEstado = mIconoExitoCache
    End If
End Function
Private Function ObtenerIconoAdvertencia() As StdPicture
    If mIconoAdvertenciaCache Is Nothing Then Set mIconoAdvertenciaCache = DibujarIconoAdvertencia()
    Set ObtenerIconoAdvertencia = mIconoAdvertenciaCache
End Function
Private Function ColorConAlpha(ByVal argbBase As Long, ByVal alpha As Long) As Long
    Dim rgbSolo As Long
    rgbSolo = argbBase And &HFFFFFF
    If alpha <= 0 Then
        ColorConAlpha = rgbSolo
    ElseIf alpha >= 255 Then
        ColorConAlpha = &HFF000000 Or rgbSolo
    ElseIf alpha >= 128 Then
        ColorConAlpha = ((alpha - 128) * &H1000000) Or &H80000000 Or rgbSolo
    Else
        ColorConAlpha = (alpha * &H1000000) Or rgbSolo
    End If
End Function
#If VBA7 Then
    Private Sub CrearPathCirculo(ByVal X As Single, ByVal Y As Single, ByVal w As Single, ByVal h As Single, ByRef Path As LongPtr)
#Else
    Private Sub CrearPathCirculo(ByVal X As Single, ByVal Y As Single, ByVal w As Single, ByVal h As Single, ByRef Path As Long)
#End If
    GdipCreatePath 0, Path
    GdipAddPathArc Path, X, Y, w, h, 0!, 360!
    GdipClosePathFigure Path
End Sub
#If VBA7 Then
    Private Sub CrearPathTrianguloRedondeado(ByVal cx As Single, ByVal yTop As Single, ByVal yBot As Single, ByVal halfW As Single, ByVal t As Single, ByRef Path As LongPtr)
#Else
    Private Sub CrearPathTrianguloRedondeado(ByVal cx As Single, ByVal yTop As Single, ByVal yBot As Single, ByVal halfW As Single, ByVal t As Single, ByRef Path As Long)
#End If
    Dim x1 As Single, y1 As Single
    Dim x2 As Single, y2 As Single
    Dim x3 As Single, y3 As Single
    Dim ax As Single, ay As Single, bx As Single, by As Single
    Dim k As Single
    x1 = cx: y1 = yTop
    x2 = cx + halfW: y2 = yBot
    x3 = cx - halfW: y3 = yBot
    k = 0.68!
    GdipCreatePath 1, Path
    ax = x1 + t * (x3 - x1): ay = y1 + t * (y3 - y1)
    bx = x1 + t * (x2 - x1): by = y1 + t * (y2 - y1)
    GdipAddPathBezier Path, ax, ay, ax + k * (x1 - ax), ay + k * (y1 - ay), bx + k * (x1 - bx), by + k * (y1 - by), bx, by
    ax = x2 + t * (x1 - x2): ay = y2 + t * (y1 - y2)
    bx = x2 + t * (x3 - x2): by = y2 + t * (y3 - y2)
    GdipAddPathBezier Path, ax, ay, ax + k * (x2 - ax), ay + k * (y2 - ay), bx + k * (x2 - bx), by + k * (y2 - by), bx, by
    ax = x3 + t * (x2 - x3): ay = y3 + t * (y2 - y3)
    bx = x3 + t * (x1 - x3): by = y3 + t * (y1 - y3)
    GdipAddPathBezier Path, ax, ay, ax + k * (x3 - ax), ay + k * (y3 - ay), bx + k * (x3 - bx), by + k * (y3 - by), bx, by
    GdipClosePathFigure Path
End Sub
Private Function DibujarIconoEstado(ByVal EsError As Boolean) As StdPicture
    Dim gdiInput As GdiplusStartupInput
    Dim colorBase As Long
    Dim colorBorde As Long
    Dim esc As Single
    #If VBA7 Then
        Dim token As LongPtr, pBmp As LongPtr, pGfx As LongPtr
        Dim pPathGlowExt As LongPtr, pPathGlow As LongPtr, pPathMain As LongPtr
        Dim pBrushGlowExt As LongPtr, pBrushGlow As LongPtr, pBrushFill As LongPtr
        Dim pPenBorde As LongPtr, pPenSimbolo As LongPtr, hBmp As LongPtr
    #Else
        Dim token As Long, pBmp As Long, pGfx As Long
        Dim pPathGlowExt As Long, pPathGlow As Long, pPathMain As Long
        Dim pBrushGlowExt As Long, pBrushGlow As Long, pBrushFill As Long
        Dim pPenBorde As Long, pPenSimbolo As Long, hBmp As Long
    #End If
    On Error GoTo Limpieza
    esc = 2!
    gdiInput.GdiplusVersion = 1
    If GdiplusStartup(token, gdiInput) <> 0 Then Exit Function
    If GdipCreateBitmapFromScan0(128, 128, 0, PIXEL_FORMAT_32BPP_ARGB, 0, pBmp) <> 0 Then GoTo Limpieza
    If GdipGetImageGraphicsContext(pBmp, pGfx) <> 0 Then GoTo Limpieza
    GdipSetSmoothingMode pGfx, SMOOTHING_ANTIALIAS
    GdipGraphicsClear pGfx, ARGB_FONDO
    colorBase = IIf(EsError, ARGB_ERROR, ARGB_EXITO)
    colorBorde = IIf(EsError, ARGB_ERROR, ARGB_EXITO_BORDE)
    CrearPathCirculo 2! * esc, 2! * esc, 60! * esc, 60! * esc, pPathGlowExt
    If GdipCreateSolidFill(ColorConAlpha(colorBorde, 20), pBrushGlowExt) = 0 Then
        GdipFillPath pGfx, pBrushGlowExt, pPathGlowExt
    End If
    CrearPathCirculo 4.5! * esc, 4.5! * esc, 55! * esc, 55! * esc, pPathGlow
    If GdipCreateSolidFill(ColorConAlpha(colorBorde, 42), pBrushGlow) = 0 Then
        GdipFillPath pGfx, pBrushGlow, pPathGlow
    End If
    CrearPathCirculo 7! * esc, 7! * esc, 50! * esc, 50! * esc, pPathMain
    If UsarIconosDuotone() Then
        If GdipCreateSolidFill(ColorConAlpha(colorBase, 50), pBrushFill) = 0 Then
            GdipFillPath pGfx, pBrushFill, pPathMain
        End If
        If GdipCreatePen1(colorBorde, 3! * esc, 2, pPenBorde) = 0 Then
            GdipDrawPath pGfx, pPenBorde, pPathMain
        End If
    Else
        If GdipCreateSolidFill(colorBase, pBrushFill) = 0 Then
            GdipFillPath pGfx, pBrushFill, pPathMain
        End If
    End If
    If GdipCreatePen1(ARGB_BLANCO, 5.8! * esc, 2, pPenSimbolo) = 0 Then
        GdipSetPenStartCap pPenSimbolo, 2
        GdipSetPenEndCap pPenSimbolo, 2
        If EsError Then
            GdipDrawLine pGfx, pPenSimbolo, 22.5! * esc, 22.5! * esc, 41.5! * esc, 41.5! * esc
            GdipDrawLine pGfx, pPenSimbolo, 41.5! * esc, 22.5! * esc, 22.5! * esc, 41.5! * esc
        Else
            GdipDrawLine pGfx, pPenSimbolo, 20.5! * esc, 33! * esc, 28.5! * esc, 41! * esc
            GdipDrawLine pGfx, pPenSimbolo, 28.5! * esc, 41! * esc, 44! * esc, 24.5! * esc
        End If
    End If
    If GdipCreateHBITMAPFromBitmap(pBmp, hBmp, ARGB_FONDO) = 0 Then
        Set DibujarIconoEstado = HBitmapAStdPicture(hBmp)
    End If
Limpieza:
    If pPenSimbolo <> 0 Then GdipDeletePen pPenSimbolo
    If pPenBorde <> 0 Then GdipDeletePen pPenBorde
    If pBrushFill <> 0 Then GdipDeleteBrush pBrushFill
    If pBrushGlow <> 0 Then GdipDeleteBrush pBrushGlow
    If pBrushGlowExt <> 0 Then GdipDeleteBrush pBrushGlowExt
    If pPathMain <> 0 Then GdipDeletePath pPathMain
    If pPathGlow <> 0 Then GdipDeletePath pPathGlow
    If pPathGlowExt <> 0 Then GdipDeletePath pPathGlowExt
    If pGfx <> 0 Then GdipDeleteGraphics pGfx
    If pBmp <> 0 Then GdipDisposeImage pBmp
    If token <> 0 Then GdiplusShutdown token
End Function
Private Function DibujarIconoAdvertencia() As StdPicture
    Dim gdiInput As GdiplusStartupInput
    Dim colorSimbolo As Long
    Dim esc As Single
    #If VBA7 Then
        Dim token As LongPtr, pBmp As LongPtr, pGfx As LongPtr
        Dim pPathGlowExt As LongPtr, pPathGlow As LongPtr, pPathMain As LongPtr, pPathExcl As LongPtr
        Dim pBrushGlowExt As LongPtr, pBrushGlow As LongPtr, pBrushFill As LongPtr, pBrushSimbolo As LongPtr
        Dim pPenBorde As LongPtr, hBmp As LongPtr
    #Else
        Dim token As Long, pBmp As Long, pGfx As Long
        Dim pPathGlowExt As Long, pPathGlow As Long, pPathMain As Long, pPathExcl As Long
        Dim pBrushGlowExt As Long, pBrushGlow As Long, pBrushFill As Long, pBrushSimbolo As Long
        Dim pPenBorde As Long, hBmp As Long
    #End If
    On Error GoTo Limpieza
    esc = 2!
    gdiInput.GdiplusVersion = 1
    If GdiplusStartup(token, gdiInput) <> 0 Then Exit Function
    If GdipCreateBitmapFromScan0(128, 128, 0, PIXEL_FORMAT_32BPP_ARGB, 0, pBmp) <> 0 Then GoTo Limpieza
    If GdipGetImageGraphicsContext(pBmp, pGfx) <> 0 Then GoTo Limpieza
    GdipSetSmoothingMode pGfx, SMOOTHING_ANTIALIAS
    GdipGraphicsClear pGfx, ARGB_FONDO
    CrearPathTrianguloRedondeado 32! * esc, 2! * esc, 60! * esc, 30! * esc, 0.15!, pPathGlowExt
    If GdipCreateSolidFill(ColorConAlpha(ARGB_ADVERTENCIA, 20), pBrushGlowExt) = 0 Then
        GdipFillPath pGfx, pBrushGlowExt, pPathGlowExt
    End If
    CrearPathTrianguloRedondeado 32! * esc, 5! * esc, 57.5! * esc, 27.5! * esc, 0.15!, pPathGlow
    If GdipCreateSolidFill(ColorConAlpha(ARGB_ADVERTENCIA, 42), pBrushGlow) = 0 Then
        GdipFillPath pGfx, pBrushGlow, pPathGlow
    End If
    CrearPathTrianguloRedondeado 32! * esc, 8.5! * esc, 54.5! * esc, 24.5! * esc, 0.14!, pPathMain
    If UsarIconosDuotone() Then
        If GdipCreateSolidFill(ColorConAlpha(ARGB_ADVERTENCIA, 50), pBrushFill) = 0 Then
            GdipFillPath pGfx, pBrushFill, pPathMain
        End If
        If GdipCreatePen1(ARGB_ADVERTENCIA, 3! * esc, 2, pPenBorde) = 0 Then
            GdipDrawPath pGfx, pPenBorde, pPathMain
        End If
        colorSimbolo = ARGB_BLANCO
    Else
        If GdipCreateSolidFill(ARGB_ADVERTENCIA, pBrushFill) = 0 Then
            GdipFillPath pGfx, pBrushFill, pPathMain
        End If
        colorSimbolo = ARGB_OSCURO_SIMBOLO
    End If
    If GdipCreateSolidFill(colorSimbolo, pBrushSimbolo) = 0 Then
        If GdipCreatePath(0, pPathExcl) = 0 Then
            GdipAddPathArc pPathExcl, 29! * esc, 22.5! * esc, 6! * esc, 6! * esc, 180!, 180!
            GdipAddPathArc pPathExcl, 30! * esc, 35.5! * esc, 4! * esc, 4! * esc, 0!, 180!
            GdipClosePathFigure pPathExcl
            GdipFillPath pGfx, pBrushSimbolo, pPathExcl
        End If
        GdipFillEllipse pGfx, pBrushSimbolo, 29! * esc, 43.2! * esc, 6! * esc, 6! * esc
    End If
    If GdipCreateHBITMAPFromBitmap(pBmp, hBmp, ARGB_FONDO) = 0 Then
        Set DibujarIconoAdvertencia = HBitmapAStdPicture(hBmp)
    End If
Limpieza:
    If pPenBorde <> 0 Then GdipDeletePen pPenBorde
    If pPathExcl <> 0 Then GdipDeletePath pPathExcl
    If pBrushSimbolo <> 0 Then GdipDeleteBrush pBrushSimbolo
    If pBrushFill <> 0 Then GdipDeleteBrush pBrushFill
    If pBrushGlow <> 0 Then GdipDeleteBrush pBrushGlow
    If pBrushGlowExt <> 0 Then GdipDeleteBrush pBrushGlowExt
    If pPathMain <> 0 Then GdipDeletePath pPathMain
    If pPathGlow <> 0 Then GdipDeletePath pPathGlow
    If pPathGlowExt <> 0 Then GdipDeletePath pPathGlowExt
    If pGfx <> 0 Then GdipDeleteGraphics pGfx
    If pBmp <> 0 Then GdipDisposeImage pBmp
    If token <> 0 Then GdiplusShutdown token
End Function
Private Function DibujarLogoShiftOps() As StdPicture
    Dim gdiInput As GdiplusStartupInput
    Dim pt1 As PointF, pt2 As PointF
    #If VBA7 Then
        Dim token As LongPtr, pBmp As LongPtr, pGfx As LongPtr
        Dim pPath As LongPtr, pBrush As LongPtr, hBmp As LongPtr
    #Else
        Dim token As Long, pBmp As Long, pGfx As Long
        Dim pPath As Long, pBrush As Long, hBmp As Long
    #End If
    On Error GoTo Limpieza
    gdiInput.GdiplusVersion = 1
    If GdiplusStartup(token, gdiInput) <> 0 Then Exit Function
    If GdipCreateBitmapFromScan0(100, 72, 0, PIXEL_FORMAT_32BPP_ARGB, 0, pBmp) <> 0 Then GoTo Limpieza
    If GdipGetImageGraphicsContext(pBmp, pGfx) <> 0 Then GoTo Limpieza
    GdipSetSmoothingMode pGfx, SMOOTHING_ANTIALIAS
    GdipGraphicsClear pGfx, ARGB_FONDO
    If GdipCreatePath(1, pPath) <> 0 Then GoTo Limpieza
    GdipStartPathFigure pPath
    GdipAddPathLine pPath, 50, 4, 88, 16
    GdipAddPathLine pPath, 88, 16, 88, 40
    GdipAddPathBezier pPath, 88, 40, 88, 56, 70, 65, 50, 69
    GdipAddPathBezier pPath, 50, 69, 30, 65, 12, 56, 12, 40
    GdipAddPathLine pPath, 12, 40, 12, 16
    GdipClosePathFigure pPath
    pt1.X = 0: pt1.Y = 0
    pt2.X = 100: pt2.Y = 72
    If GdipCreateLineBrush(pt1, pt2, ARGB_NARANJA, ARGB_MAGENTA_MORADO, 1, pBrush) = 0 Then
        GdipFillPath pGfx, pBrush, pPath
    End If
    If GdipCreateHBITMAPFromBitmap(pBmp, hBmp, ARGB_FONDO) = 0 Then
        Set DibujarLogoShiftOps = HBitmapAStdPicture(hBmp)
    End If
Limpieza:
    If pBrush <> 0 Then GdipDeleteBrush pBrush
    If pPath <> 0 Then GdipDeletePath pPath
    If pGfx <> 0 Then GdipDeleteGraphics pGfx
    If pBmp <> 0 Then GdipDisposeImage pBmp
    If token <> 0 Then GdiplusShutdown token
End Function
Private Function CrearBarraDegradada(ByVal anchoPx As Long, ByVal altoPx As Long, ByVal colorInicio As Long, ByVal colorFin As Long) As StdPicture
    Dim gdiInput As GdiplusStartupInput
    Dim pt1 As PointF, pt2 As PointF
    #If VBA7 Then
        Dim token As LongPtr, pBmp As LongPtr, pGfx As LongPtr
        Dim pBrush As LongPtr, hBmp As LongPtr
    #Else
        Dim token As Long, pBmp As Long, pGfx As Long
        Dim pBrush As Long, hBmp As Long
    #End If
    If anchoPx < 2 Or altoPx < 1 Then Exit Function
    On Error GoTo Limpieza
    gdiInput.GdiplusVersion = 1
    If GdiplusStartup(token, gdiInput) <> 0 Then Exit Function
    If GdipCreateBitmapFromScan0(anchoPx, altoPx, 0, PIXEL_FORMAT_32BPP_ARGB, 0, pBmp) <> 0 Then GoTo Limpieza
    If GdipGetImageGraphicsContext(pBmp, pGfx) <> 0 Then GoTo Limpieza
    pt1.X = 0: pt1.Y = 0
    pt2.X = anchoPx: pt2.Y = 0
    If GdipCreateLineBrush(pt1, pt2, colorInicio, colorFin, 1, pBrush) = 0 Then
        GdipFillRectangle pGfx, pBrush, 0, 0, anchoPx, altoPx
    End If
    If GdipCreateHBITMAPFromBitmap(pBmp, hBmp, ARGB_FONDO) = 0 Then
        Set CrearBarraDegradada = HBitmapAStdPicture(hBmp)
    End If
Limpieza:
    If pBrush <> 0 Then GdipDeleteBrush pBrush
    If pGfx <> 0 Then GdipDeleteGraphics pGfx
    If pBmp <> 0 Then GdipDisposeImage pBmp
    If token <> 0 Then GdiplusShutdown token
End Function
#If VBA7 Then
Private Function HBitmapAStdPicture(ByVal hBmp As LongPtr) As StdPicture
#Else
Private Function HBitmapAStdPicture(ByVal hBmp As Long) As StdPicture
#End If
    Dim uPict As PictDescBmp
    Dim iidIPic As GUID
    Dim pic As StdPicture
    If hBmp = 0 Then Exit Function
    With iidIPic
        .Data1 = &H7BF80980
        .Data2 = &HBF32
        .Data3 = &H101A
        .Data4(0) = &H8B: .Data4(1) = &HBB: .Data4(2) = &H0: .Data4(3) = &HAA
        .Data4(4) = &H0: .Data4(5) = &H30: .Data4(6) = &HC: .Data4(7) = &HAB
    End With
    With uPict
        .cbSizeOfStruct = LenB(uPict)
        .picType = 1
        .hBitmap = hBmp
        .hPal = 0
    End With
    If OleCreatePictureIndirect(uPict, iidIPic, 1, pic) = 0 Then
        Set HBitmapAStdPicture = pic
    Else
        DeleteObject hBmp
    End If
End Function

