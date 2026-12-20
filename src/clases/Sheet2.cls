VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit
Private Sub Worksheet_Change(ByVal Target As Range)
    Const FILA_INICIO As Long = 13
    Const DESPLAZAMIENTO_HORA As Long = -2
    If Not Application.EnableEvents Then Exit Sub
    Dim celdaEditada As Range
    Set celdaEditada = Target.Cells(1, 1)
    If celdaEditada.Column <> 3 Or celdaEditada.Row < FILA_INICIO Then Exit Sub
    If Target.CountLarge > 1 Then
        If Not celdaEditada.MergeCells Then Exit Sub
    End If
    If IsError(celdaEditada.Value2) Then Exit Sub
    If Len(Trim$(CStr(celdaEditada.Value2))) = 0 Then Exit Sub
    Dim filaHora As Long
    filaHora = celdaEditada.Row + DESPLAZAMIENTO_HORA
    Dim celdaHora As Range
    Set celdaHora = Me.Cells(filaHora, 4)
    If Not IsEmpty(celdaHora.Value2) Then Exit Sub
    If IsError(Me.Cells(filaHora, 3).Value2) Then Exit Sub
    If InStr(1, CStr(Me.Cells(filaHora, 3).Value2), "Hora", vbTextCompare) = 0 Then Exit Sub
    On Error GoTo Salir
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    celdaHora.NumberFormat = "hh:mm"
    celdaHora.Value = Time
Salir:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Static conteoPrevio As Long
    Static ultimoChequeo As Double
    Dim conteoActual As Long
    Dim ahora As Double
    Dim huboNuevaForma As Boolean
    Dim seguirFila As Boolean
    Dim modoPlacement As Long
    Dim filaCorte As Long
    Dim altoObjetivo As Single
    Dim anchoObjetivo As Single
    Dim altoMinimo As Single
    Dim img As Shape
    conteoActual = Me.Shapes.Count
    If conteoActual = 0 Then
        conteoPrevio = 0
        Exit Sub
    End If
    ahora = Timer
    If conteoActual = conteoPrevio And Abs(ahora - ultimoChequeo) < 0.4 Then
        Exit Sub
    End If
    huboNuevaForma = (conteoActual > conteoPrevio)
    conteoPrevio = conteoActual
    ultimoChequeo = ahora
    seguirFila = Mantenimiento.ObtenerImgSeguirFilaLibro()
    modoPlacement = Mantenimiento.ObtenerPlacementImagenes()
    filaCorte = Mantenimiento.ObtenerFilaCorteLimpiezaLibro()
    altoObjetivo = CSng(Mantenimiento.ObtenerAltoImg12Cm() * 28.35)
    anchoObjetivo = CSng(Mantenimiento.ObtenerAnchoImg12Cm() * 28.35)
    altoMinimo = CSng(Mantenimiento.ObtenerAltoImg4Cm() * 28.35)
    On Error Resume Next
    For Each img In Me.Shapes
        If img.Type = msoPicture Or img.Type = msoLinkedPicture Then
            If img.TopLeftCell.Row >= filaCorte Then
                If img.Placement <> modoPlacement Then img.Placement = modoPlacement
                If Not seguirFila Or huboNuevaForma Then
                    If img.Height >= altoMinimo Then
                        If Abs(img.Height - altoObjetivo) > 0.5 Or Abs(img.Width - anchoObjetivo) > 0.5 Then
                            If Not IsRestringidTagged(img) Then
                                img.LockAspectRatio = msoFalse
                                img.Height = altoObjetivo
                                img.Width = anchoObjetivo
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next img
    On Error GoTo 0
End Sub
Private Function IsRestringidTagged(ByVal shp As Shape) As Boolean
    Dim altText As String, titleText As String
    On Error Resume Next
    altText = shp.AlternativeText
    titleText = shp.Title
    On Error GoTo 0
    IsRestringidTagged = (InStr(1, altText, "Restringid", vbTextCompare) > 0) _
                      Or (InStr(1, titleText, "Restringid", vbTextCompare) > 0)
End Function




