VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmRevisionTexto 
   Caption         =   "UserForm1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmRevisionTexto.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmRevisionTexto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private WithEvents txtPalabra As MSForms.TextBox
Attribute txtPalabra.VB_VarHelpID = -1
Private WithEvents lstSugerencias As MSForms.ListBox
Attribute lstSugerencias.VB_VarHelpID = -1
Private WithEvents lblContexto As MSForms.Label
Attribute lblContexto.VB_VarHelpID = -1
Private WithEvents cmdCambiar As MSForms.CommandButton
Attribute cmdCambiar.VB_VarHelpID = -1
Private WithEvents cmdOmitir As MSForms.CommandButton
Attribute cmdOmitir.VB_VarHelpID = -1
Private WithEvents cmdOmitirTodo As MSForms.CommandButton
Attribute cmdOmitirTodo.VB_VarHelpID = -1
Private WithEvents cmdAgregar As MSForms.CommandButton
Attribute cmdAgregar.VB_VarHelpID = -1
Private WithEvents cmdCerrar As MSForms.CommandButton
Attribute cmdCerrar.VB_VarHelpID = -1

Private mLblUbicacion As MSForms.Label
Private mBtnCambiar As clsBotonUI
Private mBtnOmitir As clsBotonUI
Private mBtnOmitirTodo As clsBotonUI
Private mBtnAgregar As clsBotonUI
Private mBtnCerrar As clsBotonUI

Private mCeldas As Collection
Private mOmitidas As Object
Private mIdxCelda As Long
Private mPosActual As Long
Private mCeldaActual As Range
Private mUltimaDireccion As String
Private mPosPalabra As Long
Private mLargoPalabra As Long
Private mPalabraActual As String
Private mTotalCambios As Long
Private mTotalAgregadas As Long
Private mCancelado As Boolean
Private mActualizandoUI As Boolean

Public Sub IniciarRevision(ByVal celdas As Collection)
    Dim cambios As Long
    Dim agregadas As Long
    Dim cancelado As Boolean
    Dim resumen As String
    Dim prevScreen As Boolean
    Dim hayErrores As Boolean

    Set mCeldas = celdas
    Set mOmitidas = CreateObject("Scripting.Dictionary")
    mOmitidas.CompareMode = vbTextCompare

    PreescanearCeldas

    mIdxCelda = 1
    mPosActual = 1
    mUltimaDireccion = ""
    mTotalCambios = 0
    mTotalAgregadas = 0
    mCancelado = False

    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    hayErrores = BuscarSiguienteError()
    Application.ScreenUpdating = prevScreen

    If Not hayErrores Then
        Unload Me
        frmDialogoEstado.LanzarMensaje "¡LISTO!", "NO SE ENCONTRARON ERRORES ORTOGRÁFICOS", False
        Exit Sub
    End If

    Me.Show

    cambios = mTotalCambios
    agregadas = mTotalAgregadas
    cancelado = mCancelado
    Unload Me

    If Not cancelado Then
        If cambios > 0 And agregadas > 0 Then
            resumen = "CORREGIDAS: " & cambios & " | AGREGADAS AL DICCIONARIO: " & agregadas
            frmDialogoEstado.LanzarMensaje "¡ÉXITO!", resumen, False
        ElseIf cambios > 0 Then
            frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "REVISIÓN COMPLETADA. SE CORRIGIERON " & cambios & " PALABRA(S)", False
        ElseIf agregadas > 0 Then
            frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "SE AGREGARON " & agregadas & " PALABRA(S) AL DICCIONARIO", False
        Else
            frmDialogoEstado.LanzarMensaje "¡LISTO!", "REVISIÓN ORTOGRÁFICA COMPLETADA", False
        End If
    End If
End Sub

Private Sub PreescanearCeldas()
    Dim unicas As Object
    Dim celda As Range
    Dim texto As String
    Dim i As Long
    Dim largo As Long
    Dim posIni As Long
    Dim ch As String
    Dim palabra As String
    Dim tieneDigito As Boolean

    Set unicas = CreateObject("Scripting.Dictionary")
    unicas.CompareMode = vbTextCompare

    For Each celda In mCeldas
        texto = CStr(celda.Value2)
        i = 1
        Do While i <= Len(texto)
            ch = Mid$(texto, i, 1)
            If EsCaracterPalabra(ch) Then
                posIni = i
                tieneDigito = EsDigito(ch)
                i = i + 1
                Do While i <= Len(texto)
                    ch = Mid$(texto, i, 1)
                    If Not EsCaracterPalabra(ch) Then Exit Do
                    If EsDigito(ch) Then tieneDigito = True
                    i = i + 1
                Loop
                largo = i - posIni
                If largo > 1 And Not tieneDigito Then
                    palabra = Mid$(texto, posIni, largo)
                    If Not unicas.Exists(palabra) Then
                        unicas.Add palabra, True
                    End If
                End If
            Else
                i = i + 1
            End If
        Loop
    Next celda

    If unicas.Count > 0 Then
        Extra.PrevalidarPalabrasEnLote unicas.Keys
    End If
End Sub

Private Sub UserForm_Initialize()
    Dim extraAlto As Single
    Dim lbl As MSForms.Label

    EstilosUI.ConfigurarVentana Me, "Revisión Ortográfica", 440, 326
    extraAlto = Me.Height - Me.InsideHeight

    EstilosUI.CrearEncabezadoMenu Me, "Corrector ortográfico del documento", 390, 390, 66

    Set mLblUbicacion = Me.Controls.Add("Forms.Label.1", "lblUbicacion", True)
    With mLblUbicacion
        .Left = 20: .Top = 76: .Width = 255: .Height = 14
        .BackStyle = fmBackStyleTransparent
        .ForeColor = RGB(245, 245, 245)
        .Font.Name = "Segoe UI Semibold"
        .Font.Size = 9
    End With

    Set lblContexto = Me.Controls.Add("Forms.Label.1", "lblContexto", True)
    With lblContexto
        .Left = 20: .Top = 94: .Width = 255: .Height = 36
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(38, 38, 38)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = EstilosUI.COLOR_LINEA
        .ForeColor = RGB(210, 210, 210)
        .Font.Name = "Segoe UI"
        .Font.Size = 8.5
        .WordWrap = True
    End With

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblCorregir", True)
    With lbl
        .Left = 20: .Top = 136: .Width = 255: .Height = 14
        .Caption = "Cambiar por:"
        .BackStyle = fmBackStyleTransparent
        .ForeColor = RGB(180, 180, 180)
        .Font.Name = "Segoe UI"
        .Font.Size = 8.5
    End With

    Set txtPalabra = Me.Controls.Add("Forms.TextBox.1", "txtPalabra", True)
    With txtPalabra
        .Left = 20: .Top = 152: .Width = 255: .Height = 22
        .BackColor = RGB(45, 45, 45)
        .ForeColor = RGB(255, 255, 255)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(100, 100, 100)
        .Font.Name = "Segoe UI"
        .Font.Size = 10
    End With

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblSug", True)
    With lbl
        .Left = 20: .Top = 180: .Width = 255: .Height = 14
        .Caption = "Sugerencias (doble clic para cambiar):"
        .BackStyle = fmBackStyleTransparent
        .ForeColor = RGB(180, 180, 180)
        .Font.Name = "Segoe UI"
        .Font.Size = 8.5
    End With

    Set lstSugerencias = Me.Controls.Add("Forms.ListBox.1", "lstSugerencias", True)
    With lstSugerencias
        .Left = 20: .Top = 196: .Width = 255: .Height = 80
        .BackColor = RGB(45, 45, 45)
        .ForeColor = RGB(240, 240, 240)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(100, 100, 100)
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
    End With

    Set cmdCambiar = Me.Controls.Add("Forms.CommandButton.1", "cmdCambiar", True)
    Set cmdOmitir = Me.Controls.Add("Forms.CommandButton.1", "cmdOmitir", True)
    Set cmdOmitirTodo = Me.Controls.Add("Forms.CommandButton.1", "cmdOmitirTodo", True)
    Set cmdAgregar = Me.Controls.Add("Forms.CommandButton.1", "cmdAgregar", True)
    Set cmdCerrar = Me.Controls.Add("Forms.CommandButton.1", "cmdCerrar", True)

    Set mBtnCambiar = EstilosUI.RegistrarBoton(Me, cmdCambiar, "CAMBIAR", "PRIMARIO", 290, 94, 120, 28, True, False)
    Set mBtnOmitir = EstilosUI.RegistrarBoton(Me, cmdOmitir, "OMITIR", "SECUNDARIO", 290, 130, 120, 28, False, False)
    Set mBtnOmitirTodo = EstilosUI.RegistrarBoton(Me, cmdOmitirTodo, "OMITIR TODO", "SECUNDARIO", 290, 166, 120, 28, False, False)
    Set mBtnAgregar = EstilosUI.RegistrarBoton(Me, cmdAgregar, "AGREGAR", "EXITO", 290, 202, 120, 28, False, False)
    Set mBtnCerrar = EstilosUI.RegistrarBoton(Me, cmdCerrar, "CERRAR", "SECUNDARIO", 290, 248, 120, 28, False, True)

    Me.Height = 296 + extraAlto
End Sub

Private Sub UserForm_Activate()
    EstilosUI.AplicarBarraOscura Me, EstilosUI.COLOR_LINEA
    EstilosUI.AplicarFocoInicial Me, txtPalabra
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub

Private Sub txtPalabra_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub

Private Sub lstSugerencias_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub

Private Sub lblContexto_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EstilosUI.LimpiarHoverForm Me
End Sub

Private Sub txtPalabra_Enter()
    EstilosUI.SincronizarFocoForm Me
End Sub

Private Sub lstSugerencias_Enter()
    EstilosUI.SincronizarFocoForm Me
End Sub

Private Sub lstSugerencias_Click()
    If mActualizandoUI Then Exit Sub
    If lstSugerencias.ListIndex >= 0 Then
        txtPalabra.Text = lstSugerencias.List(lstSugerencias.ListIndex)
    End If
End Sub

Private Sub lstSugerencias_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If lstSugerencias.ListIndex >= 0 Then
        txtPalabra.Text = lstSugerencias.List(lstSugerencias.ListIndex)
        cmdCambiar_Click
    End If
End Sub

Public Sub cmdCambiar_Click()
    Dim reemplazo As String
    Dim textoActual As String
    Dim textoNuevo As String
    Dim prevEvents As Boolean

    reemplazo = Trim$(txtPalabra.Text)
    If Len(reemplazo) = 0 Then
        EstilosUI.AplicarFocoInicial Me, txtPalabra
        Exit Sub
    End If

    If Not mCeldaActual Is Nothing Then
        textoActual = CStr(mCeldaActual.Value2)
        textoNuevo = Left$(textoActual, mPosPalabra - 1) & reemplazo & Mid$(textoActual, mPosPalabra + mLargoPalabra)

        prevEvents = Application.EnableEvents
        On Error GoTo RestaurarEventos
        Application.EnableEvents = False
        mCeldaActual.Value = textoNuevo
        Application.EnableEvents = prevEvents
        On Error GoTo 0

        mPosActual = mPosPalabra + Len(reemplazo)
        mTotalCambios = mTotalCambios + 1
    End If

    AvanzarOSalir
    Exit Sub

RestaurarEventos:
    Application.EnableEvents = prevEvents
AvanzarOSalir
End Sub
Public Sub cmdOmitir_Click()
AvanzarOSalir
End Sub
Public Sub cmdOmitirTodo_Click()
If Len(mPalabraActual) > 0 Then
If Not mOmitidas.Exists(mPalabraActual) Then
mOmitidas.Add mPalabraActual, True
End If
End If
AvanzarOSalir
End Sub
Public Sub cmdAgregar_Click()
If Len(mPalabraActual) > 0 Then
Extra.GuardarPalabraEnDiccionario mPalabraActual
mTotalAgregadas = mTotalAgregadas + 1
End If
AvanzarOSalir
End Sub
Public Sub cmdCerrar_Click()
mCancelado = True
Me.Hide
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
If CloseMode = vbFormControlMenu Then
Cancel = True
mCancelado = True
Me.Hide
End If
End Sub
Private Sub UserForm_Terminate()
EstilosUI.LimpiarRegistroForm Me
Set mBtnCambiar = Nothing
Set mBtnOmitir = Nothing
Set mBtnOmitirTodo = Nothing
Set mBtnAgregar = Nothing
Set mBtnCerrar = Nothing
Set mCeldas = Nothing
Set mOmitidas = Nothing
Set mCeldaActual = Nothing
End Sub
Private Sub AvanzarOSalir()
Dim prevScreen As Boolean
Dim haySiguiente As Boolean
prevScreen = Application.ScreenUpdating
Application.ScreenUpdating = False
haySiguiente = BuscarSiguienteError()
Application.ScreenUpdating = prevScreen
If Not haySiguiente Then
Me.Hide
End If
End Sub
Private Function BuscarSiguienteError() As Boolean
Dim celda As Range
Dim texto As String
Dim posIni As Long
Dim largo As Long
Dim i As Long
Dim ch As String
Dim palabra As String
Dim tieneDigito As Boolean
Do While mIdxCelda <= mCeldas.Count
Set celda = mCeldas(mIdxCelda)
texto = CStr(celda.Value2)
i = mPosActual
Do While i <= Len(texto)
ch = Mid$(texto, i, 1)
If EsCaracterPalabra(ch) Then
posIni = i
tieneDigito = EsDigito(ch)
i = i + 1
Do While i <= Len(texto)
ch = Mid$(texto, i, 1)
If Not EsCaracterPalabra(ch) Then Exit Do
If EsDigito(ch) Then tieneDigito = True
i = i + 1
Loop
largo = i - posIni
mPosActual = i
If largo > 1 And Not tieneDigito Then
palabra = Mid$(texto, posIni, largo)
If Not mOmitidas.Exists(palabra) Then
If Not Extra.EsPalabraValida(palabra) Then
Set mCeldaActual = celda
mPosPalabra = posIni
mLargoPalabra = largo
mPalabraActual = palabra
MostrarErrorActual
BuscarSiguienteError = True
Exit Function
End If
End If
End If
Else
i = i + 1
End If
Loop
mIdxCelda = mIdxCelda + 1
mPosActual = 1
Loop
End Function
Private Sub MostrarErrorActual()
Dim prevEvents As Boolean
Dim dirActual As String
dirActual = mCeldaActual.Address(False, False)
If dirActual <> mUltimaDireccion Then
mUltimaDireccion = dirActual
prevEvents = Application.EnableEvents
On Error Resume Next
Application.EnableEvents = False
Application.GoTo mCeldaActual, False
Application.EnableEvents = prevEvents
On Error GoTo 0
End If
mLblUbicacion.Caption = "Celda " & dirActual & " — No está en el diccionario:"
lblContexto.Caption = ObtenerExtractoContexto(CStr(mCeldaActual.Value2), mPosPalabra, mLargoPalabra)
CargarSugerencias mPalabraActual
If Me.visible Then
EstilosUI.AplicarFocoInicial Me, txtPalabra
End If
End Sub
Private Sub CargarSugerencias(ByVal palabra As String)
Dim sugs As Variant
Dim i As Long
mActualizandoUI = True
lstSugerencias.Clear
sugs = Extra.ObtenerSugerenciasWord(palabra)
If IsArray(sugs) Then
On Error Resume Next
For i = LBound(sugs) To UBound(sugs)
lstSugerencias.AddItem CStr(sugs(i))
Next i
On Error GoTo 0
End If
If lstSugerencias.ListCount > 0 Then
lstSugerencias.ListIndex = 0
txtPalabra.Text = lstSugerencias.List(0)
Else
txtPalabra.Text = palabra
End If
mActualizandoUI = False
End Sub
Private Function ObtenerExtractoContexto(ByVal texto As String, ByVal posIni As Long, ByVal largo As Long) As String
Const margen As Long = 38
Dim ini As Long
Dim fin As Long
Dim antes As String
Dim palabra As String
Dim despues As String
Dim prefijo As String
Dim sufijo As String
ini = posIni - margen
If ini < 1 Then
ini = 1
Else
prefijo = "..."
End If
fin = posIni + largo - 1 + margen
If fin > Len(texto) Then
fin = Len(texto)
Else
sufijo = "..."
End If
antes = Mid$(texto, ini, posIni - ini)
palabra = Mid$(texto, posIni, largo)
despues = Mid$(texto, posIni + largo, fin - (posIni + largo) + 1)
ObtenerExtractoContexto = LimpiarSaltos(prefijo & antes & "[" & palabra & "]" & despues & sufijo)
End Function
Private Function LimpiarSaltos(ByVal s As String) As String
s = Replace(s, vbCrLf, " ")
s = Replace(s, vbCr, " ")
s = Replace(s, vbLf, " ")
LimpiarSaltos = s
End Function
Private Function EsCaracterPalabra(ByVal ch As String) As Boolean
Dim codigo As Long
codigo = AscW(ch)
If (codigo >= 65 And codigo <= 90) Or (codigo >= 97 And codigo <= 122) Or (codigo >= 48 And codigo <= 57) Then
EsCaracterPalabra = True
Else
EsCaracterPalabra = (InStr(1, "ÁÉÍÓÚÜÑáéíóúüñ", ch, vbBinaryCompare) > 0)
End If
End Function
Private Function EsDigito(ByVal ch As String) As Boolean
Dim codigo As Long
codigo = AscW(ch)
EsDigito = (codigo >= 48 And codigo <= 57)
End Function
