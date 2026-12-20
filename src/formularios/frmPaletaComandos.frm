VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPaletaComandos 
   Caption         =   "UserForm1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmPaletaComandos.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmPaletaComandos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private WithEvents cmdCerrar As MSForms.CommandButton
Attribute cmdCerrar.VB_VarHelpID = -1
Private mBtnCerrar As clsBotonUI
Private mItems As Collection
Private mItemActivo As clsItemAtajo
Private Sub UserForm_Initialize()
    Const ANCHO_PILL As Single = 112
    Const ALTO_PILL As Single = 22
    Const PASO_FILA As Single = 28

    Dim atajos As Variant
    Dim i As Long
    Dim Y As Single
    Dim anchoInterno As Single
    Dim extraAlto As Single
    Dim imgTecla As MSForms.Image
    Dim lblTecla As MSForms.Label
    Dim lblDesc As MSForms.Label
    Dim item As clsItemAtajo

    Set mItems = New Collection

    ' Formato: Array("Atajo", "Descripción", "NombreExactoDeLaMacro")
    atajos = Array( _
        Array("Ctrl + Shift + Z", "Ajusta imagen a tamaño pequeño", "Imagenes4"), _
        Array("Ctrl + Shift + W", "Ajusta imágenes a tamaño estándar", "Imagenes12"), _
        Array("Ctrl + Shift + A", "Auto guardado", "IniciarAutoguardado"), _
        Array("Ctrl + Shift + B", "Autocorrector", "RevisarOrtografia"), _
        Array("Ctrl + Shift + X", "Bloquear o desbloquear cuadro/filas", "BloquearFilas"), _
        Array("Ctrl + F", "Limpieza y plantilla", "MostrarMenuLimpiar"), _
        Array("Ctrl + Shift + M", "Desactiva autoajuste de imágenes", "EtiquetarImagen"), _
        Array("Ctrl + Shift + C", "Desbloquear todas las filas", "DesbloquearTodasLasFilas"), _
        Array("Ctrl + M", "Figuras", "MostrarSelectorFiguras"), _
        Array("Ctrl + H", "Insertar secciones", "MostrarSelectorSecciones"), _
        Array("Ctrl + Shift + Q", "Inserta más recuadros en la fila activa", "Formato"), _
        Array("Ctrl + V", "Pegado especial de imágenes", "PegarEspecialComando"), _
        Array("Ctrl + Shift + H", "Varios formatos", "MostrarSelectorFormatos") _
)


    EstilosUI.ConfigurarVentana Me, "Atajos de la Suite", 435, 300
    anchoInterno = Me.InsideWidth
    extraAlto = Me.Height - Me.InsideHeight

    EstilosUI.CrearEncabezadoMenu Me, "Haz clic en cualquier atajo para ejecutarlo", anchoInterno - 40, anchoInterno - 40, 68

    Y = 82
    For i = LBound(atajos) To UBound(atajos)
        Set imgTecla = Me.Controls.Add("Forms.Image.1", "imgTecla" & i, True)
        With imgTecla
            .Left = 20
            .Top = Y
            .Width = ANCHO_PILL
            .Height = ALTO_PILL
            .PictureSizeMode = fmPictureSizeModeStretch
            .BorderStyle = fmBorderStyleNone
            .BackStyle = fmBackStyleOpaque
            .BackColor = EstilosUI.COLOR_FONDO
        End With

        Set lblTecla = Me.Controls.Add("Forms.Label.1", "lblTecla" & i, True)
        With lblTecla
            .Left = 20
            .Top = Y + (ALTO_PILL - 13) / 2
            .Width = ANCHO_PILL
            .Height = 13
            .Caption = CStr(atajos(i)(0))
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .TextAlign = fmTextAlignCenter
            .Font.Name = "Segoe UI Semibold"
            .Font.Size = 8.5
            .Font.Bold = False
        End With

        Set lblDesc = Me.Controls.Add("Forms.Label.1", "lblDesc" & i, True)
        With lblDesc
            .Left = 20 + ANCHO_PILL + 12
            .Top = Y + (ALTO_PILL - 16) / 2
            .Width = anchoInterno - (20 + ANCHO_PILL + 12) - 20
            .Height = 16
            .Caption = CStr(atajos(i)(1))
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .TextAlign = fmTextAlignLeft
            .Font.Name = "Segoe UI"
            .Font.Size = 9.5
        End With

        Set item = New clsItemAtajo
        item.Configurar Me, imgTecla, lblTecla, lblDesc, ANCHO_PILL, ALTO_PILL, CStr(atajos(i)(2))
        mItems.Add item

        Y = Y + PASO_FILA
    Next i

    Set cmdCerrar = Me.Controls.Add("Forms.CommandButton.1", "cmdCerrar", True)
    Set mBtnCerrar = EstilosUI.RegistrarBoton(Me, cmdCerrar, "CERRAR", "SECUNDARIO", anchoInterno - 20 - 135, Y + 10, 135, 32, False, True)

    Me.Height = (Y + 56) + extraAlto
End Sub
Private Sub UserForm_Activate()
    EstilosUI.AplicarBarraOscura Me, EstilosUI.COLOR_LINEA
    EstilosUI.AplicarFocoInicial Me, cmdCerrar
End Sub
Public Sub MarcarHover(ByVal item As clsItemAtajo)
    If mItemActivo Is item Then Exit Sub
    If Not item Is Nothing Then EstilosUI.LimpiarHoverForm Me
    If Not mItemActivo Is Nothing Then mItemActivo.SetEstado "NORMAL"
    Set mItemActivo = item
    If Not mItemActivo Is Nothing Then mItemActivo.SetEstado "HOVER"
End Sub
Public Sub EjecutarAtajoDesdeUI(ByVal nombreMacro As String)
    Dim nombreLibro As String

    If Len(Trim$(nombreMacro)) = 0 Then Exit Sub

    nombreLibro = Replace(ThisWorkbook.Name, "'", "''")
    Application.OnTime Now, "'" & nombreLibro & "'!" & nombreMacro
    Unload Me
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    MarcarHover Nothing
    EstilosUI.ActualizarHoverPorCoordenadas Me, X, Y
End Sub
Public Sub cmdCerrar_Click()
    Unload Me
End Sub
Private Sub UserForm_Terminate()
    Dim item As clsItemAtajo

    EstilosUI.LimpiarRegistroForm Me
    Set mBtnCerrar = Nothing
    Set mItemActivo = Nothing

    If Not mItems Is Nothing Then
        For Each item In mItems
            item.Liberar
        Next item
        Set mItems = Nothing
    End If
End Sub

