Attribute VB_Name = "Botones"
Option Explicit
Public Sub EstilizarBotonAtajosPlantilla(ByVal nombreMacro As String, Optional ByVal nombreForma As String = "btnListaAtajos")
    Dim ws As Worksheet
    Dim rng As Range
    Dim shp As Shape
    Dim padX As Single
    Dim padY As Single
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    Set rng = ws.Range("J25:K28")
    padX = 3!
    padY = 3!
    On Error Resume Next
    Set shp = ws.Shapes(nombreForma)
    If Not shp Is Nothing Then
        shp.Delete
        Set shp = Nothing
    End If
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, rng.Left + padX, rng.Top + padY, Application.Max(40!, rng.Width - (padX * 2!)), Application.Max(20!, rng.Height - (padY * 2!)))
    On Error GoTo 0
    If shp Is Nothing Then Exit Sub
    shp.Name = nombreForma
    shp.Placement = xlMoveAndSize
    shp.Adjustments(1) = 0.2!
    With shp.Fill
        .visible = msoTrue
        .TwoColorGradient msoGradientHorizontal, 1
        .ForeColor.RGB = RGB(255, 91, 0)
        .BackColor.RGB = RGB(89, 40, 139)
    End With
    shp.Line.visible = msoTrue
    shp.Line.ForeColor.RGB = RGB(240, 140, 255)
    shp.Line.Weight = 1.5!
    With shp.TextFrame2
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextRange.Text = "Lista de Atajos"
        With .TextRange.Font
            .Name = "Segoe UI"
            .Size = 10
            .Bold = msoTrue
            .Fill.ForeColor.RGB = RGB(250, 250, 250)
        End With
    End With
    If Len(Trim$(nombreMacro)) > 0 Then
        shp.OnAction = nombreMacro
    End If
End Sub
Public Sub CrearBotonBloqueoPlantilla(Optional ByVal nombreForma As String = "btnBloqueoRutas")
    Dim ws As Worksheet
    Dim rng As Range
    Dim shp As Shape
    Dim padX As Single
    Dim padY As Single
    Dim estabaProtegida As Boolean
    Dim claveAct As String
    Dim detalleErr As String
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    On Error GoTo 0
    If ws Is Nothing Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE ENCONTRÓ LA HOJA 'PLANTILLA'", True
        Exit Sub
    End If
    estabaProtegida = ws.ProtectContents
    claveAct = Mantenimiento.ObtenerClaveHojaPlantilla()
    On Error GoTo ErrBtn
    If estabaProtegida Then ws.Unprotect Password:=claveAct
    Set rng = ws.Range("Z15").MergeArea
    padX = 3!
    padY = 3!
    On Error Resume Next
    Set shp = ws.Shapes(nombreForma)
    If Not shp Is Nothing Then
        shp.Delete
        Set shp = Nothing
    End If
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, rng.Left + padX, rng.Top + padY, Application.Max(130!, rng.Width - (padX * 2!)), Application.Max(24!, rng.Height - (padY * 2!)))
    On Error GoTo ErrBtn
    If shp Is Nothing Then Err.Raise vbObjectError + 520, , "No se pudo insertar la forma en Z15."
    With shp
        .Name = nombreForma
        .Placement = xlMoveAndSize
        .Adjustments(1) = 0.2!
        .Shadow.visible = msoFalse
        .Line.visible = msoTrue
        .Line.Weight = 1.5!
        With .TextFrame2
            .VerticalAnchor = msoAnchorMiddle
            .WordWrap = msoTrue
            .MarginLeft = 4
            .MarginRight = 4
            .MarginTop = 2
            .MarginBottom = 2
            With .TextRange
                .ParagraphFormat.Alignment = msoAlignCenter
                With .Font
                    .Name = "Segoe UI"
                    .Size = 10
                    .Bold = msoTrue
                    .Fill.ForeColor.RGB = RGB(250, 250, 250)
                End With
            End With
        End With
        .OnAction = "AlternarBloqueoRutasPlantilla"
        On Error Resume Next
        .DrawingObject.PrintObject = False
        On Error GoTo ErrBtn
    End With
    If estabaProtegida Then
        Mantenimiento.ProtegerRutasPlantilla True
    Else
        ActualizarBotonBloqueoPlantilla nombreForma
    End If
    frmDialogoEstado.LanzarMensaje "¡LISTO!", "BOTÓN CREADO EN 'PLANTILLA' (Z15).", False
    Exit Sub
ErrBtn:
    detalleErr = Err.Description
    If estabaProtegida And Not ws.ProtectContents Then
        Mantenimiento.ProtegerRutasPlantilla True
    End If
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDO CREAR EL BOTÓN: " & detalleErr, True
End Sub
Public Sub AlternarBloqueoRutasPlantilla()
    Dim ws As Worksheet
    Dim claveIngresada As String
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    If ws.ProtectContents Then
        claveIngresada = Trim$(InputBox("Ingresa la contraseña de las rutas para desbloquear J15:J18 y W15:W18:", "Desbloquear rutas"))
        If Len(claveIngresada) = 0 Then Exit Sub
        On Error Resume Next
        ws.Unprotect Password:=claveIngresada
        Err.Clear
        On Error GoTo 0
        If ws.ProtectContents Then
            frmDialogoEstado.LanzarMensaje "¡ACCESO DENEGADO!", "CONTRASEÑA INCORRECTA", True
            Exit Sub
        End If
        ActualizarBotonBloqueoPlantilla
        frmDialogoEstado.LanzarMensaje "RUTAS DESBLOQUEADAS", "YA PUEDES EDITAR J15:J18 Y W15:W18. PULSA EL BOTÓN DE NUEVO AL TERMINAR.", False
    Else
        Mantenimiento.ProtegerRutasPlantilla True
        If ws.ProtectContents Then
            frmDialogoEstado.LanzarMensaje "RUTAS BLOQUEADAS", "J15:J18 Y W15:W18 VOLVIERON A QUEDAR PROTEGIDAS.", False
        End If
    End If
End Sub
Public Sub ActualizarBotonBloqueoPlantilla(Optional ByVal nombreForma As String = "btnBloqueoRutas", Optional ByVal estaProtegida As Variant)
    Dim ws As Worksheet
    Dim shp As Shape
    Dim protegida As Boolean
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    If ws Is Nothing Then Exit Sub
    Set shp = ws.Shapes(nombreForma)
    If shp Is Nothing Then Exit Sub
    If IsMissing(estaProtegida) Then
        protegida = ws.ProtectContents
    Else
        protegida = CBool(estaProtegida)
    End If
    With shp.Fill
        .visible = msoTrue
        .TwoColorGradient msoGradientHorizontal, 1
        If protegida Then
            .ForeColor.RGB = RGB(255, 91, 0)
            .BackColor.RGB = RGB(89, 40, 139)
        Else
            .ForeColor.RGB = RGB(180, 40, 30)
            .BackColor.RGB = RGB(58, 22, 34)
        End If
    End With
    If protegida Then
        shp.Line.ForeColor.RGB = RGB(240, 140, 255)
        shp.TextFrame2.TextRange.Text = "Desbloquear Rutas"
    Else
        shp.Line.ForeColor.RGB = RGB(255, 165, 110)
        shp.TextFrame2.TextRange.Text = "Bloquear Rutas"
    End If
    On Error GoTo 0
End Sub

