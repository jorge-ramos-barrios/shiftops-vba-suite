Attribute VB_Name = "Figuras"
Option Explicit
Public Function CmToPt(ByVal cm As Double) As Single
    CmToPt = cm * 28.3464567
End Function
Public Sub CrearElipse()
    CrearFormaBasica msoShapeOval, 2.38, 3.2, "Elipse_"
End Sub
Public Sub CrearRectangulo()
    CrearFormaBasica msoShapeRectangle, 2.38, 2.46, "Rectangulo_"
End Sub
Public Sub CrearFlecha()
    Dim ws As Worksheet, shp As Shape
    Dim X As Single, Y As Single

    Set ws = ActiveSheet
    ObtenerOrigenSeleccion X, Y

    Set shp = ws.Shapes.AddLine(BeginX:=X, BeginY:=Y, EndX:=X + CmToPt(0.71), EndY:=Y + CmToPt(0.58))
    With shp.Line
        .ForeColor.RGB = RGB(213, 17, 17)
        .Weight = 1.5
        .EndArrowheadStyle = msoArrowheadTriangle
    End With
    shp.Name = "Flecha_" & Format(Now, "yyyymmdd_hhnnss")
    shp.ZOrder msoBringToFront
End Sub
Public Sub MostrarSelectorFiguras()
Attribute MostrarSelectorFiguras.VB_ProcData.VB_Invoke_Func = "m\n14"
    frmSelectorFiguras.Show
End Sub
Private Sub CrearFormaBasica(ByVal tipoForma As MsoAutoShapeType, ByVal anchoCm As Double, ByVal altoCm As Double, ByVal prefijo As String)
    Dim ws As Worksheet, shp As Shape
    Dim X As Single, Y As Single

    Set ws = ActiveSheet
    ObtenerOrigenSeleccion X, Y

    Set shp = ws.Shapes.AddShape(Type:=tipoForma, Left:=X, Top:=Y, Width:=CmToPt(anchoCm), Height:=CmToPt(altoCm))
    With shp
        .Fill.visible = msoFalse
        .Line.visible = msoTrue
        .Line.ForeColor.RGB = RGB(213, 17, 17)
        .Line.Weight = 1.5
        .LockAspectRatio = msoFalse
        .Name = prefijo & Format(Now, "yyyymmdd_hhnnss")
        .ZOrder msoBringToFront
    End With
End Sub
Private Sub ObtenerOrigenSeleccion(ByRef X As Single, ByRef Y As Single)
    On Error GoTo UsarCelda
    If TypeName(Selection) = "ShapeRange" Then
        X = Selection.ShapeRange(1).Left
        Y = Selection.ShapeRange(1).Top
        Exit Sub
    ElseIf TypeName(Selection) = "Picture" Then
        X = Selection.Left
        Y = Selection.Top
        Exit Sub
    End If

UsarCelda:
    X = ActiveCell.Left
    Y = ActiveCell.Top
End Sub
