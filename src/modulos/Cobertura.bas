Attribute VB_Name = "Cobertura"
Option Explicit
Public Sub CargarPerfilA()
    CopiarPerfil "P23:AA30", "B4:M11"
End Sub
Public Sub CargarPerfilC()
    CopiarPerfil "P40:AA47", "B4:M11"
End Sub
Public Sub CargarPerfilB()
    CopiarPerfil "P32:AA38", "B4:M10"
End Sub
Public Sub CargarPerfilExtendido()
    CopiarPerfil "P119:AA126", "B4:M11"
End Sub
Private Sub CopiarPerfil(ByVal rngOrigen As String, ByVal rngDestino As String)
    Dim wsOrigen As Worksheet, origen As Range, destino As Range
    Dim rngTemp As Range, oCell As Range, dCell As Range, i As Long
    
    On Error GoTo SafeExit
    Set wsOrigen = ThisWorkbook.Worksheets("Plantilla")
    Set origen = wsOrigen.Range(rngOrigen)
    Set destino = ActiveSheet.Range(rngDestino)
    
    If origen.Rows.Count <> destino.Rows.Count Or origen.Columns.Count <> destino.Columns.Count Then
        MsgBox "Las áreas no tienen el mismo tamaño:" & vbCrLf & _
               "Origen: " & origen.Rows.Count & "x" & origen.Columns.Count & vbCrLf & _
               "Destino: " & destino.Rows.Count & "x" & destino.Columns.Count, vbExclamation
        GoTo SafeExit
    End If
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    origen.Copy
    destino.PasteSpecial xlPasteAll
    destino.PasteSpecial xlPasteColumnWidths
    
    For i = 1 To origen.Rows.Count
        destino.Rows(i).RowHeight = origen.Rows(i).RowHeight
    Next i
    
    On Error Resume Next
    Set rngTemp = origen.SpecialCells(xlCellTypeFormulas)
    On Error GoTo SafeExit
    If Not rngTemp Is Nothing Then
        For Each oCell In rngTemp
            Set dCell = destino.Cells(oCell.Row - origen.Row + 1, oCell.Column - origen.Column + 1)
            dCell.Formula = Application.ConvertFormula(oCell.Formula, xlA1, xlA1, True, oCell)
        Next oCell
    End If
    
    Set rngTemp = Nothing
    On Error Resume Next
    Set rngTemp = origen.SpecialCells(xlCellTypeAllValidation)
    On Error GoTo SafeExit
    If Not rngTemp Is Nothing Then
        For Each oCell In rngTemp
            Set dCell = destino.Cells(oCell.Row - origen.Row + 1, oCell.Column - origen.Column + 1)
            copiarValidacion oCell, dCell, wsOrigen
        Next oCell
    End If

SafeExit:
    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE REALIZO LA ACCIÓN", True
End Sub
Private Sub copiarValidacion(ByVal oCell As Range, ByVal dCell As Range, ByVal ws As Worksheet)
    Dim f1 As String, f2 As String
    On Error Resume Next
    With oCell.Validation
        f1 = AjustarRef(.Formula1, oCell, ws)
        f2 = AjustarRef(.Formula2, oCell, ws)
        dCell.Validation.Delete
        dCell.Validation.Add .Type, .AlertStyle, .Operator, f1, f2
        dCell.Validation.IgnoreBlank = .IgnoreBlank
        dCell.Validation.InCellDropdown = .InCellDropdown
        dCell.Validation.ErrorTitle = .ErrorTitle
        dCell.Validation.ErrorMessage = .ErrorMessage
        dCell.Validation.InputTitle = .InputTitle
        dCell.Validation.InputMessage = .InputMessage
        dCell.Validation.ShowError = .ShowError
        dCell.Validation.ShowInput = .ShowInput
    End With
End Sub
Private Function AjustarRef(ByVal f As String, ByVal cel As Range, ByVal ws As Worksheet) As String
    Dim ref As String, testRng As Range
    If Left$(f, 1) = "=" Then
        f = Application.ConvertFormula(f, xlA1, xlA1, True, cel)
        ref = Mid$(f, 2)
        On Error Resume Next
        Set testRng = ws.Range(ref)
        If Err.Number = 0 Then f = "='" & ws.Name & "'!" & ref
    End If
    AjustarRef = f
End Function


