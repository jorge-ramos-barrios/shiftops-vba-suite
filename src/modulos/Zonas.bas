Attribute VB_Name = "Zonas"
Option Explicit
Public Sub InsertarSeccionA()
    InsertarBloque "100:117", True, False, True
End Sub
Public Sub InsertarSeccionB()
    InsertarBloque "49:95", False, True, False
End Sub
Private Sub InsertarBloque(ByVal filasOrigen As String, ByVal eliminarFilaExtra As Boolean, ByVal copiarValidacion As Boolean, ByVal mostrarErrores As Boolean)
    Dim wsOrigen As Worksheet, wsDestino As Worksheet, origen As Range
    Dim rngTemp As Range, oCell As Range, dCell As Range
    Dim filaDestino As Long, i As Long
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    Dim oldCalc As XlCalculation
    Dim cambioEntorno As Boolean
    Dim errNum As Long

    On Error GoTo SafeExit
    If Not TypeOf Selection Is Range Then
        If mostrarErrores Then frmDialogoEstado.LanzarMensaje "¡ERROR!", "SELECCIONA UNA FILA VÁLIDA", True
        Exit Sub
    End If

    Set wsOrigen = ThisWorkbook.Worksheets("Plantilla")
    Set wsDestino = ActiveSheet
    filaDestino = Selection.Row

    If wsDestino.Name = wsOrigen.Name Or filaDestino < 1 Then
        If mostrarErrores And wsDestino.Name = wsOrigen.Name Then
            frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO PUEDES INSERTAR EN LA HOJA 'Plantilla'. SELECCIONA UNA HOJA DISTINTA", True
        End If
        Exit Sub
    End If

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    oldCalc = Application.Calculation

    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    cambioEntorno = True

    Set origen = wsOrigen.Rows(filasOrigen)
    origen.Copy
    wsDestino.Rows(filaDestino).Insert Shift:=xlDown

    If eliminarFilaExtra Then
        wsDestino.Rows(filaDestino + origen.Rows.Count).Delete
    Else
        origen.Copy
        wsDestino.Rows(filaDestino).Resize(origen.Rows.Count).PasteSpecial xlPasteColumnWidths
        For i = 1 To origen.Rows.Count
            wsDestino.Rows(filaDestino + i - 1).RowHeight = origen.Rows(i).RowHeight
        Next i
    End If

    If copiarValidacion Then
        On Error Resume Next
        Set rngTemp = origen.SpecialCells(xlCellTypeAllValidation)
        On Error GoTo SafeExit
        If Not rngTemp Is Nothing Then
            For Each oCell In rngTemp
                Set dCell = wsDestino.Cells(filaDestino + (oCell.Row - origen.Row), oCell.Column)
                CopiarValidacionBloque oCell, dCell, wsOrigen
            Next oCell
        End If
    End If

SafeExit:
    errNum = Err.Number
    On Error Resume Next
    Application.CutCopyMode = False
    If cambioEntorno Then
        Application.Calculation = oldCalc
        Application.EnableEvents = prevEvents
        Application.DisplayAlerts = prevAlerts
        Application.ScreenUpdating = prevScreen
    End If
    On Error GoTo 0
    If errNum <> 0 And mostrarErrores Then frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDO INSERTAR, REVISA EL FORMATO", True
End Sub
Private Sub CopiarValidacionBloque(ByVal oCell As Range, ByVal dCell As Range, ByVal ws As Worksheet)
    Dim f1 As String, f2 As String
    On Error Resume Next
    With oCell.Validation
        f1 = AjustarRefBloque(.Formula1, oCell, ws, .Type = xlValidateList)
        f2 = AjustarRefBloque(.Formula2, oCell, ws, False)
        dCell.Validation.Delete
        dCell.Validation.Add .Type, .AlertStyle, IIf(Left$(f1, 4) = "=DV_", xlBetween, .Operator), f1, f2
        dCell.Validation.IgnoreBlank = .IgnoreBlank
        dCell.Validation.InCellDropdown = .InCellDropdown
        dCell.Validation.ErrorTitle = .ErrorTitle
        dCell.Validation.ErrorMessage = .ErrorMessage
        dCell.Validation.InputTitle = .InputTitle
        dCell.Validation.InputMessage = .InputMessage
        dCell.Validation.ShowError = .ShowError
        dCell.Validation.ShowInput = .ShowInput
    End With
    On Error GoTo 0
End Sub
Private Function AjustarRefBloque(ByVal f As String, ByVal cel As Range, ByVal ws As Worksheet, ByVal esLista As Boolean) As String
    Dim ref As String, nLista As String, testRng As Range
    If Left$(f, 1) = "=" Then
        f = Application.ConvertFormula(f, xlA1, xlA1, xlAbsolute, cel)
        ref = Mid$(f, 2)
        On Error Resume Next
        Set testRng = ws.Range(ref)
        If Err.Number = 0 And esLista Then
            nLista = "DV_" & ws.Name & "_" & Replace(Replace(testRng.Address(False, False), "$", ""), ":", "_")
            ThisWorkbook.Names.Add Name:=nLista, RefersTo:="='" & ws.Name & "'!" & testRng.Address(True, True)
            f = "=" & nLista
        End If
        Err.Clear
        On Error GoTo 0
    End If
    AjustarRefBloque = f
End Function
Public Sub MostrarSelectorSecciones()
Attribute MostrarSelectorZonas.VB_ProcData.VB_Invoke_Func = "h\n14"
    frmSelectorSeccion.Show
End Sub
