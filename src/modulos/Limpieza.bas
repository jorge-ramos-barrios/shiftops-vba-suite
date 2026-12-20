Attribute VB_Name = "Limpieza"
Option Explicit

Private Const COL_BLOQUEO As String = "N"
Private Const MARCA_BLOQUEO As String = "LOCKED"
Private Const FILA_INICIO_REG As Long = 14
Private Const CANT_NORMAL As Long = 25
Private Const CANT_CON_BLOQUEO As Long = 5
Private Const FILAS_POR_FORMATO As Long = 8
Private Const ESPACIOS_ANTES_SECCION_B As Long = 2
Private Const TXT_SECCION_B As String = "2.- Sección B"
Private Const TXT_SECCION_A As String = "2.- Sección A"
Public Sub MostrarMenuLimpiar()
Attribute MostrarMenuLimpiar.VB_ProcData.VB_Invoke_Func = "f\n14"
    frmReinicioPlantilla.Show
End Sub
Public Sub RestaurarColumnaBloqueo()
    On Error Resume Next
    ThisWorkbook.Worksheets("Formato").Columns(COL_BLOQUEO).Hidden = False
    On Error GoTo 0
End Sub
Public Sub BloquearFilas()
Attribute BloquearFilas.VB_ProcData.VB_Invoke_Func = "X\n14"
    Dim ws As Worksheet
    Dim area As Range, cel As Range
    Dim rangoColN As Range, rangoYaBloq As Range, rangoSinBloq As Range
    Dim filaTope As Long, rIni As Long, rFin As Long
    Dim yaBloqueadas As Long, sinBloquear As Long
    Dim usarBloqueCompleto As Boolean
    Dim titulo As String, pregunta As String, msgExito As String, errDesc As String

    Set ws = ActiveSheet
    If ws.Name = "Plantilla" Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO PUEDES BLOQUEAR FILAS EN 'Plantilla'", True
        Exit Sub
    End If

    If Not TypeOf Selection Is Range Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "SELECCIONA LAS FILAS QUE DESEAS BLOQUEAR", True
        Exit Sub
    End If

    filaTope = ObtenerFilaLimiteRegistros(ws)
    If filaTope < FILA_INICIO_REG Then filaTope = ws.UsedRange.Row + ws.UsedRange.Rows.Count

    usarBloqueCompleto = (Selection.Areas.Count = 1 And Selection.Address = Selection.Cells(1, 1).MergeArea.Address)

    If usarBloqueCompleto Then
        If Not ObtenerRangoCuadro(ws, Selection.Row, filaTope, rIni, rFin) Then
            frmDialogoEstado.LanzarMensaje "¡AVISO!", "SELECCIONA UNA CELDA DENTRO DE UN BLOQUE DE REGISTRO", True
            Exit Sub
        End If
        Set rangoColN = ws.Range(ws.Cells(rIni, COL_BLOQUEO), ws.Cells(rFin, COL_BLOQUEO))
    Else
        For Each area In Selection.Areas
            rIni = IIf(area.Row < FILA_INICIO_REG, FILA_INICIO_REG, area.Row)
            rFin = area.Row + area.Rows.Count - 1
            If rFin > filaTope Then rFin = filaTope
            If rIni <= rFin Then
                AgregarARango rangoColN, ws.Range(ws.Cells(rIni, COL_BLOQUEO), ws.Cells(rFin, COL_BLOQUEO))
            End If
        Next area

        If rangoColN Is Nothing Then
            frmDialogoEstado.LanzarMensaje "¡AVISO!", "SELECCIONA FILAS DENTRO DEL ÁREA DE REGISTROS", True
            Exit Sub
        End If
        Set rangoColN = Intersect(rangoColN, ws.Columns(COL_BLOQUEO))
    End If

    For Each cel In rangoColN
        If EsFilaBloqueada(ws, cel.Row) Then
            yaBloqueadas = yaBloqueadas + 1
            AgregarARango rangoYaBloq, cel
        Else
            sinBloquear = sinBloquear + 1
            AgregarARango rangoSinBloq, cel
        End If
    Next cel

    If sinBloquear = 0 Then
        titulo = IIf(usarBloqueCompleto, "Cuadro bloqueado", "Filas bloqueadas")
        pregunta = IIf(usarBloqueCompleto, _
                       "Este cuadro ya está bloqueado. ¿Deseas desbloquearlo?", _
                       "Las filas seleccionadas ya están bloqueadas. ¿Deseas desbloquearlas?")

        If frmDialogoConfirmar.Preguntar(titulo, pregunta, "SÍ, DESBLOQUEAR") Then
            If Not AplicarFormatoBloqueoSeguro(rangoYaBloq, False, errDesc) Then
                frmDialogoEstado.LanzarMensaje "¡ERROR!", errDesc, True
                Exit Sub
            End If

            msgExito = IIf(usarBloqueCompleto, _
                           "SE DESBLOQUEÓ EL CUADRO COMPLETO (" & yaBloqueadas & " FILAS)", _
                           "SE DESBLOQUEARON " & yaBloqueadas & " FILA(S)")
            frmDialogoEstado.LanzarMensaje "DESBLOQUEADO", msgExito, False
        End If
    Else
        If Not AplicarFormatoBloqueoSeguro(rangoSinBloq, True, errDesc) Then
            frmDialogoEstado.LanzarMensaje "¡ERROR!", errDesc, True
            Exit Sub
        End If

        msgExito = IIf(usarBloqueCompleto, _
                       "SE BLOQUEÓ EL CUADRO COMPLETO (" & (yaBloqueadas + sinBloquear) & " FILAS)", _
                       "SE BLOQUEARON " & sinBloquear & " FILA(S)")
        frmDialogoEstado.LanzarMensaje "¡ÉXITO!", msgExito, False
    End If
End Sub
Public Sub DesbloquearTodasLasFilas()
Attribute DesbloquearTodasLasFilas.VB_ProcData.VB_Invoke_Func = "C\n14"
    Dim ws As Worksheet
    Dim ultimaFila As Long, r As Long, cont As Long
    Dim rangoBloq As Range
    Dim errDesc As String

    Set ws = ThisWorkbook.Worksheets("Formato")
    ultimaFila = ws.Cells(ws.Rows.Count, COL_BLOQUEO).End(xlUp).Row

    For r = FILA_INICIO_REG To ultimaFila
        If EsFilaBloqueada(ws, r) Then
            cont = cont + 1
            AgregarARango rangoBloq, ws.Cells(r, COL_BLOQUEO)
        End If
    Next r

    If cont = 0 Then
        frmDialogoEstado.LanzarMensaje "¡AVISO!", "NO HAY FILAS BLOQUEADAS", False
        Exit Sub
    End If

    If frmDialogoConfirmar.Preguntar("Desbloquear todo", "¿Deseas quitar el bloqueo de las " & cont & " fila(s) protegidas?", "SÍ, DESBLOQUEAR", "CANCELAR", True) Then
        If Not AplicarFormatoBloqueoSeguro(rangoBloq, False, errDesc) Then
            frmDialogoEstado.LanzarMensaje "¡ERROR!", errDesc, True
            Exit Sub
        End If
        frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "TODAS LAS FILAS FUERON DESBLOQUEADAS", False
    End If
End Sub
Public Sub Limpiar(Optional ByVal usarPlantillaAlterna As Boolean = False)
    Dim ws As Worksheet, esDia As Boolean, diaSemana As Integer
    Dim existeSeccionA As Boolean, insertarSecA As Boolean
    Dim filaInicioSecA As Long, filaFinSecA As Long
    Dim prevCalc As XlCalculation
    Dim errNum As Long, errDesc As String
    Dim msgSeguro As String
    If Mantenimiento.ObtenerExigirAutosaveLimpiarLibro() Then
        If Not Mantenimiento.HayGuardadoReciente(30, msgSeguro) Then
            frmDialogoEstado.LanzarMensaje "¡LIMPIEZA BLOQUEADA!", msgSeguro, True
            Exit Sub
        End If
    End If
    Set ws = ThisWorkbook.Worksheets("Formato")
    prevCalc = Application.Calculation
    On Error GoTo SalidaSegura
    ConfigurarEntorno False
    Application.Calculation = xlCalculationManual
    ws.Activate
    LimpiarFormas ws
    texto ws, existeSeccionA
    LimpiarDatosSeccionB ws
    ws.Activate
    esDia = (Hour(Now) >= 5 And Hour(Now) < 17)
    diaSemana = Weekday(Date, vbMonday)
    If usarPlantillaAlterna Then
        AplicarPerfilExtendido
        If existeSeccionA Then
            filaInicioSecA = BuscarFilaTexto(ws, TXT_SECCION_A)
            If filaInicioSecA > 2 Then
                filaFinSecA = ObtenerFilaFinBorde(ws, filaInicioSecA, "C")
                If filaFinSecA > filaInicioSecA Then
                    ws.Rows((filaInicioSecA - 2) & ":" & (filaFinSecA - 1)).Delete
                End If
            End If
        End If
    ElseIf esDia Then
        If diaSemana >= 6 Then AplicarPerfilC Else AplicarPerfilA
        If diaSemana < 7 Then
            If existeSeccionA Then
                filaInicioSecA = BuscarFilaTexto(ws, TXT_SECCION_A)
                If filaInicioSecA > 2 Then
                    filaFinSecA = ObtenerFilaFinBorde(ws, filaInicioSecA, "C")
                    If filaFinSecA > filaInicioSecA Then
                        ws.Rows((filaInicioSecA - 2) & ":" & (filaFinSecA - 1)).Delete
                    End If
                End If
            End If
        Else
            insertarSecA = Not existeSeccionA
        End If
    Else
        AplicarPerfilB
        insertarSecA = Not existeSeccionA
    End If
    If insertarSecA Then
        filaFinSecA = ObtenerFilaFinBorde(ws, 15, "C")
        If filaFinSecA > 0 Then
            ws.Activate
            ws.Range("A" & filaFinSecA).Select
            Application.Run "InsertarSeccionA"
            ConfigurarEntorno False
        End If
    End If
SalidaSegura:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    Application.Calculation = prevCalc
    ConfigurarEntorno True
    Application.GoTo ws.Range("E7"), False
    On Error GoTo 0
    If errNum <> 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "ERR " & errNum & ": " & errDesc, True
    Else
        frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "SE HA BORRADO CORRECTAMENTE", False
    End If
End Sub
Private Sub texto(ByVal ws As Worksheet, ByRef existeSeccionA As Boolean)
    Dim filaSecA As Long, filaSecB As Long, tieneSeccionB As Boolean
    Dim filaLimiteBorrar As Long, filaInicioBorrar As Long
    Dim filaTopePost As Long, ultimaBloq As Long, primeraBloq As Long
    Dim filaInsercion As Long, cantFormatos As Long, filaFinFormatos As Long
    Dim hayBloqueadas As Boolean

    filaSecA = BuscarFilaTexto(ws, TXT_SECCION_A)
    existeSeccionA = (filaSecA > 0)

    filaSecB = BuscarFilaTexto(ws, TXT_SECCION_B)
    tieneSeccionB = (filaSecB > 0)

    If tieneSeccionB Then
        filaLimiteBorrar = filaSecB - 2
    ElseIf existeSeccionA Then
        filaLimiteBorrar = filaSecA - 2
    Else
        filaLimiteBorrar = ObtenerFilaFinBorde(ws, 15, "C") - 1
    End If

    If filaLimiteBorrar >= FILA_INICIO_REG Then
        hayBloqueadas = (BuscarFilaBloqueada(ws, FILA_INICIO_REG, filaLimiteBorrar, True) > 0)
    End If

    filaInicioBorrar = 15
    If hayBloqueadas Then
        primeraBloq = BuscarFilaBloqueada(ws, FILA_INICIO_REG, filaLimiteBorrar, False)
        If primeraBloq > FILA_INICIO_REG Then
            If Not FilaTieneCuadro(ws, primeraBloq) Then filaInicioBorrar = FILA_INICIO_REG
        End If
    End If

    If filaLimiteBorrar >= filaInicioBorrar Then
        EliminarFilasNoBloqueadas ws, filaInicioBorrar, filaLimiteBorrar
    End If

    If hayBloqueadas Then
        filaTopePost = ObtenerFilaLimiteRegistros(ws)
        If filaTopePost < FILA_INICIO_REG Then filaTopePost = ws.Cells(ws.Rows.Count, COL_BLOQUEO).End(xlUp).Row
        ultimaBloq = BuscarFilaBloqueada(ws, FILA_INICIO_REG, filaTopePost, True)
    End If

    If ultimaBloq > 0 Then
        filaInsercion = ultimaBloq + 1
        cantFormatos = CANT_CON_BLOQUEO
    Else
        filaInsercion = FILA_INICIO_REG
        cantFormatos = CANT_NORMAL
    End If

    InsertarFormatos cantFormatos, filaInsercion, ws
    filaFinFormatos = filaInsercion + (cantFormatos * FILAS_POR_FORMATO) - 1

    If tieneSeccionB Then
        AsegurarEspaciosAntesDeSeccionB ws, filaFinFormatos, ESPACIOS_ANTES_SECCION_B
        filaSecB = BuscarFilaTexto(ws, TXT_SECCION_B)
        If filaSecB > 0 Then VerificarYReconstruirSeccionB ws, filaSecB
    Else
        InsertarYAjustarSeccionB ws, filaFinFormatos + 1
        AsegurarEspaciosAntesDeSeccionB ws, filaFinFormatos, ESPACIOS_ANTES_SECCION_B
    End If
End Sub
Private Sub InsertarYAjustarSeccionB(ByVal ws As Worksheet, ByVal filaInsSecB As Long)
    Dim filaSecA As Long, filaFin As Long

    ws.Activate
    ws.Rows(filaInsSecB).Select
    Application.Run "InsertarSeccionB"
    ConfigurarEntorno False

    filaSecA = BuscarFilaTexto(ws, TXT_SECCION_A)
    If filaSecA > 0 Then
        ws.Rows(filaSecA - 2).Delete
    Else
        filaFin = ObtenerFilaFinBorde(ws, filaInsSecB, "C")
        If filaFin > filaInsSecB Then ws.Rows(filaFin - 1).Delete
    End If
End Sub
Private Sub AsegurarEspaciosAntesDeSeccionB(ByVal ws As Worksheet, ByVal filaFinFormatos As Long, Optional ByVal espaciosDeseados As Long = 2)
    Dim filaSecB As Long, espaciosActuales As Long
    Dim faltan As Long, filaRef As Long, filaFinBloque As Long

    filaSecB = BuscarFilaTexto(ws, TXT_SECCION_B)
    If filaSecB = 0 Or filaSecB <= filaFinFormatos Then Exit Sub

    espaciosActuales = filaSecB - filaFinFormatos - 1
    If espaciosActuales >= espaciosDeseados Then Exit Sub

    faltan = espaciosDeseados - espaciosActuales

    If espaciosActuales >= 1 Then
        ws.Rows(filaSecB - 1).Copy
        ws.Rows(filaSecB).Resize(faltan).Insert Shift:=xlDown
        Application.CutCopyMode = False
    Else
        ws.Rows(filaSecB).Resize(faltan).Insert Shift:=xlDown
        filaRef = filaSecB + faltan
        filaFinBloque = filaSecB + faltan - 1

        With ws.Range("A" & filaSecB & ":Z" & filaFinBloque)
            .UnMerge
            .Clear
            .Interior.Color = RGB(255, 255, 255)
            .RowHeight = 15
        End With
        CopiarBordeExterior ws.Cells(filaRef, "B").Borders(xlEdgeLeft), ws.Range("B" & filaSecB & ":B" & filaFinBloque).Borders(xlEdgeLeft)
        CopiarBordeExterior ws.Cells(filaRef, "M").Borders(xlEdgeRight), ws.Range("M" & filaSecB & ":M" & filaFinBloque).Borders(xlEdgeRight)
    End If

    With ws.Range("A" & (filaFinFormatos + 1) & ":Z" & (filaFinFormatos + espaciosDeseados))
        .ClearContents
        .Interior.Color = RGB(255, 255, 255)
    End With
End Sub
Private Sub CopiarBordeExterior(ByVal bordeOrigen As Border, ByVal bordeDestino As Border)
    With bordeDestino
        If bordeOrigen.LineStyle <> xlNone Then
            .LineStyle = bordeOrigen.LineStyle
            .Weight = bordeOrigen.Weight
            .Color = bordeOrigen.Color
        Else
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .Color = RGB(0, 0, 0)
        End If
    End With
End Sub
Private Sub LimpiarDatosSeccionB(ByVal ws As Worksheet)
    Dim filaP As Long
    filaP = BuscarFilaTexto(ws, TXT_SECCION_B)
    If filaP = 0 Then Exit Sub

    ws.Range( _
        "F" & (filaP + 2) & ",J" & (filaP + 2) & "," & _
        "F" & (filaP + 14) & ",J" & (filaP + 14) & "," & _
        "F" & (filaP + 24) & ",J" & (filaP + 24) & "," & _
        "F" & (filaP + 36) & ",J" & (filaP + 36) & "," & _
        "G" & (filaP + 3) & ":J" & (filaP + 3) & "," & _
        "G" & (filaP + 15) & ":J" & (filaP + 15) & "," & _
        "G" & (filaP + 25) & ":J" & (filaP + 25) & "," & _
        "G" & (filaP + 37) & ":J" & (filaP + 37)).ClearContents
End Sub
Private Sub VerificarYReconstruirSeccionB(ByVal ws As Worksheet, ByVal filaSecBimetro As Long)
    Dim filaSecA As Long, filaFin As Long, filaInsSecB As Long
    Dim requiereReconstruir As Boolean

    filaSecA = BuscarFilaTexto(ws, TXT_SECCION_A)

    If filaSecA > 0 Then
        If filaSecA <> (filaSecBimetro + 47) Then
            ws.Rows((filaSecBimetro - 1) & ":" & (filaSecA - 2)).Delete
            requiereReconstruir = True
        End If
    Else
        filaFin = ObtenerFilaFinBorde(ws, filaSecBimetro, "C")
        If filaFin > 0 And filaFin <> (filaSecBimetro + 45) Then
            ws.Rows((filaSecBimetro - 1) & ":" & (filaFin - 1)).Delete
            requiereReconstruir = True
        End If
    End If

    If requiereReconstruir Then
        filaInsSecB = IIf(filaSecBimetro - 2 < 15, 15, filaSecBimetro - 2)
        InsertarYAjustarSeccionB ws, filaInsSecB
    End If
End Sub
Private Sub LimpiarFormas(ByVal ws As Worksheet)
    Dim i As Long, shp As Shape
    Dim filaSup As Long, filaInf As Long, filaCentro As Long

    On Error Resume Next
    For i = ws.Shapes.Count To 1 Step -1
        Set shp = ws.Shapes(i)
        filaSup = 0
        filaSup = shp.TopLeftCell.Row
        filaInf = filaSup
        filaInf = shp.BottomRightCell.Row
        filaCentro = (filaSup + filaInf) \ 2

        If filaSup >= 15 Then
            If Not EsFilaBloqueada(ws, filaCentro) And Not EsFilaBloqueada(ws, filaSup) Then
                Select Case shp.Type
                    Case msoPicture, msoLinkedPicture
                        shp.Delete
                    Case msoAutoShape
                        Select Case shp.AutoShapeType
                            Case msoShapeRectangle, msoShapeOval, msoShapeRightArrow, msoShapeLeftArrow, _
                                 msoShapeUpArrow, msoShapeDownArrow, msoShapeLeftRightArrow, msoShapeUpDownArrow
                                shp.Delete
                        End Select
                    Case msoLine
                        If shp.Line.BeginArrowheadStyle <> msoArrowheadNone Or _
                           shp.Line.EndArrowheadStyle <> msoArrowheadNone Then shp.Delete
                End Select
            End If
        End If
    Next i
    On Error GoTo 0
End Sub
Private Sub EliminarFilasNoBloqueadas(ByVal ws As Worksheet, ByVal filaInicio As Long, ByVal filaFin As Long)
    Dim r As Long, finRango As Long
    If filaFin < filaInicio Then Exit Sub

    r = filaFin
    Do While r >= filaInicio
        If Not EsFilaBloqueada(ws, r) Then
            finRango = r
            Do While r > filaInicio
                If EsFilaBloqueada(ws, r - 1) Then Exit Do
                r = r - 1
            Loop
            ws.Rows(r & ":" & finRango).Delete
        End If
        r = r - 1
    Loop
End Sub
Private Function ObtenerRangoCuadro(ByVal ws As Worksheet, ByVal filaRef As Long, ByVal filaTope As Long, ByRef rIni As Long, ByRef rFin As Long) As Boolean
    Dim f As Long
    If filaRef < FILA_INICIO_REG Or filaRef > filaTope Then Exit Function

    f = filaRef
    If Not FilaTieneCuadro(ws, f) Then
        If f + 1 <= filaTope Then
            If FilaTieneCuadro(ws, f + 1) Then
                f = f + 1
            Else
                Exit Function
            End If
        Else
            Exit Function
        End If
    End If

    rIni = f
    Do While rIni > FILA_INICIO_REG
        If Not FilaTieneCuadro(ws, rIni - 1) Then Exit Do
        rIni = rIni - 1
    Loop

    rFin = f
    Do While rFin < filaTope
        If Not FilaTieneCuadro(ws, rFin + 1) Then Exit Do
        rFin = rFin + 1
    Loop

    If rIni > FILA_INICIO_REG Then
        If Not FilaTieneCuadro(ws, rIni - 1) Then rIni = rIni - 1
    End If

    ObtenerRangoCuadro = True
End Function
Private Function FilaTieneCuadro(ByVal ws As Worksheet, ByVal fila As Long) As Boolean
    Dim c As Long
    If fila < 1 Then Exit Function
    If Application.WorksheetFunction.CountA(ws.Range("C" & fila & ":L" & fila)) > 0 Then
        FilaTieneCuadro = True
        Exit Function
    End If
    For c = 3 To 12
        With ws.Cells(fila, c)
            If .Borders(xlEdgeLeft).LineStyle <> xlNone Or .Borders(xlEdgeRight).LineStyle <> xlNone Then
                FilaTieneCuadro = True
                Exit Function
            End If
        End With
    Next c
End Function
Private Function EsFilaBloqueada(ByVal ws As Worksheet, ByVal fila As Long) As Boolean
    Dim valCelda As Variant
    If fila < 1 Then Exit Function
    valCelda = ws.Cells(fila, COL_BLOQUEO).Value2
    If IsError(valCelda) Then Exit Function
    EsFilaBloqueada = (StrComp(Trim$(CStr(valCelda)), MARCA_BLOQUEO, vbTextCompare) = 0)
End Function
Private Function BuscarFilaBloqueada(ByVal ws As Worksheet, ByVal filaInicio As Long, ByVal filaFin As Long, Optional ByVal desdeAbajo As Boolean = False) As Long
    Dim r As Long, ini As Long, fin As Long, paso As Long
    If filaFin < filaInicio Then Exit Function

    If desdeAbajo Then
        ini = filaFin: fin = filaInicio: paso = -1
    Else
        ini = filaInicio: fin = filaFin: paso = 1
    End If

    For r = ini To fin Step paso
        If EsFilaBloqueada(ws, r) Then
            BuscarFilaBloqueada = r
            Exit Function
        End If
    Next r
End Function
Private Function AplicarFormatoBloqueoSeguro(ByVal rng As Range, ByVal bloquear As Boolean, Optional ByRef errDesc As String = "") As Boolean
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean

    If rng Is Nothing Then Exit Function

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts

    On Error GoTo Restaurar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    AplicarFormatoBloqueo rng, bloquear
    AplicarFormatoBloqueoSeguro = True

Restaurar:
    If Err.Number <> 0 Then
        errDesc = "ERR " & Err.Number & ": " & Err.Description
    End If
    Application.ScreenUpdating = prevScreen
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
End Function
Private Sub AplicarFormatoBloqueo(ByVal rng As Range, ByVal bloquear As Boolean)
    Dim area As Range
    If rng Is Nothing Then Exit Sub

    If bloquear Then
        With rng
            .Value = MARCA_BLOQUEO
            .Font.Name = "Segoe UI"
            .Font.Size = 8
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(255, 91, 0)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
    Else
        For Each area In rng.Areas
            With area
                .ClearContents
                .Interior.Color = RGB(255, 255, 255)
                .Borders(xlEdgeTop).LineStyle = xlNone
                .Borders(xlEdgeBottom).LineStyle = xlNone
                .Borders(xlEdgeRight).LineStyle = xlNone
                If .Rows.Count > 1 Then .Borders(xlInsideHorizontal).LineStyle = xlNone
                .Font.Bold = False
                .Font.ColorIndex = xlAutomatic
            End With
        Next area
    End If
End Sub
Private Sub AgregarARango(ByRef acumulado As Range, ByVal nuevo As Range)
    If acumulado Is Nothing Then
        Set acumulado = nuevo
    Else
        Set acumulado = Union(acumulado, nuevo)
    End If
End Sub
Private Function ObtenerFilaLimiteRegistros(ByVal ws As Worksheet) As Long
    Dim fila As Long
    fila = BuscarFilaTexto(ws, TXT_SECCION_B)
    If fila = 0 Then fila = BuscarFilaTexto(ws, TXT_SECCION_A)
    If fila > 2 Then
        ObtenerFilaLimiteRegistros = fila - 2
    Else
        fila = ObtenerFilaFinBorde(ws, 15, "C")
        If fila > 15 Then ObtenerFilaLimiteRegistros = fila - 1
    End If
End Function
Private Function BuscarFilaTexto(ByVal ws As Worksheet, ByVal textoBuscado As String) As Long
    Dim celda As Range
    Set celda = ws.Cells.Find(What:=textoBuscado, LookAt:=xlPart, LookIn:=xlValues, MatchCase:=False)
    If Not celda Is Nothing Then BuscarFilaTexto = celda.Row
End Function
Private Function ObtenerFilaFinBorde(ByVal ws As Worksheet, ByVal filaInicio As Long, ByVal columnaRef As String) As Long
    Dim r As Long, ultimaFila As Long
    ultimaFila = ws.UsedRange.Rows.Count + ws.UsedRange.Row
    For r = ultimaFila To filaInicio Step -1
        If ws.Cells(r, columnaRef).Borders(xlEdgeBottom).LineStyle <> xlNone Then
            ObtenerFilaFinBorde = r
            Exit Function
        End If
    Next r
End Function
Private Sub ConfigurarEntorno(ByVal Estado As Boolean)
    Application.ScreenUpdating = Estado
    Application.EnableEvents = Estado
    Application.DisplayAlerts = Estado
End Sub

