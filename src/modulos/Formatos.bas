Attribute VB_Name = "Formatos"
Option Explicit
Public Sub Formato()
Attribute Formato.VB_ProcData.VB_Invoke_Func = "Q\n14"
    InsertarFormatos 1
End Sub
Public Sub InsertarFormatos(ByVal veces As Long, Optional ByVal filaDestino As Long = 0, Optional ByVal wsDestino As Worksheet = Nothing)
    Const FILAS_BLOQUE As Long = 8
    Dim wsOrigen As Worksheet
    Dim rngOrigen As Range
    Dim totalFilas As Long
    Dim alturas(1 To FILAS_BLOQUE) As Double
    Dim i As Long, k As Long
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    Dim prevCalc As XlCalculation
    Dim cambioEntorno As Boolean
    Dim errNum As Long

    If veces <= 0 Or veces > 1000 Then Exit Sub

    On Error GoTo ManejoError

    Set wsOrigen = ThisWorkbook.Worksheets("Plantilla")
    If wsDestino Is Nothing Then Set wsDestino = ActiveSheet

    If wsDestino.Name = wsOrigen.Name Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO PUEDES INSERTAR EN LA HOJA 'Plantilla'. SELECCIONA UNA HOJA DISTINTA", True
        Exit Sub
    End If

    If filaDestino <= 0 Then
        If Not TypeOf Selection Is Range Then
            frmDialogoEstado.LanzarMensaje "¡ERROR!", "SELECCIONA UNA FILA VÁLIDA", True
            Exit Sub
        End If
        filaDestino = Selection.Row
    End If

    If filaDestino < 1 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "SELECCIONA UNA FILA VÁLIDA", True
        Exit Sub
    End If

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevCalc = Application.Calculation

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    If veces > 1 Then Application.Calculation = xlCalculationManual
    cambioEntorno = True

    Set rngOrigen = wsOrigen.Rows("3:10")

    If veces = 1 Then
        rngOrigen.Copy
        wsDestino.Rows(filaDestino).Insert Shift:=xlDown
    Else
        totalFilas = veces * FILAS_BLOQUE
        For i = 1 To FILAS_BLOQUE
            alturas(i) = rngOrigen.Rows(i).RowHeight
        Next i

        wsDestino.Rows(filaDestino).Resize(totalFilas).Insert Shift:=xlDown
        wsDestino.Rows(filaDestino).Resize(totalFilas).UnMerge
        rngOrigen.Copy Destination:=wsDestino.Rows(filaDestino).Resize(totalFilas)

        For k = 0 To veces - 1
            For i = 1 To FILAS_BLOQUE
                wsDestino.Rows(filaDestino + (k * FILAS_BLOQUE) + i - 1).RowHeight = alturas(i)
            Next i
        Next k
    End If

SalidaSegura:
    On Error Resume Next
    Application.CutCopyMode = False
    If cambioEntorno Then
        Application.Calculation = prevCalc
        Application.DisplayAlerts = prevAlerts
        Application.EnableEvents = prevEvents
        Application.ScreenUpdating = prevScreen
    End If
    On Error GoTo 0

    If errNum <> 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDO INSERTAR, REVISA EL FORMATO", True
    End If
    Exit Sub

ManejoError:
    errNum = Err.Number
    Resume SalidaSegura
End Sub
Public Sub MostrarSelectorFormatos()
Attribute MostrarSelectorFormatos.VB_ProcData.VB_Invoke_Func = "H\n14"
    frmLoteBloques.Show
End Sub
Public Sub MostrarSelectorAtajos()
Attribute MostrarSelectorAtajos.VB_ProcData.VB_Invoke_Func = "K\n14"
    frmPaletaComandos.Show
End Sub

