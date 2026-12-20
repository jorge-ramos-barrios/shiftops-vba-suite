Attribute VB_Name = "Extra"
Option Explicit
Private Const NS_DICCIONARIO As String = "urn:shiftops:diccionario"
Private mWdApp As Object
Private mWdDoc As Object
Private mWordFallo As Boolean
Private mCacheValidas As Object
Private mCacheErrores As Object
Private mCacheSugerencias As Object
Private mDiccionarioUsuario As Object
Public Sub Imagenes12()
Attribute Imagenes12.VB_ProcData.VB_Invoke_Func = "W\n14"
    Dim altoCm As Double
    Dim anchoCm As Double
    Dim altoObjetivo As Single
    Dim anchoObjetivo As Single
    Dim filaCorte As Long
    Dim modoPlacement As Long
    Dim img As Shape
    altoCm = Mantenimiento.ObtenerAltoImg12Cm()
    anchoCm = Mantenimiento.ObtenerAnchoImg12Cm()
    If altoCm <= 0# Then altoCm = Mantenimiento.DEF_ALTO_IMG_12_CM
    If anchoCm <= 0# Then anchoCm = Mantenimiento.DEF_ANCHO_IMG_12_CM
    altoObjetivo = CSng(altoCm * 28.35)
    anchoObjetivo = CSng(anchoCm * 28.35)
    filaCorte = Mantenimiento.ObtenerFilaCorteLimpiezaLibro()
    modoPlacement = Mantenimiento.ObtenerPlacementImagenes()
    For Each img In ActiveSheet.Shapes
        If img.Type = msoPicture Or img.Type = msoLinkedPicture Then
            If img.TopLeftCell.Row >= filaCorte Then
                img.Placement = modoPlacement
                If InStr(1, img.AlternativeText & " " & img.Title, "Restringid", vbTextCompare) = 0 Then
                    img.LockAspectRatio = msoFalse
                    img.Height = altoObjetivo
                    img.Width = anchoObjetivo
                End If
            End If
        End If
    Next img
End Sub
Public Sub Imagenes4()
Attribute Imagenes4.VB_ProcData.VB_Invoke_Func = "Z\n14"
    Dim altoCm As Double
    Dim anchoCm As Double
    Dim altoPeq As Single
    Dim anchoPeq As Single
    Dim modoPlacement As Long
    Dim sr As ShapeRange
    Dim img As Shape
    Dim procesadas As Long
    altoCm = Mantenimiento.ObtenerAltoImg4Cm()
    anchoCm = Mantenimiento.ObtenerAnchoImg4Cm()
    If altoCm <= 0# Then altoCm = Mantenimiento.DEF_ALTO_IMG_4_CM
    If anchoCm <= 0# Then anchoCm = Mantenimiento.DEF_ANCHO_IMG_4_CM
    altoPeq = CSng(altoCm * 28.35)
    anchoPeq = CSng(anchoCm * 28.35)
    modoPlacement = Mantenimiento.ObtenerPlacementImagenes()
    On Error GoTo SinImagen
    Set sr = Selection.ShapeRange
    On Error GoTo 0
    For Each img In sr
        If img.Type = msoPicture Or img.Type = msoLinkedPicture Then
            img.LockAspectRatio = msoFalse
            img.Height = altoPeq
            img.Width = anchoPeq
            img.Placement = modoPlacement
            img.AlternativeText = "Restringid"
            img.Title = "Restringid"
            procesadas = procesadas + 1
        End If
    Next img
    If procesadas = 0 Then GoTo SinImagen
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "SE AJUSTARON Y ETIQUETARON " & procesadas & " IMAGEN(ES)", False
    Exit Sub
SinImagen:
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "DEBES SELECCIONAR UNA IMAGEN", True
End Sub
Public Sub RevisarOrtografia()
Attribute RevisarOrtografia.VB_ProcData.VB_Invoke_Func = "B\n14"
    Dim ws As Worksheet
    Dim baseRng As Range
    Dim rangoObjetivo As Range
    Dim celda As Range
    Dim celdaPrincipal As Range
    Dim vistas As Object
    Dim celdas As Collection
    Dim valCelda As Variant
    Dim revisarHojaCompleta As Boolean
    If ActiveSheet Is Nothing Or Not TypeOf Selection Is Range Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "SELECCIONA UNA CELDA O RANGO VÁLIDO", True
        Exit Sub
    End If
    Set ws = ActiveSheet
    revisarHojaCompleta = (Selection.Cells.CountLarge = 1)
    If revisarHojaCompleta Then
        Set baseRng = ws.UsedRange
    ElseIf Selection.Areas.Count = 1 And Selection.Address = Selection.Cells(1, 1).MergeArea.Address Then
        Set rangoObjetivo = Selection.Cells(1, 1)
    Else
        Set baseRng = Intersect(Selection, ws.UsedRange)
    End If
    If rangoObjetivo Is Nothing And Not baseRng Is Nothing Then
        If baseRng.Cells.CountLarge = 1 Then
            Set rangoObjetivo = baseRng
        Else
            On Error Resume Next
            Set rangoObjetivo = baseRng.SpecialCells(xlCellTypeConstants, xlTextValues)
            On Error GoTo 0
        End If
    End If
    If rangoObjetivo Is Nothing Then
        frmDialogoEstado.LanzarMensaje "¡AVISO!", "NO SE ENCONTRARON TEXTOS PARA REVISAR", False
        Exit Sub
    End If
    CargarDiccionarioUsuario
    Set vistas = CreateObject("Scripting.Dictionary")
    Set celdas = New Collection
    For Each celda In rangoObjetivo.Cells
        If celda.MergeCells Then
            Set celdaPrincipal = celda.MergeArea.Cells(1, 1)
        Else
            Set celdaPrincipal = celda
        End If
        If Not vistas.Exists(celdaPrincipal.Address) Then
            vistas.Add celdaPrincipal.Address, True
            If Not (revisarHojaCompleta And ws.Name = "Formato" And celdaPrincipal.Column = 14) Then
                If Not celdaPrincipal.HasFormula Then
                    valCelda = celdaPrincipal.Value2
                    If VarType(valCelda) = vbString Then
                        If Len(Trim$(CStr(valCelda))) > 0 Then
                            celdas.Add celdaPrincipal
                        End If
                    End If
                End If
            End If
        End If
    Next celda
    If celdas.Count = 0 Then
        frmDialogoEstado.LanzarMensaje "¡AVISO!", "NO SE ENCONTRARON TEXTOS PARA REVISAR", False
        Exit Sub
    End If
    frmRevisionTexto.IniciarRevision celdas
End Sub
Public Sub PrevalidarPalabrasEnLote(ByVal palabrasUnicas As Variant)
    Dim i As Long
    Dim p As String
    Dim pendientes As Collection
    Dim arrPendientes() As String
    Dim errRange As Object
    Dim pErr As String
    CargarDiccionarioUsuario
    If mCacheValidas Is Nothing Then
        Set mCacheValidas = CreateObject("Scripting.Dictionary")
        mCacheValidas.CompareMode = vbTextCompare
    End If
    If mCacheErrores Is Nothing Then
        Set mCacheErrores = CreateObject("Scripting.Dictionary")
        mCacheErrores.CompareMode = vbTextCompare
    End If
    If Not IsArray(palabrasUnicas) Then Exit Sub
    Set pendientes = New Collection
    On Error Resume Next
    For i = LBound(palabrasUnicas) To UBound(palabrasUnicas)
        p = CStr(palabrasUnicas(i))
        If Len(p) > 0 Then
            If Not mDiccionarioUsuario.Exists(p) And Not mCacheValidas.Exists(p) And Not mCacheErrores.Exists(p) Then
                pendientes.Add p
            End If
        End If
    Next i
    On Error GoTo 0
    If pendientes.Count = 0 Then Exit Sub
    ReDim arrPendientes(0 To pendientes.Count - 1)
    For i = 1 To pendientes.Count
        arrPendientes(i - 1) = pendientes(i)
    Next i
    If AsegurarMotorWord() Then
        On Error GoTo FallbackExcel
        mWdDoc.Content.Text = Join(arrPendientes, vbCr)
        For i = 0 To UBound(arrPendientes)
            mCacheValidas(arrPendientes(i)) = True
        Next i
        For Each errRange In mWdDoc.SpellingErrors
            pErr = Trim$(Replace(errRange.Text, vbCr, ""))
            If Len(pErr) > 0 Then
                If mCacheValidas.Exists(pErr) Then mCacheValidas.Remove pErr
                mCacheErrores(pErr) = True
            End If
        Next errRange
        mWdDoc.Content.Text = ""
        Exit Sub
    End If
FallbackExcel:
    On Error Resume Next
    For i = 0 To UBound(arrPendientes)
        p = arrPendientes(i)
        If Application.CheckSpelling(Word:=p, IgnoreUppercase:=True) Then
            mCacheValidas(p) = True
        Else
            mCacheErrores(p) = True
        End If
    Next i
    On Error GoTo 0
End Sub
Public Function EsPalabraValida(ByVal palabra As String) As Boolean
    CargarDiccionarioUsuario
    If mDiccionarioUsuario.Exists(palabra) Then
        EsPalabraValida = True
        Exit Function
    End If
    If Not mCacheValidas Is Nothing Then
        If mCacheValidas.Exists(palabra) Then
            EsPalabraValida = True
            Exit Function
        End If
    End If
    If Not mCacheErrores Is Nothing Then
        If mCacheErrores.Exists(palabra) Then
            EsPalabraValida = False
            Exit Function
        End If
    End If
    On Error GoTo AsumirValida
    If Application.CheckSpelling(Word:=palabra, IgnoreUppercase:=True) Then
        If mCacheValidas Is Nothing Then
            Set mCacheValidas = CreateObject("Scripting.Dictionary")
            mCacheValidas.CompareMode = vbTextCompare
        End If
        mCacheValidas(palabra) = True
        EsPalabraValida = True
    Else
        EsPalabraValida = False
    End If
    Exit Function
AsumirValida:
    EsPalabraValida = True
End Function
Public Function ObtenerSugerenciasWord(ByVal palabra As String) As Variant
    Dim sugs As Object
    Dim s As Object
    Dim lista(0 To 7) As String
    Dim resultado() As String
    Dim n As Long
    Dim i As Long
    If mCacheSugerencias Is Nothing Then
        Set mCacheSugerencias = CreateObject("Scripting.Dictionary")
        mCacheSugerencias.CompareMode = vbTextCompare
    End If
    If mCacheSugerencias.Exists(palabra) Then
        ObtenerSugerenciasWord = mCacheSugerencias(palabra)
        Exit Function
    End If
    If Not AsegurarMotorWord() Then
        ObtenerSugerenciasWord = Array()
        Exit Function
    End If
    On Error Resume Next
    Set sugs = mWdApp.GetSpellingSuggestions(Word:=palabra)
    If Not sugs Is Nothing Then
        For Each s In sugs
            lista(n) = CStr(s.Name)
            n = n + 1
            If n >= 8 Then Exit For
        Next s
    End If
    On Error GoTo 0
    If n > 0 Then
        ReDim resultado(0 To n - 1)
        For i = 0 To n - 1
            resultado(i) = lista(i)
        Next i
        mCacheSugerencias.Add palabra, resultado
        ObtenerSugerenciasWord = resultado
    Else
        mCacheSugerencias.Add palabra, Array()
        ObtenerSugerenciasWord = Array()
    End If
End Function
Public Sub CargarDiccionarioUsuario()
    Dim partes As CustomXMLParts
    Dim nodo As CustomXMLNode
    Dim palabras As Variant
    Dim i As Long
    Dim p As String
    If Not mDiccionarioUsuario Is Nothing Then Exit Sub
    Set mDiccionarioUsuario = CreateObject("Scripting.Dictionary")
    mDiccionarioUsuario.CompareMode = vbTextCompare
    On Error Resume Next
    Set partes = ThisWorkbook.CustomXMLParts.SelectByNamespace(NS_DICCIONARIO)
    If Not partes Is Nothing Then
        If partes.Count > 0 Then
            Set nodo = partes(1).DocumentElement
            If Not nodo Is Nothing Then
                palabras = Split(nodo.Text, "|")
                For i = LBound(palabras) To UBound(palabras)
                    p = Trim$(CStr(palabras(i)))
                    If Len(p) > 0 Then
                        If Not mDiccionarioUsuario.Exists(p) Then mDiccionarioUsuario.Add p, True
                    End If
                Next i
            End If
        End If
    End If
    On Error GoTo 0
End Sub
Public Sub GuardarPalabraEnDiccionario(ByVal palabra As String)
    Dim p As String
    p = Trim$(palabra)
    If Len(p) = 0 Then Exit Sub
    CargarDiccionarioUsuario
    If Not mCacheErrores Is Nothing Then
        If mCacheErrores.Exists(p) Then mCacheErrores.Remove p
    End If
    If mDiccionarioUsuario.Exists(p) Then Exit Sub
    mDiccionarioUsuario.Add p, True
    PersistirDiccionarioXml
End Sub
Public Sub ExportarDiccionarioUTF8()
    Dim rutaArchivo As Variant
    Dim rutaFinal As String
    Dim contenido As String
    Dim stm As Object
    Dim claves As Variant
    Dim detalleErr As String
    CargarDiccionarioUsuario
    If mDiccionarioUsuario.Count = 0 Then
        frmDialogoEstado.LanzarMensaje "¡AVISO!", "EL DICCIONARIO NO TIENE PALABRAS GUARDADAS", False
        Exit Sub
    End If
    rutaArchivo = Application.GetSaveAsFilename( _
        InitialFileName:="Diccionario_ShiftOps.txt", _
        FileFilter:="Archivos de texto (*.txt), *.txt", _
        Title:="Exportar diccionario (UTF-8)")
    If VarType(rutaArchivo) = vbBoolean Then Exit Sub
    rutaFinal = Trim$(CStr(rutaArchivo))
    If Len(rutaFinal) = 0 Then Exit Sub
    If LCase$(Right$(rutaFinal, 4)) <> ".txt" Then rutaFinal = rutaFinal & ".txt"
    claves = mDiccionarioUsuario.Keys
    contenido = Join(claves, vbCrLf)
    On Error GoTo ErrorExportar
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText contenido, 0
    stm.SaveToFile rutaFinal, 2
    stm.Close
    Set stm = Nothing
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "DICCIONARIO EXPORTADO (" & mDiccionarioUsuario.Count & " PALABRAS)", False
    Exit Sub
ErrorExportar:
    detalleErr = Err.Description
    On Error Resume Next
    If Not stm Is Nothing Then
        If stm.State <> 0 Then stm.Close
        Set stm = Nothing
    End If
    On Error GoTo 0
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDO EXPORTAR EL DICCIONARIO: " & detalleErr, True
End Sub
Public Sub ImportarDiccionarioUTF8()
    Dim rutaArchivo As Variant
    Dim rutaFinal As String
    Dim stm As Object
    Dim textoCompleto As String
    Dim lineas As Variant
    Dim i As Long
    Dim p As String
    Dim agregadas As Long
    Dim duplicadas As Long
    Dim detalleErr As String
    Dim resumen As String
    rutaArchivo = Application.GetOpenFilename( _
        FileFilter:="Archivos de texto (*.txt), *.txt", _
        Title:="Importar diccionario (UTF-8)")
    If VarType(rutaArchivo) = vbBoolean Then Exit Sub
    rutaFinal = Trim$(CStr(rutaArchivo))
    If Len(rutaFinal) = 0 Then Exit Sub
    On Error GoTo ErrorImportar
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile rutaFinal
    textoCompleto = stm.ReadText(-1)
    stm.Close
    Set stm = Nothing
    If Left$(textoCompleto, 1) = ChrW(&HFEFF) Then textoCompleto = Mid$(textoCompleto, 2)
    CargarDiccionarioUsuario
    textoCompleto = Replace(textoCompleto, vbCrLf, vbLf)
    textoCompleto = Replace(textoCompleto, vbCr, vbLf)
    lineas = Split(textoCompleto, vbLf)
    For i = LBound(lineas) To UBound(lineas)
        p = Replace(CStr(lineas(i)), vbTab, " ")
        p = Replace(p, "|", "")
        p = Trim$(p)
        If Len(p) > 0 Then
            If Not mCacheErrores Is Nothing Then
                If mCacheErrores.Exists(p) Then mCacheErrores.Remove p
            End If
            If Not mDiccionarioUsuario.Exists(p) Then
                mDiccionarioUsuario.Add p, True
                agregadas = agregadas + 1
            Else
                duplicadas = duplicadas + 1
            End If
        End If
    Next i
    If agregadas > 0 Then PersistirDiccionarioXml
    resumen = "Nuevas agregadas: " & agregadas & vbLf & _
              "Omitidas por repetidas: " & duplicadas & vbLf & _
              "Total en diccionario: " & mDiccionarioUsuario.Count
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", resumen, False
    Exit Sub
ErrorImportar:
    detalleErr = Err.Description
    On Error Resume Next
    If Not stm Is Nothing Then
        If stm.State <> 0 Then stm.Close
        Set stm = Nothing
    End If
    On Error GoTo 0
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDO IMPORTAR EL DICCIONARIO: " & detalleErr, True
End Sub
Public Sub LiberarMotorOrtografia()
    On Error Resume Next
    If Not mWdDoc Is Nothing Then
        mWdDoc.Close SaveChanges:=False
        Set mWdDoc = Nothing
    End If
    If Not mWdApp Is Nothing Then
        mWdApp.Quit SaveChanges:=False
        Set mWdApp = Nothing
    End If
    Set mCacheValidas = Nothing
    Set mCacheErrores = Nothing
    Set mCacheSugerencias = Nothing
    Set mDiccionarioUsuario = Nothing
    mWordFallo = False
    On Error GoTo 0
End Sub
Private Sub PersistirDiccionarioXml()
    Dim partes As CustomXMLParts
    Dim i As Long
    Dim claves As Variant
    Dim xmlTexto As String
    On Error Resume Next
    Set partes = ThisWorkbook.CustomXMLParts.SelectByNamespace(NS_DICCIONARIO)
    If Not partes Is Nothing Then
        For i = partes.Count To 1 Step -1
            partes(i).Delete
        Next i
    End If
    If Not mDiccionarioUsuario Is Nothing And mDiccionarioUsuario.Count > 0 Then
        claves = mDiccionarioUsuario.Keys
        xmlTexto = "<diccionario xmlns=""" & NS_DICCIONARIO & """>" & _
                   EscaparXML(Join(claves, "|")) & "</diccionario>"
        ThisWorkbook.CustomXMLParts.Add xmlTexto
    End If
    On Error GoTo 0
End Sub
Private Function AsegurarMotorWord() As Boolean
    Dim chk As String
    If Not mWdApp Is Nothing And Not mWdDoc Is Nothing Then
        On Error Resume Next
        chk = mWdApp.Version & "|" & mWdDoc.Name
        If Err.Number = 0 Then
            AsegurarMotorWord = True
            Exit Function
        End If
        On Error GoTo 0
        LiberarMotorOrtografia
    End If
    If mWordFallo Then Exit Function
    On Error GoTo SinWord
    Set mWdApp = CreateObject("Word.Application")
    mWdApp.visible = False
    mWdApp.DisplayAlerts = 0
    Set mWdDoc = mWdApp.Documents.Add
    AsegurarMotorWord = True
    Exit Function
SinWord:
    mWordFallo = True
    LiberarMotorOrtografia
End Function
Private Function EscaparXML(ByVal texto As String) As String
    texto = Replace(texto, "&", "&amp;")
    texto = Replace(texto, "<", "&lt;")
    texto = Replace(texto, ">", "&gt;")
    EscaparXML = texto
End Function
Public Sub EliminarPalabraDiccionario(Optional ByVal palabraObjetivo As String = "")
    Dim p As String
    p = Trim$(palabraObjetivo)
    If Len(p) = 0 Then
        p = Trim$(InputBox("Escribe la palabra exacta a eliminar del diccionario:", "Quitar palabra del diccionario"))
        If Len(p) = 0 Then Exit Sub
    End If
    p = Replace(p, vbTab, " ")
    p = Replace(p, "|", "")
    p = Trim$(p)
    If Len(p) = 0 Then Exit Sub
    CargarDiccionarioUsuario
    If Not mDiccionarioUsuario.Exists(p) Then
        frmDialogoEstado.LanzarMensaje "¡AVISO!", "LA PALABRA '" & p & "' NO EXISTE EN EL DICCIONARIO", False
        Exit Sub
    End If
    mDiccionarioUsuario.Remove p
    If Not mCacheValidas Is Nothing Then
        If mCacheValidas.Exists(p) Then mCacheValidas.Remove p
    End If
    PersistirDiccionarioXml
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "PALABRA ELIMINADA: " & p & vbLf & "Total en diccionario: " & mDiccionarioUsuario.Count, False
End Sub
