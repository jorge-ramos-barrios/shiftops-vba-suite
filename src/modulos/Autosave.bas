Attribute VB_Name = "Autosave"
Option Explicit
Public Sub IniciarAutoguardado()
Attribute IniciarAutoguardado.VB_ProcData.VB_Invoke_Func = "A\n14"
    frmSelectorDestino.Show
End Sub
Public Function ObtenerNombreArchivoActual(Optional ByRef cicloSalida As String = "", Optional ByRef fechaSalida As Date) As String
    Dim ahora As Date
    Dim hoy As Date
    Dim nombreActual As String
    Dim fechaDoc As Date
    Dim tieneFechaDoc As Boolean
    Dim cicloForz As String
    ahora = Now
    hoy = DateValue(ahora)
    fechaSalida = hoy
    cicloForz = Mantenimiento.ObtenerCicloForzadoLibro()
    If Len(cicloForz) > 0 Then
        cicloSalida = cicloForz
    Else
        nombreActual = ThisWorkbook.Name
        tieneFechaDoc = ExtraerFechaDeNombre(nombreActual, fechaDoc)
        If InStr(1, nombreActual, "cicloa", vbTextCompare) > 0 Then
            cicloSalida = "CicloB"
            If tieneFechaDoc And fechaDoc > hoy Then fechaSalida = fechaDoc
        ElseIf InStr(1, nombreActual, "ciclob", vbTextCompare) > 0 Then
            cicloSalida = "CicloA"
            If tieneFechaDoc Then
                If DateAdd("d", 1, fechaDoc) > fechaSalida Then
                    fechaSalida = DateAdd("d", 1, fechaDoc)
                End If
            End If
        ElseIf Hour(ahora) >= 5 And Hour(ahora) < 17 Then
            cicloSalida = "CicloA"
        Else
            cicloSalida = "CicloB"
        End If
    End If
    ObtenerNombreArchivoActual = "Registro_ShiftOps_" & LCase$(cicloSalida) & _
                                 " " & Format$(fechaSalida, "dd-mm-yyyy") & ".xlsm"
End Function
Public Sub ObtenerDatosDocumentoAnterior(ByRef nombreArchivoOut As String, ByRef cicloOut As String, ByRef fechaOut As Date, ByRef perfilOut As String)
    Dim nombreActual As String
    Dim fechaDoc As Date
    Dim posPunto As Long
    nombreActual = Trim$(ThisWorkbook.Name)
    If Len(nombreActual) = 0 Then
        nombreArchivoOut = "Registro_ShiftOps.xlsm"
    ElseIf StrComp(Right$(nombreActual, 5), ".xlsm", vbTextCompare) = 0 Then
        nombreArchivoOut = nombreActual
    Else
        posPunto = InStrRev(nombreActual, ".")
        If posPunto > 1 Then
            nombreArchivoOut = Left$(nombreActual, posPunto - 1) & ".xlsm"
        Else
            nombreArchivoOut = nombreActual & ".xlsm"
        End If
    End If
    If InStr(1, nombreActual, "ciclob", vbTextCompare) > 0 Then
        cicloOut = "CicloB"
    ElseIf InStr(1, nombreActual, "cicloa", vbTextCompare) > 0 Then
        cicloOut = "CicloA"
    ElseIf Hour(Now) >= 5 And Hour(Now) < 17 Then
        cicloOut = "CicloA"
    Else
        cicloOut = "CicloB"
    End If
    If ExtraerFechaDeNombre(nombreActual, fechaDoc) Then
        fechaOut = fechaDoc
    Else
        fechaOut = DateValue(Now)
    End If
    perfilOut = DetectarPerfilDocumentoActual()
End Sub
Public Sub EjecutarAutosave(ByVal objetivo As String)
    Dim fechaNueva As Date
    Dim cicloNuevo As String
    Dim nombreArchivoNuevo As String
    Dim perfilNuevo As String
    Dim fechaAnterior As Date
    Dim cicloAnterior As String
    Dim nombreArchivoAnterior As String
    Dim perfilAnterior As String
    Dim rutaPrincipal As String
    Dim rutaRespaldo As String
    Dim subcarpetasPrin As Variant
    Dim subcarpetasResp As Variant
    Dim rutaFinalPrincipal As String
    Dim rutaFinalRespaldo As String
    Dim maxLen As Long
    Dim verifPost As Boolean
    Dim principalOk As Boolean
    Dim respaldoOk As Boolean
    Dim principalOmitido As Boolean
    Dim respaldoOmitido As Boolean
    Dim sobrescritoPrin As String
    Dim sobrescritoResp As String
    Dim resumenSobrescritura As String
    Dim motivoPrincipal As String
    Dim motivoRespaldo As String
    Dim detalleLog As String
    Dim tituloMsg As String
    Dim textoMsg As String
    Dim esErrorFinal As Boolean
    Dim etiquetaResp As String
    Dim estLogPrin As String
    Dim estLogResp As String
    sobrescritoPrin = "No"
    sobrescritoResp = "No"
    perfilNuevo = ResolverNombreObjetivo(objetivo)
    If Len(perfilNuevo) = 0 Then
        Mantenimiento.RegistrarEventoAutosave "N/D", "Error", "No detectado", "Sin proceso", "No", "No se encontró el perfil destino."
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE HA ENCONTRADO EL PERFIL DESTINO", True
        Exit Sub
    End If
    ObtenerDatosDocumentoAnterior nombreArchivoAnterior, cicloAnterior, fechaAnterior, perfilAnterior
    nombreArchivoNuevo = ObtenerNombreArchivoActual(cicloNuevo, fechaNueva)
    rutaPrincipal = Mantenimiento.ObtenerRutaPrincipalPerfil(perfilNuevo)
    If Len(perfilAnterior) > 0 Then
        rutaRespaldo = Mantenimiento.ObtenerRespaldoPerfil(perfilAnterior)
    End If
    etiquetaResp = IIf(Len(perfilAnterior) > 0, perfilAnterior, "No detectado")
    If Len(rutaPrincipal) = 0 And Len(rutaRespaldo) = 0 Then
        Mantenimiento.RegistrarEventoAutosave perfilNuevo, "Sin ruta", etiquetaResp, "Sin ruta", "No", "Sin ruta principal para " & perfilNuevo & " ni respaldo del documento anterior."
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO HAY RUTA PRINCIPAL PARA " & UCase$(perfilNuevo) & " NI RESPALDO DEL DOCUMENTO ANTERIOR", True
        Exit Sub
    End If
    maxLen = Mantenimiento.ObtenerMaxLongitudRutaLibro()
    verifPost = Mantenimiento.ObtenerVerificarPostGuardadoLibro()
    If Len(perfilAnterior) = 0 Then
        motivoRespaldo = "No se pudo identificar el perfil del documento anterior."
    ElseIf Len(rutaRespaldo) = 0 Then
        motivoRespaldo = "No hay ruta de respaldo configurada para " & perfilAnterior & "."
    Else
        subcarpetasResp = ConstruirSubcarpetasParaBase(rutaRespaldo, fechaAnterior, cicloAnterior)
        rutaFinalRespaldo = ConstruirRutaFinal(rutaRespaldo, subcarpetasResp, nombreArchivoAnterior, maxLen)
        If Len(rutaFinalRespaldo) > 0 Then
            respaldoOk = IntentarGuardarCopiaRespaldo(rutaRespaldo, rutaFinalRespaldo, subcarpetasResp, nombreArchivoAnterior, verifPost, motivoRespaldo, respaldoOmitido, sobrescritoResp)
        Else
            motivoRespaldo = "La ruta de respaldo excede " & maxLen & " caracteres."
        End If
    End If
    If Len(rutaPrincipal) > 0 Then
        subcarpetasPrin = ConstruirSubcarpetasParaBase(rutaPrincipal, fechaNueva, cicloNuevo)
        rutaFinalPrincipal = ConstruirRutaFinal(rutaPrincipal, subcarpetasPrin, nombreArchivoNuevo, maxLen)
        If Len(rutaFinalPrincipal) > 0 Then
            principalOk = IntentarGuardarEnRuta(rutaPrincipal, rutaFinalPrincipal, subcarpetasPrin, nombreArchivoNuevo, verifPost, "Principal", "la ruta principal de " & perfilNuevo, perfilNuevo, perfilAnterior, motivoPrincipal, principalOmitido, sobrescritoPrin)
            If Not principalOk And Len(motivoPrincipal) = 0 Then motivoPrincipal = "No se pudo guardar en la ruta principal."
        Else
            motivoPrincipal = "La ruta principal excede " & maxLen & " caracteres."
        End If
    Else
        motivoPrincipal = "No hay ruta principal configurada para " & perfilNuevo & "."
    End If
    If principalOk Then
        estLogPrin = "OK"
    ElseIf principalOmitido Then
        estLogPrin = "Omitido"
    ElseIf Len(rutaPrincipal) = 0 Then
        estLogPrin = "Sin ruta"
    Else
        estLogPrin = "Error"
    End If
    If respaldoOk Then
        estLogResp = "OK"
    ElseIf respaldoOmitido Then
        estLogResp = "Omitido"
    ElseIf Len(perfilAnterior) = 0 Then
        estLogResp = "Sin mon."
    ElseIf Len(rutaRespaldo) = 0 Then
        estLogResp = "Sin ruta"
    Else
        estLogResp = "Error"
    End If
    If sobrescritoPrin = "No" And sobrescritoResp = "No" Then
        resumenSobrescritura = "No"
    ElseIf sobrescritoPrin = "Sí" And sobrescritoResp = "Sí" Then
        resumenSobrescritura = "Sí (Ambos)"
    ElseIf sobrescritoPrin = "Sí" And sobrescritoResp = "No" Then
        resumenSobrescritura = "Sí (Principal)"
    ElseIf sobrescritoPrin = "No" And sobrescritoResp = "Sí" Then
        resumenSobrescritura = "Sí (Respaldo)"
    Else
        resumenSobrescritura = "Prin: " & sobrescritoPrin & " / Resp: " & sobrescritoResp
    End If
    If principalOk And respaldoOk Then
        detalleLog = "Guardado sin incidencias."
    Else
        If Not principalOk Then detalleLog = "Principal: " & motivoPrincipal
        If Not respaldoOk Then
            If Len(detalleLog) > 0 Then detalleLog = detalleLog & " // "
            detalleLog = detalleLog & "Respaldo: " & motivoRespaldo
        End If
    End If
    Mantenimiento.RegistrarEventoAutosave perfilNuevo, estLogPrin, etiquetaResp, estLogResp, resumenSobrescritura, detalleLog
    If Not principalOk And Not respaldoOk Then
        If (principalOmitido And (respaldoOmitido Or Len(rutaRespaldo) = 0)) Or (respaldoOmitido And Len(rutaPrincipal) = 0) Then
            frmDialogoEstado.LanzarMensaje "GUARDADO CANCELADO", "NO SE SOBRESCRIBIÓ NINGÚN ARCHIVO.", False
            Exit Sub
        End If
        textoMsg = "Nuevo (" & perfilNuevo & "): No se guardó (" & motivoPrincipal & ")" & vbLf & _
                   "Respaldo (" & etiquetaResp & "): No se guardó (" & motivoRespaldo & ")"
        frmDialogoEstado.LanzarMensaje "¡ERROR!", textoMsg, True
        Exit Sub
    End If
    On Error Resume Next
    If Mantenimiento.ObtenerCtrlVActivoEquipo() Then
        ActivarCtrlVPersonalizado
    Else
        RestaurarCtrlVNormal
    End If
    On Error GoTo 0
    If principalOk And respaldoOk Then
        tituloMsg = "GUARDADO CON RESPALDO"
        textoMsg = "Nuevo (" & perfilNuevo & " - " & cicloNuevo & "): Guardado correctamente" & vbLf & _
                   "Archivo nuevo: " & nombreArchivoNuevo & vbLf & _
                   "Respaldo (" & perfilAnterior & " - " & cicloAnterior & "): Guardado correctamente" & vbLf & _
                   "Archivo respaldo: " & nombreArchivoAnterior & vbLf & _
                   "Carpeta respaldo: " & ObtenerCarpetaPadre(rutaFinalRespaldo, "\")
        esErrorFinal = False
    ElseIf principalOk Then
        tituloMsg = "GUARDADO SIN RESPALDO"
        textoMsg = "Nuevo (" & perfilNuevo & " - " & cicloNuevo & "): Guardado correctamente" & vbLf & _
                   "Archivo nuevo: " & nombreArchivoNuevo & vbLf & _
                   "Respaldo (" & etiquetaResp & "): No se guardó" & vbLf & _
                   "Detalle: " & motivoRespaldo
        esErrorFinal = False
    Else
        tituloMsg = IIf(principalOmitido, "SOLO RESPALDO GUARDADO", "ERROR EN RUTA PRINCIPAL")
        textoMsg = "Nuevo (" & perfilNuevo & "): No se guardó (" & motivoPrincipal & ")" & vbLf & _
                   "Respaldo (" & perfilAnterior & " - " & cicloAnterior & "): Guardado correctamente" & vbLf & _
                   "Archivo respaldo: " & nombreArchivoAnterior & vbLf & _
                   "Carpeta respaldo: " & ObtenerCarpetaPadre(rutaFinalRespaldo, "\")
        esErrorFinal = Not principalOmitido
    End If
    frmDialogoEstado.LanzarMensaje tituloMsg, textoMsg, esErrorFinal
End Sub
Private Function ExtraerFechaDeNombre(ByVal texto As String, ByRef fechaOut As Date) As Boolean
    Dim i As Long
    Dim seg As String
    Dim d As Long
    Dim m As Long
    Dim Y As Long
    Dim dt As Date
    If Len(texto) < 10 Then Exit Function
    For i = 1 To Len(texto) - 9
        seg = Mid$(texto, i, 10)
        If Mid$(seg, 3, 1) = "-" And Mid$(seg, 6, 1) = "-" Then
            If EsDigitos(Left$(seg, 2)) And EsDigitos(Mid$(seg, 4, 2)) And EsDigitos(Right$(seg, 4)) Then
                d = CLng(Left$(seg, 2))
                m = CLng(Mid$(seg, 4, 2))
                Y = CLng(Right$(seg, 4))
                If d >= 1 And d <= 31 And m >= 1 And m <= 12 And Y >= 2000 And Y <= 2100 Then
                    dt = DateSerial(Y, m, d)
                    If Day(dt) = d And Month(dt) = m And Year(dt) = Y Then
                        fechaOut = dt
                        ExtraerFechaDeNombre = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
End Function
Private Function EsDigitos(ByVal s As String) As Boolean
    Dim i As Long
    Dim ch As String
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch < "0" Or ch > "9" Then Exit Function
    Next i
    EsDigitos = True
End Function
Private Function DetectarPerfilDocumentoActual() As String
    Dim perfilForz As String
    Dim rutaDoc As String
    Dim docNorm As String
    Dim docLocalNorm As String
    Dim syncDoc As Boolean
    Dim i As Long
    Dim nom As String
    Dim rPri As String
    Dim rRes As String
    Dim rPriLocal As String
    Dim syncPri As Boolean
    Dim mejorNom As String
    Dim mejorLargo As Long
    Dim candLargo As Long
    perfilForz = Mantenimiento.ObtenerPerfilForzadoLibro()
    If Len(perfilForz) > 0 Then
        DetectarPerfilDocumentoActual = ResolverNombreObjetivo(perfilForz)
        Exit Function
    End If
    rutaDoc = Trim$(ThisWorkbook.FullName)
    If Len(rutaDoc) > 0 Then
        docNorm = NormalizarParaComparar(rutaDoc)
        If EsUrlWeb(rutaDoc) Then
            rPriLocal = ResolverUrlSharePointALocal(rutaDoc, syncDoc)
            If syncDoc And Len(rPriLocal) > 0 Then docLocalNorm = NormalizarParaComparar(rPriLocal)
        End If
        For i = 1 To 4
            nom = Mantenimiento.ObtenerNombrePerfil(i)
            If Len(nom) > 0 Then
                rPri = Mantenimiento.ObtenerRutaPrincipalPerfil(nom)
                If Len(rPri) > 0 Then
                    candLargo = LargoCoincidenciaRuta(docNorm, NormalizarParaComparar(rPri))
                    If candLargo > mejorLargo Then
                        mejorLargo = candLargo
                        mejorNom = nom
                    End If
                    If EsUrlWeb(rPri) Then
                        rPriLocal = ResolverUrlSharePointALocal(rPri, syncPri)
                        If syncPri And Len(rPriLocal) > 0 Then
                            candLargo = LargoCoincidenciaRuta(docNorm, NormalizarParaComparar(rPriLocal))
                            If candLargo > mejorLargo Then
                                mejorLargo = candLargo
                                mejorNom = nom
                            End If
                            If Len(docLocalNorm) > 0 Then
                                candLargo = LargoCoincidenciaRuta(docLocalNorm, NormalizarParaComparar(rPriLocal))
                                If candLargo > mejorLargo Then
                                    mejorLargo = candLargo
                                    mejorNom = nom
                                End If
                            End If
                        End If
                    End If
                End If
                rRes = Mantenimiento.ObtenerRespaldoPerfil(nom)
                If Len(rRes) > 0 Then
                    candLargo = LargoCoincidenciaRuta(docNorm, NormalizarParaComparar(rRes))
                    If candLargo > mejorLargo Then
                        mejorLargo = candLargo
                        mejorNom = nom
                    End If
                    If Len(docLocalNorm) > 0 Then
                        candLargo = LargoCoincidenciaRuta(docLocalNorm, NormalizarParaComparar(rRes))
                        If candLargo > mejorLargo Then
                            mejorLargo = candLargo
                            mejorNom = nom
                        End If
                    End If
                End If
            End If
        Next i
    End If
    If Len(mejorNom) > 0 Then
        DetectarPerfilDocumentoActual = mejorNom
        Exit Function
    End If
    DetectarPerfilDocumentoActual = ResolverNombreObjetivo(Mantenimiento.ObtenerPerfilActualLibro())
End Function
Private Function LargoCoincidenciaRuta(ByVal rutaDocNorm As String, ByVal rutaBaseNorm As String) As Long
    Dim docAlt As String
    Dim baseAlt As String
    If Len(rutaBaseNorm) = 0 Or Len(rutaDocNorm) = 0 Then Exit Function
    If CoincidePrefijoSimple(rutaDocNorm, rutaBaseNorm) Then
        LargoCoincidenciaRuta = Len(rutaBaseNorm)
        Exit Function
    End If
    docAlt = Replace(rutaDocNorm, "\documentos compartidos", "\shared documents", 1, -1, vbBinaryCompare)
    baseAlt = Replace(rutaBaseNorm, "\documentos compartidos", "\shared documents", 1, -1, vbBinaryCompare)
    If CoincidePrefijoSimple(docAlt, baseAlt) Then
        LargoCoincidenciaRuta = Len(baseAlt)
    End If
End Function
Private Function CoincidePrefijoSimple(ByVal rutaDocNorm As String, ByVal rutaBaseNorm As String) As Boolean
    If Len(rutaDocNorm) < Len(rutaBaseNorm) Then Exit Function
    If StrComp(rutaDocNorm, rutaBaseNorm, vbBinaryCompare) = 0 Then
        CoincidePrefijoSimple = True
    ElseIf Left$(rutaDocNorm, Len(rutaBaseNorm) + 1) = rutaBaseNorm & "\" Then
        CoincidePrefijoSimple = True
    End If
End Function
Private Function EsUrlWeb(ByVal ruta As String) As Boolean
    EsUrlWeb = (StrComp(Left$(ruta, 7), "http://", vbTextCompare) = 0 Or _
                StrComp(Left$(ruta, 8), "https://", vbTextCompare) = 0)
End Function
Private Function ResolverNombreObjetivo(ByVal objetivo As String) As String
    Dim s As String
    Dim nom As String
    s = Trim$(objetivo)
    Select Case UCase$(s)
        Case "PERFIL 1", "PERFIL A", "1"
            nom = Mantenimiento.ObtenerNombrePerfil(1)
        Case "PERFIL 2", "PERFIL B", "2"
            nom = Mantenimiento.ObtenerNombrePerfil(2)
        Case "PERFIL 3", "PERFIL C", "3"
            nom = Mantenimiento.ObtenerNombrePerfil(3)
        Case "PERFIL 4", "PERFIL D", "4"
            nom = Mantenimiento.ObtenerNombrePerfil(4)
    End Select
    If Len(nom) > 0 Then
        ResolverNombreObjetivo = nom
    Else
        ResolverNombreObjetivo = s
    End If
End Function
Private Function ConstruirSubcarpetasParaBase(ByVal rutaBase As String, ByVal fechaRef As Date, ByVal carpetaCiclo As String) As Variant
    Dim esUrl As Boolean
    Dim sep As String
    Dim rutaNormal As String
    Dim anioTxt As String
    Dim mesCarpeta As String
    Dim yaTieneAnio As Boolean
    Dim usarSubCiclo As Boolean
    esUrl = EsUrlWeb(rutaBase)
    sep = IIf(esUrl, "/", "\")
    If esUrl Then
        rutaNormal = NormalizarUrlBase(rutaBase)
    Else
        rutaNormal = QuitarSeparadorFinal(rutaBase, "\")
    End If
    anioTxt = CStr(Year(fechaRef))
    mesCarpeta = Month(fechaRef) & ". " & Choose(Month(fechaRef), _
        "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", _
        "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre")
    yaTieneAnio = (StrComp(ObtenerUltimoSegmento(rutaNormal, sep), anioTxt, vbTextCompare) = 0)
    usarSubCiclo = Mantenimiento.ObtenerCrearSubcarpetaReporteLibro()
    If yaTieneAnio Then
        If usarSubCiclo Then
            ConstruirSubcarpetasParaBase = Array(mesCarpeta, carpetaCiclo)
        Else
            ConstruirSubcarpetasParaBase = Array(mesCarpeta)
        End If
    Else
        If usarSubCiclo Then
            ConstruirSubcarpetasParaBase = Array(anioTxt, mesCarpeta, carpetaCiclo)
        Else
            ConstruirSubcarpetasParaBase = Array(anioTxt, mesCarpeta)
        End If
    End If
End Function
Private Function ObtenerUltimoSegmento(ByVal ruta As String, ByVal separador As String) As String
    Dim r As String
    Dim pos As Long
    r = QuitarSeparadorFinal(Trim$(ruta), separador)
    pos = InStrRev(r, separador)
    If pos > 0 Then
        ObtenerUltimoSegmento = Mid$(r, pos + 1)
    Else
        ObtenerUltimoSegmento = r
    End If
End Function
Private Function ObtenerCarpetaPadre(ByVal rutaArchivo As String, ByVal separador As String) As String
    Dim pos As Long
    pos = InStrRev(rutaArchivo, separador)
    If pos > 0 Then
        ObtenerCarpetaPadre = Left$(rutaArchivo, pos - 1)
    Else
        ObtenerCarpetaPadre = rutaArchivo
    End If
End Function
Private Function NormalizarParaComparar(ByVal ruta As String) As String
    Dim r As String
    Dim posQuery As Long
    r = Trim$(ruta)
    posQuery = InStr(1, r, "?")
    If posQuery > 0 Then r = Left$(r, posQuery - 1)
    r = DecodificarUrl(r)
    r = Replace(r, "/", "\")
    r = QuitarSeparadorFinal(r, "\")
    NormalizarParaComparar = LCase$(r)
End Function
Private Function ExisteEnLibrosAbiertos(ByVal rutaFinal As String) As Boolean
    Dim wb As Workbook
    Dim objetivoNorm As String
    objetivoNorm = NormalizarParaComparar(rutaFinal)
    On Error Resume Next
    For Each wb In Application.Workbooks
        If StrComp(NormalizarParaComparar(wb.FullName), objetivoNorm, vbBinaryCompare) = 0 Then
            ExisteEnLibrosAbiertos = True
            Exit For
        End If
    Next wb
    On Error GoTo 0
End Function
Private Function ResolverUrlSharePointALocal(ByVal urlCompleta As String, ByRef syncVerificado As Boolean) As String
    Const HKEY_CURRENT_USER As Long = &H80000001
    Dim objReg As Object
    Dim fso As Object
    Dim baseKey As String
    Dim arrSubKeys As Variant
    Dim subKey As Variant
    Dim urlNs As Variant
    Dim mountPt As Variant
    Dim rutaDecod As String
    Dim nsDecod As String
    Dim candLocal As String
    Dim candLargo As Long
    Dim mejorLocal As String
    Dim mejorMount As String
    Dim mejorLargo As Long
    syncVerificado = False
    baseKey = "Software\SyncEngines\Providers\OneDrive"
    rutaDecod = NormalizarUrlBase(urlCompleta)
    On Error GoTo Salida
    Set objReg = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
    If objReg Is Nothing Then Exit Function
    If objReg.EnumKey(HKEY_CURRENT_USER, baseKey, arrSubKeys) <> 0 Then Exit Function
    If Not IsArray(arrSubKeys) Then Exit Function
    For Each subKey In arrSubKeys
        urlNs = Null
        mountPt = Null
        objReg.GetStringValue HKEY_CURRENT_USER, baseKey & "\" & CStr(subKey), "UrlNamespace", urlNs
        objReg.GetStringValue HKEY_CURRENT_USER, baseKey & "\" & CStr(subKey), "MountPoint", mountPt
        If Not IsNull(urlNs) And Not IsNull(mountPt) Then
            If Len(Trim$(CStr(urlNs))) > 0 And Len(Trim$(CStr(mountPt))) > 0 Then
                nsDecod = NormalizarUrlBase(CStr(urlNs))
                If IntentarPrefijoUrl(rutaDecod, nsDecod, CStr(mountPt), candLocal, candLargo) Then
                    If candLargo > mejorLargo Then
                        mejorLargo = candLargo
                        mejorLocal = candLocal
                        mejorMount = QuitarSeparadorFinal(Trim$(CStr(mountPt)), "\")
                    End If
                End If
            End If
        End If
    Next subKey
    If Len(mejorLocal) > 0 Then
        Set fso = CreateObject("Scripting.FileSystemObject")
        If Not fso Is Nothing Then
            If fso.FolderExists(mejorMount) Then
                syncVerificado = True
                ResolverUrlSharePointALocal = mejorLocal
            End If
        End If
    End If
Salida:
End Function
Private Function IntentarPrefijoUrl(ByVal rutaDecod As String, ByVal nsDecod As String, ByVal mountPt As String, ByRef rutaLocalOut As String, ByRef largoMatchOut As Long) As Boolean
    Dim rLow As String
    Dim nLow As String
    Dim rutaAlt As String
    Dim relPath As String
    rLow = LCase$(rutaDecod)
    nLow = LCase$(nsDecod)
    If StrComp(rLow, nLow, vbBinaryCompare) = 0 Then
        rutaLocalOut = QuitarSeparadorFinal(Trim$(mountPt), "\")
        largoMatchOut = Len(nsDecod)
        IntentarPrefijoUrl = True
        Exit Function
    End If
    If Left$(rLow, Len(nLow) + 1) = nLow & "/" Then
        relPath = Mid$(rutaDecod, Len(nsDecod) + 2)
        rutaLocalOut = QuitarSeparadorFinal(Trim$(mountPt), "\") & "\" & Replace(relPath, "/", "\")
        largoMatchOut = Len(nsDecod)
        IntentarPrefijoUrl = True
        Exit Function
    End If
    If InStr(1, nLow, "/shared documents", vbBinaryCompare) > 0 And InStr(1, rLow, "/documentos compartidos", vbBinaryCompare) > 0 Then
        rutaAlt = Replace(rutaDecod, "/Documentos compartidos", "/Shared Documents", 1, -1, vbTextCompare)
        If Left$(LCase$(rutaAlt), Len(nLow) + 1) = nLow & "/" Then
            relPath = Mid$(rutaAlt, Len(nsDecod) + 2)
            rutaLocalOut = QuitarSeparadorFinal(Trim$(mountPt), "\") & "\" & Replace(relPath, "/", "\")
            largoMatchOut = Len(nsDecod)
            IntentarPrefijoUrl = True
            Exit Function
        End If
    End If
    If InStr(1, nLow, "/documentos compartidos", vbBinaryCompare) > 0 And InStr(1, rLow, "/shared documents", vbBinaryCompare) > 0 Then
        rutaAlt = Replace(rutaDecod, "/Shared Documents", "/Documentos compartidos", 1, -1, vbTextCompare)
        If Left$(LCase$(rutaAlt), Len(nLow) + 1) = nLow & "/" Then
            relPath = Mid$(rutaAlt, Len(nsDecod) + 2)
            rutaLocalOut = QuitarSeparadorFinal(Trim$(mountPt), "\") & "\" & Replace(relPath, "/", "\")
            largoMatchOut = Len(nsDecod)
            IntentarPrefijoUrl = True
            Exit Function
        End If
    End If
End Function
Private Function ConstruirRutaFinal(ByVal rutaBase As String, ByVal subcarpetas As Variant, ByVal nombreArchivo As String, ByVal maxLen As Long) As String
    Dim esUrl As Boolean
    Dim rutaNormal As String
    Dim rutaFinal As String
    esUrl = EsUrlWeb(rutaBase)
    If esUrl Then
        rutaNormal = NormalizarUrlBase(rutaBase)
        If UBound(subcarpetas) >= LBound(subcarpetas) Then
            rutaFinal = rutaNormal & "/" & Join(subcarpetas, "/") & "/" & nombreArchivo
        Else
            rutaFinal = rutaNormal & "/" & nombreArchivo
        End If
    Else
        rutaNormal = QuitarSeparadorFinal(rutaBase, "\")
        If UBound(subcarpetas) >= LBound(subcarpetas) Then
            rutaFinal = rutaNormal & "\" & Join(subcarpetas, "\") & "\" & nombreArchivo
        Else
            rutaFinal = rutaNormal & "\" & nombreArchivo
        End If
    End If
    If Len(rutaFinal) <= maxLen Then
        ConstruirRutaFinal = rutaFinal
    End If
End Function
Private Function IntentarGuardarEnRuta(ByVal rutaBase As String, ByVal rutaFinal As String, ByVal subcarpetas As Variant, ByVal nombreArchivo As String, ByVal verifPost As Boolean, ByVal etiquetaCorta As String, ByVal etiquetaDestino As String, ByVal perfilNuevo As String, ByVal perfilAnterior As String, ByRef detalleError As String, ByRef fueOmitido As Boolean, ByRef fueSobrescrito As String) As Boolean
    Dim esUrl As Boolean
    Dim rutaNormal As String
    Dim rutaBaseFS As String
    Dim rutaDestinoFS As String
    Dim rutaLocalSync As String
    Dim syncVerificado As Boolean
    Dim sePudoVerificar As Boolean
    Dim existeWebDav As Boolean
    Dim archivoYaExiste As Boolean
    Dim carpetaOk As Boolean
    Dim esMismoArchivo As Boolean
    Dim suprimirAlertas As Boolean
    Dim perfilForzPrevio As String
    Dim cicloForzPrevio As String
    detalleError = ""
    fueOmitido = False
    fueSobrescrito = "No"
    esUrl = EsUrlWeb(rutaBase)
    esMismoArchivo = (StrComp(NormalizarParaComparar(ThisWorkbook.FullName), NormalizarParaComparar(rutaFinal), vbTextCompare) = 0)
    If esMismoArchivo Or ExisteEnLibrosAbiertos(rutaFinal) Then
        archivoYaExiste = True
        sePudoVerificar = True
    End If
    If esUrl Then
        rutaLocalSync = ResolverUrlSharePointALocal(rutaFinal, syncVerificado)
        If syncVerificado And Len(rutaLocalSync) > 0 Then
            sePudoVerificar = True
            If Not archivoYaExiste Then archivoYaExiste = VerificarArchivoGuardado(rutaLocalSync)
        End If
        rutaNormal = NormalizarUrlBase(rutaBase)
        rutaBaseFS = ConvertirUrlAWebDAV(rutaNormal)
        If Len(rutaBaseFS) > 0 Then
            carpetaOk = PrepararRutaFS(rutaBaseFS, subcarpetas, nombreArchivo, existeWebDav, True, rutaDestinoFS)
            If carpetaOk Then sePudoVerificar = True
            If existeWebDav Then archivoYaExiste = True
        End If
    Else
        rutaNormal = QuitarSeparadorFinal(rutaBase, "\")
        carpetaOk = PrepararRutaFS(rutaNormal, subcarpetas, nombreArchivo, archivoYaExiste, False, rutaDestinoFS)
        If Not carpetaOk Then
            detalleError = "No se pudo crear o acceder a la carpeta destino."
            Exit Function
        End If
        sePudoVerificar = True
        If Not archivoYaExiste Then archivoYaExiste = VerificarArchivoGuardado(rutaFinal)
    End If
    If archivoYaExiste Then
        If Not frmDialogoConfirmar.Preguntar("Archivo existente (" & etiquetaCorta & ")", "Ya existe un archivo con el mismo nombre en " & etiquetaDestino & ":" & vbLf & nombreArchivo & vbLf & "¿Deseas sobrescribirlo?", "SÍ, SOBRESCRIBIR", "NO SOBRESCRIBIR", True) Then
            fueOmitido = True
            detalleError = "Sobrescritura omitida por el usuario."
            Exit Function
        End If
        suprimirAlertas = True
    ElseIf esUrl And Not sePudoVerificar Then
        If Not frmDialogoConfirmar.Preguntar("Confirmar (" & etiquetaCorta & ")", "No se pudo comprobar en la nube si ya existe en " & etiquetaDestino & ":" & vbLf & nombreArchivo & vbLf & "Si ya existe, será sobrescrito. ¿Deseas guardar?", "SÍ, GUARDAR", "OMITIR", True) Then
            fueOmitido = True
            detalleError = "Guardado omitido por el usuario."
            Exit Function
        End If
        suprimirAlertas = True
    End If
    perfilForzPrevio = Mantenimiento.ObtenerPerfilForzadoLibro()
    cicloForzPrevio = Mantenimiento.ObtenerCicloForzadoLibro()
    On Error GoTo Fallo
    Mantenimiento.GuardarPerfilActualLibro perfilNuevo
    Mantenimiento.LimpiarPerfilForzadoLibro
    Mantenimiento.LimpiarCicloForzadoLibro
    Application.DisplayAlerts = Not suprimirAlertas
    If esMismoArchivo Then
        ThisWorkbook.Save
    Else
        ThisWorkbook.SaveAs Filename:=rutaFinal, FileFormat:=xlOpenXMLWorkbookMacroEnabled
    End If
    Application.DisplayAlerts = True
    If verifPost And Not esUrl And Len(rutaDestinoFS) > 0 Then
        If Not VerificarArchivoGuardado(rutaDestinoFS & "\" & nombreArchivo) Then
            detalleError = "No se pudo verificar el archivo guardado."
            Mantenimiento.GuardarPerfilActualLibro perfilAnterior
            If Len(perfilForzPrevio) > 0 Then Mantenimiento.EstablecerPerfilForzadoLibro perfilForzPrevio
            If Len(cicloForzPrevio) > 0 Then Mantenimiento.EstablecerCicloForzadoLibro cicloForzPrevio
            Exit Function
        End If
    End If
    If archivoYaExiste Then
        fueSobrescrito = "Sí"
    ElseIf esUrl And Not sePudoVerificar Then
        fueSobrescrito = "Posible (nube)"
    Else
        fueSobrescrito = "No"
    End If
    IntentarGuardarEnRuta = True
    Exit Function
Fallo:
    If Len(Trim$(Err.Description)) > 0 Then
        detalleError = Err.Description
    Else
        detalleError = "Error desconocido al guardar en " & etiquetaDestino & "."
    End If
    Application.DisplayAlerts = True
    Mantenimiento.GuardarPerfilActualLibro perfilAnterior
    If Len(perfilForzPrevio) > 0 Then Mantenimiento.EstablecerPerfilForzadoLibro perfilForzPrevio
    If Len(cicloForzPrevio) > 0 Then Mantenimiento.EstablecerCicloForzadoLibro cicloForzPrevio
    IntentarGuardarEnRuta = False
End Function
Private Function IntentarGuardarCopiaRespaldo(ByVal rutaBase As String, ByVal rutaFinal As String, ByVal subcarpetas As Variant, ByVal nombreArchivo As String, ByVal verifPost As Boolean, ByRef detalleError As String, ByRef fueOmitido As Boolean, ByRef fueSobrescrito As String) As Boolean
    Dim rutaNormal As String
    Dim rutaDestinoFS As String
    Dim archivoYaExiste As Boolean
    Dim carpetaOk As Boolean
    detalleError = ""
    fueOmitido = False
    fueSobrescrito = "No"
    If EsUrlWeb(rutaBase) Then
        detalleError = "La ruta de respaldo debe ser una carpeta local."
        Exit Function
    End If
    rutaNormal = QuitarSeparadorFinal(rutaBase, "\")
    carpetaOk = PrepararRutaFS(rutaNormal, subcarpetas, nombreArchivo, archivoYaExiste, False, rutaDestinoFS)
    If Not carpetaOk Then
        detalleError = "No se pudo crear o acceder a la carpeta de respaldo."
        Exit Function
    End If
    If Not archivoYaExiste Then archivoYaExiste = VerificarArchivoGuardado(rutaFinal)
    If archivoYaExiste Then
        If Not frmDialogoConfirmar.Preguntar("Archivo existente (Respaldo)", "Ya existe una copia con el mismo nombre en el respaldo local:" & vbLf & nombreArchivo & vbLf & "¿Deseas sobrescribir el respaldo?", "SÍ, SOBRESCRIBIR", "NO SOBRESCRIBIR", True) Then
            fueOmitido = True
            detalleError = "Sobrescritura de respaldo omitida por el usuario."
            Exit Function
        End If
    End If
    On Error GoTo Fallo
    ThisWorkbook.SaveCopyAs Filename:=rutaFinal
    If verifPost And Len(rutaDestinoFS) > 0 Then
        If Not VerificarArchivoGuardado(rutaDestinoFS & "\" & nombreArchivo) Then
            detalleError = "No se pudo verificar el archivo en el respaldo."
            Exit Function
        End If
    End If
    If archivoYaExiste Then
        fueSobrescrito = "Sí"
    Else
        fueSobrescrito = "No"
    End If
    IntentarGuardarCopiaRespaldo = True
    Exit Function
Fallo:
    detalleError = "Error al guardar copia: " & Err.Description
    IntentarGuardarCopiaRespaldo = False
End Function
Private Function VerificarArchivoGuardado(ByVal rutaCompletaFS As String) As Boolean
    Dim fso As Object
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then
        VerificarArchivoGuardado = fso.FileExists(rutaCompletaFS)
    End If
    On Error GoTo 0
End Function
Private Function AsegurarCarpetaLocalRecursiva(ByVal fso As Object, ByVal rutaCarpeta As String) As Boolean
    Dim r As String
    Dim partes() As String
    Dim rutaActual As String
    Dim i As Long
    Dim unidad As String
    r = QuitarSeparadorFinal(Trim$(rutaCarpeta), "\")
    If Len(r) = 0 Then Exit Function
    On Error GoTo FalloRec
    If fso.FolderExists(r) Then
        AsegurarCarpetaLocalRecursiva = True
        Exit Function
    End If
    If Left$(r, 2) = "\\" Then
        partes = Split(Mid$(r, 3), "\")
        If UBound(partes) < 1 Then Exit Function
        rutaActual = "\\" & partes(0) & "\" & partes(1)
        If Not fso.FolderExists(rutaActual) Then Exit Function
        For i = 2 To UBound(partes)
            If Len(partes(i)) > 0 Then
                rutaActual = rutaActual & "\" & partes(i)
                If Not fso.FolderExists(rutaActual) Then fso.CreateFolder rutaActual
            End If
        Next i
    Else
        unidad = fso.GetDriveName(r)
        If Len(unidad) = 0 Then Exit Function
        If Not fso.DriveExists(unidad) Then Exit Function
        partes = Split(r, "\")
        rutaActual = partes(0)
        For i = 1 To UBound(partes)
            If Len(partes(i)) > 0 Then
                rutaActual = rutaActual & "\" & partes(i)
                If Not fso.FolderExists(rutaActual) Then fso.CreateFolder rutaActual
            End If
        Next i
    End If
    AsegurarCarpetaLocalRecursiva = fso.FolderExists(r)
    Exit Function
FalloRec:
    AsegurarCarpetaLocalRecursiva = False
End Function
Private Function PrepararRutaFS( _
    ByVal rutaBase As String, _
    ByVal subcarpetas As Variant, _
    ByVal nombreArchivo As String, _
    ByRef archivoYaExiste As Boolean, _
    ByVal esWebDav As Boolean, _
    ByRef rutaDestinoOut As String) As Boolean
    Dim fso As Object
    Dim rutaDestino As String
    Dim rutaActual As String
    Dim tInicio As Double
    Dim tTranscurrido As Double
    Dim i As Long
    archivoYaExiste = False
    On Error GoTo ErrorFS
    Set fso = CreateObject("Scripting.FileSystemObject")
    If UBound(subcarpetas) >= LBound(subcarpetas) Then
        rutaDestino = rutaBase & "\" & Join(subcarpetas, "\")
    Else
        rutaDestino = rutaBase
    End If
    rutaDestinoOut = rutaDestino
    tInicio = Timer
    If fso.FolderExists(rutaDestino) Then
        archivoYaExiste = fso.FileExists(rutaDestino & "\" & nombreArchivo)
        PrepararRutaFS = True
        Exit Function
    End If
    If esWebDav Then
        tTranscurrido = Timer - tInicio
        If tTranscurrido < 0 Then tTranscurrido = tTranscurrido + 86400#
        If tTranscurrido > 2.5 Then Exit Function
        If Not fso.FolderExists(rutaBase) Then Exit Function
    Else
        If Not AsegurarCarpetaLocalRecursiva(fso, rutaBase) Then Exit Function
    End If
    rutaActual = rutaBase
    For i = LBound(subcarpetas) To UBound(subcarpetas)
        rutaActual = rutaActual & "\" & CStr(subcarpetas(i))
        If Not fso.FolderExists(rutaActual) Then
            fso.CreateFolder rutaActual
        End If
    Next i
    PrepararRutaFS = True
    Exit Function
ErrorFS:
    PrepararRutaFS = False
End Function
Private Function NormalizarUrlBase(ByVal url As String) As String
    Dim posQuery As Long
    Dim res As String
    res = Trim$(url)
    posQuery = InStr(1, res, "?")
    If posQuery > 0 Then res = Left$(res, posQuery - 1)
    If StrComp(Left$(res, 8), "https://", vbTextCompare) = 0 Then
        res = "https://" & Mid$(res, 9)
    Else
        res = "http://" & Mid$(res, 8)
    End If
    res = Replace(res, "\", "/")
    res = QuitarSeparadorFinal(res, "/")
    NormalizarUrlBase = DecodificarUrl(res)
End Function
Private Function ConvertirUrlAWebDAV(ByVal urlNormalizada As String) As String
    Dim esHttps As Boolean
    Dim sinProtocolo As String
    Dim posSlash As Long
    Dim servidor As String
    Dim rutaInterna As String
    If StrComp(Left$(urlNormalizada, 8), "https://", vbTextCompare) = 0 Then
        esHttps = True
        sinProtocolo = Mid$(urlNormalizada, 9)
    ElseIf StrComp(Left$(urlNormalizada, 7), "http://", vbTextCompare) = 0 Then
        esHttps = False
        sinProtocolo = Mid$(urlNormalizada, 8)
    Else
        Exit Function
    End If
    posSlash = InStr(1, sinProtocolo, "/")
    If posSlash = 0 Then Exit Function
    servidor = Left$(sinProtocolo, posSlash - 1)
    rutaInterna = QuitarSeparadorFinal(Replace(Mid$(sinProtocolo, posSlash + 1), "/", "\"), "\")
    If esHttps Then
        ConvertirUrlAWebDAV = "\\" & servidor & "@SSL\DavWWWRoot\" & rutaInterna
    Else
        ConvertirUrlAWebDAV = "\\" & servidor & "\DavWWWRoot\" & rutaInterna
    End If
End Function
Private Function QuitarSeparadorFinal(ByVal ruta As String, ByVal separador As String) As String
    Do While Len(ruta) > 0 And Right$(ruta, 1) = separador
        ruta = Left$(ruta, Len(ruta) - 1)
    Loop
    QuitarSeparadorFinal = ruta
End Function
Private Function DecodificarUrl(ByVal texto As String) As String
    If InStr(1, texto, "%") = 0 Then
        DecodificarUrl = texto
        Exit Function
    End If
    Dim codigos As Variant, letras As Variant
    Dim i As Long, res As String
    codigos = Array("%20", "%2D", "%2E", "%28", "%29", "%26", "%2B", "%2C", "%5F", _
                    "%C3%A1", "%C3%A9", "%C3%AD", "%C3%B3", "%C3%BA", "%C3%B1", "%C3%BC", _
                    "%C3%81", "%C3%89", "%C3%8D", "%C3%93", "%C3%9A", "%C3%91", "%C3%9C", "%25")
    letras = Array(" ", "-", ".", "(", ")", "&", "+", ",", "_", _
                   "á", "é", "í", "ó", "ú", "ñ", "ü", _
                   "Á", "É", "Í", "Ó", "Ú", "Ñ", "Ü", "%")
    res = texto
    For i = LBound(codigos) To UBound(codigos)
        res = Replace(res, codigos(i), letras(i), 1, -1, vbTextCompare)
    Next i
    DecodificarUrl = res
End Function


