Attribute VB_Name = "Mantenimiento"
Option Explicit
Private Const APP_REG_NAME As String = "ShiftOps_Suite"
Private Const SEC_EQUIPO As String = "ConfigEquipo"
Private Const SEC_LOG As String = "HistorialAutosave"
Private Const NS_CONFIG_LIBRO As String = "urn:shiftops:config:v1"
Private Const CLAVE_HOJA_PLANTILLA As String = "DEMO_ROUTES_KEY"
Private Const PROP_PERFIL_ACTUAL As String = "ShiftOps_OperatorActual"
Private Const PROP_PERFIL_FORZADO As String = "ShiftOps_OperatorForzado"
Private Const PROP_CICLO_FORZADO As String = "ShiftOps_TurnoForzado"
Private Const MAX_LOG_AUTOSAVE As Long = 15
Private Const CELDA_NOMBRE_1 As String = "W15"
Private Const CELDA_NOMBRE_2 As String = "W16"
Private Const CELDA_NOMBRE_3 As String = "W17"
Private Const CELDA_NOMBRE_4 As String = "W18"
Private Const CELDA_RUTA_1 As String = "J15"
Private Const CELDA_RUTA_2 As String = "J16"
Private Const CELDA_RUTA_3 As String = "J17"
Private Const CELDA_RUTA_4 As String = "J18"
Public Const DEF_MAX_RUTA As Long = 215
Public Const DEF_CREAR_SUBCARPETA As Boolean = True
Public Const DEF_VERIFICAR_GUARDADO As Boolean = True
Public Const DEF_FILA_CORTE_LIMPIEZA As Long = 15
Public Const DEF_ALTO_IMG_12_CM As Double = 4.17
Public Const DEF_ANCHO_IMG_12_CM As Double = 6.52
Public Const DEF_ALTO_IMG_4_CM As Double = 2.085
Public Const DEF_ANCHO_IMG_4_CM As Double = 3.26
Public Const DEF_CTRL_V_ACTIVO As Boolean = True
Public Const DEF_ICONOS_DUOTONE As Boolean = True
Public Const DEF_IMG_SEGUIR_FILA As Boolean = True
Public Const DEF_MODO_EXTENDIDO As Boolean = False
Public Const DEF_EXIGIR_AUTOSAVE_LIMPIAR As Boolean = True
Public Function ObtenerModoExtendidoLibro() As Boolean
    Dim rawVal As String
    rawVal = Trim$(LeerXmlConfig("ModoExtendido", IIf(DEF_MODO_EXTENDIDO, "1", "0")))
    ObtenerModoExtendidoLibro = (StrComp(rawVal, "1", vbTextCompare) = 0 Or StrComp(rawVal, "True", vbTextCompare) = 0)
End Function
Public Sub GuardarModoExtendidoLibro(ByVal activo As Boolean)
    EscribirXmlConfig "ModoExtendido", IIf(activo, "1", "0")
End Sub
Public Function ObtenerExigirAutosaveLimpiarLibro() As Boolean
    Dim rawVal As String
    rawVal = Trim$(LeerXmlConfig("ExigirAutosaveLimpiar", IIf(DEF_EXIGIR_AUTOSAVE_LIMPIAR, "1", "0")))
    ObtenerExigirAutosaveLimpiarLibro = (StrComp(rawVal, "1", vbTextCompare) = 0 Or StrComp(rawVal, "True", vbTextCompare) = 0)
End Function
Public Sub GuardarExigirAutosaveLimpiarLibro(ByVal exigir As Boolean)
    EscribirXmlConfig "ExigirAutosaveLimpiar", IIf(exigir, "1", "0")
End Sub
Public Sub AbrirMenuMantenimiento()
Attribute AbrirMenuMantenimiento.VB_ProcData.VB_Invoke_Func = "P\n14"
    frmPanelControl.Show
End Sub
Public Function ValidarClaveAvanzada(ByVal claveIngresada As String) As Boolean
    Dim hashGuardado As String
    hashGuardado = Trim$(LeerXmlConfig("HashClaveAdmin", ""))
    If Len(hashGuardado) = 0 Then Exit Function
    ValidarClaveAvanzada = (StrComp(HashClaveAdmin(Trim$(claveIngresada)), hashGuardado, vbBinaryCompare) = 0)
End Function
Public Sub DefinirClaveRecuperacion(Optional ByVal desdeVba As Boolean = True)
    Dim claveNueva As String
    Dim claveConf As String
    If Len(Trim$(LeerXmlConfig("HashClaveRecup", ""))) > 0 Then
        frmDialogoEstado.LanzarMensaje "¡BLOQUEADO!", "LA CLAVE DE RECUPERACIÓN YA ESTÁ DEFINIDA. USA CambiarClaveRecuperacion CON LA CLAVE ACTUAL.", True
        Exit Sub
    End If
    claveNueva = Trim$(InputBox("Define la clave de recuperación (mínimo 4 caracteres):", "Configurar clave de recuperación"))
    If Len(claveNueva) = 0 Then Exit Sub
    If Len(claveNueva) < 4 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LA CLAVE DEBE TENER AL MENOS 4 CARACTERES", True
        Exit Sub
    End If
    claveConf = Trim$(InputBox("Confirma la clave de recuperación:", "Configurar clave de recuperación"))
    If StrComp(claveNueva, claveConf, vbBinaryCompare) <> 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LAS CLAVES NO COINCIDEN", True
        Exit Sub
    End If
    EscribirXmlConfig "HashClaveRecup", CalcularHashRecuperacion(claveNueva)
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "CLAVE DE RECUPERACIÓN CIFRADA Y GUARDADA. GUARDA EL LIBRO (CTRL + S).", False
End Sub
Public Sub CambiarClaveRecuperacion(Optional ByVal desdeVba As Boolean = True)
    Dim claveActual As String
    Dim claveNueva As String
    Dim claveConf As String
    Dim autorizado As Boolean
    If Len(Trim$(LeerXmlConfig("HashClaveRecup", ""))) = 0 Then
        frmDialogoEstado.LanzarMensaje "¡AVISO!", "PRIMERO EJECUTA DefinirClaveRecuperacion", True
        Exit Sub
    End If
    claveActual = InputBox("Ingresa la clave de recuperación ACTUAL o la contraseña de Modo Admin:", "Cambiar clave de recuperación")
    If Len(claveActual) = 0 Then Exit Sub
    autorizado = ValidarClaveRecuperacion(claveActual)
    If Not autorizado Then autorizado = ValidarClaveAvanzada(claveActual)
    If Not autorizado Then
        frmDialogoEstado.LanzarMensaje "¡ACCESO DENEGADO!", "LA CLAVE NO COINCIDE CON LA DE RECUPERACIÓN NI CON LA DE MODO ADMIN", True
        Exit Sub
    End If
    claveNueva = Trim$(InputBox("Ingresa la NUEVA clave de recuperación (mínimo 4 caracteres):", "Cambiar clave de recuperación"))
    If Len(claveNueva) = 0 Then Exit Sub
    If Len(claveNueva) < 4 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LA CLAVE DEBE TENER AL MENOS 4 CARACTERES", True
        Exit Sub
    End If
    claveConf = Trim$(InputBox("Confirma la NUEVA clave de recuperación:", "Cambiar clave de recuperación"))
    If StrComp(claveNueva, claveConf, vbBinaryCompare) <> 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LAS CLAVES NO COINCIDEN", True
        Exit Sub
    End If
    EscribirXmlConfig "HashClaveRecup", CalcularHashRecuperacion(claveNueva)
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "CLAVE DE RECUPERACIÓN ACTUALIZADA. GUARDA EL LIBRO (CTRL + S).", False
End Sub
Public Sub RestablecerClaveAdminConMaestra(Optional ByVal desdeVba As Boolean = True)
    Dim claveMaestra As String
    Dim claveNueva As String
    Dim claveConf As String
    If Len(Trim$(LeerXmlConfig("HashClaveRecup", ""))) = 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO HAY CLAVE DE RECUPERACIÓN CONFIGURADA EN EL LIBRO", True
        Exit Sub
    End If
    claveMaestra = InputBox("Ingresa la clave de recuperación para restablecer Modo Admin:", "Recuperar Modo Admin")
    If Len(claveMaestra) = 0 Then Exit Sub
    If Not ValidarClaveRecuperacion(claveMaestra) Then
        frmDialogoEstado.LanzarMensaje "¡ACCESO DENEGADO!", "LA CLAVE DE RECUPERACIÓN ES INCORRECTA", True
        Exit Sub
    End If
    claveNueva = Trim$(InputBox("Ingresa la nueva contraseña de Modo Admin (mínimo 4 caracteres):", "Recuperar Modo Admin"))
    If Len(claveNueva) = 0 Then Exit Sub
    If Len(claveNueva) < 4 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LA CONTRASEÑA DEBE TENER AL MENOS 4 CARACTERES", True
        Exit Sub
    End If
    claveConf = Trim$(InputBox("Confirma la nueva contraseña de Modo Admin:", "Recuperar Modo Admin"))
    If StrComp(claveNueva, claveConf, vbBinaryCompare) <> 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LAS CONTRASEÑAS NO COINCIDEN", True
        Exit Sub
    End If
    EscribirXmlConfig "HashClaveAdmin", HashClaveAdmin(claveNueva)
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "CONTRASEÑA DE MODO ADMIN RESTABLECIDA. GUARDA EL LIBRO (CTRL + S).", False
End Sub
Public Sub CambiarClaveAdmin()
    Dim claveActual As String
    Dim claveNueva As String
    Dim claveConf As String
    claveActual = InputBox("Ingresa la contraseña actual de Modo Admin:", "Cambiar contraseña")
    If Len(claveActual) = 0 Then Exit Sub
    If Not ValidarClaveAvanzada(claveActual) Then
        frmDialogoEstado.LanzarMensaje "¡ACCESO DENEGADO!", "LA CONTRASEÑA ACTUAL ES INCORRECTA", True
        Exit Sub
    End If
    claveNueva = Trim$(InputBox("Ingresa la nueva contraseña (mínimo 4 caracteres):", "Cambiar contraseña"))
    If Len(claveNueva) = 0 Then Exit Sub
    If Len(claveNueva) < 4 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LA CONTRASEÑA DEBE TENER AL MENOS 4 CARACTERES", True
        Exit Sub
    End If
    claveConf = Trim$(InputBox("Confirma la nueva contraseña:", "Cambiar contraseña"))
    If StrComp(claveNueva, claveConf, vbBinaryCompare) <> 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LAS CONTRASEÑAS NO COINCIDEN", True
        Exit Sub
    End If
    EscribirXmlConfig "HashClaveAdmin", HashClaveAdmin(claveNueva)
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "CONTRASEÑA DE MODO ADMIN ACTUALIZADA EN EL LIBRO", False
End Sub
Public Function NormalizarRutaLocal(ByVal ruta As String) As String
    Dim r As String
    r = Replace(ruta, vbCr, "")
    r = Replace(r, vbLf, "")
    r = Replace(r, vbTab, "")
    r = Trim$(r)
    Do While Len(r) > 0 And Left$(r, 1) = """"
        r = Trim$(Mid$(r, 2))
    Loop
    Do While Len(r) > 0 And Right$(r, 1) = """"
        r = Trim$(Left$(r, Len(r) - 1))
    Loop
    If LCase$(Left$(r, 7)) <> "http://" And LCase$(Left$(r, 8)) <> "https://" Then
        r = Replace(r, "/", "\")
        Do While Len(r) > 3 And Right$(r, 1) = "\"
            r = Left$(r, Len(r) - 1)
        Loop
    End If
    NormalizarRutaLocal = r
End Function
Public Function ExisteCarpetaLocal(ByVal ruta As String) As Boolean
    Dim r As String
    Dim fso As Object
    Dim atr As Long
    r = NormalizarRutaLocal(ruta)
    If Len(r) = 0 Then Exit Function
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then
        ExisteCarpetaLocal = fso.FolderExists(r)
    Else
        atr = GetAttr(r)
        If Err.Number = 0 Then ExisteCarpetaLocal = ((atr And vbDirectory) = vbDirectory)
    End If
    Err.Clear
    On Error GoTo 0
End Function
Public Function ObtenerNombrePerfil(ByVal indice As Long) As String
    Dim ws As Worksheet
    Dim celdaNombre As String
    Dim celdaRuta As String
    Dim nombre As String
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    Select Case indice
        Case 1
            celdaNombre = CELDA_NOMBRE_1
            celdaRuta = CELDA_RUTA_1
        Case 2
            celdaNombre = CELDA_NOMBRE_2
            celdaRuta = CELDA_RUTA_2
        Case 3
            celdaNombre = CELDA_NOMBRE_3
            celdaRuta = CELDA_RUTA_3
        Case 4
            celdaNombre = CELDA_NOMBRE_4
            celdaRuta = CELDA_RUTA_4
        Case Else
            Exit Function
    End Select
    If Len(celdaNombre) > 0 Then
        nombre = Trim$(CStr(ws.Range(celdaNombre).Value))
    End If
    If Len(nombre) = 0 And Len(celdaRuta) > 0 Then
        nombre = Trim$(CStr(ws.Range(celdaRuta).Value))
    End If
    ObtenerNombrePerfil = nombre
End Function
Public Function ObtenerRutaPrincipalPerfil(ByVal nombrePerfil As String) As String
    Dim ws As Worksheet
    Dim claveObj As String
    Dim i As Long
    Dim kNom As String
    Dim celdaRuta As String
    claveObj = ResolverClavePerfil(nombrePerfil)
    If Len(claveObj) = 0 Then Exit Function
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    For i = 1 To 4
        kNom = ClaveRegistroPerfil(ObtenerNombrePerfil(i))
        If Len(kNom) > 0 And StrComp(claveObj, kNom, vbBinaryCompare) = 0 Then
            Select Case i
                Case 1: celdaRuta = CELDA_RUTA_1
                Case 2: celdaRuta = CELDA_RUTA_2
                Case 3: celdaRuta = CELDA_RUTA_3
                Case 4: celdaRuta = CELDA_RUTA_4
            End Select
            ObtenerRutaPrincipalPerfil = NormalizarRutaLocal(CStr(ws.Range(celdaRuta).Value))
            Exit Function
        End If
    Next i
End Function
Public Function ObtenerRespaldoPerfil(ByVal nombrePerfil As String) As String
    Dim clave As String
    clave = ResolverClavePerfil(nombrePerfil)
    If Len(clave) = 0 Then Exit Function
    ObtenerRespaldoPerfil = NormalizarRutaLocal(GetSetting(APP_REG_NAME, SEC_EQUIPO, "Respaldo_" & clave, ""))
End Function
Public Sub GuardarRespaldoPerfil(ByVal nombrePerfil As String, ByVal ruta As String)
    Dim clave As String
    clave = ResolverClavePerfil(nombrePerfil)
    If Len(clave) = 0 Then Exit Sub
    SaveSetting APP_REG_NAME, SEC_EQUIPO, "Respaldo_" & clave, NormalizarRutaLocal(ruta)
End Sub
Public Function ObtenerCtrlVActivoEquipo() As Boolean
    Dim rawVal As String
    rawVal = Trim$(GetSetting(APP_REG_NAME, SEC_EQUIPO, "CtrlVActivo", IIf(DEF_CTRL_V_ACTIVO, "1", "0")))
    ObtenerCtrlVActivoEquipo = (StrComp(rawVal, "1", vbTextCompare) = 0 Or StrComp(rawVal, "True", vbTextCompare) = 0)
End Function
Public Sub GuardarCtrlVActivoEquipo(ByVal activo As Boolean)
    SaveSetting APP_REG_NAME, SEC_EQUIPO, "CtrlVActivo", IIf(activo, "1", "0")
    On Error Resume Next
    If activo Then
        ActivarCtrlVPersonalizado
    Else
        RestaurarCtrlVNormal
    End If
    On Error GoTo 0
End Sub
Public Function ObtenerIconosDuotoneEquipo() As Boolean
    Dim rawVal As String
    rawVal = Trim$(GetSetting(APP_REG_NAME, SEC_EQUIPO, "IconosDuotone", IIf(DEF_ICONOS_DUOTONE, "1", "0")))
    ObtenerIconosDuotoneEquipo = (StrComp(rawVal, "1", vbTextCompare) = 0 Or StrComp(rawVal, "True", vbTextCompare) = 0)
End Function
Public Sub GuardarIconosDuotoneEquipo(ByVal activo As Boolean)
    SaveSetting APP_REG_NAME, SEC_EQUIPO, "IconosDuotone", IIf(activo, "1", "0")
    On Error Resume Next
    EstilosUI.ResetCacheIconos
    On Error GoTo 0
End Sub
Public Function ObtenerImgSeguirFilaLibro() As Boolean
    Dim rawVal As String
    rawVal = Trim$(LeerXmlConfig("ImgSeguirFila", IIf(DEF_IMG_SEGUIR_FILA, "1", "0")))
    ObtenerImgSeguirFilaLibro = (StrComp(rawVal, "1", vbTextCompare) = 0 Or StrComp(rawVal, "True", vbTextCompare) = 0)
End Function
Public Sub GuardarImgSeguirFilaLibro(ByVal seguir As Boolean)
    EscribirXmlConfig "ImgSeguirFila", IIf(seguir, "1", "0")
    AplicarAnclajeImagenesLibro
End Sub
Public Function EsPlantillaVisible() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    If Not ws Is Nothing Then EsPlantillaVisible = (ws.visible = xlSheetVisible)
    On Error GoTo 0
End Function
Public Sub EstablecerVisibilidadPlantilla(ByVal mostrar As Boolean)
    Dim wsPlantilla As Worksheet
    Dim wsAlterna As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set wsPlantilla = ThisWorkbook.Worksheets("Plantilla")
    On Error GoTo 0
    If wsPlantilla Is Nothing Then Exit Sub
    If mostrar Then
        On Error Resume Next
        wsPlantilla.visible = xlSheetVisible
        On Error GoTo 0
    Else
        For Each ws In ThisWorkbook.Worksheets
            If StrComp(ws.Name, "Plantilla", vbTextCompare) <> 0 And ws.visible = xlSheetVisible Then
                Set wsAlterna = ws
                If StrComp(ws.Name, "Formato", vbTextCompare) = 0 Then Exit For
            End If
        Next ws
        If wsAlterna Is Nothing Then Exit Sub
        On Error Resume Next
        If Not ActiveSheet Is Nothing Then
            If StrComp(ActiveSheet.Name, "Plantilla", vbTextCompare) = 0 Then wsAlterna.Activate
        End If
        ProtegerRutasPlantilla True
        wsPlantilla.visible = xlSheetHidden
        On Error GoTo 0
    End If
End Sub
Public Function EstanRutasPlantillaProtegidas() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    If Not ws Is Nothing Then EstanRutasPlantillaProtegidas = ws.ProtectContents
    On Error GoTo 0
End Function
Public Function ObtenerClaveHojaPlantilla() As String
    Dim enc As String
    Dim dec As String
    enc = Trim$(LeerXmlConfig("ClavePlantillaEnc", ""))
    If Len(enc) > 0 Then
        dec = DesobfuscarClavePlantilla(enc)
        If Len(dec) > 0 Then
            ObtenerClaveHojaPlantilla = dec
            Exit Function
        End If
    End If
    ObtenerClaveHojaPlantilla = CLAVE_HOJA_PLANTILLA
End Function
Public Sub ProtegerRutasPlantilla(Optional ByVal proteger As Boolean = True)
    Dim ws As Worksheet
    Dim claveAct As String
    Dim celda As Range
    Dim paso As String
    On Error GoTo ErrProt
    paso = "Buscar hoja Plantilla"
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    paso = "Leer clave"
    claveAct = ObtenerClaveHojaPlantilla()
    paso = "Desproteger hoja"
    If ws.ProtectContents Then
        ws.Unprotect Password:=claveAct
    End If
    If proteger Then
        paso = "Desbloquear celdas"
        ws.Cells.Locked = False
        paso = "Bloquear J15:J18"
        For Each celda In ws.Range("J15:J18")
            celda.MergeArea.Locked = True
        Next celda
        paso = "Bloquear W15:W18"
        For Each celda In ws.Range("W15:W18")
            celda.MergeArea.Locked = True
        Next celda
        Botones.ActualizarBotonBloqueoPlantilla "btnBloqueoRutas", True
        paso = "Proteger hoja"
        ws.Protect Password:=claveAct, DrawingObjects:=True, Contents:=True, Scenarios:=True, UserInterfaceOnly:=True, AllowFormattingCells:=True
    Else
        Botones.ActualizarBotonBloqueoPlantilla "btnBloqueoRutas", False
    End If
    Exit Sub
ErrProt:
    Botones.ActualizarBotonBloqueoPlantilla
    MsgBox "Falló en: " & paso & vbCrLf & "Error " & Err.Number & ": " & Err.Description, vbExclamation, "ProtegerRutasPlantilla"
End Sub
Public Sub CambiarClavePlantilla()
    Dim claveEsperada As String
    Dim claveNueva As String
    Dim claveConf As String
    Dim ws As Worksheet
    claveEsperada = ObtenerClaveHojaPlantilla()
    claveNueva = Trim$(InputBox("Contraseña actual de rutas: " & claveEsperada & vbCrLf & vbCrLf & "Ingresa la nueva contraseña (mínimo 4 caracteres):", "Clave Hoja Plantilla"))
    If Len(claveNueva) = 0 Then Exit Sub
    If Len(claveNueva) < 4 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LA CONTRASEÑA DEBE TENER AL MENOS 4 CARACTERES", True
        Exit Sub
    End If
    claveConf = Trim$(InputBox("Confirma la nueva contraseña de Plantilla:", "Clave Hoja Plantilla"))
    If StrComp(claveNueva, claveConf, vbBinaryCompare) <> 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "LAS CONTRASEÑAS NO COINCIDEN", True
        Exit Sub
    End If
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Plantilla")
    If Not ws Is Nothing Then ws.Unprotect Password:=claveEsperada
    On Error GoTo 0
    EscribirXmlConfig "ClavePlantillaEnc", ObfuscarClavePlantilla(claveNueva)
    ProtegerRutasPlantilla True
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "CONTRASEÑA DE RUTAS ACTUALIZADA: " & claveNueva, False
End Sub
Public Function ObtenerPerfilActualLibro() As String
    ObtenerPerfilActualLibro = LeerPropiedadLibro(PROP_PERFIL_ACTUAL)
End Function
Public Sub GuardarPerfilActualLibro(ByVal nombrePerfil As String)
    EscribirPropiedadLibro PROP_PERFIL_ACTUAL, Trim$(nombrePerfil)
End Sub
Public Function ObtenerPerfilForzadoLibro() As String
    ObtenerPerfilForzadoLibro = LeerPropiedadLibro(PROP_PERFIL_FORZADO)
End Function
Public Sub EstablecerPerfilForzadoLibro(ByVal nombrePerfil As String)
    Dim valLimpio As String
    valLimpio = Trim$(nombrePerfil)
    EscribirPropiedadLibro PROP_PERFIL_FORZADO, valLimpio
    If Len(valLimpio) > 0 Then
        EscribirPropiedadLibro PROP_PERFIL_ACTUAL, valLimpio
    End If
End Sub
Public Sub LimpiarPerfilForzadoLibro()
    EscribirPropiedadLibro PROP_PERFIL_FORZADO, ""
End Sub
Public Function ObtenerCicloForzadoLibro() As String
    ObtenerCicloForzadoLibro = LeerPropiedadLibro(PROP_CICLO_FORZADO)
End Function
Public Sub EstablecerCicloForzadoLibro(ByVal ciclo As String)
    Dim t As String
    t = Trim$(ciclo)
    If StrComp(t, "CicloA", vbTextCompare) = 0 Then
        t = "CicloA"
    ElseIf StrComp(t, "CicloB", vbTextCompare) = 0 Then
        t = "CicloB"
    Else
        t = ""
    End If
    EscribirPropiedadLibro PROP_CICLO_FORZADO, t
End Sub
Public Sub LimpiarCicloForzadoLibro()
    EscribirPropiedadLibro PROP_CICLO_FORZADO, ""
End Sub
Public Sub RegistrarEventoAutosave(ByVal perfilNuevo As String, ByVal estadoPrincipal As String, ByVal perfilAnterior As String, ByVal estadoRespaldo As String, Optional ByVal sobrescritura As String = "No", Optional ByVal detalleMotivo As String = "Guardado sin incidencias.")
    Dim entradas() As String
    Dim total As Long
    Dim i As Long
    Dim nuevaLinea As String
    Dim perfN As String
    Dim perfA As String
    Dim sobTxt As String
    Dim motTxt As String
    perfN = IIf(Len(Trim$(perfilNuevo)) > 0, LimpiarTextoLog(perfilNuevo), "N/D")
    perfA = IIf(Len(Trim$(perfilAnterior)) > 0, LimpiarTextoLog(perfilAnterior), "No detectado")
    sobTxt = LimpiarTextoLog(sobrescritura)
    If Len(sobTxt) = 0 Then sobTxt = "No"
    motTxt = LimpiarTextoLog(detalleMotivo)
    If Len(motTxt) = 0 Then motTxt = "Guardado sin incidencias."
    nuevaLinea = Format$(Now, "dd/mm/yy hh:nn") & " | Nvo: " & perfN & " (" & estadoPrincipal & ") | Resp: " & perfA & " (" & estadoRespaldo & ") | Sob: " & sobTxt & " | Mot: " & motTxt
    total = CLng(Val(GetSetting(APP_REG_NAME, SEC_LOG, "Total", "0")))
    If total < 0 Then total = 0
    If total > MAX_LOG_AUTOSAVE Then total = MAX_LOG_AUTOSAVE
    ReDim entradas(1 To MAX_LOG_AUTOSAVE)
    entradas(1) = nuevaLinea
    For i = 1 To total
        If i + 1 <= MAX_LOG_AUTOSAVE Then
            entradas(i + 1) = GetSetting(APP_REG_NAME, SEC_LOG, "Entry_" & Format$(i, "00"), "")
        End If
    Next i
    total = total + 1
    If total > MAX_LOG_AUTOSAVE Then total = MAX_LOG_AUTOSAVE
    On Error Resume Next
    SaveSetting APP_REG_NAME, SEC_LOG, "Total", CStr(total)
    For i = 1 To total
        SaveSetting APP_REG_NAME, SEC_LOG, "Entry_" & Format$(i, "00"), entradas(i)
    Next i
    On Error GoTo 0
End Sub
Public Function ObtenerUltimoEventoAutosave() As String
    Dim total As Long
    Dim txt As String
    total = CLng(Val(GetSetting(APP_REG_NAME, SEC_LOG, "Total", "0")))
    If total > 0 Then
        txt = Trim$(GetSetting(APP_REG_NAME, SEC_LOG, "Entry_01", ""))
    End If
    If Len(txt) > 0 Then
        ObtenerUltimoEventoAutosave = txt
    Else
        ObtenerUltimoEventoAutosave = "Sin registros"
    End If
End Function
Public Sub MostrarBitacoraAutosave()
    Dim total As Long
    Dim i As Long
    Dim linea As String
    Dim resumenCorto As String
    Dim detalleCompleto As String
    total = CLng(Val(GetSetting(APP_REG_NAME, SEC_LOG, "Total", "0")))
    If total <= 0 Then
        frmDialogoEstado.LanzarMensaje "HISTORIAL AUTOSAVE", "NO HAY GUARDADOS REGISTRADOS EN ESTE EQUIPO", False
        Exit Sub
    End If
    If total > MAX_LOG_AUTOSAVE Then total = MAX_LOG_AUTOSAVE
    Debug.Print String$(68, "-")
    Debug.Print "HISTORIAL AUTOSAVE (" & total & " REGISTROS)"
    For i = 1 To total
        linea = GetSetting(APP_REG_NAME, SEC_LOG, "Entry_" & Format$(i, "00"), "")
        If Len(linea) > 0 Then
            Debug.Print i & ". " & linea
            detalleCompleto = detalleCompleto & i & ". " & linea & vbCrLf
            If i <= 5 Then
                resumenCorto = resumenCorto & i & ". " & linea & vbLf
            End If
        End If
    Next i
    Debug.Print String$(68, "-")
    If Right$(resumenCorto, 1) = vbLf Then resumenCorto = Left$(resumenCorto, Len(resumenCorto) - 1)
    If frmDialogoConfirmar.Preguntar("HISTORIAL AUTOSAVE (" & total & ")", resumenCorto, "VER COMPLETA", "CERRAR", False) Then
        MsgBox "Últimos " & total & " guardados registrados en este equipo:" & vbCrLf & vbCrLf & detalleCompleto, vbInformation, "Historial Autosave"
    End If
End Sub
Public Sub LimpiarBitacoraAutosave()
    On Error Resume Next
    DeleteSetting APP_REG_NAME, SEC_LOG
    On Error GoTo 0
End Sub
Public Sub ConfirmarLimpiarBitacora()
    Dim total As Long
    total = CLng(Val(GetSetting(APP_REG_NAME, SEC_LOG, "Total", "0")))
    If total <= 0 Then
        frmDialogoEstado.LanzarMensaje "HISTORIAL AUTOSAVE", "LA HISTORIAL YA ESTÁ VACÍA", False
        Exit Sub
    End If
    If Not frmDialogoConfirmar.Preguntar("Limpiar historial", "¿Deseas eliminar los " & total & " registros del historial de Autosave en este equipo?", "SÍ, LIMPIAR", "CANCELAR", True) Then
        Exit Sub
    End If
    LimpiarBitacoraAutosave
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "HISTORIAL DE AUTOSAVE ELIMINADA", False
End Sub
Public Sub ExportarBitacoraAutosavePDF()
    Dim total As Long
    Dim rutaArchivo As Variant
    Dim rutaFinal As String
    Dim wsTemp As Worksheet
    Dim wsPrevia As Object
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    Dim i As Long
    Dim fila As Long
    Dim r As Long
    Dim linea As String
    Dim partes As Variant
    Dim txtFecha As String
    Dim txtNuevo As String
    Dim txtResp As String
    Dim txtSob As String
    Dim txtMotivo As String
    Dim detalleErr As String
    total = CLng(Val(GetSetting(APP_REG_NAME, SEC_LOG, "Total", "0")))
    If total <= 0 Then
        frmDialogoEstado.LanzarMensaje "HISTORIAL AUTOSAVE", "NO HAY REGISTROS PARA EXPORTAR A PDF", False
        Exit Sub
    End If
    If total > MAX_LOG_AUTOSAVE Then total = MAX_LOG_AUTOSAVE
    rutaArchivo = Application.GetSaveAsFilename( _
        InitialFileName:="Historial_Autosave_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".pdf", _
        FileFilter:="Archivos PDF (*.pdf), *.pdf", _
        Title:="Exportar historial de Autosave a PDF")
    If VarType(rutaArchivo) = vbBoolean Then Exit Sub
    rutaFinal = Trim$(CStr(rutaArchivo))
    If Len(rutaFinal) = 0 Then Exit Sub
    If LCase$(Right$(rutaFinal, 4)) <> ".pdf" Then rutaFinal = rutaFinal & ".pdf"
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    Set wsPrevia = ActiveSheet
    On Error GoTo ErrPDF
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Set wsTemp = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    With wsTemp
        .Cells.Font.Name = "Segoe UI"
        .Cells.Font.Size = 9
        .Range("A1:F2").Merge
        .Range("A1").Value = "SHIFTOPS — HISTORIAL DE AUTOGUARDADO"
        With .Range("A1:F2")
            .Interior.Color = RGB(30, 30, 34)
            .Font.Color = RGB(255, 255, 255)
            .Font.Bold = True
            .Font.Size = 14
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Weight = xlMedium
            .Borders(xlEdgeBottom).Color = RGB(235, 110, 65)
        End With
        .Rows(1).RowHeight = 20
        .Rows(2).RowHeight = 20
        .Range("A3:C3").Merge
        .Range("A3").Value = "Libro: " & ThisWorkbook.Name
        .Range("D3:F3").Merge
        .Range("D3").Value = "Exportado: " & Format$(Now, "dd/mm/yyyy hh:nn")
        .Range("A4:C4").Merge
        .Range("A4").Value = "Usuario / Equipo: " & Environ$("USERNAME") & " (" & Environ$("COMPUTERNAME") & ")"
        .Range("D4:F4").Merge
        .Range("D4").Value = "Total de registros: " & total
        With .Range("A3:F4")
            .Interior.Color = RGB(244, 243, 248)
            .Font.Color = RGB(55, 55, 65)
            .Font.Size = 9
            .VerticalAlignment = xlCenter
        End With
        .Rows(3).RowHeight = 18
        .Rows(4).RowHeight = 18
        .Rows(5).RowHeight = 8
        .Cells(6, 1).Value = "#"
        .Cells(6, 2).Value = "Fecha y Hora"
        .Cells(6, 3).Value = "Nuevo Documento (Principal)"
        .Cells(6, 4).Value = "Respaldo Anterior (Local)"
        .Cells(6, 5).Value = "¿Sobrescribió?"
        .Cells(6, 6).Value = "Motivo / Observación"
        With .Range("A6:F6")
            .Interior.Color = RGB(75, 42, 108)
            .Font.Color = RGB(255, 255, 255)
            .Font.Bold = True
            .Font.Size = 9.5
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        .Rows(6).RowHeight = 24
        fila = 7
        For i = 1 To total
            linea = GetSetting(APP_REG_NAME, SEC_LOG, "Entry_" & Format$(i, "00"), "")
            If Len(linea) > 0 Then
                partes = Split(linea, " | ")
                txtFecha = Trim$(CStr(partes(0)))
                If UBound(partes) >= 1 Then
                    txtNuevo = Trim$(Replace(CStr(partes(1)), "Nvo:", "", 1, 1, vbTextCompare))
                Else
                    txtNuevo = linea
                End If
                If UBound(partes) >= 2 Then
                    txtResp = Trim$(Replace(CStr(partes(2)), "Resp:", "", 1, 1, vbTextCompare))
                Else
                    txtResp = "-"
                End If
                If UBound(partes) >= 3 Then
                    txtSob = Trim$(Replace(CStr(partes(3)), "Sob:", "", 1, 1, vbTextCompare))
                Else
                    txtSob = "N/D"
                End If
                If UBound(partes) >= 4 Then
                    txtMotivo = Trim$(Replace(CStr(partes(4)), "Mot:", "", 1, 1, vbTextCompare))
                Else
                    txtMotivo = "Registro anterior (sin detalle)."
                End If
                .Cells(fila, 1).Value = i
                .Cells(fila, 2).Value = txtFecha
                .Cells(fila, 3).Value = txtNuevo
                .Cells(fila, 4).Value = txtResp
                .Cells(fila, 5).Value = txtSob
                .Cells(fila, 6).Value = txtMotivo
                If (i Mod 2) = 0 Then
                    .Range(.Cells(fila, 1), .Cells(fila, 6)).Interior.Color = RGB(247, 246, 250)
                Else
                    .Range(.Cells(fila, 1), .Cells(fila, 6)).Interior.Color = RGB(255, 255, 255)
                End If
                .Cells(fila, 1).HorizontalAlignment = xlCenter
                .Cells(fila, 2).HorizontalAlignment = xlCenter
                .Cells(fila, 5).HorizontalAlignment = xlCenter
                AplicarColorEstadoCelda .Cells(fila, 3), txtNuevo
                AplicarColorEstadoCelda .Cells(fila, 4), txtResp
                AplicarColorSobrescrituraCelda .Cells(fila, 5), txtSob
                AplicarColorMotivoCelda .Cells(fila, 6), txtNuevo, txtResp
                fila = fila + 1
            End If
        Next i
        .Columns("A").ColumnWidth = 5
        .Columns("B").ColumnWidth = 15
        .Columns("C").ColumnWidth = 24
        .Columns("D").ColumnWidth = 24
        .Columns("E").ColumnWidth = 18
        .Columns("F").ColumnWidth = 44
        With .Range(.Cells(6, 1), .Cells(fila - 1, 6))
            .VerticalAlignment = xlCenter
            .WrapText = True
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(205, 200, 215)
            .Borders.Weight = xlThin
        End With
        For r = 7 To fila - 1
            .Rows(r).AutoFit
            If .Rows(r).RowHeight < 22 Then
                .Rows(r).RowHeight = 22
            Else
                .Rows(r).RowHeight = .Rows(r).RowHeight + 6
            End If
        Next r
        With .PageSetup
            .PrintArea = "$A$1:$F$" & (fila - 1)
            .Orientation = xlLandscape
            .PaperSize = xlPaperLetter
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = False
            .CenterHorizontally = True
            .LeftMargin = Application.InchesToPoints(0.35)
            .RightMargin = Application.InchesToPoints(0.35)
            .TopMargin = Application.InchesToPoints(0.4)
            .BottomMargin = Application.InchesToPoints(0.4)
        End With
        .ExportAsFixedFormat Type:=xlTypePDF, Filename:=rutaFinal, Quality:=xlQualityStandard, _
                             IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    End With
    wsTemp.Delete
    Set wsTemp = Nothing
    If Not wsPrevia Is Nothing Then wsPrevia.Activate
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    If frmDialogoConfirmar.Preguntar("PDF EXPORTADO", "El historial se exportó correctamente (" & total & " registros):" & vbLf & rutaFinal, "ABRIR PDF", "CERRAR", False) Then
        On Error Resume Next
        ThisWorkbook.FollowHyperlink rutaFinal
        On Error GoTo 0
    End If
    Exit Sub
ErrPDF:
    detalleErr = Err.Description
    On Error Resume Next
    If Not wsTemp Is Nothing Then wsTemp.Delete
    If Not wsPrevia Is Nothing Then wsPrevia.Activate
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    On Error GoTo 0
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDO EXPORTAR LA HISTORIAL A PDF: " & detalleErr, True
End Sub
Public Sub ProbarRutasYPermisos()
    Dim i As Long
    Dim nom As String
    Dim rPri As String
    Dim rRes As String
    Dim rLocalSync As String
    Dim syncOk As Boolean
    Dim estPri As String
    Dim estRes As String
    Dim resumen As String
    Dim detalle As String
    Dim fso As Object
    Dim unidad As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    For i = 1 To 4
        nom = ObtenerNombrePerfil(i)
        If Len(nom) > 0 Then
            rPri = ObtenerRutaPrincipalPerfil(nom)
            rRes = ObtenerRespaldoPerfil(nom)
            If Len(rPri) = 0 Then
                estPri = "Sin configurar"
            ElseIf LCase$(Left$(rPri, 7)) = "http://" Or LCase$(Left$(rPri, 8)) = "https://" Then
                rLocalSync = ResolverUrlOneDriveLocal(rPri, syncOk)
                If syncOk And Len(rLocalSync) > 0 Then
                    If fso.FolderExists(rLocalSync) Then
                        estPri = IIf(ProbarEscrituraCarpeta(rLocalSync), "OneDrive Sync + Escritura OK", "OneDrive Sync (Sin permiso escritura)")
                    Else
                        estPri = "OneDrive Sync OK (Subcarpeta nueva)"
                    End If
                Else
                    estPri = "URL Nube (No sincronizada local)"
                End If
            Else
                If fso.FolderExists(rPri) Then
                    estPri = IIf(ProbarEscrituraCarpeta(rPri), "Local + Escritura OK", "Local (Sin permiso escritura)")
                Else
                    unidad = fso.GetDriveName(rPri)
                    If Len(unidad) > 0 And fso.DriveExists(unidad) Then
                        estPri = "Carpeta no existe (unidad OK)"
                    Else
                        estPri = "Unidad/red no disponible"
                    End If
                End If
            End If
            If Len(rRes) = 0 Then
                estRes = "Sin configurar"
            ElseIf LCase$(Left$(rRes, 7)) = "http://" Or LCase$(Left$(rRes, 8)) = "https://" Then
                estRes = "Inválida (debe ser local)"
            Else
                If fso.FolderExists(rRes) Then
                    estRes = IIf(ProbarEscrituraCarpeta(rRes), "Escritura OK", "Sin permiso escritura")
                Else
                    unidad = fso.GetDriveName(rRes)
                    If Len(unidad) > 0 And fso.DriveExists(unidad) Then
                        estRes = "Carpeta nueva (unidad OK)"
                    Else
                        estRes = "Unidad no disponible"
                    End If
                End If
            End If
            resumen = resumen & nom & ":" & vbLf & "  P: " & estPri & " | R: " & estRes & vbLf
            detalle = detalle & "=== " & nom & " ===" & vbCrLf & _
                      "Principal: " & estPri & vbCrLf & "  " & IIf(Len(rPri) > 0, rPri, "(vacía)") & vbCrLf & _
                      "Respaldo:  " & estRes & vbCrLf & "  " & IIf(Len(rRes) > 0, rRes, "(vacía)") & vbCrLf & vbCrLf
        End If
    Next i
    If Len(resumen) = 0 Then
        frmDialogoEstado.LanzarMensaje "PRUEBA DE RUTAS", "NO SE ENCONTRARON PERFILES EN PLANTILLA", True
        Exit Sub
    End If
    If Right$(resumen, 1) = vbLf Then resumen = Left$(resumen, Len(resumen) - 1)
    If frmDialogoConfirmar.Preguntar("PRUEBA DE RUTAS Y PERMISOS", resumen, "VER RUTAS", "CERRAR", False) Then
        MsgBox detalle, vbInformation, "Prueba de rutas y permisos"
    End If
End Sub
Public Sub ExportarPerfilConfiguracion()
    Dim rutaArchivo As Variant
    Dim rutaFinal As String
    Dim sb As String
    Dim i As Long
    Dim nom As String
    Dim stm As Object
    Dim detalleErr As String
    rutaArchivo = Application.GetSaveAsFilename( _
        InitialFileName:="Perfil_ShiftOps_" & Format$(Now, "yyyy-mm-dd") & ".txt", _
        FileFilter:="Perfiles de configuración (*.txt), *.txt", _
        Title:="Exportar perfil de configuración")
    If VarType(rutaArchivo) = vbBoolean Then Exit Sub
    rutaFinal = Trim$(CStr(rutaArchivo))
    If Len(rutaFinal) = 0 Then Exit Sub
    If LCase$(Right$(rutaFinal, 4)) <> ".txt" Then rutaFinal = rutaFinal & ".txt"
    sb = "[SHIFTOPS_PERFIL_v1]" & vbCrLf
    For i = 1 To 4
        nom = ObtenerNombrePerfil(i)
        If Len(nom) > 0 Then
            sb = sb & "Respaldo_" & i & "=" & ObtenerRespaldoPerfil(nom) & vbCrLf
        End If
    Next i
    sb = sb & "CtrlVActivo=" & IIf(ObtenerCtrlVActivoEquipo(), "1", "0") & vbCrLf
    sb = sb & "IconosDuotone=" & IIf(ObtenerIconosDuotoneEquipo(), "1", "0") & vbCrLf
    sb = sb & "MaxLongitudRuta=" & ObtenerMaxLongitudRutaLibro() & vbCrLf
    sb = sb & "CrearSubcarpetaReporte=" & IIf(ObtenerCrearSubcarpetaReporteLibro(), "1", "0") & vbCrLf
    sb = sb & "VerificarPostGuardado=" & IIf(ObtenerVerificarPostGuardadoLibro(), "1", "0") & vbCrLf
    sb = sb & "FilaCorteLimpieza=" & ObtenerFilaCorteLimpiezaLibro() & vbCrLf
    sb = sb & "ImgSeguirFila=" & IIf(ObtenerImgSeguirFilaLibro(), "1", "0") & vbCrLf
    sb = sb & "ModoExtendido=" & IIf(ObtenerModoExtendidoLibro(), "1", "0") & vbCrLf
    sb = sb & "AltoImg12Cm=" & Replace(CStr(ObtenerAltoImg12Cm()), ",", ".") & vbCrLf
    sb = sb & "AnchoImg12Cm=" & Replace(CStr(ObtenerAnchoImg12Cm()), ",", ".") & vbCrLf
    sb = sb & "AltoImg4Cm=" & Replace(CStr(ObtenerAltoImg4Cm()), ",", ".") & vbCrLf
    sb = sb & "AnchoImg4Cm=" & Replace(CStr(ObtenerAnchoImg4Cm()), ",", ".") & vbCrLf
    On Error GoTo ErrExp
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText sb, 0
    stm.SaveToFile rutaFinal, 2
    stm.Close
    Set stm = Nothing
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "PERFIL EXPORTADO CORRECTAMENTE", False
    Exit Sub
ErrExp:
    detalleErr = Err.Description
    On Error Resume Next
    If Not stm Is Nothing Then
        If stm.State <> 0 Then stm.Close
        Set stm = Nothing
    End If
    On Error GoTo 0
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDO EXPORTAR EL PERFIL: " & detalleErr, True
End Sub
Public Function ImportarPerfilConfiguracion() As Boolean
    Dim rutaArchivo As Variant
    Dim rutaFinal As String
    Dim stm As Object
    Dim contenido As String
    Dim lineas As Variant
    Dim i As Long
    Dim linea As String
    Dim posEq As Long
    Dim clave As String
    Dim valor As String
    Dim nom As String
    Dim aplicadas As Long
    Dim esValido As Boolean
    Dim detalleErr As String
    rutaArchivo = Application.GetOpenFilename( _
        FileFilter:="Perfiles de configuración (*.txt), *.txt", _
        Title:="Importar perfil de configuración")
    If VarType(rutaArchivo) = vbBoolean Then Exit Function
    rutaFinal = Trim$(CStr(rutaArchivo))
    If Len(rutaFinal) = 0 Then Exit Function
    On Error GoTo ErrImp
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile rutaFinal
    contenido = stm.ReadText(-1)
    stm.Close
    Set stm = Nothing
    If Left$(contenido, 1) = ChrW(&HFEFF) Then contenido = Mid$(contenido, 2)
    contenido = Replace(contenido, vbCrLf, vbLf)
    contenido = Replace(contenido, vbCr, vbLf)
    lineas = Split(contenido, vbLf)
    For i = LBound(lineas) To UBound(lineas)
        linea = Trim$(CStr(lineas(i)))
        If StrComp(linea, "[SHIFTOPS_PERFIL_v1]", vbTextCompare) = 0 Then
            esValido = True
        ElseIf Len(linea) > 0 Then
            posEq = InStr(1, linea, "=")
            If posEq > 1 Then
                clave = Trim$(Left$(linea, posEq - 1))
                valor = Trim$(Mid$(linea, posEq + 1))
                Select Case clave
                    Case "Respaldo_1", "Respaldo_2", "Respaldo_3", "Respaldo_4"
                        nom = ObtenerNombrePerfil(CLng(Right$(clave, 1)))
                        If Len(nom) > 0 Then
                            GuardarRespaldoPerfil nom, valor
                            aplicadas = aplicadas + 1
                        End If
                    Case "CtrlVActivo"
                        GuardarCtrlVActivoEquipo (valor = "1" Or StrComp(valor, "True", vbTextCompare) = 0)
                        aplicadas = aplicadas + 1
                    Case "IconosDuotone"
                        GuardarIconosDuotoneEquipo (valor = "1" Or StrComp(valor, "True", vbTextCompare) = 0)
                        aplicadas = aplicadas + 1
                    Case "MaxLongitudRuta"
                        GuardarMaxLongitudRutaLibro CLng(Val(valor))
                        aplicadas = aplicadas + 1
                    Case "CrearSubcarpetaReporte"
                        GuardarCrearSubcarpetaReporteLibro (valor = "1" Or StrComp(valor, "True", vbTextCompare) = 0)
                        aplicadas = aplicadas + 1
                    Case "VerificarPostGuardado"
                        GuardarVerificarPostGuardadoLibro (valor = "1" Or StrComp(valor, "True", vbTextCompare) = 0)
                        aplicadas = aplicadas + 1
                    Case "FilaCorteLimpieza"
                        GuardarFilaCorteLimpiezaLibro CLng(Val(valor))
                        aplicadas = aplicadas + 1
                    Case "ImgSeguirFila"
                        GuardarImgSeguirFilaLibro (valor = "1" Or StrComp(valor, "True", vbTextCompare) = 0)
                        aplicadas = aplicadas + 1
                    Case "ModoExtendido"
                        GuardarModoExtendidoLibro (valor = "1" Or StrComp(valor, "True", vbTextCompare) = 0)
                        aplicadas = aplicadas + 1
                    Case "AltoImg12Cm"
                        GuardarAltoImg12Cm CDbl(Val(Replace(valor, ",", ".")))
                        aplicadas = aplicadas + 1
                    Case "AnchoImg12Cm"
                        GuardarAnchoImg12Cm CDbl(Val(Replace(valor, ",", ".")))
                        aplicadas = aplicadas + 1
                    Case "AltoImg4Cm"
                        GuardarAltoImg4Cm CDbl(Val(Replace(valor, ",", ".")))
                        aplicadas = aplicadas + 1
                    Case "AnchoImg4Cm"
                        GuardarAnchoImg4Cm CDbl(Val(Replace(valor, ",", ".")))
                        aplicadas = aplicadas + 1
                End Select
            End If
        End If
    Next i
    If Not esValido Or aplicadas = 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "EL ARCHIVO NO ES UN PERFIL SHIFTOPS VÁLIDO", True
        Exit Function
    End If
    ImportarPerfilConfiguracion = True
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "PERFIL IMPORTADO (" & aplicadas & " AJUSTES APLICADOS)", False
    Exit Function
ErrImp:
    detalleErr = Err.Description
    On Error Resume Next
    If Not stm Is Nothing Then
        If stm.State <> 0 Then stm.Close
        Set stm = Nothing
    End If
    On Error GoTo 0
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDO IMPORTAR EL PERFIL: " & detalleErr, True
End Function
Public Sub ExportarDiagnosticoYBitacoraTXT()
    Dim rutaArchivo As Variant
    Dim rutaFinal As String
    Dim stm As Object
    Dim reporte As String
    Dim total As Long
    Dim i As Long
    Dim linea As String
    Dim detalleErr As String
    rutaArchivo = Application.GetSaveAsFilename( _
        InitialFileName:="Diagnostico_ShiftOps_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".txt", _
        FileFilter:="Archivos de texto (*.txt), *.txt", _
        Title:="Exportar diagnóstico e historial (UTF-8)")
    If VarType(rutaArchivo) = vbBoolean Then Exit Sub
    rutaFinal = Trim$(CStr(rutaArchivo))
    If Len(rutaFinal) = 0 Then Exit Sub
    If LCase$(Right$(rutaFinal, 4)) <> ".txt" Then rutaFinal = rutaFinal & ".txt"
    reporte = ConstruirReporteAuditoriaCompleto()
    reporte = reporte & vbCrLf & String$(64, "=") & vbCrLf & "HISTORIAL DE AUTOSAVE" & vbCrLf & String$(64, "=") & vbCrLf
    total = CLng(Val(GetSetting(APP_REG_NAME, SEC_LOG, "Total", "0")))
    If total <= 0 Then
        reporte = reporte & "(Sin guardados registrados en este equipo)" & vbCrLf
    Else
        If total > MAX_LOG_AUTOSAVE Then total = MAX_LOG_AUTOSAVE
        For i = 1 To total
            linea = GetSetting(APP_REG_NAME, SEC_LOG, "Entry_" & Format$(i, "00"), "")
            If Len(linea) > 0 Then reporte = reporte & i & ". " & linea & vbCrLf
        Next i
    End If
    On Error GoTo ErrExpAud
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText reporte, 0
    stm.SaveToFile rutaFinal, 2
    stm.Close
    Set stm = Nothing
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "DIAGNÓSTICO Y HISTORIAL EXPORTADOS CORRECTAMENTE", False
    Exit Sub
ErrExpAud:
    detalleErr = Err.Description
    On Error Resume Next
    If Not stm Is Nothing Then
        If stm.State <> 0 Then stm.Close
        Set stm = Nothing
    End If
    On Error GoTo 0
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDO EXPORTAR EL REPORTE: " & detalleErr, True
End Sub
Public Function ObtenerPlacementImagenes() As Long
    If ObtenerImgSeguirFilaLibro() Then
        ObtenerPlacementImagenes = xlMoveAndSize
    Else
        ObtenerPlacementImagenes = xlMove
    End If
End Function
Public Sub AplicarAnclajeImagenesLibro(Optional ByVal wsObjetivo As Worksheet = Nothing)
    Dim modo As Long
    Dim filaCorte As Long
    Dim wsFmt As Worksheet
    modo = ObtenerPlacementImagenes()
    filaCorte = ObtenerFilaCorteLimpiezaLibro()
    If Not wsObjetivo Is Nothing Then
        AplicarAnclajeEnHoja wsObjetivo, modo, filaCorte
        Exit Sub
    End If
    On Error Resume Next
    Set wsFmt = ThisWorkbook.Worksheets("Formato")
    On Error GoTo 0
    If Not wsFmt Is Nothing Then
        AplicarAnclajeEnHoja wsFmt, modo, filaCorte
    End If
    If Not ActiveSheet Is Nothing Then
        If TypeOf ActiveSheet Is Worksheet Then
            If ActiveSheet.Parent Is ThisWorkbook Then
                If StrComp(ActiveSheet.Name, "Plantilla", vbTextCompare) <> 0 Then
                    If wsFmt Is Nothing Then
                        AplicarAnclajeEnHoja ActiveSheet, modo, filaCorte
                    ElseIf StrComp(ActiveSheet.Name, wsFmt.Name, vbTextCompare) <> 0 Then
                        AplicarAnclajeEnHoja ActiveSheet, modo, filaCorte
                    End If
                End If
            End If
        End If
    End If
End Sub
Public Function ObtenerMaxLongitudRutaLibro() As Long
    Dim v As Long
    v = CLng(Val(LeerXmlConfig("MaxLongitudRuta", CStr(DEF_MAX_RUTA))))
    If v < 50 Then v = DEF_MAX_RUTA
    ObtenerMaxLongitudRutaLibro = v
End Function
Public Sub GuardarMaxLongitudRutaLibro(ByVal maxLen As Long)
    Dim v As Long
    v = maxLen
    If v < 50 Then v = DEF_MAX_RUTA
    EscribirXmlConfig "MaxLongitudRuta", CStr(v)
End Sub
Public Function ObtenerCrearSubcarpetaReporteLibro() As Boolean
    Dim rawVal As String
    rawVal = Trim$(LeerXmlConfig("CrearSubcarpetaReporte", IIf(DEF_CREAR_SUBCARPETA, "1", "0")))
    ObtenerCrearSubcarpetaReporteLibro = (StrComp(rawVal, "1", vbTextCompare) = 0 Or StrComp(rawVal, "True", vbTextCompare) = 0)
End Function
Public Sub GuardarCrearSubcarpetaReporteLibro(ByVal crear As Boolean)
    EscribirXmlConfig "CrearSubcarpetaReporte", IIf(crear, "1", "0")
End Sub
Public Function ObtenerVerificarPostGuardadoLibro() As Boolean
    Dim rawVal As String
    rawVal = Trim$(LeerXmlConfig("VerificarPostGuardado", IIf(DEF_VERIFICAR_GUARDADO, "1", "0")))
    ObtenerVerificarPostGuardadoLibro = (StrComp(rawVal, "1", vbTextCompare) = 0 Or StrComp(rawVal, "True", vbTextCompare) = 0)
End Function
Public Sub GuardarVerificarPostGuardadoLibro(ByVal verificar As Boolean)
    EscribirXmlConfig "VerificarPostGuardado", IIf(verificar, "1", "0")
End Sub
Public Function ObtenerFilaCorteLimpiezaLibro() As Long
    Dim f As Long
    f = CLng(Val(LeerXmlConfig("FilaCorteLimpieza", CStr(DEF_FILA_CORTE_LIMPIEZA))))
    If f < 14 Then f = DEF_FILA_CORTE_LIMPIEZA
    ObtenerFilaCorteLimpiezaLibro = f
End Function
Public Sub GuardarFilaCorteLimpiezaLibro(ByVal filaCorte As Long)
    Dim f As Long
    f = filaCorte
    If f < 14 Then f = DEF_FILA_CORTE_LIMPIEZA
    EscribirXmlConfig "FilaCorteLimpieza", CStr(f)
End Sub
Public Function ObtenerAltoImg12Cm() As Double
    Dim valCm As Double
    valCm = CDbl(Val(Replace(LeerXmlConfig("AltoImg12Cm", CStr(DEF_ALTO_IMG_12_CM)), ",", ".")))
    If valCm <= 0# Then
        ObtenerAltoImg12Cm = DEF_ALTO_IMG_12_CM
    Else
        ObtenerAltoImg12Cm = valCm
    End If
End Function
Public Sub GuardarAltoImg12Cm(ByVal cmVal As Double)
    Dim v As Double
    v = cmVal
    If v < 0# Then v = 0#
    EscribirXmlConfig "AltoImg12Cm", Replace(CStr(v), ",", ".")
End Sub
Public Function ObtenerAnchoImg12Cm() As Double
    Dim valCm As Double
    valCm = CDbl(Val(Replace(LeerXmlConfig("AnchoImg12Cm", CStr(DEF_ANCHO_IMG_12_CM)), ",", ".")))
    If valCm <= 0# Then
        ObtenerAnchoImg12Cm = DEF_ANCHO_IMG_12_CM
    Else
        ObtenerAnchoImg12Cm = valCm
    End If
End Function
Public Sub GuardarAnchoImg12Cm(ByVal cmVal As Double)
    Dim v As Double
    v = cmVal
    If v < 0# Then v = 0#
    EscribirXmlConfig "AnchoImg12Cm", Replace(CStr(v), ",", ".")
End Sub
Public Function ObtenerAltoImg4Cm() As Double
    Dim valCm As Double
    valCm = CDbl(Val(Replace(LeerXmlConfig("AltoImg4Cm", CStr(DEF_ALTO_IMG_4_CM)), ",", ".")))
    If valCm <= 0# Then
        ObtenerAltoImg4Cm = DEF_ALTO_IMG_4_CM
    Else
        ObtenerAltoImg4Cm = valCm
    End If
End Function
Public Sub GuardarAltoImg4Cm(ByVal cmVal As Double)
    Dim v As Double
    v = cmVal
    If v < 0# Then v = 0#
    EscribirXmlConfig "AltoImg4Cm", Replace(CStr(v), ",", ".")
End Sub
Public Function ObtenerAnchoImg4Cm() As Double
    Dim valCm As Double
    valCm = CDbl(Val(Replace(LeerXmlConfig("AnchoImg4Cm", CStr(DEF_ANCHO_IMG_4_CM)), ",", ".")))
    If valCm <= 0# Then
        ObtenerAnchoImg4Cm = DEF_ANCHO_IMG_4_CM
    Else
        ObtenerAnchoImg4Cm = valCm
    End If
End Function
Public Sub GuardarAnchoImg4Cm(ByVal cmVal As Double)
    Dim v As Double
    v = cmVal
    If v < 0# Then v = 0#
    EscribirXmlConfig "AnchoImg4Cm", Replace(CStr(v), ",", ".")
End Sub
Public Sub RepararEntorno()
    Dim ws As Worksheet
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error Resume Next
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.CutCopyMode = False
    Application.Calculation = xlCalculationAutomatic
    EstilosUI.ResetCacheUI
    LiberarMotorOrtografia
    Set ws = ThisWorkbook.Worksheets("Formato")
    If Not ws Is Nothing Then
        ws.Columns("N").Hidden = False
    End If
    AplicarAnclajeImagenesLibro
    If ObtenerCtrlVActivoEquipo() Then
        ActivarCtrlVPersonalizado
    Else
        RestaurarCtrlVNormal
    End If
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    On Error GoTo 0
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "ENTORNO, CACHÉ Y ATAJOS REPARADOS", False
End Sub
Public Sub LimpiarFormasResiduales()
    Dim ws As Worksheet
    Dim i As Long
    Dim shp As Shape
    Dim filaSup As Long
    Dim filaInf As Long
    Dim filaCentro As Long
    Dim filaCorte As Long
    Dim eliminadas As Long
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    If ActiveSheet Is Nothing Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO HAY UNA HOJA ACTIVA", True
        Exit Sub
    End If
    Set ws = ActiveSheet
    filaCorte = ObtenerFilaCorteLimpiezaLibro()
    If Not frmDialogoConfirmar.Preguntar("Limpiar formas", "¿Deseas eliminar las imágenes, formas y flechas no bloqueadas desde la fila " & filaCorte & " en la hoja '" & ws.Name & "'?", "SÍ, LIMPIAR", "CANCELAR", True) Then
        Exit Sub
    End If
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ManejoError
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    For i = ws.Shapes.Count To 1 Step -1
        Set shp = ws.Shapes(i)
        filaSup = 0
        On Error Resume Next
        filaSup = shp.TopLeftCell.Row
        filaInf = shp.BottomRightCell.Row
        On Error GoTo ManejoError
        If filaInf < filaSup Then filaInf = filaSup
        filaCentro = (filaSup + filaInf) \ 2
        If filaSup >= filaCorte Then
            If Not EsFilaMarcadaBloqueada(ws, filaCentro) And Not EsFilaMarcadaBloqueada(ws, filaSup) Then
                Select Case shp.Type
                    Case msoPicture, msoLinkedPicture
                        shp.Delete
                        eliminadas = eliminadas + 1
                    Case msoAutoShape
                        Select Case shp.AutoShapeType
                            Case msoShapeRectangle, msoShapeOval, msoShapeRightArrow, msoShapeLeftArrow, _
                                 msoShapeUpArrow, msoShapeDownArrow, msoShapeLeftRightArrow, msoShapeUpDownArrow
                                shp.Delete
                                eliminadas = eliminadas + 1
                        End Select
                    Case msoLine
                        If shp.Line.BeginArrowheadStyle <> msoArrowheadNone Or _
                           shp.Line.EndArrowheadStyle <> msoArrowheadNone Then
                            shp.Delete
                            eliminadas = eliminadas + 1
                        End If
                End Select
            End If
        End If
    Next i
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "FORMAS ELIMINADAS: " & eliminadas, False
    Exit Sub
ManejoError:
    On Error Resume Next
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    On Error GoTo 0
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDIERON LIMPIAR LAS FORMAS RESIDUALES", True
End Sub
Public Sub DiagnosticoRapido()
    Dim wsPlantilla As Worksheet
    Dim wsFormato As Worksheet
    Dim i As Long
    Dim nom As String
    Dim rPri As String
    Dim rRes As String
    Dim resumenMon As String
    Dim maxLen As Long
    Dim msg As String
    On Error Resume Next
    Set wsPlantilla = ThisWorkbook.Worksheets("Plantilla")
    Set wsFormato = ThisWorkbook.Worksheets("Formato")
    On Error GoTo 0
    maxLen = ObtenerMaxLongitudRutaLibro()
    For i = 1 To 4
        nom = ObtenerNombrePerfil(i)
        If Len(nom) > 0 Then
            rPri = ObtenerRutaPrincipalPerfil(nom)
            rRes = ObtenerRespaldoPerfil(nom)
            resumenMon = resumenMon & nom & ": P=" & IIf(Len(rPri) > 0, "OK", "No") & _
                         " | R=" & IIf(Len(rRes) > 0, IIf(ExisteCarpetaLocal(rRes), "OK", "Rev"), "No") & vbCrLf
        End If
    Next i
    msg = "Libro: " & ThisWorkbook.Name & vbCrLf & _
          "Formato: " & IIf(wsFormato Is Nothing, "NO", "OK") & " | Plantilla: " & IIf(wsPlantilla Is Nothing, "NO", "OK") & vbCrLf & _
          "Calc: " & IIf(Application.Calculation = xlCalculationAutomatic, "Auto", "Manual") & _
          " | Ctrl+V: " & IIf(ObtenerCtrlVActivoEquipo(), "Activo", "Pausado") & _
          " | Iconos: " & IIf(ObtenerIconosDuotoneEquipo(), "Duotone", "Sólido") & vbCrLf & _
          "Max ruta: " & maxLen & " | Corte: fila " & ObtenerFilaCorteLimpiezaLibro() & _
          " | Img/Fila: " & IIf(ObtenerImgSeguirFilaLibro(), "Sigue", "Fija") & vbCrLf & _
          resumenMon
    frmDialogoEstado.LanzarMensaje "DIAGNÓSTICO", msg, False
End Sub
Public Sub DiagnosticoAvanzado(Optional ByVal omitirClave As Boolean = False)
    Dim clave As String
    Dim comp As Object
    Dim cm As Object
    Dim ref As Object
    Dim totalComp As Long
    Dim compSinCodigo As Long
    Dim refsRotas As Long
    Dim totalLineas As Long
    Dim totalActivas As Long
    Dim totalVacias As Long
    Dim totalComentarios As Long
    Dim totalInactivas As Long
    Dim lineasComp As Long
    Dim activasComp As Long
    Dim vaciasComp As Long
    Dim comentariosComp As Long
    Dim inactivasComp As Long
    Dim i As Long
    Dim pad As Long
    Dim txt As String
    Dim detalle As String
    Dim resumen As String
    Dim arqBits As String
    Dim pesoArchivo As String
    Dim palabrasDic As Long
    Dim kbDic As Double
    Dim xmlCfgCount As Long
    Dim xmlDicCount As Long
    Dim totalFormasFmt As Long
    Dim totalImgsFmt As Long
    Dim imgsDesinc As Long
    Dim syncLibs As Long
    Dim maxBaseRuta As Long
    Dim perfilProp As String
    Dim perfilForz As String
    Dim perfilResumen As String
    Dim ultEvento As String
    If Not omitirClave Then
        clave = InputBox("Ingresa la contraseña de administrador:", "Advanced Diagnosis")
        If Len(clave) = 0 Then Exit Sub
        If Not ValidarClaveAvanzada(clave) Then
            frmDialogoEstado.LanzarMensaje "¡ACCESO DENEGADO!", "CONTRASEÑA INCORRECTA", True
            Exit Sub
        End If
    End If
    On Error GoTo ErrPermiso
    Set comp = ThisWorkbook.VBProject.VBComponents(1)
    On Error GoTo 0
    Debug.Print String$(68, "-")
    Debug.Print "COMPONENTE", , "TOTAL", "ACTIVAS", "INACTIVAS"
    Debug.Print String$(68, "-")
    For Each comp In ThisWorkbook.VBProject.VBComponents
        totalComp = totalComp + 1
        Set cm = comp.CodeModule
        lineasComp = cm.CountOfLines
        activasComp = 0
        vaciasComp = 0
        comentariosComp = 0
        For i = 1 To lineasComp
            txt = Trim$(cm.Lines(i, 1))
            If Len(txt) = 0 Then
                vaciasComp = vaciasComp + 1
            ElseIf Left$(txt, 1) = "'" Or UCase$(Left$(txt, 4)) = "REM " Then
                comentariosComp = comentariosComp + 1
            Else
                activasComp = activasComp + 1
            End If
        Next i
        inactivasComp = vaciasComp + comentariosComp
        If activasComp = 0 Then compSinCodigo = compSinCodigo + 1
        If lineasComp > 0 Then
            pad = 24 - Len(comp.Name)
            If pad < 1 Then pad = 1
            Debug.Print comp.Name & Space$(pad) & lineasComp & vbTab & activasComp & vbTab & inactivasComp
            detalle = detalle & comp.Name & ": " & lineasComp & " total | " & activasComp & " act. | " & inactivasComp & " inact." & vbCrLf
        End If
        totalLineas = totalLineas + lineasComp
        totalActivas = totalActivas + activasComp
        totalVacias = totalVacias + vaciasComp
        totalComentarios = totalComentarios + comentariosComp
    Next comp
    On Error Resume Next
    For Each ref In ThisWorkbook.VBProject.References
        If ref.IsBroken Then refsRotas = refsRotas + 1
    Next ref
    On Error GoTo 0
    totalInactivas = totalVacias + totalComentarios
    Debug.Print String$(68, "-")
    Debug.Print "TOTAL LIBRO:" & Space$(12) & totalLineas & vbTab & totalActivas & vbTab & totalInactivas
    #If Win64 Then
        arqBits = "64 bits"
    #Else
        arqBits = "32 bits"
    #End If
    pesoArchivo = ObtenerTamanoLibroTexto()
    ObtenerStatsXmlYDiccionario palabrasDic, kbDic, xmlCfgCount, xmlDicCount
    ObtenerStatsImagenesFormato totalFormasFmt, totalImgsFmt, imgsDesinc
    syncLibs = ContarBibliotecasOneDrive()
    maxBaseRuta = ObtenerMaxLenRutaBasePerfiles()
    perfilProp = ObtenerPerfilActualLibro()
    perfilForz = ObtenerPerfilForzadoLibro()
    If Len(perfilForz) > 0 Then
        perfilResumen = perfilForz & " (FORZADO)"
    ElseIf Len(perfilProp) > 0 Then
        perfilResumen = perfilProp
    Else
        perfilResumen = "No asignado"
    End If
    ultEvento = ObtenerUltimoEventoAutosave()
    resumen = "Código VBA: " & totalLineas & " líns (" & totalActivas & " act. | " & totalInactivas & " inact.: " & totalVacias & " vac., " & totalComentarios & " com.)" & vbLf & _
              "Módulos: " & totalComp & " (sin código: " & compSinCodigo & ") | Refs rotas: " & refsRotas & vbLf & _
              "Libro: " & pesoArchivo & " | Excel " & Application.Version & " (" & arqBits & ") | User: " & Environ$("USERNAME") & vbLf & _
              "Formato: " & totalFormasFmt & " formas | " & totalImgsFmt & " imgs (desinc.: " & imgsDesinc & ")" & vbLf & _
              "Diccionario: " & palabrasDic & " palabras (~" & Format$(kbDic, "0.0") & " KB) | XML (Cfg:" & xmlCfgCount & " Dic:" & xmlDicCount & ")" & vbLf & _
              "Plantilla: " & IIf(EsPlantillaVisible(), "Visible", "Oculta") & " | Modo Ext.: " & IIf(ObtenerModoExtendidoLibro(), "SÍ", "NO") & " | Mon. actual: " & perfilResumen & vbLf & _
              "OneDrive sync: " & syncLibs & " | Ruta base máx: " & maxBaseRuta & " car." & vbLf & _
              "Últ. Autosave: " & ultEvento
    If frmDialogoConfirmar.Preguntar("ADVANCED DIAGNOSIS", resumen, "VER MÓDULOS", "CERRAR", False) Then
        MsgBox "Total de líneas: " & totalLineas & vbCrLf & _
               "Activas: " & totalActivas & " | Inactivas: " & totalInactivas & _
               " (Vacías: " & totalVacias & ", Comentarios: " & totalComentarios & ")" & vbCrLf & _
               "Referencias rotas: " & refsRotas & " | Peso libro: " & pesoArchivo & vbCrLf & _
               "Diccionario: " & palabrasDic & " palabras (~" & Format$(kbDic, "0.0") & " KB)" & vbCrLf & _
               "Imágenes en Formato: " & totalImgsFmt & " (desincronizadas: " & imgsDesinc & ")" & vbCrLf & _
               "Plantilla: " & IIf(EsPlantillaVisible(), "Visible", "Oculta") & " | Modo Ext.: " & IIf(ObtenerModoExtendidoLibro(), "SÍ", "NO") & vbCrLf & _
               "Último Autosave: " & ultEvento & vbCrLf & vbCrLf & _
               "Detalle por componente:" & vbCrLf & detalle, vbInformation, "Advanced Diagnosis"
    End If
    Exit Sub
ErrPermiso:
    frmDialogoEstado.LanzarMensaje "PERMISO REQUERIDO", "Activa en Excel: Archivo > Opciones > Centro de confianza > Configuración de macros > Confiar en el acceso al modelo de objetos de proyectos de VBA.", True
End Sub
Public Sub RestablecerValoresFabrica()
    Dim claveMaestra As String
    Dim hashAdminActual As String
    Dim hashRecupActual As String
    Dim clavePlanActual As String
    If Len(Trim$(LeerXmlConfig("HashClaveRecup", ""))) = 0 Then
        frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO HAY CLAVE DE RECUPERACIÓN DEFINIDA EN EL LIBRO", True
        Exit Sub
    End If
    claveMaestra = InputBox("Ingresa la clave de recuperación para restablecer los valores de fábrica:", "Autorización requerida")
    If Len(claveMaestra) = 0 Then Exit Sub
    If Not ValidarClaveRecuperacion(claveMaestra) Then
        frmDialogoEstado.LanzarMensaje "¡ACCESO DENEGADO!", "CLAVE DE RECUPERACIÓN INCORRECTA", True
        Exit Sub
    End If
    If Not frmDialogoConfirmar.Preguntar("Restablecer valores", "¿Deseas restaurar los ajustes del libro y del equipo a su valor predeterminado? (Las contraseñas se conservarán)", "SÍ, RESTABLECER", "CANCELAR", True) Then
        Exit Sub
    End If
    hashAdminActual = Trim$(LeerXmlConfig("HashClaveAdmin", ""))
    hashRecupActual = Trim$(LeerXmlConfig("HashClaveRecup", ""))
    clavePlanActual = Trim$(LeerXmlConfig("ClavePlantillaEnc", ""))
    On Error Resume Next
    DeleteSetting APP_REG_NAME, SEC_EQUIPO
    EliminarXmlConfig
    LimpiarPerfilForzadoLibro
    LimpiarCicloForzadoLibro
    On Error GoTo 0
    If Len(hashAdminActual) > 0 Then EscribirXmlConfig "HashClaveAdmin", hashAdminActual
    If Len(hashRecupActual) > 0 Then EscribirXmlConfig "HashClaveRecup", hashRecupActual
    If Len(clavePlanActual) > 0 Then EscribirXmlConfig "ClavePlantillaEnc", clavePlanActual
    GuardarCtrlVActivoEquipo DEF_CTRL_V_ACTIVO
    GuardarIconosDuotoneEquipo DEF_ICONOS_DUOTONE
    AplicarAnclajeImagenesLibro
    frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "VALORES DE FÁBRICA RESTABLECIDOS", False
End Sub
Public Sub ContarLineasDelProyecto()
    DiagnosticoAvanzado False
End Sub
Private Function ConstruirReporteAuditoriaCompleto() As String
    Dim sb As String
    Dim comp As Object
    Dim cm As Object
    Dim ref As Object
    Dim totalComp As Long
    Dim compSinCodigo As Long
    Dim refsRotas As Long
    Dim totalLineas As Long
    Dim totalActivas As Long
    Dim totalVacias As Long
    Dim totalComentarios As Long
    Dim lineasComp As Long
    Dim activasComp As Long
    Dim vaciasComp As Long
    Dim comentariosComp As Long
    Dim i As Long
    Dim txt As String
    Dim detalleMod As String
    Dim arqBits As String
    Dim palabrasDic As Long
    Dim kbDic As Double
    Dim xmlCfgCount As Long
    Dim xmlDicCount As Long
    Dim totalFormasFmt As Long
    Dim totalImgsFmt As Long
    Dim imgsDesinc As Long
    Dim accesoVbaOk As Boolean
    #If Win64 Then
        arqBits = "64 bits"
    #Else
        arqBits = "32 bits"
    #End If
    ObtenerStatsXmlYDiccionario palabrasDic, kbDic, xmlCfgCount, xmlDicCount
    ObtenerStatsImagenesFormato totalFormasFmt, totalImgsFmt, imgsDesinc
    On Error Resume Next
    Set comp = ThisWorkbook.VBProject.VBComponents(1)
    accesoVbaOk = (Err.Number = 0 And Not comp Is Nothing)
    Err.Clear
    If accesoVbaOk Then
        For Each comp In ThisWorkbook.VBProject.VBComponents
            totalComp = totalComp + 1
            Set cm = comp.CodeModule
            lineasComp = cm.CountOfLines
            activasComp = 0
            vaciasComp = 0
            comentariosComp = 0
            For i = 1 To lineasComp
                txt = Trim$(cm.Lines(i, 1))
                If Len(txt) = 0 Then
                    vaciasComp = vaciasComp + 1
                ElseIf Left$(txt, 1) = "'" Or UCase$(Left$(txt, 4)) = "REM " Then
                    comentariosComp = comentariosComp + 1
                Else
                    activasComp = activasComp + 1
                End If
            Next i
            If activasComp = 0 Then compSinCodigo = compSinCodigo + 1
            If lineasComp > 0 Then
                detalleMod = detalleMod & "  - " & comp.Name & ": " & lineasComp & " total | " & activasComp & " activas | " & (vaciasComp + comentariosComp) & " inactivas" & vbCrLf
            End If
            totalLineas = totalLineas + lineasComp
            totalActivas = totalActivas + activasComp
            totalVacias = totalVacias + vaciasComp
            totalComentarios = totalComentarios + comentariosComp
        Next comp
        For Each ref In ThisWorkbook.VBProject.References
            If ref.IsBroken Then refsRotas = refsRotas + 1
        Next ref
    End If
    On Error GoTo 0
    sb = String$(64, "=") & vbCrLf & "SHIFTOPS — REPORTE DE DIAGNÓSTICO AVANZADO" & vbCrLf & String$(64, "=") & vbCrLf
    sb = sb & "Fecha: " & Format$(Now, "dd/mm/yyyy hh:nn:ss") & vbCrLf
    sb = sb & "Libro: " & ThisWorkbook.Name & " (" & ObtenerTamanoLibroTexto() & ")" & vbCrLf
    sb = sb & "Ruta: " & ThisWorkbook.FullName & vbCrLf
    sb = sb & "Excel: " & Application.Version & " (" & arqBits & ") | Usuario: " & Environ$("USERNAME") & " | Equipo: " & Environ$("COMPUTERNAME") & vbCrLf
    sb = sb & "Formato: " & totalFormasFmt & " formas | " & totalImgsFmt & " imágenes (desincronizadas: " & imgsDesinc & ")" & vbCrLf
    sb = sb & "Diccionario: " & palabrasDic & " palabras (~" & Format$(kbDic, "0.0") & " KB) | XML Cfg=" & xmlCfgCount & " Dic=" & xmlDicCount & vbCrLf
    sb = sb & "Plantilla: " & IIf(EsPlantillaVisible(), "Visible", "Oculta") & " | Modo Ext.: " & IIf(ObtenerModoExtendidoLibro(), "SÍ", "NO") & " | OneDrive Sync: " & ContarBibliotecasOneDrive() & vbCrLf
    sb = sb & "Ruta base máxima: " & ObtenerMaxLenRutaBasePerfiles() & " car. | Tope config: " & ObtenerMaxLongitudRutaLibro() & " car." & vbCrLf
    sb = sb & "Eventos: " & IIf(Application.EnableEvents, "ON", "OFF") & " | Alertas: " & IIf(Application.DisplayAlerts, "ON", "OFF") & " | Cálculo: " & IIf(Application.Calculation = xlCalculationAutomatic, "Automático", "Manual") & vbCrLf
    If accesoVbaOk Then
        sb = sb & vbCrLf & "CÓDIGO VBA:" & vbCrLf
        sb = sb & "Componentes: " & totalComp & " (sin código: " & compSinCodigo & ") | Referencias rotas: " & refsRotas & vbCrLf
        sb = sb & "Líneas totales: " & totalLineas & " | Activas: " & totalActivas & " | Inactivas: " & (totalVacias + totalComentarios) & " (Vacías: " & totalVacias & ", Comentarios: " & totalComentarios & ")" & vbCrLf
        sb = sb & detalleMod
    Else
        sb = sb & vbCrLf & "CÓDIGO VBA: Acceso al modelo de objetos de VBA no habilitado." & vbCrLf
    End If
    ConstruirReporteAuditoriaCompleto = sb
End Function
Private Sub AplicarColorEstadoCelda(ByVal celda As Range, ByVal texto As String)
    If InStr(1, texto, "(Error)", vbTextCompare) > 0 Then
        celda.Font.Color = RGB(185, 40, 40)
        celda.Font.Bold = True
    ElseIf InStr(1, texto, "(OK)", vbTextCompare) > 0 Then
        celda.Font.Color = RGB(28, 125, 65)
        celda.Font.Bold = True
    ElseIf InStr(1, texto, "(Omitido)", vbTextCompare) > 0 Then
        celda.Font.Color = RGB(165, 110, 20)
    Else
        celda.Font.Color = RGB(75, 75, 85)
    End If
End Sub
Private Function LimpiarTextoLog(ByVal texto As String) As String
    Dim s As String
    s = Replace(texto, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, " | ", " / ")
    s = Replace(s, "|", "/")
    LimpiarTextoLog = Trim$(s)
End Function
Private Sub AplicarColorSobrescrituraCelda(ByVal celda As Range, ByVal texto As String)
    If InStr(1, texto, "Sí", vbTextCompare) > 0 Then
        celda.Font.Color = RGB(185, 95, 15)
        celda.Font.Bold = True
    ElseIf InStr(1, texto, "Posible", vbTextCompare) > 0 Then
        celda.Font.Color = RGB(165, 110, 20)
    Else
        celda.Font.Color = RGB(75, 75, 85)
    End If
End Sub
Private Sub AplicarColorMotivoCelda(ByVal celda As Range, ByVal txtNuevo As String, ByVal txtResp As String)
    If InStr(1, txtNuevo, "(Error)", vbTextCompare) > 0 Or InStr(1, txtResp, "(Error)", vbTextCompare) > 0 Then
        celda.Font.Color = RGB(165, 35, 35)
    ElseIf InStr(1, txtNuevo, "(Omitido)", vbTextCompare) > 0 Or InStr(1, txtResp, "(Omitido)", vbTextCompare) > 0 Or _
           InStr(1, txtNuevo, "(Sin ", vbTextCompare) > 0 Or InStr(1, txtResp, "(Sin ", vbTextCompare) > 0 Then
        celda.Font.Color = RGB(155, 95, 15)
    Else
        celda.Font.Color = RGB(65, 65, 75)
    End If
End Sub
Private Function ProbarEscrituraCarpeta(ByVal rutaCarpeta As String) As Boolean
    Dim rutaPrueba As String
    Dim fn As Integer
    rutaPrueba = NormalizarRutaLocal(rutaCarpeta) & "\~shiftops_perm_" & Format$(Now, "yyyymmddhhnnss") & ".tmp"
    On Error GoTo SinPermiso
    fn = FreeFile
    Open rutaPrueba For Output As #fn
    Print #fn, "ok"
    Close #fn
    Kill rutaPrueba
    ProbarEscrituraCarpeta = True
    Exit Function
SinPermiso:
    On Error Resume Next
    Close #fn
    If Len(dir$(rutaPrueba)) > 0 Then Kill rutaPrueba
    On Error GoTo 0
    ProbarEscrituraCarpeta = False
End Function
Private Function ResolverUrlOneDriveLocal(ByVal urlCompleta As String, ByRef syncVerificado As Boolean) As String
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
    Dim rLow As String
    Dim nLow As String
    Dim rutaAlt As String
    Dim relPath As String
    Dim mejorLocal As String
    Dim mejorMount As String
    Dim mejorLargo As Long
    syncVerificado = False
    baseKey = "Software\SyncEngines\Providers\OneDrive"
    rutaDecod = NormalizarUrlSimple(urlCompleta)
    rLow = LCase$(rutaDecod)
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
                nsDecod = NormalizarUrlSimple(CStr(urlNs))
                nLow = LCase$(nsDecod)
                relPath = ""
                If StrComp(rLow, nLow, vbBinaryCompare) = 0 Then
                    If Len(nsDecod) > mejorLargo Then
                        mejorLargo = Len(nsDecod)
                        mejorLocal = NormalizarRutaLocal(CStr(mountPt))
                        mejorMount = mejorLocal
                    End If
                ElseIf Left$(rLow, Len(nLow) + 1) = nLow & "/" Then
                    relPath = Mid$(rutaDecod, Len(nsDecod) + 2)
                ElseIf InStr(1, nLow, "/shared documents", vbBinaryCompare) > 0 And InStr(1, rLow, "/documentos compartidos", vbBinaryCompare) > 0 Then
                    rutaAlt = Replace(rutaDecod, "/Documentos compartidos", "/Shared Documents", 1, -1, vbTextCompare)
                    If Left$(LCase$(rutaAlt), Len(nLow) + 1) = nLow & "/" Then relPath = Mid$(rutaAlt, Len(nsDecod) + 2)
                ElseIf InStr(1, nLow, "/documentos compartidos", vbBinaryCompare) > 0 And InStr(1, rLow, "/shared documents", vbBinaryCompare) > 0 Then
                    rutaAlt = Replace(rutaDecod, "/Shared Documents", "/Documentos compartidos", 1, -1, vbTextCompare)
                    If Left$(LCase$(rutaAlt), Len(nLow) + 1) = nLow & "/" Then relPath = Mid$(rutaAlt, Len(nsDecod) + 2)
                End If
                If Len(relPath) > 0 And Len(nsDecod) > mejorLargo Then
                    mejorLargo = Len(nsDecod)
                    mejorMount = NormalizarRutaLocal(CStr(mountPt))
                    mejorLocal = mejorMount & "\" & Replace(relPath, "/", "\")
                End If
            End If
        End If
    Next subKey
    If Len(mejorLocal) > 0 Then
        Set fso = CreateObject("Scripting.FileSystemObject")
        If Not fso Is Nothing Then
            If fso.FolderExists(mejorMount) Then
                syncVerificado = True
                ResolverUrlOneDriveLocal = mejorLocal
            End If
        End If
    End If
Salida:
End Function
Private Function NormalizarUrlSimple(ByVal url As String) As String
    Dim posQuery As Long
    Dim res As String
    res = Trim$(url)
    posQuery = InStr(1, res, "?")
    If posQuery > 0 Then res = Left$(res, posQuery - 1)
    res = Replace(res, "\", "/")
    Do While Len(res) > 0 And Right$(res, 1) = "/"
        res = Left$(res, Len(res) - 1)
    Loop
    res = Replace(res, "%20", " ", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%A1", "á", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%A9", "é", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%AD", "í", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%B3", "ó", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%BA", "ú", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%B1", "ñ", 1, -1, vbTextCompare)
    NormalizarUrlSimple = res
End Function
Private Function HashClaveAdmin(ByVal texto As String) As String
    Dim s As String
    Dim i As Long
    Dim c As Long
    Dim h1 As Double
    Dim h2 As Double
    Dim m As Double
    m = 2147483647#
    s = "SHIFTOPS#DEMO#SALT|" & texto & "|SEC#" & Len(texto)
    h1 = 104729#
    h2 = 1299709#
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        h1 = (h1 * 1677761#) + c + (i * 31#)
        h1 = h1 - Int(h1 / m) * m
        h2 = (h2 * 2654435#) + (c * 17#) + h1
        h2 = h2 - Int(h2 / m) * m
    Next i
    HashClaveAdmin = Right$("00000000" & Hex$(CLng(h1)), 8) & Right$("00000000" & Hex$(CLng(h2)), 8)
End Function
Private Function ValidarClaveRecuperacion(ByVal claveIngresada As String) As Boolean
    Dim hashGuardado As String
    hashGuardado = Trim$(LeerXmlConfig("HashClaveRecup", ""))
    If Len(hashGuardado) = 0 Then Exit Function
    ValidarClaveRecuperacion = (StrComp(CalcularHashRecuperacion(Trim$(claveIngresada)), hashGuardado, vbBinaryCompare) = 0)
End Function
Private Function CalcularHashRecuperacion(ByVal clave As String) As String
    Dim h As String
    Dim i As Long
    h = "RECUP#v1|" & clave & "|LEN#" & Len(clave)
    For i = 1 To 500
        h = HashClaveAdmin(h & "|" & CStr(i))
    Next i
    CalcularHashRecuperacion = h
End Function
Private Function ObfuscarClavePlantilla(ByVal texto As String) As String
    Const LLAVE As String = "SHIFTOPS_DEMO_XOR"
    Dim i As Long
    Dim c As Long
    Dim k As Long
    Dim res As String
    For i = 1 To Len(texto)
        c = AscW(Mid$(texto, i, 1)) And &HFFFF&
        k = AscW(Mid$(LLAVE, ((i - 1) Mod Len(LLAVE)) + 1, 1)) And &HFF&
        res = res & Right$("0000" & Hex$(c Xor k), 4)
    Next i
    ObfuscarClavePlantilla = res
End Function
Private Function DesobfuscarClavePlantilla(ByVal hexStr As String) As String
    Const LLAVE As String = "SHIFTOPS_DEMO_XOR"
    Dim i As Long
    Dim idx As Long
    Dim c As Long
    Dim k As Long
    Dim res As String
    If (Len(hexStr) Mod 4) <> 0 Then Exit Function
    On Error GoTo ErrDec
    For i = 1 To Len(hexStr) Step 4
        idx = ((i - 1) \ 4) + 1
        c = CLng("&H" & Mid$(hexStr, i, 4))
        k = AscW(Mid$(LLAVE, ((idx - 1) Mod Len(LLAVE)) + 1, 1)) And &HFF&
        res = res & ChrW$(c Xor k)
    Next i
    DesobfuscarClavePlantilla = res
    Exit Function
ErrDec:
    DesobfuscarClavePlantilla = ""
End Function
Private Sub AplicarAnclajeEnHoja(ByVal ws As Worksheet, ByVal modoPlacement As Long, ByVal filaCorte As Long)
    Dim shp As Shape
    Dim filaSup As Long
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    For Each shp In ws.Shapes
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            filaSup = 0
            filaSup = shp.TopLeftCell.Row
            If filaSup >= filaCorte Then
                shp.Placement = modoPlacement
            End If
        End If
    Next shp
    On Error GoTo 0
End Sub
Private Function LeerPropiedadLibro(ByVal nombreProp As String) As String
    Dim prop As Object
    On Error Resume Next
    Set prop = ThisWorkbook.CustomDocumentProperties(nombreProp)
    If Not prop Is Nothing Then LeerPropiedadLibro = Trim$(CStr(prop.Value))
    On Error GoTo 0
End Function
Private Sub EscribirPropiedadLibro(ByVal nombreProp As String, ByVal valor As String)
    Dim prop As Object
    On Error Resume Next
    Set prop = ThisWorkbook.CustomDocumentProperties(nombreProp)
    If prop Is Nothing Then
        If Len(valor) > 0 Then
            ThisWorkbook.CustomDocumentProperties.Add Name:=nombreProp, LinkToContent:=False, Type:=msoPropertyTypeString, Value:=valor
        End If
    Else
        prop.Value = valor
    End If
    On Error GoTo 0
End Sub
Private Function ObtenerTamanoLibroTexto() As String
    Dim ruta As String
    Dim fso As Object
    Dim bytesVal As Double
    ruta = Trim$(ThisWorkbook.FullName)
    If Len(ruta) = 0 Then
        ObtenerTamanoLibroTexto = "Sin guardar"
        Exit Function
    End If
    If LCase$(Left$(ruta, 7)) = "http://" Or LCase$(Left$(ruta, 8)) = "https://" Then
        ObtenerTamanoLibroTexto = "En nube (URL)"
        Exit Function
    End If
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then
        If fso.FileExists(ruta) Then
            bytesVal = CDbl(fso.GetFile(ruta).Size)
            If bytesVal >= 1048576# Then
                ObtenerTamanoLibroTexto = Format$(bytesVal / 1048576#, "0.00") & " MB"
            Else
                ObtenerTamanoLibroTexto = Format$(bytesVal / 1024#, "0.0") & " KB"
            End If
            Exit Function
        End If
    End If
    On Error GoTo 0
    ObtenerTamanoLibroTexto = "N/D"
End Function
Private Sub ObtenerStatsXmlYDiccionario(ByRef palabrasOut As Long, ByRef kbOut As Double, ByRef cfgCountOut As Long, ByRef dicCountOut As Long)
    Dim partesCfg As CustomXMLParts
    Dim partesDic As CustomXMLParts
    Dim nodo As CustomXMLNode
    Dim txt As String
    Dim arr As Variant
    palabrasOut = 0
    kbOut = 0#
    cfgCountOut = 0
    dicCountOut = 0
    On Error Resume Next
    Set partesCfg = ThisWorkbook.CustomXMLParts.SelectByNamespace(NS_CONFIG_LIBRO)
    If Not partesCfg Is Nothing Then cfgCountOut = partesCfg.Count
    Set partesDic = ThisWorkbook.CustomXMLParts.SelectByNamespace("urn:shiftops:diccionario")
    If Not partesDic Is Nothing Then
        dicCountOut = partesDic.Count
        If partesDic.Count > 0 Then
            Set nodo = partesDic(1).DocumentElement
            If Not nodo Is Nothing Then
                txt = Trim$(nodo.Text)
                If Len(txt) > 0 Then
                    kbOut = CDbl(LenB(txt)) / 2048#
                    arr = Split(txt, "|")
                    palabrasOut = (UBound(arr) - LBound(arr)) + 1
                End If
            End If
        End If
    End If
    On Error GoTo 0
End Sub
Private Sub ObtenerStatsImagenesFormato(ByRef totalFormasOut As Long, ByRef totalImgsOut As Long, ByRef desincOut As Long)
    Dim ws As Worksheet
    Dim shp As Shape
    Dim filaCorte As Long
    Dim modoEsperado As Long
    Dim filaSup As Long
    totalFormasOut = 0
    totalImgsOut = 0
    desincOut = 0
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Formato")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    filaCorte = ObtenerFilaCorteLimpiezaLibro()
    modoEsperado = ObtenerPlacementImagenes()
    totalFormasOut = ws.Shapes.Count
    On Error Resume Next
    For Each shp In ws.Shapes
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            totalImgsOut = totalImgsOut + 1
            filaSup = 0
            filaSup = shp.TopLeftCell.Row
            If filaSup >= filaCorte Then
                If shp.Placement <> modoEsperado Then desincOut = desincOut + 1
            End If
        End If
    Next shp
    On Error GoTo 0
End Sub
Private Function ContarBibliotecasOneDrive() As Long
    Const HKEY_CURRENT_USER As Long = &H80000001
    Dim objReg As Object
    Dim arrSubKeys As Variant
    On Error Resume Next
    Set objReg = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
    If Not objReg Is Nothing Then
        If objReg.EnumKey(HKEY_CURRENT_USER, "Software\SyncEngines\Providers\OneDrive", arrSubKeys) = 0 Then
            If IsArray(arrSubKeys) Then
                ContarBibliotecasOneDrive = (UBound(arrSubKeys) - LBound(arrSubKeys)) + 1
            End If
        End If
    End If
    On Error GoTo 0
End Function
Private Function ObtenerMaxLenRutaBasePerfiles() As Long
    Dim i As Long
    Dim nom As String
    Dim r As String
    Dim maxL As Long
    For i = 1 To 4
        nom = ObtenerNombrePerfil(i)
        If Len(nom) > 0 Then
            r = ObtenerRutaPrincipalPerfil(nom)
            If Len(r) > maxL Then maxL = Len(r)
            r = ObtenerRespaldoPerfil(nom)
            If Len(r) > maxL Then maxL = Len(r)
        End If
    Next i
    ObtenerMaxLenRutaBasePerfiles = maxL
End Function
Private Function ResolverClavePerfil(ByVal nombrePerfil As String) As String
    Dim objetivo As String
    Dim idx As Long
    Dim i As Long
    Dim nom As String
    Dim kNom As String
    objetivo = ClaveRegistroPerfil(nombrePerfil)
    If Len(objetivo) = 0 Then Exit Function
    If IsNumeric(objetivo) Then
        idx = CLng(objetivo)
        If idx >= 1 And idx <= 4 Then
            nom = ObtenerNombrePerfil(idx)
            kNom = ClaveRegistroPerfil(nom)
            If Len(kNom) > 0 Then
                ResolverClavePerfil = kNom
                Exit Function
            End If
        End If
    End If
    If Len(Trim$(GetSetting(APP_REG_NAME, SEC_EQUIPO, "Respaldo_" & objetivo, ""))) > 0 Then
        ResolverClavePerfil = objetivo
        Exit Function
    End If
    For i = 1 To 4
        kNom = ClaveRegistroPerfil(ObtenerNombrePerfil(i))
        If Len(kNom) > 0 Then
            If StrComp(objetivo, kNom, vbBinaryCompare) = 0 Or _
               InStr(1, "_" & objetivo & "_", "_" & kNom & "_", vbBinaryCompare) > 0 Or _
               InStr(1, "_" & kNom & "_", "_" & objetivo & "_", vbBinaryCompare) > 0 Then
                ResolverClavePerfil = kNom
                Exit Function
            End If
        End If
    Next i
    ResolverClavePerfil = objetivo
End Function
Private Function ClaveRegistroPerfil(ByVal nombrePerfil As String) As String
    Dim s As String
    Dim i As Long
    Dim ch As String
    Dim cod As Long
    Dim outStr As String
    s = UCase$(Trim$(nombrePerfil))
    s = Replace(s, "Á", "A")
    s = Replace(s, "É", "E")
    s = Replace(s, "Í", "I")
    s = Replace(s, "Ó", "O")
    s = Replace(s, "Ú", "U")
    s = Replace(s, "Ü", "U")
    s = Replace(s, "Ñ", "N")
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        cod = AscW(ch)
        If (cod >= 65 And cod <= 90) Or (cod >= 48 And cod <= 57) Then
            outStr = outStr & ch
        ElseIf ch = " " Or ch = "_" Or ch = "-" Then
            If Right$(outStr, 1) <> "_" And Len(outStr) > 0 Then
                outStr = outStr & "_"
            End If
        End If
    Next i
    Do While Right$(outStr, 1) = "_"
        outStr = Left$(outStr, Len(outStr) - 1)
    Loop
    ClaveRegistroPerfil = outStr
End Function
Private Function EsFilaMarcadaBloqueada(ByVal ws As Worksheet, ByVal fila As Long) As Boolean
    Dim valCelda As Variant
    If fila < 1 Then Exit Function
    valCelda = ws.Cells(fila, "N").Value2
    If IsError(valCelda) Then Exit Function
    EsFilaMarcadaBloqueada = (StrComp(Trim$(CStr(valCelda)), "LOCKED", vbTextCompare) = 0)
End Function
Private Function LeerXmlConfig(ByVal clave As String, ByVal valorPorDefecto As String) As String
    Dim partes As CustomXMLParts
    Dim raiz As CustomXMLNode
    Dim nodo As CustomXMLNode
    LeerXmlConfig = valorPorDefecto
    On Error Resume Next
    Set partes = ThisWorkbook.CustomXMLParts.SelectByNamespace(NS_CONFIG_LIBRO)
    If Not partes Is Nothing Then
        If partes.Count > 0 Then
            Set raiz = partes(partes.Count).DocumentElement
            If Not raiz Is Nothing Then
                For Each nodo In raiz.ChildNodes
                    If StrComp(nodo.BaseName, clave, vbTextCompare) = 0 Then
                        LeerXmlConfig = nodo.Text
                        Exit For
                    End If
                Next nodo
            End If
        End If
    End If
    On Error GoTo 0
End Function
Private Sub EscribirXmlConfig(ByVal clave As String, ByVal valorTexto As String)
    Dim maxLen As Long
    Dim crearSub As String
    Dim verif As String
    Dim filaCorte As Long
    Dim imgFila As String
    Dim modoExt As String
    Dim exigirAuto As String
    Dim hashClave As String
    Dim hashRecup As String
    Dim clavePlanEnc As String
    Dim h12 As String, w12 As String
    Dim h4 As String, w4 As String
    Dim xmlDoc As String
    maxLen = ObtenerMaxLongitudRutaLibro()
    crearSub = IIf(ObtenerCrearSubcarpetaReporteLibro(), "1", "0")
    verif = IIf(ObtenerVerificarPostGuardadoLibro(), "1", "0")
    filaCorte = ObtenerFilaCorteLimpiezaLibro()
    imgFila = IIf(ObtenerImgSeguirFilaLibro(), "1", "0")
    modoExt = IIf(ObtenerModoExtendidoLibro(), "1", "0")
    exigirAuto = IIf(ObtenerExigirAutosaveLimpiarLibro(), "1", "0")
    hashClave = LeerXmlConfig("HashClaveAdmin", "")
    hashRecup = LeerXmlConfig("HashClaveRecup", "")
    clavePlanEnc = LeerXmlConfig("ClavePlantillaEnc", "")
    h12 = Replace(CStr(ObtenerAltoImg12Cm()), ",", ".")
    w12 = Replace(CStr(ObtenerAnchoImg12Cm()), ",", ".")
    h4 = Replace(CStr(ObtenerAltoImg4Cm()), ",", ".")
    w4 = Replace(CStr(ObtenerAnchoImg4Cm()), ",", ".")
    Select Case clave
        Case "MaxLongitudRuta": maxLen = CLng(Val(valorTexto))
        Case "CrearSubcarpetaReporte": crearSub = valorTexto
        Case "VerificarPostGuardado": verif = valorTexto
        Case "FilaCorteLimpieza": filaCorte = CLng(Val(valorTexto))
        Case "ImgSeguirFila": imgFila = valorTexto
        Case "ModoExtendido": modoExt = valorTexto
        Case "ExigirAutosaveLimpiar": exigirAuto = valorTexto
        Case "HashClaveAdmin": hashClave = valorTexto
        Case "HashClaveRecup": hashRecup = valorTexto
        Case "ClavePlantillaEnc": clavePlanEnc = valorTexto
        Case "AltoImg12Cm": h12 = valorTexto
        Case "AnchoImg12Cm": w12 = valorTexto
        Case "AltoImg4Cm": h4 = valorTexto
        Case "AnchoImg4Cm": w4 = valorTexto
    End Select
    EliminarXmlConfig
    xmlDoc = "<configuracion xmlns=""" & NS_CONFIG_LIBRO & """>" & _
             "<MaxLongitudRuta>" & maxLen & "</MaxLongitudRuta>" & _
             "<CrearSubcarpetaReporte>" & EscaparXML(crearSub) & "</CrearSubcarpetaReporte>" & _
             "<VerificarPostGuardado>" & EscaparXML(verif) & "</VerificarPostGuardado>" & _
             "<FilaCorteLimpieza>" & filaCorte & "</FilaCorteLimpieza>" & _
             "<ImgSeguirFila>" & EscaparXML(imgFila) & "</ImgSeguirFila>" & _
             "<ModoExtendido>" & EscaparXML(modoExt) & "</ModoExtendido>" & _
             "<ExigirAutosaveLimpiar>" & EscaparXML(exigirAuto) & "</ExigirAutosaveLimpiar>" & _
             "<HashClaveAdmin>" & EscaparXML(hashClave) & "</HashClaveAdmin>" & _
             "<HashClaveRecup>" & EscaparXML(hashRecup) & "</HashClaveRecup>" & _
             "<ClavePlantillaEnc>" & EscaparXML(clavePlanEnc) & "</ClavePlantillaEnc>" & _
             "<AltoImg12Cm>" & EscaparXML(h12) & "</AltoImg12Cm>" & _
             "<AnchoImg12Cm>" & EscaparXML(w12) & "</AnchoImg12Cm>" & _
             "<AltoImg4Cm>" & EscaparXML(h4) & "</AltoImg4Cm>" & _
             "<AnchoImg4Cm>" & EscaparXML(w4) & "</AnchoImg4Cm>" & _
             "</configuracion>"
    On Error Resume Next
    ThisWorkbook.CustomXMLParts.Add xmlDoc
    On Error GoTo 0
End Sub
Private Sub EliminarXmlConfig()
    Dim partes As CustomXMLParts
    Dim i As Long
    On Error Resume Next
    Set partes = ThisWorkbook.CustomXMLParts.SelectByNamespace(NS_CONFIG_LIBRO)
    If Not partes Is Nothing Then
        For i = partes.Count To 1 Step -1
            partes(i).Delete
        Next i
    End If
    On Error GoTo 0
End Sub
Private Function EscaparXML(ByVal texto As String) As String
    texto = Replace(texto, "&", "&amp;")
    texto = Replace(texto, "<", "&lt;")
    texto = Replace(texto, ">", "&gt;")
    EscaparXML = texto
End Function
Public Sub ExportarModulosVBAZip()
    Dim rutaArchivo As Variant
    Dim rutaFinal As String
    Dim carpetaTemp As String
    Dim fso As Object
    Dim sh As Object
    Dim nsZip As Object
    Dim nsSrc As Object
    Dim varZip As Variant
    Dim varTemp As Variant
    Dim comp As Object
    Dim ext As String
    Dim exportados As Long
    Dim totalArchivos As Long
    Dim tInicio As Double
    Dim tTrans As Double
    Dim detalleErr As String
    On Error GoTo ErrPermiso
    Set comp = ThisWorkbook.VBProject.VBComponents(1)
    On Error GoTo 0
    rutaArchivo = Application.GetSaveAsFilename( _
        InitialFileName:="Modulos_ShiftOps_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".zip", _
        FileFilter:="Archivos ZIP (*.zip), *.zip", _
        Title:="Exportar módulos VBA en ZIP")
    If VarType(rutaArchivo) = vbBoolean Then Exit Sub
    rutaFinal = Trim$(CStr(rutaArchivo))
    If Len(rutaFinal) = 0 Then Exit Sub
    If LCase$(Right$(rutaFinal, 4)) <> ".zip" Then rutaFinal = rutaFinal & ".zip"
    On Error GoTo ErrExport
    Set fso = CreateObject("Scripting.FileSystemObject")
    carpetaTemp = Environ$("TEMP") & "\shiftops_vba_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CLng(Timer * 100)
    If fso.FolderExists(carpetaTemp) Then fso.DeleteFolder carpetaTemp, True
    fso.CreateFolder carpetaTemp
    For Each comp In ThisWorkbook.VBProject.VBComponents
        ext = ""
        Select Case comp.Type
            Case 1
                ext = ".bas"
            Case 2
                ext = ".cls"
            Case 3
                ext = ".frm"
            Case 100
                If comp.CodeModule.CountOfLines > 0 Then ext = ".cls"
        End Select
        If Len(ext) > 0 Then
            comp.Export carpetaTemp & "\" & comp.Name & ext
            exportados = exportados + 1
        End If
    Next comp
    totalArchivos = fso.GetFolder(carpetaTemp).Files.Count
    If totalArchivos = 0 Then
        fso.DeleteFolder carpetaTemp, True
        frmDialogoEstado.LanzarMensaje "¡AVISO!", "NO SE ENCONTRARON MÓDULOS CON CÓDIGO PARA EXPORTAR", False
        Exit Sub
    End If
    If fso.FileExists(rutaFinal) Then fso.DeleteFile rutaFinal, True
    CrearZipVacio rutaFinal
    varZip = CVar(rutaFinal)
    varTemp = CVar(carpetaTemp)
    Set sh = CreateObject("Shell.Application")
    Set nsZip = sh.Namespace(varZip)
    Set nsSrc = sh.Namespace(varTemp)
    If nsZip Is Nothing Or nsSrc Is Nothing Then
        Err.Raise vbObjectError + 513, , "No se pudo inicializar el compresor ZIP de Windows."
    End If
    nsZip.CopyHere nsSrc.Items, 1044
    tInicio = Timer
    Do While nsZip.Items.Count < totalArchivos
        DoEvents
        tTrans = Timer - tInicio
        If tTrans < 0 Then tTrans = tTrans + 86400#
        If tTrans > 25# Then Exit Do
    Loop
    tInicio = Timer
    Do
        DoEvents
        tTrans = Timer - tInicio
        If tTrans < 0 Then tTrans = tTrans + 86400#
    Loop While tTrans < 0.4
    EsperarArchivoLibre rutaFinal, 4#
    On Error Resume Next
    fso.DeleteFolder carpetaTemp, True
    On Error GoTo 0
    If frmDialogoConfirmar.Preguntar("MÓDULOS EXPORTADOS", "Se respaldaron " & exportados & " componente(s) (" & totalArchivos & " archivos en el ZIP):" & vbLf & rutaFinal, "ABRIR CARPETA", "CERRAR", False) Then
        On Error Resume Next
        Shell "explorer.exe /select,""" & rutaFinal & """", vbNormalFocus
        On Error GoTo 0
    End If
    Exit Sub
ErrPermiso:
    frmDialogoEstado.LanzarMensaje "PERMISO REQUERIDO", "Activa en Excel: Archivo > Opciones > Centro de confianza > Configuración de macros > Confiar en el acceso al modelo de objetos de proyectos de VBA.", True
    Exit Sub
ErrExport:
    detalleErr = Err.Description
    On Error Resume Next
    If Not fso Is Nothing Then
        If Len(carpetaTemp) > 0 Then
            If fso.FolderExists(carpetaTemp) Then fso.DeleteFolder carpetaTemp, True
        End If
    End If
    On Error GoTo 0
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "NO SE PUDIERON EXPORTAR LOS MÓDULOS: " & detalleErr, True
End Sub
Private Sub CrearZipVacio(ByVal rutaZip As String)
    Dim hdr(0 To 21) As Byte
    Dim fn As Integer
    hdr(0) = &H50
    hdr(1) = &H4B
    hdr(2) = 5
    hdr(3) = 6
    fn = FreeFile
    Open rutaZip For Binary Access Write As #fn
    Put #fn, , hdr
    Close #fn
End Sub
Private Sub EsperarArchivoLibre(ByVal rutaArchivo As String, ByVal maxSegundos As Double)
    Dim tInicio As Double
    Dim tTrans As Double
    Dim fn As Integer
    tInicio = Timer
    Do
        On Error Resume Next
        fn = FreeFile
        Open rutaArchivo For Binary Access Read Write Lock Read Write As #fn
        If Err.Number = 0 Then
            Close #fn
            On Error GoTo 0
            Exit Sub
        End If
        Err.Clear
        On Error GoTo 0
        DoEvents
        tTrans = Timer - tInicio
        If tTrans < 0 Then tTrans = tTrans + 86400#
    Loop While tTrans < maxSegundos
End Sub
Public Function HayGuardadoReciente(Optional ByVal maxMinutos As Long = 30, Optional ByRef detalleOut As String = "") As Boolean
    Dim total As Long
    Dim linea As String
    Dim partes As Variant
    Dim txtFecha As String
    Dim fechaUlt As Date
    Dim mins As Long
    total = CLng(Val(GetSetting(APP_REG_NAME, SEC_LOG, "Total", "0")))
    If total <= 0 Then
        detalleOut = "NO HAY NINGÚN AUTOSAVE REGISTRADO EN ESTE EQUIPO. GUARDA ANTES DE LIMPIAR."
        Exit Function
    End If
    linea = Trim$(GetSetting(APP_REG_NAME, SEC_LOG, "Entry_01", ""))
    If Len(linea) < 14 Then
        detalleOut = "NO SE PUDO VALIDAR EL ÚLTIMO AUTOSAVE. GUARDA ANTES DE LIMPIAR."
        Exit Function
    End If
    partes = Split(linea, " | ")
    If UBound(partes) < 1 Or InStr(1, CStr(partes(1)), "(OK)", vbTextCompare) = 0 Then
        detalleOut = "EL ÚLTIMO AUTOSAVE NO TERMINÓ EN OK. EJECUTA AUTOSAVE ANTES DE LIMPIAR."
        Exit Function
    End If
    txtFecha = Trim$(CStr(partes(0)))
    On Error GoTo ErrFecha
    fechaUlt = DateSerial(2000 + CLng(Mid$(txtFecha, 7, 2)), CLng(Mid$(txtFecha, 4, 2)), CLng(Mid$(txtFecha, 1, 2))) + _
               TimeSerial(CLng(Mid$(txtFecha, 10, 2)), CLng(Mid$(txtFecha, 13, 2)), 0)
    On Error GoTo 0
    mins = DateDiff("n", fechaUlt, Now)
    If mins < -2 Or mins > maxMinutos Then
        detalleOut = "ÚLTIMO AUTOSAVE HACE " & mins & " MIN (LÍMITE: " & maxMinutos & " MIN). EJECUTA AUTOSAVE ANTES DE LIMPIAR."
        Exit Function
    End If
    HayGuardadoReciente = True
    Exit Function
ErrFecha:
    detalleOut = "FECHA DE ÚLTIMO AUTOSAVE INVÁLIDA. EJECUTA AUTOSAVE ANTES DE LIMPIAR."
End Function

