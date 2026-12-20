Attribute VB_Name = "Etiqueta"
Option Explicit
Sub EtiquetarImagen()
Attribute EtiquetarImagen.VB_ProcData.VB_Invoke_Func = "M\n14"
    On Error GoTo NoSeleccion
    Dim sr As ShapeRange
    Dim shp As Shape
    Dim i As Long
    Dim Etiqueta As String
    Dim yaEtiquetada As Boolean
    Dim seEtiqueto As Boolean
    Dim seQuito As Boolean
    Dim imagenesValidas As Long
    
    Etiqueta = "Restringid"
    
    Set sr = Selection.ShapeRange
    
    For i = 1 To sr.Count
        Set shp = sr.item(i)
        
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            imagenesValidas = imagenesValidas + 1
            
            yaEtiquetada = _
                (StrComp(Trim$(shp.AlternativeText), Etiqueta, vbTextCompare) = 0) Or _
                (StrComp(Trim$(shp.Title), Etiqueta, vbTextCompare) = 0)
            
            If yaEtiquetada Then
                If frmDialogoConfirmar.Preguntar("Imagen ya etiquetada", "Esta imagen ya tiene la etiqueta 'Restringid'. ¿Deseas quitarla?", "SÍ, QUITAR") Then
                    shp.AlternativeText = ""
                    shp.Title = ""
                    seQuito = True
                End If
            Else
                shp.AlternativeText = Etiqueta
                shp.Title = Etiqueta
                seEtiqueto = True
            End If
        End If
    Next i
    
    If imagenesValidas = 0 Then GoTo NoSeleccion
    
    If seEtiqueto And seQuito Then
        frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "SE HAN ACTUALIZADO LAS ETIQUETAS DE LAS IMÁGENES", False
    ElseIf seQuito Then
        frmDialogoEstado.LanzarMensaje "ETIQUETA REMOVIDA", "SE HA QUITADO LA ETIQUETA DE LA IMAGEN", False
    ElseIf seEtiqueto Then
        frmDialogoEstado.LanzarMensaje "¡ÉXITO!", "SE HA ETIQUETADO LA IMAGEN", False
    End If
    
    Exit Sub

NoSeleccion:
    frmDialogoEstado.LanzarMensaje "¡ERROR!", "DEBES DE SELECCIONAR UNA IMAGEN", True
End Sub
