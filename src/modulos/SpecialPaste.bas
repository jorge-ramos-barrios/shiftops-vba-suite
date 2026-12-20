Attribute VB_Name = "SpecialPaste"
Option Explicit
#If VBA7 Then
    Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
    Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
    Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As LongPtr
    Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalSize Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Dest As Any, ByRef Src As Any, ByVal cb As LongPtr)
    Private Declare PtrSafe Function DragQueryFileA Lib "shell32.dll" (ByVal hDrop As LongPtr, ByVal iFile As Long, ByVal lpszFile As String, ByVal cch As Long) As Long
#Else
    Private Declare Function OpenClipboard Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function CloseClipboard Lib "user32" () As Long
    Private Declare Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
    Private Declare Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As Long
    Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Function GlobalSize Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Dest As Any, ByRef Src As Any, ByVal cb As Long)
    Private Declare Function DragQueryFileA Lib "shell32.dll" (ByVal hDrop As Long, ByVal iFile As Long, ByVal lpszFile As String, ByVal cch As Long) As Long
#End If
Private Const CF_DIB As Long = 8
Private Const CF_HDROP As Long = 15
Private Type BITMAPFILEHEADER
    bfType As Integer
    bfSize As Long
    bfReserved1 As Integer
    bfReserved2 As Integer
    bfOffBits As Long
End Type
Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type
Private mEnPegadoInterno As Boolean
Public Sub ActivarCtrlVPersonalizado()
    Dim nombreLibro As String
    nombreLibro = Replace(ThisWorkbook.Name, "'", "''")
    Application.OnKey "^v", "'" & nombreLibro & "'!CtrlV_Inteligente"
End Sub
Public Sub RestaurarCtrlVNormal()
    On Error Resume Next
    Application.OnKey "^v"
    On Error GoTo 0
End Sub
Public Sub CtrlV_Inteligente()
    If mEnPegadoInterno Then Exit Sub
    If Not (ActiveWorkbook Is ThisWorkbook) Then
        EjecutarPasteNativo
        Exit Sub
    End If
    If Application.CutCopyMode <> False Then
        EjecutarPasteNativo
        Exit Sub
    End If
    If ActiveSheet Is Nothing Or Not TypeOf Selection Is Excel.Range Then
        EjecutarPasteNativo
        Exit Sub
    End If
    If IntentarPegarImagen() Then Exit Sub
    EjecutarPasteNativo
End Sub
Public Sub PegarEspecialComando()
    If Not IntentarPegarImagen() Then
        EjecutarPasteNativo
    End If
End Sub
Private Sub EjecutarPasteNativo()
    mEnPegadoInterno = True
    RestaurarCtrlVNormal
    On Error Resume Next
    ActiveSheet.Paste
    If Mantenimiento.ObtenerCtrlVActivoEquipo() Then ActivarCtrlVPersonalizado
    On Error GoTo 0
    mEnPegadoInterno = False
End Sub
Private Function IntentarPegarImagen() As Boolean
    Dim ws As Worksheet
    Dim areaDestino As Range
    Dim shp As Shape
    Dim rutaImg As String
    Dim borrarTemp As Boolean
    Dim prevAlerts As Boolean, prevEvents As Boolean, prevScreen As Boolean
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Function
    If Not TypeOf Selection Is Excel.Range Then Exit Function
    Set areaDestino = ObtenerAreaAncla(Selection)
    If areaDestino Is Nothing Then Exit Function
    rutaImg = ObtenerImagenDesdePortapapeles(borrarTemp)
    If Len(rutaImg) = 0 Then Exit Function
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo Limpiar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Set shp = ws.Shapes.AddPicture(rutaImg, msoFalse, msoTrue, areaDestino.Left, areaDestino.Top, -1, -1)
    shp.Placement = Mantenimiento.ObtenerPlacementImagenes()
    IntentarPegarImagen = True
Limpiar:
    If borrarTemp And Len(rutaImg) > 0 Then
        On Error Resume Next
        Kill rutaImg
        On Error GoTo 0
    End If
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
End Function
Private Function ObtenerAreaAncla(ByVal rng As Range) As Range
    Dim c As Range
    On Error Resume Next
    Set c = rng.Cells(1, 1)
    If c Is Nothing Then Exit Function
    If c.MergeCells Then
        Set ObtenerAreaAncla = c.MergeArea
    Else
        Set ObtenerAreaAncla = c
    End If
    On Error GoTo 0
End Function
Private Function ObtenerImagenDesdePortapapeles(ByRef esTemporal As Boolean) As String
    #If VBA7 Then
        Dim hDrop As LongPtr
        Dim hMem As LongPtr, pMem As LongPtr, sizeBytes As LongPtr
    #Else
        Dim hDrop As Long
        Dim hMem As Long, pMem As Long, sizeBytes As Long
    #End If
    Dim ruta As String, ext As String
    Dim bih As BITMAPINFOHEADER
    Dim bfh As BITMAPFILEHEADER
    Dim paletteBytes As Long
    Dim buffer() As Byte
    Dim fileNum As Integer
    Dim rutaTemp As String
    esTemporal = False
    If OpenClipboard(0&) = 0 Then Exit Function
    On Error GoTo Cerrar
    If IsClipboardFormatAvailable(CF_HDROP) <> 0 Then
        hDrop = GetClipboardData(CF_HDROP)
        If hDrop <> 0 Then
            ruta = String$(260, vbNullChar)
            If DragQueryFileA(hDrop, 0, ruta, 260) > 0 Then
                ruta = Left$(ruta, InStr(ruta, vbNullChar) - 1)
                If InStrRev(ruta, ".") > 0 Then
                    ext = LCase$(Mid$(ruta, InStrRev(ruta, ".")))
                    If ext = ".png" Or ext = ".jpg" Or ext = ".jpeg" Or ext = ".bmp" Or ext = ".gif" Then
                        ObtenerImagenDesdePortapapeles = ruta
                        GoTo Cerrar
                    End If
                End If
            End If
        End If
    End If
    If IsClipboardFormatAvailable(CF_DIB) <> 0 Then
        hMem = GetClipboardData(CF_DIB)
        If hMem <> 0 Then
            sizeBytes = GlobalSize(hMem)
            If CLng(sizeBytes) >= Len(bih) Then
                pMem = GlobalLock(hMem)
                If pMem <> 0 Then
                    CopyMemory bih, ByVal pMem, Len(bih)
                    If bih.biClrUsed > 0 Then
                        paletteBytes = bih.biClrUsed * 4
                    ElseIf bih.biBitCount <= 8 Then
                        paletteBytes = (2 ^ bih.biBitCount) * 4
                    End If
                    bfh.bfType = &H4D42
                    bfh.bfOffBits = Len(bfh) + Len(bih) + paletteBytes
                    bfh.bfSize = Len(bfh) + CLng(sizeBytes)
                    ReDim buffer(0 To CLng(sizeBytes) - 1)
                    CopyMemory buffer(0), ByVal pMem, CLng(sizeBytes)
                    GlobalUnlock hMem
                    rutaTemp = Environ$("TEMP") & "\shiftops_clip_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Int(Timer * 100)) & ".bmp"
                    fileNum = FreeFile
                    Open rutaTemp For Binary As #fileNum
                        Put #fileNum, , bfh.bfType
                        Put #fileNum, , bfh.bfSize
                        Put #fileNum, , bfh.bfReserved1
                        Put #fileNum, , bfh.bfReserved2
                        Put #fileNum, , bfh.bfOffBits
                        Put #fileNum, , buffer
                    Close #fileNum
                    esTemporal = True
                    ObtenerImagenDesdePortapapeles = rutaTemp
                End If
            End If
        End If
    End If
Cerrar:
    CloseClipboard
End Function

