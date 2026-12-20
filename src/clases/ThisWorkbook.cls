VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit
Private Sub Workbook_Open()
    On Error Resume Next
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Mantenimiento.ProtegerRutasPlantilla True
    If Application.Calculation <> xlCalculationAutomatic Then
        Application.Calculation = xlCalculationAutomatic
    End If
    ActivarCtrlVPersonalizado
    On Error GoTo 0
End Sub
Private Sub Workbook_BeforePrint(Cancel As Boolean)
    Dim ws As Worksheet
    Dim nombreLibro As String

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Formato")
    If Not ws Is Nothing Then
        If Not ws.Columns("N").Hidden Then
            ws.Columns("N").Hidden = True
            nombreLibro = Replace(ThisWorkbook.Name, "'", "''")
            Application.OnTime Now, "'" & nombreLibro & "'!RestaurarColumnaBloqueo"
        End If
    End If
    On Error GoTo 0
End Sub
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    RestaurarCtrlVNormal
    LiberarMotorOrtografia
    On Error GoTo 0
End Sub
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    If Success Then
        On Error Resume Next
        ActivarCtrlVPersonalizado
        On Error GoTo 0
    End If
End Sub

