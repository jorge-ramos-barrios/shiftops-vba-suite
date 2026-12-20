Attribute VB_Name = "Fecha"
Option Explicit

Public Sub ActualizarFecha()
    Dim hoy As Date
    hoy = Date
    With ActiveSheet
        .Range("D5").Value = Day(hoy)
        .Range("E5").Value = Choose(Month(hoy), _
            "enero", "febrero", "marzo", "abril", "mayo", "junio", _
            "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre")
        .Range("F5").Value = Year(hoy)
    End With
End Sub
Public Sub AplicarPerfilA()
    Cobertura.CargarPerfilA
    ActualizarFecha
End Sub
Public Sub AplicarPerfilB()
    Cobertura.CargarPerfilB
    ActualizarFecha
End Sub
Public Sub AplicarPerfilC()
    Cobertura.CargarPerfilC
    ActualizarFecha
End Sub
Public Sub AplicarPerfilExtendido()
    Cobertura.CargarPerfilExtendido
    ActualizarFecha
End Sub
