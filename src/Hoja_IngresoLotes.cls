VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Worksheet_Change(ByVal Target As Range)
    Application.EnableEvents = False
    On Error GoTo Salida

    ' Celda B2 original (formulario antiguo, por compatibilidad)
    If Target.Address = "$B$2" Then
        If InStr(Target.Value, " - ") > 0 Then
            Target.Value = Trim(Left(Target.Value, InStr(Target.Value, " - ") - 1))
        End If
        GoTo Salida
    End If

    ' Columna A fila 10 en adelante (tabla nueva)
    If Target.Column = 1 And Target.Row >= 10 And Target.CountLarge = 1 Then
        
        ' Si borraron la celda, limpiar toda la fila
        If Trim(Target.Value & "") = "" Then
            Me.Cells(Target.Row, 2).Value = ""
            Me.Cells(Target.Row, 3).Value = ""
            Me.Cells(Target.Row, 4).Value = ""
            GoTo Salida
        End If
        
        ' Limpiar " - descripción" dejando solo el código
        If InStr(Target.Value, " - ") > 0 Then
            Target.Value = Trim(Left(Target.Value, InStr(Target.Value, " - ") - 1))
        End If
        
    End If

Salida:
    Application.EnableEvents = True
End Sub

