VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja9"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Worksheet_SelectionChange(ByVal Target As Range)

    ' Solo actúa si el usuario seleccionó UNA celda en la columna M (Lote Forzado)
    ' y que sea fila 2 en adelante (no el encabezado)
    If Target.CountLarge > 1 Then Exit Sub
    If Target.Column <> 13 Then Exit Sub  ' Columna M = 13
    If Target.Row < 2 Then Exit Sub

    ' Limpiar validación previa de esta celda
    Target.Validation.Delete

    ' Leer el SKU de la columna D de la misma fila
    Dim sku As String
    sku = UCase(Trim(Me.Cells(Target.Row, 4).Value & ""))

    ' Si no hay SKU en esa fila, no hacer nada
    If sku = "" Or sku = "ERROR" Then Exit Sub

    ' Buscar el SKU en la Tabla de Trazabilidad
    Dim wsTraz As Worksheet
    Set wsTraz = ThisWorkbook.Sheets("TABLA DE TRAZABILIDAD")

    Dim rMatch As Variant
    rMatch = BuscarFilaSKU(wsTraz, sku)

    If IsError(rMatch) Then Exit Sub  ' SKU no existe en maestra, nada que mostrar

    Dim r As Long: r = CLng(rMatch)

    ' Recorrer los 5 slots y recoger cada lote con stock > 0, diferenciando por
    ' fecha de vencimiento: cada entrada es "LOTE | dd/mm/aaaa" (o solo "LOTE" si
    ' el slot no tiene una fecha válida). Así se pueden tener lotes iguales con
    ' distinta fecha y elegir el vencimiento exacto.
    ' Columnas base de cada slot: 6, 9, 12, 15, 18
    ' Dentro de cada slot: colBase-2 = Fecha, colBase-1 = Lote, colBase = Cantidad
    Dim listaLotes As String
    listaLotes = ""

    Dim s As Integer
    For s = 1 To 5
        Dim colBase As Integer: colBase = 3 + (s * 3) ' 6, 9, 12, 15, 18
        Dim loteSlot As String
        Dim cantSlot As Double
        Dim fechaSlot As Variant

        loteSlot = Trim(wsTraz.Cells(r, colBase - 1).Value & "")
        fechaSlot = wsTraz.Cells(r, colBase - 2).Value
        If IsNumeric(wsTraz.Cells(r, colBase).Value) Then
            cantSlot = wsTraz.Cells(r, colBase).Value
        Else
            cantSlot = 0
        End If

        ' Solo incluir slots con lote definido y stock mayor a 0
        If loteSlot <> "" And loteSlot <> "EN REVISIÓN" And cantSlot > 0 Then
            Dim entrada As String
            If IsDate(fechaSlot) Then
                entrada = loteSlot & " | " & Format(fechaSlot, "dd/mm/yyyy")
            Else
                entrada = loteSlot
            End If

            If listaLotes = "" Then
                listaLotes = entrada
            Else
                listaLotes = listaLotes & "," & entrada
            End If
        End If
    Next s

    ' Si no hay ningún lote con stock, limpiar la celda y salir
    If listaLotes = "" Then
        Target.Value = ""
        Exit Sub
    End If

    ' Aplicar la validación de datos con la lista de lotes
    With Target.Validation
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:=listaLotes
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = False  ' Permite dejar la celda vacía para usar FIFO normal (sin lote forzado)
    End With

End Sub
