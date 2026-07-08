Attribute VB_Name = "Módulo1"
Sub RegistrarIngresosMasivos()
    Dim wsIngreso As Worksheet
    Dim wsMaster As Worksheet
    Dim wsHistorial As Worksheet

    On Error GoTo Cleanup

    Set wsIngreso = ThisWorkbook.Sheets("Ingreso Lotes")
    Set wsMaster = ThisWorkbook.Sheets("TABLA DE TRAZABILIDAD")
    Set wsHistorial = ThisWorkbook.Sheets("HISTORIAL INGRESOS")

    Call GuardarFiltroHoja(wsMaster)
    If wsMaster.FilterMode Then wsMaster.ShowAllData
    If wsHistorial.FilterMode Then wsHistorial.ShowAllData

    ' ---------------------------------------------------------
    ' 1. CAPTURA DEL ENCABEZADO
    ' ---------------------------------------------------------
    Dim fFactura As Variant: fFactura = wsIngreso.Range("B2").Value
    Dim proveedor As String: proveedor = Trim(wsIngreso.Range("B3").Value & "")
    Dim nFactura As String:  nFactura = Trim(wsIngreso.Range("B4").Value & "")

    If fFactura = "" Or proveedor = "" Or nFactura = "" Then
        MsgBox "ERROR: Debe completar Fecha Factura, Proveedor y N° Factura antes de procesar.", _
               vbCritical, "Encabezado Incompleto"
        GoTo Cleanup
    End If

    ' ---------------------------------------------------------
    ' 2. DETERMINAR RANGO DE LA TABLA
    ' ---------------------------------------------------------
    Const FILA_INICIO As Long = 10
    Dim ultFila As Long
    ultFila = wsIngreso.Cells(wsIngreso.Rows.Count, "A").End(xlUp).Row

    If ultFila < FILA_INICIO Then
        MsgBox "No hay ningún SKU ingresado en la tabla.", vbExclamation, "Tabla Vacía"
        GoTo Cleanup
    End If

    ' ---------------------------------------------------------
    ' 2B. CARGAR HISTORIAL DE INGRESOS PARA EVITAR DUPLICADOS
    ' ---------------------------------------------------------
    Dim dictIngresosExistentes As Object
    Set dictIngresosExistentes = CreateObject("Scripting.Dictionary")
    Dim ultFilaHistIni As Long
    ultFilaHistIni = wsHistorial.Cells(wsHistorial.Rows.Count, 3).End(xlUp).Row
    If ultFilaHistIni > 1 Then
        Dim filaHistIni As Long, claveHist As String
        For filaHistIni = 2 To ultFilaHistIni
            claveHist = Trim(wsHistorial.Cells(filaHistIni, 8).Value & "") & "|" & _
                        Trim(wsHistorial.Cells(filaHistIni, 3).Value & "") & "|" & _
                        UCase(Trim(wsHistorial.Cells(filaHistIni, 4).Value & ""))
            dictIngresosExistentes(claveHist) = True
        Next filaHistIni
    End If

    ' =========================================================
    ' PASADA 1: VALIDACIÓN PREVIA (NO ESCRIBE NADA)
    ' Simula el consumo de slots en memoria para que varios lotes del mismo
    ' SKU en este ingreso se validen de forma acumulada (atomicidad real).
    ' =========================================================
    Dim erroresValidacion As String: erroresValidacion = ""
    Dim hayFilasValidas As Boolean: hayFilasValidas = False
    Dim simSlots As Object: Set simSlots = CreateObject("Scripting.Dictionary")

    Dim fila As Long
    For fila = FILA_INICIO To ultFila

        Dim codigoV As String: codigoV = Trim(wsIngreso.Cells(fila, 1).Value & "")

        If codigoV <> "" Then
            hayFilasValidas = True

            Dim loteV As String:   loteV = Trim(wsIngreso.Cells(fila, 2).Value & "")
            Dim cantV As Variant:  cantV = wsIngreso.Cells(fila, 6).Value
            Dim fVencV As Variant: fVencV = wsIngreso.Cells(fila, 4).Value

            ' a) Validar campos obligatorios
            Dim msgError As String: msgError = ""
            If loteV = "" Then msgError = "falta Lote"
            If cantV = "" Or Not IsNumeric(cantV) Then
                msgError = msgError & IIf(msgError <> "", ", ", "") & "falta Cantidad KG válida (col F)"
            ElseIf CDbl(cantV) <= 0 Then
                msgError = msgError & IIf(msgError <> "", ", ", "") & "Cantidad KG debe ser mayor a cero (col F)"
            End If
            If fVencV = "" Then
                msgError = msgError & IIf(msgError <> "", ", ", "") & "falta Fecha Venc"
            ElseIf Not IsDate(fVencV) Then
                msgError = msgError & IIf(msgError <> "", ", ", "") & "Fecha Venc no es una fecha válida"
            End If

            ' b) Validar que el código exista
            If msgError = "" Then
                Dim rV As Variant
                rV = BuscarFilaSKU(wsMaster, codigoV)

                If IsError(rV) Then
                    msgError = "código no existe en la maestra"
                Else
                    ' Simula la colocación acumulada de este lote en los slots del SKU
                    If Not SimularColocarLote(simSlots, CLng(rV), wsMaster, loteV, fVencV) Then
                        msgError = "los 5 slots se llenan con los lotes de este mismo ingreso (sin espacio)"
                    End If
                End If
            End If

            ' c) Validar que no sea un ingreso duplicado (misma factura + código + lote)
            If msgError = "" Then
                Dim claveNueva As String
                claveNueva = nFactura & "|" & codigoV & "|" & UCase(loteV)
                If dictIngresosExistentes.Exists(claveNueva) Then
                    msgError = "ya existe un ingreso registrado con esta factura/código/lote"
                End If
            End If

            If msgError <> "" Then
                erroresValidacion = erroresValidacion & "- Fila " & fila & " (" & codigoV & "): " & msgError & vbCrLf
            End If
        End If

    Next fila

    If Not hayFilasValidas Then
        MsgBox "No hay ningún SKU ingresado en la tabla.", vbExclamation, "Tabla Vacía"
        GoTo Cleanup
    End If

    If erroresValidacion <> "" Then
        MsgBox "EL PROCESO SE DETUVO. No se ingresó ningún SKU." & vbCrLf & vbCrLf & _
               "Corrija los siguientes problemas y vuelva a intentar:" & vbCrLf & vbCrLf & _
               erroresValidacion, vbCritical, "Validación Fallida"
        GoTo Cleanup
    End If

    ' =========================================================
    ' PASADA 2: EJECUCIÓN
    ' =========================================================
    Dim contadorOK As Long: contadorOK = 0
    Dim erroresEjecucion As String: erroresEjecucion = ""

    Application.ScreenUpdating = False

    For fila = FILA_INICIO To ultFila
        Dim codigo As String: codigo = Trim(wsIngreso.Cells(fila, 1).Value & "")

        If codigo <> "" Then
            Dim lote As String:   lote = Trim(wsIngreso.Cells(fila, 2).Value & "")
            Dim cant As Double:   cant = CDbl(wsIngreso.Cells(fila, 6).Value)
            Dim fVenc As Variant: fVenc = wsIngreso.Cells(fila, 4).Value

            Dim resultado As String
            resultado = ProcesarUnLote(wsMaster, wsHistorial, codigo, lote, cant, _
                                       fVenc, fFactura, proveedor, nFactura)

            If resultado = "OK" Then
                contadorOK = contadorOK + 1
            Else
                erroresEjecucion = erroresEjecucion & "- Fila " & fila & " (" & codigo & "): " & resultado & vbCrLf
            End If
        End If
    Next fila

    Application.ScreenUpdating = True

    ' ---------------------------------------------------------
    ' 3. RESUMEN Y LIMPIEZA
    ' ---------------------------------------------------------
    ' Si algún lote falló en la ejecución, NO se limpia el formulario para
    ' que el usuario pueda corregir; se informa el detalle.
    If erroresEjecucion <> "" Then
        MsgBox "ATENCIÓN: algunos lotes NO se pudieron ingresar durante la ejecución:" & vbCrLf & vbCrLf & _
               erroresEjecucion & vbCrLf & _
               "SKUs ingresados correctamente: " & contadorOK & vbCrLf & _
               "No se limpió el formulario para que pueda revisar y corregir.", _
               vbExclamation, "Ingreso Parcial"
        GoTo Cleanup
    End If

    MsgBox "PROCESO FINALIZADO CON ÉXITO" & vbCrLf & vbCrLf & _
           "SKUs ingresados: " & contadorOK, vbInformation, "Ingreso Exitoso"

    wsIngreso.Range("A" & FILA_INICIO & ":D" & ultFila).ClearContents

    ' Limpiar encabezado respetando celdas combinadas
    wsIngreso.Range("B2").MergeArea.ClearContents  ' Fecha Factura (fila 2 combinada B:G)
    wsIngreso.Range("B3").MergeArea.ClearContents  ' Proveedor (fila 3 combinada B:G)
    wsIngreso.Range("B4").MergeArea.ClearContents  ' N° Factura (fila 4 combinada B:G)

Cleanup:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Error inesperado (" & Err.Number & "): " & Err.Description & vbCrLf & _
               "No se completó el ingreso. Si persiste, contacte a Pablo Ríos.", _
               vbCritical, "Error"
    End If
    Call RestaurarFiltroHoja(wsMaster)
End Sub


' =========================================================================
' FUNCIÓN: simula la colocación de un lote en los slots (en memoria) para
' validar el espacio de forma ACUMULADA dentro de un mismo ingreso. Devuelve
' True si el lote cabe (consolida en un slot existente o toma uno libre).
' =========================================================================
Function SimularColocarLote(simSlots As Object, r As Long, wsMaster As Worksheet, _
                            lote As String, fVenc As Variant) As Boolean
    Const NUM_SLOTS As Integer = 5
    Dim arr As Variant
    Dim s As Integer, colBase As Integer

    If simSlots.Exists(CStr(r)) Then
        arr = simSlots(CStr(r))
    Else
        ReDim arr(1 To NUM_SLOTS, 1 To 3)
        For s = 1 To NUM_SLOTS
            colBase = 3 + (s * 3)
            arr(s, 1) = wsMaster.Cells(r, colBase - 2).Value
            arr(s, 2) = Trim(wsMaster.Cells(r, colBase - 1).Value & "")
            arr(s, 3) = ValidarStock(wsMaster.Cells(r, colBase))
        Next s
    End If

    Dim colocado As Boolean: colocado = False

    ' 1) Intentar consolidar en un slot con mismo lote + misma fecha
    For s = 1 To NUM_SLOTS
        Dim loteCoincide As Boolean, fechaCoincide As Boolean
        loteCoincide = (UCase(Trim(CStr(arr(s, 2)))) = UCase(Trim(lote)))
        If IsDate(arr(s, 1)) And IsDate(fVenc) Then
            fechaCoincide = (Int(CDate(arr(s, 1))) = Int(CDate(fVenc)))
        Else
            fechaCoincide = (Trim(CStr(arr(s, 1))) = Trim(CStr(fVenc)))
        End If
        If loteCoincide And fechaCoincide And arr(s, 3) > 0 Then
            colocado = True
            Exit For
        End If
    Next s

    ' 2) Si no consolida, tomar el primer slot libre
    If Not colocado Then
        For s = 1 To NUM_SLOTS
            If arr(s, 3) = 0 And Trim(CStr(arr(s, 2))) = "" Then
                arr(s, 1) = fVenc
                arr(s, 2) = lote
                arr(s, 3) = 1   ' marca el slot como ocupado en la simulación
                colocado = True
                Exit For
            End If
        Next s
    End If

    simSlots(CStr(r)) = arr
    SimularColocarLote = colocado
End Function


' =========================================================================
' FUNCIÓN: valida si hay espacio para un lote (sin escribir nada)
' Se conserva por compatibilidad; la validación principal ahora usa
' SimularColocarLote para considerar el consumo acumulado de slots.
' =========================================================================
Function ValidarEspacioDisponible(wsMaster As Worksheet, r As Long, _
                                  lote As String, fVenc As Variant) As Boolean
    Const NUM_SLOTS As Integer = 5
    Dim s As Integer, colBase As Integer

    For s = 1 To NUM_SLOTS
        colBase = 3 + (s * 3)
        Dim loteSlot As String:   loteSlot = Trim(wsMaster.Cells(r, colBase - 1).Value & "")
        Dim cantSlot As Double:   cantSlot = ValidarStock(wsMaster.Cells(r, colBase))
        Dim fechaSlot As Variant: fechaSlot = wsMaster.Cells(r, colBase - 2).Value

        ' Slot libre
        If cantSlot = 0 And loteSlot = "" Then
            ValidarEspacioDisponible = True
            Exit Function
        End If

        ' Lote + fecha coincidente
        Dim loteCoincide As Boolean: loteCoincide = (UCase(loteSlot) = UCase(Trim(lote)))
        Dim fechaCoincide As Boolean
        If IsDate(fechaSlot) And IsDate(fVenc) Then
            fechaCoincide = (Int(CDate(fechaSlot)) = Int(CDate(fVenc)))
        Else
            fechaCoincide = (Trim(CStr(fechaSlot)) = Trim(CStr(fVenc)))
        End If

        If loteCoincide And fechaCoincide And cantSlot > 0 Then
            ValidarEspacioDisponible = True
            Exit Function
        End If
    Next s

    ValidarEspacioDisponible = False
End Function


' =========================================================================
' FUNCIÓN: procesa UN solo lote y devuelve "OK" o mensaje de error
' =========================================================================
Function ProcesarUnLote(wsMaster As Worksheet, wsHistorial As Worksheet, _
                        codigoBusqueda As String, lote As String, cant As Double, _
                        fVenc As Variant, fFactura As Variant, _
                        proveedor As String, nFactura As String) As String

    Dim rMatch As Variant
    rMatch = BuscarFilaSKU(wsMaster, codigoBusqueda)

    If IsError(rMatch) Then
        ProcesarUnLote = "código no existe en la maestra"
        Exit Function
    End If

    Dim r As Long: r = CLng(rMatch)

    Const NUM_SLOTS As Integer = 5
    Dim slotFecha(1 To NUM_SLOTS) As Variant
    Dim slotLote(1 To NUM_SLOTS) As String
    Dim slotCant(1 To NUM_SLOTS) As Double

    Dim s As Integer, colBase As Integer
    For s = 1 To NUM_SLOTS
        colBase = 3 + (s * 3)
        slotFecha(s) = wsMaster.Cells(r, colBase - 2).Value
        slotLote(s) = Trim(wsMaster.Cells(r, colBase - 1).Value & "")
        slotCant(s) = ValidarStock(wsMaster.Cells(r, colBase))
    Next s

    ' --- LOTE + FECHA YA EXISTEN? ---
    Dim loteEncontrado As Boolean: loteEncontrado = False
    Dim slotExistente As Integer

    For s = 1 To NUM_SLOTS
        Dim loteCoincide As Boolean, fechaCoincide As Boolean
        loteCoincide = (UCase(Trim(slotLote(s))) = UCase(Trim(lote)))

        If IsDate(slotFecha(s)) And IsDate(fVenc) Then
            fechaCoincide = (Int(CDate(slotFecha(s))) = Int(CDate(fVenc)))
        Else
            fechaCoincide = (Trim(CStr(slotFecha(s))) = Trim(CStr(fVenc)))
        End If

        If loteCoincide And fechaCoincide And slotCant(s) > 0 Then
            slotCant(s) = slotCant(s) + cant
            loteEncontrado = True
            slotExistente = s
            Exit For
        End If
    Next s

    ' --- SI ES NUEVO, BUSCAR SLOT VACÍO ---
    If Not loteEncontrado Then
        Dim hayEspacio As Boolean: hayEspacio = False
        For s = 1 To NUM_SLOTS
            If slotCant(s) = 0 And slotLote(s) = "" Then
                slotLote(s) = lote
                slotCant(s) = cant
                slotFecha(s) = fVenc
                hayEspacio = True
                Exit For
            End If
        Next s

        If Not hayEspacio Then
            ProcesarUnLote = "los 5 slots están ocupados"
            Exit Function
        End If
    End If

    ' --- ORDENAR POR FECHA DE VENCIMIENTO ---
    Dim i As Integer, j As Integer
    Dim tmpFecha As Variant, tmpLote As String, tmpCant As Double

    For i = 1 To NUM_SLOTS - 1
        For j = 1 To NUM_SLOTS - i
            Dim cantJ As Double:    cantJ = slotCant(j)
            Dim cantJ1 As Double:   cantJ1 = slotCant(j + 1)
            Dim jVacio As Boolean:  jVacio = (cantJ = 0 Or Not IsDate(slotFecha(j)))
            Dim j1Vacio As Boolean: j1Vacio = (cantJ1 = 0 Or Not IsDate(slotFecha(j + 1)))
            Dim debeSwap As Boolean: debeSwap = False

            If jVacio And Not j1Vacio Then
                debeSwap = True
            ElseIf Not jVacio And Not j1Vacio Then
                If CDate(slotFecha(j)) > CDate(slotFecha(j + 1)) Then debeSwap = True
            End If

            If debeSwap Then
                tmpFecha = slotFecha(j): slotFecha(j) = slotFecha(j + 1): slotFecha(j + 1) = tmpFecha
                tmpLote = slotLote(j):   slotLote(j) = slotLote(j + 1):   slotLote(j + 1) = tmpLote
                tmpCant = slotCant(j):   slotCant(j) = slotCant(j + 1):   slotCant(j + 1) = tmpCant
            End If
        Next j
    Next i

    ' --- ESCRIBIR DE VUELTA A LA MAESTRA ---
    For s = 1 To NUM_SLOTS
        colBase = 3 + (s * 3)
        wsMaster.Cells(r, colBase - 2).Value = slotFecha(s)
        wsMaster.Cells(r, colBase - 1).Value = slotLote(s)
        wsMaster.Cells(r, colBase).Value = IIf(slotCant(s) = 0, "", slotCant(s))
    Next s

    ' --- REGISTRO EN HISTORIAL ---
    Dim ultFilaHistorial As Long
    ultFilaHistorial = wsHistorial.Cells(wsHistorial.Rows.Count, 3).End(xlUp).Row + 1
    With wsHistorial
        .Cells(ultFilaHistorial, 1).Value = ThisWorkbook.Sheets("Ingreso Lotes").Range("B5").Value  ' Fecha Ingreso (B5)
        .Cells(ultFilaHistorial, 2).Value = fFactura       ' Fecha Factura
        .Cells(ultFilaHistorial, 3).Value = codigoBusqueda ' Código
        .Cells(ultFilaHistorial, 4).Value = lote           ' Lote
        .Cells(ultFilaHistorial, 5).Value = cant           ' Cantidad KG
        .Cells(ultFilaHistorial, 6).Value = fVenc          ' Fecha Vencimiento
        .Cells(ultFilaHistorial, 7).Value = proveedor      ' Proveedor
        .Cells(ultFilaHistorial, 8).Value = nFactura       ' N° Factura
    End With

    ProcesarUnLote = "OK"

End Function
