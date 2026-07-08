Attribute VB_Name = "Módulo2"
Private gListaDescuentosParciales As String

' --- Estado para preservar el AutoFiltro de una hoja entre el inicio y el
'     final de una macro (evita que la TABLA se desfiltre al ejecutarla) ---
Private gFRango As String
Private gFActivo As Boolean
Private gFCampo() As Boolean
Private gFOp() As Long
Private gFCrit1() As Variant
Private gFCrit2() As Variant
Private gFTC2() As Boolean

' Guarda el AutoFiltro actual de la hoja para poder restaurarlo luego.
' Solo lee la vista (criterios); nunca toca datos. Si algo no se puede leer,
' degrada sin error (peor caso: ese campo no se restaura).
Public Sub GuardarFiltroHoja(ws As Worksheet)
    gFActivo = False
    gFRango = ""
    On Error Resume Next
    If Not ws.AutoFilterMode Then Exit Sub
    If ws.AutoFilter Is Nothing Then Exit Sub
    If Not ws.FilterMode Then Exit Sub

    gFRango = ws.AutoFilter.Range.Address
    Dim n As Integer: n = ws.AutoFilter.Filters.Count
    ReDim gFCampo(1 To n)
    ReDim gFOp(1 To n)
    ReDim gFCrit1(1 To n)
    ReDim gFCrit2(1 To n)
    ReDim gFTC2(1 To n)

    Dim f As Integer
    For f = 1 To n
        gFCampo(f) = False
        With ws.AutoFilter.Filters(f)
            If .On Then
                gFCampo(f) = True
                gFOp(f) = .Operator
                gFCrit1(f) = .Criteria1
                If .Operator = xlAnd Or .Operator = xlOr Then
                    gFCrit2(f) = .Criteria2
                    gFTC2(f) = True
                End If
            End If
        End With
    Next f
    gFActivo = True
End Sub

' Reaplica el AutoFiltro guardado por GuardarFiltroHoja. Es una operacion de
' VISTA: no puede corromper datos. Si un criterio no se puede reaplicar, omite
' ese campo y continua.
Public Sub RestaurarFiltroHoja(ws As Worksheet)
    If Not gFActivo Then Exit Sub
    If gFRango = "" Then Exit Sub
    On Error Resume Next
    If ws.FilterMode Then ws.ShowAllData
    Dim rng As Range: Set rng = ws.Range(gFRango)
    Dim f As Integer
    For f = LBound(gFCampo) To UBound(gFCampo)
        If gFCampo(f) Then
            If gFTC2(f) Then
                rng.AutoFilter Field:=f, Criteria1:=gFCrit1(f), Operator:=gFOp(f), Criteria2:=gFCrit2(f)
            ElseIf gFOp(f) = xlFilterValues Or IsArray(gFCrit1(f)) Then
                rng.AutoFilter Field:=f, Criteria1:=gFCrit1(f), Operator:=xlFilterValues
            Else
                rng.AutoFilter Field:=f, Criteria1:=gFCrit1(f)
            End If
        End If
    Next f
    gFActivo = False
End Sub

Sub ProcesarTrazabilidadTotal()
    Dim wsSAP As Worksheet, wsTraz As Worksheet, wsHist As Worksheet
    Dim i As Long, lastRowSAP As Long, lastRowHist As Long
    Dim sku As String, cantNecesaria As Double, stockTotalDisp As Double
    Dim tipoMov As String, idTransaccion As String, numDoc As String, origen As String, destino As String
    Dim llaveUnica As String
    Dim listaFaltantes As String
    Dim puedeProcesar As Boolean
    Dim dictHistorial As Object
    Dim dictNecesidades As Object

    Dim contadorNuevos As Long: contadorNuevos = 0
    Dim contadorRepetidos As Long: contadorRepetidos = 0
    Dim contadorIgnorados As Long: contadorIgnorados = 0
    Dim contadorDatosInvalidos As Long: contadorDatosInvalidos = 0

    Dim rMatch As Variant

    ' 1. ASIGNACIÓN DE HOJAS
    Set wsSAP = ThisWorkbook.Sheets("SAP SALIDAS")
    Set wsTraz = ThisWorkbook.Sheets("TABLA DE TRAZABILIDAD")
    Set wsHist = ThisWorkbook.Sheets("HISTORIAL MOVIMIENTOS")

    If wsSAP.FilterMode Then wsSAP.ShowAllData
    If wsHist.FilterMode Then wsHist.ShowAllData
    ' Preservar el filtro de la TABLA DE TRAZABILIDAD: se guarda, se muestra
    ' todo para operar con seguridad y se restaura al final (ver Cleanup).
    Call GuardarFiltroHoja(wsTraz)
    If wsTraz.FilterMode Then wsTraz.ShowAllData

    Set dictHistorial = CreateObject("Scripting.Dictionary")
    Set dictNecesidades = CreateObject("Scripting.Dictionary")

    gListaDescuentosParciales = ""
    On Error GoTo Cleanup

    ' --- FASE 0: CARGAR HISTORIAL EXISTENTE Y FECHA DE ÚLTIMA ACTUALIZACIÓN ---
    Dim fechaUltimaAct As Double: fechaUltimaAct = 0
    Dim hayUltimaAct As Boolean: hayUltimaAct = False
    Dim fDocHist As Double
    lastRowHist = wsHist.Cells(wsHist.Rows.Count, "C").End(xlUp).Row
    If lastRowHist > 1 Then
        For i = 2 To lastRowHist
            idTransaccion = Trim(wsHist.Cells(i, 1).Value2 & "")
            numDoc = Trim(wsHist.Cells(i, 10).Value & "")
            sku = UCase(Trim(wsHist.Cells(i, 3).Value & ""))

            If sku <> "" Then
                llaveUnica = idTransaccion & "|" & numDoc & "|" & sku
                dictHistorial(llaveUnica) = True
            End If

            ' Fecha de última actualización = mayor FECHA DOC (col 9) del historial
            If IsDate(wsHist.Cells(i, 9).Value) Then
                fDocHist = Int(CDate(wsHist.Cells(i, 9).Value))
                If fDocHist > fechaUltimaAct Then fechaUltimaAct = fDocHist
                hayUltimaAct = True
            End If
        Next i
    End If

    lastRowSAP = wsSAP.Cells(wsSAP.Rows.Count, "D").End(xlUp).Row
    puedeProcesar = True
    listaFaltantes = ""

    ' --- FASE 0.1: SEGURO DE COBERTURA DE FECHAS ---
    ' Garantiza que la consulta pegada en SAP SALIDAS empiece, a más tardar, el
    ' mismo día de la última actualización (mayor FechaDoc del HISTORIAL MOVIMIENTOS).
    ' Así no se pierden movimientos de la tarde del último día ya actualizado.
    ' Los movimientos repetidos de ese día se descartan por la llave única.
    If hayUltimaAct Then
        Dim fechaMinSAP As Double: fechaMinSAP = 0
        Dim hayFechaSAP As Boolean: hayFechaSAP = False
        Dim fDocSAP As Double
        For i = 2 To lastRowSAP
            If IsDate(wsSAP.Cells(i, 7).Value) Then
                fDocSAP = Int(CDate(wsSAP.Cells(i, 7).Value))
                If Not hayFechaSAP Then
                    fechaMinSAP = fDocSAP: hayFechaSAP = True
                ElseIf fDocSAP < fechaMinSAP Then
                    fechaMinSAP = fDocSAP
                End If
            End If
        Next i

        ' Si hay filas pero ninguna FechaDoc legible, no se puede verificar la
        ' cobertura: se aborta (falla cerrado) para no perder movimientos.
        If Not hayFechaSAP And lastRowSAP >= 2 Then
            MsgBox "SEGURO DE FECHAS: no se pudo leer ninguna FechaDoc (col G) válida en SAP SALIDAS, " & _
                   "por lo que no se puede verificar la cobertura de fechas." & vbCrLf & _
                   "Revise el formato de la columna FechaDoc. Proceso cancelado.", _
                   vbCritical, "Fechas no legibles"
            GoTo Cleanup
        End If

        If hayFechaSAP And fechaMinSAP > fechaUltimaAct Then
            MsgBox "SEGURO DE FECHAS: la consulta pegada en SAP SALIDAS comienza el " & _
                   Format(fechaMinSAP, "dd/mm/yyyy") & ", pero la última actualización fue el " & _
                   Format(fechaUltimaAct, "dd/mm/yyyy") & "." & vbCrLf & vbCrLf & _
                   "Debe exportar los movimientos DESDE el " & Format(fechaUltimaAct, "dd/mm/yyyy") & _
                   " (inclusive) para no perder movimientos de ese día." & vbCrLf & _
                   "Los movimientos de ese día que ya están registrados NO se duplicarán." & vbCrLf & vbCrLf & _
                   "Proceso cancelado.", vbCritical, "Cobertura de fechas insuficiente"
            GoTo Cleanup
        End If
    End If

    ' --- FASE 0.5: DETECTAR CÓDIGOS INEXISTENTES Y OFRECER CREARLOS ---
    Dim dictFaltantes As Object: Set dictFaltantes = CreateObject("Scripting.Dictionary")
    Dim rawCantChk As Double
    Dim esBMPChk As Boolean
    Dim rChk As Variant
    For i = 2 To lastRowSAP
        tipoMov = UCase(GetSafeText(wsSAP.Cells(i, 1)))
        If InStr(1, tipoMov, "ENTRADA") = 0 Then
            idTransaccion = Trim(wsSAP.Cells(i, 2).Value2 & "")
            numDoc = Trim(wsSAP.Cells(i, 3).Value & "")
            sku = UCase(GetSafeText(wsSAP.Cells(i, 4)))
            llaveUnica = idTransaccion & "|" & numDoc & "|" & sku
            If Not dictHistorial.Exists(llaveUnica) Then
                If Left(sku, 3) <> "EXT" And sku <> "" And sku <> "ERROR" Then
                    origen = UCase(GetSafeText(wsSAP.Cells(i, 10)))
                    destino = UCase(GetSafeText(wsSAP.Cells(i, 11)))
                    If Not IsError(wsSAP.Cells(i, 8).Value) And IsNumeric(wsSAP.Cells(i, 8).Value) Then
                        rawCantChk = wsSAP.Cells(i, 8).Value
                    Else
                        rawCantChk = 0
                    End If
                    esBMPChk = False
                    If rawCantChk < 0 And origen = "BMP" Then esBMPChk = True
                    If rawCantChk > 0 And destino = "BMP" Then esBMPChk = True
                    If esBMPChk Then
                        rChk = BuscarFilaSKU(wsTraz, sku)
                        If IsError(rChk) Then
                            If Not dictFaltantes.Exists(sku) Then dictFaltantes.Add sku, True
                        End If
                    End If
                End If
            End If
        End If
    Next i

    If dictFaltantes.Count > 0 Then
        Dim listaFaltantesCod As String: listaFaltantesCod = ""
        Dim kF As Variant
        For Each kF In dictFaltantes.keys
            listaFaltantesCod = listaFaltantesCod & "- " & kF & vbCrLf
        Next kF

        Dim respCrear As VbMsgBoxResult
        respCrear = MsgBox("Los siguientes códigos NO existen en la TABLA DE TRAZABILIDAD:" & vbCrLf & vbCrLf & _
                           listaFaltantesCod & vbCrLf & _
                           "¿Desea crearlos automáticamente al final de la tabla?" & vbCrLf & _
                           "(Se agregarán sin stock; UM y Descripción se calcularán con las fórmulas existentes.)", _
                           vbYesNo + vbQuestion, "Códigos no encontrados")

        If respCrear = vbYes Then
            For Each kF In dictFaltantes.keys
                Call CrearCodigoEnTrazabilidad(wsTraz, CStr(kF))
            Next kF
        Else
            MsgBox "Proceso cancelado. Cree los códigos faltantes (o corríjalos en SAP SALIDAS) y vuelva a intentar.", _
                   vbExclamation, "Proceso Cancelado"
            GoTo Cleanup
        End If
    End If

    ' --- FASE 1A: AGRUPAR NECESIDADES USANDO EL SIGNO DE SAP ---
    For i = 2 To lastRowSAP
        idTransaccion = Trim(wsSAP.Cells(i, 2).Value2 & "")
        numDoc = Trim(wsSAP.Cells(i, 3).Value & "")
        tipoMov = UCase(GetSafeText(wsSAP.Cells(i, 1)))
        sku = UCase(GetSafeText(wsSAP.Cells(i, 4)))

        llaveUnica = idTransaccion & "|" & numDoc & "|" & sku

        ' Ignora cualquier texto que contenga "ENTRADA"
        If InStr(1, tipoMov, "ENTRADA") = 0 Then
            If Not dictHistorial.Exists(llaveUnica) Then

                If Left(sku, 3) <> "EXT" Then
                    origen = UCase(GetSafeText(wsSAP.Cells(i, 10)))
                    destino = UCase(GetSafeText(wsSAP.Cells(i, 11)))

                    Dim rawCant As Double
                    If Not IsError(wsSAP.Cells(i, 8).Value) And IsNumeric(wsSAP.Cells(i, 8).Value) Then
                        rawCant = wsSAP.Cells(i, 8).Value
                    Else
                        rawCant = 0
                    End If

                    If sku <> "" And sku <> "ERROR" And rawCant <> 0 Then
                        cantNecesaria = Abs(rawCant)

                        ' REGLA DE SALIDA (Signo Negativo en SAP)
                        If rawCant < 0 Then
                            If origen = "BMP" Then
                                ' Bloqueo: si el SKU tiene stock en el slot de revisión, no se procesan salidas
                                Dim bloqueadoPorRevisionSal As Boolean: bloqueadoPorRevisionSal = False
                                Dim rMatchRevSal As Variant
                                rMatchRevSal = BuscarFilaSKU(wsTraz, sku)
                                If Not IsError(rMatchRevSal) Then
                                    If ValidarStock(wsTraz.Cells(CLng(rMatchRevSal), 21)) > 0 Then
                                        bloqueadoPorRevisionSal = True
                                        puedeProcesar = False
                                        If InStr(listaFaltantes, sku & " (LOTE DE REVISIÓN OCUPADO") = 0 Then
                                            listaFaltantes = listaFaltantes & "- " & sku & " (LOTE DE REVISIÓN OCUPADO. Regularícelo primero)" & vbCrLf
                                        End If
                                    End If
                                End If

                                If Not bloqueadoPorRevisionSal Then
                                Dim loteForzadoVal As String
                                loteForzadoVal = Trim(wsSAP.Cells(i, 13).Value & "")

                                If loteForzadoVal <> "" Then
                                    ' Con lote forzado: validar el stock del lote indicado.
                                    ' Si trae fecha (LOTE | dd/mm/aaaa) se valida ese slot exacto;
                                    ' si trae solo el lote, se suman todos sus slots.
                                    Dim loteBaseV As String, fechaForzV As Double, tieneFechaV As Boolean
                                    Call SepararLoteFecha(loteForzadoVal, loteBaseV, fechaForzV, tieneFechaV)

                                    Dim rMatchLF As Variant
                                    rMatchLF = BuscarFilaSKU(wsTraz, sku)

                                    If Not IsError(rMatchLF) Then
                                        Dim rLF As Long: rLF = CLng(rMatchLF)
                                        Dim stockLoteForzado As Double: stockLoteForzado = 0
                                        Dim sLF As Integer
                                        For sLF = 1 To 5
                                            Dim colBaseLF As Integer: colBaseLF = 3 + (sLF * 3)
                                            Dim loteSlotLF As String
                                            loteSlotLF = UCase(Trim(wsTraz.Cells(rLF, colBaseLF - 1).Value & ""))
                                            If loteSlotLF = loteBaseV Then
                                                Dim okFechaLF As Boolean: okFechaLF = True
                                                If tieneFechaV Then
                                                    If IsDate(wsTraz.Cells(rLF, colBaseLF - 2).Value) Then
                                                        okFechaLF = (Int(CDate(wsTraz.Cells(rLF, colBaseLF - 2).Value)) = fechaForzV)
                                                    Else
                                                        okFechaLF = False
                                                    End If
                                                End If
                                                If okFechaLF Then stockLoteForzado = stockLoteForzado + ValidarStock(wsTraz.Cells(rLF, colBaseLF))
                                            End If
                                        Next sLF

                                        If stockLoteForzado < cantNecesaria Then
                                            puedeProcesar = False
                                            listaFaltantes = listaFaltantes & "- " & sku & _
                                                " (Lote forzado '" & loteForzadoVal & "': stock=" & stockLoteForzado & _
                                                ", necesita=" & cantNecesaria & ")" & vbCrLf
                                        End If
                                    End If
                                Else
                                    ' Sin lote forzado: sumar al diccionario para validación FIFO normal
                                    If dictNecesidades.Exists(sku) Then
                                        dictNecesidades(sku) = dictNecesidades(sku) + cantNecesaria
                                    Else
                                        dictNecesidades.Add sku, cantNecesaria
                                    End If
                                End If
                                End If
                            End If
                        End If

                        ' REGLA DE ENTRADA (Signo Positivo en SAP) = DEVOLUCIÓN
                        If rawCant > 0 Then
                            If destino = "BMP" Then
                                ' Las devoluciones van al slot de revisión y NO reponen stock FIFO;
                                ' por eso NO se descuentan de la necesidad de salidas.
                                ' Candado de Revisión Ocupado
                                rMatch = BuscarFilaSKU(wsTraz, sku)

                                If Not IsError(rMatch) Then
                                    Dim rDev As Long: rDev = CLng(rMatch)
                                    If ValidarStock(wsTraz.Cells(rDev, 21)) > 0 Then
                                        puedeProcesar = False
                                        If InStr(listaFaltantes, sku & " (LOTE DE REVISIÓN OCUPADO") = 0 Then
                                            listaFaltantes = listaFaltantes & "- " & sku & " (LOTE DE REVISIÓN OCUPADO. Regularícelo primero)" & vbCrLf
                                        End If
                                    End If
                                Else
                                    puedeProcesar = False
                                    If InStr(listaFaltantes, sku & " (NO EXISTE EN MAESTRA)") = 0 Then
                                        listaFaltantes = listaFaltantes & "- " & sku & " (NO EXISTE EN MAESTRA)" & vbCrLf
                                    End If
                                End If
                            End If
                        End If

                    End If
                End If
            End If
        End If
    Next i

    ' --- FASE 1B: VALIDAR LA NECESIDAD CONTRA EL STOCK FIFO DISPONIBLE ---
    ' Solo se consideran los 5 slots FIFO (cols 6, 9, 12, 15, 18). El slot de
    ' revisión (col 21) NO entra: el FIFO nunca descuenta de ahí.
    Dim keySKU As Variant
    For Each keySKU In dictNecesidades.keys
        sku = CStr(keySKU)
        cantNecesaria = dictNecesidades(sku)

        If cantNecesaria > 0 Then
            rMatch = BuscarFilaSKU(wsTraz, sku)

            If Not IsError(rMatch) Then
                Dim r As Long: r = CLng(rMatch)
                stockTotalDisp = ValidarStock(wsTraz.Cells(r, 6)) + ValidarStock(wsTraz.Cells(r, 9)) + _
                                 ValidarStock(wsTraz.Cells(r, 12)) + ValidarStock(wsTraz.Cells(r, 15)) + _
                                 ValidarStock(wsTraz.Cells(r, 18))

                If stockTotalDisp < cantNecesaria Then
                    puedeProcesar = False
                    listaFaltantes = listaFaltantes & "- " & sku & " (Faltan: " & (cantNecesaria - stockTotalDisp) & ")" & vbCrLf
                End If
            End If
        End If
    Next keySKU

    ' --- FASE 2: EJECUCIÓN CON CLASIFICACIÓN POR SIGNO ---
    If puedeProcesar Then
        Application.ScreenUpdating = False
        For i = 2 To lastRowSAP
            idTransaccion = Trim(wsSAP.Cells(i, 2).Value2 & "")
            numDoc = Trim(wsSAP.Cells(i, 3).Value & "")
            tipoMov = UCase(GetSafeText(wsSAP.Cells(i, 1)))
            sku = UCase(GetSafeText(wsSAP.Cells(i, 4)))

            llaveUnica = idTransaccion & "|" & numDoc & "|" & sku

            If InStr(1, tipoMov, "ENTRADA") = 0 Then
                If dictHistorial.Exists(llaveUnica) Then
                    contadorRepetidos = contadorRepetidos + 1
                Else
                    If Left(sku, 3) <> "EXT" Then
                        origen = UCase(GetSafeText(wsSAP.Cells(i, 10)))
                        destino = UCase(GetSafeText(wsSAP.Cells(i, 11)))

                        Dim operacionRealizada As Boolean: operacionRealizada = False
                        Dim cantidadInvalida As Boolean: cantidadInvalida = False

                        Dim rawCantExec As Double
                        If Not IsError(wsSAP.Cells(i, 8).Value) And IsNumeric(wsSAP.Cells(i, 8).Value) Then
                            rawCantExec = wsSAP.Cells(i, 8).Value
                        Else
                            rawCantExec = 0
                            cantidadInvalida = True
                        End If

                        If rawCantExec < 0 Then
                            If origen = "BMP" Then
                                Call EjecutarSalidaFIFO5(wsSAP, i, wsTraz, wsHist)
                                operacionRealizada = True
                            End If
                        End If

                        If rawCantExec > 0 Then
                            If destino = "BMP" Then
                                Call EjecutarDevolucionEnRevision(wsSAP, i, wsTraz, wsHist)
                                operacionRealizada = True
                            End If
                        End If

                        If operacionRealizada Then
                            contadorNuevos = contadorNuevos + 1
                        ElseIf cantidadInvalida Then
                            contadorDatosInvalidos = contadorDatosInvalidos + 1
                        Else
                            contadorIgnorados = contadorIgnorados + 1
                        End If
                    Else
                        contadorIgnorados = contadorIgnorados + 1
                    End If
                End If
            Else
                contadorIgnorados = contadorIgnorados + 1
            End If
        Next i
        Application.ScreenUpdating = True

        MsgBox "¡Proceso finalizado!" & vbCrLf & vbCrLf & _
               "Movimientos NUEVOS registrados: " & contadorNuevos & vbCrLf & _
               "Movimientos REPETIDOS (ya existían): " & contadorRepetidos & vbCrLf & _
               "Movimientos IGNORADOS (Entradas, EXT u otras bodegas): " & contadorIgnorados & vbCrLf & _
               "Filas con cantidad no numérica en SAP SALIDAS (revisar): " & contadorDatosInvalidos, _
               vbInformation, "Resumen de Ejecución"

        ' Aviso de descuentos parciales / líneas no descontadas
        If gListaDescuentosParciales <> "" Then
            MsgBox "ATENCIÓN: las siguientes salidas NO se descontaron completas " & _
                   "(stock insuficiente al momento de ejecutarlas):" & vbCrLf & vbCrLf & _
                   gListaDescuentosParciales & vbCrLf & _
                   "Revise el stock y el orden cronológico de los movimientos.", _
                   vbExclamation, "Descuentos parciales"
        End If
        Call OrdenarYMostrarHistorial(wsHist)
    Else
        MsgBox "ERROR: El proceso se detuvo por las siguientes validaciones:" & vbCrLf & vbCrLf & _
                listaFaltantes, vbCritical, "Validación de Movimientos"
    End If

Cleanup:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Error inesperado (" & Err.Number & "): " & Err.Description & vbCrLf & _
               "El proceso se detuvo. Verifique los datos y, si persiste, contacte a Pablo Ríos.", _
               vbCritical, "Error"
    End If
    Call RestaurarFiltroHoja(wsTraz)
End Sub

' =========================================================================
' --- FUNCIONES AUXILIARES ---
' =========================================================================

Function GetSafeText(celda As Range) As String
    If IsError(celda.Value) Then
        GetSafeText = "ERROR"
    Else
        GetSafeText = Trim(celda.Value & "")
    End If
End Function

Function ValidarStock(celda As Range) As Double
    If IsError(celda.Value) Or Not IsNumeric(celda.Value) Then
        ValidarStock = 0
    Else
        ValidarStock = celda.Value
    End If
End Function

Function BuscarFilaSKU(wsTraz As Worksheet, codigo As String) As Variant
    Dim r As Variant
    r = Application.Match(codigo, wsTraz.Columns("A"), 0)
    If IsError(r) And IsNumeric(codigo) Then
        r = Application.Match(CDbl(codigo), wsTraz.Columns("A"), 0)
    End If
    BuscarFilaSKU = r
End Function

' Separa el valor de "Lote Forzado" en lote y (opcionalmente) fecha.
' Acepta formatos: "LOTE", "LOTE | dd/mm/aaaa" o "LOTE|dd/mm/aaaa".
' Devuelve loteBase en mayúsculas; tieneFecha=True solo si la parte de fecha es válida.
Sub SepararLoteFecha(ByVal valor As String, ByRef loteBase As String, _
                     ByRef fechaForzada As Double, ByRef tieneFecha As Boolean)
    Dim p As Long
    loteBase = UCase(Trim(valor))
    fechaForzada = 0
    tieneFecha = False
    p = InStr(valor, "|")
    If p > 0 Then
        Dim parteLote As String, parteFecha As String
        parteLote = Trim(Left(valor, p - 1))
        parteFecha = Trim(Mid(valor, p + 1))
        loteBase = UCase(parteLote)
        If IsDate(parteFecha) Then
            fechaForzada = Int(CDate(parteFecha))
            tieneFecha = True
        End If
    End If
End Sub

Sub CrearCodigoEnTrazabilidad(wsT As Worksheet, codigo As String)
    ' Crea un código nuevo al final de la TABLA DE TRAZABILIDAD copiando la fila
    ' superior (para heredar formato y las fórmulas de UM/Descripción) y dejando
    ' los slots de lote vacíos (un código nuevo no tiene stock).
    Dim ultFila As Long
    ultFila = wsT.Cells(wsT.Rows.Count, 1).End(xlUp).Row
    Dim nuevaFila As Long: nuevaFila = ultFila + 1

    ' Copiar A:AC de la fila superior a la fila nueva (formato + fórmulas + valores).
    ' Se llega hasta AC para heredar las fórmulas de TOTAL, SISTEMA, ESTADO, Salidas, etc.
    wsT.Range(wsT.Cells(ultFila, 1), wsT.Cells(ultFila, 29)).Copy
    wsT.Cells(nuevaFila, 1).PasteSpecial Paste:=xlPasteAll
    Application.CutCopyMode = False

    ' Poner el código nuevo en la columna A (respetando si es numérico o texto)
    If IsNumeric(codigo) Then
        wsT.Cells(nuevaFila, 1).Value = CDbl(codigo)
    Else
        wsT.Cells(nuevaFila, 1).Value = codigo
    End If

    ' Vaciar los slots de lote (columnas D a U): un código nuevo no tiene stock
    wsT.Range(wsT.Cells(nuevaFila, 4), wsT.Cells(nuevaFila, 21)).ClearContents
End Sub

Sub EjecutarSalidaFIFO5(wsS As Worksheet, filaS As Long, wsT As Worksheet, wsH As Worksheet)
    Dim sku As String: sku = UCase(GetSafeText(wsS.Cells(filaS, 4)))
    Dim cantRestante As Double
    Dim loteForzado As String

    If Not IsError(wsS.Cells(filaS, 8).Value) And IsNumeric(wsS.Cells(filaS, 8).Value) Then
        cantRestante = Abs(wsS.Cells(filaS, 8).Value)
    Else
        cantRestante = 0
    End If

    ' Leer el lote forzado de la columna M (col 13). Puede venir como "LOTE" o "LOTE | dd/mm/aaaa".
    loteForzado = Trim(wsS.Cells(filaS, 13).Value & "")

    Dim rMatch As Variant
    rMatch = BuscarFilaSKU(wsT, sku)
    If IsError(rMatch) Then Exit Sub

    Dim r As Long: r = CLng(rMatch)

    ' ==============================================================
    ' MODO LOTE FORZADO (excepción al FEFO):
    ' Si se indica "LOTE | fecha", se descuenta exactamente de ese slot.
    ' Si se indica solo "LOTE" y está en varios slots, se descuenta empezando
    ' por el de MÁS vida útil (vencimiento más lejano).
    ' Si el lote indicado no alcanza la salida, NO se mueve nada y se avisa.
    ' ==============================================================
    If loteForzado <> "" Then
        Dim loteBase As String, fechaForz As Double, tieneFechaF As Boolean
        Call SepararLoteFecha(loteForzado, loteBase, fechaForz, tieneFechaF)

        Dim s As Integer
        Dim nMatch As Integer: nMatch = 0
        Dim idxMatch(1 To 5) As Integer
        Dim fechaMatch(1 To 5) As Double
        Dim tieneFecha(1 To 5) As Boolean
        Dim totalLote As Double: totalLote = 0

        ' 1) Recolectar los slots que coinciden con el lote (y la fecha si se indicó)
        For s = 1 To 5
            Dim colBaseC As Integer: colBaseC = 3 + (s * 3) ' 6, 9, 12, 15, 18
            Dim loteSlotC As String
            loteSlotC = UCase(Trim(wsT.Cells(r, colBaseC - 1).Value & ""))
            If loteSlotC = loteBase Then
                Dim okFechaC As Boolean: okFechaC = True
                If tieneFechaF Then
                    If IsDate(wsT.Cells(r, colBaseC - 2).Value) Then
                        okFechaC = (Int(CDate(wsT.Cells(r, colBaseC - 2).Value)) = fechaForz)
                    Else
                        okFechaC = False
                    End If
                End If
                If okFechaC Then
                    Dim cantSlotC As Double: cantSlotC = ValidarStock(wsT.Cells(r, colBaseC))
                    If cantSlotC > 0 Then
                        nMatch = nMatch + 1
                        idxMatch(nMatch) = s
                        totalLote = totalLote + cantSlotC
                        If IsDate(wsT.Cells(r, colBaseC - 2).Value) Then
                            fechaMatch(nMatch) = CDbl(CDate(wsT.Cells(r, colBaseC - 2).Value))
                            tieneFecha(nMatch) = True
                        Else
                            fechaMatch(nMatch) = 0
                            tieneFecha(nMatch) = False
                        End If
                    End If
                End If
            End If
        Next s

        ' 2) El lote (o lote+fecha) no existe con stock en ningún slot
        If nMatch = 0 Then
            MsgBox "ERROR: El lote forzado '" & loteForzado & "' no se encontró con stock en los slots de " & sku & ".", _
                   vbCritical, "Lote Forzado No Encontrado"
            Exit Sub
        End If

        ' 3) El lote indicado no alcanza para cubrir toda la salida: NO mover nada y avisar
        If totalLote < cantRestante Then
            gListaDescuentosParciales = gListaDescuentosParciales & "- " & sku & _
                " (fila " & filaS & ", lote forzado " & loteForzado & "): el lote tiene " & totalLote & _
                " y se necesitan " & cantRestante & "; NO se descontó nada de esta línea." & vbCrLf
            Exit Sub
        End If

        ' 4) Ordenar los slots coincidentes por vencimiento DESCENDENTE (más vida útil primero).
        '    Los slots sin fecha válida quedan al final. (Si se indicó fecha, suele haber un solo slot.)
        Dim a As Integer, b As Integer, ti As Integer, tf As Double, tb As Boolean
        For a = 1 To nMatch - 1
            For b = 1 To nMatch - a
                Dim debeSwap As Boolean: debeSwap = False
                If tieneFecha(b) And tieneFecha(b + 1) Then
                    If fechaMatch(b) < fechaMatch(b + 1) Then debeSwap = True
                ElseIf Not tieneFecha(b) And tieneFecha(b + 1) Then
                    debeSwap = True
                End If
                If debeSwap Then
                    ti = idxMatch(b):   idxMatch(b) = idxMatch(b + 1):     idxMatch(b + 1) = ti
                    tf = fechaMatch(b): fechaMatch(b) = fechaMatch(b + 1): fechaMatch(b + 1) = tf
                    tb = tieneFecha(b): tieneFecha(b) = tieneFecha(b + 1): tieneFecha(b + 1) = tb
                End If
            Next b
        Next a

        ' 5) Descontar en ese orden hasta cubrir la cantidad
        Dim k As Integer
        For k = 1 To nMatch
            If cantRestante <= 0 Then Exit For
            s = idxMatch(k)
            Dim colBaseD As Integer: colBaseD = 3 + (s * 3)
            Dim cantSlotD As Double: cantSlotD = ValidarStock(wsT.Cells(r, colBaseD))
            Dim tomarF As Double
            If cantRestante >= cantSlotD Then
                tomarF = cantSlotD
                wsT.Cells(r, colBaseD).Value = ""
                wsT.Cells(r, colBaseD - 1).Value = ""
                wsT.Cells(r, colBaseD - 2).Value = ""
            Else
                tomarF = cantRestante
                wsT.Cells(r, colBaseD).Value = cantSlotD - cantRestante
            End If
            Call RegistrarEnHistorial(wsS, filaS, wsH, loteBase, tomarF, "SALIDA")
            cantRestante = cantRestante - tomarF
        Next k

        Call CompactarSlots(wsT, r)
        Exit Sub  ' Salir siempre después del modo forzado
    End If

    ' ==============================================================
    ' MODO FIFO NORMAL (sin lote forzado)
    ' ==============================================================
    Do While cantRestante > 0
        Dim stockL1 As Double: stockL1 = ValidarStock(wsT.Cells(r, 6))
        Dim loteL1 As String: loteL1 = GetSafeText(wsT.Cells(r, 5))

        If stockL1 <= 0 Then
            ' Desplazar slots hasta encontrar uno con stock real o agotar los 5 slots
            Dim intentoShift As Integer
            For intentoShift = 1 To 4
                wsT.Range(wsT.Cells(r, 4), wsT.Cells(r, 6)).Value = wsT.Range(wsT.Cells(r, 7), wsT.Cells(r, 9)).Value
                wsT.Range(wsT.Cells(r, 7), wsT.Cells(r, 9)).Value = wsT.Range(wsT.Cells(r, 10), wsT.Cells(r, 12)).Value
                wsT.Range(wsT.Cells(r, 10), wsT.Cells(r, 12)).Value = wsT.Range(wsT.Cells(r, 13), wsT.Cells(r, 15)).Value
                wsT.Range(wsT.Cells(r, 13), wsT.Cells(r, 15)).Value = wsT.Range(wsT.Cells(r, 16), wsT.Cells(r, 18)).Value
                wsT.Range(wsT.Cells(r, 16), wsT.Cells(r, 18)).ClearContents

                stockL1 = ValidarStock(wsT.Cells(r, 6))
                loteL1 = GetSafeText(wsT.Cells(r, 5))

                If stockL1 > 0 Then Exit For
            Next intentoShift

            ' El slot de revisión (col 20-21) no se usa como respaldo: una salida
            ' nunca debería llegar aquí si el SKU tiene stock en revisión (ver bloqueo en Fase 1A)
            If stockL1 <= 0 Then Exit Do
        End If

        Dim cantARestar As Double
        If cantRestante >= stockL1 Then
            cantARestar = stockL1
            cantRestante = cantRestante - stockL1
            wsT.Cells(r, 6).Value = 0
        Else
            cantARestar = cantRestante
            wsT.Cells(r, 6).Value = stockL1 - cantRestante
            cantRestante = 0
        End If

        Call RegistrarEnHistorial(wsS, filaS, wsH, loteL1, cantARestar, "SALIDA")
    Loop

    ' Si quedó cantidad sin descontar (stock insuficiente), registrar el faltante para avisar al final
    If cantRestante > 0 Then
        gListaDescuentosParciales = gListaDescuentosParciales & "- " & sku & _
            " (fila " & filaS & "): faltaron " & cantRestante & " sin descontar (stock insuficiente)" & vbCrLf
    End If

    ' Compactar slots después del FIFO para eliminar huecos
    Call CompactarSlots(wsT, r)
End Sub

Sub EjecutarDevolucionEnRevision(wsS As Worksheet, filaS As Long, wsT As Worksheet, wsH As Worksheet)
    Dim sku As String: sku = GetSafeText(wsS.Cells(filaS, 4))
    Dim cantDevuelta As Double

    If Not IsError(wsS.Cells(filaS, 8).Value) And IsNumeric(wsS.Cells(filaS, 8).Value) Then
        cantDevuelta = Abs(wsS.Cells(filaS, 8).Value)
    Else
        cantDevuelta = 0
    End If

    Dim rMatch As Variant
    rMatch = BuscarFilaSKU(wsT, sku)
    If IsError(rMatch) Then Exit Sub
    Dim r As Long: r = CLng(rMatch)

    Dim colCantDev As Integer: colCantDev = 21
    wsT.Cells(r, colCantDev).Value = ValidarStock(wsT.Cells(r, colCantDev)) + cantDevuelta
    wsT.Cells(r, colCantDev - 1).Value = "EN REVISIÓN"

    Call RegistrarEnHistorial(wsS, filaS, wsH, "EN REVISIÓN", cantDevuelta, "DEVOLUCIÓN")
End Sub

Sub RegistrarEnHistorial(wsS As Worksheet, filaS As Long, wsH As Worksheet, loteAfectado As String, cantProcesada As Double, tipoAccion As String)
    Dim fH As Long: fH = wsH.Cells(wsH.Rows.Count, "C").End(xlUp).Row + 1

    wsH.Cells(fH, 1).Value = wsS.Cells(filaS, 2).Value2
    wsH.Cells(fH, 2).Value = tipoAccion & " (" & wsS.Cells(filaS, 1).Value & ")"
    wsH.Cells(fH, 3).Value = wsS.Cells(filaS, 4).Value
    wsH.Cells(fH, 4).Value = wsS.Cells(filaS, 5).Value
    wsH.Cells(fH, 5).Value = loteAfectado
    wsH.Cells(fH, 6).Value = cantProcesada
    wsH.Cells(fH, 7).Value = wsS.Cells(filaS, 10).Value
    wsH.Cells(fH, 8).Value = wsS.Cells(filaS, 11).Value
    wsH.Cells(fH, 9).Value = wsS.Cells(filaS, 7).Value
    wsH.Cells(fH, 10).Value = wsS.Cells(filaS, 3).Value
End Sub

Sub CompactarSlots(wsT As Worksheet, r As Long)
    ' Elimina huecos entre slots moviendo los lotes con stock hacia adelante
    ' Trabaja solo sobre los 5 slots normales (columnas 4-18), no toca el slot de revisión (col 20-21)

    Const NUM_SLOTS As Integer = 5
    Dim slotFecha(1 To NUM_SLOTS) As Variant
    Dim slotLote(1 To NUM_SLOTS) As String
    Dim slotCant(1 To NUM_SLOTS) As Double

    Dim s As Integer
    Dim colBase As Integer

    ' Leer los 5 slots en arrays
    For s = 1 To NUM_SLOTS
        colBase = 3 + (s * 3) ' 6, 9, 12, 15, 18
        slotFecha(s) = wsT.Cells(r, colBase - 2).Value
        slotLote(s) = Trim(wsT.Cells(r, colBase - 1).Value & "")
        If IsNumeric(wsT.Cells(r, colBase).Value) Then
            slotCant(s) = wsT.Cells(r, colBase).Value
        Else
            slotCant(s) = 0
        End If
    Next s

    ' Compactar: mover slots con contenido hacia adelante, dejar vacíos al final
    Dim tmpFecha As Variant, tmpLote As String, tmpCant As Double
    Dim i As Integer, j As Integer

    For i = 1 To NUM_SLOTS - 1
        For j = i + 1 To NUM_SLOTS
            ' Si el slot i está vacío y el slot j tiene contenido, intercambiar
            If (slotCant(i) = 0 Or slotLote(i) = "") And _
               (slotCant(j) > 0 And slotLote(j) <> "") Then

                tmpFecha = slotFecha(i): slotFecha(i) = slotFecha(j): slotFecha(j) = tmpFecha
                tmpLote = slotLote(i):   slotLote(i) = slotLote(j):   slotLote(j) = tmpLote
                tmpCant = slotCant(i):   slotCant(i) = slotCant(j):   slotCant(j) = tmpCant
                Exit For ' Encontró el primero con contenido, pasar al siguiente hueco
            End If
        Next j
    Next i

    ' Escribir los arrays de vuelta a la hoja
    For s = 1 To NUM_SLOTS
        colBase = 3 + (s * 3)
        wsT.Cells(r, colBase - 2).Value = slotFecha(s)
        wsT.Cells(r, colBase - 1).Value = slotLote(s)
        wsT.Cells(r, colBase).Value = IIf(slotCant(s) = 0, "", slotCant(s))
    Next s
End Sub

' Ordena HISTORIAL MOVIMIENTOS por FECHA DOC (columna I) de mas antiguo a mas
' reciente y deja la vista en los ultimos movimientos (al fondo de la lista).
' Es presentacion pura: reordena filas y mueve la vista, no altera datos.
' Protegida con On Error Resume Next para no afectar el proceso.
Sub OrdenarYMostrarHistorial(wsH As Worksheet)
    On Error Resume Next
    Dim ultFila As Long, ultCol As Long
    ultFila = wsH.Cells(wsH.Rows.Count, "C").End(xlUp).Row
    If ultFila >= 3 Then
        ultCol = wsH.Cells(1, wsH.Columns.Count).End(xlToLeft).Column
        If ultCol < 10 Then ultCol = 10
        With wsH.Sort
            .SortFields.Clear
            .SortFields.Add Key:=wsH.Range(wsH.Cells(2, 9), wsH.Cells(ultFila, 9)), _
                            SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SetRange wsH.Range(wsH.Cells(1, 1), wsH.Cells(ultFila, ultCol))
            .Header = xlYes
            .MatchCase = False
            .Orientation = xlTopToBottom
            .Apply
            .SortFields.Clear
        End With
    End If

    ' Dejar la vista en los ultimos movimientos (al fondo de la lista)
    wsH.Activate
    ultFila = wsH.Cells(wsH.Rows.Count, "C").End(xlUp).Row
    If ultFila < 1 Then ultFila = 1
    wsH.Cells(ultFila, 1).Select
    Dim filasVis As Long
    filasVis = ActiveWindow.VisibleRange.Rows.Count
    If filasVis < 1 Then filasVis = 1
    ActiveWindow.ScrollRow = Application.WorksheetFunction.Max(1, ultFila - filasVis + 2)
End Sub
