# Sistema de Trazabilidad de Bodega BMP

Sistema en VBA/Excel que controla la trazabilidad de stock de la bodega BMP, combinando datos exportados desde SAP Business One (SAPB1) con registro manual de facturas. Gestiona ingresos de lotes, salidas por movimientos y devoluciones, siguiendo el principio FEFO.

## Principio fundamental: FEFO

El sistema opera bajo FEFO (First Expired, First Out): toda salida descuenta del lote con la fecha de vencimiento más próxima. Los slots de lotes se mantienen siempre ordenados por fecha de vencimiento ascendente. Cualquier cambio en la lógica de ingreso o salida debe preservar este ordenamiento.

## Estructura del archivo Excel

Hojas principales:
- **TABLA DE TRAZABILIDAD**: maestra de SKUs y su stock por lotes. Columna A = código SKU. Cada SKU tiene 5 slots de lote más un slot de revisión.
- **STOCK**: se pega el informe de stock de SAPB1 (bodega BMP) en la celda A1.
- **SAP SALIDAS**: se pegan los movimientos exportados de SAPB1. Tiene columna "Lote Forzado" (columna M) para excepciones al FEFO.
- **Ingreso Lotes**: formulario de ingreso masivo de lotes desde factura.
- **HISTORIAL INGRESOS**: registro de cada ingreso de lote.
- **HISTORIAL MOVIMIENTOS**: registro de cada salida/devolución procesada.
- **Códigos - Nombres**: lista concatenada "código - descripción" usada por la validación de datos del formulario de ingreso.

### Estructura de slots en TABLA DE TRAZABILIDAD

Cada SKU (una fila) tiene 5 slots de lote. Cada slot ocupa 3 columnas consecutivas: Fecha de vencimiento, Lote, Cantidad. Las columnas base de cantidad son 6, 9, 12, 15, 18 (fórmula: colBase = 3 + slot*3). Dentro de cada slot: Fecha = colBase-2, Lote = colBase-1, Cantidad = colBase.

El slot de revisión está en las columnas 20 (lote) y 21 (cantidad), destacadas en rojo (columnas S, T, U). Almacena devoluciones que requieren verificación física manual antes de regularizarse. Mientras tenga stock, bloquea nuevos movimientos del SKU.

## Estructura del código VBA

- **Modulo1**: ingreso de lotes. Contiene `RegistrarIngresosMasivos` (lee encabezado y tabla del formulario, valida en dos pasadas: primero valida todo sin escribir, y solo si todo pasa, ejecuta), `ProcesarUnLote` (procesa un lote individual: consolida por lote+fecha, busca slot libre, ordena por vencimiento, escribe y registra en historial) y `ValidarEspacioDisponible` (verifica si hay slot libre o coincidencia lote+fecha sin escribir nada).
- **Modulo2**: procesamiento de movimientos. Contiene `ProcesarTrazabilidadTotal` (motor principal en 3 fases: carga historial, agrupa necesidades netas validando, ejecuta), `EjecutarSalidaFIFO5` (descuenta por FEFO o por lote forzado), `EjecutarDevolucionEnRevision`, `RegistrarEnHistorial`, `CompactarSlots` (elimina huecos entre slots tras consumir uno intermedio) y las funciones auxiliares `GetSafeText` y `ValidarStock`.
- **Código de hoja "Ingreso Lotes"**: evento `Worksheet_Change` que limpia el texto " - descripción" dejando solo el código al seleccionar de la validación de datos en columna A (filas 10+) y en B2.

## Reglas de negocio clave

- **Consolidación de lotes**: al ingresar, si coinciden lote Y fecha de vencimiento exactamente, se suma al slot existente. Si el lote es igual pero la fecha distinta, se trata como slot separado (vienen lotes iguales con fechas distintas).
- **Cantidad a registrar en ingresos**: es la columna F (CANT KG, valor ya convertido), NO la columna C (cantidad original de factura). Las columnas E, F, G tienen fórmulas y no deben borrarse al limpiar.
- **Limpieza tras ingreso exitoso**: limpiar solo A:D de la tabla (filas 10+) y el encabezado B2:B4. Las celdas del encabezado son combinadas (B hasta G), usar `.MergeArea.ClearContents`. B5 (Fecha Recepción) es fija y va como Fecha Ingreso en el historial.
- **Validación atómica de ingresos**: si cualquier fila falla la validación previa, NO se ingresa ninguna (todo o nada).
- **Lote forzado (salidas)**: la columna M de SAP SALIDAS normalmente está vacía (usa FEFO). Si tiene un lote, la salida descuenta exclusivamente de ese slot. Estos movimientos deben ingresarse apartados en SAPB1, sin mezclar con traspasos FEFO.
- **Llave única de movimientos**: idTransaccion | numDoc | SKU evita procesar duplicados desde HISTORIAL MOVIMIENTOS.
- **Códigos EXT y ENTRADA**: se ignoran en el procesamiento de salidas.
- **Columnas grises**: contienen fórmulas o cálculos automáticos, no deben modificarse.

## Convenciones al editar código

- Mantener el ordenamiento FEFO de los slots en cualquier operación que toque la tabla.
- Trabajar los slots en arrays en memoria y escribir a la hoja una sola vez al final (evita lecturas/escrituras intercaladas inconsistentes).
- Preservar las funciones auxiliares `GetSafeText` y `ValidarStock` que blindan contra celdas con error o no numéricas.
- Al detectar lotes llenos o un error desconocido, el sistema avisa y el usuario contacta a Pablo Ríos.
- Las cantidades de SAP usan el signo para clasificar: negativo = salida (origen BMP), positivo = devolución (destino BMP).

## Alcance futuro

Se prevé agregar reportería y un dashboard. Posibles direcciones: indicadores de lotes próximos a vencer, valorizado de inventario, historial de movimientos consultable, alertas de slots en revisión sin regularizar. Mantener la lógica de datos separada de la presentación para facilitar esto.

## Flujo operativo diario (referencia)

1. Actualizar STOCK desde SAPB1 (Informe de stocks en almacén, bodega BMP, sin filtros, pegar en A1).
2. Ingresar factura y lotes en el formulario; agregar manualmente a la maestra los SKU nuevos.
3. Procesar movimientos: pegar consulta de SAPB1 en SAP SALIDAS, botón Ingresar Movimientos.
4. Análisis final: filtrar columna ESTADO por "ERROR" y revisar devoluciones en columnas S, T, U.
