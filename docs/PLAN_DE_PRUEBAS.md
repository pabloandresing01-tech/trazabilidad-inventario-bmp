# Plan de pruebas — Correcciones Trazabilidad BMP (24/06/2026)

> **Antes de empezar**
> 1. Trabaja sobre una **COPIA** del `.xlsm` (no en producción).
> 2. Reimporta `Módulo1.bas` y `Módulo2.bas` en esa copia y haz **Depuración → Compilar VBAProject** (debe compilar sin errores).
> 3. Crea un SKU de prueba **`TEST001`**: en `TABLA DE TRAZABILIDAD`, en la primera fila vacía bajo la última, escribe `TEST001` en la columna A. Los slots se llenan en estas celdas (déjalas todas vacías salvo lo que pida cada test):
>    - Slot 1: **D**=fecha venc, **E**=lote, **F**=cantidad
>    - Slot 2: **G**=fecha, **H**=lote, **I**=cantidad
>    - Slot 3: **J**=fecha, **K**=lote, **L**=cantidad
>    - Slot 4: **M**=fecha, **N**=lote, **O**=cantidad
>    - Slot 5: **P**=fecha, **Q**=lote, **R**=cantidad
>    - Slot de revisión: **T**=lote, **U**=cantidad
>    (las columnas grises de fórmula pueden mostrar error/blanco; no afecta la prueba)
> 4. En `SAP SALIDAS`, los datos van desde la fila 2. Columnas: **A**=TipoMovimiento (usa "Traslado", que NO contiene "ENTRADA"), **B**=ID_Transaccion (número único por fila), **C**=NumeroDocumento, **D**=SKU, **E**=ItemName, **G**=FechaDoc, **H**=Cantidad (negativa=salida, positiva=devolución), **J**=Origen, **K**=Destino, **M**=Lote Forzado.
> 5. **FechaDoc (col G)**: salvo el Test E, usa una fecha **igual o posterior** a la última actualización (p. ej. la fecha de hoy) para que el seguro de fechas no bloquee.
> 6. Macro de movimientos = `ProcesarTrazabilidadTotal` (botón "Ingresar Movimientos"). Macro de ingreso = `RegistrarIngresosMasivos`. Entre pruebas, usa "Limpiar Movimientos" para vaciar `SAP SALIDAS`.

---

## Test A — Ingreso atómico acumulado (Fix 3.1) — `RegistrarIngresosMasivos`

### A1. Bloqueo cuando dos lotes nuevos no caben (caso clave)
**Setup:** En `TEST001` deja **4 slots ocupados** y **1 libre** (Slot 1..4 con cualquier lote/fecha/cant > 0; Slot 5 vacío).
En `Ingreso Lotes`: B2=fecha factura, B3=proveedor, B4=N° factura, B5=fecha recepción. En la tabla (fila 10 y 11) dos lotes **nuevos distintos** del mismo SKU:
- Fila 10: A=`TEST001`, B=`LOTE-NUEVO-1`, D=`01/01/2028`, F=`10`
- Fila 11: A=`TEST001`, B=`LOTE-NUEVO-2`, D=`01/02/2028`, F=`10`

**Esperado (corregido):** se detiene en validación con "...los 5 slots se llenan con los lotes de este mismo ingreso (sin espacio)" para la fila 11. **No se ingresa nada** (revisa que los slots de `TEST001` queden igual y `HISTORIAL INGRESOS` sin filas nuevas).
**Antes:** ingresaba el primero y descartaba el segundo en silencio mostrando "ÉXITO".

### A2. Camino feliz (2 slots libres)
**Setup:** `TEST001` con 3 slots ocupados, 2 libres. Mismos dos lotes nuevos de A1.
**Esperado:** "PROCESO FINALIZADO CON ÉXITO – SKUs ingresados: 2"; ambos slots se llenan, ordenados por fecha venc ascendente; 2 filas en `HISTORIAL INGRESOS`; formulario limpio.

### A3. Consolidación (mismo lote + misma fecha)
**Setup:** `TEST001` con 4 ocupados y 1 libre; uno de los slots ocupados = lote `LOTE-C`, fecha `01/03/2027`, cant `5`.
En el formulario, fila 10: A=`TEST001`, B=`LOTE-C`, D=`01/03/2027`, F=`7`.
**Esperado:** no consume slot nuevo; el slot existente pasa de 5 a **12**; "ÉXITO – 1".

---

## Test B — Validación neta vs. ejecución (Fix 1.1) y faltante (Fix 1.2) — `ProcesarTrazabilidadTotal`

### B1. Salida mayor al stock se bloquea
**Setup:** `TEST001` con un solo slot: D=`01/01/2027`, E=`L1`, F=`100`. Revisión (T,U) vacía.
`SAP SALIDAS` fila 2: A=`Traslado`, B=`9001`, C=`D1`, D=`TEST001`, G=hoy, H=`-150`, J=`BMP`, K=`PP1`.
**Esperado:** "ERROR... se detuvo... TEST001 (Faltan: 50)". Stock intacto (sigue 100), `HISTORIAL MOVIMIENTOS` sin filas nuevas.

### B2. Salida exacta procesa
**Setup:** igual a B1 pero H=`-100`.
**Esperado:** "¡Proceso finalizado! NUEVOS: 1". Slot queda en 0 (vaciado), 1 fila en `HISTORIAL MOVIMIENTOS` con cantidad 100.

### B3. Devolución ya NO compensa una salida en el mismo lote (caso clave 1.1)
**Setup:** `TEST001` con un slot: D=`01/01/2027`, E=`L1`, F=`100`. Revisión vacía.
`SAP SALIDAS`:
- Fila 2: A=`Traslado`, B=`9002`, C=`D2`, D=`TEST001`, G=hoy, H=`-150`, J=`BMP`, K=`PP1`
- Fila 3: A=`Traslado`, B=`9003`, C=`D3`, D=`TEST001`, G=hoy, H=`120`, J=`PP1`, K=`BMP`

**Esperado (corregido):** se bloquea con "TEST001 (Faltan: 50)" (valida la salida 150 contra el stock FIFO 100, **sin** restar la devolución). Nada se procesa.
**Antes:** neto 150−120=30 ≤ 100 → procesaba, descontaba solo 100 (perdía 50 en silencio) y mandaba 120 a revisión.

---

## Test C — Aviso de descuento parcial / red de seguridad (Fix 1.2) — `ProcesarTrazabilidadTotal`
**Setup:** `TEST001` con un slot: D=`01/01/2027`, E=`LOTEX`, F=`100`.
`SAP SALIDAS` (dos salidas que fuerzan el MISMO lote):
- Fila 2: A=`Traslado`, B=`9101`, C=`D4`, D=`TEST001`, G=hoy, H=`-60`, J=`BMP`, K=`PP1`, **M=`LOTEX`**
- Fila 3: A=`Traslado`, B=`9102`, C=`D5`, D=`TEST001`, G=hoy, H=`-60`, J=`BMP`, K=`PP1`, **M=`LOTEX`**

**Esperado:** la fila 2 descuenta 60 (LOTEX queda en 40). La fila 3 pide 60 pero ya solo quedan 40 de LOTEX, así que **NO descuenta nada de esa línea** (regla "todo o nada" del lote forzado) y aparece el **segundo `MsgBox`**: "ATENCIÓN: ... TEST001 (fila 3, lote forzado LOTEX): el lote tiene 40 y se necesitan 60; NO se descontó nada de esta línea." Resultado final: slot LOTEX = 40; historial con **1 fila** (60).
*(Nota: la validación previa mira el stock total del lote por línea de forma independiente, por eso ambas pasan validación y la guarda de ejecución es la que protege en runtime.)*

---

## Test D — Lote forzado en dos slots: respeta MÁS vida útil primero (Fix 1.3 + regla de orden) — `ProcesarTrazabilidadTotal`
**Setup:** `TEST001` con el mismo lote en dos slots con distinta fecha:
- Slot 1: D=`01/01/2027` (menos vida útil), E=`LOTEY`, F=`30`
- Slot 2: G=`01/06/2027` (más vida útil), H=`LOTEY`, I=`50`

`SAP SALIDAS` fila 2: A=`Traslado`, B=`9201`, C=`D6`, D=`TEST001`, G=hoy, H=`-70`, J=`BMP`, K=`PP1`, **M=`LOTEY`**.
**Esperado (corregido):** descuenta **primero** del slot de **más vida útil** (Slot 2, venc 01/06/2027): toma 50 (lo vacía), y luego 20 del Slot 1 (venc 01/01/2027, queda 10). **Dos filas** en `HISTORIAL MOVIMIENTOS` (50 y 20). Es decir, **NO** descuenta el de vencimiento más próximo primero.
**Antes (el bug que reportaste):** descontaba siguiendo el FEFO (el de menos vida útil primero), ignorando que el lote forzado debe saltarse el FEFO.

### D3. Elegir el vencimiento exacto desde el desplegable (lote + fecha)
**Setup:** igual que D (LOTEY en Slot1 venc 01/01/2027=30 y Slot2 venc 01/06/2027=50).
En `SAP SALIDAS` fila 2 pon la salida `-25` y, en la celda **M**, **haz clic** para abrir el desplegable: ahora debe mostrar **dos** opciones diferenciadas: `LOTEY | 01/01/2027` y `LOTEY | 01/06/2027`. Elige **`LOTEY | 01/01/2027`** (el de MENOS vida útil, a propósito).
**Esperado:** descuenta los 25 **del slot 01/01/2027** (queda 5 ahí) y **NO** toca el de 01/06/2027. Respeta exactamente el vencimiento que elegiste.
*(Si en cambio eliges `LOTEY | 01/06/2027`, debe descontar de ese y dejar intacto el de 01/01/2027.)*

### D2. Lote forzado que NO alcanza → no mueve nada (regla "todo o nada")
**Setup:** igual que D pero la salida es `-100` (el lote LOTEY total = 80).
**Esperado:** se bloquea en validación ("Lote forzado 'LOTEY': stock=80, necesita=100"); nada se procesa. (Si por algún motivo llegara a ejecución, la guarda interna tampoco descontaría nada y avisaría.)

---

## Test E — Seguro de fechas falla cerrado (Fix 2.1) — `ProcesarTrazabilidadTotal`
**Setup:** `SAP SALIDAS` con 1–2 filas válidas (SKU, cantidad, etc.) pero con la **columna G (FechaDoc) vacía** (o un texto no-fecha como `xx`) en todas las filas.
**Esperado:** "SEGURO DE FECHAS: no se pudo leer ninguna FechaDoc (col G) válida... Proceso cancelado." Nada se procesa.
*(Requiere que `HISTORIAL MOVIMIENTOS` ya tenga datos, que es el caso real.)*

### E2. Seguro de cobertura (regresión del seguro existente)
**Setup:** FechaDoc de todas las filas = una fecha **posterior** a la última actualización (deja un "hueco").
**Esperado:** "SEGURO DE FECHAS: la consulta... comienza el ... pero la última actualización fue el ... Proceso cancelado."

---

## Test F — Mensaje de revisión no duplicado (Fix 2.5) — `ProcesarTrazabilidadTotal`
**Setup:** `TEST001` con stock en revisión: T=`EN REVISIÓN`, U=`5`. Además un slot normal con stock.
`SAP SALIDAS` dos salidas del mismo SKU:
- Fila 2: B=`9301`, C=`D7`, D=`TEST001`, G=hoy, H=`-10`, J=`BMP`, K=`PP1`
- Fila 3: B=`9302`, C=`D8`, D=`TEST001`, G=hoy, H=`-10`, J=`BMP`, K=`PP1`

**Esperado:** bloquea, y en la lista el mensaje "TEST001 (LOTE DE REVISIÓN OCUPADO...)" aparece **una sola vez** (antes salía dos veces).

---

## Test G — Manejador de errores / pantalla (Robustez #1)
Difícil de forzar sin romper datos. Verificación ligera: en cualquier prueba que termine (éxito, bloqueo o error), confirma que Excel **no queda congelado** (la pantalla responde) al cerrarse el `MsgBox`. Si quieres forzar un error controlado, renombra temporalmente la hoja `SAP SALIDAS` y corre la macro: debe mostrar "Error inesperado (...)" y dejar la pantalla utilizable (no congelada). **Vuelve a poner el nombre correcto después.**

---

## Test H — Regresión del camino normal
**Setup:** `TEST001` con slot D=`01/01/2027`, E=`L1`, F=`100`, revisión vacía.
`SAP SALIDAS`:
- Fila 2 (salida): B=`9401`, C=`D9`, D=`TEST001`, G=hoy, H=`-30`, J=`BMP`, K=`PP1`
- Fila 3 (devolución): B=`9402`, C=`D10`, D=`TEST001`, G=hoy, H=`20`, J=`PP1`, K=`BMP`

**Esperado:** "¡Proceso finalizado! NUEVOS: 2". Slot L1 queda en 70; revisión (U) queda en 20 con T=`EN REVISIÓN`; dos filas en `HISTORIAL MOVIMIENTOS` (una SALIDA 30, una DEVOLUCIÓN 20).
Re-ejecutar la misma consulta → "REPETIDOS: 2, NUEVOS: 0" (dedup funciona).

---

## Checklist de resultados

| Test | Fix | ¿Pasó? | Notas |
|------|-----|--------|-------|
| A1 | 3.1 bloqueo atómico | | |
| A2 | 3.1 camino feliz | | |
| A3 | consolidación | | |
| B1 | 1.1 salida > stock | | |
| B2 | salida exacta | | |
| B3 | 1.1 devolución no compensa | | |
| C  | 1.2 aviso parcial | | |
| D  | 1.3 lote forzado 2 slots | | |
| E  | 2.1 falla cerrado | | |
| E2 | seguro cobertura | | |
| F  | 2.5 mensaje único | | |
| G  | robustez pantalla | | |
| H  | regresión normal | | |
