# Sistema de Trazabilidad de Inventario BMP

Sistema de control de trazabilidad de inventario desarrollado en **VBA/Excel** e integrado con **SAP Business One (SAP B1 HANA)**, que gestiona el ciclo completo de stock de una bodega de materias primas bajo el principio **FEFO** (*First Expired, First Out*).

El sistema automatiza el registro de ingresos de lotes, el procesamiento de salidas y devoluciones, y el control de vencimientos, reemplazando un proceso manual que tomaba alrededor de 3 horas diarias por uno que se ejecuta en menos de 40 minutos, con una automatización cercana al 90%.

> **Nota:** este repositorio contiene únicamente el código fuente y la documentación técnica. El archivo Excel operativo y todos los datos reales se excluyen deliberadamente por confidencialidad.

---

## El problema de negocio

Una bodega de materias primas maneja decenas de SKU, cada uno con múltiples lotes que tienen distintas fechas de vencimiento. El control manual en planillas generaba tres riesgos concretos:

- **Pérdida de trazabilidad de lotes**: no había forma confiable de saber qué lote salía primero, arriesgando despachar producto próximo a vencer fuera de orden.
- **Errores de stock silenciosos**: descuentos manuales que no cuadraban con SAP y se detectaban tarde.
- **Tiempo operativo alto**: alrededor de 3 horas diarias de conciliación manual entre los movimientos de SAP y la planilla de control.

El sistema resuelve esto imponiendo la lógica FEFO de forma automática, validando cada operación contra el stock real antes de ejecutarla, y conciliando los movimientos exportados de SAP B1 con el registro interno sin duplicar información.

---

## Decisiones técnicas destacadas

Este proyecto va más allá de una macro de automatización. Implementa varios patrones propios de sistemas transaccionales:

### Validación transaccional atómica (todo o nada)
El ingreso de lotes valida **todas** las filas en memoria antes de escribir una sola celda. Si cualquier fila falla la validación (código inexistente, cantidad inválida, sin espacio de slots), no se ingresa nada. Esto simula el consumo acumulado de slots en memoria, de modo que varios lotes del mismo SKU en un mismo ingreso se validan de forma conjunta, garantizando la integridad de los datos.

### Deduplicación por llave única
Cada movimiento se identifica con una llave compuesta `idTransacción | numDoc | SKU`, lo que permite reprocesar la misma exportación de SAP sin generar duplicados. El sistema distingue entre movimientos nuevos, repetidos e ignorados.

### "Seguro de fechas" que falla cerrado
Antes de procesar, el sistema verifica que la exportación de SAP cubra el rango de fechas correcto respecto a la última actualización registrada. Si no puede leer las fechas o detecta un hueco de cobertura, **cancela el proceso en vez de arriesgar** la pérdida de movimientos. Es una aplicación del principio *fail-safe*.

### Lógica FEFO con excepciones controladas (lote forzado)
Por defecto toda salida descuenta del lote con vencimiento más próximo. Cuando se especifica un "lote forzado", el sistema salta el FEFO y descuenta de ese lote exacto (opcionalmente por fecha específica), aplicando la regla "todo o nada" si el lote no alcanza a cubrir la salida.

### Programación defensiva
Funciones auxiliares (`GetSafeText`, `ValidarStock`) blindan el sistema contra celdas con error o valores no numéricos provenientes de SAP. Los slots de lote se procesan en arrays en memoria y se escriben a la hoja una sola vez, evitando estados intermedios inconsistentes.

---

## Arquitectura del código

| Componente | Responsabilidad |
|---|---|
| `src/Modulo1_Ingresos.bas` | Ingreso masivo de lotes con validación en dos pasadas y ordenamiento FEFO |
| `src/Modulo2_Movimientos.bas` | Motor de procesamiento de salidas y devoluciones (3 fases: carga, validación neta, ejecución) |
| `src/Hoja_IngresoLotes.cls` | Eventos de la hoja de ingreso (limpieza de la validación de datos) |
| `src/Hoja_SAPSalidas.cls` | Eventos de la hoja de movimientos de SAP |

La documentación técnica completa está en la carpeta [`docs/`](docs/):

- [`ARQUITECTURA.md`](docs/ARQUITECTURA.md) — estructura de datos, reglas de negocio y convenciones del sistema.
- [`PLAN_DE_PRUEBAS.md`](docs/PLAN_DE_PRUEBAS.md) — suite de pruebas documentada con casos borde (validación atómica, FEFO, lote forzado, seguros de fecha).
- [`PROMPTS_MANTENCION.md`](docs/PROMPTS_MANTENCION.md) — flujo de mantenimiento asistido por IA.

---

## Flujo operativo

1. Se actualiza el stock desde SAP B1 (informe de stock de la bodega).
2. Se ingresan factura y lotes mediante el formulario; los SKU nuevos se dan de alta en la maestra.
3. Se pegan los movimientos exportados de SAP y se procesan con un clic.
4. El sistema clasifica cada movimiento por signo (salida o devolución), aplica FEFO, y deja las devoluciones en un slot de revisión que requiere verificación física antes de regularizarse.

---

## Stack técnico

- **VBA (Excel)** — lógica de negocio, validación y automatización
- **SAP Business One (HANA)** — sistema origen de stock y movimientos
- **Metodología FEFO** — control de inventario por vencimiento
- Flujo de mantenimiento y testing asistido por **IA generativa**

---

## Sobre el alcance

El sistema fue diseñado como herramienta operativa interna sobre una plantilla controlada. La lógica de datos se mantiene separada de la presentación para permitir una futura capa de reportería y dashboard (indicadores de lotes próximos a vencer, valorizado de inventario, historial consultable). Una eventual migración a producción trasladaría la lógica a una base de datos dedicada, manteniendo intactos los patrones de validación e integridad ya implementados.
