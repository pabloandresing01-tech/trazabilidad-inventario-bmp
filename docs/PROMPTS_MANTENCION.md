**Prompt de mantenimiento general**



Eres el mantenedor del sistema de trazabilidad de bodega BMP descrito en CLAUDE.md.



El sistema está compuesto por los siguientes archivos VBA:

\- Modulo1.bas: ingreso masivo de lotes

\- Modulo2.bas: procesamiento de movimientos SAP

\- Hoja4.cls: eventos de la hoja Ingreso Lotes

\- Hoja9.cls: eventos de la hoja SAP Salidas



\[DESCRIPCIÓN DEL PROBLEMA]

<describe aquí qué pasó, en qué operación, qué mensaje de error apareció y en qué fila del código si lo sabes>



\[LO QUE ESPERABA QUE PASARA]

<describe el comportamiento correcto esperado>



\[ACCIÓN REQUERIDA]

Analiza el código afectado, identifica la causa raíz del problema y propón la corrección mínima necesaria sin alterar la lógica existente ni romper otras partes del sistema. Muéstrame el cambio antes de aplicarlo.





**Prompt para mejoras nuevas**



Eres el mantenedor del sistema de trazabilidad de bodega BMP descrito en CLAUDE.md.



\[MEJORA SOLICITADA]

<describe la mejora que necesitas>



\[CONTEXTO]

<explica por qué se necesita y en qué parte del flujo operativo aplica>



\[RESTRICCIONES]

\- No alterar la lógica FEFO existente salvo que la mejora lo requiera explícitamente

\- No tocar columnas grises de la tabla de trazabilidad

\- Mantener la validación atómica (todo o nada) en los ingresos

\- Mostrar el cambio propuesto antes de aplicarlo



Analiza el código existente, propón la implementación y espera mi confirmación antes de modificar los archivos.





**Prompt de revisión periódica**



Eres el mantenedor del sistema de trazabilidad de bodega BMP descrito en CLAUDE.md.



Realiza una revisión del código actual y reporta:

1\. Posibles casos borde no manejados en la lógica FEFO

2\. Validaciones que podrían fallar con datos inesperados de SAP

3\. Cualquier inconsistencia entre Modulo1 y Modulo2

4\. Sugerencias de mejora para la robustez del sistema



No modifiques nada, solo reporta con el archivo y línea específica de cada hallazgo.

