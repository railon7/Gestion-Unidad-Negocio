# SOP — Uso y mantenimiento de la hoja

## A. Alta de un centro nuevo

1. Duplica el libro plantilla y renómbralo por centro.
2. En la hoja `Datos`, fija el **año** (celda `C13`) y los parámetros del centro.
3. Guarda el archivo en Excel Online para edición compartida.

## B. Registro diario (lo que hace el encargado)

1. En `Caja Diaria`, añade una fila por TPV y día. Rellena solo las columnas de **entrada manual**: `Mes`, `Dia`, `Nº Tpv`, `Tipo Caja`, `Tickets`, importes de tarjeta/efectivo/talón, `Pago Gastos por caja`, `Próximo Cambio`, `Ticket Datafono`, `Enviado a Banco`, `Fondo para compras`, `Cambio fuera maquinas`, `Pdte.ingreso hoy` y `Observaciones`.
2. Las columnas calculadas (`Ventas Brutas`, `Caja`, `Descuadre…`, `TOTAL CAJA`, `Total arqueo`, `Falta/Sobra Dinero`, acumulados) se rellenan solas.
3. Revisa `Falta Dinero` / `Sobra Dinero`: si hay descuadre, anótalo en `Observaciones`.
4. Registra entradas de proveedores en `Albaranes` y, a fin de mes, el `Inventario` y las `Horas Personal`.

## C. Cierre mensual y gestión

1. Comprueba que todos los días del mes tienen su arqueo.
2. Revisa el dashboard `Resumen Anual NUEVA`: cuenta de resultados a coste directo, comparativa con años anteriores y proyecciones.

## D. Reproducir desde los ejemplos (sin datos reales)

1. Crea un libro nuevo y carga los CSV de `ejemplos/` como tablas.
2. Convierte `caja_diaria.example.csv` en una **tabla** llamada `caja_diaria`.
3. Añade las columnas calculadas copiando las fórmulas de `docs/arqueos-logica-formulas.md`.
4. Crea los rangos con nombre necesarios (ver `docs/estructura-libro.md`).

## E. Mantenimiento

- **No** sobrescribas celdas calculadas con valores manuales.
- Requiere Excel 2019+/365 por `MAXIFS`/`MINIFS`.
- Mantén estables los nombres de columnas: las fórmulas usan referencias estructuradas (`caja_diaria[Columna]`).
- Antes de compartir públicamente cualquier copia, recuerda que el `.xlsx` real **contiene datos**: no lo subas a repositorios públicos.
