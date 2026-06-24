# Aprendizaje — Problemas encontrados y soluciones

## 1. El "valor del día anterior" cuando hay días cerrados

**Problema:** muchos cálculos del arqueo (cambio que queda en máquina, fondo de compras, pendiente de ingreso en banco, descuadres acumulados) necesitan el saldo del día anterior. Pero una cafetería no abre todos los días: hay festivos y cierres. Una referencia relativa (`=fila-1`) falla porque la fila anterior puede ser otro TPV o un día cerrado.

**Solución:** no usar referencias relativas. Localizar dinámicamente el **último día abierto del mismo TPV** con `SUMIFS` combinado con `MAXIFS`/`MINIFS`, y una cascada de respaldo: ayer → anteayer → último día abierto de la semana anterior → primer día abierto del mes → 0. Todo dentro de `IFERROR` y condicionado a `Abierto=1` y a una fecha de arranque (`$AW$5`).

**Reutilizable:** patrón "buscar el último registro válido por clave" aplicable a cualquier serie temporal con huecos en Excel, sin macros.

## 2. Una sola plantilla para ~25 centros

**Problema:** mantener un archivo distinto por centro es inviable y genera inconsistencias.

**Solución:** un libro plantilla con **tablas estructuradas** (`caja_diaria[...]`) y **rangos con nombre**, de forma que las fórmulas no dependen de coordenadas de celda. Se replica el mismo archivo por centro y todos calculan igual.

**Reutilizable:** estandarización mediante tablas + nombres en lugar de referencias A1.

## 3. Edición en vivo y consolidación central

**Problema:** la central necesitaba ver los datos del día sin esperar envíos manuales.

**Solución:** el libro vive en Excel Online; cada centro edita su copia y la central consolida. El diseño separa **entrada manual** (lo que teclea el encargado tras el arqueo) de **columnas calculadas** (cuadre automático), reduciendo errores.

**Reutilizable:** separar claramente celdas de entrada y de cálculo en plantillas compartidas.

## 4. Cuadre de caja entendible por el encargado

**Problema:** que un no-financiero detecte si falta o sobra dinero y por qué.

**Solución:** columnas explícitas `Falta Dinero` / `Sobra Dinero`, descuadres de efectivo y tarjeta, y acumulados, comparando `TOTAL CAJA` (lo que debería haber) contra `Total arqueo` (lo contado físicamente).

**Reutilizable:** exponer el descuadre como columnas legibles en vez de un único número opaco.

## 5. Visión anual y proyecciones

**Problema:** dar al encargado perspectiva de cómo evoluciona su negocio.

**Solución:** dashboard mensual con cuenta de resultados a coste directo, años anteriores cargados para comparar y una hoja de proyecciones/regresiones.

**Reutilizable:** combinar histórico + proyección en el mismo panel de gestión.

## 6. Saneamiento para publicar

**Problema:** el libro contenía nombre de empresa, del centro, de empleados y de proveedores.

**Solución:** versión genérica con marcadores (`Cliente A`, `Unidad de Negocio Ejemplo`) y CSV de ejemplo con datos ficticios; `.gitignore` que excluye `*.xlsx`/`*.xlsm` y datos reales; verificación por búsqueda de texto antes del commit.
