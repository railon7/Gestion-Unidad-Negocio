# Estructura del libro

Mini-ERP en un único libro de Excel (pensado para Excel Online / cloud, de modo que la información diaria que registra cada unidad de negocio se transmite en vivo a la oficina central). Permite controlar muchos centros de forma homogénea con una única plantilla.

## Hojas (16)

| Hoja | Función |
|---|---|
| `Datos` | Configuración del centro y parámetros (año en `C13`, tablas de apoyo: meses, días de semana, tipos). |
| `Proovedores` | Catálogo de proveedores y su tipo. |
| `Albaranes` | Registro de entrada de proveedores (facturas/albaranes, importes, abonos). |
| `Fondo de Caja` | Movimientos del fondo de caja. |
| `Caja Diaria` | **Arqueo diario por TPV** (tabla `caja_diaria`). El corazón del libro. |
| `Control Caja` | Control y cuadre de caja. |
| `Resumen Venta` | Resumen de ventas. |
| `Productividad` | Ventas/horas y productividad. |
| `Horas Personal` | Horas contractuales vs. trabajadas, mano de obra (Mo) objetivo vs. real. |
| `Inventario` | Inventario mensual por tipo de alimento y zona de almacenamiento. |
| `Resumen Compras` | Agregado de compras. |
| `Historicos Semanales` | Series semanales. |
| `Resumen` | Resumen general. |
| `Resumen Anual NUEVA` | **Dashboard mensual de gestión**: cuenta de resultados a coste directo, comparativa con años anteriores y proyecciones. |
| `Proyecciones` | Proyecciones / regresiones futuras. |
| `Hoja3` | Vacía / scratch. |

## Módulos del mini-ERP

- **Caja**: arqueo diario por TPV, descuadres de efectivo y tarjeta, pendientes de ingreso en banco, fondo de caja. → `Caja Diaria`, `Control Caja`, `Fondo de Caja`.
- **Compras**: proveedores, albaranes y agregados. → `Proovedores`, `Albaranes`, `Resumen Compras`.
- **Inventario**: inventario mensual valorizado. → `Inventario`.
- **Personal**: horas y mano de obra objetivo vs. real. → `Horas Personal`, `Productividad`.
- **Gestión**: cuenta de resultados a coste directo, comparativa interanual y proyecciones. → `Resumen Anual NUEVA`, `Proyecciones`, `Historicos Semanales`.

## Rangos con nombre (selección)

`facturas`, `Facprove`, `facimpor`, `facabono` (albaranes) · `proveedores`, `provetipo`, `tipoproveedor` · `Tipo`, `Zona`, `importeinventario` (inventario) · `Companuales`, `invanteriores`, `InvFinalAnual` (resumen anual) · `Mes_dia`, `dia_semana`, `Tipo_Caja`.

> Los rangos con nombre desacoplan las fórmulas de las posiciones de celda: se puede ampliar una tabla sin reescribir fórmulas.
