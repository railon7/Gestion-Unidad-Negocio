# Gestión-Unidad-Negocio

[![Microsoft Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)](https://www.microsoft.com/microsoft-365/excel)
[![DAX](https://img.shields.io/badge/DAX-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)](https://learn.microsoft.com/dax/)
[![Microsoft 365](https://img.shields.io/badge/Microsoft%20365-D83B01?style=for-the-badge&logo=microsoft365&logoColor=white)](https://www.microsoft.com/microsoft-365)
[![Power Automate](https://img.shields.io/badge/Power%20Automate-0066FF?style=for-the-badge&logo=powerautomate&logoColor=white)](https://www.microsoft.com/power-platform/products/power-automate)

Mini-ERP en **Excel (online)** para que cada unidad de negocio registre su operativa diaria y la transmita en vivo a la oficina central. Una sola plantilla replicable permite controlar de forma homogénea decenas de centros: caja diaria (arqueos), entrada de proveedores, inventario mensual, horas de personal y un dashboard mensual de gestión con cuenta de resultados a coste directo y comparativa interanual.

> Versión **genérica y sin datos sensibles** de un proyecto real. Nombres de empresa, centro, personas, proveedores y rutas se han sustituido por marcadores o datos ficticios. El libro original con datos reales **no** se incluye.

## Qué resuelve

Cada encargado necesitaba una visión clara de cómo «viaja» su negocio durante el año sin depender de la oficina central, y la central necesitaba consolidar ~25 centros con el mismo formato. La hoja captura la operación diaria, la cuadra automáticamente (arqueos) y la resume en un panel de gestión mensual, con años anteriores cargados para comparar y proyectar.

## Características

- **Arqueo diario por TPV** con cuadre automático de efectivo y tarjeta, descuadres acumulados y pendientes de ingreso en banco.
- **Lógica «valor del día anterior»** robusta a días cerrados (festivos): en lugar de referencias relativas, localiza el último día abierto del mismo TPV con `SUMIFS`+`MAXIFS`/`MINIFS` y una cascada de respaldo (ver [`docs/arqueos-logica-formulas.md`](docs/arqueos-logica-formulas.md)).
- **Compras** (proveedores + albaranes), **inventario mensual** valorizado y **horas de personal** (mano de obra objetivo vs. real).
- **Dashboard de gestión** mensual: cuenta de resultados a coste directo, comparativa con años anteriores y proyecciones.
- Pensado para **Excel Online**: edición en vivo y consolidación central.

## Requisitos

- Microsoft Excel (escritorio o Excel Online). Las fórmulas usan `MAXIFS`/`MINIFS` (Excel 2019+ / Microsoft 365).
- Tablas estructuradas y rangos con nombre.

## Uso

1. Revisa la estructura del libro en [`docs/estructura-libro.md`](docs/estructura-libro.md).
2. Estudia la lógica de arqueos en [`docs/arqueos-logica-formulas.md`](docs/arqueos-logica-formulas.md).
3. Los CSV de [`ejemplos/`](ejemplos/) reproducen el esquema de las tablas clave con datos ficticios para que puedas reconstruir la hoja sin datos reales.
4. Paso a paso de uso y mantenimiento en [`docs/SOP-uso.md`](docs/SOP-uso.md).

## Estructura

```
Gestión-Unidad-Negocio/
├── README.md
├── LICENSE
├── .gitignore
├── docs/
│   ├── estructura-libro.md       # las 16 hojas y los módulos
│   ├── arqueos-logica-formulas.md# la tabla caja_diaria y sus fórmulas
│   ├── SOP-uso.md                # cómo usar/mantener la hoja
│   └── aprendizaje.md            # problemas resueltos
└── ejemplos/
    ├── caja_diaria.example.csv
    ├── proveedores.example.csv
    ├── albaranes.example.csv
    ├── horas_personal.example.csv
    └── inventario.example.csv
```

## Problemas resueltos (aprendizaje)

- **«Día anterior» con días cerrados** → búsqueda dinámica del último día abierto en vez de referencias relativas. Detalle en [`docs/aprendizaje.md`](docs/aprendizaje.md).
- **Una plantilla para muchos centros** → tablas estructuradas + rangos con nombre que no dependen de posiciones de celda.
- **Cuadre y descuadres acumulados** → columnas calculadas que arrastran el saldo del día previo y acumulan diferencias de efectivo y tarjeta.

## Licencia

MIT — ver [`LICENSE`](LICENSE).
