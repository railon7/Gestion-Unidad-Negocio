[![Español](https://img.shields.io/badge/Idioma-Español-blue)](#es) [![English](https://img.shields.io/badge/Language-English-green)](#en)

<a id="es"></a>
# Gestión-Unidad-Negocio

Mini-ERP en **Excel (online)** para que cada unidad de negocio registre su operativa diaria y la transmita en vivo a la oficina central. Una sola plantilla replicable permite controlar de forma homogénea decenas de centros: caja diaria (arqueos), entrada de proveedores, inventario mensual, horas de personal y un dashboard mensual de gestión con cuenta de resultados a coste directo y comparativa interanual.

[![Microsoft Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)](https://www.microsoft.com/microsoft-365/excel)
[![DAX](https://img.shields.io/badge/DAX-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)](https://learn.microsoft.com/dax/)
[![Microsoft 365](https://img.shields.io/badge/Microsoft%20365-D83B01?style=for-the-badge&logo=microsoft365&logoColor=white)](https://www.microsoft.com/microsoft-365)
[![Power Automate](https://img.shields.io/badge/Power%20Automate-0066FF?style=for-the-badge&logo=powerautomate&logoColor=white)](https://www.microsoft.com/power-platform/products/power-automate)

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

---

<a id="en"></a>
# Business Unit Management

Mini-ERP in **Excel (online)** for each business unit to record daily operations and transmit them live to headquarters. A single replicable template enables uniform control of dozens of locations: daily cash register reconciliation, supplier entry, monthly inventory, staffing hours, and a monthly management dashboard with direct cost income statement and year-over-year comparison.

[![Microsoft Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)](https://www.microsoft.com/microsoft-365/excel)
[![DAX](https://img.shields.io/badge/DAX-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)](https://learn.microsoft.com/dax/)
[![Microsoft 365](https://img.shields.io/badge/Microsoft%20365-D83B01?style=for-the-badge&logo=microsoft365&logoColor=white)](https://www.microsoft.com/microsoft-365)
[![Power Automate](https://img.shields.io/badge/Power%20Automate-0066FF?style=for-the-badge&logo=powerautomate&logoColor=white)](https://www.microsoft.com/power-platform/products/power-automate)

> **Generic and anonymized version** of a real project. Company, location, person, supplier, and path names have been replaced with placeholders or fictional data. The original workbook with real data is **not** included.

## What it solves

Each location manager needed a clear picture of how their business is performing during the year without depending on headquarters, and headquarters needed to consolidate ~25 locations in the same format. The sheet captures daily operations, automatically reconciles them (cash audits), and summarizes them in a monthly management dashboard, with prior years loaded for comparison and forecasting.

## Features

- **Daily POS cash reconciliation** with automatic cash and card balancing, accumulated discrepancies, and deposits pending bank entry.
- **Robust "previous day" logic** for closed days (holidays): instead of relative references, it locates the last open day for the same POS using `SUMIFS`+`MAXIFS`/`MINIFS` and a fallback cascade (see [`docs/arqueos-logica-formulas.md`](docs/arqueos-logica-formulas.md)).
- **Purchases** (suppliers + delivery notes), **monthly valued inventory**, and **staffing hours** (planned vs. actual labor).
- **Monthly management dashboard**: direct cost income statement, comparison with prior years, and projections.
- Designed for **Excel Online**: live editing and central consolidation.

## Requirements

- Microsoft Excel (desktop or Excel Online). Formulas use `MAXIFS`/`MINIFS` (Excel 2019+ / Microsoft 365).
- Structured tables and named ranges.

## Usage

1. Review the workbook structure in [`docs/estructura-libro.md`](docs/estructura-libro.md).
2. Study the reconciliation logic in [`docs/arqueos-logica-formulas.md`](docs/arqueos-logica-formulas.md).
3. CSVs in [`examples/`](examples/) reproduce the schema of key tables with fictional data so you can rebuild the sheet without real data.
4. Step-by-step usage and maintenance in [`docs/SOP-uso.md`](docs/SOP-uso.md).

## Structure

```
Business-Unit-Management/
├── README.md
├── LICENSE
├── .gitignore
├── docs/
│   ├── estructura-libro.md       # the 16 sheets and modules
│   ├── arqueos-logica-formulas.md# the cash_daily table and its formulas
│   ├── SOP-uso.md                # how to use/maintain the sheet
│   └── aprendizaje.md            # problems solved
└── examples/
    ├── caja_diaria.example.csv
    ├── proveedores.example.csv
    ├── albaranes.example.csv
    ├── horas_personal.example.csv
    └── inventario.example.csv
```

## Problems solved (lessons learned)

- **"Previous day" with closed days** → dynamic search for last open day instead of relative references. Details in [`docs/aprendizaje.md`](docs/aprendizaje.md).
- **One template for many locations** → structured tables + named ranges that don't depend on cell positions.
- **Reconciliation and accumulated discrepancies** → calculated columns that carry over the previous day's balance and accumulate cash and card differences.

## License

MIT — see [`LICENSE`](LICENSE).
