# Conciliación de ventas y banco: de dos Excel a un reporte en PDF

[English below](#english)

Script de Python que toma **el reporte de ventas** (facturas emitidas) y **los movimientos del banco**, los limpia, cruza cada pago con su factura y genera:

- un **PDF** para quien revisa la cobranza: cifras clave, lo que hay que revisar, saldo pendiente por cliente, pagos con diferencia, facturas sin pagar y depósitos sin identificar;
- un **Excel** con el detalle completo, una hoja por tabla, con formato y filtros.

Es el trabajo que en muchas empresas se hace a mano cada mes, cruzando dos hojas con BUSCARV. Es una demostración para portafolio: la empresa, los clientes y los montos son ficticios.

![Primera página del reporte](docs/pagina-1.png)

Ejemplos generados con los archivos de `ejemplos/`: [reporte PDF](docs/ejemplo-reporte.pdf) · [Excel de detalle](docs/ejemplo-reporte.xlsx)

## Probarlo

Requiere Python 3.11 o superior.

```bash
python -m venv .venv
.venv\Scripts\activate          # Windows  (Linux o macOS: source .venv/bin/activate)
pip install -r requirements.txt

python -m conciliacion ejemplos/facturas.xlsx ejemplos/banco.xlsx --empresa "Distribuidora Demo, S.A. de C.V."
```

```
Facturas: 59 por $55,334.22
  conciliadas:      48    $47,234.02
  con diferencia:    2     $1,409.36
  pendientes:        9     $6,690.84
Abonos sin identificar: 3 por $1,668.39
Filas omitidas al limpiar: 3

Reportes:
  salida\conciliacion-2026-12-05.pdf
  salida\conciliacion-2026-12-05.xlsx
```

Opciones: `--salida carpeta`, `--tolerancia 5` (días máximos entre factura y pago para cruzar sin referencia) y `--corte AAAA-MM-DD` (fecha para calcular los días sin pago; por defecto, el último abono).

## Qué limpia

Los archivos de `ejemplos/` traen a propósito los problemas de los Excel reales. `python scripts/generar_ejemplos.py` los vuelve a crear.

| Problema | Qué hace |
|---|---|
| Títulos encima de la tabla | Busca la fila de encabezados en las primeras 30 filas |
| Encabezados con otros nombres | Reconoce variantes: *N° Factura*, *No. de factura*, *Razón social*, *Total ($)*, *Concepto*, *Créditos*… |
| Fechas como texto o como número de serie | Lee `05/11/2026` (día/mes/año), `2026-11-05` y `46331` |
| Montos como texto | Lee `$1,234.50`, ` 245.00 `, `1234,5`, `(25.00)` y `USD 80`; trabaja en centavos para no perder precisión |
| Nombres con espacios o en mayúsculas | `  FERRETERÍA  EL TORNILLO ` → `Ferretería El Tornillo` |
| Números de factura con otro formato | `f-1041 ` → `F-001041` (el formato más común del archivo) |
| Filas vacías, de totales y de saldo | Se omiten |
| Facturas anuladas y filas duplicadas | Se omiten y quedan anotadas con su número de fila |
| Mismo número con datos distintos | Usa la primera y lo anota para revisarlo |
| Cargos del banco | No se concilian contra ventas; se cuentan aparte |

Cada fila omitida aparece al final del PDF y en la hoja *Limpieza* con el motivo y su número de fila en Excel, para encontrarla rápido.

## Cómo cruza

1. **Por referencia.** Si el banco cita la factura (`PAGO FACT 1045`, `F-1046`, `FACTURA #1050`, `PAGO FACTS 1020 Y 1021`), compara el abono con el total de esas facturas. Si cuadra, quedan conciliadas, aunque sea un solo pago para varias. Si no, el pago va a **pagos con diferencia**: retenciones de IVA, pagos parciales o errores.
2. **Por monto y fecha.** Los abonos sin referencia se cruzan con facturas del **mismo monto exacto**, pagadas entre 0 y 5 días después; primero los pares más cercanos en fecha. Si había otra factura posible, el cruce queda en **cruces por confirmar**.
3. Lo que sobra son **facturas pendientes de cobro** (con sus días sin pago) y **abonos sin identificar**, cada uno con el motivo: *cita una factura que no está en el archivo*, *la factura ya tenía su pago (¿pago doble?)* o *ningún monto coincide*.

El reporte cuadra siempre: conciliado + pagado con diferencia + pendiente = facturado.

## Estructura

| Archivo | Contenido |
|---|---|
| `conciliacion/limpieza.py` | Lectura con openpyxl y limpieza de cada celda y fila |
| `conciliacion/cruce.py` | Las reglas de cruce |
| `conciliacion/tablas.py` | Resumen y tablas con pandas, compartidas por el PDF y el Excel |
| `conciliacion/pdf.py` | Reporte en PDF con reportlab |
| `conciliacion/grafico.py` | Gráfico de saldo pendiente por cliente con matplotlib |
| `conciliacion/excel.py` | Excel de detalle con formato |
| `scripts/generar_ejemplos.py` | Crea los archivos de ejemplo (siempre los mismos) |
| `tests/` | 38 pruebas con pytest (`python -m pytest`) |

Para otro cliente normalmente basta con agregar los nombres de sus columnas en `ALIAS_FACTURAS` o `ALIAS_BANCO` y, si su banco escribe las referencias de otra forma, ajustar `CITA_DE_FACTURA`.

## Límites

- Lee `.xlsx`, la primera hoja de cada archivo. Los `.xls` antiguos o los `.csv` se pueden convertir antes, o agregar su lectura.
- Las fechas escritas como texto se leen como día/mes/año.
- No cruza un pago parcial sin referencia, ni varios pagos sin referencia para una misma factura: esos quedan como pendientes y abonos sin identificar para revisarlos a mano.

---

<a id="english"></a>

# Sales-to-bank reconciliation: from two Excel files to a PDF report

A Python script that reads a **sales report** (issued invoices) and a **bank statement export**, cleans both, matches each payment to its invoice, and produces a **PDF report** for whoever follows up on collections plus an **Excel workbook** with the full detail.

- **Cleaning:** finds the header row under report titles, recognizes column-name variants, parses dates and amounts stored as text or Excel serials (in integer cents), fixes names and invoice-number formats, and drops blank, total, voided and duplicate rows, logging each one with its Excel row number.
- **Matching:** first by invoice number in the bank description (one payment can cover several invoices); then unreferenced deposits by exact amount within a 5-day window, flagging ambiguous matches. Short or over payments, unpaid invoices with their age, and unidentified deposits each get their own section, with the reason why.
- **Output:** key figures, an action list, outstanding balance by customer (matplotlib), and tables in a paginated PDF (reportlab); one formatted sheet per table in Excel (pandas + openpyxl).

```bash
pip install -r requirements.txt
python -m conciliacion ejemplos/facturas.xlsx ejemplos/banco.xlsx
python -m pytest
```

Portfolio demo with fictitious data. Python 3.11+, 38 tests. See the [sample PDF](docs/ejemplo-reporte.pdf).
