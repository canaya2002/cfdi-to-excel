# cfdi-to-excel

[![CI](https://github.com/canaya2002/cfdi-to-excel/actions/workflows/ci.yml/badge.svg)](https://github.com/canaya2002/cfdi-to-excel/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Licencia MIT](https://img.shields.io/badge/licencia-MIT-green.svg)](LICENSE)

**Español** · [English below](#english)

Convierte archivos XML de CFDI 4.0 y 3.3 (SAT, México) en lote a un libro de Excel con varias hojas o a archivos CSV, y revisa la consistencia del lote antes de entregarlo a contabilidad.

Es el paquete open source hermano de la herramienta web gratuita [CFDI a Excel](https://www.carlosanayaruiz.com/es/herramientas/cfdi-a-excel). Si prefieres no instalar nada, esa herramienta convierte los XML directamente en el navegador.

## Características

- Lee CFDI 4.0 y 3.3 respetando los namespaces del SAT y del Timbre Fiscal Digital.
- Acepta archivos sueltos, varios archivos, carpetas y subcarpetas (`--recursive`).
- Genera un `.xlsx` real con [openpyxl](https://openpyxl.readthedocs.io/) y cuatro hojas: `Comprobantes`, `Conceptos`, `Impuestos` y `Auditoria`.
- Exporta CSV en UTF-8 con BOM, para que Excel muestre bien los acentos.
- Usa `Decimal` para todos los montos.
- Neutraliza textos que Excel podría interpretar como fórmulas (`=`, `+`, `-`, `@`, tabulador o retorno de carro al inicio), sin convertir los montos ni los descuentos negativos en texto.
- Un XML roto no detiene el lote: se reporta en la hoja de auditoría y el resto se exporta.
- Solo depende de `openpyxl`.

## Instalación

```bash
pip install cfdi-to-excel
```

Desde el repositorio:

```bash
git clone https://github.com/canaya2002/cfdi-to-excel.git
cd cfdi-to-excel
pip install .
```

## Uso desde la terminal

```bash
# Un libro de Excel a partir de una carpeta
cfdi-to-excel ./xmls -o reporte.xlsx

# Incluir subcarpetas y generar también CSV
cfdi-to-excel ./xmls -o reporte.xlsx --csv reporte.csv --recursive

# Varios archivos
cfdi-to-excel enero/a.xml enero/b.xml -o enero.xlsx

# Solo CSV
cfdi-to-excel ./xmls --csv reporte.csv --no-xlsx

# Código de salida 2 si la auditoría encuentra errores
cfdi-to-excel ./xmls -o reporte.xlsx --strict
```

| Opción | Descripción |
| --- | --- |
| `-o, --output ARCHIVO` | Libro `.xlsx` de salida (por defecto `cfdi.xlsx`). |
| `--csv ARCHIVO` | Genera `ARCHIVO` con los comprobantes y, junto a él, `ARCHIVO_conceptos.csv`, `ARCHIVO_impuestos.csv` y `ARCHIVO_auditoria.csv`. |
| `--no-xlsx` | No genera el libro de Excel. Requiere `--csv`. |
| `-r, --recursive` | Busca XML también en subcarpetas. |
| `--strict` | Termina con código 2 si hay errores de auditoría. El reporte se genera de todos modos. |
| `-q, --quiet` | No imprime el resumen. |
| `--version` | Muestra la versión. |

Códigos de salida: `0` correcto, `1` error de uso o de escritura, `2` errores de auditoría con `--strict`.

## Uso desde Python

```python
from cfdi_to_excel import auditar_lote, exportar_csv, exportar_xlsx, leer_lote

lote = leer_lote(["./xmls"], recursivo=True)
hallazgos = auditar_lote(lote)

exportar_xlsx(lote, hallazgos, "reporte.xlsx")
exportar_csv(lote, hallazgos, "reporte.csv")

for c in lote.comprobantes:
    print(c.uuid, c.emisor_rfc, c.total)

for h in hallazgos:
    print(h.severidad, h.codigo, h.archivo, h.mensaje)
```

Para un solo archivo:

```python
from cfdi_to_excel import leer_cfdi

cfdi = leer_cfdi("factura.xml")
print(cfdi.version, cfdi.uuid, cfdi.total)
for concepto in cfdi.conceptos:
    print(concepto.cantidad, concepto.descripcion, concepto.importe)
```

## Hojas del libro

| Hoja | Contenido |
| --- | --- |
| `Comprobantes` | Una fila por CFDI: versión, UUID, serie, folio, fechas, tipo, moneda, tipo de cambio, forma y método de pago, emisor, receptor, subtotal, descuento, traslados, retenciones, IVA, IEPS, ISR y total. |
| `Conceptos` | Una fila por partida, ligada al comprobante por archivo y UUID. |
| `Impuestos` | Traslados y retenciones a nivel comprobante y a nivel concepto, con base, tasa o cuota e importe. |
| `Auditoria` | Hallazgos del lote y una nota sobre el alcance de la revisión. |

Los encabezados van en negritas, la primera fila queda fija, hay filtros y el ancho de columna se ajusta al contenido. Los montos usan formato `#,##0.00`.

## Auditoría del lote

La auditoría revisa:

- UUID repetidos dentro del lote.
- Consistencia aritmética: `SubTotal - Descuento + Traslados - Retenciones` debe coincidir con `Total`, con tolerancia de 0.02.
- XML sin `TimbreFiscalDigital` (sin UUID).
- XML malformados, XML que no son CFDI y versiones distintas de 3.3 y 4.0.
- Montos que no son números.
- Mezcla de monedas en el mismo lote (advertencia).

> La auditoría es una verificación local de estructura y aritmética. **No valida la vigencia ni el estatus de los CFDI ante el SAT.**

## Arquitectura

```
src/cfdi_to_excel/
├── parser.py      Lee XML (ElementTree) y arma Comprobante, Concepto e Impuesto
├── audit.py       Revisa duplicados, aritmética, timbrado y monedas del lote
├── exporters.py   Escribe el .xlsx y los CSV, y neutraliza fórmulas en textos
├── models.py      Dataclasses del dominio
└── cli.py         Comando cfdi-to-excel
tests/
├── fixtures/      CFDI sintéticos 4.0 y 3.3
└── test_*.py
```

El flujo es lineal: `leer_lote` → `auditar_lote` → `exportar_xlsx` / `exportar_csv`.

## Limitaciones

- No consulta al SAT ni verifica sellos digitales, cadena original o XSD.
- No desglosa complementos distintos del Timbre Fiscal Digital (nómina, pagos, carta porte). En comprobantes de pago el `Total` suele ser 0 y la revisión aritmética puede marcarlos.
- Los importes se escriben en Excel como número; para montos con más de 6 decimales conviene revisar el CSV, que conserva el valor exacto.

## Desarrollo

```bash
pip install -e ".[dev]"
pytest -v
python -m build
twine check dist/*
```

Las pruebas usan únicamente datos sintéticos y RFC genéricos de prueba.

## Licencia

[MIT](LICENSE) © 2026 Carlos Anaya Ruiz.

## Autor

Carlos Anaya Ruiz — fundador de la consultora de software, automatización e IA en Ciudad de México (desde mayo 2024; 40 proyectos, 25 empresas, USD 150K, más de 25,000 seguidores en redes)

- Sitio: [https://www.carlosanayaruiz.com](https://www.carlosanayaruiz.com)
- Herramienta web CFDI a Excel: [https://www.carlosanayaruiz.com/es/herramientas/cfdi-a-excel](https://www.carlosanayaruiz.com/es/herramientas/cfdi-a-excel)
- Agenda una llamada: [https://www.carlosanayaruiz.com/es/agenda](https://www.carlosanayaruiz.com/es/agenda)
- Repositorio: [https://github.com/canaya2002/cfdi-to-excel](https://github.com/canaya2002/cfdi-to-excel)
- Enlaces: [https://www.carlosanayaruiz.com/es/enlaces?src=gh](https://www.carlosanayaruiz.com/es/enlaces?src=gh)

---

## English

**cfdi-to-excel** converts batches of Mexican CFDI 4.0 and 3.3 XML invoices (issued under SAT rules) into a multi-sheet Excel workbook or CSV files, and checks the batch for local consistency issues.

It is the open source companion of the free web tool [CFDI to Excel](https://www.carlosanayaruiz.com/en/tools/cfdi-to-excel), which runs entirely in your browser.

### Features

- Parses CFDI 4.0 and 3.3, including the `TimbreFiscalDigital` stamp (UUID and stamping date).
- Accepts single files, multiple files, folders and subfolders (`--recursive`).
- Writes a real `.xlsx` workbook with four sheets: `Comprobantes` (invoices), `Conceptos` (line items), `Impuestos` (taxes) and `Auditoria` (batch findings).
- Writes CSV as UTF-8 with BOM so Excel opens accented characters correctly.
- Keeps amounts as `Decimal` when reading each XML.
- Neutralizes text that spreadsheet software could evaluate as a formula (leading `=`, `+`, `-`, `@`, tab or carriage return) without turning numeric amounts or negative discounts into text.
- A broken XML file does not stop the batch; it is listed in the audit sheet.
- The only runtime dependency is `openpyxl`.

### Installation

```bash
pip install cfdi-to-excel
```

### Command line

```bash
cfdi-to-excel ./xmls -o report.xlsx
cfdi-to-excel ./xmls -o report.xlsx --csv report.csv --recursive
cfdi-to-excel ./xmls --csv report.csv --no-xlsx
cfdi-to-excel ./xmls -o report.xlsx --strict
```

`--csv report.csv` also writes `report_conceptos.csv`, `report_impuestos.csv` and `report_auditoria.csv`. `--strict` exits with code 2 when the audit finds errors; the report is still written.

### Python

```python
from cfdi_to_excel import auditar_lote, exportar_xlsx, leer_lote

batch = leer_lote(["./xmls"], recursivo=True)
findings = auditar_lote(batch)
exportar_xlsx(batch, findings, "report.xlsx")
```

### Batch audit

The audit looks for duplicated UUIDs, arithmetic mismatches (`SubTotal - Descuento + Traslados - Retenciones` versus `Total`, tolerance 0.02), XML files without a UUID, malformed XML, files that are not CFDI, invalid amounts and mixed currencies.

> The audit is a local check of structure and arithmetic. **It does not validate CFDI validity or status with the SAT.**

### License

[MIT](LICENSE) © 2026 Carlos Anaya Ruiz.

### Author

Carlos Anaya Ruiz — fundador de la consultora de software, automatización e IA en Ciudad de México (desde mayo 2024; 40 proyectos, 25 empresas, USD 150K, más de 25,000 seguidores en redes)

- Website: [https://www.carlosanayaruiz.com](https://www.carlosanayaruiz.com)
- Browser tool (English): [https://www.carlosanayaruiz.com/en/tools/cfdi-to-excel](https://www.carlosanayaruiz.com/en/tools/cfdi-to-excel)
- Browser tool (Spanish): [https://www.carlosanayaruiz.com/es/herramientas/cfdi-a-excel](https://www.carlosanayaruiz.com/es/herramientas/cfdi-a-excel)
- Book a call: [https://www.carlosanayaruiz.com/es/agenda](https://www.carlosanayaruiz.com/es/agenda)
- Repository: [https://github.com/canaya2002/cfdi-to-excel](https://github.com/canaya2002/cfdi-to-excel)
- Links: [https://www.carlosanayaruiz.com/es/enlaces?src=gh](https://www.carlosanayaruiz.com/es/enlaces?src=gh)


---

## Soporte e implementación empresarial

¿Necesitas integrar esta utilidad con tu ERP, flujos de facturación, tableros ejecutivos o automatizaciones internas?

En **Carlos Anaya Ruiz · Consultoría de Software** diseñamos e implementamos integraciones a la medida, portales B2B y automatizaciones en Python e inteligencia artificial para empresas en México y Norteamérica.

- Sitio oficial: [carlosanayaruiz.com](https://www.carlosanayaruiz.com)
- Diagnóstico de automatización: [carlosanayaruiz.com/es/diagnostico](https://www.carlosanayaruiz.com/es/diagnostico)
- Programa de aliados técnicos: [carlosanayaruiz.com/es/aliados](https://www.carlosanayaruiz.com/es/aliados)
