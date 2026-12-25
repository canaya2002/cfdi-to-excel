"""Exportación de un lote de CFDI a Excel (.xlsx) y CSV."""

from __future__ import annotations

import csv
import os
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import Cell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from cfdi_to_excel.audit import AVISO_ALCANCE, Hallazgo
from cfdi_to_excel.models import NOMBRES_IMPUESTO, Lote

# Caracteres con los que Excel o LibreOffice pueden interpretar un texto como fórmula.
_PREFIJOS_FORMULA = ("=", "+", "-", "@", "\t", "\r")

FORMATO_MONEDA = "#,##0.00"
FORMATO_CANTIDAD = "#,##0.00####"
FORMATO_TASA = "0.000000"

_ENCABEZADO_FILL = PatternFill("solid", fgColor="1F4E78")
_ENCABEZADO_FONT = Font(bold=True, color="FFFFFF")


def texto_seguro(valor: str) -> str:
    """Antepone un apóstrofo si el texto podría leerse como fórmula en una hoja de cálculo."""
    if valor and valor.startswith(_PREFIJOS_FORMULA):
        return "'" + valor
    return valor


def _numero(valor: Decimal | None) -> float | None:
    # openpyxl escribe Decimal como número; float es suficiente para importes de CFDI
    # (hasta 6 decimales) y evita que Excel reciba el monto como texto.
    return None if valor is None else float(valor)


# Cada columna: (encabezado, tipo) donde tipo es "texto", "moneda", "cantidad" o "tasa".
COLUMNAS_COMPROBANTES = [
    ("Archivo", "texto"),
    ("Versión", "texto"),
    ("UUID", "texto"),
    ("Serie", "texto"),
    ("Folio", "texto"),
    ("Fecha", "texto"),
    ("Fecha timbrado", "texto"),
    ("Tipo", "texto"),
    ("Moneda", "texto"),
    ("Tipo de cambio", "cantidad"),
    ("Forma de pago", "texto"),
    ("Método de pago", "texto"),
    ("RFC emisor", "texto"),
    ("Nombre emisor", "texto"),
    ("Régimen emisor", "texto"),
    ("RFC receptor", "texto"),
    ("Nombre receptor", "texto"),
    ("Uso CFDI", "texto"),
    ("Subtotal", "moneda"),
    ("Descuento", "moneda"),
    ("Traslados", "moneda"),
    ("Retenciones", "moneda"),
    ("IVA trasladado", "moneda"),
    ("IEPS trasladado", "moneda"),
    ("ISR retenido", "moneda"),
    ("Total", "moneda"),
]

COLUMNAS_CONCEPTOS = [
    ("Archivo", "texto"),
    ("UUID", "texto"),
    ("Serie", "texto"),
    ("Folio", "texto"),
    ("Partida", "cantidad"),
    ("ClaveProdServ", "texto"),
    ("No. identificación", "texto"),
    ("Cantidad", "cantidad"),
    ("Clave unidad", "texto"),
    ("Unidad", "texto"),
    ("Descripción", "texto"),
    ("Valor unitario", "moneda"),
    ("Importe", "moneda"),
    ("Descuento", "moneda"),
    ("ObjetoImp", "texto"),
]

COLUMNAS_IMPUESTOS = [
    ("Archivo", "texto"),
    ("UUID", "texto"),
    ("Nivel", "texto"),
    ("Partida", "cantidad"),
    ("Tipo", "texto"),
    ("Impuesto", "texto"),
    ("Nombre", "texto"),
    ("Tipo factor", "texto"),
    ("Tasa o cuota", "tasa"),
    ("Base", "moneda"),
    ("Importe", "moneda"),
]

COLUMNAS_AUDITORIA = [
    ("Severidad", "texto"),
    ("Código", "texto"),
    ("Archivo", "texto"),
    ("UUID", "texto"),
    ("Mensaje", "texto"),
]


def filas_comprobantes(lote: Lote) -> list[list[object]]:
    filas: list[list[object]] = []
    for c in lote.comprobantes:
        filas.append([
            c.archivo, c.version, c.uuid, c.serie, c.folio, c.fecha, c.fecha_timbrado,
            c.tipo_comprobante, c.moneda, c.tipo_cambio, c.forma_pago, c.metodo_pago,
            c.emisor_rfc, c.emisor_nombre, c.emisor_regimen,
            c.receptor_rfc, c.receptor_nombre, c.receptor_uso_cfdi,
            c.subtotal, c.descuento, c.total_traslados, c.total_retenciones,
            c.iva_trasladado, c.ieps_trasladado, c.isr_retenido, c.total,
        ])
    return filas


def filas_conceptos(lote: Lote) -> list[list[object]]:
    filas: list[list[object]] = []
    for c in lote.comprobantes:
        for i, k in enumerate(c.conceptos, start=1):
            filas.append([
                c.archivo, c.uuid, c.serie, c.folio, Decimal(i), k.clave_prod_serv, k.no_identificacion,
                k.cantidad, k.clave_unidad, k.unidad, k.descripcion, k.valor_unitario, k.importe,
                k.descuento, k.objeto_imp,
            ])
    return filas


def filas_impuestos(lote: Lote) -> list[list[object]]:
    filas: list[list[object]] = []
    for c in lote.comprobantes:
        for imp in c.impuestos:
            filas.append([
                c.archivo, c.uuid, imp.nivel, None if imp.concepto is None else Decimal(imp.concepto),
                imp.tipo, imp.impuesto, NOMBRES_IMPUESTO.get(imp.impuesto, ""), imp.tipo_factor,
                imp.tasa_o_cuota, imp.base, imp.importe,
            ])
    return filas


def filas_auditoria(hallazgos: list[Hallazgo]) -> list[list[object]]:
    filas: list[list[object]] = [[h.severidad, h.codigo, h.archivo, h.uuid, h.mensaje] for h in hallazgos]
    if not hallazgos:
        filas.append(["info", "sin_hallazgos", "", "", "No se encontraron inconsistencias en el lote."])
    filas.append(["info", "alcance", "", "", AVISO_ALCANCE])
    return filas


def _escribir_celda(celda: Cell, valor: object, tipo: str) -> None:
    if valor is None:
        return
    if tipo == "texto":
        texto = texto_seguro(str(valor))
        celda.value = texto
        # Sin esto, openpyxl guardaría un texto que empieza con "=" como fórmula.
        celda.data_type = "s"
        return
    numero = _numero(valor) if isinstance(valor, Decimal) else valor
    celda.value = numero
    if tipo == "moneda":
        celda.number_format = FORMATO_MONEDA
    elif tipo == "tasa":
        celda.number_format = FORMATO_TASA
    elif tipo == "cantidad":
        celda.number_format = FORMATO_CANTIDAD


def _hoja(ws: Worksheet, columnas: list[tuple[str, str]], filas: list[list[object]]) -> None:
    for col, (titulo, _) in enumerate(columnas, start=1):
        celda = ws.cell(row=1, column=col, value=titulo)
        celda.fill = _ENCABEZADO_FILL
        celda.font = _ENCABEZADO_FONT
        celda.alignment = Alignment(vertical="center")

    anchos = [len(titulo) for titulo, _ in columnas]
    for fila_idx, fila in enumerate(filas, start=2):
        for col, ((_, tipo), valor) in enumerate(zip(columnas, fila), start=1):
            _escribir_celda(ws.cell(row=fila_idx, column=col), valor, tipo)
            if valor is not None:
                largo = len(f"{valor:,.2f}") if isinstance(valor, Decimal) and tipo == "moneda" else len(str(valor))
                anchos[col - 1] = max(anchos[col - 1], largo)

    for col, ancho in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(col)].width = min(max(ancho + 2, 8), 60)

    ws.freeze_panes = "A2"
    if filas:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columnas))}{len(filas) + 1}"


def exportar_xlsx(lote: Lote, hallazgos: list[Hallazgo], destino: str | os.PathLike[str]) -> Path:
    """Escribe el libro con las hojas Comprobantes, Conceptos, Impuestos y Auditoria."""
    destino = Path(destino)
    wb = Workbook()
    ws = wb.active
    ws.title = "Comprobantes"
    _hoja(ws, COLUMNAS_COMPROBANTES, filas_comprobantes(lote))
    _hoja(wb.create_sheet("Conceptos"), COLUMNAS_CONCEPTOS, filas_conceptos(lote))
    _hoja(wb.create_sheet("Impuestos"), COLUMNAS_IMPUESTOS, filas_impuestos(lote))
    _hoja(wb.create_sheet("Auditoria"), COLUMNAS_AUDITORIA, filas_auditoria(hallazgos))
    wb.properties.creator = "cfdi-to-excel"
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)
    return destino


def _texto_csv(valor: object, tipo: str) -> str:
    if valor is None:
        return ""
    if tipo == "texto":
        return texto_seguro(str(valor))
    if isinstance(valor, Decimal):
        return format(valor, "f")
    return str(valor)


def _escribir_csv(destino: Path, columnas: list[tuple[str, str]], filas: list[list[object]]) -> None:
    with destino.open("w", encoding="utf-8-sig", newline="") as fh:
        escritor = csv.writer(fh)
        escritor.writerow([titulo for titulo, _ in columnas])
        for fila in filas:
            escritor.writerow([_texto_csv(v, tipo) for (_, tipo), v in zip(columnas, fila)])


def rutas_csv(destino: str | os.PathLike[str]) -> dict[str, Path]:
    """reporte.csv -> reporte.csv, reporte_conceptos.csv, reporte_impuestos.csv, reporte_auditoria.csv."""
    destino = Path(destino)
    base = destino.with_suffix("") if destino.suffix.lower() == ".csv" else destino
    return {
        "comprobantes": base.with_name(base.name + ".csv"),
        "conceptos": base.with_name(base.name + "_conceptos.csv"),
        "impuestos": base.with_name(base.name + "_impuestos.csv"),
        "auditoria": base.with_name(base.name + "_auditoria.csv"),
    }


def exportar_csv(lote: Lote, hallazgos: list[Hallazgo], destino: str | os.PathLike[str]) -> list[Path]:
    """Escribe cuatro CSV en UTF-8 con BOM. Devuelve las rutas generadas."""
    rutas = rutas_csv(destino)
    rutas["comprobantes"].parent.mkdir(parents=True, exist_ok=True)
    _escribir_csv(rutas["comprobantes"], COLUMNAS_COMPROBANTES, filas_comprobantes(lote))
    _escribir_csv(rutas["conceptos"], COLUMNAS_CONCEPTOS, filas_conceptos(lote))
    _escribir_csv(rutas["impuestos"], COLUMNAS_IMPUESTOS, filas_impuestos(lote))
    _escribir_csv(rutas["auditoria"], COLUMNAS_AUDITORIA, filas_auditoria(hallazgos))
    return list(rutas.values())
