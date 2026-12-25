"""Convierte CFDI 4.0 y 3.3 (XML del SAT) a Excel y CSV, con auditoría local del lote."""

from cfdi_to_excel.audit import Hallazgo, auditar_lote
from cfdi_to_excel.exporters import exportar_csv, exportar_xlsx
from cfdi_to_excel.models import ArchivoFallido, Comprobante, Concepto, Impuesto, Lote
from cfdi_to_excel.parser import CfdiError, buscar_xml, leer_cfdi, leer_lote

__version__ = "0.1.0"

__all__ = [
    "ArchivoFallido",
    "CfdiError",
    "Comprobante",
    "Concepto",
    "Hallazgo",
    "Impuesto",
    "Lote",
    "__version__",
    "auditar_lote",
    "buscar_xml",
    "exportar_csv",
    "exportar_xlsx",
    "leer_cfdi",
    "leer_lote",
]
