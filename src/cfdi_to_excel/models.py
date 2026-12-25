"""Estructuras de datos que representan un CFDI ya leído."""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path


@dataclass
class Concepto:
    clave_prod_serv: str = ""
    no_identificacion: str = ""
    cantidad: Decimal | None = None
    clave_unidad: str = ""
    unidad: str = ""
    descripcion: str = ""
    valor_unitario: Decimal | None = None
    importe: Decimal | None = None
    descuento: Decimal | None = None
    objeto_imp: str = ""


@dataclass
class Impuesto:
    """Un traslado o una retención, a nivel comprobante o de concepto."""

    tipo: str  # "Traslado" o "Retención"
    impuesto: str = ""  # 001 ISR, 002 IVA, 003 IEPS
    tipo_factor: str = ""
    tasa_o_cuota: Decimal | None = None
    base: Decimal | None = None
    importe: Decimal | None = None
    nivel: str = "comprobante"  # "comprobante" o "concepto"
    concepto: int | None = None  # número de partida (1..n) cuando nivel == "concepto"


NOMBRES_IMPUESTO = {"001": "ISR", "002": "IVA", "003": "IEPS"}


@dataclass
class Comprobante:
    archivo: str
    ruta: Path | None = None
    version: str = ""
    serie: str = ""
    folio: str = ""
    fecha: str = ""
    tipo_comprobante: str = ""
    moneda: str = ""
    tipo_cambio: Decimal | None = None
    forma_pago: str = ""
    metodo_pago: str = ""
    lugar_expedicion: str = ""
    subtotal: Decimal | None = None
    descuento: Decimal | None = None
    total_traslados: Decimal | None = None
    total_retenciones: Decimal | None = None
    iva_trasladado: Decimal = Decimal("0")
    isr_retenido: Decimal = Decimal("0")
    ieps_trasladado: Decimal = Decimal("0")
    total: Decimal | None = None
    emisor_rfc: str = ""
    emisor_nombre: str = ""
    emisor_regimen: str = ""
    receptor_rfc: str = ""
    receptor_nombre: str = ""
    receptor_uso_cfdi: str = ""
    uuid: str = ""
    fecha_timbrado: str = ""
    conceptos: list[Concepto] = field(default_factory=list)
    impuestos: list[Impuesto] = field(default_factory=list)


@dataclass
class ArchivoFallido:
    """Un XML que no se pudo convertir: malformado, ilegible o no es CFDI."""

    archivo: str
    motivo: str
    detalle: str
    ruta: Path | None = None


@dataclass
class Lote:
    comprobantes: list[Comprobante] = field(default_factory=list)
    fallidos: list[ArchivoFallido] = field(default_factory=list)
