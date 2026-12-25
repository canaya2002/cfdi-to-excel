"""Auditoría local de consistencia de un lote de CFDI.

Revisa estructura y aritmética de los XML en tu equipo. No consulta al SAT,
así que no dice si un comprobante está vigente o cancelado.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal

from cfdi_to_excel.models import Comprobante, Lote

TOLERANCIA = Decimal("0.02")

AVISO_ALCANCE = (
    "Esta auditoría es una verificación local de estructura y aritmética. "
    "No valida la vigencia ni el estatus de los CFDI ante el SAT."
)

# motivo del parser -> (código de hallazgo, severidad)
_MOTIVOS = {
    "malformado": ("xml_malformado", "error"),
    "xml_no_seguro": ("xml_malformado", "error"),
    "no_cfdi": ("no_es_cfdi", "error"),
    "version_no_soportada": ("no_es_cfdi", "error"),
    "monto_invalido": ("monto_invalido", "error"),
    "ilegible": ("ilegible", "error"),
    "demasiado_grande": ("ilegible", "error"),
    "no_encontrado": ("ruta_no_encontrada", "error"),
}


@dataclass
class Hallazgo:
    severidad: str  # "error", "advertencia" o "info"
    codigo: str
    archivo: str
    uuid: str
    mensaje: str


def _fmt(valor: Decimal) -> str:
    return f"{valor:.2f}"


def revisar_aritmetica(c: Comprobante, tolerancia: Decimal = TOLERANCIA) -> Hallazgo | None:
    if c.subtotal is None or c.total is None:
        faltan = [n for n, v in (("SubTotal", c.subtotal), ("Total", c.total)) if v is None]
        return Hallazgo("error", "aritmetica", c.archivo, c.uuid, f"Falta {' y '.join(faltan)}; no se puede revisar el total")

    descuento = c.descuento or Decimal("0")
    traslados = c.total_traslados or Decimal("0")
    retenciones = c.total_retenciones or Decimal("0")
    esperado = c.subtotal - descuento + traslados - retenciones
    diferencia = esperado - c.total
    if abs(diferencia) <= tolerancia:
        return None
    mensaje = (
        f"Subtotal {_fmt(c.subtotal)} - descuento {_fmt(descuento)} + traslados {_fmt(traslados)} "
        f"- retenciones {_fmt(retenciones)} = {_fmt(esperado)}, pero el Total dice {_fmt(c.total)} "
        f"(diferencia {_fmt(diferencia)})"
    )
    return Hallazgo("error", "aritmetica", c.archivo, c.uuid, mensaje)


def auditar_lote(lote: Lote, tolerancia: Decimal = TOLERANCIA) -> list[Hallazgo]:
    """Devuelve los hallazgos del lote, en orden: archivos fallidos, por comprobante y de lote."""
    hallazgos: list[Hallazgo] = []

    for fallido in lote.fallidos:
        codigo, severidad = _MOTIVOS.get(fallido.motivo, ("no_es_cfdi", "error"))
        hallazgos.append(Hallazgo(severidad, codigo, fallido.archivo, "", fallido.detalle))

    por_uuid: dict[str, list[Comprobante]] = defaultdict(list)
    for c in lote.comprobantes:
        if c.uuid:
            por_uuid[c.uuid].append(c)
        else:
            hallazgos.append(
                Hallazgo("error", "sin_uuid", c.archivo, "", "El XML no tiene TimbreFiscalDigital (sin UUID)")
            )
        problema = revisar_aritmetica(c, tolerancia)
        if problema is not None:
            hallazgos.append(problema)

    for uuid, grupo in por_uuid.items():
        if len(grupo) > 1:
            archivos = ", ".join(c.archivo for c in grupo)
            for c in grupo:
                hallazgos.append(
                    Hallazgo("error", "uuid_duplicado", c.archivo, uuid, f"El UUID aparece {len(grupo)} veces en el lote: {archivos}")
                )

    monedas = sorted({c.moneda or "(sin moneda)" for c in lote.comprobantes})
    if len(monedas) > 1:
        hallazgos.append(
            Hallazgo("advertencia", "monedas_mixtas", "", "", f"El lote mezcla monedas: {', '.join(monedas)}")
        )

    return hallazgos


def tiene_errores(hallazgos: list[Hallazgo]) -> bool:
    return any(h.severidad == "error" for h in hallazgos)
