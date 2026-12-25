"""Lectura de CFDI 4.0 y 3.3 a partir de archivos XML."""

from __future__ import annotations

import os
from decimal import Decimal, InvalidOperation
from pathlib import Path
from xml.etree import ElementTree as ET

from cfdi_to_excel.models import ArchivoFallido, Comprobante, Concepto, Impuesto, Lote

NS_CFDI = {
    "4.0": "http://www.sat.gob.mx/cfd/4",
    "3.3": "http://www.sat.gob.mx/cfd/3",
}
NS_TFD = "http://www.sat.gob.mx/TimbreFiscalDigital"

# Un CFDI normal pesa unos cuantos KB; algo mucho más grande casi siempre es otra cosa.
MAX_BYTES = 20 * 1024 * 1024


class CfdiError(Exception):
    """El archivo no se pudo leer como CFDI. El atributo motivo es una clave corta."""

    def __init__(self, motivo: str, detalle: str) -> None:
        super().__init__(detalle)
        self.motivo = motivo
        self.detalle = detalle


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _ns(tag: str) -> str:
    return tag[1:].split("}", 1)[0] if tag.startswith("{") else ""


def _hijos(elemento: ET.Element, nombre: str) -> list[ET.Element]:
    return [h for h in elemento if _local(h.tag) == nombre]


def _hijo(elemento: ET.Element | None, nombre: str) -> ET.Element | None:
    if elemento is None:
        return None
    hijos = _hijos(elemento, nombre)
    return hijos[0] if hijos else None


def _attr(elemento: ET.Element | None, nombre: str) -> str:
    if elemento is None:
        return ""
    return (elemento.get(nombre) or "").strip()


def _decimal(valor: str, campo: str) -> Decimal | None:
    valor = valor.strip()
    if not valor:
        return None
    try:
        numero = Decimal(valor)
    except InvalidOperation:
        raise CfdiError("monto_invalido", f"El atributo {campo} no es un número: {valor!r}") from None
    if not numero.is_finite():
        raise CfdiError("monto_invalido", f"El atributo {campo} no es un número finito: {valor!r}")
    return numero


def _leer_impuestos(nodo_impuestos: ET.Element | None, nivel: str, concepto: int | None) -> list[Impuesto]:
    if nodo_impuestos is None:
        return []
    resultado: list[Impuesto] = []
    for grupo, tipo, nombre in (("Traslados", "Traslado", "Traslado"), ("Retenciones", "Retención", "Retencion")):
        contenedor = _hijo(nodo_impuestos, grupo)
        if contenedor is None:
            continue
        for nodo in _hijos(contenedor, nombre):
            resultado.append(
                Impuesto(
                    tipo=tipo,
                    impuesto=_attr(nodo, "Impuesto"),
                    tipo_factor=_attr(nodo, "TipoFactor"),
                    tasa_o_cuota=_decimal(_attr(nodo, "TasaOCuota"), "TasaOCuota"),
                    base=_decimal(_attr(nodo, "Base"), "Base"),
                    importe=_decimal(_attr(nodo, "Importe"), "Importe"),
                    nivel=nivel,
                    concepto=concepto,
                )
            )
    return resultado


def _suma(valores: list[Decimal | None]) -> Decimal:
    total = Decimal("0")
    for v in valores:
        if v is not None:
            total += v
    return total


def _buscar_timbre(raiz: ET.Element) -> ET.Element | None:
    # El timbre vive en cfdi:Complemento, pero algunos PAC lo anidan distinto;
    # se busca en todo el árbol y se prefiere el que declara el namespace del TFD.
    candidatos = [e for e in raiz.iter() if _local(e.tag) == "TimbreFiscalDigital"]
    for e in candidatos:
        if _ns(e.tag) == NS_TFD:
            return e
    return candidatos[0] if candidatos else None


def parsear_xml(datos: bytes, archivo: str, ruta: Path | None = None) -> Comprobante:
    """Convierte el contenido de un XML en un Comprobante."""
    cabecera = datos[:4096].upper()
    if b"<!DOCTYPE" in cabecera or b"<!ENTITY" in datos.upper():
        raise CfdiError("xml_no_seguro", "El XML declara DOCTYPE o entidades; no se procesa")
    try:
        raiz = ET.fromstring(datos)
    except ET.ParseError as exc:
        raise CfdiError("malformado", f"XML malformado: {exc}") from None

    if _local(raiz.tag) != "Comprobante":
        raise CfdiError("no_cfdi", f"El elemento raíz es <{_local(raiz.tag)}>, no <cfdi:Comprobante>")

    version = _attr(raiz, "Version") or _attr(raiz, "version")
    ns = _ns(raiz.tag)
    if version not in NS_CFDI:
        raise CfdiError("version_no_soportada", f"Versión de CFDI no soportada: {version or '(sin versión)'}")
    if ns and ns != NS_CFDI[version]:
        raise CfdiError("no_cfdi", f"El namespace {ns} no corresponde a CFDI {version}")

    c = Comprobante(archivo=archivo, ruta=ruta, version=version)
    c.serie = _attr(raiz, "Serie")
    c.folio = _attr(raiz, "Folio")
    c.fecha = _attr(raiz, "Fecha")
    c.tipo_comprobante = _attr(raiz, "TipoDeComprobante")
    c.moneda = _attr(raiz, "Moneda").upper()
    c.tipo_cambio = _decimal(_attr(raiz, "TipoCambio"), "TipoCambio")
    c.forma_pago = _attr(raiz, "FormaPago")
    c.metodo_pago = _attr(raiz, "MetodoPago")
    c.lugar_expedicion = _attr(raiz, "LugarExpedicion")
    c.subtotal = _decimal(_attr(raiz, "SubTotal"), "SubTotal")
    c.descuento = _decimal(_attr(raiz, "Descuento"), "Descuento")
    c.total = _decimal(_attr(raiz, "Total"), "Total")

    emisor = _hijo(raiz, "Emisor")
    c.emisor_rfc = _attr(emisor, "Rfc").upper()
    c.emisor_nombre = _attr(emisor, "Nombre")
    c.emisor_regimen = _attr(emisor, "RegimenFiscal")

    receptor = _hijo(raiz, "Receptor")
    c.receptor_rfc = _attr(receptor, "Rfc").upper()
    c.receptor_nombre = _attr(receptor, "Nombre")
    c.receptor_uso_cfdi = _attr(receptor, "UsoCFDI")

    impuestos_concepto: list[Impuesto] = []
    conceptos = _hijo(raiz, "Conceptos")
    if conceptos is not None:
        for i, nodo in enumerate(_hijos(conceptos, "Concepto"), start=1):
            c.conceptos.append(
                Concepto(
                    clave_prod_serv=_attr(nodo, "ClaveProdServ"),
                    no_identificacion=_attr(nodo, "NoIdentificacion"),
                    cantidad=_decimal(_attr(nodo, "Cantidad"), "Cantidad"),
                    clave_unidad=_attr(nodo, "ClaveUnidad"),
                    unidad=_attr(nodo, "Unidad"),
                    descripcion=_attr(nodo, "Descripcion"),
                    valor_unitario=_decimal(_attr(nodo, "ValorUnitario"), "ValorUnitario"),
                    importe=_decimal(_attr(nodo, "Importe"), "Importe"),
                    descuento=_decimal(_attr(nodo, "Descuento"), "Descuento"),
                    objeto_imp=_attr(nodo, "ObjetoImp"),
                )
            )
            impuestos_concepto.extend(_leer_impuestos(_hijo(nodo, "Impuestos"), "concepto", i))

    # Solo el nodo cfdi:Impuestos hijo directo del comprobante; los de cada concepto
    # son el detalle y sumarlos duplicaría los importes.
    impuestos_globales = None
    for h in raiz:
        if _local(h.tag) == "Impuestos":
            impuestos_globales = h
            break
    impuestos_comprobante = _leer_impuestos(impuestos_globales, "comprobante", None)
    c.impuestos = impuestos_comprobante + impuestos_concepto

    base_calculo = impuestos_comprobante or impuestos_concepto
    traslados = _decimal(_attr(impuestos_globales, "TotalImpuestosTrasladados"), "TotalImpuestosTrasladados")
    retenciones = _decimal(_attr(impuestos_globales, "TotalImpuestosRetenidos"), "TotalImpuestosRetenidos")
    if traslados is None and any(i.tipo == "Traslado" for i in base_calculo):
        traslados = _suma([i.importe for i in base_calculo if i.tipo == "Traslado"])
    if retenciones is None and any(i.tipo == "Retención" for i in base_calculo):
        retenciones = _suma([i.importe for i in base_calculo if i.tipo == "Retención"])
    c.total_traslados = traslados
    c.total_retenciones = retenciones

    c.iva_trasladado = _suma([i.importe for i in base_calculo if i.tipo == "Traslado" and i.impuesto == "002"])
    c.ieps_trasladado = _suma([i.importe for i in base_calculo if i.tipo == "Traslado" and i.impuesto == "003"])
    c.isr_retenido = _suma([i.importe for i in base_calculo if i.tipo == "Retención" and i.impuesto == "001"])

    timbre = _buscar_timbre(raiz)
    if timbre is not None:
        c.uuid = _attr(timbre, "UUID").upper()
        c.fecha_timbrado = _attr(timbre, "FechaTimbrado")
    return c


def leer_cfdi(ruta: str | os.PathLike[str]) -> Comprobante:
    """Lee un archivo XML y devuelve el comprobante. Lanza CfdiError si falla."""
    ruta = Path(ruta)
    try:
        tamano = ruta.stat().st_size
        if tamano > MAX_BYTES:
            raise CfdiError("demasiado_grande", f"El archivo pesa {tamano} bytes; el límite es {MAX_BYTES}")
        datos = ruta.read_bytes()
    except OSError as exc:
        raise CfdiError("ilegible", f"No se pudo leer el archivo: {exc.strerror or exc}") from None
    return parsear_xml(datos, archivo=ruta.name, ruta=ruta)


def _es_xml(ruta: Path) -> bool:
    return ruta.suffix.lower() == ".xml"


def buscar_xml(
    entradas: list[str | os.PathLike[str]], recursivo: bool = False
) -> tuple[list[Path], list[ArchivoFallido]]:
    """Resuelve archivos y carpetas a una lista ordenada de XML, sin repetidos.

    Devuelve también las entradas que no existen o no son XML.
    """
    encontrados: list[Path] = []
    problemas: list[ArchivoFallido] = []
    vistos: set[Path] = set()

    def agregar(p: Path) -> None:
        clave = p.resolve()
        if clave not in vistos:
            vistos.add(clave)
            encontrados.append(p)

    for entrada in entradas:
        p = Path(entrada)
        if p.is_dir():
            candidatos = p.rglob("*") if recursivo else p.glob("*")
            for hijo in sorted(candidatos):
                if hijo.is_file() and _es_xml(hijo):
                    agregar(hijo)
        elif p.is_file():
            if _es_xml(p):
                agregar(p)
            else:
                problemas.append(ArchivoFallido(str(p), "no_cfdi", "El archivo no tiene extensión .xml", p))
        else:
            problemas.append(ArchivoFallido(str(p), "no_encontrado", "La ruta no existe", p))
    return encontrados, problemas


def _nombre_relativo(ruta: Path, bases: list[Path]) -> str:
    for base in bases:
        try:
            return str(ruta.relative_to(base))
        except ValueError:
            continue
    return ruta.name


def leer_lote(entradas: list[str | os.PathLike[str]], recursivo: bool = False) -> Lote:
    """Lee todos los XML indicados (archivos o carpetas) sin detenerse en los que fallan."""
    rutas, problemas = buscar_xml(entradas, recursivo)
    bases = [Path(e) for e in entradas if Path(e).is_dir()]
    lote = Lote(fallidos=list(problemas))
    for ruta in rutas:
        nombre = _nombre_relativo(ruta, bases)
        try:
            c = leer_cfdi(ruta)
        except CfdiError as exc:
            lote.fallidos.append(ArchivoFallido(nombre, exc.motivo, exc.detalle, ruta))
            continue
        c.archivo = nombre
        lote.comprobantes.append(c)
    return lote
