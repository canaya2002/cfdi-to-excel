from decimal import Decimal

import pytest

from cfdi_to_excel.parser import CfdiError, buscar_xml, leer_cfdi, leer_lote, parsear_xml


def test_cfdi_40_campos_principales(fixtures):
    c = leer_cfdi(fixtures / "ingreso_40.xml")
    assert c.version == "4.0"
    assert (c.serie, c.folio) == ("A", "1001")
    assert c.fecha == "2026-03-02T10:15:00"
    assert c.tipo_comprobante == "I"
    assert c.moneda == "MXN"
    assert c.forma_pago == "03"
    assert c.metodo_pago == "PUE"
    assert c.subtotal == Decimal("1000.00")
    assert c.descuento is None
    assert c.total_traslados == Decimal("160.00")
    assert c.iva_trasladado == Decimal("160.00")
    assert c.total == Decimal("1160.00")
    assert c.emisor_rfc == "XAXX010101000"
    assert c.emisor_regimen == "612"
    assert c.receptor_rfc == "XEXX010101000"
    assert c.receptor_uso_cfdi == "S01"
    assert c.uuid == "5F3A2B1C-9D8E-4F70-A1B2-C3D4E5F60718"
    assert c.fecha_timbrado == "2026-03-02T10:16:05"


def test_cfdi_40_conceptos(fixtures):
    c = leer_cfdi(fixtures / "ingreso_40.xml")
    assert len(c.conceptos) == 1
    k = c.conceptos[0]
    assert k.clave_prod_serv == "81112100"
    assert k.cantidad == Decimal("2")
    assert k.unidad == "Unidad de servicio"
    assert k.descripcion == "Servicio de desarrollo de software"
    assert k.valor_unitario == Decimal("500.00")
    assert k.importe == Decimal("1000.00")


def test_cfdi_33(fixtures):
    c = leer_cfdi(fixtures / "ingreso_33.xml")
    assert c.version == "3.3"
    assert c.serie == "B"
    assert c.total == Decimal("290.00")
    assert c.uuid == "0F1E2D3C-4B5A-4968-8776-655443322110"
    assert c.conceptos[0].descripcion == "Artículo de prueba"


def test_retenciones_y_descuento(fixtures):
    c = leer_cfdi(fixtures / "honorarios_retenciones.xml")
    assert c.descuento == Decimal("500.00")
    assert c.total_retenciones == Decimal("1963.33")
    assert c.isr_retenido == Decimal("950.00")
    assert c.iva_trasladado == Decimal("1520.00")
    assert c.conceptos[0].descuento == Decimal("500.00")
    # El desglose incluye el nivel comprobante y el de cada concepto, sin duplicar totales.
    niveles = [i.nivel for i in c.impuestos]
    assert niveles.count("comprobante") == 3
    assert niveles.count("concepto") == 3


def test_ieps_y_tipo_cambio(fixtures):
    c = leer_cfdi(fixtures / "dolares_ieps.xml")
    assert c.moneda == "USD"
    assert c.tipo_cambio == Decimal("17.2500")
    assert c.ieps_trasladado == Decimal("16.00")
    assert c.iva_trasladado == Decimal("6.40")


def test_impuestos_solo_en_conceptos():
    xml = b"""<cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/4" Version="4.0" SubTotal="100" Total="116" Moneda="MXN">
      <cfdi:Conceptos><cfdi:Concepto Descripcion="x" Importe="100">
        <cfdi:Impuestos><cfdi:Traslados>
          <cfdi:Traslado Impuesto="002" Importe="16.00"/>
        </cfdi:Traslados></cfdi:Impuestos>
      </cfdi:Concepto></cfdi:Conceptos>
    </cfdi:Comprobante>"""
    c = parsear_xml(xml, "memoria.xml")
    assert c.total_traslados == Decimal("16.00")
    assert c.iva_trasladado == Decimal("16.00")


def test_bom_utf8(fixtures):
    datos = b"\xef\xbb\xbf" + (fixtures / "ingreso_40.xml").read_bytes()
    assert parsear_xml(datos, "bom.xml").folio == "1001"


def test_sin_timbre(fixtures):
    c = leer_cfdi(fixtures / "sin_timbre.xml")
    assert c.uuid == ""


def test_malformado(fixtures):
    with pytest.raises(CfdiError) as exc:
        leer_cfdi(fixtures / "malformado.xml")
    assert exc.value.motivo == "malformado"


def test_no_cfdi(fixtures):
    with pytest.raises(CfdiError) as exc:
        leer_cfdi(fixtures / "no_cfdi.xml")
    assert exc.value.motivo == "no_cfdi"


def test_version_no_soportada():
    xml = b'<cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/2" Version="2.2"/>'
    with pytest.raises(CfdiError) as exc:
        parsear_xml(xml, "v22.xml")
    assert exc.value.motivo == "version_no_soportada"


def test_doctype_rechazado():
    xml = b'<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "b">]><cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/4" Version="4.0"/>'
    with pytest.raises(CfdiError) as exc:
        parsear_xml(xml, "doctype.xml")
    assert exc.value.motivo == "xml_no_seguro"


def test_monto_invalido():
    xml = b'<cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/4" Version="4.0" SubTotal="mil" Total="1"/>'
    with pytest.raises(CfdiError) as exc:
        parsear_xml(xml, "monto.xml")
    assert exc.value.motivo == "monto_invalido"


def test_archivo_inexistente(tmp_path):
    with pytest.raises(CfdiError) as exc:
        leer_cfdi(tmp_path / "nada.xml")
    assert exc.value.motivo == "ilegible"


def _armar_carpeta(tmp_path, fixtures):
    (tmp_path / "sub").mkdir()
    (tmp_path / "uno.xml").write_bytes((fixtures / "ingreso_40.xml").read_bytes())
    (tmp_path / "DOS.XML").write_bytes((fixtures / "ingreso_33.xml").read_bytes())
    (tmp_path / "notas.txt").write_text("ignorar")
    (tmp_path / "sub" / "tres.xml").write_bytes((fixtures / "honorarios_retenciones.xml").read_bytes())
    return tmp_path


def test_carpeta_sin_recursion(tmp_path, fixtures):
    carpeta = _armar_carpeta(tmp_path, fixtures)
    rutas, _ = buscar_xml([carpeta])
    assert sorted(r.name for r in rutas) == ["DOS.XML", "uno.xml"]


def test_carpeta_recursiva(tmp_path, fixtures):
    carpeta = _armar_carpeta(tmp_path, fixtures)
    rutas, _ = buscar_xml([carpeta], recursivo=True)
    assert sorted(r.name for r in rutas) == ["DOS.XML", "tres.xml", "uno.xml"]


def test_varios_archivos_sin_repetidos(fixtures):
    a = fixtures / "ingreso_40.xml"
    lote = leer_lote([a, a, fixtures / "ingreso_33.xml"])
    assert len(lote.comprobantes) == 2


def test_lote_registra_fallidos_y_continua(tmp_path, fixtures):
    for nombre in ("ingreso_40.xml", "malformado.xml", "no_cfdi.xml"):
        (tmp_path / nombre).write_bytes((fixtures / nombre).read_bytes())
    lote = leer_lote([tmp_path, tmp_path / "no_existe"])
    assert len(lote.comprobantes) == 1
    motivos = sorted(f.motivo for f in lote.fallidos)
    assert motivos == ["malformado", "no_cfdi", "no_encontrado"]
