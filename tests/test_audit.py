from cfdi_to_excel.audit import AVISO_ALCANCE, auditar_lote
from cfdi_to_excel.parser import leer_lote


def _codigos(hallazgos):
    return [h.codigo for h in hallazgos]


def test_lote_limpio(fixtures):
    lote = leer_lote([fixtures / "ingreso_40.xml", fixtures / "ingreso_33.xml", fixtures / "honorarios_retenciones.xml"])
    assert auditar_lote(lote) == []


def test_uuid_duplicado(tmp_path, fixtures):
    datos = (fixtures / "ingreso_40.xml").read_bytes()
    (tmp_path / "original.xml").write_bytes(datos)
    (tmp_path / "copia.xml").write_bytes(datos)
    hallazgos = auditar_lote(leer_lote([tmp_path]))
    duplicados = [h for h in hallazgos if h.codigo == "uuid_duplicado"]
    assert len(duplicados) == 2
    assert {h.archivo for h in duplicados} == {"original.xml", "copia.xml"}
    assert all(h.severidad == "error" for h in duplicados)


def test_uuid_duplicado_ignora_mayusculas(tmp_path, fixtures):
    datos = (fixtures / "ingreso_40.xml").read_bytes()
    (tmp_path / "a.xml").write_bytes(datos)
    (tmp_path / "b.xml").write_bytes(datos.replace(b"5F3A2B1C", b"5f3a2b1c"))
    assert "uuid_duplicado" in _codigos(auditar_lote(leer_lote([tmp_path])))


def test_inconsistencia_aritmetica(fixtures):
    hallazgos = auditar_lote(leer_lote([fixtures / "total_inconsistente.xml"]))
    assert _codigos(hallazgos) == ["aritmetica"]
    assert "1160.00" in hallazgos[0].mensaje
    assert "1200.00" in hallazgos[0].mensaje


def test_tolerancia_de_dos_centavos(tmp_path, fixtures):
    datos = (fixtures / "ingreso_40.xml").read_bytes().replace(b'Total="1160.00"', b'Total="1160.02"')
    (tmp_path / "redondeo.xml").write_bytes(datos)
    assert auditar_lote(leer_lote([tmp_path])) == []
    (tmp_path / "redondeo.xml").write_bytes(datos.replace(b"1160.02", b"1160.03"))
    assert _codigos(auditar_lote(leer_lote([tmp_path]))) == ["aritmetica"]


def test_sin_uuid(fixtures):
    hallazgos = auditar_lote(leer_lote([fixtures / "sin_timbre.xml"]))
    assert _codigos(hallazgos) == ["sin_uuid"]


def test_malformado_y_no_cfdi(fixtures):
    hallazgos = auditar_lote(leer_lote([fixtures / "malformado.xml", fixtures / "no_cfdi.xml"]))
    assert sorted(_codigos(hallazgos)) == ["no_es_cfdi", "xml_malformado"]


def test_monedas_mixtas(fixtures):
    hallazgos = auditar_lote(leer_lote([fixtures / "ingreso_40.xml", fixtures / "dolares_ieps.xml"]))
    assert _codigos(hallazgos) == ["monedas_mixtas"]
    assert hallazgos[0].severidad == "advertencia"
    assert "MXN" in hallazgos[0].mensaje and "USD" in hallazgos[0].mensaje


def test_aviso_de_alcance():
    assert "No valida la vigencia ni el estatus" in AVISO_ALCANCE
    assert "SAT" in AVISO_ALCANCE
