import csv
from decimal import Decimal

from openpyxl import load_workbook

from cfdi_to_excel.audit import auditar_lote
from cfdi_to_excel.exporters import exportar_csv, exportar_xlsx, rutas_csv, texto_seguro
from cfdi_to_excel.parser import leer_lote


def _lote(fixtures, *nombres):
    lote = leer_lote([fixtures / n for n in nombres])
    return lote, auditar_lote(lote)


def test_libro_con_cuatro_hojas(tmp_path, fixtures):
    lote, hallazgos = _lote(fixtures, "ingreso_40.xml", "ingreso_33.xml", "honorarios_retenciones.xml")
    destino = exportar_xlsx(lote, hallazgos, tmp_path / "reporte.xlsx")
    wb = load_workbook(destino)
    assert wb.sheetnames == ["Comprobantes", "Conceptos", "Impuestos", "Auditoria"]

    ws = wb["Comprobantes"]
    encabezados = [c.value for c in ws[1]]
    assert encabezados[0] == "Archivo"
    assert "UUID" in encabezados and "Total" in encabezados
    assert ws.max_row == 4
    assert ws.freeze_panes == "A2"
    assert ws["A1"].font.bold

    fila = dict(zip(encabezados, [c.value for c in ws[2]]))
    assert fila["UUID"] == "5F3A2B1C-9D8E-4F70-A1B2-C3D4E5F60718"
    assert fila["Total"] == 1160
    assert isinstance(fila["Subtotal"], (int, float))
    assert ws.cell(row=2, column=encabezados.index("Total") + 1).number_format == "#,##0.00"
    assert ws.column_dimensions["A"].width > 8

    conceptos = wb["Conceptos"]
    assert conceptos.max_row == 4
    enc_c = [c.value for c in conceptos[1]]
    assert conceptos.cell(row=2, column=enc_c.index("UUID") + 1).value == fila["UUID"]

    impuestos = wb["Impuestos"]
    assert impuestos.max_row > 1
    assert "Retención" in [c.value for c in impuestos["E"]]

    auditoria = wb["Auditoria"]
    mensajes = [c.value for c in auditoria["E"]]
    assert any("sin_hallazgos" == c.value for c in auditoria["B"])
    assert any("No valida la vigencia" in (m or "") for m in mensajes)


def test_auditoria_en_libro(tmp_path, fixtures):
    lote, hallazgos = _lote(fixtures, "total_inconsistente.xml", "malformado.xml")
    wb = load_workbook(exportar_xlsx(lote, hallazgos, tmp_path / "a.xlsx"))
    codigos = [c.value for c in wb["Auditoria"]["B"]]
    assert "aritmetica" in codigos
    assert "xml_malformado" in codigos


def test_descuento_negativo_sigue_siendo_numero(tmp_path):
    from cfdi_to_excel.models import Comprobante, Lote

    c = Comprobante(archivo="n.xml", descuento=Decimal("-10.00"), total=Decimal("-5.00"))
    destino = exportar_xlsx(Lote(comprobantes=[c]), [], tmp_path / "neg.xlsx")
    ws = load_workbook(destino)["Comprobantes"]
    enc = [x.value for x in ws[1]]
    assert ws.cell(row=2, column=enc.index("Descuento") + 1).value == -10
    assert ws.cell(row=2, column=enc.index("Total") + 1).value == -5

    exportar_csv(Lote(comprobantes=[c]), [], tmp_path / "neg.csv")
    with (tmp_path / "neg.csv").open(encoding="utf-8-sig", newline="") as fh:
        filas = list(csv.reader(fh))
    assert filas[1][enc.index("Descuento")] == "-10.00"


def test_inyeccion_en_excel(tmp_path, fixtures):
    lote, hallazgos = _lote(fixtures, "inyeccion.xml")
    wb = load_workbook(exportar_xlsx(lote, hallazgos, tmp_path / "iny.xlsx"))
    ws = wb["Comprobantes"]
    enc = [c.value for c in ws[1]]
    valores = dict(zip(enc, ws[2]))
    assert valores["Serie"].value == "'=1+1"
    assert valores["Serie"].data_type == "s"
    assert valores["Folio"].value == "'-cmd"
    assert valores["Nombre emisor"].value == "'@SUM(1,2)"
    assert valores["Nombre receptor"].value.startswith("'=HYPERLINK(")
    assert valores["Nombre receptor"].data_type == "s"
    descripciones = [c.value for c in wb["Conceptos"]["K"]]
    assert "'+1 ajuste" in descripciones
    assert "'-cmd | calc" in descripciones


def test_csv_bom_y_acentos(tmp_path, fixtures):
    lote, hallazgos = _lote(fixtures, "ingreso_33.xml")
    generados = exportar_csv(lote, hallazgos, tmp_path / "reporte.csv")
    assert [p.name for p in generados] == [
        "reporte.csv", "reporte_conceptos.csv", "reporte_impuestos.csv", "reporte_auditoria.csv"
    ]
    for ruta in generados:
        assert ruta.read_bytes().startswith(b"\xef\xbb\xbf")
    texto = (tmp_path / "reporte_conceptos.csv").read_text(encoding="utf-8-sig")
    assert "Artículo de prueba" in texto


def test_inyeccion_en_csv(tmp_path, fixtures):
    lote, hallazgos = _lote(fixtures, "inyeccion.xml")
    exportar_csv(lote, hallazgos, tmp_path / "iny.csv")
    with (tmp_path / "iny.csv").open(encoding="utf-8-sig", newline="") as fh:
        filas = list(csv.DictReader(fh))
    fila = filas[0]
    assert fila["Serie"] == "'=1+1"
    assert fila["Folio"] == "'-cmd"
    assert fila["Nombre emisor"] == "'@SUM(1,2)"
    assert fila["Nombre receptor"].startswith("'=HYPERLINK(")
    assert fila["Descuento"] == "50.00"
    with (tmp_path / "iny_conceptos.csv").open(encoding="utf-8-sig", newline="") as fh:
        conceptos = list(csv.DictReader(fh))
    assert conceptos[0]["Descripción"] == "'+1 ajuste"
    assert conceptos[1]["Descripción"] == "'-cmd | calc"


def test_texto_seguro():
    assert texto_seguro("=1+1") == "'=1+1"
    assert texto_seguro("+1") == "'+1"
    assert texto_seguro("-cmd") == "'-cmd"
    assert texto_seguro("@SUM(A1)") == "'@SUM(A1)"
    assert texto_seguro("\tvalor") == "'\tvalor"
    assert texto_seguro("\rvalor") == "'\rvalor"
    assert texto_seguro("Servicio normal") == "Servicio normal"
    assert texto_seguro("") == ""


def test_rutas_csv(tmp_path):
    rutas = rutas_csv(tmp_path / "salida.csv")
    assert rutas["auditoria"].name == "salida_auditoria.csv"
