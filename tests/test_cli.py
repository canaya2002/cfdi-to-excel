import pytest
from openpyxl import load_workbook

from cfdi_to_excel import __version__
from cfdi_to_excel.cli import main


def test_version(capsys):
    with pytest.raises(SystemExit) as exc:
        main(["--version"])
    assert exc.value.code == 0
    assert __version__ in capsys.readouterr().out


def test_genera_xlsx(tmp_path, fixtures):
    salida = tmp_path / "reporte.xlsx"
    codigo = main([str(fixtures / "ingreso_40.xml"), "-o", str(salida)])
    assert codigo == 0
    assert load_workbook(salida).sheetnames[0] == "Comprobantes"


def test_carpeta_csv_y_recursivo(tmp_path, fixtures, capsys):
    carpeta = tmp_path / "xmls"
    (carpeta / "2026").mkdir(parents=True)
    (carpeta / "a.xml").write_bytes((fixtures / "ingreso_40.xml").read_bytes())
    (carpeta / "2026" / "b.xml").write_bytes((fixtures / "ingreso_33.xml").read_bytes())

    salida = tmp_path / "r.xlsx"
    assert main([str(carpeta), "-o", str(salida)]) == 0
    assert load_workbook(salida)["Comprobantes"].max_row == 2

    csv_salida = tmp_path / "r.csv"
    assert main([str(carpeta), "-o", str(salida), "--csv", str(csv_salida), "--recursive"]) == 0
    assert load_workbook(salida)["Comprobantes"].max_row == 3
    assert csv_salida.exists()
    assert (tmp_path / "r_auditoria.csv").exists()
    assert "No valida la vigencia" in capsys.readouterr().out


def test_strict_con_errores(tmp_path, fixtures):
    salida = tmp_path / "s.xlsx"
    args = [str(fixtures / "total_inconsistente.xml"), "-o", str(salida), "--strict"]
    assert main(args) == 2
    assert salida.exists()  # el reporte se genera aunque falle la auditoría
    assert main([str(fixtures / "total_inconsistente.xml"), "-o", str(salida)]) == 0


def test_strict_lote_limpio(tmp_path, fixtures):
    assert main([str(fixtures / "ingreso_40.xml"), "-o", str(tmp_path / "ok.xlsx"), "--strict"]) == 0


def test_solo_csv(tmp_path, fixtures):
    csv_salida = tmp_path / "solo.csv"
    assert main([str(fixtures / "ingreso_40.xml"), "--csv", str(csv_salida), "--no-xlsx"]) == 0
    assert csv_salida.exists()
    assert not (tmp_path / "cfdi.xlsx").exists()


def test_sin_xml(tmp_path, capsys):
    vacia = tmp_path / "vacia"
    vacia.mkdir()
    assert main([str(vacia)]) == 1
    assert "no se encontraron" in capsys.readouterr().err


def test_no_xlsx_sin_csv(fixtures, capsys):
    assert main([str(fixtures / "ingreso_40.xml"), "--no-xlsx"]) == 1
