"""Interfaz de línea de comandos: cfdi-to-excel."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from cfdi_to_excel import __version__
from cfdi_to_excel.audit import AVISO_ALCANCE, auditar_lote, tiene_errores
from cfdi_to_excel.exporters import exportar_csv, exportar_xlsx
from cfdi_to_excel.parser import leer_lote


def construir_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="cfdi-to-excel",
        description="Convierte CFDI 4.0 y 3.3 (XML) a un libro de Excel y, si se pide, a CSV.",
        epilog="Ejemplo: cfdi-to-excel ./xmls -o reporte.xlsx --csv reporte.csv --recursive",
    )
    parser.add_argument("entradas", nargs="+", metavar="RUTA", help="archivos XML o carpetas con XML")
    parser.add_argument("-o", "--output", default="cfdi.xlsx", metavar="ARCHIVO", help="libro .xlsx de salida (por defecto: cfdi.xlsx)")
    parser.add_argument("--csv", metavar="ARCHIVO", help="además genera CSV (ARCHIVO, ARCHIVO_conceptos.csv, ...)")
    parser.add_argument("--no-xlsx", action="store_true", help="no genera el libro de Excel (útil junto con --csv)")
    parser.add_argument("-r", "--recursive", action="store_true", help="busca XML también en subcarpetas")
    parser.add_argument("--strict", action="store_true", help="termina con código 2 si la auditoría encuentra errores")
    parser.add_argument("-q", "--quiet", action="store_true", help="no imprime el resumen")
    parser.add_argument("--version", action="version", version=f"cfdi-to-excel {__version__}")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = construir_parser().parse_args(argv)

    if args.no_xlsx and not args.csv:
        print("cfdi-to-excel: --no-xlsx requiere --csv", file=sys.stderr)
        return 1

    lote = leer_lote(args.entradas, recursivo=args.recursive)
    if not lote.comprobantes and not lote.fallidos:
        print("cfdi-to-excel: no se encontraron archivos .xml", file=sys.stderr)
        return 1

    hallazgos = auditar_lote(lote)
    generados: list[Path] = []
    try:
        if not args.no_xlsx:
            generados.append(exportar_xlsx(lote, hallazgos, args.output))
        if args.csv:
            generados.extend(exportar_csv(lote, hallazgos, args.csv))
    except OSError as exc:
        print(f"cfdi-to-excel: no se pudo escribir la salida: {exc}", file=sys.stderr)
        return 1

    errores = sum(1 for h in hallazgos if h.severidad == "error")
    advertencias = sum(1 for h in hallazgos if h.severidad == "advertencia")

    if not args.quiet:
        print(f"Comprobantes leídos: {len(lote.comprobantes)}")
        if lote.fallidos:
            print(f"Archivos no convertidos: {len(lote.fallidos)}")
        print(f"Auditoría: {errores} error(es), {advertencias} advertencia(s)")
        for h in hallazgos:
            if h.severidad != "info":
                donde = f" [{h.archivo}]" if h.archivo else ""
                print(f"  {h.severidad}: {h.codigo}{donde}: {h.mensaje}")
        for ruta in generados:
            print(f"Generado: {ruta}")
        print(AVISO_ALCANCE)

    if args.strict and tiene_errores(hallazgos):
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
