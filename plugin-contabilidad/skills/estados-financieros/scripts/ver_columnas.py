# -*- coding: utf-8 -*-
"""Muestra, hoja por hoja, qué columna corresponde a qué mes y año.

Sirve para elegir --balanza-columna / --anterior-columna sin abrir el Excel,
sobre todo en libros armados a mano donde conviven columnas de varios años.

    python -I ver_columnas.py "archivo.xlsx"
"""
import pathlib
import sys

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

import openpyxl  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

from eeff.balanza import MESES, _anio, normalizar  # noqa: E402


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass
    if len(sys.argv) != 2:
        print(__doc__)
        return 1
    wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
    for ws in wb.worksheets:
        for fila in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 30)):
            meses = [c for c in fila if normalizar(c.value) in MESES]
            if len(meses) >= 1 and any(normalizar(c.value).startswith(("numero de cuenta", "descripcion")) for c in fila):
                print(f"Hoja '{ws.title}' (encabezado en la fila {fila[0].row}):")
                for c in meses:
                    anio = _anio(ws.cell(c.row - 1, c.column).value) if c.row > 1 else None
                    print(f"  columna {get_column_letter(c.column)}: {c.value} {anio or '(año ?)'}")
                break
    return 0


if __name__ == "__main__":
    sys.exit(main())
