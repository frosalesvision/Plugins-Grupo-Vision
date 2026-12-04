# -*- coding: utf-8 -*-
"""Lectura de una balanza de comprobación exportada a Excel.

Formato que entiende (el del reporte de Grupo Visión y el de muchos sistemas
contables): una fila de encabezado con "Número de cuenta" y "Descripción", y a
la derecha una columna por mes con el saldo al cierre de ese mes. Encima de
cada mes, una fila con el año. Los códigos de cuenta separan niveles con
guiones: 01, 01-01, 01-01-07, 01-01-07-001, ...

Signo: el de la balanza (deudor positivo, acreedor negativo). El cálculo
cambia el signo donde corresponde; aquí no se toca nada.

Otro formato de exportación = otra función de lectura que devuelva la misma
`Balanza`. El resto del núcleo no cambia.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

MESES = {
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5, "june": 6,
    "july": 7, "august": 8, "september": 9, "october": 10, "november": 11, "december": 12,
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}
_CODIGO = re.compile(r"^\d+(-\d+)*$")


def normalizar(texto) -> str:
    """Minúsculas, sin tildes y con espacios simples: para comparar etiquetas."""
    if texto is None:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", t).strip().lower()


@dataclass
class Cuenta:
    codigo: str
    descripcion: str
    saldo: float

    @property
    def nivel(self) -> int:
        return self.codigo.count("-")


@dataclass
class Balanza:
    cuentas: dict  # codigo -> Cuenta, en el orden del archivo
    anio: int | None
    mes: int | None
    origen: str

    def saldo(self, codigo: str) -> float:
        c = self.cuentas.get(codigo)
        return c.saldo if c else 0.0

    def descripcion(self, codigo: str) -> str:
        c = self.cuentas.get(codigo)
        return c.descripcion if c else ""


class ErrorBalanza(Exception):
    pass


def _anio(valor) -> int | None:
    if isinstance(valor, (datetime, date)):
        return valor.year
    if isinstance(valor, (int, float)) and 1900 < valor < 2200:
        return int(valor)
    if isinstance(valor, str) and re.fullmatch(r"\s*\d{4}\s*", valor):
        return int(valor)
    return None


def _abrir(ruta, hoja):
    wb = openpyxl.load_workbook(ruta, data_only=True)
    if hoja is not None and hoja not in wb.sheetnames:
        raise ErrorBalanza(f"El archivo no tiene la hoja '{hoja}'. Hojas: {', '.join(wb.sheetnames)}")
    ws = wb[hoja] if hoja else wb.worksheets[0]

    fila_enc = col_cod = col_desc = None
    for fila in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 40)):
        for celda in fila:
            t = normalizar(celda.value)
            if t.startswith("numero de cuenta") or t in ("cuenta", "codigo", "codigo de cuenta"):
                fila_enc, col_cod = celda.row, celda.column
            elif fila_enc is None and t.startswith("descripcion"):
                col_desc = celda.column
        if fila_enc:
            break
    if not fila_enc:
        raise ErrorBalanza("No encuentro la fila de encabezado ('Numero de Cuenta' / 'Descripcion').")
    if col_desc is None:
        for celda in ws[fila_enc]:
            if normalizar(celda.value).startswith("descripcion"):
                col_desc = celda.column
    if col_desc is None:
        raise ErrorBalanza("No encuentro la columna 'Descripcion'.")
    cols_mes = {c.column: MESES[normalizar(c.value)] for c in ws[fila_enc] if normalizar(c.value) in MESES}
    return ws, fila_enc, col_cod, col_desc, cols_mes


def _columna(ruta, ws, fila_enc, col_cod, col_desc, col, mes) -> Balanza:
    anio = _anio(ws.cell(fila_enc - 1, col).value) if fila_enc > 1 else None
    cuentas: dict = {}
    for r in range(fila_enc + 1, ws.max_row + 1):
        cod = ws.cell(r, col_cod).value
        if cod is None:
            continue
        cod = str(cod).strip()
        if not _CODIGO.match(cod):
            continue
        if cod in cuentas:
            raise ErrorBalanza(f"La cuenta {cod} aparece dos veces (fila {r}).")
        v = ws.cell(r, col).value
        if v is not None and not isinstance(v, (int, float)):
            raise ErrorBalanza(f"La cuenta {cod} (fila {r}) tiene un valor que no es número: {v!r}")
        desc = ws.cell(r, col_desc).value
        cuentas[cod] = Cuenta(cod, str(desc).strip() if desc is not None else "", float(v or 0.0))
    if not cuentas:
        raise ErrorBalanza("No encontré cuentas debajo del encabezado.")
    if all(c.saldo == 0 for c in cuentas.values()):
        raise ErrorBalanza(f"La columna {get_column_letter(col)} está vacía: ¿es la columna correcta?")
    origen = f"{ruta} | hoja '{ws.title}' | columna {get_column_letter(col)}"
    return Balanza(cuentas, anio, mes, origen)


def leer_balanza(ruta, hoja: str | None = None, columna: str | None = None) -> Balanza:
    """Lee los saldos de UNA columna (un mes) de la balanza.

    columna: letra de la columna a leer (ej. "O"). Sin ella, la última columna
    de mes del encabezado (en un reporte anual, diciembre).
    """
    ws, fila_enc, col_cod, col_desc, cols_mes = _abrir(ruta, hoja)
    if columna:
        col = column_index_from_string(columna.upper())
        return _columna(ruta, ws, fila_enc, col_cod, col_desc, col, cols_mes.get(col))
    if not cols_mes:
        raise ErrorBalanza("No encuentro columnas de meses en el encabezado; indicá la columna a leer.")
    # el último mes CON saldos (a mitad de año los meses que faltan vienen vacíos)
    for col in sorted(cols_mes, reverse=True):
        try:
            return _columna(ruta, ws, fila_enc, col_cod, col_desc, col, cols_mes[col])
        except ErrorBalanza as e:
            if "está vacía" not in str(e):
                raise
    raise ErrorBalanza("Todas las columnas de meses están vacías.")


def leer_meses(ruta, hoja: str | None = None) -> dict:
    """Todos los meses de la balanza (mes -> Balanza), del mismo año que la última columna de mes.

    Las columnas de un año viejo que hayan quedado en un libro hecho a mano se ignoran; las de
    meses que todavía no tienen saldos (todo en cero) también.
    """
    ws, fila_enc, col_cod, col_desc, cols_mes = _abrir(ruta, hoja)
    if not cols_mes:
        raise ErrorBalanza("No encuentro columnas de meses en el encabezado.")
    anio = _anio(ws.cell(fila_enc - 1, max(cols_mes)).value) if fila_enc > 1 else None
    meses: dict = {}
    for col, mes in sorted(cols_mes.items()):
        if fila_enc > 1 and _anio(ws.cell(fila_enc - 1, col).value) != anio:
            continue
        try:
            b = _columna(ruta, ws, fila_enc, col_cod, col_desc, col, mes)
        except ErrorBalanza as e:
            if "está vacía" in str(e):
                continue
            raise
        if mes in meses:
            raise ErrorBalanza(f"El mes {mes} aparece dos veces en el encabezado.")
        meses[mes] = b
    if not meses:
        raise ErrorBalanza("No encontré meses con saldos.")
    return meses


def balanza_vacia(anio: int | None = None) -> Balanza:
    """Saldos iniciales en cero: empresa nueva, o primer período que se reporta."""
    return Balanza({}, anio, 12 if anio else None, "(empresa nueva: sin saldos anteriores, todo empieza en cero)")
