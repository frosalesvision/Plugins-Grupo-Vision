# -*- coding: utf-8 -*-
"""Pasa a dólares un reporte en colones (cuentas por cobrar, por pagar,
antigüedad de saldos y otros reportes del sistema exportados a Excel).

    python -I convertir_a_dolares.py "<reporte.xlsx>" ["<otro.xlsx>" ...] --vista-previa
    python -I convertir_a_dolares.py "<reporte.xlsx>" --salida "<carpeta>"

Qué deja: un archivo nuevo "<nombre>_USD.xlsx" con dos hojas. La primera es
la copia en dólares (mismo formato, logo y diseño) y la segunda es la hoja
original en colones, intacta. Cada monto de la hoja en dólares es una fórmula
que lleva al monto en colones:  ='<hoja en colones>'!J15/$L$10. El tipo de
cambio queda en una celda arriba ("T.C. venta BCCR dd/mm/aaaa:"), así que si
hay que usar otro, se cambia esa celda y todo se recalcula.

Tipo de cambio: el de VENTA de referencia del BCCR.
  --fecha hoy            (por defecto) el de hoy
  --fecha corte          el de la fecha de corte que dice el reporte
  --fecha AAAA-MM-DD     el de ese día
  --tc 447.41            uno escrito a mano (por ejemplo, si el servicio no
                         responde); --fecha dice de qué día es

Qué columnas convierte: las que tienen montos debajo de los encabezados. No
toca las que por el encabezado son porcentajes, cantidades, días, números de
documento o identificación, tipos de cambio o montos que ya están en dólares.
--excluir K,M y --solo J,K ajustan eso a mano.

Nunca modifica el archivo de entrada y nunca pisa un archivo: si ya existe,
crea "_V2", "_V3".

Salida: 0 = listo; 1 = algún reporte no se pudo leer o convertir;
2 = no se consiguió el tipo de cambio (pasarlo con --tc).
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import io
import pathlib
import re
import sys
import unicodedata
import warnings
from dataclasses import dataclass, field

import openpyxl
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

import tipo_cambio  # noqa: E402

FORMATO_PARENTESIS = '"$"#,##0.00;\\("$"#,##0.00\\)'
FORMATO_MENOS = '"$"#,##0.00;-"$"#,##0.00'
FORMATO_TC = "#,##0.00"
TEXTO_MONTOS = "Montos expresados en dólares (US$)"

# Encabezados de columnas que tienen números pero no son montos en colones.
EXCLUIR = [
    (r"%|porcentaje", "es un porcentaje"),
    (r"\bcantidad\b|\bcant\b|\bunidades\b", "es una cantidad"),
    (r"^id\b|^id[a-z]|^id\.|\bcodigo\b|\bcod\b|documento|\bdoc\b|factura|cedula|numero|\bnum\b|^no\b|^n[o°º]\.|"
     r"consecutivo|telefono", "es un número de documento o de identificación"),
    (r"tipo de cambio|\bt\.? ?c\b|\btasa\b", "es un tipo de cambio o una tasa"),
    (r"us\$|\busd\b|dolar|\$", "ya está en dólares"),
    (r"\bplazo\b|\bano\b|\bmes\b", "no es un monto"),
]
PALABRAS_TITULO = r"cuenta|reporte|saldo|antig|estado|detalle|historico|auxiliar|cobrar|pagar|inventario|balance|movimiento"


class ErrorReporte(Exception):
    pass


# ----------------------------------------------------------------- utilidades
def normal(texto) -> str:
    t = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", t).strip().lower()


def es_numero(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _valor(ws, fila, col):
    """Lee una celda sin crearla (la hoja original no se toca ni para leer)."""
    c = ws._cells.get((fila, col))
    return c.value if c is not None else None


def _rango_de(ws, fila, col):
    for m in ws.merged_cells.ranges:
        if m.min_row <= fila <= m.max_row and m.min_col <= col <= m.max_col:
            return m
    return None


def _libres(ws, fila, col, ancho) -> bool:
    return all(_valor(ws, fila, c) is None and _rango_de(ws, fila, c) is None for c in range(col, col + ancho))


def _fecha_de_texto(texto):
    m = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{4})", str(texto))
    if m:
        try:
            return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", str(texto))
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def leer_fecha(texto: str) -> dt.date:
    f = _fecha_de_texto(texto)
    if f is None:
        raise ValueError(f"No entiendo la fecha '{texto}': use AAAA-MM-DD o DD/MM/AAAA.")
    return f


def leer_tc(texto: str) -> float:
    t = str(texto).strip().replace(" ", "")
    if "," in t and "." in t:  # 1.234,56 o 1,234.56
        t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
    else:
        t = t.replace(",", ".")
    v = float(t)
    if not 100 <= v <= 2000:
        raise ValueError(f"El tipo de cambio {texto} no parece de colones por dólar.")
    return v


def montos(v: float, moneda: str) -> str:
    s = f"{abs(v):,.2f}".replace(",", " ").replace(".", ",").replace(" ", ".")
    return f"{'-' if v < 0 else ''}{moneda}{s}"


def razon_excluir(encabezado) -> str | None:
    h = normal(encabezado or "")
    if not h:
        return None
    for patron, razon in EXCLUIR:
        if re.search(patron, h):
            return razon
    if re.search(r"\bdias?\b", h) and not re.search(r"\d", h):
        return "son días, no un monto"
    return None


def a_dolares(texto: str) -> str:
    t = re.sub(r"(?i)\bcolones\b", "dólares", texto)
    t = t.replace("₡", "$")
    return re.sub(r"\bCRC\b", "USD", t)


def libre(ruta: pathlib.Path) -> pathlib.Path:
    """Si el archivo ya existe, agrega '_V2', '_V3'... (nunca se pisa nada)."""
    if not ruta.exists():
        return ruta
    n = 2
    while True:
        cand = ruta.with_name(f"{ruta.stem}_V{n}{ruta.suffix}")
        if not cand.exists():
            return cand
        n += 1


def nombre_salida(ruta: pathlib.Path, carpeta: pathlib.Path | None = None) -> pathlib.Path:
    stem = re.sub(r"\s+", "_", ruta.stem.strip())
    return libre((carpeta or ruta.parent) / f"{stem}_USD{ruta.suffix.lower()}")


def nombre_hoja(nombres, original: str) -> str:
    abreviar = [(r"hist[oó]rico", "Hist"), (r"detallado|detalle", "Det"), (r"antig[uü]edad(es)?", "Ant"),
                (r"cuentas", "Ctas"), (r"\bpor\b", "x")]
    cands = [f"{original} USD"]
    n = original
    for patron, corto in abreviar:
        n = re.sub(patron, corto, n, flags=re.I)
        cands.append(f"{n} USD")
    cands.append(f"{original[:27].rstrip()} USD")
    for c in cands:
        if len(c) <= 31 and c not in nombres:
            return c
    i = 2
    while f"{original[:24].rstrip()} USD {i}" in nombres:
        i += 1
    return f"{original[:24].rstrip()} USD {i}"


# ------------------------------------------------------------------- análisis
@dataclass
class Columna:
    letra: str
    col: int
    encabezado: str
    celdas: list = field(default_factory=list)  # [(fila, valor en colones o None si es fórmula sin valor)]
    razon: str | None = None                    # por qué NO se convierte

    @property
    def ultima(self):
        for _, v in reversed(self.celdas):
            if v is not None:
                return v
        return None


@dataclass
class Plan:
    ruta: pathlib.Path
    wb: object
    ws: object
    fila_enc: int
    columnas: list
    excluidas: list
    corte: dict | None
    titulo: tuple | None
    textos: list
    avisos: list
    hoja_usd: str = ""

    @property
    def fecha_corte(self):
        return self.corte["fecha"] if self.corte else None


def _encabezado(ws, fila, col) -> str:
    for f in (fila, fila - 1):
        if f < 1:
            continue
        v = _valor(ws, f, col)
        if v is None:
            m = _rango_de(ws, f, col)
            if m is not None:
                v = _valor(ws, m.min_row, m.min_col)
        if isinstance(v, str) and v.strip():
            return v.strip()
    return ""


def _numeros(ws, wsv):
    """{(fila, col): valor} de las celdas con montos; fórmulas sin valor guardado -> None."""
    nums = {}
    for (f, c), cel in ws._cells.items():
        v = cel.value
        if isinstance(v, (dt.datetime, dt.date, dt.time)):
            continue
        if es_numero(v):
            nums[(f, c)] = float(v)
        elif isinstance(v, str) and v.startswith("="):
            cv = wsv._cells.get((f, c))
            guardado = cv.value if cv is not None else None
            if es_numero(guardado):
                nums[(f, c)] = float(guardado)
            elif guardado is None:
                nums[(f, c)] = None
    return nums


def _fila_encabezado(ws, nums) -> int:
    filas_con_numero = {f for (f, _), v in nums.items() if v is not None}
    textos_por_fila = {}
    for (f, _), cel in ws._cells.items():
        if f <= 100 and isinstance(cel.value, str) and cel.value.strip() and not cel.value.startswith("="):
            textos_por_fila[f] = textos_por_fila.get(f, 0) + 1
    mejor, puntos = None, 1
    for f in range(1, min(ws.max_row, 100) + 1):
        if not any(f + k in filas_con_numero for k in (1, 2, 3)):
            continue
        textos = textos_por_fila.get(f, 0)
        if textos > puntos:
            mejor, puntos = f, textos
    if mejor is None:
        raise ErrorReporte("No encontré la fila de encabezados de la tabla (una fila con títulos y montos debajo). "
                           "Indíquela con --fila-encabezado.")
    return mejor


def _buscar_corte(ws, hasta: int):
    for (f, c), cel in sorted(ws._cells.items()):
        if f > hasta:
            break
        if not isinstance(cel.value, str) or not re.search(r"fecha ?(de )?corte|corte al|al corte", normal(cel.value)):
            continue
        fecha = _fecha_de_texto(cel.value)
        if fecha:
            return {"etiqueta": cel, "valor": None, "fecha": fecha}
        for df in (0, -1, 1):
            ff = f + df
            if ff < 1:
                continue
            for cc in range(c + 1, ws.max_column + 1):
                v = _valor(ws, ff, cc)
                if isinstance(v, dt.datetime):
                    return {"etiqueta": cel, "valor": ws._cells[(ff, cc)], "fecha": v.date()}
                if isinstance(v, dt.date):
                    return {"etiqueta": cel, "valor": ws._cells[(ff, cc)], "fecha": v}
                if isinstance(v, str) and _fecha_de_texto(v):
                    return {"etiqueta": cel, "valor": ws._cells[(ff, cc)], "fecha": _fecha_de_texto(v)}
        return {"etiqueta": cel, "valor": None, "fecha": None}
    return None


def _titulo(ws, fila_enc):
    mejor, tam = None, 0
    for (f, c), cel in sorted(ws._cells.items()):
        if f >= min(7, fila_enc):
            break
        v = cel.value
        if not isinstance(v, str) or v.startswith("=") or not re.search(PALABRAS_TITULO, normal(v)):
            continue
        if re.search(r"us\$|dolar", normal(v)):
            return None
        sz = cel.font.sz or 11 if cel.has_style else 11
        if sz > tam:
            mejor, tam = cel, sz
    if mejor is None:
        return None
    return (mejor.coordinate, mejor.value, f"{a_dolares(mejor.value).rstrip()} (US$)")


def _elegir_hoja(wb, hoja):
    if hoja:
        if hoja not in wb.sheetnames:
            raise ErrorReporte(f"El archivo no tiene la hoja '{hoja}'. Tiene: {', '.join(wb.sheetnames)}.")
        return wb[hoja]
    for ws in wb.worksheets:
        if re.search(r"\busd\b|us\$|dolar", normal(ws.title)) or any(
                isinstance(c.value, str) and normal(c.value).startswith("t.c. venta bccr") for c in ws._cells.values()):
            raise ErrorReporte(f"Este archivo ya tiene una hoja en dólares ('{ws.title}'). "
                               "Hay que darle el reporte original en colones.")
    hojas = [ws for ws in wb.worksheets if ws.sheet_state == "visible"]
    if len(hojas) != 1:
        raise ErrorReporte("El archivo tiene varias hojas; diga cuál es el reporte en colones con --hoja. "
                           f"Hojas: {', '.join(wb.sheetnames)}.")
    return hojas[0]


def analizar(ruta, hoja=None, fila_encabezado=None, excluir=(), solo=()) -> Plan:
    ruta = pathlib.Path(ruta)
    if not ruta.exists():
        raise ErrorReporte(f"No existe el archivo {ruta}.")
    if ruta.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ErrorReporte(f"{ruta.name}: solo se leen archivos .xlsx o .xlsm (abrirlo en Excel y "
                           "'Guardar como' Libro de Excel).")
    vba = ruta.suffix.lower() == ".xlsm"
    try:
        wb = openpyxl.load_workbook(ruta, keep_vba=vba)
        wbv = openpyxl.load_workbook(ruta, data_only=True, read_only=False)
    except Exception as e:  # archivo dañado, protegido o que no es Excel
        raise ErrorReporte(f"No pude abrir {ruta.name}: {e}") from e
    ws = _elegir_hoja(wb, hoja)
    nums = _numeros(ws, wbv[ws.title])
    fila_enc = fila_encabezado or _fila_encabezado(ws, nums)

    excluir = {x.strip().upper() for x in excluir if x.strip()}
    solo = {x.strip().upper() for x in solo if x.strip()}
    por_col = {}
    for (f, c), v in sorted(nums.items()):
        if f > fila_enc:
            por_col.setdefault(c, []).append((f, v))
    columnas, excluidas = [], []
    for c, celdas in sorted(por_col.items()):
        letra = get_column_letter(c)
        if all(v is None for _, v in celdas):
            continue  # solo fórmulas de texto o sin valor: no son montos
        enc = _encabezado(ws, fila_enc, c)
        col = Columna(letra, c, enc, celdas, razon_excluir(enc))
        if letra in solo:
            col.razon = None
        elif solo:
            col.razon = "no está en --solo"
        if letra in excluir:
            col.razon = "se pidió dejarla igual (--excluir)"
        (excluidas if col.razon else columnas).append(col)
    if not columnas:
        raise ErrorReporte(f"{ruta.name}: no encontré montos para pasar a dólares debajo de la fila {fila_enc}.")

    corte = _buscar_corte(ws, fila_enc)
    avisos = []
    if corte is None:
        avisos.append("No encontré la fecha de corte del reporte (una celda 'Fecha de corte').")
    elif corte["fecha"] is None:
        avisos.append(f"Encontré '{corte['etiqueta'].value.strip()}' en {corte['etiqueta'].coordinate} "
                      "pero no la fecha al lado.")
    titulo = _titulo(ws, fila_enc)
    textos = []
    for (f, c), cel in sorted(ws._cells.items()):
        if f > fila_enc:
            break
        v = cel.value
        if titulo and cel.coordinate == titulo[0]:
            continue
        if isinstance(v, str) and not v.startswith("=") and a_dolares(v) != v:
            textos.append((cel.coordinate, v, a_dolares(v)))
    monedas = sorted({normal(cel.value) for (f, _), cel in ws._cells.items() if f > fila_enc
                      and isinstance(cel.value, str) and normal(cel.value) in ("usd", "us$", "dolares", "dol", "$")})
    if monedas:
        avisos.append("El reporte trae documentos marcados como dólares; revisar que sus montos estén en colones "
                      "antes de convertirlos (si ya están en dólares, se dividirían de nuevo).")
    for col in excluidas:
        if col.razon == "ya está en dólares":
            avisos.append(f"La columna {col.letra} ('{col.encabezado}') parece estar ya en dólares: se deja igual.")
    return Plan(ruta, wb, ws, fila_enc, columnas, excluidas, corte, titulo, textos, avisos,
                nombre_hoja(wb.sheetnames, ws.title))


# --------------------------------------------------------- dónde va el T.C.
def ubicar_tipo_cambio(plan: Plan) -> dict:
    ws = plan.ws
    primera = min(c.col for c in plan.columnas)
    if plan.corte is not None:
        et, val = plan.corte["etiqueta"], plan.corte["valor"]
        m = _rango_de(ws, et.row, et.column)
        col_e, ancho_e = et.column, (m.max_col - m.min_col + 1) if m else 1
        arriba, abajo = (m.min_row, m.max_row) if m else (et.row, et.row)
        if val is not None:
            m2 = _rango_de(ws, val.row, val.column)
            col_v, ancho_v = (m2.min_col, m2.max_col - m2.min_col + 1) if m2 else (val.column, 1)
            arriba = min(arriba, m2.min_row if m2 else val.row)
            abajo = max(abajo, m2.max_row if m2 else val.row)
        else:
            col_v, ancho_v = col_e + ancho_e + 1, 1
        filas = list(range(abajo + 1, plan.fila_enc)) + list(range(arriba - 1, 0, -1))
    else:
        col_e, ancho_e, col_v, ancho_v = ws.min_column, 1, max(primera, ws.min_column + 2), 1
        filas = list(range(plan.fila_enc - 1, 0, -1))
    choca = col_e <= col_v + ancho_v - 1 and col_v <= col_e + ancho_e - 1
    if not choca:
        for f in filas:
            if _libres(ws, f, col_e, ancho_e) and _libres(ws, f, col_v, ancho_v):
                col_m = ws.min_column if ws.min_column < col_e and _libres(ws, f, ws.min_column, 1) else None
                return {"fila": f, "col_e": col_e, "ancho_e": ancho_e, "col_v": col_v, "ancho_v": ancho_v,
                        "col_m": col_m, "derecha": False}
    f = plan.corte["etiqueta"].row if plan.corte is not None else max(1, plan.fila_enc - 1)
    c = ws.max_column + 2
    return {"fila": f, "col_e": c, "ancho_e": 1, "col_v": c + 2, "ancho_v": 1, "col_m": None, "derecha": True}


def celda_tipo_cambio(lugar: dict) -> str:
    return f"{get_column_letter(lugar['col_v'])}{lugar['fila']}"


# ------------------------------------------------------------------ escritura
def _copiar_extras(orig, nueva):
    """Lo que copy_worksheet de openpyxl no copia: vista, títulos de impresión, logos..."""
    nueva.views = copy.deepcopy(orig.views)
    for v in nueva.views.sheetView:
        v.tabSelected = True
    for v in orig.views.sheetView:
        v.tabSelected = False
    if orig.print_title_rows:
        nueva.print_title_rows = orig.print_title_rows.replace("$", "")
    if orig.print_title_cols:
        nueva.print_title_cols = orig.print_title_cols.replace("$", "")
    if orig.print_area:
        nueva.print_area = [r.split("!")[-1].replace("$", "") for r in orig.print_area.split(",")]
    nueva.HeaderFooter = copy.deepcopy(orig.HeaderFooter)
    nueva.row_breaks = copy.deepcopy(orig.row_breaks)
    nueva.col_breaks = copy.deepcopy(orig.col_breaks)
    if orig.auto_filter.ref:
        nueva.auto_filter.ref = orig.auto_filter.ref
    for rango in orig.conditional_formatting:
        for regla in rango.rules:
            nueva.conditional_formatting.add(str(rango.sqref), copy.copy(regla))
    for dv in orig.data_validations.dataValidation:
        nueva.add_data_validation(copy.deepcopy(dv))
    for img in orig._images:
        ref = img.ref
        if hasattr(ref, "read"):
            ref.seek(0)
            datos = ref.read()
            ref.seek(0)
        else:
            datos = pathlib.Path(ref).read_bytes()
        nueva_img = openpyxl.drawing.image.Image(io.BytesIO(datos))
        nueva_img.anchor = copy.deepcopy(img.anchor)
        nueva_img.width, nueva_img.height = img.width, img.height
        nueva.add_image(nueva_img)


def _formato_dolares(formato: str) -> str:
    partes = (formato or "").split(";")
    return FORMATO_PARENTESIS if len(partes) > 1 and "(" in partes[1] else FORMATO_MENOS


def aplicar(plan: Plan, tc: float, fecha_tc: dt.date):
    wb, orig = plan.wb, plan.ws
    with warnings.catch_warnings():  # el nombre provisional '<hoja> Copy' puede pasar de 31 letras
        warnings.simplefilter("ignore")
        nueva = wb.copy_worksheet(orig)
    nueva.title = plan.hoja_usd
    _copiar_extras(orig, nueva)

    lugar = ubicar_tipo_cambio(plan)
    f = lugar["fila"]
    base_e = plan.corte["etiqueta"] if plan.corte else None
    base_v = plan.corte["valor"] if plan.corte and plan.corte["valor"] is not None else base_e
    etiqueta = nueva.cell(f, lugar["col_e"], f"T.C. venta BCCR {fecha_tc:%d/%m/%Y}:")
    valor = nueva.cell(f, lugar["col_v"], tc)
    if base_e is not None:
        etiqueta.font = copy.copy(base_e.font)
        etiqueta.alignment = copy.copy(base_e.alignment)
    if base_v is not None:
        fuente = copy.copy(base_v.font)
        fuente.bold = True
        valor.font = fuente
        valor.alignment = copy.copy(base_v.alignment)
    valor.number_format = FORMATO_TC
    if lugar["ancho_e"] > 1:
        nueva.merge_cells(start_row=f, start_column=lugar["col_e"], end_row=f,
                          end_column=lugar["col_e"] + lugar["ancho_e"] - 1)
    if lugar["ancho_v"] > 1:
        nueva.merge_cells(start_row=f, start_column=lugar["col_v"], end_row=f,
                          end_column=lugar["col_v"] + lugar["ancho_v"] - 1)
    if lugar["col_m"] is not None:
        m = nueva.cell(f, lugar["col_m"], TEXTO_MONTOS)
        if base_e is not None:
            fuente = copy.copy(base_e.font)
            fuente.bold = True
            m.font = fuente

    ref_tc = f"${get_column_letter(lugar['col_v'])}${f}"
    hoja = orig.title.replace("'", "''")
    for col in plan.columnas:
        # un solo formato por columna: si algún monto muestra negativos entre paréntesis, todos (y el total)
        formatos = {_formato_dolares(nueva.cell(fila, col.col).number_format) for fila, _ in col.celdas}
        formato = FORMATO_PARENTESIS if FORMATO_PARENTESIS in formatos else FORMATO_MENOS
        for fila, _ in col.celdas:
            cel = nueva.cell(fila, col.col)
            cel.value = f"='{hoja}'!{col.letra}{fila}/{ref_tc}"
            cel.number_format = formato

    if plan.titulo:
        nueva[plan.titulo[0]].value = plan.titulo[2]
    for coord, _, nuevo in plan.textos:
        nueva[coord].value = nuevo

    wb.move_sheet(nueva, offset=-wb.index(nueva))
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True  # Excel calcula las fórmulas al abrir
    return nueva, lugar


def convertir(ruta, tc, fecha_tc, salida=None, **opciones):
    """Para usar desde otras herramientas: analiza, convierte y guarda. Devuelve (ruta escrita, plan, lugar)."""
    plan = analizar(ruta, **opciones)
    _, lugar = aplicar(plan, tc, fecha_tc)
    destino = nombre_salida(plan.ruta, pathlib.Path(salida) if salida else None)
    destino.parent.mkdir(parents=True, exist_ok=True)
    plan.wb.save(destino)
    return destino, plan, lugar


# ----------------------------------------------------------------- pantalla
def resumen(plan: Plan, tc, fecha_tc, fuente, lugar, destino) -> str:
    l = [f"== {plan.ruta.name}",
         f"Hoja en colones (queda igual): {plan.ws.title}",
         f"Hoja nueva en dólares (queda primero): {plan.hoja_usd}",
         f"Fecha de corte del reporte: {plan.fecha_corte:%d/%m/%Y}" if plan.fecha_corte else
         "Fecha de corte del reporte: (no la encontré)",
         f"Tipo de cambio: {montos(tc, '')} = venta BCCR del {fecha_tc:%d/%m/%Y} ({fuente})"]
    donde = (f"{get_column_letter(lugar['col_e'])}{lugar['fila']}" + " y " + celda_tipo_cambio(lugar))
    l.append(f"El tipo de cambio va en {donde}" + (" (a la derecha del reporte: no había espacio arriba)"
                                                   if lugar["derecha"] else ""))
    l.append(f"Encabezados en la fila {plan.fila_enc}. Se pasan a dólares (colones / tipo de cambio):")
    for c in plan.columnas:
        u = c.ultima
        cifra = f"última cifra {montos(u, '₡')} -> {montos(round(u / tc, 2), '$')}" if u is not None else ""
        l.append(f"  {c.letra:>3}  {c.encabezado[:28]:<28} {len(c.celdas):>5} celdas   {cifra}")
    if plan.excluidas:
        l.append("Se dejan igual:")
        for c in plan.excluidas:
            l.append(f"  {c.letra:>3}  {c.encabezado[:28] or '(sin encabezado)':<28} {c.razon}")
    if plan.titulo:
        l.append(f"Título: '{plan.titulo[1].strip()}' -> '{plan.titulo[2].strip()}'")
    for coord, viejo, nuevo in plan.textos:
        l.append(f"Texto {coord}: '{viejo.strip()}' -> '{nuevo.strip()}'")
    if plan.fecha_corte and plan.fecha_corte != fecha_tc:
        l.append(f"OJO: el reporte es al {plan.fecha_corte:%d/%m/%Y} y el tipo de cambio es del {fecha_tc:%d/%m/%Y}.")
    for a in plan.avisos:
        l.append(f"AVISO: {a}")
    l.append(f"Archivo: {destino}")
    return "\n".join(l)


def main(argv=None) -> int:
    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="Pasa a dólares reportes en colones (tipo de cambio de venta del BCCR).")
    ap.add_argument("reportes", nargs="+", help="uno o varios reportes en colones (.xlsx)")
    ap.add_argument("--fecha", default="hoy", help="de qué día es el tipo de cambio: hoy (por defecto), corte o AAAA-MM-DD")
    ap.add_argument("--tc", help="tipo de cambio escrito a mano (colones por dólar), por ejemplo 447.41")
    ap.add_argument("--hoja", help="hoja del reporte en colones, si el archivo tiene varias")
    ap.add_argument("--fila-encabezado", type=int, help="fila de los encabezados de la tabla, si no la encuentra sola")
    ap.add_argument("--excluir", default="", help="columnas que se dejan igual, por ejemplo K,M")
    ap.add_argument("--solo", default="", help="convertir solo estas columnas, por ejemplo J,K")
    ap.add_argument("--salida", help="carpeta donde dejar los archivos (por defecto, la del reporte)")
    ap.add_argument("--vista-previa", action="store_true", help="solo muestra qué haría; no escribe nada")
    a = ap.parse_args(argv)

    try:
        tc_mano = leer_tc(a.tc) if a.tc else None
        modo = a.fecha.strip().lower()
        fecha_fija = None if modo in ("hoy", "corte") else leer_fecha(a.fecha)
    except ValueError as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 1

    cache = {}

    def tipo_de_cambio(plan):
        fecha = fecha_fija
        if modo == "corte":
            if plan.fecha_corte is None:
                raise ErrorReporte(f"{plan.ruta.name}: no encontré la fecha de corte; use --fecha AAAA-MM-DD.")
            fecha = plan.fecha_corte
        if tc_mano is not None:
            return tc_mano, fecha or dt.date.today(), "escrito a mano"
        if fecha not in cache:
            cache[fecha] = tipo_cambio.obtener(fecha)
        return cache[fecha]

    codigo = 0
    opciones = {"hoja": a.hoja, "fila_encabezado": a.fila_encabezado,
                "excluir": a.excluir.split(","), "solo": a.solo.split(",")}
    salida = pathlib.Path(a.salida) if a.salida else None
    for ruta in a.reportes:
        try:
            plan = analizar(ruta, **opciones)
            tc, fecha_tc, fuente = tipo_de_cambio(plan)
            lugar = ubicar_tipo_cambio(plan)
            if a.vista_previa:
                print(resumen(plan, tc, fecha_tc, fuente, lugar, nombre_salida(plan.ruta, salida)) + "\n")
                continue
            aplicar(plan, tc, fecha_tc)
            destino = nombre_salida(plan.ruta, salida)
            destino.parent.mkdir(parents=True, exist_ok=True)
            plan.wb.save(destino)
            print(resumen(plan, tc, fecha_tc, fuente, lugar, destino) + "\nEscrito.\n")
        except tipo_cambio.SinTipoDeCambio as e:
            print(f"ERROR: {e}", file=sys.stderr)
            return 2
        except ErrorReporte as e:
            print(f"ERROR: {e}", file=sys.stderr)
            codigo = 1
    return codigo


if __name__ == "__main__":
    sys.exit(main())
