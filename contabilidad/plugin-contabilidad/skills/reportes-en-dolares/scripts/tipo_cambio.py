# -*- coding: utf-8 -*-
"""Tipo de cambio de referencia del BCCR (colones por dólar).

Fuente automática: la API pública del Ministerio de Hacienda, que publica el
tipo de cambio de referencia del Banco Central de Costa Rica (el mismo que se
usa en la facturación electrónica). No pide registro ni datos de nadie.

- Hoy: https://api.hacienda.go.cr/indicadores/tc/dolar
- Otra fecha: https://api.hacienda.go.cr/indicadores/tc/dolar/historico?d=AAAA-MM-DD&h=AAAA-MM-DD

Si no responde (pasa: el histórico a veces da "Service unavailable"), no se
inventa nada: se avisa y la persona escribe el tipo de cambio que ve en el BCCR
(https://gee.bccr.fi.cr/indicadoreseconomicos/Cuadros/frmVerCatCuadro.aspx?idioma=1&CodCuadro=%20400).
"""
from __future__ import annotations

import json
import urllib.error
import urllib.request
from datetime import date, datetime

URL_HOY = "https://api.hacienda.go.cr/indicadores/tc/dolar"
URL_HISTORICO = "https://api.hacienda.go.cr/indicadores/tc/dolar/historico?d={d}&h={h}"
URL_BCCR = "https://gee.bccr.fi.cr/indicadoreseconomicos/Cuadros/frmVerCatCuadro.aspx?idioma=1&CodCuadro=%20400"
FUENTE = "BCCR, tipo de cambio de referencia (consultado en la API del Ministerio de Hacienda)"


class SinTipoDeCambio(Exception):
    pass


def _leer(url: str, espera: int = 20):
    req = urllib.request.Request(url, headers={"User-Agent": "contabilidad-gv/1.0", "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=espera) as r:
        return json.loads(r.read().decode("utf-8"))


def _fecha(texto) -> date:
    return datetime.strptime(str(texto)[:10], "%Y-%m-%d").date()


def leer_hoy(datos: dict, tipo: str = "venta") -> tuple:
    """{"venta": {"fecha": "2026-12-04", "valor": 444.44}, "compra": {...}} -> (valor, fecha)."""
    d = datos[tipo]
    return float(d["valor"]), _fecha(d["fecha"])


def leer_historico(datos, fecha: date, tipo: str = "venta") -> tuple:
    """Lista de días con "fecha" y "venta"/"compra" (número o {"valor": ...}) -> (valor, fecha)."""
    filas = datos if isinstance(datos, list) else datos.get("datos") or datos.get("data") or [datos]
    for f in filas:
        if not isinstance(f, dict) or "fecha" not in f:
            continue
        if _fecha(f["fecha"]) == fecha and tipo in f:
            v = f[tipo]
            return float(v["valor"] if isinstance(v, dict) else v), fecha
    raise SinTipoDeCambio(f"La respuesta no trae el {tipo} del {fecha:%d/%m/%Y}.")


def obtener(fecha: date | None = None, tipo: str = "venta") -> tuple:
    """(valor, fecha, fuente) del tipo de cambio de referencia BCCR. fecha None = hoy."""
    try:
        if fecha is None or fecha == date.today():
            valor, f = leer_hoy(_leer(URL_HOY), tipo)
            if fecha is not None and f != fecha:
                raise SinTipoDeCambio(f"El servicio devolvió el tipo de cambio del {f:%d/%m/%Y}, no del {fecha:%d/%m/%Y}.")
            return valor, f, FUENTE
        valor, f = leer_historico(_leer(URL_HISTORICO.format(d=fecha.isoformat(), h=fecha.isoformat())), fecha, tipo)
        return valor, f, FUENTE
    except (urllib.error.URLError, TimeoutError, ValueError, KeyError, OSError) as e:
        cuando = "de hoy" if fecha is None else f"del {fecha:%d/%m/%Y}"
        raise SinTipoDeCambio(f"No pude obtener el tipo de cambio {cuando} ({e}). Búsquelo en el BCCR ({URL_BCCR}) "
                              f"y páselo con --tc.") from e
