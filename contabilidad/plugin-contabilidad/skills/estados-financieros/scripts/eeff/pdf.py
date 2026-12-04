# -*- coding: utf-8 -*-
"""PDF de los estados (para entregar o imprimir), hecho directo desde el
resultado con reportlab: no necesita Excel. Página del flujo (formato
principal), del patrimonio y, si se pidió, del flujo por mes.

Los números van con el formato del perfil ("formato_numero": miles y
decimales; por defecto 1 234 567,89 como lo muestra Excel en Costa Rica).
Firmas en el perfil: "firmas": [{"cargo": "Elaborado por", "nombre": "Contador(a)"}, ...]: una línea
para firmar por cada una, debajo de cada estado. "Preparado para" (banco, accionistas...) es opcional.
"""
from __future__ import annotations

from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (BaseDocTemplate, Frame, NextPageTemplate, PageBreak, PageTemplate, Paragraph,
                                Spacer, Table, TableStyle)
from xml.sax.saxutils import escape

from .presentacion import (MESES_CORTOS, bloques_patrimonio, columna, columnas_de, fecha_larga, filas_flujo,
                           filas_patrimonio)

EST_EMPRESA = ParagraphStyle("empresa", fontName="Helvetica-Bold", fontSize=12, leading=15)
EST_NORMAL = ParagraphStyle("normal", fontName="Helvetica", fontSize=9, leading=12)
EST_TITULO = ParagraphStyle("titulo", fontName="Helvetica-Bold", fontSize=10.5, leading=14)
EST_NOTA = ParagraphStyle("nota", fontName="Helvetica-Oblique", fontSize=7.5, leading=10, textColor=colors.HexColor("#555555"))


def _num(v, perfil: dict, decimales: int = 2) -> str:
    if v is None:
        return ""
    fmt = perfil.get("formato_numero", {})
    miles, dec = fmt.get("miles", " "), fmt.get("decimal", ",")
    s = f"{abs(v):,.{decimales}f}".replace(",", "\x00").replace(".", dec).replace("\x00", miles)
    return ("-" if v < -0.004 else "") + s


def _encabezado(res, titulo: str, nota: str | None = None, preparado_para: str | None = None) -> list:
    p = res.perfil
    partes = [Paragraph(p["empresa"]["nombre"], EST_EMPRESA)]
    if p["empresa"].get("subtitulo"):
        partes.append(Paragraph(p["empresa"]["subtitulo"], EST_NORMAL))
    partes.append(Paragraph(titulo, EST_TITULO))
    partes.append(Paragraph(p["textos"]["fecha"].format(fecha=fecha_larga(res.anio, res.mes)), EST_NORMAL))
    if preparado_para:
        partes.append(Paragraph(f"Preparado para: {preparado_para}", EST_NORMAL))
    if nota:
        partes.append(Spacer(1, 3))
        partes.append(Paragraph(nota, EST_NOTA))
    partes.append(Spacer(1, 10))
    return partes


def _firmas(perfil: dict, ancho: float = 7 * cm) -> list:
    firmas = perfil.get("firmas") or []
    if not firmas:
        return []
    est = ParagraphStyle("firma", parent=EST_NORMAL, alignment=1)
    celdas = [[Paragraph("<br/>".join(x for x in ("______________________________", f.get("nombre", ""),
                                                   f"<b>{f.get('cargo', '')}</b>") if x), est)
               for f in firmas]]
    t = Table(celdas, colWidths=[ancho] * len(firmas))
    t.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "TOP")]))
    return [Spacer(1, 36), t]


def _tabla_flujo(res, formato: dict, cols: list, decimales: int, anchos: list, fuente: float) -> Table:
    p = res.perfil
    filas = [f for f in filas_flujo(p, formato, cols) if f["k"] not in ("balanza", "diferencia")]
    datos = [[""] + [c["titulo"] for c in cols]]
    estilo = [("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
              ("FONTSIZE", (0, 0), (-1, -1), fuente), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5),
              ("TOPPADDING", (0, 0), (-1, -1), 1.5), ("LINEBELOW", (1, 0), (-1, 0), 0.6, colors.black)]
    est = ParagraphStyle("linea", fontName="Helvetica", fontSize=fuente, leading=fuente + 1.6)
    est_sangria = ParagraphStyle("linea_sangria", parent=est, leftIndent=8)
    for f in filas:
        i = len(datos)
        k = f["k"]
        negrita = k in ("titulo", "subtotal", "neto", "final")
        texto = escape(f["texto"])
        etiqueta = Paragraph(f"<b>{texto}</b>" if negrita else texto,
                             est if k in ("titulo", "subtotal", "neto", "efecto", "inicial", "final") else est_sangria)
        datos.append([etiqueta] + ([""] * len(cols) if k == "titulo" else [_num(v, p, decimales) for v in f["vals"]]))
        if k in ("titulo", "subtotal", "neto", "final"):
            estilo.append(("FONTNAME", (0, i), (-1, i), "Helvetica-Bold"))
        if k == "titulo":
            estilo.append(("TOPPADDING", (0, i), (-1, i), 7))
        if k in ("subtotal", "neto"):
            estilo.append(("LINEABOVE", (1, i), (-1, i), 0.5, colors.black))
        if k == "neto":
            estilo.append(("TOPPADDING", (0, i), (-1, i), 9))
        if k == "final":
            estilo.append(("LINEABOVE", (1, i), (-1, i), 0.5, colors.black))
            estilo.append(("LINEBELOW", (1, i), (-1, i), 1.2, colors.black))
    estilo.append(("VALIGN", (0, 0), (-1, -1), "MIDDLE"))
    t = Table(datos, colWidths=anchos, repeatRows=1)
    t.setStyle(TableStyle(estilo))
    return t


def _tabla_patrimonio(res, compacta: bool = False) -> Table:
    p = res.perfil
    enc, filas = filas_patrimonio(res)
    datos = [[Paragraph("<b>Descripción</b>", EST_NORMAL)] + [Paragraph(f"<b>{e}</b>", EST_NORMAL) for e in enc]]
    estilo = [("ALIGN", (1, 0), (-1, -1), "RIGHT"), ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
              ("FONTSIZE", (0, 1), (-1, -1), 8 if compacta else 8.5), ("LINEBELOW", (0, 0), (-1, 0), 0.6, colors.black)]
    if compacta:
        estilo += [("TOPPADDING", (0, 0), (-1, -1), 1.2), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.2)]
    for texto, vals, total, negrita in filas:
        i = len(datos)
        datos.append([texto] + [_num(v, p) for v in vals] + [_num(total, p)])
        if negrita:
            estilo.append(("FONTNAME", (0, i), (-1, i), "Helvetica-Bold"))
    estilo.append(("LINEABOVE", (1, len(datos) - 1), (-1, len(datos) - 1), 0.5, colors.black))
    estilo.append(("LINEBELOW", (1, len(datos) - 1), (-1, len(datos) - 1), 1.2, colors.black))
    n = len(enc)
    ancho_desc = 7.5 * cm
    ancho_resto = (landscape(letter)[0] - 3 * cm - ancho_desc) / n
    t = Table(datos, colWidths=[ancho_desc] + [ancho_resto] * n)
    t.setStyle(TableStyle(estilo))
    return t


def escribir_pdf(res, ruta, mensual: list | None = None, preparado_para: str | None = None) -> None:
    p = res.perfil
    principal = p["formatos"][0]
    pc = p["patrimonio"]
    margen = 1.5 * cm

    def pie(canvas, documento):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.HexColor("#777777"))
        ancho_pagina = canvas._pagesize[0]
        canvas.drawRightString(ancho_pagina - margen, 0.7 * cm, f"Página {documento.page}")
        canvas.restoreState()

    def plantilla(nombre, tam):
        marco = Frame(margen, 1.3 * cm, tam[0] - 2 * margen, tam[1] - 2.6 * cm, id=nombre,
                      leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
        return PageTemplate(id=nombre, frames=[marco], pagesize=tam, onPage=pie)

    # El flujo va vertical (es largo y angosto); patrimonio y el anexo por mes, horizontales
    doc = BaseDocTemplate(str(ruta), pagesize=letter, title=f"{principal['titulo']} {res.anio or ''}",
                          author=p["empresa"]["nombre"],
                          pageTemplates=[plantilla("vertical", letter), plantilla("horizontal", landscape(letter))])
    cols = columnas_de(res)
    ancho_util = letter[0] - 2 * margen
    ancho_num = 3.1 * cm
    historia = _encabezado(res, principal["titulo"], principal.get("nota"), preparado_para)
    historia.append(_tabla_flujo(res, principal, cols, 2, [ancho_util - ancho_num * len(cols)] + [ancho_num] * len(cols),
                                 8.2 if len(cols) > 2 else 8.8))
    historia += _firmas(p, ancho=5.8 * cm)
    historia.append(NextPageTemplate("horizontal"))
    historia.append(PageBreak())
    historia += _encabezado(res, pc["titulo"], pc.get("subtitulo"), preparado_para)
    bloques = bloques_patrimonio(res)
    for titulo, rb in bloques:
        if titulo:
            historia.append(Paragraph(f"<b>{titulo}</b>", EST_NORMAL))
            historia.append(Spacer(1, 3))
        historia.append(_tabla_patrimonio(rb, compacta=len(bloques) > 1))
        historia.append(Spacer(1, 10))
    historia += _firmas(p)
    if mensual:
        historia.append(PageBreak())
        cm_cols = [columna(MESES_CORTOS[(m.mes or 1) - 1], m.lineas, m.efectivo_inicial, m.efectivo_final) for m in mensual]
        total = columna("Total", {k: sum(m.lineas[k] for m in mensual) for k in mensual[0].lineas},
                        mensual[0].efectivo_inicial, mensual[-1].efectivo_final)
        historia += _encabezado(res, principal["titulo"] + " — por mes",
                                "Cada mes contra el cierre del mes anterior; enero contra el cierre del año anterior. "
                                "Cifras sin céntimos.")
        ancho_texto = 6.2 * cm
        ancho = (landscape(letter)[0] - 3 * cm - ancho_texto) / (len(cm_cols) + 1)
        historia.append(_tabla_flujo(res, principal, cm_cols + [total], 0,
                                     [ancho_texto] + [ancho] * (len(cm_cols) + 1), 6.3))

    doc.build(historia)
