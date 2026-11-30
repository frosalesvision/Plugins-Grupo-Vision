# -*- coding: utf-8 -*-
"""
Arma el PDF sencillo de una comparación contra un pliego: la respuesta en un
recuadro grande, una tabla "lo que pide el pliego / lo que tiene el modelo /
¿calza?" con SÍ en verde y NO en rojo, por qué no calzan los otros, lo que hay
que tener en cuenta y las palabras técnicas explicadas.

    python -I pdf_sencillo.py borrador "<resultado.json>" "<contenido.json>"
    python -I pdf_sencillo.py pdf "<contenido.json>" "<salida.pdf>"

`borrador` llena contenido.json con lo que ya dejó `puntaje_match.py`: una
sección por línea con el modelo elegido, y la comparación con los otros
candidatos. Los textos que hay que escribir en palabras simples quedan marcados
PENDIENTE, y `pdf` no arma nada mientras quede uno. `pdf` solo dibuja lo que
dice contenido.json; no inventa ni calcula nada, salvo la frase del resultado
de cada tabla (cuántos puntos calzan). El formato está en el SKILL.md.

Por qué existe: Fabián, 2026-11-24. Con el pliego de un grabador de 96 TB se
le armó a preventa un PDF de 2 páginas con este formato, y pidió que el skill
saliera siempre así de sencillo, para que lo entienda alguien que no va a leer
el análisis completo.

Necesita reportlab: python -m pip install reportlab
"""
import json
import os
import sys
from xml.sax.saxutils import escape

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import (KeepTogether, Paragraph, SimpleDocTemplate,
                                    Spacer, Table, TableStyle)
except ImportError:
    sys.exit("Falta reportlab: python -m pip install reportlab")

AZUL = colors.HexColor("#0B5394")
VERDE = colors.HexColor("#D9F2D9")
ROJO = colors.HexColor("#F8D7D7")
GRIS = colors.HexColor("#EEEEEE")
AMARILLO = colors.HexColor("#FFF4CC")
BORDE = colors.HexColor("#BBBBBB")

ESTADOS = {  # estado -> (palabra, color del texto, fondo de la celda)
    "C": ("SÍ", "#1E7B1E", VERDE),
    "N": ("NO", "#B00020", ROJO),
    "?": ("NO SE SABE", "#666666", GRIS),
}

ANCHO = 17.5 * cm  # hoja carta con márgenes de 2 cm


def fuentes():
    """Arial si está (Windows): trae ≤, ≥, → y ×, que Helvetica dibuja como cuadros negros."""
    carpeta = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    normal, negrita = os.path.join(carpeta, "arial.ttf"), os.path.join(carpeta, "arialbd.ttf")
    if os.path.exists(normal) and os.path.exists(negrita):
        pdfmetrics.registerFont(TTFont("Arial", normal))
        pdfmetrics.registerFont(TTFont("Arial-Bold", negrita))
        pdfmetrics.registerFontFamily("Arial", normal="Arial", bold="Arial-Bold",
                                      italic="Arial", boldItalic="Arial-Bold")
        return "Arial", "Arial-Bold"
    return "Helvetica", "Helvetica-Bold"


F, FB = fuentes()
base = ParagraphStyle("base", fontName=F, fontSize=10.5, leading=14)
celda = ParagraphStyle("celda", parent=base, fontSize=9.5, leading=12)
celda_b = ParagraphStyle("celda_b", parent=celda, fontName=FB)
titulo = ParagraphStyle("titulo", parent=base, fontName=FB, fontSize=17, leading=21, textColor=AZUL)
sub = ParagraphStyle("sub", parent=base, fontSize=10, textColor=colors.grey)
h = ParagraphStyle("h", parent=base, fontName=FB, fontSize=13, leading=17, textColor=AZUL,
                   spaceBefore=10, spaceAfter=4)
grande = ParagraphStyle("grande", parent=base, fontName=FB, fontSize=20, leading=25, textColor=colors.white)
grande2 = ParagraphStyle("grande2", parent=base, fontSize=11.5, leading=15, textColor=colors.white)
nota = ParagraphStyle("nota", parent=base, fontSize=8.5, leading=11, textColor=colors.grey)


def P(texto, estilo=celda, envoltura="{}"):
    """Acepta <b> e <i>. Si el texto trae un < suelto ("< 13 W"), lo escapa en vez de fallar."""
    texto = str(texto if texto is not None else "")
    try:
        return Paragraph(envoltura.format(texto), estilo)
    except ValueError:
        return Paragraph(envoltura.format(escape(texto)), estilo)


def marca_estado(estado, texto=""):
    """SÍ / NO / NO SE SABE en color. "tiene 1" -> "NO: tiene 1"; ", cumple" -> "SÍ, cumple"."""
    palabra, color, _ = ESTADOS[estado]
    texto = str(texto or "")
    extra = texto if texto.startswith(",") else (f": {texto}" if texto else "")
    return P(extra, envoltura=f'<font color="{color}"><b>{palabra}{{}}</b></font>')


def estilo_tabla(extra=()):
    return TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), GRIS),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDE),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        *extra,
    ])


def cuenta(filas):
    c = sum(1 for f in filas if f["estado"] == "C")
    return c, len(filas), (round(100 * c / len(filas)) if filas else 0)


def resultado_auto(filas):
    c, tot, pct = cuenta(filas)
    if c == tot:
        return f"Resultado: los {tot} puntos calzan."
    partes = [f"calzan {c} de {tot} puntos ({pct} %)"]
    n = sum(1 for f in filas if f["estado"] == "N")
    q = sum(1 for f in filas if f["estado"] == "?")
    if n:
        partes.append(f"{n} no {'calza' if n == 1 else 'calzan'}")
    if q:
        partes.append(f"{q} no se {'pudo' if q == 1 else 'pudieron'} comprobar")
    texto = ", ".join(partes[:-1]) + " y " + partes[-1] if len(partes) > 1 else partes[0]
    return "Resultado: " + texto + "."


def tabla_resumen(lineas):
    """Con varias líneas: al principio, el elegido de cada una y cuánto calza."""
    data = [[P("Línea", celda_b), P("El que se eligió", celda_b), P("¿Cuánto calza?", celda_b)]]
    estilos = []
    for i, L in enumerate(lineas, 1):
        c, tot, pct = cuenta(L.get("filas", []))
        fondo = VERDE if pct == 100 else (AMARILLO if pct >= 70 else ROJO)
        data.append([P(L.get("nombre_corto") or L["titulo"]), P(L.get("modelo", "—")),
                     P(f"<b>{c} de {tot}</b> ({pct} %)")])
        estilos.append(("BACKGROUND", (2, i), (2, i), fondo))
    t = Table(data, colWidths=[6.0 * cm, 8.0 * cm, 3.5 * cm], repeatRows=1)
    t.setStyle(estilo_tabla(estilos))
    return t


def seccion_linea(L, num):
    out = [P(f"{num}. {L['titulo']}", h)]
    if L.get("intro"):
        out.append(P(L["intro"], base))
    if L.get("datos"):
        out.append(P(L["datos"], nota))
    out.append(Spacer(1, 6))
    data = [[P("Qué pide el pliego", celda_b),
             P(L.get("columna_tiene") or f"Qué tiene {L.get('modelo') or 'el modelo'}", celda_b),
             P("¿Calza?", celda_b)]]
    estilos = []
    for i, f in enumerate(L.get("filas", []), 1):
        data.append([P(f["pide"]), P(f.get("tiene", "")), marca_estado(f["estado"], f.get("nota", ""))])
        estilos.append(("BACKGROUND", (2, i), (2, i), ESTADOS[f["estado"]][2]))
    t = Table(data, colWidths=[7.6 * cm, 7.2 * cm, 2.7 * cm], repeatRows=1)
    t.setStyle(estilo_tabla(estilos))
    out += [t, Spacer(1, 6), P(L.get("resultado") or resultado_auto(L.get("filas", [])), base, "<b>{}</b>")]
    return out


def seccion_comparacion(C, num):
    out = [P(f"{num}. {C['titulo']}", h)]
    if C.get("intro"):
        out.append(P(C["intro"], base))
    out.append(Spacer(1, 6))
    cols = C["columnas"]
    data = [[P("Punto", celda_b), P("Lo que pide el pliego", celda_b)] + [P(x, celda_b) for x in cols]]
    estilos = []
    for i, f in enumerate(C["filas"], 1):
        fila = [P(f["punto"]), P(f.get("pide", ""))]
        for j, x in enumerate(f["celdas"]):
            fila.append(marca_estado(x["estado"], x.get("texto", "")))
            estilos.append(("BACKGROUND", (2 + j, i), (2 + j, i), ESTADOS[x["estado"]][2]))
        data.append(fila)
    ancho_col = (ANCHO - 7.6 * cm) / len(cols)
    t = Table(data, colWidths=[4.0 * cm, 3.6 * cm] + [ancho_col] * len(cols), repeatRows=1)
    t.setStyle(estilo_tabla(estilos))
    out.append(t)
    if C.get("nota"):
        out += [Spacer(1, 6), P(C["nota"], base)]
    return out


def comparaciones(L):
    """`comparacion` puede ser una tabla o una lista de tablas (por ejemplo, los otros
    candidatos y además el modelo nuevo del mismo fabricante)."""
    C = L.get("comparacion")
    return C if isinstance(C, list) else ([C] if C else [])


def revisar(c):
    """Lo que impide armar el PDF: claves que faltan, estados raros, PENDIENTE del borrador."""
    errores = [f'falta "{k}"' for k in ("titulo", "respuesta", "lineas") if not c.get(k)]
    if c.get("respuesta") and not c["respuesta"].get("titular"):
        errores.append('falta "respuesta.titular"')

    def estado(x, donde):
        if x.get("estado") not in ESTADOS:
            errores.append(f'{donde}: el estado "{x.get("estado")}" tiene que ser C, N o ?')

    for L in c.get("lineas", []):
        t = L.get("titulo", "?")
        if not L.get("filas"):
            errores.append(f'"{t}": no tiene filas')
        for f in L.get("filas", []):
            estado(f, f'"{t}", fila "{f.get("pide")}"')
        for C in comparaciones(L):
            for f in C.get("filas", []):
                if len(f.get("celdas", [])) != len(C.get("columnas", [])):
                    errores.append(f'"{C.get("titulo")}", fila "{f.get("punto")}": '
                                   f'{len(f.get("celdas", []))} celdas y {len(C.get("columnas", []))} columnas')
                for x in f.get("celdas", []):
                    estado(x, f'"{C.get("titulo")}", fila "{f.get("punto")}"')

    def pendientes(x, donde):
        if isinstance(x, dict):
            for k, v in x.items():
                pendientes(v, f"{donde}.{k}")
        elif isinstance(x, list):
            for i, v in enumerate(x):
                pendientes(v, f"{donde}[{i}]")
        elif isinstance(x, str) and "PENDIENTE" in x:
            errores.append(f"quedó un PENDIENTE en {donde.lstrip('.')}")

    pendientes(c, "")
    return errores


def armar_pdf(contenido, salida):
    with open(contenido, encoding="utf-8") as fh:
        c = json.load(fh)
    errores = revisar(c)
    if errores:
        print("NO SE ARMA EL PDF. Corregí contenido.json:", *errores[:15], sep="\n- ")
        if len(errores) > 15:
            print(f"- ... y {len(errores) - 15} más")
        sys.exit(1)

    story = [P(c["titulo"], titulo)]
    if c.get("subtitulo"):
        story.append(P(c["subtitulo"], sub))
    story.append(Spacer(1, 10))

    r = c["respuesta"]
    caja = Table([[P(r["titular"], grande)]] + [[P(t, grande2)] for t in r.get("lineas", [])], colWidths=[ANCHO])
    caja.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), AZUL),
        ("LEFTPADDING", (0, 0), (-1, -1), 14),
        ("TOPPADDING", (0, 0), (0, 0), 12),
        ("BOTTOMPADDING", (0, -1), (-1, -1), 12),
    ]))
    story.append(caja)

    num = 1
    if len(c["lineas"]) > 1 and c.get("resumen", True):
        story += [P(f"{num}. Resumen por línea", h), tabla_resumen(c["lineas"])]
        num += 1
    for L in c["lineas"]:
        story += seccion_linea(L, num)
        num += 1
        for C in comparaciones(L):
            story.append(KeepTogether(seccion_comparacion(C, num)))
            num += 1

    if c.get("tener_en_cuenta"):
        t = Table([[P(f"<b>{i}</b>", base), P(x, base)] for i, x in enumerate(c["tener_en_cuenta"], 1)],
                  colWidths=[0.8 * cm, ANCHO - 0.8 * cm])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), AMARILLO),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LINEBELOW", (0, 0), (-1, -2), 0.5, colors.white),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        story.append(KeepTogether([P(f"{num}. Para tener en cuenta", h), t]))

    if c.get("glosario"):
        g = Table([[P(a, celda, "<b>{}</b>"), P(b)] for a, b in c["glosario"]], colWidths=[3.2 * cm, ANCHO - 3.2 * cm])
        g.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#DDDDDD")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]))
        story.append(KeepTogether([P("Palabras que aparecen", h), g]))

    if c.get("fuentes"):
        story += [Spacer(1, 10), P(c["fuentes"], nota)]

    doc = SimpleDocTemplate(salida, pagesize=letter, leftMargin=2 * cm, rightMargin=2 * cm,
                            topMargin=1.6 * cm, bottomMargin=1.6 * cm,
                            title=c.get("titulo_archivo") or c["titulo"], author="Preventa")
    doc.build(story)
    print(f"PDF listo: {salida} ({doc.page} página{'s' if doc.page != 1 else ''})")


GLOSARIO_BASE = [
    ["Pliego", "Documento del cliente que dice qué equipo quiere y con qué características."],
    ["Ficha técnica", "Documento del fabricante con las características del equipo."],
    ["SÍ / NO / NO SE SABE", "SÍ: la ficha dice que cumple. NO: la ficha dice que no. "
                             "NO SE SABE: la ficha no lo dice; hay que preguntarle al fabricante."],
]


def borrador(resultado, salida):
    with open(resultado, encoding="utf-8") as fh:
        r = json.load(fh)
    res = r["resultados"]
    if res and ("items" not in res[0] or "elegido" not in res[0]):
        sys.exit("Este resultado.json es de antes del 2026-11-24: volvé a correr puntaje_match.py.")
    orden = []
    for x in res:
        if x["linea"] not in orden:
            orden.append(x["linea"])

    def clave(x):
        return (-x["pct"], -x["pot"], x["compra"] if x.get("compra") is not None else 9e12)

    def nombre(x):
        return f"{x['marca']} {x['codigo'] or x['modelo']}"

    lineas = []
    for lid in orden:
        cands = sorted([x for x in res if x["linea"] == lid], key=clave)
        principales = sorted([x for x in cands if x["elegido"] == "principal"], key=lambda x: x["puesto"])
        intro = "PENDIENTE: una frase simple de qué es esta línea y por qué se eligió este modelo."
        if principales:
            el = principales[0]
        else:  # modo marca sin modelo de esa marca en esta línea
            el = cands[0]
            intro = (f"PENDIENTE: no hay modelo de {r.get('marca')} verificado para esta línea; "
                     f"este es el más cercano de otra marca. Decirlo en palabras simples.")
        elegidos = [x for x in cands if x["elegido"] and x is not el]
        otros = (elegidos + [x for x in cands if not x["elegido"] and x is not el])[:2]

        datos = [f"Código: {el['codigo'] or el['modelo']}"]
        if el.get("proveedor"):
            datos.append(f"Proveedor: {el['proveedor']}")
        if el.get("compra") is not None:
            datos.append(f"Precio de compra: ${el['compra']:,.2f}" +
                         (f" (precio de hace {el['dias']} días)" if el.get("dias") is not None else ""))
        else:
            datos.append("Sin precio en el catálogo")
        L = {
            "titulo": f"{lid} - {el['nombre_linea']}",
            "nombre_corto": f"{lid} - {el['nombre_linea']}",
            "modelo": escape(nombre(el)),
            "intro": intro,
            "datos": escape(" · ".join(str(d) for d in datos)),
            "filas": [{"pide": escape(i["pide"]), "tiene": escape(i.get("tiene") or ""), "estado": i["estado"]}
                      for i in el["items"]],
        }
        if otros:
            L["comparacion"] = {
                "titulo": f"¿Y los otros modelos para {lid}?",
                "intro": "PENDIENTE: una frase de por qué no se eligieron. Dejar solo las filas que importan "
                         "(las que tienen algún NO), en palabras simples.",
                "columnas": [escape(f"{nombre(x)} ({x['pct']} %)") for x in otros],
                "filas": [{"punto": escape(el["items"][k]["etiqueta"]), "pide": escape(el["items"][k]["pide"]),
                           "celdas": [{"estado": x["items"][k]["estado"],
                                       "texto": escape(x["items"][k].get("tiene") or "")} for x in otros]}
                          for k in range(len(el["items"]))],
            }
        lineas.append(L)

    contenido = {
        "titulo": "PENDIENTE: la pregunta que contesta este PDF, en palabras simples",
        "subtitulo": escape(f"Documento: {r.get('documento') or '—'}"),
        "respuesta": {"titular": "PENDIENTE: LA RESPUESTA EN POCAS PALABRAS",
                      "lineas": ["PENDIENTE: una o dos frases cortas que la completen"]},
        "lineas": lineas,
        "tener_en_cuenta": ["PENDIENTE: lo que hay que hacer o confirmar, una idea por punto."],
        "glosario": GLOSARIO_BASE,
        "fuentes": f"Fuentes: fichas oficiales de los fabricantes y catálogo de proveedores. "
                   f"Preparado el {r.get('fecha', '')}.",
    }
    with open(salida, "w", encoding="utf-8") as fh:
        json.dump(contenido, fh, ensure_ascii=False, indent=1)
    n = json.dumps(contenido, ensure_ascii=False).count("PENDIENTE")
    print(f"Borrador listo: {salida}. {len(lineas)} líneas; {n} textos PENDIENTE por escribir.")


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if len(sys.argv) != 4 or sys.argv[1] not in ("borrador", "pdf"):
        sys.exit(__doc__)
    if sys.argv[1] == "borrador":
        borrador(sys.argv[2], sys.argv[3])
    else:
        armar_pdf(sys.argv[2], sys.argv[3])


if __name__ == "__main__":
    main()
