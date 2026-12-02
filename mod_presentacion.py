"""Presentación PowerPoint de 12 diapositivas — Cafetería Universitaria ML.

Genera un archivo ``.pptx`` 16:9 con el mismo lenguaje visual de cafetería
que el reporte PDF (Espresso / Latte / Matcha / Cream). Reutiliza el contexto
de :mod:`mod_reporte` para que las cifras y las figuras coincidan exactamente
con las del PDF, sin reentrenar nada dos veces.

Uso típico::

    import mod_presentacion as mp
    datos = mp.generate_presentation(df)      # bytes listos para descarga

El módulo importa ``python-pptx`` de forma directa: la app lo importa de
manera diferida (lazy) para que, si la dependencia falta, solo el botón de la
presentación muestre el mensaje de instalación.
"""

import io
import os

import matplotlib.pyplot as plt
import pandas as pd
from PIL import Image as PILImage
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# --------------------------------------------------------------------------- #
# Identidad visual (misma paleta de cafetería que el reporte)
# --------------------------------------------------------------------------- #
ESPRESSO = RGBColor(0x3E, 0x27, 0x23)
ESPRESSO_SOFT = RGBColor(0x5D, 0x40, 0x37)
CREAM = RGBColor(0xFD, 0xFB, 0xF7)
CREAM_DEEP = RGBColor(0xF5, 0xEF, 0xE6)
LATTE = RGBColor(0xD4, 0xA3, 0x73)
LATTE_SOFT = RGBColor(0xEA, 0xD8, 0xC2)
LATTE_PALE = RGBColor(0xF3, 0xE6, 0xD6)
MATCHA = RGBColor(0x4C, 0xAF, 0x50)
MATCHA_DARK = RGBColor(0x2E, 0x7D, 0x32)
MATCHA_PALE = RGBColor(0xE8, 0xF5, 0xE9)
INK = RGBColor(0x2B, 0x1B, 0x17)
MUTED = RGBColor(0x7A, 0x62, 0x58)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_DISPLAY = "Segoe UI"
FONT_BODY = "Segoe UI"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
TOTAL_SLIDES = 12

ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
LOGO_TECNM = os.path.join(ASSETS_DIR, "logo_tecnm_virtual.png")
LOGO_MAESTRIA = os.path.join(ASSETS_DIR, "logo_maestria_ia.png")


# --------------------------------------------------------------------------- #
# Utilidades de figuras
# --------------------------------------------------------------------------- #
def _fig_to_image_stream(fig):
    """Convierte una figura Matplotlib en un PNG en memoria y la cierra."""
    buffer = io.BytesIO()
    fig.savefig(
        buffer,
        format="png",
        dpi=165,
        bbox_inches="tight",
        facecolor=fig.get_facecolor(),
    )
    plt.close(fig)
    buffer.seek(0)
    return buffer


def _fit_size(px_width, px_height, max_width, max_height):
    """Calcula el tamaño que cabe en una caja sin deformar la imagen."""
    scale = min(max_width / max(px_width, 1), max_height / max(px_height, 1))
    return px_width * scale, px_height * scale


def _add_picture_fit(slide, stream, left, top, max_width, max_height):
    """Inserta una imagen ajustada a una caja y la centra."""
    stream.seek(0)
    with PILImage.open(stream) as image:
        width, height = image.size
    stream.seek(0)
    draw_width, draw_height = _fit_size(width, height, max_width, max_height)
    x = left + (max_width - draw_width) / 2
    y = top + (max_height - draw_height) / 2
    return slide.shapes.add_picture(
        stream, x, y, width=draw_width, height=draw_height
    )


def _figura_en_caja(slide, fig, left, top, max_width, max_height):
    """Atajo: figura Matplotlib → PNG en memoria → imagen ajustada."""
    if fig is None:
        return None
    return _add_picture_fit(
        slide, _fig_to_image_stream(fig), left, top, max_width, max_height
    )


def _add_logos(slide, left, top, width, height):
    """Coloca ambos logotipos institucionales dentro de una tarjeta blanca."""
    logos = [p for p in (LOGO_TECNM, LOGO_MAESTRIA) if os.path.isfile(p)]
    if not logos:
        return
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    card.fill.solid()
    card.fill.fore_color.rgb = WHITE
    card.line.color.rgb = LATTE_SOFT
    card.line.width = Pt(0.75)
    card.shadow.inherit = False

    slot_width = width / (len(logos) + 1)
    for index, path in enumerate(logos, start=1):
        with PILImage.open(path) as image:
            pixels_w, pixels_h = image.size
        draw_w, draw_h = _fit_size(
            pixels_w, pixels_h, slot_width * 0.70, height * 0.70
        )
        x = left + slot_width * index + (slot_width - draw_w) / 2
        y = top + (height - draw_h) / 2
        slide.shapes.add_picture(path, x, y, width=draw_w, height=draw_h)


# --------------------------------------------------------------------------- #
# Utilidades de texto y composición
# --------------------------------------------------------------------------- #
def _add_text(
    slide,
    text,
    left,
    top,
    width,
    height,
    *,
    size=16,
    color=INK,
    bold=False,
    font=FONT_BODY,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    italic=False,
    line_spacing=1.0,
):
    """Agrega una caja de texto con estilo consistente."""
    box = slide.shapes.add_textbox(left, top, width, height)
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.vertical_anchor = anchor
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    paragraph.line_spacing = line_spacing
    run = paragraph.add_run()
    run.text = str(text)
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return box


def _add_bullets(
    slide,
    items,
    left,
    top,
    width,
    height,
    *,
    size=15,
    color=INK,
    bullet_color=LATTE,
    spacing=7,
):
    """Agrega una lista con viñetas de café."""
    box = slide.shapes.add_textbox(left, top, width, height)
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    for index, item in enumerate(items):
        paragraph = (
            frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        )
        paragraph.space_after = Pt(spacing)
        paragraph.line_spacing = 1.12
        bullet = paragraph.add_run()
        bullet.text = "●  "
        bullet.font.name = FONT_BODY
        bullet.font.size = Pt(size * 0.55)
        bullet.font.color.rgb = bullet_color
        run = paragraph.add_run()
        run.text = str(item)
        run.font.name = FONT_BODY
        run.font.size = Pt(size)
        run.font.color.rgb = color
    return box


def _set_slide_background(slide, color):
    """Pinta el fondo completo de una diapositiva."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_ring(slide, left, top, size, color=LATTE_SOFT):
    """Dibuja un aro decorativo tipo taza de café."""
    ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, size, size)
    ring.fill.background()
    ring.line.color.rgb = color
    ring.line.width = Pt(1.2)
    ring.shadow.inherit = False


def _add_slide_title(slide, kicker, title, index):
    """Dibuja kicker, título, regla matcha y numeración de la diapositiva."""
    _add_text(
        slide,
        kicker.upper(),
        Inches(0.72),
        Inches(0.34),
        Inches(10.8),
        Inches(0.3),
        size=9,
        color=ESPRESSO_SOFT if index % 2 else LATTE,
        bold=True,
    )
    _add_text(
        slide,
        title,
        Inches(0.68),
        Inches(0.62),
        Inches(11.75),
        Inches(0.8),
        size=29,
        color=ESPRESSO,
        bold=True,
        font=FONT_DISPLAY,
    )
    rule = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.72),
        Inches(1.46),
        Inches(1.55),
        Inches(0.055),
    )
    rule.fill.solid()
    rule.fill.fore_color.rgb = MATCHA
    rule.line.fill.background()
    rule.shadow.inherit = False
    _add_text(
        slide,
        f"{index:02d} / {TOTAL_SLIDES:02d}",
        Inches(11.65),
        Inches(0.50),
        Inches(1.0),
        Inches(0.3),
        size=9,
        color=MUTED,
        bold=True,
        align=PP_ALIGN.RIGHT,
    )


def _add_footer(slide, index, dark=False):
    """Dibuja el pie de la diapositiva."""
    color = LATTE_SOFT if dark else MUTED
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.72),
        Inches(7.08),
        Inches(11.9),
        Inches(0.008),
    )
    line.fill.solid()
    line.fill.fore_color.rgb = LATTE if dark else LATTE_SOFT
    line.line.fill.background()
    line.shadow.inherit = False
    _add_text(
        slide,
        "Cafetería Universitaria ML · Aprendizaje Automático",
        Inches(0.72),
        Inches(7.14),
        Inches(7.5),
        Inches(0.2),
        size=7.5,
        color=color,
    )
    _add_text(
        slide,
        f"Diapositiva {index:02d} de {TOTAL_SLIDES:02d}",
        Inches(9.2),
        Inches(7.14),
        Inches(3.4),
        Inches(0.2),
        size=7.5,
        color=color,
        align=PP_ALIGN.RIGHT,
    )


def _add_card(
    slide,
    left,
    top,
    width,
    height,
    *,
    fill=LATTE_PALE,
    border=LATTE_SOFT,
    accent=None,
):
    """Dibuja una tarjeta redondeada y devuelve la forma creada."""
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    card.fill.solid()
    card.fill.fore_color.rgb = fill
    card.line.color.rgb = border
    card.line.width = Pt(0.8)
    card.shadow.inherit = False
    if accent is not None:
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, left, top, Inches(0.075), height
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = accent
        bar.line.fill.background()
        bar.shadow.inherit = False
    return card


def _add_kpi_card(
    slide,
    left,
    top,
    width,
    height,
    *,
    etiqueta,
    valor,
    nota="",
    accent=MATCHA,
):
    """Tarjeta con una cifra grande, su etiqueta y una nota opcional."""
    _add_card(slide, left, top, width, height, accent=accent)
    _add_text(
        slide,
        etiqueta.upper(),
        left + Inches(0.22),
        top + Inches(0.18),
        width - Inches(0.44),
        Inches(0.3),
        size=9,
        color=MUTED,
        bold=True,
    )
    _add_text(
        slide,
        valor,
        left + Inches(0.22),
        top + Inches(0.48),
        width - Inches(0.44),
        Inches(0.62),
        size=30,
        color=ESPRESSO,
        bold=True,
        font=FONT_DISPLAY,
    )
    if nota:
        _add_text(
            slide,
            nota,
            left + Inches(0.22),
            top + height - Inches(0.52),
            width - Inches(0.44),
            Inches(0.34),
            size=9.5,
            color=ESPRESSO_SOFT,
        )


def _add_table(slide, columns, rows, left, top, width, height, font_size=10):
    """Dibuja una tabla con encabezado espresso y filas crema/blanco."""
    row_count = len(rows) + 1
    col_count = len(columns)
    shape = slide.shapes.add_table(
        row_count, col_count, left, top, width, height
    )
    table = shape.table
    for col_index, column in enumerate(columns):
        cell = table.cell(0, col_index)
        cell.text = str(column)
        cell.fill.solid()
        cell.fill.fore_color.rgb = ESPRESSO
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.06)
        cell.margin_right = Inches(0.06)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        for paragraph in cell.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.name = FONT_BODY
                run.font.size = Pt(font_size)
                run.font.bold = True
                run.font.color.rgb = CREAM

    for row_index, row in enumerate(rows, start=1):
        for col_index, value in enumerate(row):
            cell = table.cell(row_index, col_index)
            cell.text = str(value)
            cell.fill.solid()
            cell.fill.fore_color.rgb = CREAM if row_index % 2 else WHITE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.07)
            cell.margin_right = Inches(0.07)
            cell.margin_top = Inches(0.025)
            cell.margin_bottom = Inches(0.025)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = (
                    PP_ALIGN.LEFT if col_index == 0 else PP_ALIGN.CENTER
                )
                for run in paragraph.runs:
                    run.font.name = FONT_BODY
                    run.font.size = Pt(font_size)
                    run.font.color.rgb = INK
    return table


# --------------------------------------------------------------------------- #
# Constructores de diapositiva
# --------------------------------------------------------------------------- #
def _nueva_diapositiva(prs):
    """Agrega una diapositiva en blanco (layout 6) y la devuelve."""
    return prs.slides.add_slide(prs.slide_layouts[6])


def _num(valor, decimales=2, sufijo=""):
    """Formatea un número con separador de miles y decimales fijos."""
    try:
        return f"{float(valor):,.{decimales}f}{sufijo}"
    except (TypeError, ValueError):
        return f"—{sufijo}"


def _slide_portada(prs, ctx):
    """Diapositiva 1: portada institucional."""
    c = ctx.get("contexto", {})
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, ESPRESSO)
    _add_ring(slide, Inches(10.3), Inches(4.6), Inches(2.6), LATTE)
    _add_ring(slide, Inches(11.1), Inches(5.4), Inches(1.2), LATTE)

    _add_text(
        slide,
        "TECNM · MAESTRÍA EN INTELIGENCIA ARTIFICIAL",
        Inches(0.85),
        Inches(0.62),
        Inches(11.63),
        Inches(0.35),
        size=11,
        color=LATTE,
        bold=True,
        align=PP_ALIGN.CENTER,
    )
    _add_text(
        slide,
        "Cafetería Universitaria ML",
        Inches(0.85),
        Inches(1.85),
        Inches(11.63),
        Inches(1.1),
        size=48,
        color=CREAM,
        bold=True,
        font=FONT_DISPLAY,
        align=PP_ALIGN.CENTER,
    )
    _add_text(
        slide,
        "Aprendizaje Automático aplicado a la operación matutina (7:00 – 11:00 h)",
        Inches(1.6),
        Inches(3.02),
        Inches(10.13),
        Inches(0.5),
        size=17,
        color=LATTE_SOFT,
        align=PP_ALIGN.CENTER,
    )
    rule = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(6.02), Inches(3.72), Inches(1.3), Inches(0.05)
    )
    rule.fill.solid()
    rule.fill.fore_color.rgb = MATCHA
    rule.line.fill.background()
    rule.shadow.inherit = False

    for indice, texto in enumerate(
        [
            "4 unidades del temario",
            "15 capítulos en el reporte",
            "12 diapositivas de presentación",
        ]
    ):
        _add_text(
            slide,
            texto,
            Inches(2.2 + indice * 3.4),
            Inches(4.0),
            Inches(3.0),
            Inches(0.35),
            size=12,
            color=CREAM,
            bold=True,
            align=PP_ALIGN.CENTER,
        )

    _add_text(
        slide,
        f"{_num(c.get('total_registros_bd', 0), 0)} registros analizados · "
        f"consumo promedio {_num(c.get('consumo_promedio_mxn', 0), 2)} MXN",
        Inches(1.6),
        Inches(4.75),
        Inches(10.13),
        Inches(0.4),
        size=13,
        color=LATTE_SOFT,
        align=PP_ALIGN.CENTER,
    )
    _add_text(
        slide,
        "Tijuana, Baja California · Diciembre de 2026",
        Inches(0.85),
        Inches(6.35),
        Inches(7.5),
        Inches(0.3),
        size=11,
        color=LATTE,
        bold=True,
    )
    _add_logos(slide, Inches(9.35), Inches(5.72), Inches(3.2), Inches(1.5))


def _slide_agenda(prs, ctx):
    """Diapositiva 2: agenda de la presentación."""
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(slide, "Recorrido", "Agenda de la degustación", 2)

    _add_text(
        slide,
        "Seis estaciones para recorrer el proyecto: del dato crudo a la "
        "decisión operativa.",
        Inches(0.72),
        Inches(1.72),
        Inches(11.9),
        Inches(0.4),
        size=13,
        color=ESPRESSO_SOFT,
    )

    tarjetas = [
        ("01", "Dataset y EDA", "9 variables, 3 tipos de cliente y valores faltantes."),
        ("02", "U1 · Fundamentos", "Mitchell, paradigmas de aprendizaje y pipeline."),
        ("03", "U2 · Regresión", "Predicción del consumo total en MXN."),
        ("04", "U2 · Clasificación", "Satisfacción alta (4-5) vs baja (1-3)."),
        ("05", "U3 · No supervisado", "K-Means, jerárquico, PCA y DBSCAN."),
        ("06", "U4 · Refuerzo", "Q-Learning para asignar baristas."),
    ]
    ancho, alto = Inches(3.78), Inches(1.72)
    for posicion, (numero, titulo, detalle) in enumerate(tarjetas):
        fila, columna = divmod(posicion, 3)
        left = Inches(0.72) + columna * (ancho + Inches(0.31))
        top = Inches(2.35) + fila * (alto + Inches(0.38))
        _add_card(slide, left, top, ancho, alto, accent=LATTE)
        _add_text(
            slide,
            numero,
            left + Inches(0.28),
            top + Inches(0.2),
            Inches(0.9),
            Inches(0.5),
            size=26,
            color=LATTE,
            bold=True,
            font=FONT_DISPLAY,
        )
        _add_text(
            slide,
            titulo,
            left + Inches(1.15),
            top + Inches(0.24),
            ancho - Inches(1.4),
            Inches(0.4),
            size=15,
            color=ESPRESSO,
            bold=True,
        )
        _add_text(
            slide,
            detalle,
            left + Inches(0.28),
            top + Inches(0.88),
            ancho - Inches(0.56),
            Inches(0.7),
            size=10.5,
            color=ESPRESSO_SOFT,
            line_spacing=1.15,
        )
    _add_footer(slide, 2)


def _slide_kpis(prs, ctx):
    """Diapositiva 3: el problema y los KPIs de la operación."""
    c = ctx.get("contexto", {})
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(slide, "El problema", "La hora del café en números", 3)

    ancho, alto = Inches(2.86), Inches(1.75)
    kpis = [
        (
            "Registros analizados",
            _num(c.get("total_registros_bd", 0), 0),
            f"{_num(c.get('registros_limpios', 0), 0)} tras limpieza",
            LATTE,
        ),
        (
            "Consumo promedio",
            _num(c.get("consumo_promedio_mxn", 0), 2),
            "MXN por cliente",
            MATCHA,
        ),
        (
            "Satisfacción media",
            _num(c.get("satisfaccion_promedio", 0), 2),
            "escala 1 – 5",
            LATTE,
        ),
        (
            "Afluencia en hora pico",
            _num(c.get("porcentaje_hora_pico", 0), 1, " %"),
            "08:00 – 09:00 h",
            MATCHA,
        ),
    ]
    for posicion, (etiqueta, valor, nota, accent) in enumerate(kpis):
        _add_kpi_card(
            slide,
            Inches(0.72) + posicion * (ancho + Inches(0.29)),
            Inches(1.82),
            ancho,
            alto,
            etiqueta=etiqueta,
            valor=valor,
            nota=nota,
            accent=accent,
        )

    _add_text(
        slide,
        "Lo que cuesta la fila",
        Inches(0.72),
        Inches(3.92),
        Inches(6.2),
        Inches(0.35),
        size=15,
        color=ESPRESSO,
        bold=True,
    )
    _add_bullets(
        slide,
        [
            f"Espera promedio de {_num(c.get('espera_promedio_min', 0), 1)} min "
            f"con picos de {_num(c.get('espera_maxima_min', 0), 1)} min.",
            f"Servicio promedio de {_num(c.get('servicio_promedio_min', 0), 1)} min "
            "por cliente en mostrador.",
            f"{_num(c.get('outliers_detectados', 0), 0)} registros atípicos "
            "detectados por IQR (1.5 × IQR).",
            f"Volumen total de {_num(c.get('consumo_total_mxn', 0), 2)} MXN "
            "en el periodo observado.",
        ],
        Inches(0.72),
        Inches(4.35),
        Inches(6.2),
        Inches(2.4),
        size=13,
    )

    _add_card(
        slide,
        Inches(7.35),
        Inches(3.92),
        Inches(5.25),
        Inches(2.85),
        fill=MATCHA_PALE,
        border=MATCHA,
        accent=MATCHA_DARK,
    )
    _add_text(
        slide,
        "RESPUESTA DEL PROYECTO",
        Inches(7.6),
        Inches(4.12),
        Inches(4.75),
        Inches(0.3),
        size=10,
        color=MATCHA_DARK,
        bold=True,
    )
    _add_text(
        slide,
        "Predecir el consumo, anticipar la satisfacción y asignar baristas "
        "con modelos de Aprendizaje Automático entrenados sobre el propio "
        "historial de la cafetería.",
        Inches(7.6),
        Inches(4.5),
        Inches(4.75),
        Inches(1.1),
        size=12.5,
        color=ESPRESSO,
        line_spacing=1.2,
    )
    _add_bullets(
        slide,
        [
            "Regresión → ticket esperado",
            "Clasificación → riesgo de insatisfacción",
            "Clustering → perfiles de cliente",
            "Refuerzo → personal por turno",
        ],
        Inches(7.6),
        Inches(5.55),
        Inches(4.75),
        Inches(1.15),
        size=11.5,
        bullet_color=MATCHA,
        spacing=3,
    )
    _add_footer(slide, 3)


def _slide_dataset(prs, ctx):
    """Diapositiva 4: diccionario del dataset."""
    c = ctx.get("contexto", {})
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(slide, "Dataset", "Las nueve variables del proyecto", 4)

    _add_text(
        slide,
        f"{_num(c.get('total_registros_bd', 0), 0)} registros · "
        f"{_num(c.get('registros_limpios', 0), 0)} válidos tras la limpieza",
        Inches(0.72),
        Inches(1.7),
        Inches(11.9),
        Inches(0.35),
        size=12.5,
        color=ESPRESSO_SOFT,
    )

    filas = [
        ("ID_Cliente", "Numérica discreta", "Identificador", "No entra al modelo"),
        ("Hora_Llegada", "Numérica continua", "Feature", "07:00 – 11:00 h"),
        ("Tiempo_Espera_Min", "Numérica continua", "Feature", "0 – 30 min"),
        ("Tiempo_Servicio_Min", "Numérica continua", "Feature", "0.5 – 15 min"),
        ("Tipo_Cliente", "Categórica nominal", "Feature", "Estudiante / Profesor / Admin."),
        ("Metodo_Pago", "Categórica nominal", "Feature", "Efectivo / Tarjeta / App"),
        ("Consumo_Total_MXN", "Numérica continua", "Target regresión", "Ticket en MXN"),
        ("Satisfaccion_1_al_5", "Ordinal (1–5)", "Target clasificación", "Binarizada en ≥ 4"),
        ("Es_Hora_Pico", "Binaria derivada", "Feature", "08:00 – 09:00 h"),
    ]
    _add_table(
        slide,
        ["Variable", "Tipo", "Rol en el proyecto", "Detalle"],
        filas,
        Inches(0.72),
        Inches(2.18),
        Inches(11.9),
        Inches(3.9),
        font_size=11,
    )
    _add_text(
        slide,
        "Todas las variables se limpian (dropna en el target, filtro de consumo "
        "≤ 250 MXN) y las categóricas se codifican con LabelEncoder; el NA "
        "categórico recibe la etiqueta \"Nulo\".",
        Inches(0.72),
        Inches(6.35),
        Inches(11.9),
        Inches(0.5),
        size=10.5,
        color=MUTED,
        italic=True,
        line_spacing=1.15,
    )
    _add_footer(slide, 4)


def _slide_eda(prs, ctx):
    """Diapositiva 5: análisis exploratorio de datos."""
    c = ctx.get("contexto", {})
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(slide, "Análisis exploratorio", "Cómo se comporta el consumo", 5)

    _add_text(
        slide,
        "Distribución del consumo total por tipo de cliente",
        Inches(0.72),
        Inches(1.66),
        Inches(7.2),
        Inches(0.3),
        size=11,
        color=MUTED,
        bold=True,
    )
    _add_card(
        slide, Inches(0.72), Inches(2.0), Inches(7.2), Inches(4.05), fill=WHITE
    )
    _figura_en_caja(
        slide,
        ctx.get("fig_eda"),
        Inches(0.86),
        Inches(2.1),
        Inches(6.92),
        Inches(3.85),
    )

    _add_text(
        slide,
        "Lectura de la gráfica",
        Inches(8.3),
        Inches(1.66),
        Inches(4.3),
        Inches(0.3),
        size=15,
        color=ESPRESSO,
        bold=True,
    )
    _add_bullets(
        slide,
        [
            f"Consumo promedio de "
            f"{_num(c.get('consumo_promedio_mxn', 0), 2)} MXN por cliente.",
            f"Ticket acumulado de {_num(c.get('consumo_total_mxn', 0), 2)} MXN.",
            f"Satisfacción media de "
            f"{_num(c.get('satisfaccion_promedio', 0), 2)} sobre 5.",
            f"{_num(c.get('porcentaje_hora_pico', 0), 1)} % de las visitas "
            "caen en la hora pico.",
            f"{_num(c.get('outliers_detectados', 0), 0)} valores atípicos "
            "detectados por IQR.",
        ],
        Inches(8.3),
        Inches(2.1),
        Inches(4.3),
        Inches(2.9),
        size=12,
        spacing=6,
    )
    _add_card(
        slide,
        Inches(8.3),
        Inches(5.05),
        Inches(4.3),
        Inches(1.0),
        fill=MATCHA_PALE,
        border=MATCHA,
        accent=MATCHA_DARK,
    )
    _add_text(
        slide,
        "Hallazgo: la afluencia se concentra entre 08:00 y 09:00 h, justo "
        "cuando la espera también alcanza su máximo.",
        Inches(8.52),
        Inches(5.2),
        Inches(3.9),
        Inches(0.72),
        size=10.5,
        color=ESPRESSO,
        line_spacing=1.15,
    )
    _add_footer(slide, 5)


def _slide_u1(prs, ctx):
    """Diapositiva 6: Unidad 1, fundamentos y pipeline."""
    c = ctx.get("contexto", {})
    n_registros = int(c.get("total_registros_bd", 0) or 0)
    from mod_reporte import _nivel_muestra

    nivel, texto_nivel, permite_ens, permite_dl = _nivel_muestra(n_registros)
    color_nivel = {
        "ROJO": RGBColor(0xC6, 0x28, 0x28),
        "AMARILLO": RGBColor(0xEF, 0x6C, 0x00),
        "VERDE": MATCHA_DARK,
        "VERDE+": MATCHA_DARK,
        "VERDE++": MATCHA_DARK,
    }.get(nivel, MUTED)

    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(slide, "Unidad 1", "Fundamentos y preprocesamiento", 6)

    _add_text(
        slide,
        "Definición operativa (Mitchell, 1997)",
        Inches(0.72),
        Inches(1.66),
        Inches(5.7),
        Inches(0.3),
        size=14,
        color=ESPRESSO,
        bold=True,
    )
    _add_bullets(
        slide,
        [
            "Tarea: predecir consumo y satisfacción del cliente.",
            "Experiencia: historial de visitas de la cafetería.",
            "Desempeño: MSE/R² en regresión y F1/AUC en clasificación.",
        ],
        Inches(0.72),
        Inches(2.05),
        Inches(5.7),
        Inches(1.3),
        size=12,
        spacing=5,
    )

    _add_text(
        slide,
        "Pipeline de preprocesamiento (6 etapas)",
        Inches(0.72),
        Inches(3.35),
        Inches(5.7),
        Inches(0.3),
        size=14,
        color=ESPRESSO,
        bold=True,
    )
    _add_bullets(
        slide,
        [
            "Limpieza: dropna en el target y filtro Consumo ≤ 250 MXN.",
            "Normalización: StandardScaler ajustado sobre X_train.",
            "Codificación: LabelEncoder en las categóricas.",
            "Nulos: etiqueta \"Nulo\" antes de codificar.",
            "Reducción: PCA(2) solo para visualizar clústeres.",
            "Outliers: detección por IQR (1.5 × IQR).",
        ],
        Inches(0.72),
        Inches(3.74),
        Inches(5.7),
        Inches(2.5),
        size=11.5,
        spacing=4,
    )

    _add_card(
        slide,
        Inches(6.85),
        Inches(1.66),
        Inches(5.75),
        Inches(1.85),
        fill=CREAM_DEEP,
        border=LATTE,
        accent=LATTE,
    )
    _add_text(
        slide,
        "NIVEL DE MUESTRA",
        Inches(7.1),
        Inches(1.84),
        Inches(5.25),
        Inches(0.28),
        size=9.5,
        color=MUTED,
        bold=True,
    )
    _add_text(
        slide,
        f"{_num(n_registros, 0)} registros · {nivel}",
        Inches(7.1),
        Inches(2.14),
        Inches(5.25),
        Inches(0.5),
        size=25,
        color=color_nivel,
        bold=True,
        font=FONT_DISPLAY,
    )
    _add_text(
        slide,
        f"Muestra {texto_nivel.lower()}. "
        + (
            "Se habilitan ensembles y Deep Learning tabular."
            if permite_dl
            else "Se habilitan ensembles."
            if permite_ens
            else "Se priorizan modelos clásicos e interpretables."
        ),
        Inches(7.1),
        Inches(2.72),
        Inches(5.25),
        Inches(0.62),
        size=11,
        color=ESPRESSO_SOFT,
        line_spacing=1.15,
    )

    _add_text(
        slide,
        "Los cuatro paradigmas del curso",
        Inches(6.85),
        Inches(3.75),
        Inches(5.75),
        Inches(0.3),
        size=14,
        color=ESPRESSO,
        bold=True,
    )
    paradigmas = [
        ("Supervisado", "Regresión y clasificación con etiqueta conocida."),
        ("No supervisado", "Clustering y reducción de dimensionalidad."),
        ("Refuerzo", "Q-Learning sobre el entorno de baristas."),
        ("Semi-supervisado", "No aplicado: el dataset está etiquetado."),
    ]
    for posicion, (nombre, detalle) in enumerate(paradigmas):
        top = Inches(4.15) + posicion * Inches(0.63)
        _add_card(
            slide,
            Inches(6.85),
            top,
            Inches(5.75),
            Inches(0.55),
            fill=WHITE if posicion % 2 == 0 else CREAM_DEEP,
        )
        _add_text(
            slide,
            nombre,
            Inches(7.05),
            top + Inches(0.14),
            Inches(1.9),
            Inches(0.3),
            size=11,
            color=ESPRESSO,
            bold=True,
        )
        _add_text(
            slide,
            detalle,
            Inches(9.05),
            top + Inches(0.14),
            Inches(3.4),
            Inches(0.3),
            size=10,
            color=ESPRESSO_SOFT,
        )
    _add_footer(slide, 6)


def _slide_regresion(prs, ctx):
    """Diapositiva 7: Unidad 2, regresión del consumo."""
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(slide, "Unidad 2 · Regresión", "Predecir el consumo total", 7)

    res_reg = ctx.get("res_reg") or {}
    con_error = bool(res_reg.get("error"))

    _add_card(
        slide, Inches(0.72), Inches(1.72), Inches(7.35), Inches(4.15), fill=WHITE
    )
    if con_error:
        _add_text(
            slide,
            f"No fue posible entrenar la regresión: {res_reg.get('error')}",
            Inches(0.95),
            Inches(2.6),
            Inches(6.9),
            Inches(0.8),
            size=12,
            color=ESPRESSO_SOFT,
        )
    else:
        _figura_en_caja(
            slide,
            res_reg.get("fig"),
            Inches(0.86),
            Inches(1.82),
            Inches(7.07),
            Inches(3.95),
        )
        _add_text(
            slide,
            "Real vs. predicho · Regresión Lineal y Árbol de Regresión",
            Inches(0.95),
            Inches(5.45),
            Inches(6.9),
            Inches(0.3),
            size=9.5,
            color=MUTED,
        )

    metricas_lr = res_reg.get("metricas_lr") or {}
    metricas_dt = res_reg.get("metricas_dt") or {}
    train_lr = res_reg.get("metricas_lr_train") or {}
    train_dt = res_reg.get("metricas_dt_train") or {}
    filas = [
        (
            "Regresión Lineal",
            _num(train_lr.get("MSE"), 2),
            _num(metricas_lr.get("MSE"), 2),
            _num(train_lr.get("R2"), 4),
            _num(metricas_lr.get("R2"), 4),
        ),
        (
            "Árbol de Regresión",
            _num(train_dt.get("MSE"), 2),
            _num(metricas_dt.get("MSE"), 2),
            _num(train_dt.get("R2"), 4),
            _num(metricas_dt.get("R2"), 4),
        ),
    ]
    _add_text(
        slide,
        "Métricas con división 70 / 30 (random_state = 42)",
        Inches(8.35),
        Inches(1.72),
        Inches(4.25),
        Inches(0.3),
        size=10.5,
        color=MUTED,
        bold=True,
    )
    _add_table(
        slide,
        ["Modelo", "MSE Train", "MSE Test", "R² Train", "R² Test"],
        filas,
        Inches(8.35),
        Inches(2.08),
        Inches(4.25),
        Inches(1.2),
        font_size=8.5,
    )

    _add_text(
        slide,
        "Pérdida y optimizador",
        Inches(8.35),
        Inches(3.62),
        Inches(4.25),
        Inches(0.3),
        size=12,
        color=ESPRESSO,
        bold=True,
    )
    _add_bullets(
        slide,
        [
            "Lineal: pérdida MSE (mínimos cuadrados) resuelta por SVD/lstsq, "
            "solución analítica sin iteraciones.",
            "Árbol: pérdida MSE por hoja, optimizador CART con cortes "
            "binarios voraces y max_depth = 5.",
        ],
        Inches(8.35),
        Inches(3.98),
        Inches(4.25),
        Inches(1.9),
        size=10.5,
        spacing=5,
    )
    _add_footer(slide, 7)


def _slide_clasificacion(prs, ctx):
    """Diapositiva 8: Unidad 2, comparación de clasificadores."""
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(
        slide, "Unidad 2 · Clasificación", "Cuatro modelos, una decisión", 8
    )

    mejores = ctx.get("mejores") or {}
    contexto = ctx.get("contexto", {})
    mejor_nombre = (contexto.get("clasificacion") or {}).get("mejor_modelo", "")

    if not mejores:
        _add_text(
            slide,
            "No fue posible entrenar los clasificadores con los datos actuales.",
            Inches(0.72),
            Inches(2.2),
            Inches(11.9),
            Inches(0.5),
            size=13,
            color=ESPRESSO_SOFT,
        )
        _add_footer(slide, 8)
        return

    filas = []
    for nombre, resultado in sorted(
        mejores.items(), key=lambda kv: kv[1]["metricas"]["F1"], reverse=True
    ):
        m = resultado["metricas"]
        mt = resultado.get("metricas_train", {})
        delta = float(mt.get("F1", m["F1"])) - float(m["F1"])
        etiqueta = f"{nombre} ★" if nombre == mejor_nombre else nombre
        filas.append(
            (
                etiqueta,
                f"{m['Accuracy']:.3f}",
                f"{m['Precision']:.3f}",
                f"{m['Recall']:.3f}",
                f"{m['F1']:.3f}",
                f"{m['AUC']:.3f}" if m.get("AUC") is not None else "—",
                f"{delta:+.3f}",
            )
        )

    _add_table(
        slide,
        ["Modelo", "Accuracy", "Precision", "Recall", "F1", "AUC", "Δ F1"],
        filas,
        Inches(0.72),
        Inches(1.95),
        Inches(11.9),
        Inches(2.1),
        font_size=11,
    )
    _add_text(
        slide,
        "Ordenado por F1 en test · Δ F1 = F1 Train − F1 Test (diagnóstico de "
        "overfitting) · ★ modelo seleccionado.",
        Inches(0.72),
        Inches(4.15),
        Inches(11.9),
        Inches(0.3),
        size=9.5,
        color=MUTED,
        italic=True,
    )

    _add_card(
        slide,
        Inches(0.72),
        Inches(4.62),
        Inches(5.85),
        Inches(2.15),
        fill=MATCHA_PALE,
        border=MATCHA,
        accent=MATCHA_DARK,
    )
    _add_text(
        slide,
        "MODELO SELECCIONADO",
        Inches(0.98),
        Inches(4.82),
        Inches(5.35),
        Inches(0.28),
        size=9.5,
        color=MATCHA_DARK,
        bold=True,
    )
    _add_text(
        slide,
        mejor_nombre or "—",
        Inches(0.98),
        Inches(5.12),
        Inches(5.35),
        Inches(0.45),
        size=20,
        color=ESPRESSO,
        bold=True,
        font=FONT_DISPLAY,
    )
    _add_text(
        slide,
        "Criterio: mayor F1 en el conjunto de prueba, con AUC de respaldo "
        "para comparar la capacidad de separación entre clases.",
        Inches(0.98),
        Inches(5.68),
        Inches(5.35),
        Inches(0.9),
        size=10.5,
        color=ESPRESSO_SOFT,
        line_spacing=1.15,
    )

    _add_card(
        slide,
        Inches(6.77),
        Inches(4.62),
        Inches(5.85),
        Inches(2.15),
        fill=CREAM_DEEP,
        border=LATTE,
        accent=LATTE,
    )
    _add_text(
        slide,
        "CÓMO SE ENTRENA",
        Inches(7.03),
        Inches(4.82),
        Inches(5.35),
        Inches(0.28),
        size=9.5,
        color=MUTED,
        bold=True,
    )
    _add_bullets(
        slide,
        [
            "División 70 / 30 estratificada con random_state = 42.",
            "Estandarización y codificación ajustadas solo en X_train.",
            "Métricas de test y de train para vigilar el overfitting.",
        ],
        Inches(7.03),
        Inches(5.15),
        Inches(5.35),
        Inches(1.5),
        size=10.5,
        bullet_color=LATTE,
        spacing=4,
    )
    _add_footer(slide, 8)


def _slide_mejor_modelo(prs, ctx):
    """Diapositiva 9: matriz de confusión y curva ROC del mejor modelo."""
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(
        slide, "Unidad 2 · Validación", "Cómo se ve el acierto del modelo", 9
    )

    mejores = ctx.get("mejores") or {}
    contexto = ctx.get("contexto", {})
    info = contexto.get("clasificacion") or {}
    mejor_nombre = info.get("mejor_modelo", "")
    resultado = mejores.get(mejor_nombre) or {}

    _add_text(
        slide,
        f"Modelo evaluado: {mejor_nombre or '—'} · F1 = "
        f"{_num(info.get('mejor_f1', 0), 3)} · AUC = "
        f"{_num(info.get('mejor_auc', 0), 3)}",
        Inches(0.72),
        Inches(1.68),
        Inches(11.9),
        Inches(0.3),
        size=11.5,
        color=MUTED,
        bold=True,
    )

    _add_card(
        slide, Inches(0.72), Inches(2.05), Inches(5.85), Inches(3.6), fill=WHITE
    )
    _figura_en_caja(
        slide,
        resultado.get("fig_cm"),
        Inches(0.84),
        Inches(2.15),
        Inches(5.61),
        Inches(3.4),
    )

    _add_card(
        slide, Inches(6.77), Inches(2.05), Inches(5.85), Inches(3.6), fill=WHITE
    )
    if resultado.get("fig_roc") is not None:
        _figura_en_caja(
            slide,
            resultado.get("fig_roc"),
            Inches(6.89),
            Inches(2.15),
            Inches(5.61),
            Inches(3.4),
        )
    else:
        _add_text(
            slide,
            "Este modelo no expone probabilidades, por lo que no hay curva "
            "ROC: la selección se apoya en F1.",
            Inches(7.05),
            Inches(3.3),
            Inches(5.3),
            Inches(0.9),
            size=11,
            color=ESPRESSO_SOFT,
            line_spacing=1.15,
        )

    metricas = resultado.get("metricas") or {}
    metricas_train = resultado.get("metricas_train") or {}
    f1_test = float(metricas.get("F1", 0.0) or 0.0)
    f1_train = float(metricas_train.get("F1", f1_test) or 0.0)
    brecha = f1_train - f1_test
    if abs(brecha) < 0.05:
        semaforo, nota = "✅", "Sin señales de overfitting."
    elif abs(brecha) < 0.15:
        semaforo, nota = "⚠️", "Brecha moderada: conviene vigilarla."
    else:
        semaforo, nota = "❌", "Brecha alta: el modelo memoriza el train."

    _add_kpi_card(
        slide,
        Inches(0.72),
        Inches(5.78),
        Inches(3.6),
        Inches(1.1),
        etiqueta="Brecha F1 (Train − Test)",
        valor=f"{semaforo} {brecha:+.3f}",
        nota=f"Train {f1_train:.3f} · Test {f1_test:.3f}",
        accent=MATCHA if semaforo == "✅" else LATTE,
    )
    _add_text(
        slide,
        nota,
        Inches(4.55),
        Inches(5.9),
        Inches(3.4),
        Inches(0.8),
        size=11,
        color=ESPRESSO_SOFT,
        line_spacing=1.15,
    )
    _add_bullets(
        slide,
        [
            "La matriz de confusión separa los errores de cada clase.",
            "La curva ROC mide la capacidad de ordenar el riesgo.",
        ],
        Inches(8.2),
        Inches(5.88),
        Inches(4.42),
        Inches(1.0),
        size=10.5,
        spacing=4,
    )
    _add_footer(slide, 9)


def _slide_no_supervisado(prs, ctx):
    """Diapositiva 10: Unidad 3, segmentación de clientes."""
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(
        slide, "Unidad 3 · No supervisado", "Segmentar sin etiquetas", 10
    )

    res_km = ctx.get("res_km") or {}
    info_km = (ctx.get("contexto") or {}).get("clustering_kmeans") or {}

    _add_card(
        slide, Inches(0.72), Inches(1.72), Inches(5.85), Inches(3.3), fill=WHITE
    )
    _figura_en_caja(
        slide,
        res_km.get("fig_codo"),
        Inches(0.84),
        Inches(1.8),
        Inches(5.61),
        Inches(3.14),
    )
    _add_card(
        slide, Inches(6.77), Inches(1.72), Inches(5.85), Inches(3.3), fill=WHITE
    )
    _figura_en_caja(
        slide,
        res_km.get("fig_pca"),
        Inches(6.89),
        Inches(1.8),
        Inches(5.61),
        Inches(3.14),
    )

    _add_text(
        slide,
        "Se elige k = 3 porque coincide con los tres tipos de cliente del "
        "negocio (estudiante, profesor, administrativo) y el codo de la "
        "inercia aparece ahí.",
        Inches(0.72),
        Inches(5.15),
        Inches(7.6),
        Inches(0.8),
        size=11,
        color=ESPRESSO_SOFT,
        line_spacing=1.15,
    )

    _add_kpi_card(
        slide,
        Inches(8.6),
        Inches(5.12),
        Inches(1.95),
        Inches(1.25),
        etiqueta="Silhouette",
        valor=_num(info_km.get("silhouette", 0), 3),
        nota="k = 3",
        accent=MATCHA,
    )
    _add_kpi_card(
        slide,
        Inches(10.67),
        Inches(5.12),
        Inches(1.95),
        Inches(1.25),
        etiqueta="Algoritmos",
        valor="4",
        nota="K-Means · jerárquico · PCA · DBSCAN",
        accent=LATTE,
    )
    _add_text(
        slide,
        "La figura derecha proyecta los clústeres en 2 componentes "
        "principales; el dendrograma y DBSCAN se incluyen en el reporte PDF.",
        Inches(0.72),
        Inches(6.1),
        Inches(7.6),
        Inches(0.5),
        size=9.5,
        color=MUTED,
        italic=True,
    )
    _add_footer(slide, 10)


def _slide_refuerzo(prs, ctx):
    """Diapositiva 11: Unidad 4, Q-Learning para asignar baristas."""
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, CREAM)
    _add_slide_title(
        slide, "Unidad 4 · Refuerzo", "Q-Learning en el mostrador", 11
    )

    info_rl = (ctx.get("contexto") or {}).get("refuerzo_q_learning") or {}
    _add_card(
        slide, Inches(0.72), Inches(1.72), Inches(7.55), Inches(2.55), fill=WHITE
    )
    _figura_en_caja(
        slide,
        ctx.get("fig_ap"),
        Inches(0.84),
        Inches(1.8),
        Inches(7.31),
        Inches(2.4),
    )
    _add_card(
        slide, Inches(8.45), Inches(1.72), Inches(4.17), Inches(2.55), fill=WHITE
    )
    _figura_en_caja(
        slide,
        ctx.get("fig_q"),
        Inches(8.55),
        Inches(1.8),
        Inches(3.97),
        Inches(2.4),
    )

    politica = ctx.get("politica_records") or []
    filas = [
        (str(fila.get("Estado (Afluencia)", "")), str(fila.get("Mejor Acción", "")))
        for fila in politica
    ]
    if not filas:
        filas = [("—", "—")]

    _add_text(
        slide,
        "Política óptima aprendida",
        Inches(0.72),
        Inches(4.45),
        Inches(5.6),
        Inches(0.3),
        size=12.5,
        color=ESPRESSO,
        bold=True,
    )
    _add_table(
        slide,
        ["Estado (afluencia)", "Acción óptima"],
        filas,
        Inches(0.72),
        Inches(4.82),
        Inches(5.6),
        Inches(1.2),
        font_size=10.5,
    )

    _add_text(
        slide,
        "Lectura del agente",
        Inches(6.77),
        Inches(4.45),
        Inches(5.85),
        Inches(0.3),
        size=12.5,
        color=ESPRESSO,
        bold=True,
    )
    _add_bullets(
        slide,
        [
            f"{_num(info_rl.get('episodios', 0), 0)} episodios de entrenamiento "
            "con α = 0.1 y γ = 0.9.",
            f"Recompensa media: {_num(info_rl.get('recompensa_prom_primeros_50', 0), 2)} "
            f"en los primeros 50 episodios → "
            f"{_num(info_rl.get('recompensa_prom_ultimos_50', 0), 2)} en los últimos 50.",
            "Estados = afluencia (baja, media, alta); acciones = 1, 2 o 3 baristas.",
        ],
        Inches(6.77),
        Inches(4.82),
        Inches(5.85),
        Inches(1.9),
        size=10.5,
        spacing=5,
    )
    _add_footer(slide, 11)


def _slide_cierre(prs, ctx):
    """Diapositiva 12: conclusiones y cierre."""
    contexto_datos = ctx.get("contexto", {})
    info_clf = contexto_datos.get("clasificacion") or {}
    info_reg = contexto_datos.get("regresion") or {}
    slide = _nueva_diapositiva(prs)
    _set_slide_background(slide, ESPRESSO)
    _add_ring(slide, Inches(11.2), Inches(0.5), Inches(1.9), LATTE)
    _add_ring(slide, Inches(11.6), Inches(0.9), Inches(1.1), LATTE)

    _add_text(
        slide,
        "CIERRE",
        Inches(0.85),
        Inches(0.62),
        Inches(11.6),
        Inches(0.3),
        size=10,
        color=LATTE,
        bold=True,
    )
    _add_text(
        slide,
        "De los datos a la decisión",
        Inches(0.8),
        Inches(0.95),
        Inches(11.6),
        Inches(0.8),
        size=34,
        color=CREAM,
        bold=True,
        font=FONT_DISPLAY,
    )
    rule = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(1.85), Inches(1.5), Inches(0.05)
    )
    rule.fill.solid()
    rule.fill.fore_color.rgb = MATCHA
    rule.line.fill.background()
    rule.shadow.inherit = False

    _add_bullets(
        slide,
        [
            f"La regresión explica el ticket: R² de "
            f"{_num(info_reg.get('lr_r2', 0), 3)} en la Regresión Lineal y "
            f"{_num(info_reg.get('dt_r2', 0), 3)} en el Árbol de Regresión.",
            f"La clasificación identifica el riesgo de insatisfacción: "
            f"{info_clf.get('mejor_modelo', 'sin modelo')} lidera con F1 = "
            f"{_num(info_clf.get('mejor_f1', 0), 3)}.",
            "El clustering confirma tres perfiles de cliente consistentes con "
            "los tres tipos definidos por la cafetería.",
            "Q-Learning traduce la afluencia esperada en baristas asignados, "
            "cerrando el ciclo del dato a la operación.",
        ],
        Inches(0.85),
        Inches(2.25),
        Inches(7.2),
        Inches(3.2),
        size=12.5,
        color=CREAM,
        bullet_color=MATCHA,
        spacing=8,
    )

    _add_card(
        slide,
        Inches(8.45),
        Inches(2.15),
        Inches(4.05),
        Inches(2.55),
        fill=ESPRESSO_SOFT,
        border=LATTE,
        accent=MATCHA,
    )
    _add_text(
        slide,
        "LOGRO DEL PROYECTO",
        Inches(8.72),
        Inches(2.35),
        Inches(3.55),
        Inches(0.28),
        size=9.5,
        color=LATTE,
        bold=True,
    )
    _add_text(
        slide,
        "Un ciclo completo de Aprendizaje Automático sobre datos reales de "
        "una cafetería universitaria: captura, limpieza, modelado y "
        "recomendación operativa.",
        Inches(8.72),
        Inches(2.7),
        Inches(3.55),
        Inches(1.7),
        size=11,
        color=CREAM,
        line_spacing=1.2,
    )

    _add_text(
        slide,
        "¡Gracias!",
        Inches(0.85),
        Inches(5.75),
        Inches(7.2),
        Inches(0.7),
        size=30,
        color=MATCHA,
        bold=True,
        font=FONT_DISPLAY,
    )
    _add_text(
        slide,
        "Cafetería Universitaria ML · Maestría en Inteligencia Artificial",
        Inches(0.85),
        Inches(6.5),
        Inches(7.2),
        Inches(0.3),
        size=10.5,
        color=LATTE_SOFT,
    )
    _add_logos(slide, Inches(8.9), Inches(5.55), Inches(3.6), Inches(1.2))


# --------------------------------------------------------------------------- #
# Orquestación
# --------------------------------------------------------------------------- #
def _cerrar_figuras(ctx):
    """Cierra las figuras del contexto que no llegaron a usarse."""
    pendientes = [ctx.get("fig_eda"), ctx.get("fig_ap"), ctx.get("fig_q")]
    res_reg = ctx.get("res_reg") or {}
    pendientes.append(res_reg.get("fig"))
    for resultado in (ctx.get("mejores") or {}).values():
        pendientes.append(resultado.get("fig_cm"))
        pendientes.append(resultado.get("fig_roc"))
    res_km = ctx.get("res_km") or {}
    pendientes.append(res_km.get("fig_codo"))
    pendientes.append(res_km.get("fig_pca"))
    res_jer = ctx.get("res_jer") or {}
    pendientes.append(res_jer.get("fig_dendro"))
    for figura in pendientes:
        if figura is None:
            continue
        try:
            plt.close(figura)
        except Exception:
            pass


def generate_presentation(df=None, contexto=None):
    """Compone la presentación de 12 diapositivas y devuelve los bytes.

    Args:
        df: DataFrame con los registros de la cafetería. Si se omite, hay que
            pasar ``contexto`` ya construido.
        contexto: diccionario de :func:`mod_reporte._construir_contexto`.
            Permite reutilizar figuras y métricas sin reentrenar.

    Returns:
        bytes: contenido del archivo ``.pptx`` listo para ``st.download_button``.
    """
    if contexto is None:
        if df is None or getattr(df, "empty", True):
            raise ValueError(
                "Se requiere un DataFrame con registros o un contexto "
                "construido para armar la presentación."
            )
        from mod_reporte import _construir_contexto

        contexto = _construir_contexto(df)

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    try:
        _slide_portada(prs, contexto)
        _slide_agenda(prs, contexto)
        _slide_kpis(prs, contexto)
        _slide_dataset(prs, contexto)
        _slide_eda(prs, contexto)
        _slide_u1(prs, contexto)
        _slide_regresion(prs, contexto)
        _slide_clasificacion(prs, contexto)
        _slide_mejor_modelo(prs, contexto)
        _slide_no_supervisado(prs, contexto)
        _slide_refuerzo(prs, contexto)
        _slide_cierre(prs, contexto)
        buffer = io.BytesIO()
        prs.save(buffer)
        return buffer.getvalue()
    finally:
        _cerrar_figuras(contexto)
