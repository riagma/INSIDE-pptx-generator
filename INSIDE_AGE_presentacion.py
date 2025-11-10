# INSIDE_AGE_presentacion.py
# Genera una presentación .pptx sobre INSIDE (AGE) usando python-pptx con maquetación mejorada

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

TITLE = "INSIDE — Gestión de expedientes y documentos electrónicos (AGE)"
SUBTITLE = "Infraestructura y Sistemas de Documentación Electrónica – Panorama a alto nivel"
FOOTER = "Fuente: Portal CTT (PAe), Manual/FAQ INSIDE, MJUS — Nov 2025"

# Paleta simple
COLOR_TITLE = RGBColor(20, 40, 80)
COLOR_ACCENT = RGBColor(71, 134, 226)
COLOR_SOFT = RGBColor(227, 238, 255)
COLOR_TEXT = RGBColor(40, 40, 40)
COLOR_MUTED = RGBColor(110, 120, 130)

# Márgenes y tamaños globales
CONTENT_LEFT = Inches(0.9)
CONTENT_RIGHT = Inches(0.9)
CONTENT_TOP = Inches(1.8)
CONTENT_BOTTOM = Inches(0.9)
TITLE_FONT_SIZE = Pt(28)
BODY_FONT_SIZE = Pt(19)
SMALL_FONT_SIZE = Pt(14)


def configure_body_frame(tf, font_size=BODY_FONT_SIZE):
    """Aplica configuración consistente a los cuadros de texto de contenido."""
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    tf.margin_left = Pt(4)
    tf.margin_right = Pt(4)
    tf.margin_top = Pt(2)
    tf.margin_bottom = Pt(2)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    return tf


def add_accent_column(slide, w, h):
    """Columna lateral e icono sencillo para aportar un recurso visual."""
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, w - Inches(0.55), Inches(0.5), Inches(0.25), h - Inches(1.0))
    bar.fill.solid()
    bar.fill.fore_color.rgb = COLOR_ACCENT
    bar.line.fill.background()

    badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, w - Inches(0.75), Inches(0.75), Inches(0.55), Inches(0.55))
    badge.fill.solid()
    badge.fill.fore_color.rgb = COLOR_SOFT
    badge.line.fill.background()
    tf = badge.text_frame
    tf.clear()
    tf.text = "IA"
    tf.paragraphs[0].font.size = Pt(16)
    tf.paragraphs[0].font.bold = True
    tf.paragraphs[0].font.color.rgb = COLOR_TITLE
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE


def add_highlight_badge(slide, left, top, title, description):
    """Pequeño bloque con icono y texto para la portada."""
    badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, Inches(0.65), Inches(0.65))
    badge.fill.solid()
    badge.fill.fore_color.rgb = COLOR_ACCENT
    badge.line.fill.background()

    badge_text = slide.shapes.add_textbox(left, top, Inches(0.65), Inches(0.65))
    bt = badge_text.text_frame
    bt.clear()
    bt.text = "✓"
    bt.paragraphs[0].alignment = PP_ALIGN.CENTER
    bt.paragraphs[0].font.size = Pt(20)
    bt.paragraphs[0].font.bold = True
    bt.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    bt.vertical_anchor = MSO_ANCHOR.MIDDLE

    info = slide.shapes.add_textbox(left + Inches(0.85), top - Inches(0.05), Inches(6.0), Inches(0.9))
    tf = info.text_frame
    tf.clear()
    tf.word_wrap = True
    title_p = tf.paragraphs[0]
    title_p.text = title
    title_p.font.size = Pt(16)
    title_p.font.bold = True
    title_p.font.color.rgb = COLOR_TITLE

    desc_p = tf.add_paragraph()
    desc_p.text = description
    desc_p.font.size = SMALL_FONT_SIZE
    desc_p.font.color.rgb = COLOR_TEXT


def add_footer(prs, slide, page_num):
    w, h = prs.slide_width, prs.slide_height
    # Pie (izquierda)
    tx = slide.shapes.add_textbox(Inches(0.5), h - Inches(0.45), w - Inches(1.0), Inches(0.3))
    p = tx.text_frame.paragraphs[0]
    p.text = FOOTER
    p.font.size = Pt(9)
    p.font.color.rgb = COLOR_MUTED
    p.alignment = PP_ALIGN.LEFT
    # Número (derecha)
    tx2 = slide.shapes.add_textbox(w - Inches(1.0), h - Inches(0.45), Inches(0.6), Inches(0.3))
    p2 = tx2.text_frame.paragraphs[0]
    p2.text = str(page_num)
    p2.font.size = Pt(9)
    p2.font.color.rgb = COLOR_MUTED
    p2.alignment = PP_ALIGN.RIGHT


def slide_portada(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    w, h = prs.slide_width, prs.slide_height

    # Banda superior
    band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, w, Inches(1.6))
    band.fill.solid()
    band.fill.fore_color.rgb = COLOR_ACCENT
    band.line.fill.background()

    # Título
    tx = s.shapes.add_textbox(Inches(0.6), Inches(0.15), w - Inches(1.2), Inches(0.9))
    tf = tx.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = "INSIDE — Gestión de expedientes\ny documentos electrónicos (AGE)"
    p.font.size = Pt(30)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.line_spacing = 1.1

    # Subtítulo
    tx2 = s.shapes.add_textbox(Inches(0.6), Inches(1.3), w - Inches(1.2), Inches(0.6))
    p2 = tx2.text_frame.paragraphs[0]
    p2.text = SUBTITLE
    p2.font.size = Pt(16)
    p2.font.color.rgb = RGBColor(240, 240, 240)

    # Panel
    panel = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), Inches(2.1), w - Inches(1.2), h - Inches(3.0))
    panel.fill.solid()
    panel.fill.fore_color.rgb = COLOR_SOFT
    panel.line.color.rgb = COLOR_ACCENT

    # Texto del panel
    panel_text = s.shapes.add_textbox(Inches(0.9), Inches(2.3), w - Inches(1.8), h - Inches(4.0))
    tf_panel = panel_text.text_frame
    tf_panel.clear()
    tf_panel.word_wrap = True
    intro = tf_panel.paragraphs[0]
    intro.text = "Generador automatizado de presentaciones INSIDE mediante python-pptx."
    intro.font.size = Pt(22)
    intro.font.bold = True
    intro.font.color.rgb = COLOR_TITLE

    context = tf_panel.add_paragraph()
    context.text = "Incluye estructura completa (portada, índice, 5 secciones de contenido y cierre) con estilos coherentes, márgenes seguros y un recurso visual mínimo en cada diapositiva."
    context.font.size = SMALL_FONT_SIZE
    context.font.color.rgb = COLOR_TEXT
    context.space_after = Pt(16)

    highlights = [
        ("Automatización", "Código Python que construye cada diapositiva sin plantillas estáticas."),
        ("Estilo y tipografía", "Colores corporativos, márgenes consistentes y jerarquía visual."),
        ("IA generativa", "Contenidos revisados con LLMs para sintetizar normativa y funcionalidades.")
    ]
    for idx, (title, desc) in enumerate(highlights):
        top = Inches(3.6) + idx * Inches(1.1)
        add_highlight_badge(s, Inches(1.0), top, title, desc)

    add_footer(prs, s, 1)


def slide_titulo_y_bullets(prs, title, bullets, numbered=False):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    w, h = prs.slide_width, prs.slide_height

    # Título
    head = s.shapes.add_textbox(CONTENT_LEFT, Inches(0.6), w - CONTENT_LEFT - CONTENT_RIGHT, Inches(0.8))
    head_tf = head.text_frame
    head_tf.clear()
    p = head_tf.paragraphs[0]
    p.text = title
    p.font.size = TITLE_FONT_SIZE
    p.font.bold = True
    p.font.color.rgb = COLOR_TITLE

    # Caja contenedora
    box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, CONTENT_LEFT, Inches(1.4), w - CONTENT_LEFT - CONTENT_RIGHT, h - Inches(2.2))
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(255, 255, 255)
    box.line.color.rgb = COLOR_ACCENT

    # Bullets con márgenes seguros
    tx = s.shapes.add_textbox(CONTENT_LEFT + Inches(0.2), CONTENT_TOP, w - CONTENT_LEFT - CONTENT_RIGHT - Inches(0.4), h - CONTENT_TOP - CONTENT_BOTTOM)
    tf = configure_body_frame(tx.text_frame)
    for i, b in enumerate(bullets):
        ph = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if numbered:
            ph.text = f"{i + 1}. {b}"
            ph.font.size = BODY_FONT_SIZE
            ph.font.color.rgb = COLOR_TEXT
        else:
            ph.text = ""
            lead = ph.add_run()
            lead.text = "[IA] "
            lead.font.bold = True
            lead.font.color.rgb = COLOR_ACCENT
            lead.font.size = BODY_FONT_SIZE
            body = ph.add_run()
            body.text = b
            body.font.size = BODY_FONT_SIZE
            body.font.color.rgb = COLOR_TEXT
        ph.level = 0
        ph.line_spacing = 1.2
        ph.space_after = Pt(10)

    add_accent_column(s, w, h)
    add_footer(prs, s, len(prs.slides))


def slide_indice(prs, secciones):
    slide_titulo_y_bullets(prs, "Índice", secciones, numbered=True)


def main():
    prs = Presentation()

    # 1) Portada
    slide_portada(prs)

    # 2) Índice
    slide_indice(prs, [
        "¿Qué es INSIDE?",
        "Marco normativo e interoperabilidad",
        "Funcionalidades clave",
        "Integración y remisión a Justicia",
        "Conclusiones"
    ])

    # 3) ¿Qué es INSIDE?
    slide_titulo_y_bullets(prs, "¿Qué es INSIDE?", [
        "Sistema de la AGE para la gestión e intercambio de documentos y expedientes electrónicos.",
        "Cumple el Esquema Nacional de Interoperabilidad (ENI) para almacenamiento interoperable y duradero.",
        "Facilita la tramitación íntegramente electrónica como paso previo al archivado definitivo.",
        "Servicio común reutilizable por Administraciones a través del catálogo CTT."
    ])

    # 4) Marco normativo e interoperabilidad
    slide_titulo_y_bullets(prs, "Marco normativo e interoperabilidad", [
        "ENI: metadatos obligatorios, estructura y requisitos de intercambio entre AAPP.",
        "Compatibilidad con gestores documentales vía estándar CMIS y servicios web.",
        "Paquetes y representaciones interoperables que aseguran un almacenamiento duradero.",
        "Orientado a integraciones multiadministración con trazabilidad y evidencias."
    ])

    # 5) Funcionalidades clave
    slide_titulo_y_bullets(prs, "Funcionalidades clave", [
        "Gestión de documentos y expedientes (creación, asociación de documentos, índice).",
        "Metadatos ENI, control de versiones, firmas y validación/visualización integrada.",
        "Servicios web para integración con aplicaciones de gestión y tramitación.",
        "Soporta intercambio de expedientes entre Administraciones y organismos reguladores."
    ])

    # 6) Integración y remisión a Justicia
    slide_titulo_y_bullets(prs, "Integración y remisión a Justicia", [
        "INSIDE/INSIDE-CARGADOR: remisión telemática de expedientes a Juzgados y Tribunales.",
        "Canal oficial para AAPP según ámbito (AGE/CCAA/EE.LL.) y procedimientos publicados.",
        "Autenticación mediante credenciales corporativas, certificados o Cl@ve según portal.",
        "Documentación operativa, catálogos de servicios y FAQ disponibles en el CTT."
    ])

    # 7) Conclusiones / cierre
    slide_titulo_y_bullets(prs, "Conclusiones y próximos pasos", [
        "INSIDE centraliza y estandariza la gestión/intercambio de expedientes electrónicos en la AGE.",
        "Garantiza cumplimiento ENI, interoperabilidad y reduce riesgos de obsolescencia documental.",
        "Facilita la remisión a Justicia y la colaboración multiadministración.",
        "Próximos pasos: revisar integraciones locales, automatizar pruebas de remisión y capacitar a usuarios."
    ])

    out = "INSIDE_AGE_presentacion.pptx"
    prs.save(out)
    print(f"Presentación generada: {out}")


if __name__ == "__main__":
    main()
