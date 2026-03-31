"""
Generador de presentación: Encuentros de Negocios – Sabor Barranquilla 2025
Ejecutar: python3 generar_ppt.py
Requiere: pip install python-pptx
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import pptx.util as util

# ── Colores ──────────────────────────────────────────────────────────────────
NEGRO       = RGBColor(0x1A, 0x1A, 0x1A)
ROJO        = RGBColor(0xC0, 0x39, 0x2B)
ROJO_CLARO  = RGBColor(0xE7, 0x4C, 0x3C)
BLANCO      = RGBColor(0xFF, 0xFF, 0xFF)
GRIS        = RGBColor(0xCC, 0xCC, 0xCC)
GRIS_MED    = RGBColor(0x55, 0x55, 0x55)
AMARILLO    = RGBColor(0xF3, 0x9C, 0x12)

# ── Presentación ─────────────────────────────────────────────────────────────
prs = Presentation()
prs.slide_width  = util.Inches(13.33)   # 16:9
prs.slide_height = util.Inches(7.5)

W = prs.slide_width
H = prs.slide_height

blank_layout = prs.slide_layouts[6]   # completamente en blanco


# ─── Helpers ─────────────────────────────────────────────────────────────────

def bg(slide, color=NEGRO):
    """Fondo sólido."""
    from pptx.util import Emu
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def box(slide, x, y, w, h, fill_color=None, line_color=None, line_width=Pt(0)):
    """Rectángulo decorativo."""
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = line_width
    else:
        shape.line.fill.background()
    return shape


def txt(slide, text, x, y, w, h,
        font_size=20, bold=False, color=BLANCO,
        align=PP_ALIGN.LEFT, wrap=True, italic=False):
    """Cuadro de texto."""
    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return txb


def multiline_txt(slide, lines, x, y, w, h,
                  font_size=18, bold=False, color=BLANCO,
                  align=PP_ALIGN.LEFT, spacing_after=Pt(8)):
    """Cuadro de texto con múltiples párrafos."""
    from pptx.util import Pt as Pts
    from pptx.oxml.ns import qn
    from lxml import etree

    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True

    for i, (line_text, line_size, line_bold, line_color) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = spacing_after
        run = p.add_run()
        run.text = line_text
        run.font.size = Pts(line_size)
        run.font.bold = line_bold
        run.font.color.rgb = line_color
        run.font.name = "Calibri"
    return txb


def stat_block(slide, number, label, x, y, w=2.8, h=1.4,
               num_color=ROJO_CLARO, label_color=GRIS):
    """Bloque de estadística: número grande + etiqueta."""
    txt(slide, number, x, y, w, 0.75,
        font_size=36, bold=True, color=num_color, align=PP_ALIGN.CENTER)
    txt(slide, label, x, y + 0.65, w, 0.7,
        font_size=14, bold=False, color=label_color, align=PP_ALIGN.CENTER, wrap=True)


def step_block(slide, num_str, title, desc, x, y):
    """Bloque de paso numerado."""
    box(slide, x, y, 0.55, 0.55, fill_color=ROJO)
    txt(slide, num_str, x + 0.05, y + 0.02, 0.45, 0.5,
        font_size=18, bold=True, color=BLANCO, align=PP_ALIGN.CENTER)
    txt(slide, title, x + 0.65, y - 0.02, 3.5, 0.4,
        font_size=14, bold=True, color=BLANCO)
    txt(slide, desc, x + 0.65, y + 0.32, 3.5, 0.55,
        font_size=11, bold=False, color=GRIS, wrap=True)


def benefit_card(slide, icon_text, title, desc, x, y, w=2.9, h=1.8):
    """Tarjeta de beneficio con borde rojo."""
    box(slide, x, y, w, h, fill_color=RGBColor(0x2A, 0x2A, 0x2A),
        line_color=ROJO, line_width=Pt(1.5))
    txt(slide, icon_text, x + 0.15, y + 0.1, 0.6, 0.5,
        font_size=22, bold=True, color=ROJO, align=PP_ALIGN.CENTER)
    txt(slide, title, x + 0.15, y + 0.55, w - 0.3, 0.4,
        font_size=13, bold=True, color=BLANCO, wrap=True)
    txt(slide, desc, x + 0.15, y + 0.95, w - 0.3, 0.75,
        font_size=11, bold=False, color=GRIS, wrap=True)


def section_title(slide, title_text, subtitle=None):
    """Encabezado de sección: línea roja + título."""
    box(slide, 0.5, 0.3, 0.08, 0.65, fill_color=ROJO)
    txt(slide, title_text, 0.75, 0.25, 11, 0.8,
        font_size=30, bold=True, color=BLANCO)
    if subtitle:
        txt(slide, subtitle, 0.75, 0.95, 11, 0.45,
            font_size=14, bold=False, color=GRIS)


# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — PORTADA
# ═══════════════════════════════════════════════════════════════════════════════
s1 = prs.slides.add_slide(blank_layout)
bg(s1, NEGRO)

# Franja roja izquierda
box(s1, 0, 0, 4.5, 7.5, fill_color=ROJO)

# Franja negra diagonal (rectángulo superpuesto inclinado simulado con forma)
box(s1, 3.8, 0, 9.53, 7.5, fill_color=NEGRO)

# Título principal
txt(s1, "¡Encuentros de", 0.3, 1.2, 4.1, 1.1,
    font_size=38, bold=True, color=BLANCO, align=PP_ALIGN.LEFT)
txt(s1, "Negocios!", 0.3, 2.2, 4.1, 0.9,
    font_size=38, bold=True, color=BLANCO, align=PP_ALIGN.LEFT)

txt(s1, "Conecta con los tomadores de decisión\ndel sector gastronómico del Caribe",
    0.3, 3.2, 4.1, 1.2,
    font_size=15, bold=False, color=RGBColor(0xFF, 0xDD, 0xDD), align=PP_ALIGN.LEFT)

txt(s1, "Sabor Barranquilla 2025  |  Versión 18\nPuerta de Oro – Centro de Eventos del Caribe",
    0.3, 5.6, 4.1, 0.9,
    font_size=12, bold=False, color=GRIS, align=PP_ALIGN.LEFT)

# Caja derecha: info evento
box(s1, 4.5, 1.5, 8.3, 4.2, fill_color=RGBColor(0x25, 0x25, 0x25),
    line_color=ROJO, line_width=Pt(1))

txt(s1, "UN ESPACIO EXCLUSIVO PARA HACER NEGOCIOS\nANTES DE LA FERIA",
    4.8, 1.8, 7.7, 1.0,
    font_size=18, bold=True, color=BLANCO, align=PP_ALIGN.LEFT)

txt(s1, "Formato B2B diseñado para empresas que buscan\nconectarse directamente con compradores calificados,\nsin necesidad de un stand o activación en la feria.",
    4.8, 2.85, 7.5, 1.3,
    font_size=13, bold=False, color=GRIS, align=PP_ALIGN.LEFT)

txt(s1, "Organizado por:  Fenalco Atlántico  ·  Cruz Roja Colombiana Seccional Atlántico  ·  Corferias",
    4.8, 4.9, 7.8, 0.5,
    font_size=10, bold=False, color=GRIS, align=PP_ALIGN.LEFT)
txt(s1, "En alianza con:  Cámara de Comercio de Barranquilla",
    4.8, 5.35, 7.8, 0.4,
    font_size=10, bold=False, color=GRIS, align=PP_ALIGN.LEFT)


# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — SABOR BARRANQUILLA EN NÚMEROS
# ═══════════════════════════════════════════════════════════════════════════════
s2 = prs.slides.add_slide(blank_layout)
bg(s2, NEGRO)
section_title(s2, "Sabor Barranquilla en números",
              "La feria de gastronomía más grande del Caribe colombiano")

# 6 stats en 2 filas × 3 columnas
stats = [
    ("+20.000", "Visitantes"),
    ("+190",    "Marcas expositoras"),
    ("$1.640M", "En ventas generadas"),
    ("+30",     "Chefs nacionales e internacionales"),
    ("+1.500",  "Empleos directos e indirectos"),
    ("Versión 18", "Ediciones consecutivas"),
]
cols = [0.4, 4.6, 8.8]
rows = [1.6, 3.9]
for i, (num, lbl) in enumerate(stats):
    cx = cols[i % 3]
    cy = rows[i // 3]
    stat_block(s2, num, lbl, cx, cy)

# Línea divisoria
box(s2, 0.4, 6.05, 12.53, 0.04, fill_color=ROJO)

txt(s2, "Carácter: Feria Masiva   |   Sede: Puerta de Oro, Centro de Eventos del Caribe   |   Componentes: Muestra comercial · Académica · Cultural · Networking · Catas",
    0.4, 6.2, 12.5, 0.5,
    font_size=10, bold=False, color=GRIS, align=PP_ALIGN.CENTER)


# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — LA OPORTUNIDAD B2B
# ═══════════════════════════════════════════════════════════════════════════════
s3 = prs.slides.add_slide(blank_layout)
bg(s3, NEGRO)
section_title(s3, "Una oportunidad B2B diferente",
              "No necesitas un stand para hacer negocios en Sabor Barranquilla")

# Caja izquierda: dolor
box(s3, 0.4, 1.55, 5.9, 4.8, fill_color=RGBColor(0x25, 0x25, 0x25),
    line_color=GRIS_MED, line_width=Pt(0.75))
txt(s3, "¿Te identificas con esto?", 0.7, 1.75, 5.3, 0.5,
    font_size=16, bold=True, color=ROJO_CLARO)
puntos_dolor = [
    "✗  Tu modelo es B2B, no B2C",
    "✗  No quieres invertir en un stand o activación masiva",
    "✗  Necesitas llegar a tomadores de decisión, no al público general",
    "✗  Quieres un espacio controlado para presentar tu oferta comercial",
    "✗  Buscas conexiones de calidad, no volumen de visitantes",
]
for i, p in enumerate(puntos_dolor):
    txt(s3, p, 0.7, 2.3 + i * 0.7, 5.3, 0.6,
        font_size=13, bold=False, color=GRIS, wrap=True)

# Flecha central
txt(s3, "→", 6.4, 3.4, 0.8, 0.8, font_size=36, bold=True,
    color=ROJO, align=PP_ALIGN.CENTER)

# Caja derecha: solución
box(s3, 7.1, 1.55, 5.8, 4.8, fill_color=RGBColor(0x1E, 0x10, 0x10),
    line_color=ROJO, line_width=Pt(1.5))
txt(s3, "Los Encuentros de Negocios\nson tu formato ideal", 7.4, 1.75, 5.2, 0.9,
    font_size=16, bold=True, color=BLANCO)
puntos_sol = [
    "✓  Formato 100% B2B, sin ruido del público masivo",
    "✓  Sesiones de 45 min con compradores pre-calificados",
    "✓  Antes de la feria — cuando la atención está en su punto",
    "✓  Inversión enfocada, sin logística de stand",
    "✓  Visibilidad de marca en el ecosistema de Sabor BQ",
]
for i, p in enumerate(puntos_sol):
    txt(s3, p, 7.4, 2.75 + i * 0.67, 5.2, 0.6,
        font_size=13, bold=False, color=RGBColor(0xCC, 0xFF, 0xCC), wrap=True)

txt(s3, "Sabor Barranquilla 2025  ·  Encuentros de Negocios", 0.4, 6.8, 12.5, 0.4,
    font_size=10, bold=False, color=GRIS_MED, align=PP_ALIGN.CENTER)


# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — ¿QUÉ SON LOS ENCUENTROS DE NEGOCIOS?
# ═══════════════════════════════════════════════════════════════════════════════
s4 = prs.slides.add_slide(blank_layout)
bg(s4, NEGRO)
section_title(s4, "¿Qué son los Encuentros de Negocios?",
              "Un espacio estructurado para presentar tu oferta a quienes toman decisiones")

# 4 bloques descriptivos en fila
cards = [
    ("📅", "Previo a la feria",
     "Se realizan días antes de Sabor Barranquilla, cuando compradores y empresas están en modo de decisión."),
    ("⏱", "45 minutos exclusivos",
     "Cada empresa tiene un slot propio: presentación de oferta, demostración y espacio para preguntas."),
    ("🎯", "Audiencia pre-calificada",
     "Los asistentes son restauranteros, chefs, distribuidores y directivos del sector gastronómico."),
    ("🤝", "Agenda estructurada",
     "El encuentro está moderado y organizado para maximizar el tiempo y facilitar conexiones concretas."),
]
cx = 0.4
for (icon, title, desc) in cards:
    benefit_card(s4, icon, title, desc, cx, 1.6, w=3.0, h=4.5)
    cx += 3.2

txt(s4, "Sabor Barranquilla 2025  ·  Encuentros de Negocios", 0.4, 6.8, 12.5, 0.4,
    font_size=10, bold=False, color=GRIS_MED, align=PP_ALIGN.CENTER)


# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — ¿A QUIÉN VAS A LLEGAR?
# ═══════════════════════════════════════════════════════════════════════════════
s5 = prs.slides.add_slide(blank_layout)
bg(s5, NEGRO)
section_title(s5, "¿A quién vas a llegar?",
              "Perfil del comprador que asiste a los Encuentros de Negocios")

perfiles = [
    ("🍽", "Restauranteros\ny empresarios F&B",
     "Dueños y gerentes de restaurantes, cadenas de food service y operadores de catering del Caribe."),
    ("👨‍🍳", "Chefs y directores\nde cocina",
     "Chefs ejecutivos e influenciadores del sector con poder de recomendación y compra de insumos."),
    ("🚚", "Distribuidores\ny proveedores",
     "Empresas de distribución de alimentos, bebidas e insumos que buscan nuevos aliados comerciales."),
    ("💼", "Tomadores de\ndecisión corporativos",
     "Gerentes de compras, directores comerciales y ejecutivos de empresas del sector gastronómico."),
]
cx = 0.4
for (icon, title, desc) in perfiles:
    benefit_card(s5, icon, title, desc, cx, 1.55, w=3.0, h=4.6)
    cx += 3.2

# Banner inferior
box(s5, 0.4, 6.15, 12.53, 0.65, fill_color=ROJO)
txt(s5, "Estos compradores asisten con agenda previa y disposición real de generar negocios.",
    0.6, 6.2, 12.1, 0.55,
    font_size=13, bold=True, color=BLANCO, align=PP_ALIGN.CENTER)


# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — BENEFICIOS CONCRETOS
# ═══════════════════════════════════════════════════════════════════════════════
s6 = prs.slides.add_slide(blank_layout)
bg(s6, NEGRO)
section_title(s6, "Beneficios de participar",
              "Lo que tu empresa obtiene al unirse a los Encuentros de Negocios")

beneficios = [
    ("🎙", "Espacio de presentación\nexclusivo",
     "45 minutos 100% tuyos para mostrar tu portafolio, sin competidores en sala y con audiencia calificada."),
    ("🔗", "Networking de alto\nimpacto",
     "Conecta cara a cara con actores clave del sector gastronómico del Caribe en un ambiente de negocios."),
    ("📢", "Visibilidad de marca",
     "Tu empresa aparece en la comunicación oficial de Sabor Barranquilla 2025 y en los materiales del evento."),
    ("💡", "Generación de\noportunidades reales",
     "Sal del encuentro con contactos concretos, citas de seguimiento y posibilidades de cierre de negocio."),
    ("📍", "Asociación con\nSabor Barranquilla",
     "Vincula tu marca al evento gastronómico más importante del Caribe colombiano y su ecosistema."),
    ("💰", "Inversión enfocada\ny eficiente",
     "Sin costo de montaje, logística de stand ni personal extra. Solo tu propuesta y los compradores correctos."),
]
positions = [
    (0.4, 1.55), (4.55, 1.55), (8.7, 1.55),
    (0.4, 4.05), (4.55, 4.05), (8.7, 4.05),
]
for (icon, title, desc), (bx, by) in zip(beneficios, positions):
    benefit_card(s6, icon, title, desc, bx, by, w=3.8, h=2.3)

txt(s6, "Sabor Barranquilla 2025  ·  Encuentros de Negocios", 0.4, 7.05, 12.5, 0.35,
    font_size=10, bold=False, color=GRIS_MED, align=PP_ALIGN.CENTER)


# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — ¿CÓMO FUNCIONA?
# ═══════════════════════════════════════════════════════════════════════════════
s7 = prs.slides.add_slide(blank_layout)
bg(s7, NEGRO)
section_title(s7, "¿Cómo funciona?",
              "Proceso simple y acompañado de inicio a fin")

pasos = [
    ("1", "Inscripción", "Completa el formulario de participación y elige tu modalidad."),
    ("2", "Confirmación y briefing", "Recibes confirmación y orientación para preparar tu presentación de 45 min."),
    ("3", "Encuentro de Negocios", "Te presentas ante compradores pre-calificados en la fecha pactada."),
    ("4", "Feria Sabor Barranquilla", "Refuerzas conexiones durante los días de la feria con visibilidad de marca."),
    ("5", "Seguimiento post-evento", "Accedes al directorio de contactos y apoyo para dar continuidad a los negocios."),
]

# Línea de tiempo horizontal
box(s7, 0.5, 3.85, 12.3, 0.08, fill_color=ROJO)

x_positions = [0.4, 2.95, 5.5, 8.05, 10.6]
for i, ((num, title, desc), xp) in enumerate(zip(pasos, x_positions)):
    # Círculo numerado (simulado con rectángulo pequeño)
    box(s7, xp + 0.85, 3.45, 0.7, 0.7, fill_color=ROJO)
    txt(s7, num, xp + 0.85, 3.45, 0.7, 0.68,
        font_size=18, bold=True, color=BLANCO, align=PP_ALIGN.CENTER)

    if i % 2 == 0:
        # Texto arriba
        txt(s7, title, xp, 2.2, 2.3, 0.45,
            font_size=13, bold=True, color=BLANCO, align=PP_ALIGN.CENTER, wrap=True)
        txt(s7, desc, xp, 2.65, 2.3, 0.75,
            font_size=10, bold=False, color=GRIS, align=PP_ALIGN.CENTER, wrap=True)
    else:
        # Texto abajo
        txt(s7, title, xp, 4.3, 2.3, 0.45,
            font_size=13, bold=True, color=BLANCO, align=PP_ALIGN.CENTER, wrap=True)
        txt(s7, desc, xp, 4.75, 2.3, 0.75,
            font_size=10, bold=False, color=GRIS, align=PP_ALIGN.CENTER, wrap=True)

txt(s7, "Sabor Barranquilla 2025  ·  Encuentros de Negocios", 0.4, 6.85, 12.5, 0.4,
    font_size=10, bold=False, color=GRIS_MED, align=PP_ALIGN.CENTER)


# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — MODALIDADES E INVERSIÓN
# ═══════════════════════════════════════════════════════════════════════════════
s8 = prs.slides.add_slide(blank_layout)
bg(s8, NEGRO)
section_title(s8, "Modalidades e inversión",
              "Elige el paquete que mejor se adapte a tus objetivos comerciales")

# 3 tarjetas de paquete
paquetes = [
    ("BÁSICO",    GRIS_MED,  "$XX.XXX.XXX",  [
        "1 sesión de 45 min",
        "Hasta 15 compradores convocados",
        "Mención en comunicaciones del evento",
        "Acceso al directorio de asistentes",
    ]),
    ("ESTÁNDAR",  ROJO,      "$XX.XXX.XXX",  [
        "2 sesiones de 45 min",
        "Hasta 30 compradores convocados",
        "Branding en materiales del evento",
        "Acceso al directorio de asistentes",
        "Logo en pantallas durante la feria",
    ]),
    ("PREMIUM",   AMARILLO,  "$XX.XXX.XXX",  [
        "3 sesiones de 45 min",
        "Compradores ilimitados convocados",
        "Branding destacado en todos los canales",
        "Acceso VIP a la feria",
        "Mención especial en medios de comunicación",
        "Logo en pantallas y pendones",
    ]),
]

px = 0.35
for (nombre, color, precio, items) in paquetes:
    box(s8, px, 1.45, 4.1, 5.3,
        fill_color=RGBColor(0x22, 0x22, 0x22),
        line_color=color, line_width=Pt(2))
    box(s8, px, 1.45, 4.1, 0.75, fill_color=color)
    txt(s8, nombre, px + 0.1, 1.5, 3.9, 0.65,
        font_size=20, bold=True, color=BLANCO, align=PP_ALIGN.CENTER)
    txt(s8, precio, px + 0.1, 2.3, 3.9, 0.6,
        font_size=22, bold=True, color=color, align=PP_ALIGN.CENTER)
    txt(s8, "+ IVA", px + 0.1, 2.85, 3.9, 0.3,
        font_size=10, bold=False, color=GRIS, align=PP_ALIGN.CENTER)
    for j, item in enumerate(items):
        txt(s8, f"✓  {item}", px + 0.2, 3.2 + j * 0.5, 3.7, 0.48,
            font_size=11, bold=False, color=GRIS, wrap=True)
    px += 4.3

txt(s8, "* Los precios son referenciales. Para tarifas definitivas contacta al equipo comercial de Sabor Barranquilla.",
    0.4, 6.85, 12.5, 0.4,
    font_size=10, bold=False, color=GRIS_MED, align=PP_ALIGN.CENTER)


# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — PRÓXIMOS PASOS / CTA
# ═══════════════════════════════════════════════════════════════════════════════
s9 = prs.slides.add_slide(blank_layout)
bg(s9, NEGRO)

# Franja roja superior
box(s9, 0, 0, 13.33, 1.2, fill_color=ROJO)
txt(s9, "¡El cupo es limitado!", 0, 0.15, 13.33, 0.9,
    font_size=32, bold=True, color=BLANCO, align=PP_ALIGN.CENTER)

txt(s9, "Asegura tu espacio en los Encuentros de Negocios de Sabor Barranquilla 2025",
    0.5, 1.35, 12.33, 0.7,
    font_size=18, bold=False, color=GRIS, align=PP_ALIGN.CENTER)

# 3 pasos de acción
acciones = [
    ("📩", "Escríbenos hoy",     "Contáctanos y te enviamos el contrato\nde participación en menos de 24 horas."),
    ("📋", "Elige tu paquete",   "Selecciona la modalidad que más se\nadjusta a tus objetivos comerciales."),
    ("🚀", "Confirma tu cupo",   "Formaliza tu participación y empieza\na preparar tu presentación de negocios."),
]
ax = 1.2
for (icon, title, desc) in acciones:
    txt(s9, icon, ax + 0.85, 2.25, 1.0, 0.65,
        font_size=28, bold=False, color=ROJO, align=PP_ALIGN.CENTER)
    txt(s9, title, ax, 2.9, 3.3, 0.45,
        font_size=15, bold=True, color=BLANCO, align=PP_ALIGN.CENTER)
    txt(s9, desc, ax, 3.35, 3.3, 0.8,
        font_size=12, bold=False, color=GRIS, align=PP_ALIGN.CENTER, wrap=True)
    ax += 3.7

# Línea divisoria
box(s9, 0.5, 4.45, 12.33, 0.04, fill_color=ROJO)

# Datos de contacto
txt(s9, "CONTACTO COMERCIAL", 0, 4.65, 13.33, 0.45,
    font_size=13, bold=True, color=ROJO, align=PP_ALIGN.CENTER)
txt(s9, "📧  [correo@saborbarranquilla.com]     📞  [+57 XXX XXX XXXX]     🌐  www.saborbarranquilla.com",
    0, 5.1, 13.33, 0.55,
    font_size=13, bold=False, color=BLANCO, align=PP_ALIGN.CENTER)

txt(s9, "📅  Fecha límite de inscripción:  [DD/MM/2025]",
    0, 5.7, 13.33, 0.5,
    font_size=14, bold=True, color=AMARILLO, align=PP_ALIGN.CENTER)

# Footer
box(s9, 0, 6.95, 13.33, 0.55, fill_color=RGBColor(0x11, 0x11, 0x11))
txt(s9, "Organizan: Fenalco Atlántico · Cruz Roja Colombiana Seccional Atlántico · Corferias     |     En alianza con: Cámara de Comercio de Barranquilla",
    0, 7.0, 13.33, 0.45,
    font_size=9, bold=False, color=GRIS_MED, align=PP_ALIGN.CENTER)


# ═══════════════════════════════════════════════════════════════════════════════
# GUARDAR
# ═══════════════════════════════════════════════════════════════════════════════
output_path = "/home/user/Carlos1/encuentros_negocios_sabor_baq.pptx"
prs.save(output_path)
print(f"✅ Presentación generada: {output_path}")
print(f"   Diapositivas: {len(prs.slides)}")
