from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR

# --- Paleta ---
AZUL = RGBColor(0x0B, 0x3D, 0x6B)
AZUL_CLARO = RGBColor(0x1B, 0x6E, 0xC2)
AZUL_PALIDO = RGBColor(0x9E, 0xC4, 0xE8)
GRIS = RGBColor(0x3C, 0x3C, 0x3C)
GRIS_CLARO = RGBColor(0xEE, 0xF1, 0xF5)
ROJO = RGBColor(0xB3, 0x1B, 0x1B)
DORADO = RGBColor(0xC9, 0x9A, 0x2E)
BLANCO = RGBColor(0xFF, 0xFF, 0xFF)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]

def shp(slide, kind, x, y, w, h, fill=None, line=None, line_w=Pt(1.0), rot=0):
    sp = slide.shapes.add_shape(kind, x, y, w, h)
    sp.rotation = rot
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line; sp.line.width = line_w
    sp.shadow.inherit = False
    return sp

def conn(slide, x1, y1, x2, y2, color, w=Pt(2.0)):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
    c.line.color.rgb = color
    c.line.width = w
    c.shadow.inherit = False
    return c

def add_rect(slide, x, y, w, h, color):
    return shp(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, fill=color)

def add_text(slide, x, y, w, h, text, size, color=GRIS, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font="Calibri"):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    r.font.name = font
    return tb

def content_slide(title, kicker="CASO PLUS ULTRA"):
    s = prs.slides.add_slide(BLANK)
    add_rect(s, 0, 0, SW, Inches(1.15), AZUL)
    add_rect(s, 0, Inches(1.15), SW, Pt(4), AZUL_CLARO)
    add_text(s, Inches(0.5), Inches(0.12), Inches(12), Inches(0.3),
             kicker, 11, AZUL_PALIDO, bold=True)
    add_text(s, Inches(0.5), Inches(0.38), Inches(12.3), Inches(0.7),
             title, 26, BLANCO, bold=True)
    return s

def bullets(slide, items, x=Inches(0.7), y=Inches(1.55), w=Inches(7.4), h=Inches(5.5),
            size=16, gap=8):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    for it in items:
        text, lvl = it if isinstance(it, tuple) else (it, 0)
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.level = lvl
        p.space_after = Pt(gap)
        r = p.add_run()
        r.text = ("•  " if lvl == 0 else "–  ") + text
        r.font.size = Pt(size - lvl*2)
        r.font.color.rgb = GRIS if lvl == 0 else RGBColor(0x55,0x55,0x55)
        r.font.name = "Calibri"
    return tb

# ====== ILUSTRACIONES (iconos vectoriales) ======
def badge(s, cx, cy, r, color):
    shp(s, MSO_SHAPE.OVAL, cx-r, cy-r, 2*r, 2*r, fill=color)

def ico_balanza(s, cx, cy, scale=1.0, color=BLANCO):
    # post
    shp(s, MSO_SHAPE.RECTANGLE, cx-Emu(int(0.03*914400*scale)), cy-Inches(1.0*scale),
        Emu(int(0.06*914400*scale)), Inches(1.9*scale), fill=color)
    # beam
    shp(s, MSO_SHAPE.RECTANGLE, cx-Inches(1.0*scale), cy-Inches(1.0*scale),
        Inches(2.0*scale), Emu(int(0.06*914400*scale)), fill=color)
    # finial
    shp(s, MSO_SHAPE.OVAL, cx-Inches(0.1*scale), cy-Inches(1.18*scale),
        Inches(0.2*scale), Inches(0.2*scale), fill=color)
    # base
    shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, cx-Inches(0.5*scale), cy+Inches(0.85*scale),
        Inches(1.0*scale), Inches(0.12*scale), fill=color)
    # platillos (trapecios invertidos = cuencos)
    for sgn in (-1, 1):
        bx = cx + sgn*Inches(0.95*scale)
        # cadenas
        conn(s, cx + sgn*Inches(0.95*scale), cy-Inches(0.97*scale),
             bx-Inches(0.28*scale), cy-Inches(0.25*scale), color, Pt(1.4))
        conn(s, cx + sgn*Inches(0.95*scale), cy-Inches(0.97*scale),
             bx+Inches(0.28*scale), cy-Inches(0.25*scale), color, Pt(1.4))
        shp(s, MSO_SHAPE.TRAPEZOID, bx-Inches(0.38*scale), cy-Inches(0.30*scale),
            Inches(0.76*scale), Inches(0.34*scale), fill=color, rot=180)

def ico_lupa(s, cx, cy, color=BLANCO, accent=AZUL_CLARO):
    badge(s, cx, cy, Inches(1.15), accent)
    shp(s, MSO_SHAPE.DONUT, cx-Inches(0.62), cy-Inches(0.62),
        Inches(0.95), Inches(0.95), fill=color)
    shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, cx+Inches(0.18), cy+Inches(0.20),
        Inches(0.62), Inches(0.17), fill=color, rot=45)

def ico_mazo(s, cx, cy, color=BLANCO, accent=ROJO):
    badge(s, cx, cy, Inches(1.15), accent)
    # cabeza
    shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, cx-Inches(0.55), cy-Inches(0.62),
        Inches(0.8), Inches(0.32), fill=color, rot=-40)
    # mango
    shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, cx-Inches(0.18), cy-Inches(0.18),
        Inches(0.95), Inches(0.17), fill=color, rot=-40)
    # taco
    shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, cx-Inches(0.55), cy+Inches(0.62),
        Inches(1.1), Inches(0.18), fill=color)

def ico_avion(s, cx, cy, color=BLANCO, accent=AZUL_CLARO):
    badge(s, cx, cy, Inches(1.15), accent)
    # fuselaje
    shp(s, MSO_SHAPE.OVAL, cx-Inches(0.85), cy-Inches(0.16),
        Inches(1.7), Inches(0.34), fill=color)
    # morro (triangulo derecha)
    shp(s, MSO_SHAPE.ISOSCELES_TRIANGLE, cx+Inches(0.72), cy-Inches(0.16),
        Inches(0.32), Inches(0.34), fill=color, rot=90)
    # cola (fin) arriba-izq
    shp(s, MSO_SHAPE.RIGHT_TRIANGLE, cx-Inches(0.85), cy-Inches(0.55),
        Inches(0.4), Inches(0.4), fill=color)
    # ala abajo
    shp(s, MSO_SHAPE.ISOSCELES_TRIANGLE, cx-Inches(0.18), cy+Inches(0.10),
        Inches(0.6), Inches(0.45), fill=color, rot=180)
    # ventanillas
    for i in range(4):
        shp(s, MSO_SHAPE.OVAL, cx-Inches(0.45)+Inches(0.25)*i, cy-Inches(0.05),
            Inches(0.1), Inches(0.1), fill=accent)

def ico_red(s, cx, cy, color=BLANCO, accent=AZUL_CLARO):
    badge(s, cx, cy, Inches(1.15), accent)
    nodos = [(cx, cy-Inches(0.55)), (cx-Inches(0.6), cy+Inches(0.45)),
             (cx+Inches(0.6), cy+Inches(0.45))]
    centro = (cx, cy-Inches(0.02))
    for nx, ny in nodos:
        conn(s, centro[0], centro[1], nx, ny, color, Pt(1.6))
    # nodo central mayor
    shp(s, MSO_SHAPE.OVAL, centro[0]-Inches(0.26), centro[1]-Inches(0.26),
        Inches(0.52), Inches(0.52), fill=color)
    for nx, ny in nodos:
        shp(s, MSO_SHAPE.OVAL, nx-Inches(0.18), ny-Inches(0.18),
            Inches(0.36), Inches(0.36), fill=color)

def ico_reloj(s, cx, cy, color=BLANCO, accent=AZUL_CLARO):
    badge(s, cx, cy, Inches(1.15), accent)
    shp(s, MSO_SHAPE.OVAL, cx-Inches(0.7), cy-Inches(0.7),
        Inches(1.4), Inches(1.4), fill=None, line=color, line_w=Pt(5))
    conn(s, cx, cy, cx, cy-Inches(0.45), color, Pt(4))
    conn(s, cx, cy, cx+Inches(0.32), cy+Inches(0.12), color, Pt(4))

def ico_globos(s, cx, cy):
    shp(s, MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT, cx-Inches(0.85), cy-Inches(0.75),
        Inches(1.2), Inches(0.85), fill=AZUL_CLARO)
    shp(s, MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT, cx-Inches(0.05), cy-Inches(0.05),
        Inches(1.1), Inches(0.8), fill=ROJO)

def ico_cadena(s, cx, cy, color=BLANCO, accent=DORADO):
    badge(s, cx, cy, Inches(1.15), accent)
    shp(s, MSO_SHAPE.DONUT, cx-Inches(0.62), cy-Inches(0.34),
        Inches(0.68), Inches(0.68), fill=color)
    shp(s, MSO_SHAPE.DONUT, cx-Inches(0.06), cy-Inches(0.34),
        Inches(0.68), Inches(0.68), fill=color)

def ico_docs(s, cx, cy, color=BLANCO, accent=AZUL_CLARO):
    badge(s, cx, cy, Inches(1.15), accent)
    for i, off in enumerate([(0.18, -0.28), (0.0, -0.1), (-0.18, 0.08)]):
        dx, dy = off
        pg = shp(s, MSO_SHAPE.FOLDED_CORNER, cx-Inches(0.5)+Inches(dx),
                 cy-Inches(0.6)+Inches(dy), Inches(0.85), Inches(1.05), fill=color)
        # lineas de texto
        for k in range(3):
            conn(s, cx-Inches(0.32)+Inches(dx), cy-Inches(0.35)+Inches(dy)+Inches(0.22)*k,
                 cx+Inches(0.18)+Inches(dx), cy-Inches(0.35)+Inches(dy)+Inches(0.22)*k,
                 accent, Pt(1.6))

RX = Inches(10.45)  # centro X columna ilustracion

# ============ SLIDE 1: PORTADA ============
s = prs.slides.add_slide(BLANK)
add_rect(s, 0, 0, SW, SH, AZUL)
# circulos decorativos
shp(s, MSO_SHAPE.OVAL, Inches(9.2), Inches(-1.5), Inches(6), Inches(6),
    fill=RGBColor(0x10, 0x49, 0x7C))
shp(s, MSO_SHAPE.OVAL, Inches(10.8), Inches(3.2), Inches(5), Inches(5),
    fill=RGBColor(0x0E, 0x44, 0x74))
add_rect(s, 0, Inches(4.55), SW, Pt(3), AZUL_CLARO)
ico_balanza(s, Inches(11.0), Inches(2.4), scale=1.05, color=AZUL_PALIDO)
add_text(s, Inches(0.8), Inches(0.7), Inches(9), Inches(0.4),
         "AUDIENCIA NACIONAL · ANÁLISIS INFORMATIVO", 13, AZUL_PALIDO, bold=True)
add_text(s, Inches(0.8), Inches(2.3), Inches(8.6), Inches(1.7),
         "La imputación de José Luis\nRodríguez Zapatero", 38, BLANCO, bold=True)
add_text(s, Inches(0.8), Inches(4.7), Inches(8.6), Inches(0.9),
         "Caso Plus Ultra · Presunto tráfico de influencias y organización criminal",
         18, RGBColor(0xCF,0xE0,0xF2))
add_text(s, Inches(0.8), Inches(6.6), Inches(9), Inches(0.5),
         "Situación a 23 de mayo de 2026", 13, AZUL_PALIDO)

# ============ SLIDE 2: RESUMEN ============
s = content_slide("En una frase", "RESUMEN EJECUTIVO")
shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(1.6), Inches(8.9), Inches(1.7),
    fill=GRIS_CLARO)
add_text(s, Inches(0.95), Inches(1.72), Inches(8.45), Inches(1.45),
         "Por primera vez en la democracia española, un expresidente del Gobierno es "
         "imputado por corrupción. El juez de la Audiencia Nacional José Luis Calama "
         "atribuye a Zapatero un papel de “líder” en una presunta trama de tráfico de "
         "influencias ligada al rescate de la aerolínea Plus Ultra.",
         16, AZUL, bold=True, anchor=MSO_ANCHOR.MIDDLE)
bullets(s, [
    "Fecha de la imputación: 19 de mayo de 2026.",
    "Tribunal: Juzgado Central de Instrucción nº 4 (Audiencia Nacional).",
    "Citado a declarar como investigado el 2 de junio de 2026.",
    "Hito sin precedentes: ningún expresidente había sido imputado por corrupción.",
], x=Inches(0.7), y=Inches(3.55), w=Inches(8.9), size=16)
ico_lupa(s, RX, Inches(4.3))

# ============ SLIDE 3: DELITOS ============
s = content_slide("Los delitos que se le imputan")
bullets(s, [
    ("Organización criminal", 0),
    ("Le describe como líder de una “estructura estable y jerarquizada”.", 1),
    ("Tráfico de influencias", 0),
    ("Foco principal: contactos para lograr contratos y operaciones.", 1),
    ("Falsedad documental", 0),
    ("Presunta simulación de servicios de consultoría.", 1),
    ("Blanqueo de capitales (en investigación)", 0),
    ("Canalización de fondos vía personas y empresas del entorno.", 1),
], y=Inches(1.55), size=17, gap=6)
ico_mazo(s, RX, Inches(4.3))

# ============ SLIDE 4: PLUS ULTRA ============
s = content_slide("Qué es el caso Plus Ultra")
bullets(s, [
    "Plus Ultra es una aerolínea rescatada con dinero público en la pandemia.",
    "Se investiga el uso irregular de 53 millones € de ese rescate.",
    "El juez indaga comisiones ilegales y tráfico de influencias en esos fondos.",
    "La trama se vincula a operaciones con petróleo, acciones y oro.",
    "Ramificación internacional con Venezuela (Delcy Rodríguez).",
    "En el sumario, apodos como “mi príncipe” y “la Dama”.",
], y=Inches(1.7), size=17, gap=11)
ico_avion(s, RX, Inches(4.3))

# ============ SLIDE 5: CIFRAS (con grafico) ============
s = content_slide("Las cifras del caso", "DATOS CLAVE")
s.shapes.add_picture("chart_cifras.png", Inches(0.6), Inches(1.7), height=Inches(4.2))
# callouts a la derecha
def callout(s, y, big, small, color):
    shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.5), y, Inches(4.2), Inches(1.55),
        fill=GRIS_CLARO)
    shp(s, MSO_SHAPE.RECTANGLE, Inches(8.5), y, Pt(7), Inches(1.55), fill=color)
    add_text(s, Inches(8.8), y+Inches(0.12), Inches(3.8), Inches(0.6),
             big, 26, color, bold=True)
    add_text(s, Inches(8.8), y+Inches(0.78), Inches(3.8), Inches(0.7),
             small, 13, GRIS)
callout(s, Inches(1.8), "1,9 M€", "Beneficio presunto de Zapatero y su entorno", ROJO)
callout(s, Inches(3.55), "70.000 €/año", "Pago de ‘Análisis Relevante’ por consultoría", AZUL_CLARO)
callout(s, Inches(5.3), "2 de junio", "Fecha de su declaración como investigado", AZUL)

# ============ SLIDE 6: ENTORNO ============
s = content_slide("El entorno implicado")
bullets(s, [
    ("La empresa ‘Análisis Relevante’", 0),
    ("Habría pagado 70.000 €/año por consultoría (2020-2025).", 1),
    ("Las dos hijas del expresidente", 0),
    ("Contratadas para supuestos “trabajos de marketing”.", 1),
    ("Una empresa estaría encabezada por ellas.", 1),
    ("Registros de la UDEF (Policía Nacional)", 0),
    ("Oficina en la calle Ferraz y otras dos sociedades.", 1),
], y=Inches(1.6), size=17, gap=7)
ico_red(s, RX, Inches(4.3))

# ============ SLIDE 7: CRONOLOGIA ============
s = content_slide("Cronología", "LÍNEA DE TIEMPO")
ico_reloj(s, Inches(12.1), Inches(0.62), color=BLANCO, accent=AZUL_CLARO)
timeline = [
    ("2020-2025", "Pagos de ‘Análisis Relevante’ a Zapatero y contratación de sus hijas."),
    ("19 may 2026", "El juez Calama dicta el auto de imputación. Registros de la UDEF."),
    ("19-20 may", "El auto se califica de “serio” y con indicios; el PSOE le respalda."),
    ("23 may 2026", "Feijóo reclama responsabilidades; debate político en el Congreso."),
    ("2 jun 2026", "Zapatero, citado a declarar como investigado en la Audiencia Nacional."),
]
y = Inches(1.7)
for fecha, txt in timeline:
    shp(s, MSO_SHAPE.RECTANGLE, Inches(0.7), y, Inches(2.4), Inches(0.85), fill=AZUL)
    add_text(s, Inches(0.7), y, Inches(2.4), Inches(0.85),
             fecha, 16, BLANCO, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    shp(s, MSO_SHAPE.RECTANGLE, Inches(3.1), y, Inches(9.5), Inches(0.85), fill=GRIS_CLARO)
    add_text(s, Inches(3.3), y, Inches(9.1), Inches(0.85),
             txt, 14, GRIS, anchor=MSO_ANCHOR.MIDDLE)
    y += Inches(1.05)

# ============ SLIDE 8: REACCIONES ============
s = content_slide("Reacciones políticas")
ico_globos(s, Inches(11.9), Inches(0.6))
shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(1.7), Inches(5.85), Inches(5.0),
    fill=GRIS_CLARO)
shp(s, MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(1.7), Inches(5.85), Inches(0.6), fill=AZUL)
add_text(s, Inches(0.9), Inches(1.7), Inches(5.6), Inches(0.6),
         "PSOE / Gobierno", 17, BLANCO, bold=True, anchor=MSO_ANCHOR.MIDDLE)
bullets(s, [
    "Mantienen su respaldo a Zapatero.",
    "Reconocen un auto “serio” y con indicios, pero esperan pruebas.",
    "Expresan “orgullo” por su figura.",
    "Evitan hablar abiertamente de ‘lawfare’.",
], x=Inches(0.95), y=Inches(2.5), w=Inches(5.4), size=14, gap=8)
shp(s, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.75), Inches(1.7), Inches(5.85), Inches(5.0),
    fill=GRIS_CLARO)
shp(s, MSO_SHAPE.RECTANGLE, Inches(6.75), Inches(1.7), Inches(5.85), Inches(0.6), fill=ROJO)
add_text(s, Inches(6.95), Inches(1.7), Inches(5.6), Inches(0.6),
         "Oposición (PP y Vox)", 17, BLANCO, bold=True, anchor=MSO_ANCHOR.MIDDLE)
bullets(s, [
    "Feijóo (PP) reclama responsabilidades; dice que “no actuó solo”.",
    "Carga contra quienes le apoyan públicamente.",
    "Vox pide elecciones anticipadas y plantea moción de censura.",
    "El PP, de momento, descarta la moción.",
], x=Inches(7.0), y=Inches(2.5), w=Inches(5.4), size=14, gap=8)

# ============ SLIDE 9: CONTEXTO ============
s = content_slide("Contexto", "PARA ENTENDERLO")
bullets(s, [
    "La causa llega en plena presión judicial sobre el entorno del Gobierno.",
    "Begoña Gómez, esposa de Pedro Sánchez, está investigada desde 2024 (juez Peinado).",
    "El Gobierno enmarca parte de estas causas en la batalla política; la oposición las llama corrupción.",
    "La declaración del 2 de junio será el siguiente gran hito procesal.",
    "Imputación no es condena: es investigación, con presunción de inocencia.",
], y=Inches(1.7), size=16, gap=12)
ico_cadena(s, RX, Inches(4.3))

# ============ SLIDE 10: FUENTES ============
s = content_slide("Fuentes", "REFERENCIAS")
bullets(s, [
    "Infobae – “Última hora de la imputación de Zapatero” (20 may 2026).",
    "elDiario.es – “Zapatero, imputado por organización criminal…” (19 may 2026).",
    "Libertad Digital – “Zapatero, imputado… caso Plus Ultra” (19 may 2026).",
    "Telecinco – “El PSOE mantiene su respaldo a Zapatero” (19 may 2026).",
    "Actualidad.es – “Feijóo reclama responsabilidades…” (23 may 2026).",
    "La Vanguardia – “Los casos de corrupción que salpican al Gobierno” (22 may 2026).",
], y=Inches(1.7), size=15, gap=10, w=Inches(8.6))
ico_docs(s, RX, Inches(4.2))
add_text(s, Inches(0.7), Inches(6.75), Inches(12), Inches(0.6),
         "Documento informativo a partir de fuentes públicas. Datos sujetos a la evolución del proceso judicial.",
         11, RGBColor(0x88,0x88,0x88))

out = "Imputacion_Zapatero_Caso_Plus_Ultra.pptx"
prs.save(out)
print("Guardado:", out, "| Slides:", len(prs.slides._sldIdLst))
