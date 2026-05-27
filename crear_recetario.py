#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ── Márgenes ──────────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin   = Cm(2.5)
    section.right_margin  = Cm(2.5)

# ── Paleta de colores ─────────────────────────────────────────────────────────
VERDE_OSCURO  = RGBColor(0x3B, 0x6B, 0x4A)   # #3B6B4A
VERDE_CLARO   = RGBColor(0x7F, 0xAB, 0x7A)   # #7FAB7A
TERRACOTA     = RGBColor(0xC0, 0x6A, 0x3C)   # #C06A3C  (otoño)
CREMA         = RGBColor(0xFD, 0xF6, 0xEC)   # #FDF6EC
GRIS_TEXTO    = RGBColor(0x3A, 0x3A, 0x3A)   # #3A3A3A
AMARILLO_SUAVE= RGBColor(0xF5, 0xC5, 0x78)   # #F5C578

def set_font(run, name="Calibri", size=11, bold=False, italic=False, color=None):
    run.font.name  = name
    run.font.size  = Pt(size)
    run.bold       = bold
    run.italic     = italic
    if color:
        run.font.color.rgb = color

def add_heading(doc, text, level=1, color=VERDE_OSCURO, size=18, center=False):
    p = doc.add_paragraph()
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_font(run, size=size, bold=True, color=color)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after  = Pt(6)
    return p

def add_subheading(doc, text, color=TERRACOTA, size=13):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_font(run, size=size, bold=True, color=color)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(3)
    return p

def add_body(doc, text, indent=False, italic=False, size=10.5, color=GRIS_TEXTO):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_font(run, size=size, italic=italic, color=color)
    if indent:
        p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(3)
    return p

def add_bullet(doc, text, size=10.5):
    p = doc.add_paragraph(style='List Bullet')
    run = p.add_run(text)
    set_font(run, size=size, color=GRIS_TEXTO)
    p.paragraph_format.space_after = Pt(2)
    return p

def add_link_text(doc, text, url, prefix="", size=10):
    p = doc.add_paragraph()
    if prefix:
        r0 = p.add_run(prefix)
        set_font(r0, size=size, color=GRIS_TEXTO)
    r = p.add_run(text)
    set_font(r, size=size, color=RGBColor(0x1A, 0x73, 0xE8), italic=True)
    r2 = p.add_run(f"  ({url})")
    set_font(r2, size=9, color=RGBColor(0x80, 0x80, 0x80))
    p.paragraph_format.space_after = Pt(2)
    return p

def shade_paragraph(p, hex_color):
    """Fondo de color en un párrafo."""
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    pPr.append(shd)

def add_meal_block(doc, emoji, meal_name, recipe_name, ingredients, steps, tip=None, link_label=None, link_url=None):
    """Bloque completo de una comida."""
    # Encabezado de comida
    p = doc.add_paragraph()
    run = p.add_run(f"{emoji}  {meal_name}: {recipe_name}")
    set_font(run, size=12, bold=True, color=VERDE_OSCURO)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(4)

    # Ingredientes
    p_ing = doc.add_paragraph()
    r_ing = p_ing.add_run("Ingredientes:")
    set_font(r_ing, size=10.5, bold=True, color=TERRACOTA)
    p_ing.paragraph_format.space_after = Pt(2)

    for ing in ingredients:
        add_bullet(doc, ing)

    # Preparación
    p_prep = doc.add_paragraph()
    r_prep = p_prep.add_run("Preparación:")
    set_font(r_prep, size=10.5, bold=True, color=TERRACOTA)
    p_prep.paragraph_format.space_after = Pt(2)

    for i, step in enumerate(steps, 1):
        p_s = doc.add_paragraph()
        r_s = p_s.add_run(f"{i}. {step}")
        set_font(r_s, size=10.5, color=GRIS_TEXTO)
        p_s.paragraph_format.left_indent = Cm(0.8)
        p_s.paragraph_format.space_after = Pt(2)

    if tip:
        p_tip = doc.add_paragraph()
        r_tip = p_tip.add_run(f"💡 Consejo TCM: {tip}")
        set_font(r_tip, size=10, italic=True, color=VERDE_CLARO)
        p_tip.paragraph_format.left_indent = Cm(0.8)

    if link_label and link_url:
        add_link_text(doc, f"▶ Ver receta/video: {link_label}", link_url, size=9.5)

    doc.add_paragraph()  # espacio

# ══════════════════════════════════════════════════════════════════════════════
# PORTADA
# ══════════════════════════════════════════════════════════════════════════════
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("🍂  PLAN SEMANAL DE ALIMENTACIÓN")
set_font(run, size=26, bold=True, color=VERDE_OSCURO)
p.paragraph_format.space_before = Pt(30)

p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
run2 = p2.add_run("Medicina China Tradicional · Otoño · Regulación del Calor Interno")
set_font(run2, size=14, italic=True, color=TERRACOTA)

doc.add_paragraph()

p3 = doc.add_paragraph()
p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
run3 = p3.add_run("Paciente: Sebastián Tants")
set_font(run3, size=15, bold=True, color=GRIS_TEXTO)

doc.add_paragraph()

p4 = doc.add_paragraph()
p4.alignment = WD_ALIGN_PARAGRAPH.CENTER
run4 = p4.add_run("Elaborado por:")
set_font(run4, size=11, color=GRIS_TEXTO)

p5 = doc.add_paragraph()
p5.alignment = WD_ALIGN_PARAGRAPH.CENTER
run5 = p5.add_run("DANIELA GALVIS")
set_font(run5, size=16, bold=True, color=VERDE_OSCURO)

p6 = doc.add_paragraph()
p6.alignment = WD_ALIGN_PARAGRAPH.CENTER
run6 = p6.add_run("Médica China · Psicóloga · Máster en Neurociencias y Sistema Endocrino")
set_font(run6, size=11, italic=True, color=VERDE_CLARO)

doc.add_paragraph()

p7 = doc.add_paragraph()
p7.alignment = WD_ALIGN_PARAGRAPH.CENTER
run7 = p7.add_run("🌐 darikuhealth.com  |  📸 @dariku.health  |  📅 Mayo 2026")
set_font(run7, size=10, color=GRIS_TEXTO)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# INTRODUCCIÓN
# ══════════════════════════════════════════════════════════════════════════════
add_heading(doc, "¿Por qué este plan alimentario?", size=16)

add_body(doc, (
    "Este plan de una semana fue diseñado especialmente para Sebastián Tants, "
    "siguiendo los principios de la Medicina China Tradicional (MCT) adaptados a la estación de "
    "Otoño. El objetivo central es regular y reducir el Calor Interno en el organismo — "
    "condición que en MCT se asocia con inflamación sistémica, desequilibrio del elemento "
    "Fuego/Metal y alteración en los patrones de energía del Pulmón y el Intestino Grueso."
))

add_body(doc, (
    "Desde una perspectiva integrativa, este exceso de calor también puede relacionarse con "
    "la activación de rutas inflamatorias a nivel génico (como NF-κB, TNF-α e IL-6), "
    "lo cual en MCT llamamos 'exceso de Yang' o 'fuego en los órganos'. La alimentación "
    "de otoño con alimentos frescos, blancos y neutros ayuda a enfriar, hidratar y drenar "
    "ese exceso."
))

add_subheading(doc, "Principios guía de este plan:", size=12)
bullets_intro = [
    "✅ Alimentos de naturaleza FRESCA o NEUTRA (evitar picantes, fritos y carnes rojas)",
    "✅ Cocción suave: vapor, hervido, estofado a fuego lento",
    "✅ Proteína liviana: pollo blanco, pescado, legumbres",
    "✅ Verduras de temporada otoñal: calabaza, zanahoria, remolacha, puerro",
    "✅ Algas como kombu y wakame: desintoxicantes y mineralizantes",
    "✅ Semillas activadas: chía, sésamo negro, girasol",
    "✅ Infusiones: menta, manzanilla, jengibre suave con limón",
    "⛔ Evitar: alcohol, lácteos en exceso, azúcar refinada, fritos, café en exceso",
]
for b in bullets_intro:
    add_bullet(doc, b)

doc.add_paragraph()
add_body(doc, (
    "🔗 Todas las recetas base pertenecen al recetario de Daniela Galvis. "
    "Podés ver las recetas en video y paso a paso en:"
), size=10)
add_link_text(doc, "darikuhealth.com/recetas", "https://darikuhealth.com/recetas", size=10)
add_link_text(doc, "@dariku.health en Instagram", "https://www.instagram.com/dariku.health/", size=10)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# ESTRUCTURA DEL PLAN
# ══════════════════════════════════════════════════════════════════════════════
add_heading(doc, "Estructura Diaria del Plan", size=16)
add_body(doc, "Cada día sigue el siguiente esquema de 4 momentos de alimentación:")
estructura = [
    ("🌅 Desayuno (7:00 – 9:00 hs)", "El Estómago y el Bazo están en su pico energético. Momento ideal para alimentos calientes y nutritivos."),
    ("🍏 Snack media mañana (10:30 – 11:30 hs)", "Hidratación y alimento liviano para sostener la energía del Pulmón."),
    ("☀️ Almuerzo (12:00 – 14:00 hs)", "El Corazón/Intestino Delgado están activos. La comida más completa y nutritiva del día."),
    ("🌙 Cena (18:30 – 20:00 hs)", "El Riñón y el Pericardio toman el relevo. Cena liviana, caliente y fácil de digerir."),
]
for titulo, desc in estructura:
    p = doc.add_paragraph()
    r1 = p.add_run(f"{titulo}:  ")
    set_font(r1, bold=True, color=VERDE_OSCURO, size=11)
    r2 = p.add_run(desc)
    set_font(r2, size=10.5, color=GRIS_TEXTO, italic=True)
    p.paragraph_format.space_after = Pt(5)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# SEMANA DE RECETAS
# ══════════════════════════════════════════════════════════════════════════════

dias = [
    {
        "dia": "DÍA 1 — LUNES",
        "tema": "🌾 Inicio suave · Reconectar con el ritmo interno",
        "comidas": [
            {
                "emoji": "🌅", "meal": "Desayuno", "recipe": "Porridge de Avena con Manzana y Canela",
                "ingredients": [
                    "½ taza de avena activada (remojada 8 hs)",
                    "1 taza de agua o leche de coco casera",
                    "1 manzana rallada con cáscara (naturaleza fresca, beneficia el Pulmón)",
                    "4 cdas de coco rallado",
                    "1 cdita de canela molida",
                    "1 cdita de semillas de chía activadas",
                    "Endulzante: stevia o miel cruda (poca cantidad)",
                ],
                "steps": [
                    "Colocar la avena y el agua/leche de coco en una olla pequeña a fuego medio.",
                    "Cocinar revolviendo suavemente durante 5-7 minutos hasta que espese.",
                    "Agregar la manzana rallada y la canela, integrar bien.",
                    "Servir en un bol y decorar con coco rallado y las semillas de chía.",
                    "Consumir tibio o a temperatura ambiente, nunca frío.",
                ],
                "tip": "La manzana cocina el calor interno; la avena fortalece el Bazo-Estómago.",
                "link_label": "Receta Oatmeal/Porridge – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "🍏", "meal": "Snack", "recipe": "Zumo de Apio y Pera",
                "ingredients": [
                    "1 pera madura (naturaleza fresca, lubrica el Pulmón)",
                    "1 tallo de apio con hojas (drena calor, depurativo)",
                    "1 taza de agua a temperatura ambiente",
                    "Jugo de ½ limón (opcional)",
                ],
                "steps": [
                    "Lavar bien el apio y la pera.",
                    "Procesar todo en licuadora o extractor.",
                    "Beber de inmediato a temperatura ambiente (nunca con hielo).",
                ],
                "tip": "La pera es el alimento rey del Otoño en MCT: hidrata, enfría y beneficia el Pulmón.",
                "link_label": "Ver receta en darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "☀️", "meal": "Almuerzo", "recipe": "Guiso de Lentejas con Algas Kombu",
                "ingredients": [
                    "1 taza de lentejas (remojadas 12 hs con trozo de alga kombu)",
                    "1 tira de alga kombu (5 cm) — mejora digestibilidad y mineraliza",
                    "1 cebolla mediana picada",
                    "1 zanahoria en cubos",
                    "1 tallo de apio picado",
                    "Perejil fresco al gusto",
                    "Aceite de oliva (2 cdas)",
                    "Sal marina, cúrcuma (1 cdita), laurel",
                    "Agua filtrada c/n",
                ],
                "steps": [
                    "Descartar el agua de remojo de las lentejas. Reservar el kombu.",
                    "En una olla, calentar aceite y rehogar cebolla y apio a fuego medio-bajo.",
                    "Agregar zanahoria, revolver 3 minutos.",
                    "Sumar las lentejas, el kombu, la cúrcuma y el laurel. Cubrir con agua.",
                    "Cocinar a fuego bajo 25-30 min hasta que las lentejas estén tiernas.",
                    "Retirar el kombu, condimentar con sal marina y servir con perejil fresco.",
                ],
                "tip": "El alga kombu activa enzimas que reducen el efecto flatulento de las legumbres y aporta minerales esenciales para calmar el fuego interno.",
                "link_label": "Ver receta Guiso de Lentejas – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "🌙", "meal": "Cena", "recipe": "Caldo de Pollo con Jengibre y Verduras",
                "ingredients": [
                    "200 g de pechuga de pollo (sin piel, en trozos)",
                    "1 trozo de jengibre fresco (2 cm) — calentar sin exceso, mover el Chi",
                    "1 zanahoria en rodajas",
                    "1 rama de apio",
                    "½ puerro",
                    "1 hoja de laurel",
                    "Sal marina, cúrcuma y pimienta blanca (no negra)",
                    "1,5 L de agua filtrada",
                    "Perejil o cilantro fresco al servir",
                ],
                "steps": [
                    "Colocar el pollo y todas las verduras en una olla con agua fría.",
                    "Llevar a hervor, luego bajar el fuego y cocinar a fuego muy suave 40 min.",
                    "Retirar la espuma que sube con una cuchara.",
                    "Condimentar y servir solo el caldo con los trozos de pollo y verduras.",
                    "Acompañar con un trozo pequeño de pan de centeno si se desea.",
                ],
                "tip": "El caldo de pollo nutre el Yin, repone fluidos y es el alimento más reconfortante para el Riñón en el Otoño.",
                "link_label": "@dariku.health en Instagram",
                "link_url": "https://www.instagram.com/dariku.health/",
            },
        ]
    },
    {
        "dia": "DÍA 2 — MARTES",
        "tema": "🎑 Nutrir el Pulmón · Alimentos blancos y frescos",
        "comidas": [
            {
                "emoji": "🌅", "meal": "Desayuno", "recipe": "Tostada de Calabaza con Huevo",
                "ingredients": [
                    "1 taza de puré de calabaza (cocida al vapor)",
                    "1 huevo de campo",
                    "½ cebolla pequeña",
                    "1 taza de harina de trigo sarraceno (alforfón)",
                    "1 cdita de polvo de hornear",
                    "Sal marina, orégano, semillas de sésamo",
                    "Aceite de oliva (1 cda)",
                ],
                "steps": [
                    "Mezclar el puré de calabaza, huevo, cebolla picada fina y harina hasta obtener una masa.",
                    "Agregar polvo de hornear, sal y orégano.",
                    "Formar pequeñas tostadas/croquetas y cocinar en sartén con poco aceite de oliva a fuego medio.",
                    "Dorar 4 min de cada lado hasta que estén firmes.",
                    "Servir con semillas de sésamo negro por encima.",
                ],
                "tip": "La calabaza fortalece el Bazo-Estómago, combate la humedad y aporta beta-carotenos que regulan la inflamación.",
                "link_label": "Ver receta Tostada de Calabaza – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "🍏", "meal": "Snack", "recipe": "Hummus de Garbanzo con Espárragos al Vapor",
                "ingredients": [
                    "1 taza de garbanzos activados y cocidos",
                    "1 cda de tahini (pasta de sésamo)",
                    "Jugo de 1 limón",
                    "1 diente de ajo crudo",
                    "1 cdita de cúrcuma",
                    "Aceite de oliva, sal marina",
                    "Espárragos frescos (6-8 unidades)",
                ],
                "steps": [
                    "Procesar los garbanzos con tahini, limón, ajo, cúrcuma y aceite hasta obtener una crema suave.",
                    "Lavar los espárragos y cocinarlos al vapor 5-7 minutos (deben quedar al dente).",
                    "Servir el hummus como dip acompañado de los espárragos.",
                ],
                "tip": "Los espárragos drenan el calor por la orina y son aliados del Riñón.",
                "link_label": "Ver receta Hummus + Espárragos – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "☀️", "meal": "Almuerzo", "recipe": "Filete de Pescado al Vapor con Arroz Integral y Brócoli",
                "ingredients": [
                    "200 g de filete de merluza, lenguado o brótola (naturaleza fresca/neutra)",
                    "1 taza de arroz integral (cocido)",
                    "1 taza de brócoli en floretes",
                    "1 trozo de jengibre fresco rallado",
                    "Salsa: jugo de limón + aceite de oliva + sal marina + cúrcuma",
                    "Cebolla de verdeo al servir",
                ],
                "steps": [
                    "Marinar el pescado 10 min con jengibre rallado, limón y sal marina.",
                    "Colocar en vaporera sobre agua hirviendo junto al brócoli, 8-10 min.",
                    "Cocinar el arroz integral según instrucciones (al menos 30 min con 2:1 agua).",
                    "Servir el pescado sobre el arroz, acompañado del brócoli y un hilo de aceite de oliva.",
                ],
                "tip": "El pescado de agua fría calma el calor interno y aporta omega-3, antiinflamatorio a nivel génico (regula NF-κB).",
                "link_label": "@dariku.health – Instagram Recetas de Pescado",
                "link_url": "https://www.instagram.com/dariku.health/",
            },
            {
                "emoji": "🌙", "meal": "Cena", "recipe": "Sopa Rápida de Verduras de Temporada",
                "ingredients": [
                    "1 calabaza pequeña en cubos",
                    "1 zanahoria en rodajas",
                    "½ cebolla",
                    "1 diente de ajo",
                    "Puñado de espinaca fresca",
                    "Sal marina, cúrcuma, laurel",
                    "Aceite de oliva (1 cda)",
                    "1 L de agua o caldo casero",
                ],
                "steps": [
                    "Rehogar cebolla y ajo en aceite de oliva a fuego bajo 3 min.",
                    "Agregar la calabaza y zanahoria, revolver 2 min.",
                    "Cubrir con agua/caldo, agregar laurel y cúrcuma.",
                    "Cocinar 20 min hasta que las verduras estén tiernas.",
                    "Agregar la espinaca al final (2 min). Servir caliente.",
                ],
                "tip": "Cena ligera y caliente: favorece el descanso del Hígado y el descenso del Yang.",
                "link_label": "Ver receta Sopa Rápida – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
        ]
    },
    {
        "dia": "DÍA 3 — MIÉRCOLES",
        "tema": "💧 Hidratar y Depurar · Apoyar el Riñón y el Hígado",
        "comidas": [
            {
                "emoji": "🌅", "meal": "Desayuno", "recipe": "Batido de Espirulina con Leche de Coco y Banana",
                "ingredients": [
                    "1 banana madura",
                    "1 cdita de espirulina en polvo (depurativa, alcalinizante)",
                    "1 taza de leche de coco casera (4 cdas coco rallado + agua procesados)",
                    "1 cda de semillas de chía activadas",
                    "1 cdita de canela",
                    "Opcional: 1 cdita de maca (adaptógeno)",
                ],
                "steps": [
                    "Procesar todos los ingredientes en licuadora hasta obtener una mezcla homogénea.",
                    "Servir a temperatura ambiente o ligeramente tibio (nunca con hielo).",
                    "Espolvorear canela por encima.",
                ],
                "tip": "La espirulina es uno de los alimentos más antiinflamatorios: reduce IL-6 y apoya la detoxificación hepática.",
                "link_label": "Ver receta Muffins y Batido con Espirulina – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "🍏", "meal": "Snack", "recipe": "Kale Chips con Hummus de Arvejas",
                "ingredients": [
                    "1 manojo de kale orgánico",
                    "1 cda de aceite de oliva",
                    "Sal marina y orégano",
                    "HUMMUS: 1 taza de arvejas cocidas, aceite de oliva, sal, orégano, masala, ajo crudo",
                ],
                "steps": [
                    "Precalentar horno a 170°C.",
                    "Separar las hojas de kale del tallo, mezclar con aceite, sal y orégano.",
                    "Disponer en placa y hornear 10-15 min vigilando que no se quemen.",
                    "HUMMUS: Procesar arvejas con el resto de los ingredientes hasta obtener una crema.",
                    "Servir los chips con el hummus.",
                ],
                "tip": "El kale es amargo y refrescante: drena el calor del Hígado. Excelente snack de otoño.",
                "link_label": "Ver receta Kale Chips – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "☀️", "meal": "Almuerzo", "recipe": "Pollo al Horno con Calabaza y Zanahoria",
                "ingredients": [
                    "2 muslos o pechugas de pollo sin piel (pollo blanco, crianza libre si es posible)",
                    "½ calabaza en cubos grandes",
                    "2 zanahorias en bastones",
                    "1 puerro en rodajas",
                    "Ajo, romero, aceite de oliva (2 cdas)",
                    "Sal marina, cúrcuma, pimienta blanca",
                    "Jugo de ½ limón",
                ],
                "steps": [
                    "Marinar el pollo con ajo, limón, aceite de oliva, cúrcuma y sal por 30 min.",
                    "Disponer en fuente para horno el pollo con las verduras alrededor.",
                    "Hornear a 180°C durante 35-40 min, dando vuelta a mitad de cocción.",
                    "Servir con perejil fresco picado por encima.",
                ],
                "tip": "El pollo blanco nutre el Qi del Pulmón sin generar exceso de calor, especialmente cocinado al horno sin piel.",
                "link_label": "@dariku.health en Instagram",
                "link_url": "https://www.instagram.com/dariku.health/",
            },
            {
                "emoji": "🌙", "meal": "Cena", "recipe": "Guiso de Porotos Blancos con Kombu y Vegetales",
                "ingredients": [
                    "1 taza de porotos blancos activados (remojados 12 hs)",
                    "1 tira de alga kombu (5 cm)",
                    "½ calabaza en cubos",
                    "1 zanahoria",
                    "1 rama de apio",
                    "Cebollita de verdeo",
                    "Aceite de oliva, sal marina, laurel, cúrcuma",
                ],
                "steps": [
                    "Descartar el agua de remojo. Cocinar los porotos con kombu en agua fresca 40 min o hasta tiernos.",
                    "En otra olla, rehogar verduras con aceite a fuego bajo.",
                    "Sumar los porotos escurridos, el caldo de cocción, cúrcuma y laurel.",
                    "Cocinar 15 min más. Ajustar sal y servir caliente.",
                ],
                "tip": "Los porotos blancos corresponden al elemento Metal/Pulmón: ideales para otoño y para personas con calor en el cuerpo.",
                "link_label": "Ver receta Guiso de Porotos Blancos – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
        ]
    },
    {
        "dia": "DÍA 4 — JUEVES",
        "tema": "🌿 Depuración profunda · Lentejas y semillas",
        "comidas": [
            {
                "emoji": "🌅", "meal": "Desayuno", "recipe": "Budín de Quinoa con Frutos Rojos",
                "ingredients": [
                    "1 taza de quinoa roja activada (remojada)",
                    "3 bananas maduras pisadas",
                    "1 cda de canela",
                    "2 cdas de chía activada",
                    "1 cdita de extracto de vainilla",
                    "Puñado de arándanos o frutillas frescas",
                    "2 cdas de coco rallado",
                ],
                "steps": [
                    "Cocinar la quinoa: 1 taza quinoa + 2 tazas agua, 15 min a fuego bajo.",
                    "Mezclar con banana pisada, chía, canela y vainilla.",
                    "Colocar en molde aceitado y hornear 30 min a 175°C.",
                    "Servir con los frutos rojos encima y coco rallado.",
                ],
                "tip": "La quinoa es un pseudocereal completo que regula el azúcar en sangre y nutre el Riñón. Los frutos rojos son astringentes: benefician al Pulmón.",
                "link_label": "Ver receta Budín de Quinoa – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "🍏", "meal": "Snack", "recipe": "Mousse de Chía con Cacao",
                "ingredients": [
                    "2 cdas de chía activada (remojada en ½ taza agua o leche de coco)",
                    "2 cdas de cacao puro en polvo",
                    "2 cdas de algarroba tostada",
                    "2 cdas de leche de coco en polvo o casera",
                    "Endulzante: stevia o dátiles (opcional)",
                    "Canela y vainilla a gusto",
                ],
                "steps": [
                    "Remojar la chía en el líquido al menos 30 min hasta que gelifique.",
                    "Mezclar con cacao, algarroba, leche de coco y endulzante.",
                    "Servir en vasito con canela por encima.",
                ],
                "tip": "El cacao puro (sin azúcar) es ligeramente amargo: drena el calor del Corazón y aporta magnesio relajante.",
                "link_label": "Ver receta Mousse de Chía – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "☀️", "meal": "Almuerzo", "recipe": "Guiso de Lentejas Rojas con Jengibre y Limón",
                "ingredients": [
                    "1 taza de lentejas rojas (se cocinan sin remojar previo)",
                    "1 trozo de jengibre fresco rallado (1 cm)",
                    "Jugo de 1 limón",
                    "1 cebolla, 2 dientes de ajo",
                    "1 cdita de cúrcuma + 1 cdita de comino",
                    "Aceite de oliva, sal marina",
                    "Espinaca fresca (puñado grande)",
                    "Caldo o agua (700 ml)",
                ],
                "steps": [
                    "Rehogar cebolla y ajo en aceite a fuego medio-bajo.",
                    "Agregar jengibre, cúrcuma y comino, revolver 1 min.",
                    "Sumar las lentejas rojas y cubrir con caldo. Cocinar 20 min.",
                    "Agregar espinaca los últimos 3 min. Finalizar con jugo de limón.",
                    "Servir con perejil fresco. Se puede acompañar de arroz integral.",
                ],
                "tip": "Las lentejas rojas son neutras-frescas: perfectas para calor interno. El limón moviliza el Chi del Hígado y es alcalinizante.",
                "link_label": "Ver receta Guiso de Lentejas – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "🌙", "meal": "Cena", "recipe": "Caldo de Hongos con Noodles y Kale",
                "ingredients": [
                    "2 cdas de aceite de oliva",
                    "1 cebolla mediana",
                    "4 dientes de ajo",
                    "3 zanahorias medianas",
                    "200 g de hongos (shiitake, portobello o champiñones)",
                    "100 g de noodles de arroz o soba",
                    "Hojas de kale (puñado generoso)",
                    "Salsa tamari o miso (1 cda — sin gluten)",
                    "Sal marina, pimienta blanca, jengibre rallado",
                    "1,5 L agua filtrada",
                ],
                "steps": [
                    "Rehogar cebolla y ajo en aceite a fuego medio.",
                    "Agregar las zanahorias y los hongos, saltear 5 min.",
                    "Cubrir con agua, agregar jengibre y tamari. Cocinar 20 min.",
                    "Incorporar los noodles según tiempo de cocción del paquete.",
                    "Agregar el kale los últimos 3 min. Servir caliente.",
                ],
                "tip": "El shiitake activa la inmunidad (beta-glucanos) y drena el exceso de humedad. El miso aporta probióticos que regulan la microbiota.",
                "link_label": "Ver receta Caldo de Hongos – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
        ]
    },
    {
        "dia": "DÍA 5 — VIERNES",
        "tema": "🐟 Proteína marina · Omega-3 y enfriamiento",
        "comidas": [
            {
                "emoji": "🌅", "meal": "Desayuno", "recipe": "Muffins de Banana y Zanahoria con Infusión de Limón",
                "ingredients": [
                    "2 bananas maduras pisadas",
                    "1 taza de harina de avena o sarraceno",
                    "1 huevo de campo",
                    "2 cdas de ghee o aceite de coco",
                    "1 zanahoria rallada",
                    "1 cdita de canela + 1 cdita de cúrcuma",
                    "1 cdita de polvo de hornear",
                    "INFUSIÓN: 3 limones + 1 cdita de menta + 1 cdita de manzanilla",
                ],
                "steps": [
                    "Mezclar banana, huevo, ghee, zanahoria rallada y harina hasta integrar.",
                    "Agregar canela, cúrcuma y polvo de hornear.",
                    "Volcar en moldes de muffins y hornear 20-25 min a 175°C.",
                    "INFUSIÓN: Hervir agua, apagar el fuego y agregar limón, menta y manzanilla. Infusionar 5 min.",
                    "Beber la infusión tibia junto a los muffins.",
                ],
                "tip": "La menta enfría el Hígado y el calor de la cabeza. La manzanilla calma el sistema nervioso y facilita la digestión.",
                "link_label": "Ver receta Muffins de Banana y Zanahoria – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "🍏", "meal": "Snack", "recipe": "Dip de Porotos Mung con Crackers sin Gluten",
                "ingredients": [
                    "1 taza de porotos mung remojados y cocidos (naturaleza fresca: excelente anti-calor)",
                    "1 tira kombu",
                    "Hierbas: orégano, salvia, ajo crudo",
                    "Sal marina, aceite de oliva",
                    "CRACKERS: 2 cdas harina de garbanzos + ¾ taza agua + sal + albahaca con ajo y aceite",
                ],
                "steps": [
                    "Procesar los porotos mung con las hierbas y aceite hasta obtener una crema.",
                    "CRACKERS: Mezclar harina, agua y condimentos hasta pasta suave. Hornear en placa fina a 180°C, 20 min.",
                    "Servir el dip con los crackers.",
                ],
                "tip": "Los porotos mung son el alimento más refrescante de la MCT: reducen el calor interno y desintoxican el Hígado.",
                "link_label": "Ver receta Dip de Porotos Mung y Crackers – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "☀️", "meal": "Almuerzo", "recipe": "Salmón / Merluza con Ensalada Tibia de Rúcula y Remolacha",
                "ingredients": [
                    "200 g de salmón rosado o merluza fresca",
                    "1 remolacha mediana (cocida al vapor)",
                    "Puñado generoso de rúcula fresca",
                    "½ pepino en rodajas",
                    "Jugo de 1 limón + aceite de oliva + sal marina",
                    "Semillas de sésamo negro",
                    "Jengibre rallado para el pescado",
                ],
                "steps": [
                    "Cocinar el pescado a la plancha con jengibre, limón y aceite de oliva, 4 min por lado.",
                    "Mezclar rúcula, remolacha en cubos y pepino. Aderezar con limón y aceite.",
                    "Servir el pescado sobre la ensalada, decorar con sésamo negro.",
                ],
                "tip": "La remolacha mueve la sangre y drena el calor del Hígado. El sésamo negro nutre el Yin del Riñón.",
                "link_label": "@dariku.health en Instagram – Recetas de pescado",
                "link_url": "https://www.instagram.com/dariku.health/",
            },
            {
                "emoji": "🌙", "meal": "Cena", "recipe": "Infusión para Flema e Hígado + Ensalada Caliente",
                "ingredients": [
                    "INFUSIÓN: 1 cda de menta + 1 manzana en cubos + jugo de 1 limón + 2 cm de jengibre + 2 vasos de agua",
                    "ENSALADA: Espinaca, zanahoria rallada, pepino, remolacha cocida",
                    "Aderezo: aceite de lino + limón + sal marina",
                ],
                "steps": [
                    "INFUSIÓN: Hervir el agua con el jengibre 5 min. Apagar, agregar menta, manzana y limón. Infusionar 10 min.",
                    "Colar y beber antes de la cena.",
                    "Mezclar todos los ingredientes de la ensalada y aderezar.",
                    "Calentar la ensalada levemente (vuelta en sartén 2 min) para facilitar la digestión nocturna.",
                ],
                "tip": "El aceite de lino es rico en omega-3 ALA: antiinflamatorio génico. Consumir en crudo, nunca cocinar con él.",
                "link_label": "Ver receta Infusión para Flema e Hígado – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
        ]
    },
    {
        "dia": "DÍA 6 — SÁBADO",
        "tema": "🎃 Calabaza y especias suaves · Día de cocina",
        "comidas": [
            {
                "emoji": "🌅", "meal": "Desayuno", "recipe": "Desayuno de Mijo Estilo Polenta con Pera",
                "ingredients": [
                    "½ taza de mijo (cereal alcalino, fácil de digerir)",
                    "1 taza de agua",
                    "1 pera madura picada",
                    "1 puñado de nueces picadas",
                    "1 cdita de canela",
                    "Leche de coco (3 cdas) o leche de arroz",
                    "Endulzante opcional: miel cruda (1 cdita)",
                ],
                "steps": [
                    "Cocinar el mijo con agua a fuego bajo 20 min, revolviendo, hasta que absorba el líquido.",
                    "Agregar la leche de coco y revolver para obtener textura cremosa.",
                    "Servir con pera picada, nueces y canela por encima.",
                ],
                "tip": "El mijo es el cereal del elemento Metal (Pulmón). Ideal para el Otoño: alcalino, sin gluten y muy fácil de digerir.",
                "link_label": "Ver receta Desayuno de Mijo – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "🍏", "meal": "Snack", "recipe": "Crumble de Manzana y Frutos Secos",
                "ingredients": [
                    "2 manzanas peladas en cubos",
                    "½ taza de avena activada",
                    "Puñado de nueces y almendras picadas",
                    "1 cdita de canela + 1 cdita de cardamomo",
                    "1 cda de ghee o aceite de coco",
                    "Endulzante: stevia o panela (poca cantidad)",
                ],
                "steps": [
                    "Colocar las manzanas en fuente para horno con canela y cardamomo.",
                    "Mezclar avena, frutos secos, ghee y endulzante. Disponer encima de las manzanas.",
                    "Hornear 20-25 min a 180°C hasta dorar la cobertura.",
                    "Servir tibio.",
                ],
                "tip": "El cardamomo es carminativo y combina perfectamente con la manzana para mover el Chi del Pulmón en otoño.",
                "link_label": "Ver receta Crumble de Manzana – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "☀️", "meal": "Almuerzo", "recipe": "Filete de Pescado con Puré de Calabaza y Espárragos",
                "ingredients": [
                    "200 g de merluza, brótola o lenguado al vapor",
                    "1 taza de calabaza cocida (para el puré)",
                    "6-8 espárragos al vapor",
                    "1 diente de ajo, jugo de limón",
                    "Aceite de oliva, sal marina, cúrcuma",
                    "Semillas de girasol tostadas (opcional, por encima)",
                ],
                "steps": [
                    "Cocinar el pescado al vapor con ajo y limón, 8-10 min.",
                    "Procesar la calabaza cocida con aceite, sal y cúrcuma hasta obtener un puré suave.",
                    "Cocinar los espárragos al vapor 5 min.",
                    "Servir el puré de base, el pescado encima y los espárragos al costado. Decorar con semillas.",
                ],
                "tip": "El puré de calabaza nutre el Bazo, estabiliza la glucosa y es antiinflamatorio sistémico.",
                "link_label": "@dariku.health en Instagram",
                "link_url": "https://www.instagram.com/dariku.health/",
            },
            {
                "emoji": "🌙", "meal": "Cena", "recipe": "Ensalada Tibia de Lentejas con Vegetales Asados",
                "ingredients": [
                    "1 taza de lentejas verdes o pardinas cocidas",
                    "1 remolacha asada en cubos",
                    "½ calabaza asada en cubos",
                    "Puñado de rúcula o espinaca",
                    "Aderezo: jugo de limón + aceite de oliva + mostaza en grano + sal marina",
                    "Semillas de calabaza tostadas",
                ],
                "steps": [
                    "Asar la remolacha y calabaza en horno 200°C por 25 min.",
                    "Mezclar lentejas tibias con los vegetales asados y la rúcula.",
                    "Aderezar con el mix de limón, aceite y mostaza.",
                    "Terminar con semillas de calabaza por encima.",
                ],
                "tip": "Las semillas de calabaza (pepitas) nutren el Riñón y aportan zinc antiinflamatorio.",
                "link_label": "Ver recetas en darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
        ]
    },
    {
        "dia": "DÍA 7 — DOMINGO",
        "tema": "🌸 Cierre y reconexión · Descanso digestivo",
        "comidas": [
            {
                "emoji": "🌅", "meal": "Desayuno", "recipe": "Panqueque Esponjoso con Frutos Rojos Frescos",
                "ingredients": [
                    "1 taza de harina integral (centeno, sarraceno o avena)",
                    "1 huevo de campo",
                    "½ taza de leche vegetal (coco o arroz)",
                    "1 banana pisada",
                    "1 cdita de polvo de hornear",
                    "Frutos rojos frescos: frutillas, arándanos, frambuesas",
                    "Aceite de coco para la sartén",
                ],
                "steps": [
                    "Mezclar harina, huevo, leche vegetal, banana y polvo de hornear hasta masa homogénea.",
                    "Calentar sartén con aceite de coco a fuego medio.",
                    "Volcar porciones de masa, cocinar 2-3 min por lado.",
                    "Servir con frutos rojos frescos y un hilo de miel cruda opcional.",
                ],
                "tip": "Los frutos rojos son astringentes: fortalecen el Pulmón y el Intestino Grueso, órganos del Otoño.",
                "link_label": "Ver receta Panqueque – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "🍏", "meal": "Snack", "recipe": "Postre Fresco de Frutos Rojos con Coco",
                "ingredients": [
                    "1½ tazas de frutos rojos (frescos o descongelados a temperatura ambiente)",
                    "1 taza de coco rallado",
                    "1 aguacate maduro",
                    "Chocolate negro 70%+ (unos trozos pequeños)",
                    "1 cdita de vainilla",
                ],
                "steps": [
                    "Procesar el aguacate con vainilla hasta obtener una crema suave.",
                    "En un bol o vasito, capas: frutos rojos → crema de aguacate → coco rallado.",
                    "Agregar trozos de chocolate negro por encima.",
                    "Servir inmediatamente.",
                ],
                "tip": "El aguacate nutre el Yin del Hígado y aporta grasas saludables que regulan la expresión génica antiinflamatoria.",
                "link_label": "Ver receta Postre Fresco de Frutos Rojos – darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
            {
                "emoji": "☀️", "meal": "Almuerzo", "recipe": "Pollo con Quinoa y Ensalada Verde",
                "ingredients": [
                    "2 pechugas de pollo (sin piel, tiernas al vapor o hervidads)",
                    "1 taza de quinoa blanca cocida",
                    "Ensalada verde: lechuga, pepino, apio, cebolla de verdeo",
                    "Aderezo: aceite de oliva + vinagre de manzana + limón + sal + hierbas",
                    "Semillas de sésamo negro y girasol",
                    "Aguacate en rodajas (opcional)",
                ],
                "steps": [
                    "Cocinar el pollo al vapor o hervido con sal marina y laurel, 20 min.",
                    "Cocinar la quinoa: 1:2 con agua, 15 min a fuego bajo.",
                    "Armar la ensalada con todas las hojas y verduras. Aderezar.",
                    "Servir el pollo desmenuzado sobre la quinoa acompañada de la ensalada.",
                ],
                "tip": "El vinagre de manzana mueve el Hígado, alcaliniza y mejora la digestión de proteínas.",
                "link_label": "@dariku.health en Instagram",
                "link_url": "https://www.instagram.com/dariku.health/",
            },
            {
                "emoji": "🌙", "meal": "Cena", "recipe": "Sopa Reconfortante de Cierre de Semana",
                "ingredients": [
                    "Resto de verduras de la semana (calabaza, zanahoria, apio, puerro)",
                    "1 puñado de lentejas rojas (se cocinan rápido, sin remojo)",
                    "1 trozo de jengibre, cúrcuma, laurel",
                    "Aceite de oliva, sal marina",
                    "Perejil o cilantro fresco al servir",
                    "INFUSIÓN post-cena: manzanilla + menta + ralladura de limón",
                ],
                "steps": [
                    "Rehogar las verduras en aceite de oliva a fuego bajo 5 min.",
                    "Agregar lentejas, jengibre, cúrcuma, laurel y agua suficiente.",
                    "Cocinar 20 min. Procesar parcialmente para textura cremosa.",
                    "Servir con perejil y una infusión de manzanilla.",
                ],
                "tip": "Cerrar la semana con una cena suave permite al organismo consolidar la depuración. La manzanilla post-cena calma el Shen (mente) para un descanso profundo.",
                "link_label": "Ver recetas en darikuhealth.com",
                "link_url": "https://darikuhealth.com/recetas",
            },
        ]
    },
]

for idx, dia_data in enumerate(dias):
    add_heading(doc, dia_data["dia"], size=17, color=VERDE_OSCURO)

    p_tema = doc.add_paragraph()
    r_tema = p_tema.add_run(dia_data["tema"])
    set_font(r_tema, size=12, italic=True, color=TERRACOTA)
    p_tema.paragraph_format.space_after = Pt(6)

    # Línea separadora visual
    p_sep = doc.add_paragraph("─" * 72)
    p_sep.runs[0].font.color.rgb = VERDE_CLARO
    p_sep.runs[0].font.size = Pt(8)
    p_sep.paragraph_format.space_after = Pt(4)

    for comida in dia_data["comidas"]:
        add_meal_block(
            doc,
            emoji=comida["emoji"],
            meal_name=comida["meal"],
            recipe_name=comida["recipe"],
            ingredients=comida["ingredients"],
            steps=comida["steps"],
            tip=comida.get("tip"),
            link_label=comida.get("link_label"),
            link_url=comida.get("link_url"),
        )

    if idx < len(dias) - 1:
        doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# RECOMENDACIONES GENERALES
# ══════════════════════════════════════════════════════════════════════════════
doc.add_page_break()
add_heading(doc, "Recomendaciones Generales para la Semana", size=16)

add_subheading(doc, "💧 Hidratación")
hidratacion = [
    "Beber 2 L de agua filtrada al día, a temperatura ambiente o tibia.",
    "Evitar el agua fría o con hielo (apaga el fuego digestivo en MCT).",
    "Infusiones recomendadas: manzanilla, menta, jengibre suave con limón, té verde suave.",
    "Evitar: café en exceso (máximo 1 al día, sin azúcar), bebidas gaseosas, alcohol.",
]
for h in hidratacion:
    add_bullet(doc, h)

add_subheading(doc, "🔥 Cocción y Temperatura")
coccion = [
    "Preferir: vapor, hervido, estofado a fuego suave, salteado rápido.",
    "Evitar: frituras, grill muy ahumado, alimentos crudos en exceso (especialmente en cenas).",
    "Templar los alimentos: nada directamente del refrigerador. Consumir a temperatura ambiente o tibio.",
]
for c in coccion:
    add_bullet(doc, c)

add_subheading(doc, "🌿 Activación de Legumbres y Semillas")
activacion = [
    "Remojar siempre legumbres 8-12 hs antes de cocinar (cambia el agua).",
    "Agregar siempre un trozo de alga kombu en la cocción de legumbres.",
    "Las semillas (chía, sésamo, girasol) también se activan: remojar 4-8 hs.",
]
for a in activacion:
    add_bullet(doc, a)

add_subheading(doc, "⚠️ Alimentos a Evitar esta Semana")
evitar = [
    "Carnes rojas, embutidos, lácteos en exceso (especialmente quesos curados).",
    "Azúcar blanca, harinas refinadas, ultraprocesados.",
    "Alcohol, bebidas energéticas.",
    "Comidas muy picantes (ají, pimienta en exceso) o muy especiadas.",
    "Alimentos muy dulces (caramelos, postres industriales).",
]
for e in evitar:
    add_bullet(doc, e)

# ══════════════════════════════════════════════════════════════════════════════
# RECURSOS Y LINKS
# ══════════════════════════════════════════════════════════════════════════════
doc.add_page_break()
add_heading(doc, "Recursos y Videos de Recetas", size=16)

add_body(doc, "Todas las recetas de este plan están basadas en el recetario de Daniela Galvis. "
              "Podés ver los videos y el paso a paso en las siguientes plataformas:")

doc.add_paragraph()
add_subheading(doc, "🌐 Sitio Web Oficial")
add_link_text(doc, "Recetario completo – darikuhealth.com/recetas",
              "https://darikuhealth.com/recetas", size=11)

add_subheading(doc, "📸 Instagram")
add_link_text(doc, "@dariku.health – Recetas, tips y contenido de MCT",
              "https://www.instagram.com/dariku.health/", size=11)

add_subheading(doc, "📅 Consultas Personalizadas")
add_link_text(doc, "Reservar consulta gratuita con Daniela Galvis",
              "https://zcal.co/danielagalvis/30min", size=11)
add_link_text(doc, "WhatsApp: +54 9 11 2409-2213",
              "https://wa.me/5491124092213", size=11)

# ══════════════════════════════════════════════════════════════════════════════
# PIE DE PÁGINA
# ══════════════════════════════════════════════════════════════════════════════
doc.add_paragraph()
p_footer = doc.add_paragraph()
p_footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
r_footer = p_footer.add_run(
    "Este plan alimentario fue elaborado por Daniela Galvis – Médica China y Psicóloga\n"
    "darikuhealth.com  |  @dariku.health\n"
    "Para uso personal de Sebastián Tants · Mayo 2026"
)
set_font(r_footer, size=9, italic=True, color=VERDE_CLARO)

# ── Guardar ───────────────────────────────────────────────────────────────────
output_path = "/home/user/project-rockedcode/Plan_Semanal_Sebastian_Tants.docx"
doc.save(output_path)
print(f"✅ Documento creado: {output_path}")
