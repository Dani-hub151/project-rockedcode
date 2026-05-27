#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document()

# ── Márgenes ──────────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin   = Cm(2.5)
    section.right_margin  = Cm(2.5)

# ── Paleta ────────────────────────────────────────────────────────────────────
VERDE       = RGBColor(0x3B, 0x6B, 0x4A)
VERDE_CLARO = RGBColor(0x7F, 0xAB, 0x7A)
TERRACOTA   = RGBColor(0xC0, 0x6A, 0x3C)
AZUL_MTC    = RGBColor(0x2E, 0x5E, 0x8E)
ROJO_CALOR  = RGBColor(0xB0, 0x30, 0x30)
GRIS        = RGBColor(0x3A, 0x3A, 0x3A)
MORADO      = RGBColor(0x6A, 0x3C, 0x8A)

def sf(run, name="Calibri", size=11, bold=False, italic=False, color=None):
    run.font.name  = name
    run.font.size  = Pt(size)
    run.bold       = bold
    run.italic     = italic
    if color:
        run.font.color.rgb = color

def h1(text, color=VERDE, size=18, center=False):
    p = doc.add_paragraph()
    if center: p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    sf(r, size=size, bold=True, color=color)
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after  = Pt(6)
    return p

def h2(text, color=TERRACOTA, size=13):
    p = doc.add_paragraph()
    r = p.add_run(text)
    sf(r, size=size, bold=True, color=color)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(4)
    return p

def h3(text, color=AZUL_MTC, size=11.5):
    p = doc.add_paragraph()
    r = p.add_run(text)
    sf(r, size=size, bold=True, color=color)
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after  = Pt(3)
    return p

def body(text, size=10.5, indent=False, italic=False, color=GRIS):
    p = doc.add_paragraph()
    r = p.add_run(text)
    sf(r, size=size, italic=italic, color=color)
    if indent: p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(3)
    return p

def bullet(text, size=10.5, color=GRIS):
    p = doc.add_paragraph(style='List Bullet')
    r = p.add_run(text)
    sf(r, size=size, color=color)
    p.paragraph_format.space_after = Pt(2)
    return p

def note(text, color=VERDE_CLARO):
    p = doc.add_paragraph()
    r = p.add_run(f"💡  {text}")
    sf(r, size=10, italic=True, color=color)
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(4)

def warn(text):
    p = doc.add_paragraph()
    r = p.add_run(f"⚠️  {text}")
    sf(r, size=10, italic=True, bold=True, color=ROJO_CALOR)
    p.paragraph_format.space_after = Pt(4)

def sep():
    p = doc.add_paragraph("─" * 80)
    p.runs[0].font.color.rgb = VERDE_CLARO
    p.runs[0].font.size = Pt(7)
    p.paragraph_format.space_after = Pt(4)

def dia_bloque(dia_num, nombre, objetivo, items):
    """Bloque de un día del protocolo."""
    p = doc.add_paragraph()
    r = p.add_run(f"DÍA {dia_num}  |  {nombre}")
    sf(r, size=11.5, bold=True, color=VERDE)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(2)

    p2 = doc.add_paragraph()
    r2 = p2.add_run(f"Objetivo: {objetivo}")
    sf(r2, size=10, italic=True, color=TERRACOTA)
    p2.paragraph_format.space_after = Pt(3)

    for item in items:
        bullet(item)

# ══════════════════════════════════════════════════════════════════════════════
# PORTADA
# ══════════════════════════════════════════════════════════════════════════════
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("PROTOCOLO ANTIPARASITARIO")
sf(r, size=26, bold=True, color=VERDE)
p.paragraph_format.space_before = Pt(20)

p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
r2 = p2.add_run("3 Semanas · Rotación de Agentes · Medicina China Tradicional")
sf(r2, size=14, italic=True, color=TERRACOTA)

doc.add_paragraph()

p3 = doc.add_paragraph()
p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
r3 = p3.add_run("Paciente: Sebastián Tants")
sf(r3, size=16, bold=True, color=GRIS)

p4 = doc.add_paragraph()
p4.alignment = WD_ALIGN_PARAGRAPH.CENTER
r4 = p4.add_run("Diagnóstico energético: Insuficiencia de Yin · Calor Interno · Parasitosis con Prurito")
sf(r4, size=11, italic=True, color=ROJO_CALOR)

doc.add_paragraph()

p5 = doc.add_paragraph()
p5.alignment = WD_ALIGN_PARAGRAPH.CENTER
r5 = p5.add_run("Elaborado por:")
sf(r5, size=10, color=GRIS)

p6 = doc.add_paragraph()
p6.alignment = WD_ALIGN_PARAGRAPH.CENTER
r6 = p6.add_run("DANIELA GALVIS")
sf(r6, size=16, bold=True, color=VERDE)

p7 = doc.add_paragraph()
p7.alignment = WD_ALIGN_PARAGRAPH.CENTER
r7 = p7.add_run("Médica China · Psicóloga · Máster en Neurociencias y Sistema Endocrino")
sf(r7, size=11, italic=True, color=VERDE_CLARO)

doc.add_paragraph()
p8 = doc.add_paragraph()
p8.alignment = WD_ALIGN_PARAGRAPH.CENTER
r8 = p8.add_run("🌐 darikuhealth.com  |  📸 @dariku.health  |  📅 Mayo 2026")
sf(r8, size=10, color=GRIS)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# DIAGNÓSTICO Y FUNDAMENTO CLÍNICO
# ══════════════════════════════════════════════════════════════════════════════
h1("1. DIAGNÓSTICO ENERGÉTICO DE SEBASTIÁN", size=16)
sep()

h2("1.1 Patrón en Medicina China Tradicional (MCT)")
body(
    "El cuadro de Sebastián presenta una combinación compleja que exige un protocolo "
    "antiparasitario cuidadosamente diseñado. Los dos patrones centrales son:"
)

p = doc.add_paragraph()
r = p.add_run("Insuficiencia de Yin (阴虚 – Yīn Xū)  ")
sf(r, bold=True, size=11, color=AZUL_MTC)
r2 = p.add_run("+ Calor Interno (内热 – Nèi Rè)")
sf(r2, bold=True, size=11, color=ROJO_CALOR)

body(
    "La Insuficiencia de Yin implica una reducción de los fluidos corporales nutritivos "
    "(Yin Jing), lo que genera calor vacuo o calor por deficiencia. Este calor vacuo "
    "coexiste con el calor real (Shi Re) generado por la presencia de parásitos, "
    "creando un entorno interno propicio para la inflamación crónica, la sequedad "
    "tisular y los síntomas dermatológicos como el PRURITO."
)

h2("1.2 ¿Por qué el prurito? La dimensión del Viento Interno")
body(
    "En MCT, el picazón (prurito) es causado por VIENTO (风 – Fēng), ya sea externo o "
    "generado internamente. En el caso de Sebastián, los parásitos generan:"
)
bullets_diag = [
    "Calor en la Sangre (血热) → el calor agita la sangre, generando Viento Interno",
    "Toxinas (毒) liberadas por los parásitos → inflaman la piel y el sistema nervioso cutáneo",
    "Deficiencia de Sangre del Hígado → la sangre vacía no puede nutrir la piel → sequedad + prurito",
    "El Viento Interno recorre el cuerpo → el picor 'salta' de lugar (característica del Viento)",
]
for b in bullets_diag:
    bullet(b, color=GRIS)

note(
    "Principio terapéutico clave: Matar parásitos (杀虫) + Refrescar Calor (清热) + "
    "Nutrir Yin (养阴) + Calmar Viento / Detener prurito (熄风止痒) + Reparar Intestino"
)

h2("1.3 Desafío clínico: el dilema del antiparasitario en Yin Xu + Calor")
body(
    "La mayoría de los antiparasitarios convencionales y de herboristería son de naturaleza "
    "CALIENTE y SECANTE (para matar los parásitos). Sin embargo, para Sebastián esto "
    "es un riesgo real: agravar la sequedad del Yin y empeorar el calor vacuo."
)
warn(
    "REGLA FUNDAMENTAL de este protocolo: usar agentes antiparasitarios de naturaleza "
    "NEUTRA o FRESCA siempre que sea posible. Cuando se usen agentes calientes "
    "(como el ajo), dosificarlos con cuidado y siempre acompañarlos de alimentos nutritivos de Yin."
)
body(
    "Este protocolo equilibra el efecto antiparasitario con la protección y nutrición del Yin, "
    "basándose en los principios de Paul Pitchford (Sanando con Alimentos Integrales), "
    "la herbolaria clásica de MCT y la Farmacología Nutricional integrativa."
)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# AGENTES ANTIPARASITARIOS
# ══════════════════════════════════════════════════════════════════════════════
h1("2. AGENTES ANTIPARASITARIOS SELECCIONADOS", size=16)
sep()
body(
    "Los siguientes agentes fueron seleccionados por ser APTOS para Insuficiencia de Yin + "
    "Calor Interno. Se clasifican por temperatura en MCT y mecanismo de acción."
)

agentes = [
    {
        "nombre": "🌱 PEPITAS DE CALABAZA (Nan Gua Zi 南瓜子)",
        "temp": "Naturaleza: NEUTRA / ligeramente FRESCA",
        "sabor": "Sabor: Dulce",
        "organo": "Órganos: Estómago, Intestino Grueso",
        "mecanismo": [
            "Contienen cucurbitacina: paraliza el sistema neuromuscular de los gusanos sin dañar al huésped.",
            "Efectiva contra lombrices (oxiuros), tenias y áscaris.",
            "Pitchford la describe como una de las más seguras para personas con constitución caliente.",
            "Segura para Yin Xu: no calienta, no seca excesivamente.",
        ],
        "protocolo": "250 g crudas y molidas en ayunas + miel de manuka → 2 horas después jugo de ciruelas o papaya verde.",
        "semana": "Semanas 1, 2 y 3 (dosis variable)",
    },
    {
        "nombre": "🌿 SEMILLAS DE PAPAYA (Carica papaya)",
        "temp": "Naturaleza: FRESCA",
        "sabor": "Sabor: Picante, Amargo",
        "organo": "Órganos: Estómago, Intestino",
        "mecanismo": [
            "Contienen papaína (enzima proteolítica) y benzil isotiocianato: digestión de la cutícula de los parásitos.",
            "Efectiva contra nematodos, giardias y amebas.",
            "Naturaleza fresca: ideal para calor interno.",
            "Pitchford: 'el jugo de papaya verde es uno de los antiparasitarios más potentes y seguros'.",
        ],
        "protocolo": "1–2 cdas de semillas frescas trituradas en licuado de papaya verde, en ayunas.",
        "semana": "Semana 2 (rotación A, días 8–10)",
    },
    {
        "nombre": "🌾 AJENJO / ARTEMISIA (Artemisia absinthium)",
        "temp": "Naturaleza: FRÍA · Sabor: Muy Amargo",
        "sabor": "",
        "organo": "Órganos: Hígado, Vesícula Biliar, Intestino",
        "mecanismo": [
            "Contiene absintina y artemisinina: antiparasitario de amplio espectro.",
            "Naturaleza FRÍA: reduce el calor interno, beneficia en Calor Real y Calor Vacuo.",
            "Drena el Calor del Hígado: muy útil para el prurito generado por Viento-Calor de Hígado.",
            "ATENCIÓN: usar en ciclos cortos (máx. 7–10 días seguidos), luego descanso. No usar en embarazo.",
            "En MCT clásica se usa la Artemisia annua (Qing Hao 青蒿) — también fría, antipalúdica y antiparasitaria.",
        ],
        "protocolo": "Infusión: 1 cdita de ajenjo seco en 250 ml agua caliente, 1 taza/día (no superar 2). Ciclos de 7 días.",
        "semana": "Semana 1 (días 5–7) + Semana 2 (días 8–12). Descanso en semana 3.",
    },
    {
        "nombre": "🧄 AJO CRUDO (Allium sativum)",
        "temp": "Naturaleza: CALIENTE · Sabor: Picante",
        "sabor": "",
        "organo": "Órganos: Pulmón, Bazo, Estómago",
        "mecanismo": [
            "Alicina: antibacteriana, antifúngica y antiparasitaria de amplio espectro.",
            "Efectivo contra oxiuros, giardias y hongos que conviven con parásitos.",
            "PRECAUCIÓN para Yin Xu + Calor: naturaleza MUY CALIENTE.",
            "Estrategia: usar en pequeñas dosis (1 diente/día), cocinado o en aceite de oliva.",
            "Pitchford: 'el ajo crudo en exceso puede dañar el Yin del Estómago; preferir fermentado o en aceite'.",
        ],
        "protocolo": "1 diente de ajo crudo macerado en aceite de oliva × 10 min, consumir con alimento (no en ayunas). Días alternos.",
        "semana": "Semana 2 (rotación B, días 13–14). Usar con PRECAUCIÓN.",
    },
    {
        "nombre": "🥥 ACEITE DE COCO VIRGEN EXTRA",
        "temp": "Naturaleza: NEUTRA–ligeramente cálida",
        "sabor": "Sabor: Dulce",
        "organo": "Órganos: Bazo, Intestino Grueso",
        "mecanismo": [
            "Ácido láurico (50% de su composición): destruye la membrana lipídica de parásitos, hongos y bacterias.",
            "Efecto antiparasitario suave pero sostenido: ideal para mantenimiento.",
            "No agrede la mucosa intestinal; al contrario, la nutre.",
            "Neutral para Yin Xu: no agrava la sequedad.",
        ],
        "protocolo": "1–2 cdas en ayunas, disuelto en infusión tibia. Todos los días del protocolo.",
        "semana": "Semanas 1, 2 y 3 (constante).",
    },
    {
        "nombre": "🍍 PIÑA FRESCA / ANANÁ (Ananas comosus)",
        "temp": "Naturaleza: FRESCA · Sabor: Dulce, Ácido",
        "sabor": "",
        "organo": "Órganos: Estómago, Intestino Delgado",
        "mecanismo": [
            "Bromelina: enzima proteolítica que digiere la cutícula proteica de los parásitos.",
            "Naturaleza fresca: beneficia el calor interno y nutre el Yin del Estómago.",
            "Mejora la digestión general y el ambiente intestinal.",
            "Pitchford: 'el jugo de piña fresca en ayunas es antiparasitario suave y tonificante gástrico'.",
        ],
        "protocolo": "100–150 ml de jugo de piña fresca (no pasteurizado) en ayunas, 3 días por semana.",
        "semana": "Semanas 1, 2 y 3 (alternando).",
    },
    {
        "nombre": "🥕 ZANAHORIA CRUDA",
        "temp": "Naturaleza: NEUTRA · Sabor: Dulce",
        "sabor": "",
        "organo": "Órganos: Pulmón, Bazo",
        "mecanismo": [
            "Beta-carotenos y fibra insoluble: crean un ambiente hostil para las larvas.",
            "Pitchford: 'la zanahoria cruda rallada consumida en ayunas es uno de los antiparasitarios más seguros y tradicionales para niños y adultos con constitución débil'.",
            "Muy segura para Yin Xu: nutritiva y refrescante.",
        ],
        "protocolo": "1 zanahoria cruda rallada en ayunas (antes del desayuno), con jugo de limón y aceite de lino.",
        "semana": "Todos los días durante las 3 semanas.",
    },
    {
        "nombre": "🌱 KU SHEN (苦参 – Sophora flavescens)",
        "temp": "Naturaleza: FRÍA · Sabor: Muy Amargo",
        "sabor": "",
        "organo": "Órganos: Corazón, Hígado, Estómago, Intestino Grueso, Vejiga",
        "mecanismo": [
            "Uno de los antiparasitarios MÁS IMPORTANTES de la MCT clásica para casos de CALOR + PRURITO.",
            "Matrinoside y oxymatrine: acción antiparasitaria, antibacteriana y antiinflamatoria.",
            "ENFRÍA el Calor, DRENA la Humedad, MATA parásitos y DETIENE el prurito.",
            "Especialmente indicado cuando los parásitos generan PRURITO (picazón intensa).",
            "Puede usarse vía infusión interna + loción tópica (en zonas de picazón).",
            "Es frío y amargo: ideal para Sebastián (calor interno + Yin Xu).",
        ],
        "protocolo": "Infusión: 3–5 g en 500 ml agua, hervir 10 min. 1–2 tazas/día. Ciclos de 10 días con descanso de 4.",
        "semana": "Semana 2 completa + inicio Semana 3 (días 8–18).",
    },
    {
        "nombre": "🌿 ALOE VERA GEL (Sábila)",
        "temp": "Naturaleza: FRÍA · Sabor: Amargo, Dulce",
        "sabor": "",
        "organo": "Órganos: Hígado, Intestino Grueso, Piel",
        "mecanismo": [
            "No es antiparasitario directo sino PROTECTOR y REPARADOR del intestino.",
            "Componente clave en Yin Xu: hidrata, refresca y regenera la mucosa.",
            "Antraquinonas (aloína, barbaloína): leve acción laxante que ayuda a expulsar parásitos.",
            "Fundamental para prevenir el daño del intestino durante el tratamiento.",
        ],
        "protocolo": "20–30 ml de gel de aloe vera puro (sin aloína si es sensible) en ayunas, mezclado con agua tibia y limón.",
        "semana": "Semanas 1, 2 y 3 (constante).",
    },
]

for ag in agentes:
    h2(ag["nombre"])
    p = doc.add_paragraph()
    r1 = p.add_run(ag["temp"])
    sf(r1, size=10, italic=True, color=AZUL_MTC)
    if ag["sabor"]:
        r2 = p.add_run(f"  |  {ag['sabor']}")
        sf(r2, size=10, italic=True, color=GRIS)
    r3 = p.add_run(f"  |  {ag['organo']}")
    sf(r3, size=10, italic=True, color=VERDE_CLARO)
    p.paragraph_format.space_after = Pt(3)

    for m in ag["mecanismo"]:
        bullet(m)

    p_prot = doc.add_paragraph()
    r_p1 = p_prot.add_run("Protocolo de uso: ")
    sf(r_p1, bold=True, size=10.5, color=TERRACOTA)
    r_p2 = p_prot.add_run(ag["protocolo"])
    sf(r_p2, size=10.5, color=GRIS)
    p_prot.paragraph_format.space_after = Pt(2)

    p_sem = doc.add_paragraph()
    r_s = p_sem.add_run(f"📅 Aplicación: {ag['semana']}")
    sf(r_s, size=10, italic=True, color=VERDE_CLARO)
    p_sem.paragraph_format.space_after = Pt(6)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# PROTOCOLO DE 3 SEMANAS
# ══════════════════════════════════════════════════════════════════════════════
h1("3. PROTOCOLO DETOX 3 SEMANAS — CALENDARIO DE ROTACIÓN", size=16)
sep()

body(
    "La rotación de agentes antiparasitarios es FUNDAMENTAL porque los parásitos tienen ciclos "
    "de vida de 21 días (huevo → larva → adulto). Al rotar los agentes, se atacan distintas "
    "fases del ciclo y se evita que desarrollen resistencia. El patrón es: 5 días activo + "
    "2 días de descanso activo (solo alimentos), para cubrir los huevos que eclosionan."
)

doc.add_paragraph()
p_tabla = doc.add_paragraph()
r_t = p_tabla.add_run("MAPA GENERAL DE LAS 3 SEMANAS")
sf(r_t, bold=True, size=13, color=VERDE)
p_tabla.paragraph_format.space_after = Pt(6)

semanas_resumen = [
    ("SEMANA 1 (Días 1–7)", "PREPARACIÓN Y PRIMER GOLPE",
     "Limpiar el terreno · Reducir el alimento de los parásitos · Primer impacto suave",
     TERRACOTA),
    ("SEMANA 2 (Días 8–14)", "ATAQUE ACTIVO CON ROTACIÓN",
     "Máxima acción antiparasitaria · Rotación de agentes · Proteger el Yin",
     ROJO_CALOR),
    ("SEMANA 3 (Días 15–21)", "SELLADO Y REPARACIÓN",
     "Reparar la mucosa · Restaurar microbiota · Mantenimiento suave · Nutrir Yin",
     AZUL_MTC),
]

for semana, subtitulo, desc, color_sem in semanas_resumen:
    p = doc.add_paragraph()
    r = p.add_run(f"▶  {semana}  —  {subtitulo}")
    sf(r, bold=True, size=12, color=color_sem)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(2)
    body(desc, italic=True, color=GRIS)

doc.add_paragraph()
sep()

# ─── SEMANA 1 ─────────────────────────────────────────────────────────────────
h2("SEMANA 1 — PREPARACIÓN Y PRIMER GOLPE (Días 1–7)", color=TERRACOTA)
body(
    "Objetivo: eliminar el entorno favorable para los parásitos (azúcar, mucosidad, "
    "fermentación intestinal) y dar el primer golpe suave con agentes neutros."
)
warn("DESDE EL DÍA 1: eliminar completamente azúcar, harinas refinadas, alcohol, "
     "lácteos y frutas muy dulces. Sin estas restricciones el protocolo NO funciona.")

dia_bloque(1, "Inicio del Ayuno de Azúcar", "Limpiar el terreno nutricional de los parásitos", [
    "🌅 Ayunas: vaso de agua tibia + jugo de ½ limón + 1 cdita de jengibre rallado",
    "🥕 Zanahoria cruda rallada con limón y aceite de lino (antes del desayuno)",
    "🥥 1 cda de aceite de coco virgen disuelto en infusión tibia",
    "🍽️  Desayuno: Porridge de avena con manzana y canela (SIN azúcar)",
    "🌿 Infusión del día: Manzanilla + Hinojo (3 tazas — prepara el intestino, reduce fermentación)",
    "🌙 Cena: liviana — sopa de verduras o caldo de pollo",
    "⛔ CERO: azúcar, harinas blancas, alcohol, lácteos, jugos industriales",
])

dia_bloque(2, "Incorporar Aloe Vera", "Proteger y humedecer la mucosa intestinal", [
    "🌅 Ayunas: 25 ml de gel de aloe vera puro + agua tibia + limón",
    "🥕 Zanahoria cruda rallada en ayunas",
    "🥥 1 cda aceite de coco",
    "🍍 Jugo de piña fresca (100 ml) antes del almuerzo",
    "🌿 Infusión del día: Manzanilla + Jengibre suave",
    "🍽️  Alimentación: seguir el plan semanal — incluir calabaza, lentejas y vegetales verdes",
])

dia_bloque(3, "Incorporar Piña y Pepitas de Calabaza (dosis baja)", "Primer impacto antiparasitario", [
    "🌅 Ayunas: aloe vera + agua + limón",
    "🥕 Zanahoria cruda rallada",
    "🌱 50 g de pepitas de calabaza crudas y molidas (dosis de inicio — no la dosis completa aún)",
    "🍍 Jugo de piña fresca",
    "🌿 Infusión del día: Menta + Manzanilla (refrescar calor, proteger Yin)",
    "💧 Hidratación aumentada: 2.5 L de agua tibia",
])

dia_bloque(4, "Segundo día de pepitas (dosis media)", "Fortalecer el ataque inicial", [
    "🌅 Ayunas: aloe vera + limón",
    "🥕 Zanahoria cruda",
    "🌱 100 g pepitas de calabaza molidas con miel de manuka → esperar 2 horas → tomar jugo de ciruelas (efecto purgante suave)",
    "🥥 1 cda aceite de coco",
    "🌿 Infusión: Ajenjo SUAVE — ½ cdita en 250 ml agua (primera taza de ajenjo del protocolo)",
    "🍽️  Almuerzo: Guiso de lentejas con kombu + ensalada verde",
    "🌙 Cena: Caldo liviano de verduras",
])

dia_bloque(5, "Descanso Activo", "El descanso es parte del protocolo — permite eclosión de huevos para atacarlos en días 6–7", [
    "🌅 Ayunas: aloe vera + limón",
    "🥕 Zanahoria cruda",
    "🥥 1 cda aceite de coco",
    "🍍 Jugo de piña fresca",
    "🌿 Infusión: Manzanilla + Tilo (relajante, nutre Yin, sin acción antiparasitaria activa)",
    "🍽️  Alimentación normal del plan — foco en alimentos nutritivos de Yin: pera, pepino, sésamo negro",
    "💤 Descanso extra: el Hígado trabaja de noche para drenar toxinas parasitarias",
])

dia_bloque(6, "Tercer ciclo de pepitas (dosis alta)", "Ataque a los huevos recién eclosionados", [
    "🌅 Ayunas: aloe vera + limón",
    "🥕 Zanahoria cruda",
    "🌱 250 g pepitas de calabaza molidas con miel de manuka en AYUNAS → 2 horas después: jugo de ciruelas pasas o aceite de ricino (1 cdita) para purga suave",
    "🌿 Infusión: Ajenjo (1 cdita completa) + Manzanilla",
    "💧 Aumentar agua durante el día (3 L)",
    "🍽️  Almuerzo y cena: liviano — caldo, verduras al vapor, nada pesado",
])

dia_bloque(7, "Descanso y Evaluación", "Cerrar semana 1 — evaluar síntomas", [
    "🌅 Ayunas: aloe vera + limón + infusión de diente de león (drenaje hepático)",
    "🥕 Zanahoria cruda",
    "🥥 1 cda aceite de coco",
    "🌿 Infusión: Salvia + Menta (refrescar, antibacteriana suave)",
    "🍽️  Alimentación: LIBRE dentro del plan — incluir alimentos nutritivos de Yin",
    "📝 Anotar síntomas: nivel de prurito, deposiciones, energía, calidad del sueño",
    "💆 Opcional: masaje abdominal suave (sentido horario) para movilizar el intestino",
])

doc.add_paragraph()
sep()

# ─── SEMANA 2 ─────────────────────────────────────────────────────────────────
h2("SEMANA 2 — ATAQUE ACTIVO CON ROTACIÓN (Días 8–14)", color=ROJO_CALOR)
body(
    "Objetivo: máxima acción antiparasitaria atacando distintas fases del ciclo. "
    "Se rotan 3 agentes principales: Papaya (días 8–10), Descanso activo (días 11–12), "
    "Ajo + Coco (días 13–14). Siempre con soporte de Yin."
)
note(
    "ROTACIÓN A (Días 8–10): Semillas de Papaya + Piña → fresco, proteolítico, ataca larvas\n"
    "DESCANSO ACTIVO (Días 11–12): Solo zanahoria + aceite de coco + Ku Shen\n"
    "ROTACIÓN B (Días 13–14): Ajo en aceite + aceite de coco → calor controlado, acción en adultos"
)

dia_bloque("8–10", "ROTACIÓN A — Papaya + Piña + Ku Shen", "Ataque fresco-proteolítico a larvas y huevos", [
    "🌅 Ayunas: aloe vera + limón",
    "🥕 Zanahoria cruda rallada",
    "🌱 Licuado antiparasitario: 2 cdas de semillas de papaya frescas trituradas + 150 ml jugo de papaya verde + 100 ml jugo de piña fresca — tomar en AYUNAS",
    "🥥 1 cda aceite de coco",
    "🌿 Infusión del día: Ku Shen (3 g) + Manzanilla → 2 tazas (mañana y tarde)",
    "🌿 Segunda infusión: Ajenjo (1 cdita) por la noche",
    "🍽️  Almuerzo: Proteína ligera (pollo al vapor o pescado) + verduras al vapor",
    "🌙 Cena: Sopa de verduras con caldo de huesos (nutre Yin y repara intestino)",
    "💧 3 L de agua tibia con limón durante el día",
])

dia_bloque("11–12", "DESCANSO ACTIVO — Ku Shen + Zanahoria + Coco", "Capturar huevos eclosionados con agentes suaves", [
    "🌅 Ayunas: aloe vera + limón + 1 cdita de ghee (protege mucosa)",
    "🥕 Zanahoria cruda rallada",
    "🥥 2 cdas aceite de coco en ayunas",
    "🌿 Infusión: Ku Shen (3 g) + Tilo + Manzanilla",
    "🍽️  Alimentación completa del plan — foco en Yin: pera, pepino, espárragos, sésamo negro",
    "🛁 TÓPICO para prurito: preparar té de Ku Shen concentrado (7 g en 500 ml) → enfriar → aplicar con gasa en zonas con picazón 2 veces/día",
    "🧴 Alternativa tópica: aceite de neem diluido en aceite de coco (1:4) en zonas con prurito",
])

dia_bloque("13–14", "ROTACIÓN B — Ajo en Aceite + Coco", "Ataque a parásitos adultos con acción calorífera controlada", [
    "🌅 Ayunas: aloe vera + limón (FUNDAMENTAL antes del ajo para proteger mucosa)",
    "🥕 Zanahoria cruda",
    "🧄 Preparación del ajo: macerar 1 diente de ajo picado fino en 1 cda de aceite de oliva por 15 min → consumir junto a una galletita sin gluten (NO en ayunas completo — el ajo caliente con Yin Xu puede dañar la mucosa vacía)",
    "🥥 2 cdas aceite de coco",
    "🌿 Infusión: Menta + Manzanilla + pizca de regaliz (tonificar Yin mientras actúa el ajo)",
    "🍍 Jugo de piña fresca en el almuerzo",
    "🌙 Cena: abundante en alimentos de Yin — sopa de miso + tofu + wakame o caldo reconstituyente",
    "⚠️ Si hay ardor gástrico o calor excesivo: SUSPENDER el ajo y volver a pepitas de calabaza",
])

doc.add_paragraph()
sep()

# ─── SEMANA 3 ─────────────────────────────────────────────────────────────────
h2("SEMANA 3 — SELLADO Y REPARACIÓN (Días 15–21)", color=AZUL_MTC)
body(
    "Objetivo: reparar la mucosa intestinal dañada por los parásitos y el tratamiento, "
    "restaurar la microbiota, nutrir el Yin intensivamente, y mantener una acción "
    "antiparasitaria suave para evitar reinfestaciónón."
)

dia_bloque("15–17", "Probióticos + Cierre del Ciclo Antiparasitario", "Reinocular microbiota protectora", [
    "🌅 Ayunas: aloe vera (30 ml) + agua tibia + limón",
    "🥕 Zanahoria cruda",
    "🌱 100 g pepitas de calabaza (dosis de mantenimiento, ya no la dosis alta)",
    "🥥 1 cda aceite de coco",
    "🌿 Infusión: Ku Shen (día 15–16 solo) + Manzanilla → en día 17 suspender Ku Shen",
    "🫙 PROBIÓTICOS: incorporar chucrut casero (2 cdas en almuerzo) o kefir de agua/coco",
    "🍽️  Alimentación completa del plan con énfasis en caldos y sopas nutritivas",
    "🌙 Cena: Caldo de huesos con cúrcuma, alga wakame y verduras blandas",
])

dia_bloque("18–21", "Nutrición Profunda del Yin — Sellado Final", "Consolidar la curación y prevenir reinfestación", [
    "🌅 Ayunas: aloe vera + agua tibia + limón",
    "🥕 Zanahoria cruda (continuar como hábito permanente)",
    "🥥 1 cda aceite de coco (continuar como hábito)",
    "🌿 Infusión: Diente de León + Cardo Mariano (drenaje hepático post-tratamiento) — 1 taza/día",
    "🫙 Continuar probióticos: chucrut y/o kefir de coco",
    "🍽️  Alimentación completa: priorizar alimentos de Yin (ver lista abajo)",
    "📝 Evaluación final: ¿Se redujo el prurito? ¿Mejoró la digestión? ¿Energía más estable?",
    "🌟 Consulta de seguimiento con Daniela para evaluar si es necesario un segundo ciclo",
])

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# NUTRICIÓN DE YIN DURANTE EL PROTOCOLO
# ══════════════════════════════════════════════════════════════════════════════
h1("4. NUTRICIÓN DEL YIN DURANTE LAS 3 SEMANAS", size=16)
sep()
body(
    "Este es el pilar de soporte más importante del protocolo. Sin nutrir el Yin, "
    "el tratamiento antiparasitario puede empeorar la sequedad, el calor vacuo y la fatiga. "
    "Incluir estos alimentos todos los días:"
)

categorias_yin = [
    ("🍐 Frutas refrescantes (Yin y Pulmón)", [
        "Pera (cruda o cocida) — la más importante del Otoño para el Pulmón",
        "Manzana (especialmente cocida con canela)",
        "Melón y sandía (si disponibles)",
        "Arándanos, frambuesas (astringentes, benefician Pulmón)",
        "Evitar: mango, plátano muy maduro, uvas dulces en exceso",
    ]),
    ("🥒 Verduras hidratantes y refrescantes", [
        "Pepino — naturaleza fría, hidrata Yin del Estómago",
        "Espárragos — drenan calor, nutren Yin del Riñón",
        "Apio — refrescante, diurético, baja calor del Hígado",
        "Espinaca — nutre Sangre y Yin del Hígado",
        "Remolacha — mueve la Sangre, refresca",
        "Tofu — fría naturaleza, excelente para Yin Xu con calor",
    ]),
    ("🌰 Semillas y grasas que nutren el Yin", [
        "Sésamo negro (Hei Zhi Ma 黑芝麻) — el alimento más importante para nutrir Yin del Riñón y Hígado",
        "Semillas de girasol (neutras, ricas en vitamina E)",
        "Linaza molida (omega-3, anti-inflamatoria génica)",
        "Aguacate — nutre el Yin del Hígado con grasas monoinsaturadas",
        "Aceite de oliva extra virgen en crudo",
    ]),
    ("🍲 Alimentos que generan Yin (Fluidos)", [
        "Caldo de huesos casero — reconstruye el Jing y los Fluidos",
        "Alga wakame — fresca, mineraliza, nutre el Yin del Riñón",
        "Alga kombu — siempre en la cocción de legumbres",
        "Miso (sin pasteurizar) — probiótico + nutre el Yin del Riñón",
        "Leche de coco casera — hidratante, nutritiva, no forma moco",
        "Ghee (manteca clarificada) — en pequeñas cantidades, lubrica mucosas",
    ]),
    ("🫖 Infusiones que nutren el Yin y refrescan el Calor", [
        "Cebada perlada hervida — agua de cebada: antiquísimo remedio para Yin Xu con calor",
        "Tilo — calma el sistema nervioso y nutre el Yin del Corazón",
        "Menta — fresca, baja el calor del Hígado y la cabeza",
        "Raíz de malvavisco — mucilaginosa, refrescante, regenera mucosas",
        "Chrysanthemum (Ju Hua 菊花) — infusión fría: antiparasitaria suave + refresca los ojos y el Hígado",
    ]),
]

for cat, items in categorias_yin:
    h3(cat)
    for item in items:
        bullet(item)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# PROTOCOLO PARA EL PRURITO
# ══════════════════════════════════════════════════════════════════════════════
h1("5. TRATAMIENTO ESPECÍFICO PARA EL PRURITO (PICAZÓN)", size=16)
sep()

h2("5.1 Explicación desde MCT")
body(
    "El prurito en este caso tiene un componente parasitario (los parásitos generan Wind-Heat "
    "en la piel), pero también un componente de Deficiencia de Sangre del Hígado (la Sangre "
    "vacía no nutre la piel, que se vuelve seca e irritable). El tratamiento tiene dos vías:"
)
bullet("VÍA INTERNA: eliminar la causa (parásitos) + enfriar el calor + nutrir la Sangre/Yin")
bullet("VÍA EXTERNA (tópica): calmar la piel localmente mientras el tratamiento interno actúa")

h2("5.2 Tratamiento Interno para el Prurito")
interno_prurito = [
    "Ku Shen (苦参): el herb #1 en MCT para prurito de origen calor-humedad + parasitario. Tomarlo en infusión (protocolo Semana 2).",
    "Chrysanthemum (Ju Hua): refrescar el calor que sube. Infusión 2–3 tazas/día.",
    "Sésamo negro: nutrir la Sangre del Hígado para eliminar el Viento de Deficiencia.",
    "Alimentos que mueven la Sangre: remolacha, cúrcuma, azafrán (pizca), vinagre de manzana.",
    "Evitar alcohol y picante: agravan el calor en la piel → más prurito.",
    "Paul Pitchford: 'los alimentos amargos y fríos como la achicoria, el diente de león y la rúcula drenan el calor de la Sangre y alivian la piel'.",
]
for i in interno_prurito:
    bullet(i)

h2("5.3 Tratamiento Tópico (uso externo)")
topico = [
    "🌿 Compresa de Ku Shen: hervir 7–10 g de Ku Shen en 500 ml agua 15 min → enfriar completamente → aplicar con gasa sobre zonas con picazón 2 veces/día.",
    "🌿 Manzanilla fría: preparar té de manzanilla concentrado → enfriar en heladera → compresa fría sobre zonas afectadas.",
    "🌿 Aceite de Neem: diluir 1 parte neem + 4 partes aceite de coco → aplicar suavemente en la piel con prurito (NO en mucosas).",
    "🌿 Bicarbonato de sodio: baño tibio con 4 cdas de bicarbonato → alcaliniza la piel, reduce el ambiente parasitario y calma el prurito inmediatamente.",
    "🌿 Vinagre de sidra de manzana diluido (1:3 en agua): aplicar con algodón en zonas afectadas → reequilibra el pH de la piel.",
]
for t in topico:
    bullet(t)

note(
    "Si el prurito es muy intenso en las primeras 48–72 horas del protocolo, es una señal positiva "
    "de que los parásitos están siendo atacados (reacción de Herxheimer). Aumentar la hidratación, "
    "aplicar las compresas tópicas y consultar con Daniela si persiste más de 3 días."
)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# ALIMENTOS PROHIBIDOS Y PERMITIDOS
# ══════════════════════════════════════════════════════════════════════════════
h1("6. LISTA DE ALIMENTOS DURANTE LAS 3 SEMANAS", size=16)
sep()

h2("⛔ PROHIBIDOS — alimentan a los parásitos o agravan el Yin Xu", color=ROJO_CALOR)
prohibidos = [
    "AZÚCAR en todas sus formas: blanca, morena, miel industrializada, jarabe de maíz",
    "HARINAS REFINADAS: pan blanco, pasta blanca, arroz blanco en exceso",
    "LÁCTEOS: leche de vaca, quesos curados, yogur industrial (forman moco = hábitat parasitario)",
    "ALCOHOL: agrava el calor, destruye el Yin del Hígado y Estómago",
    "CARNES ROJAS y PROCESADAS: difíciles de digerir, fermentan en el intestino",
    "FRUTAS MUY DULCES EN EXCESO: mango, uvas, dátiles (azúcar natural que nutre parásitos)",
    "ALIMENTOS FRITOS: bloquean el Chi del Bazo, forman humedad-calor",
    "CAFÉ EN EXCESO: agrava el calor del Hígado y seca el Yin",
    "PICANTE INTENSO: ají, pimienta en exceso (agrava el calor y el prurito)",
]
for p_item in prohibidos:
    bullet(p_item, color=ROJO_CALOR)

h2("✅ PERMITIDOS Y RECOMENDADOS", color=VERDE)
permitidos = [
    "PROTEÍNAS: pollo blanco al vapor, pescado azul, huevo de campo, lentejas, porotos mung, tofu",
    "CEREALES: arroz integral, quinoa, mijo, trigo sarraceno, avena activada",
    "VERDURAS: todas las de temporada (calabaza, zanahoria, brócoli, espinaca, pepino, espárrago, puerro)",
    "FRUTAS: pera, manzana, arándanos, frutillas, papaya (y sus semillas), piña fresca",
    "GRASAS: aceite de oliva extra virgen, aceite de coco, ghee, aguacate",
    "SEMILLAS: pepitas de calabaza, sésamo negro, chía activada, linaza molida",
    "ALGAS: kombu (siempre en legumbres), wakame (en sopas y ensaladas)",
    "FERMENTADOS: chucrut casero, miso, kefir de agua o coco (a partir de Semana 3)",
    "HIERBAS: perejil fresco, cilantro, cúrcuma, jengibre suave",
    "INFUSIONES: manzanilla, menta, tilo, ajenjo (ciclos cortos), Ku Shen, diente de león",
]
for p_item in permitidos:
    bullet(p_item, color=VERDE)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# SEÑALES DE AVANCE
# ══════════════════════════════════════════════════════════════════════════════
h1("7. SEÑALES DE PROGRESO Y ALERTAS", size=16)
sep()

h2("🟢 Señales positivas (el protocolo está funcionando)")
senales_ok = [
    "Reducción progresiva del prurito (especialmente a partir del día 7–10)",
    "Deposiciones más regulares, posible eliminación visible de parásitos (no alarmarse)",
    "Más energía y claridad mental (los parásitos consumen nutrientes; al eliminarlos, mejora)",
    "Mejora en la calidad del sueño",
    "Reducción del apetito por azúcar y dulces (los parásitos son los que piden azúcar)",
    "Piel más clara, menos inflamada",
]
for s in senales_ok:
    bullet(s, color=VERDE)

h2("🔴 Señales de alerta — consultar con Daniela", color=ROJO_CALOR)
alertas = [
    "Prurito MUCHO más intenso que persiste más de 3 días (posible reacción de Herxheimer intensa)",
    "Dolor abdominal fuerte o distensión muy intensa",
    "Náuseas o vómitos persistentes",
    "Sangrado en deposiciones",
    "Fiebre alta (más de 38.5°C)",
    "Sensación de calor extremo, sequedad de boca intensa → PAUSAR agentes calientes (ajo)",
]
for a in alertas:
    bullet(a, color=ROJO_CALOR)

h2("📝 Registro diario sugerido")
body("Sebastián: te recomendamos llevar un registro diario de:")
registros = [
    "Nivel de prurito (1–10)",
    "Calidad de las deposiciones (frecuencia, consistencia)",
    "Nivel de energía (1–10)",
    "Calidad del sueño (1–10)",
    "Síntomas nuevos o mejoras notadas",
    "Alimentos consumidos y reacciones",
]
for reg in registros:
    bullet(reg)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# RESUMEN RÁPIDO
# ══════════════════════════════════════════════════════════════════════════════
h1("8. RESUMEN RÁPIDO — CHEATSHEET DEL PROTOCOLO", size=16)
sep()

body("TODOS LOS DÍAS (base constante):", size=11)
base_diaria = [
    "✅ Agua tibia + limón en ayunas",
    "✅ Gel de aloe vera (25–30 ml) en ayunas",
    "✅ Zanahoria cruda rallada antes del desayuno",
    "✅ Aceite de coco virgen (1 cda) en infusión tibia",
    "✅ Infusión de manzanilla (mínimo 2 tazas)",
    "✅ 2.5–3 L de agua tibia durante el día",
    "⛔ Cero azúcar, harinas refinadas, alcohol, lácteos",
]
for b in base_diaria:
    bullet(b)

doc.add_paragraph()
body("ROTACIÓN SEMANAL:", size=11)
rotacion = [
    "SEMANA 1 (Días 1–7): Pepitas de calabaza (dosis progresiva: 50g → 100g → 250g) + Ajenjo suave",
    "SEMANA 2 (Días 8–10): Papaya + Piña + Ku Shen | (Días 11–12): Descanso activo + Ku Shen | (Días 13–14): Ajo en aceite + Coco",
    "SEMANA 3 (Días 15–21): Pepitas (100g mantenimiento) + Ku Shen cierre + Probióticos + Diente de León",
]
for r in rotacion:
    bullet(r, color=AZUL_MTC)

doc.add_paragraph()

# ── PIE ──────────────────────────────────────────────────────────────────────
p_footer = doc.add_paragraph()
p_footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
r_footer = p_footer.add_run(
    "Protocolo elaborado por DANIELA GALVIS — Médica China · Psicóloga\n"
    "darikuhealth.com  |  @dariku.health  |  WhatsApp: +54 9 11 2409-2213\n"
    "Para uso terapéutico personal de Sebastián Tants · Mayo 2026\n"
    "Este protocolo no reemplaza la consulta médica. Siempre supervisar con la profesional."
)
sf(r_footer, size=9, italic=True, color=VERDE_CLARO)

# ── Guardar ──────────────────────────────────────────────────────────────────
out = "/home/user/project-rockedcode/Protocolo_Antiparasitario_Sebastian_Tants.docx"
doc.save(out)
print(f"✅ Documento creado: {out}")
