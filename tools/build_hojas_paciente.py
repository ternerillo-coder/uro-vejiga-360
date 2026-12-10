"""Hojas informativas para pacientes (BCG y MMC intravesical). BORRADOR: validar por Urología y Enfermería.
Uso: python tools/build_hojas_paciente.py -> docs/word/Hoja_paciente_BCG.docx y Hoja_paciente_MMC.docx"""
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

NAVY, RED, GRAY = RGBColor(0x12, 0x30, 0x4A), RGBColor(0x9B, 0x22, 0x26), RGBColor(0x56, 0x63, 0x6F)

HOJAS = {
    "BCG": {
        "titulo": "Tratamiento con BCG en la vejiga",
        "que": ("La BCG es una forma debilitada de una bacteria. Se introduce en la vejiga por una sonda fina y "
                "estimula las defensas de la propia vejiga para reducir el riesgo de que el tumor vuelva o avance. "
                "No es quimioterapia y no se da por la vena.",
                "Se administra una vez por semana durante 6 semanas (inducción) y después en tandas de 3 semanas "
                "durante 1 a 3 años (mantenimiento), según su caso. Sus fechas están en la hoja «Calendario de instilaciones»."),
        "antes": ["No beba mucho líquido en las horas previas: [enfermería indicará cuántas].",
                  "Orine justo antes de la instilación.",
                  "Avise ANTES de la instilación si tiene fiebre, escozor intenso, sangre en la orina o si está tomando "
                  "antibióticos: puede ser necesario aplazar la dosis."],
        "durante": ["El líquido debe quedarse en la vejiga unas [2] horas. Después puede orinar."],
        "despues": ["Durante las 6 horas siguientes, orine SENTADO (también los hombres) para no salpicar.",
                    "Lávese las manos y los genitales con agua y jabón después de orinar.",
                    "[Limpieza del inodoro según indique enfermería.]",
                    "Beba abundante líquido el resto del día para «lavar» la vejiga.",
                    "Relaciones sexuales: [según el protocolo del servicio; use preservativo durante el tratamiento]."],
        "normal": "Escozor al orinar, ganas frecuentes, algo de sangre en la orina o sensación de gripe leve durante 1-2 días.",
        "alarma": ["Fiebre de 38,5 °C o más, o fiebre que dura más de 48 horas.",
                   "Escalofríos o malestar general intenso.",
                   "Molestias al orinar que no mejoran en 48 horas.",
                   "Dolor en las articulaciones, tos persistente, ojos rojos o manchas en la piel.",
                   "No puede orinar o expulsa coágulos."],
        "aviso_urg": "Si acude a Urgencias, diga que recibe BCG en la vejiga.",
    },
    "MMC": {
        "titulo": "Tratamiento con mitomicina en la vejiga",
        "que": ("La mitomicina es un medicamento de quimioterapia que se introduce en la vejiga por una sonda fina. "
                "Actúa sobre la pared de la vejiga y apenas pasa a la sangre, por eso no suele producir los efectos "
                "de la quimioterapia por la vena (no se cae el pelo).",
                "El número de dosis y su frecuencia dependen de su caso. Sus fechas están en la hoja «Calendario de instilaciones»."),
        "antes": ["No beba líquidos en las horas previas para que el medicamento no se diluya: [enfermería indicará cuántas].",
                  "[Si su protocolo lo incluye: tome el bicarbonato indicado.]",
                  "Orine justo antes de la instilación.",
                  "Avise ANTES si tiene fiebre, síntomas de infección de orina, sangre en la orina o manchas en la piel."],
        "durante": ["El líquido debe quedarse en la vejiga entre 1 y 2 horas, según le indiquen. Después puede orinar."],
        "despues": ["Durante las 6 horas siguientes, orine SENTADO (también los hombres) para no salpicar.",
                    "Lávese las manos y los genitales con agua y jabón después de orinar: el medicamento irrita la piel.",
                    "Beba abundante líquido el resto del día.",
                    "Relaciones sexuales: [según el protocolo del servicio; use preservativo]."],
        "normal": "Escozor al orinar y ganas frecuentes durante 1-2 días.",
        "alarma": ["Enrojecimiento, picor o manchas en la piel (sobre todo palmas de las manos o genitales): avise antes de la siguiente dosis.",
                   "Fiebre de 38 °C o más.",
                   "Molestias al orinar muy intensas o que no mejoran en 48 horas.",
                   "Sangre abundante en la orina, coágulos o no puede orinar."],
        "aviso_urg": "Si acude a Urgencias, diga que recibe mitomicina en la vejiga.",
    },
}


def build(key, h):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = sec.bottom_margin = Cm(1.6)
    sec.left_margin = sec.right_margin = Cm(2)
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Arial", Pt(11.5)

    def par(text, size=11.5, bold=False, color=None, italic=False, space=4, align=None):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.font.size, r.bold, r.italic = Pt(size), bold, italic
        if color:
            r.font.color.rgb = color
        p.paragraph_format.space_after = Pt(space)
        if align:
            p.alignment = align
        return p

    def bullets(items):
        for t in items:
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(t).font.size = Pt(11.5)
            p.paragraph_format.space_after = Pt(2)

    par("BORRADOR — pendiente de validación por Urología y Enfermería. Los textos entre [corchetes] los completa el servicio.",
        8.5, italic=True, color=RED)
    par("Servicio de Urología · Información para el paciente", 9.5, color=GRAY)
    par(h["titulo"], 18, bold=True, color=NAVY, space=6)
    par("¿Qué es?", 13, bold=True, color=NAVY)
    for t in h["que"]:
        par(t)
    par("Antes de cada instilación", 13, bold=True, color=NAVY)
    bullets(h["antes"])
    par("Durante", 13, bold=True, color=NAVY)
    bullets(h["durante"])
    par("Después", 13, bold=True, color=NAVY)
    bullets(h["despues"])
    par("Es normal", 13, bold=True, color=NAVY)
    par(h["normal"])
    par("SIGNOS DE ALARMA — llame al teléfono de contacto o acuda a Urgencias si tiene:", 13, bold=True, color=RED)
    bullets(h["alarma"])
    par(h["aviso_urg"], bold=True)
    par("Teléfono de contacto: ______________________     Horario: ______________________", space=8)
    par("Traiga a cada instilación esta hoja y su «Calendario de instilaciones».", 10, italic=True, color=GRAY)
    out = f"docs/word/Hoja_paciente_{key}.docx"
    doc.save(out)
    print(out)


if __name__ == "__main__":
    for k, v in HOJAS.items():
        build(k, v)
