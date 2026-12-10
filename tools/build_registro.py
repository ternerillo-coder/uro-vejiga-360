"""Genera la plantilla Excel del Registro CVNMI / lista de RTU (URO-VEJIGA 360).

Uso:  python tools/build_registro.py            -> registro/Registro_CVNMI_v0.1.xlsx (vacía)
      python tools/build_registro.py --demo     -> registro/Registro_CVNMI_v0.1_DEMO.xlsx (casos sintéticos)
"""
import sys
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, Reference

VERSION = "v0.3"
FIRST, LAST = 5, 1004          # filas de datos
FONT = "Arial"

# ----------------------------------------------------------------- listas
LISTAS = {
    "Origen": ["Prospectivo", "Retrospectivo"],
    "Registra": ["ADJ1", "ADJ2", "R1", "R2", "R3", "R4", "R5"],
    "Sexo": ["Hombre", "Mujer"],
    "Tabaco": ["Nunca", "Exfumador", "Fumador activo", "Desconocido"],
    "Tipo": ["Primera", "Recidiva", "Re-RTU", "Biopsia / mapeo"],
    "Motivo": ["Hematuria", "Hallazgo en imagen", "Cistoscopia de control", "Citología positiva", "Otro"],
    "Antecedente": ["Ninguno (primario)", "Bajo grado previo", "Alto grado o CIS previo", "Desconocido"],
    "Citologia": ["Negativa", "Atípica", "Positiva alto grado", "No realizada"],
    "NTumores": ["Único", "2-7", "≥8", "No visible"],
    "Tamano": ["<1 cm", "1-2,9 cm", "≥3 cm", "No aplica"],
    "Aspecto": ["Papilar", "Sólido", "Plano / sospecha CIS", "Mixto", "No aplica"],
    "Prioridad": ["Alta", "Media", "Baja"],
    "Destino": ["RTU en quirófano", "Fulguración en consulta", "Quimioablación", "Vigilancia activa", "Salida de lista"],
    "Tecnica": ["Convencional", "En bloque", "Solo biopsia"],
    "Imagen": ["Luz blanca", "PDD (luz azul)", "NBI"],
    "SiNoDudoso": ["Sí", "No", "Dudoso"],
    "IPOP": ["Sí", "No – contraindicada", "No – otro motivo", "No aplica"],
    "Complicacion": ["Ninguna", "Perforación", "Hematuria / reintervención", "Infección", "Otra"],
    "AP": ["Carcinoma urotelial", "No tumoral", "Otra histología", "Pendiente"],
    "pT": ["pTa", "pT1", "pTis aislado", "pT2 o superior", "pTx / no valorable"],
    "Grado": ["Bajo grado", "Alto grado", "PUNLMP"],
    "SiNo": ["Sí", "No"],
    "Detrusor": ["Sí", "No", "No aplica"],
    "Variante": ["No", "Variante histológica", "ILV", "Ambas"],
    "Riesgo": ["Bajo", "Intermedio", "Alto", "Muy alto"],
    "Plan": ["Ninguno", "QT intravesical", "BCG", "Cistectomía", "Ensayo clínico", "Otro"],
    "Evento": ["Cistoscopia flexible", "Citología", "BCG inducción (dosis)", "BCG mantenimiento (dosis)",
               "QT intravesical inducción (dosis)", "QT intravesical mantenimiento (dosis)", "Fulguración en consulta", "Quimioablación", "Uro-TC", "Otro"],
    "Resultado": ["Normal", "Sospecha de recidiva", "Recidiva confirmada", "Progresión",
                  "Dosis administrada", "Suspendido – toxicidad", "Suspendido – desabastecimiento", "No aplica"],
}

# ----------------------------------------------------------------- columnas de Episodios
# (cabecera, sección, lista|None|'formula'|tipo, ancho, definición para el diccionario)
SECCIONES = {
    "Paciente": "12304A", "Indicación": "0B6E66", "Decisión": "7A4F00",
    "RTU": "1D4F91", "Anatomía patológica": "6A3D8F", "Riesgo y plan": "9B2226", "Otros": "56636F",
}
COLS = [
    ("ID paciente", "Paciente", "id", 12, "Código seudónimo UV-0001. La tabla de correspondencia con la historia clínica NO se guarda en este libro."),
    ("Nº episodio", "Paciente", "int", 8, "1 = primera indicación del paciente; se incrementa en cada nueva indicación."),
    ("Origen datos", "Paciente", "Origen", 12, "Prospectivo (desde el inicio del registro) o retrospectivo (incorporado después)."),
    ("Registra", "Paciente", "Registra", 9, "Código de quien registra (no nombre)."),
    ("Año nacimiento", "Paciente", "year", 10, "Solo año (no fecha completa) para minimizar identificabilidad."),
    ("Sexo", "Paciente", "Sexo", 9, ""),
    ("Tabaco", "Paciente", "Tabaco", 13, ""),
    ("Fecha indicación", "Indicación", "date", 12, "Fecha en que se decide e incluye en lista."),
    ("Tipo indicación", "Indicación", "Tipo", 13, "Primera = sin diagnóstico previo de tumor vesical."),
    ("Motivo", "Indicación", "Motivo", 16, ""),
    ("Antecedente tumoral", "Indicación", "Antecedente", 18, "Peor histología previa conocida."),
    ("Citología", "Indicación", "Citologia", 14, "Última citología antes de la indicación."),
    ("Nº tumores", "Indicación", "NTumores", 10, "Cistoscopia; corregir con el hallazgo intraoperatorio tras la RTU."),
    ("Tamaño mayor", "Indicación", "Tamano", 11, "Cistoscopia; corregir con el hallazgo intraoperatorio tras la RTU."),
    ("Aspecto", "Indicación", "Aspecto", 15, ""),
    ("Prioridad sugerida", "Decisión", "formula", 11, "AUTO. Regla explícita (ver LEEME). No sustituye el juicio clínico."),
    ("Prioridad asignada", "Decisión", "Prioridad", 11, "La que decide el urólogo."),
    ("Alternativa a quirófano", "Decisión", "formula", 14, "AUTO. 'Valorar consulta' = recidiva papilar <1 cm, no ≥8 lesiones, bajo grado previo, citología no positiva."),
    ("Destino decidido", "Decisión", "Destino", 17, ""),
    ("Fecha realización", "RTU", "date", 12, "Fecha de la RTU o del procedimiento alternativo."),
    ("Días en lista", "RTU", "formula", 9, "AUTO. Realizado: fecha realización − indicación. Pendiente: hoy − indicación."),
    ("Plazo", "RTU", "formula", 15, "AUTO. Compara con el objetivo de la prioridad asignada (hoja Listas)."),
    ("Técnica", "RTU", "Tecnica", 12, ""),
    ("Imagen", "RTU", "Imagen", 12, ""),
    ("Resección completa", "RTU", "SiNoDudoso", 10, ""),
    ("Instilación postop. inmediata", "RTU", "IPOP", 16, "IPOP: instilación única de QT en las primeras horas. 'No aplica' = no indicada (sospecha de alto riesgo o infiltrante, solo biopsia, sin tumor). 'No – otro motivo' = indicada pero no puesta (cuenta como incumplimiento)."),
    ("Complicación", "RTU", "Complicacion", 15, ""),
    ("Resultado AP", "Anatomía patológica", "AP", 16, ""),
    ("pT", "Anatomía patológica", "pT", 12, ""),
    ("Grado OMS 2004/2022", "Anatomía patológica", "Grado", 11, ""),
    ("CIS concomitante", "Anatomía patológica", "SiNo", 9, ""),
    ("Detrusor en muestra", "Anatomía patológica", "Detrusor", 9, ""),
    ("Variante / ILV", "Anatomía patológica", "Variante", 14, "ILV = invasión linfovascular."),
    ("Edad en RTU", "Riesgo y plan", "formula", 7, "AUTO."),
    ("Nº factores riesgo EAU", "Riesgo y plan", "formula", 8, "AUTO. Suma: edad >70, tumores múltiples, tamaño ≥3 cm."),
    ("Riesgo EAU sugerido", "Riesgo y plan", "formula", 16, "AUTO. Grupos EAU 2021 (OMS 2004/2022), solo tumores primarios."),
    ("Riesgo EAU validado", "Riesgo y plan", "Riesgo", 11, "Lo valida el urólogo responsable."),
    ("Re-RTU indicada", "Riesgo y plan", "SiNo", 9, ""),
    ("Re-RTU por criterio EAU", "Riesgo y plan", "formula", 10, "AUTO. Sí si: resección incompleta/dudosa, pT1, o sin detrusor (salvo TaLG/PUNLMP y CIS aislado)."),
    ("Plan adyuvante", "Riesgo y plan", "Plan", 14, ""),
    ("Observaciones (SIN datos identificativos)", "Otros", "text", 30, "Prohibido: nombres, NHC, fechas de nacimiento, lugares, profesiones raras."),
    ("Clave episodio", "Otros", "formula", 12, "AUTO. ID#episodio: enlaza con la hoja Instilaciones."),
]
L = {}  # cabecera -> letra
from openpyxl.utils import get_column_letter
for i, c in enumerate(COLS, 1):
    L[c[0]] = get_column_letter(i)


def c(name, row="{r}"):
    return f"{L[name]}{row}"


def formulas(r):
    g = lambda n: f"{L[n]}{r}"
    tipo, ant, cit, ntu, tam, asp = (g("Tipo indicación"), g("Antecedente tumoral"), g("Citología"),
                                     g("Nº tumores"), g("Tamaño mayor"), g("Aspecto"))
    baja = (f'AND({tipo}="Recidiva",{ant}="Bajo grado previo",{asp}="Papilar",{tam}="<1 cm",'
            f'{ntu}<>"≥8",{ntu}<>"",{cit}<>"Positiva alto grado")')
    alta = (f'OR({asp}="Sólido",{asp}="Plano / sospecha CIS",{asp}="Mixto",{cit}="Positiva alto grado",'
            f'{tam}="≥3 cm",{ant}="Alto grado o CIS previo",{tipo}="Re-RTU")')
    fi, fr, pa = g("Fecha indicación"), g("Fecha realización"), g("Prioridad asignada")
    dias = g("Días en lista")
    obj = f"INDEX(Listas!$AE$3:$AE$5,MATCH({pa},Listas!$AD$3:$AD$5,0))"
    ap, pt, gr, cis, det, var = (g("Resultado AP"), g("pT"), g("Grado OMS 2004/2022"), g("CIS concomitante"),
                                 g("Detrusor en muestra"), g("Variante / ILV"))
    edad, nfr = g("Edad en RTU"), g("Nº factores riesgo EAU")
    hg = f'{gr}="Alto grado"'
    cis_branch = (f'IF(AND({pt}="pT1",{hg},{nfr}>=1),"Muy alto",'
                  f'IF(AND({pt}="pTa",{hg},{nfr}=3),"Muy alto","Alto"))')
    nocis = (f'IF({hg},IF({pt}="pT1",IF({nfr}=3,"Muy alto","Alto"),IF({nfr}>=2,"Alto","Intermedio")),'
             f'IF({pt}="pT1",IF({nfr}=0,"Bajo",IF({nfr}=1,"Intermedio","Alto")),'
             f'IF({nfr}<=1,"Bajo",IF({nfr}=2,"Intermedio","Alto"))))')
    riesgo = (f'IF({ap}<>"Carcinoma urotelial","",'
              f'IF({tipo}<>"Primera","Recidiva: clasificar a mano",'
              f'IF({pt}="pT2 o superior","Músculo-invasivo",'
              f'IF(OR({pt}="",{pt}="pTx / no valorable"),"Revisar pT",'
              f'IF({var}="","Faltan datos",IF({var}<>"No","Muy alto",'
              f'IF({pt}="pTis aislado","Alto",'
              f'IF(OR({gr}="",{cis}="",{nfr}=""),"Faltan datos",'
              f'IF({cis}="Sí",{cis_branch},{nocis})))))))))')
    rertu = (f'IF(OR({ap}<>"Carcinoma urotelial",{pt}="pT2 o superior",{pt}=""),"",'
             f'IF(OR({g("Resección completa")}="No",{g("Resección completa")}="Dudoso",{pt}="pT1",'
             f'AND({det}="No",{pt}<>"pTis aislado",NOT(AND({pt}="pTa",{gr}<>"Alto grado")))),"Sí","No"))')
    return {
        "Prioridad sugerida": f'=IF({tipo}="","",IF({alta},"Alta",IF({baja},"Baja","Media")))',
        "Alternativa a quirófano": f'=IF({tipo}="","",IF({baja},"Valorar consulta","Quirófano"))',
        "Días en lista": f'=IF({fi}="","",IF({fr}="",TODAY()-{fi},{fr}-{fi}))',
        "Plazo": (f'=IF(OR({fi}="",{pa}="",AND({fr}="",OR({g("Destino decidido")}="Vigilancia activa",{g("Destino decidido")}="Salida de lista"))),"",IF({fr}="",IF({dias}>{obj},"Fuera de plazo (pendiente)","Pendiente en plazo"),'
                  f'IF({dias}>{obj},"Fuera de plazo","En plazo")))'),
        "Edad en RTU": f'=IF(OR({g("Año nacimiento")}="",{fr}=""),"",YEAR({fr})-{g("Año nacimiento")})',
        "Nº factores riesgo EAU": (f'=IF(OR({edad}="",{ntu}="",{tam}=""),"",({edad}>70)+OR({ntu}="2-7",{ntu}="≥8")'
                                   f'+({tam}="≥3 cm"))'),
        "Riesgo EAU sugerido": "=" + riesgo,
        "Re-RTU por criterio EAU": "=" + rertu,
        "Clave episodio": f'=IF(OR({g("ID paciente")}="",{g("Nº episodio")}=""),"",{g("ID paciente")}&"#"&{g("Nº episodio")})',
    }


# ----------------------------------------------------------------- estilos
thin = Side(style="thin", color="B6C3CC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
GRAY = PatternFill("solid", fgColor="EEF1F3")
YELLOW = PatternFill("solid", fgColor="FFF7CC")
F = lambda **k: Font(name=FONT, **k)


def header_cell(cell, text, color, size=10):
    cell.value = text
    cell.font = F(bold=True, color="FFFFFF", size=size)
    cell.fill = PatternFill("solid", fgColor=color)
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BORDER


def build(demo=False):
    wb = Workbook()
    ws_leeme = wb.active
    ws_leeme.title = "LEEME"
    ws = wb.create_sheet("Episodios")
    wsf = wb.create_sheet("Seguimiento")
    wsp = wb.create_sheet("Panel")
    wsd = wb.create_sheet("Diccionario")
    wsl = wb.create_sheet("Listas")

    # ---------------- Listas
    wsl["A1"] = "Listas de valores (no editar salvo acuerdo del grupo; las fórmulas dependen de estos textos)"
    wsl["A1"].font = F(bold=True)
    names = list(LISTAS)
    for j, key in enumerate(names, 1):
        col = get_column_letter(j)
        header_cell(wsl[f"{col}2"], key, "56636F", 9)
        for i, v in enumerate(LISTAS[key], 3):
            wsl[f"{col}{i}"] = v
            wsl[f"{col}{i}"].font = F(size=9)
        wsl.column_dimensions[col].width = 18
    # tabla de plazos objetivo (editable)
    header_cell(wsl["AD2"], "Prioridad", "9B2226", 9)
    header_cell(wsl["AE2"], "Objetivo (días)", "9B2226", 9)
    for i, (p, d) in enumerate([("Alta", 30), ("Media", 30), ("Baja", 30)], 3):
        wsl[f"AD{i}"] = p
        wsl[f"AE{i}"] = d
        wsl[f"AE{i}"].fill = YELLOW
        wsl[f"AE{i}"].font = F(color="0000FF")
    wsl["AE3"].comment = Comment(
        "PILOTO: 30 días para todas las prioridades (decisión del servicio, 10/12/2026). "
        "No procede de ninguna guía; diferenciar por prioridad tras el piloto.", "URO-VEJIGA 360")
    wsl["AD7"] = "Celdas amarillas = editables (objetivos del servicio)."
    wsl["AD7"].font = F(italic=True, size=9)
    wsl.column_dimensions["AD"].width = 12
    wsl.column_dimensions["AE"].width = 14

    def list_ref(key):
        j = names.index(key) + 1
        col = get_column_letter(j)
        return f"Listas!${col}$3:${col}${2 + len(LISTAS[key])}"

    # ---------------- Episodios
    ws["A1"] = f"REGISTRO CVNMI · EPISODIOS DE INDICACIÓN DE RTU · {VERSION}"
    ws["A1"].font = F(bold=True, size=13, color="12304A")
    ws["A2"] = ("Una fila por indicación. Blanco = rellenar · Gris = automático (no tocar) · "
                "Fila 4 = EJEMPLO sintético (no cuenta en el panel). Datos SOLO seudonimizados.")
    ws["A2"].font = F(italic=True, size=9, color="9B2226")
    # banda de secciones (fila 3) y cabeceras (fila 4? no: cabecera fila 3, ejemplo fila 4)
    # Estructura: fila 3 = cabeceras, fila 4 = ejemplo, datos desde 5
    for i, (name, sec, kind, width, _) in enumerate(COLS, 1):
        col = get_column_letter(i)
        header_cell(ws[f"{col}3"], name + (" ⚙" if kind == "formula" else ""), SECCIONES[sec], 9)
        ws.column_dimensions[col].width = width
    ws.row_dimensions[3].height = 54
    # sección en comentario de cabecera para orientación
    for i, (name, sec, kind, _, desc) in enumerate(COLS, 1):
        if desc:
            ws[f"{get_column_letter(i)}3"].comment = Comment(f"[{sec}] {desc}", "URO-VEJIGA 360", width=260, height=110)

    # validaciones
    for i, (name, sec, kind, _, _) in enumerate(COLS, 1):
        col = get_column_letter(i)
        rng = f"{col}{FIRST}:{col}{LAST}"
        dv = None
        if kind in LISTAS:
            dv = DataValidation(type="list", formula1=list_ref(kind), allow_blank=True,
                                showErrorMessage=True, errorTitle="Valor no válido",
                                error="Elija un valor del desplegable.")
        elif kind == "id":
            dv = DataValidation(type="custom", formula1=f'AND(LEFT({col}{FIRST},3)="UV-",LEN({col}{FIRST})=7)',
                                showErrorMessage=True, errorTitle="Código no válido",
                                error="Formato UV-0001. Nunca NHC, DNI ni nombre.")
        elif kind == "date":
            dv = DataValidation(type="date", operator="between", formula1="DATE(2015,1,1)", formula2="DATE(2040,12,31)",
                                showErrorMessage=True, error="Introduzca una fecha (dd/mm/aaaa).")
        elif kind == "year":
            dv = DataValidation(type="whole", operator="between", formula1="1910", formula2="2015",
                                showErrorMessage=True, error="Solo el año de nacimiento (4 cifras).")
        elif kind == "int":
            dv = DataValidation(type="whole", operator="between", formula1="1", formula2="99",
                                showErrorMessage=True, error="Número entero.")
        if dv:
            ws.add_data_validation(dv)
            dv.add(rng)
            dv.add(f"{col}4")

    def write_row(r, values):
        fm = formulas(r)
        for i, (name, sec, kind, _, _) in enumerate(COLS, 1):
            cell = ws.cell(row=r, column=i)
            cell.border = BORDER
            cell.font = F(size=9)
            if kind == "formula":
                cell.value = fm[name]
                cell.fill = GRAY
                cell.font = F(size=9, color="333333")
            else:
                v = values.get(name) if values else None
                if v is not None:
                    cell.value = v
            if kind == "date":
                cell.number_format = "dd/mm/yyyy"
            if name == "Días en lista":
                cell.number_format = "0"

    ejemplo = {
        "ID paciente": "UV-0000", "Nº episodio": 1, "Origen datos": "Prospectivo", "Registra": "R3",
        "Año nacimiento": 1950, "Sexo": "Hombre", "Tabaco": "Exfumador",
        "Fecha indicación": dt.date(2026, 11, 2), "Tipo indicación": "Primera", "Motivo": "Hematuria",
        "Antecedente tumoral": "Ninguno (primario)", "Citología": "Negativa", "Nº tumores": "Único",
        "Tamaño mayor": "1-2,9 cm", "Aspecto": "Papilar", "Prioridad asignada": "Media",
        "Destino decidido": "RTU en quirófano", "Fecha realización": dt.date(2026, 11, 25),
        "Técnica": "En bloque", "Imagen": "Luz blanca", "Resección completa": "Sí",
        "Instilación postop. inmediata": "Sí", "Complicación": "Ninguna", "Resultado AP": "Carcinoma urotelial",
        "pT": "pTa", "Grado OMS 2004/2022": "Bajo grado", "CIS concomitante": "No", "Detrusor en muestra": "Sí",
        "Variante / ILV": "No", "Riesgo EAU validado": "Bajo", "Re-RTU indicada": "No",
        "Plan adyuvante": "Ninguno", "Observaciones (SIN datos identificativos)": "EJEMPLO SINTÉTICO",
    }
    write_row(4, ejemplo)
    for i in range(1, len(COLS) + 1):
        ws.cell(row=4, column=i).font = F(size=9, italic=True, color="7A4F00")
        if COLS[i - 1][2] != "formula":
            ws.cell(row=4, column=i).fill = PatternFill("solid", fgColor="FBF1DC")

    demo_rows = demo_cases() if demo else []
    for k in range(FIRST, LAST + 1):
        vals = demo_rows[k - FIRST] if k - FIRST < len(demo_rows) else None
        write_row(k, vals)

    ws.freeze_panes = "B5"
    ws.auto_filter.ref = f"A3:{get_column_letter(len(COLS))}{LAST}"

    # formato condicional
    red = PatternFill("solid", fgColor="F8E4E4")
    green = PatternFill("solid", fgColor="E4F2E9")
    amber = PatternFill("solid", fgColor="FBF1DC")
    pl = L["Plazo"]
    ws.conditional_formatting.add(f"{pl}{FIRST}:{pl}{LAST}",
                                  FormulaRule(formula=[f'LEFT({pl}{FIRST},5)="Fuera"'], fill=red, font=Font(color="9B2226", bold=True)))
    ws.conditional_formatting.add(f"{pl}{FIRST}:{pl}{LAST}",
                                  FormulaRule(formula=[f'OR({pl}{FIRST}="En plazo",{pl}{FIRST}="Pendiente en plazo")'], fill=green))
    for nm in ("Riesgo EAU sugerido", "Riesgo EAU validado"):
        cl = L[nm]
        rg = f"{cl}{FIRST}:{cl}{LAST}"
        ws.conditional_formatting.add(rg, FormulaRule(formula=[f'OR({cl}{FIRST}="Alto",{cl}{FIRST}="Muy alto")'], fill=red))
        ws.conditional_formatting.add(rg, FormulaRule(formula=[f'{cl}{FIRST}="Intermedio"'], fill=amber))
        ws.conditional_formatting.add(rg, FormulaRule(formula=[f'{cl}{FIRST}="Bajo"'], fill=green))
    al = L["Alternativa a quirófano"]
    ws.conditional_formatting.add(f"{al}{FIRST}:{al}{LAST}",
                                  FormulaRule(formula=[f'{al}{FIRST}="Valorar consulta"'], fill=PatternFill("solid", fgColor="E6EEF9"), font=Font(bold=True, color="1D4F91")))
    # discordancia riesgo sugerido vs validado / re-RTU
    rs, rv = L["Riesgo EAU sugerido"], L["Riesgo EAU validado"]
    ws.conditional_formatting.add(f"{rv}{FIRST}:{rv}{LAST}",
                                  FormulaRule(formula=[f'AND({rv}{FIRST}<>"",OR({rs}{FIRST}="Bajo",{rs}{FIRST}="Intermedio",{rs}{FIRST}="Alto",{rs}{FIRST}="Muy alto"),{rv}{FIRST}<>{rs}{FIRST})'],
                                              border=Border(left=Side(style="thick", color="9B2226"), right=Side(style="thick", color="9B2226"))))

    # ---------------- Seguimiento
    SEG = [("ID paciente", 12, "id"), ("Fecha", 12, "date"), ("Evento", 22, "Evento"),
           ("¿Primera cistoscopia tras RTU?", 13, "SiNo"), ("Resultado", 24, "Resultado"),
           ("Registra", 9, "Registra"), ("Observaciones (SIN datos identificativos)", 34, "text")]
    wsf["A1"] = f"REGISTRO CVNMI · SEGUIMIENTO E INSTILACIONES · {VERSION}"
    wsf["A1"].font = F(bold=True, size=13, color="12304A")
    wsf["A2"] = "Una fila por evento (cistoscopia, citología, cada dosis de BCG/QT, procedimiento en consulta). Fila 4 = ejemplo."
    wsf["A2"].font = F(italic=True, size=9, color="9B2226")
    for i, (h, w, kind) in enumerate(SEG, 1):
        col = get_column_letter(i)
        header_cell(wsf[f"{col}3"], h, "1D4F91", 9)
        wsf.column_dimensions[col].width = w
        rng = f"{col}4:{col}{LAST}"
        if kind in LISTAS:
            dv = DataValidation(type="list", formula1=list_ref(kind), allow_blank=True, showErrorMessage=True,
                                error="Elija un valor del desplegable.")
        elif kind == "id":
            dv = DataValidation(type="custom", formula1=f'AND(LEFT({col}4,3)="UV-",LEN({col}4)=7)', showErrorMessage=True,
                                error="Formato UV-0001.")
        elif kind == "date":
            dv = DataValidation(type="date", operator="between", formula1="DATE(2015,1,1)", formula2="DATE(2040,12,31)",
                                showErrorMessage=True, error="Fecha dd/mm/aaaa.")
        else:
            dv = None
        if dv:
            wsf.add_data_validation(dv)
            dv.add(rng)
    wsf.row_dimensions[3].height = 40
    ej = ["UV-0000", dt.date(2027, 2, 24), "Cistoscopia flexible", "Sí", "Normal", "ADJ1", "EJEMPLO SINTÉTICO"]
    seg_rows = demo_followup() if demo else []
    for r in range(4, LAST + 1):
        vals = ej if r == 4 else (seg_rows[r - FIRST] if 0 <= r - FIRST < len(seg_rows) else None)
        for i in range(1, len(SEG) + 1):
            cell = wsf.cell(row=r, column=i)
            cell.border = BORDER
            cell.font = F(size=9, italic=(r == 4), color="7A4F00" if r == 4 else "000000")
            if r == 4:
                cell.fill = PatternFill("solid", fgColor="FBF1DC")
            if vals:
                cell.value = vals[i - 1]
            if SEG[i - 1][2] == "date":
                cell.number_format = "dd/mm/yyyy"
    wsf.freeze_panes = "B5"
    wsf.auto_filter.ref = f"A3:G{LAST}"

    # ---------------- Panel
    E = lambda n: f"Episodios!${L[n]}${FIRST}:${L[n]}${LAST}"
    S = lambda col: f"Seguimiento!${col}${FIRST}:${col}${LAST}"
    wsp["A1"] = "PANEL DE INDICADORES · REGISTRO CVNMI"
    wsp["A1"].font = F(bold=True, size=14, color="12304A")
    wsp["A2"] = "Todo calculado automáticamente; no contiene datos individuales. Columna D (amarilla): estándar que fije el servicio."
    wsp["A2"].font = F(italic=True, size=9)
    for col, w in zip("ABCDE", (52, 14, 12, 14, 60)):
        wsp.column_dimensions[col].width = w
    row = 4

    def section(title, color):
        nonlocal row
        row += 1
        for col in "ABCDE":
            header_cell(wsp[f"{col}{row}"], "", color, 10)
        wsp[f"A{row}"].value = title
        wsp[f"A{row}"].alignment = Alignment(horizontal="left", vertical="center")
        wsp[f"B{row}"].value, wsp[f"C{row}"].value, wsp[f"D{row}"].value, wsp[f"E{row}"].value = "Valor", "n / denom.", "Estándar", "Nota"
        row += 1

    def ind(label, value, denom=None, pct=False, note="", std=True):
        nonlocal row
        wsp[f"A{row}"] = label
        wsp[f"B{row}"] = value
        if denom:
            wsp[f"C{row}"] = denom
        wsp[f"B{row}"].number_format = "0.0%" if pct else "0.0" if "AVERAGE" in value else "0"
        wsp[f"E{row}"] = note
        if std and pct:
            wsp[f"D{row}"].fill = YELLOW
            wsp[f"D{row}"].number_format = "0%"
            wsp[f"D{row}"].font = F(color="0000FF", size=10)
        for col in "ABCE":
            wsp[f"{col}{row}"].font = F(size=10, bold=(col == "B"))
        wsp[f"E{row}"].font = F(size=8, italic=True, color="56636F")
        wsp[f"E{row}"].alignment = Alignment(wrap_text=True, vertical="top")
        for col in "ABCDE":
            wsp[f"{col}{row}"].border = BORDER
        row += 1

    pct = lambda num, den: f"=IFERROR(({num})/({den}),\"\")"
    fi, fr, dest = E("Fecha indicación"), E("Fecha realización"), E("Destino decidido")
    section("1 · LISTA DE ESPERA", "0B6E66")
    ind("Episodios registrados", f"=COUNTA({E('ID paciente')})")
    ind("Pacientes distintos", f'=SUMPRODUCT(({E("ID paciente")}<>"")/COUNTIF({E("ID paciente")},{E("ID paciente")}&""))')
    ind("Pendientes de RTU en quirófano (hoy)",
        f'=SUMPRODUCT(({fi}<>"")*({fr}="")*(({dest}="")+({dest}="RTU en quirófano")))')
    ind("Pendientes fuera de plazo", f'=COUNTIF({E("Plazo")},"Fuera de plazo (pendiente)")',
        note="Plazo piloto: 30 días para todas las prioridades (hoja Listas AE3:AE5).")
    for p in ("Alta", "Media", "Baja"):
        ind(f"Días medios hasta realización · prioridad {p}",
            f'=IFERROR(AVERAGEIFS({E("Días en lista")},{E("Prioridad asignada")},"{p}",{fr},"<>"),"")',
            denom=f'=COUNTIFS({E("Prioridad asignada")},"{p}",{fr},"<>")')
    inpl, fuera = f'COUNTIF({E("Plazo")},"En plazo")', f'COUNTIF({E("Plazo")},"Fuera de plazo")'
    ind("Realizados dentro de plazo", pct(inpl, f"{inpl}+{fuera}"), denom=f"={inpl}+{fuera}", pct=True)
    ps, pa = E("Prioridad sugerida"), E("Prioridad asignada")
    ind("Concordancia prioridad sugerida (regla) vs asignada",
        pct(f'SUMPRODUCT(({ps}<>"")*({pa}<>"")*({ps}={pa}))', f'SUMPRODUCT(({ps}<>"")*({pa}<>""))'),
        denom=f'=SUMPRODUCT(({ps}<>"")*({pa}<>""))', pct=True,
        note="Discordancias = casos para revisar en sesión (docencia IA / ajuste de la regla).")

    section("2 · DESCARGA DEL QUIRÓFANO", "7A4F00")
    alt = E("Alternativa a quirófano")
    ind("Indicaciones con perfil 'Valorar consulta'", f'=COUNTIF({alt},"Valorar consulta")')
    nalt = (f'SUMPRODUCT(({alt}="Valorar consulta")*(({dest}="Fulguración en consulta")+'
            f'({dest}="Quimioablación")+({dest}="Vigilancia activa")))')
    ind("… de ellas, resueltas sin quirófano", pct(nalt, f'COUNTIF({alt},"Valorar consulta")'),
        denom=f"={nalt}", pct=True, note="Fulguración, quimioablación o vigilancia activa.")
    ind("Indicaciones con AP no tumoral", pct(f'COUNTIF({E("Resultado AP")},"No tumoral")',
                                            f'COUNTA({E("Resultado AP")})-COUNTIF({E("Resultado AP")},"Pendiente")'),
        denom=f'=COUNTIF({E("Resultado AP")},"No tumoral")', pct=True, note="Proporción alta = revisar criterios de indicación.")
    ri, re_ = E("Re-RTU indicada"), E("Re-RTU por criterio EAU")
    ind("Re-RTU indicadas", f'=COUNTIF({ri},"Sí")')
    ind("Re-RTU indicadas SIN criterio EAU", f'=SUMPRODUCT(({ri}="Sí")*({re_}="No"))',
        note="Candidatas a evitarse si se confirma. Criterio: incompleta, pT1 o sin detrusor (salvo TaLG).")
    ind("Re-RTU con criterio EAU NO indicadas", f'=SUMPRODUCT(({ri}="No")*({re_}="Sí"))', note="Posible infratratamiento.")

    section("3 · CALIDAD DE LA RTU", "1D4F91")
    det = E("Detrusor en muestra")
    ind("Detrusor presente en la muestra", pct(f'COUNTIF({det},"Sí")', f'COUNTIF({det},"Sí")+COUNTIF({det},"No")'),
        denom=f'=COUNTIF({det},"Sí")+COUNTIF({det},"No")', pct=True)
    rc = E("Resección completa")
    ind("Resección completa", pct(f'COUNTIF({rc},"Sí")', f'COUNTA({rc})'), denom=f"=COUNTA({rc})", pct=True)
    ip = E("Instilación postop. inmediata")
    ind("Instilación postoperatoria inmediata (excluye contraindicadas/no aplica)",
        pct(f'COUNTIF({ip},"Sí")', f'COUNTIF({ip},"Sí")+COUNTIF({ip},"No – otro motivo")'),
        denom=f'=COUNTIF({ip},"Sí")+COUNTIF({ip},"No – otro motivo")', pct=True)
    tq = E("Técnica")
    ind("Resección en bloque", pct(f'COUNTIF({tq},"En bloque")', f'COUNTA({tq})'), denom=f"=COUNTA({tq})", pct=True, std=False)
    cp = E("Complicación")
    ind("Complicaciones (cualquiera)", pct(f'COUNTA({cp})-COUNTIF({cp},"Ninguna")', f'COUNTA({cp})'),
        denom=f'=COUNTA({cp})-COUNTIF({cp},"Ninguna")', pct=True)
    pc, rs_ = S("D"), S("E")
    ind("Recidiva en la primera cistoscopia tras RTU",
        pct(f'COUNTIFS({pc},"Sí",{rs_},"Recidiva confirmada")+COUNTIFS({pc},"Sí",{rs_},"Progresión")', f'COUNTIF({pc},"Sí")'),
        denom=f'=COUNTIF({pc},"Sí")', pct=True, note="Marcador indirecto de calidad de la RTU inicial.")

    section("4 · RIESGO EAU Y AUDITORÍA DE LA IA", "9B2226")
    rv_, rsg = E("Riesgo EAU validado"), E("Riesgo EAU sugerido")
    risk_first = row
    for g in ("Bajo", "Intermedio", "Alto", "Muy alto"):
        ind(f"Riesgo validado: {g}", f'=COUNTIF({rv_},"{g}")', std=False)
    ind("Concordancia riesgo sugerido (fórmula) vs validado",
        pct(f'SUMPRODUCT(({rv_}<>"")*({rsg}={rv_}))',
            f'SUMPRODUCT(({rv_}<>"")*(({rsg}="Bajo")+({rsg}="Intermedio")+({rsg}="Alto")+({rsg}="Muy alto")))'),
        denom=f'=SUMPRODUCT(({rv_}<>"")*(({rsg}="Bajo")+({rsg}="Intermedio")+({rsg}="Alto")+({rsg}="Muy alto")))',
        pct=True, note="Discordancias marcadas con borde rojo en Episodios. Material para sesión docente.")
    bcg_toxi = f'COUNTIF({rs_},"Suspendido – toxicidad")'
    ev = S("C")
    ind("Dosis de BCG registradas", f'=COUNTIF({ev},"BCG inducción (dosis)")+COUNTIF({ev},"BCG mantenimiento (dosis)")', std=False)
    ind("Instilaciones suspendidas por desabastecimiento", f'=COUNTIF({rs_},"Suspendido – desabastecimiento")', std=False)
    ind("Instilaciones suspendidas por toxicidad", f"={bcg_toxi}", std=False)

    ch = BarChart()
    ch.type = "bar"
    ch.title = "Riesgo EAU validado"
    ch.add_data(Reference(wsp, min_col=2, min_row=risk_first, max_row=risk_first + 3), titles_from_data=False)
    ch.set_categories(Reference(wsp, min_col=1, min_row=risk_first, max_row=risk_first + 3))
    ch.legend = None
    ch.roundedCorners = False
    ch.title.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.height, ch.width = 6, 12
    wsp.add_chart(ch, "G5")
    wsp.freeze_panes = "A4"

    # ---------------- Diccionario
    header_cell(wsd["A1"], "Variable", "12304A")
    header_cell(wsd["B1"], "Sección", "12304A")
    header_cell(wsd["C1"], "Tipo / valores", "12304A")
    header_cell(wsd["D1"], "Definición", "12304A")
    for col, w in zip("ABCD", (30, 18, 50, 80)):
        wsd.column_dimensions[col].width = w
    for i, (name, sec, kind, _, desc) in enumerate(COLS, 2):
        tipo = ("Automático (fórmula)" if kind == "formula" else " | ".join(LISTAS[kind]) if kind in LISTAS
                else {"id": "Texto UV-0000", "date": "Fecha", "year": "Año (4 cifras)", "int": "Entero", "text": "Texto libre"}[kind])
        for j, v in enumerate((name, sec, tipo, desc), 1):
            cl = wsd.cell(row=i, column=j, value=v)
            cl.font = F(size=9)
            cl.alignment = Alignment(wrap_text=True, vertical="top")
            cl.border = BORDER
    wsd.freeze_panes = "A2"

    # ---------------- LEEME
    ws_leeme.column_dimensions["A"].width = 110
    lines = [
        ("REGISTRO CVNMI · LISTA DE RTU VESICAL · URO-VEJIGA 360 · " + VERSION, dict(bold=True, size=14, color="12304A")),
        ("Auditoría prospectiva de calidad y de carga asistencial. Servicio de Urología.", dict(italic=True)),
        ("", {}),
        ("PRIVACIDAD (RGPD) — LEER ANTES DE USAR", dict(bold=True, color="9B2226")),
        ("• Este libro contiene datos SEUDONIMIZADOS (no anónimos): siguen siendo datos personales.", {}),
        ("• Identificador: UV-0001, UV-0002… La tabla UV ↔ NHC se guarda APARTE, en carpeta de red del hospital con acceso restringido.", {}),
        ("• Nunca: nombre, NHC, DNI, CIP, fecha de nacimiento completa ni texto libre identificativo.", {}),
        ("• A la IA solo se envían exportaciones de Episodios/Seguimiento SIN la tabla de claves, o el Panel (agregado).", {}),
        ("• Antes de explotar o publicar: informar al Delegado de Protección de Datos y valorar el CEIm.", {}),
        ("", {}),
        ("CÓMO SE RELLENA (≈1-2 minutos por episodio)", dict(bold=True, color="0B6E66")),
        ("1. Al indicar la RTU: crear fila en Episodios → datos de paciente + bloque Indicación + Prioridad asignada + Destino.", {}),
        ("2. Tras la RTU: fecha de realización, bloque RTU; corregir nº/tamaño con el hallazgo intraoperatorio.", {}),
        ("3. Con la anatomía patológica: bloque AP → revisar el riesgo sugerido y escribir el RIESGO VALIDADO y la re-RTU.", {}),
        ("4. Cada cistoscopia, citología o dosis de instilación: una fila en Seguimiento.", {}),
        ("5. Recidiva que vuelve a lista = NUEVA fila en Episodios (mismo ID, Nº episodio +1).", {}),
        ("Celdas blancas = rellenar con desplegable · Gris con ⚙ = automático, no tocar · Amarillo = objetivos editables.", dict(italic=True)),
        ("Pasa el ratón por cada cabecera para ver su definición. Hoja Diccionario = definición de todas las variables.", dict(italic=True)),
        ("", {}),
        ("REGLAS AUTOMÁTICAS (apoyo, no sustituyen el juicio clínico)", dict(bold=True, color="7A4F00")),
        ("• Prioridad sugerida ALTA: sólido, plano/sospecha CIS, mixto, citología positiva, ≥3 cm, alto grado/CIS previo o re-RTU.", {}),
        ("• Prioridad sugerida BAJA y 'Valorar consulta': recidiva papilar <1 cm, <8 lesiones, bajo grado previo, citología no positiva.", {}),
        ("  Base: EAU NMIBC — fulguración en consulta o vigilancia activa en recidivas pequeñas de bajo grado (recomendación débil). ", {}),
        ("• Riesgo EAU sugerido: grupos EAU 2021 (OMS 2004/2022) para tumores PRIMARIOS; factores: edad >70, múltiple, ≥3 cm.", {}),
        ("  Variante histológica o ILV → muy alto. Recidivas: clasificar manualmente. Sin CIS de uretra prostática (no se registra).", {}),
        ("• Re-RTU por criterio EAU: resección incompleta o dudosa, pT1, o sin detrusor (salvo TaLG/PUNLMP y CIS aislado).", {}),
        ("• Plazo objetivo en el PILOTO: 30 días para todas las prioridades (hoja Listas). Decisión del servicio, no de una guía.", {}),
        ("• Verificar estas reglas contra el texto completo EAU NMIBC 2026 antes de usar los indicadores.", dict(bold=True)),
        ("", {}),
        ("INSTILACIONES (v0.3)", dict(bold=True, color="6A3D8F")),
        ("• Hoja Instilaciones: una fila por plan (BCG/MMC). Toma AP y riesgo de Episodios por código + nº episodio y calcula el calendario.", {}),
        ("• BCG: inducción 6 semanales + mantenimiento SWOG (meses 3, 6, 12, 18, 24, 30, 36). 1 año (intermedio) o 3 años (alto). Propuesta EAU para validar.", {}),
        ("• MMC: el esquema lo define el servicio en Listas (AH3-AH4); vacío hasta entonces.", {}),
        ("• Cada dosis administrada o suspendida se registra en Seguimiento → cumplimiento y 'BCG adecuado' (FDA 2018/IBCG: ≥5/6 + ≥2/3).", {}),
        ("• Hoja Ficha_paciente: escribir código y episodio → calendario imprimible SIN nombre (se escribe a mano). Fechas orientativas.", {}),
        ("", {}),
        ("Estado: prototipo " + VERSION + " sin validación. Herramienta de auditoría, no producto sanitario.", dict(italic=True, color="9B2226")),
    ]
    for i, (t, st) in enumerate(lines, 1):
        ws_leeme[f"A{i}"] = t
        ws_leeme[f"A{i}"].font = F(**({"size": 10} | st))
        ws_leeme[f"A{i}"].alignment = Alignment(wrap_text=True)

    # colores de pestañas
    for sh, col in ((ws_leeme, "12304A"), (ws, "0B6E66"), (wsf, "1D4F91"), (wsp, "9B2226"), (wsd, "56636F"), (wsl, "B6C3CC")):
        sh.sheet_properties.tabColor = col
    import os
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from instilaciones import add_instilaciones
    add_instilaciones(wb, L, list_ref, demo, F, BORDER, header_cell, FIRST, LAST, VERSION)
    wb.active = 1
    out = f"registro/Registro_CVNMI_{VERSION}{'_DEMO' if demo else ''}.xlsx"
    wb.save(out)
    print(out)


# ----------------------------------------------------------------- casos sintéticos (ficticios)
def demo_cases():
    d = dt.date
    rows = []

    def case(id_, ep, yb, sx, fi, tipo, mot, ant, cit, ntu, tam, asp, pa, dest, fr=None, tec=None, rc=None, ipop=None,
             ap=None, pt=None, gr=None, cis=None, det=None, var=None, rv=None, ri=None, plan=None, reg="R2"):
        rows.append({
            "ID paciente": id_, "Nº episodio": ep, "Origen datos": "Prospectivo", "Registra": reg,
            "Año nacimiento": yb, "Sexo": sx, "Tabaco": "Exfumador", "Fecha indicación": fi, "Tipo indicación": tipo,
            "Motivo": mot, "Antecedente tumoral": ant, "Citología": cit, "Nº tumores": ntu, "Tamaño mayor": tam,
            "Aspecto": asp, "Prioridad asignada": pa, "Destino decidido": dest, "Fecha realización": fr,
            "Técnica": tec, "Imagen": "Luz blanca" if tec else None, "Resección completa": rc,
            "Instilación postop. inmediata": ipop, "Complicación": "Ninguna" if tec else None,
            "Resultado AP": ap, "pT": pt, "Grado OMS 2004/2022": gr, "CIS concomitante": cis,
            "Detrusor en muestra": det, "Variante / ILV": var, "Riesgo EAU validado": rv,
            "Re-RTU indicada": ri, "Plan adyuvante": plan,
        })

    case("UV-0001", 1, 1948, "Hombre", d(2026, 9, 1), "Primera", "Hematuria", "Ninguno (primario)", "Negativa", "Único", "1-2,9 cm", "Papilar", "Media", "RTU en quirófano",
         d(2026, 9, 25), "En bloque", "Sí", "Sí", "Carcinoma urotelial", "pTa", "Bajo grado", "No", "Sí", "No", "Bajo", "No", "Ninguno")
    case("UV-0002", 1, 1956, "Hombre", d(2026, 9, 3), "Primera", "Hematuria", "Ninguno (primario)", "Positiva alto grado", "2-7", "≥3 cm", "Sólido", "Alta", "RTU en quirófano",
         d(2026, 9, 15), "Convencional", "Sí", "No – contraindicada", "Carcinoma urotelial", "pT1", "Alto grado", "No", "Sí", "No", "Alto", "Sí", "BCG")
    case("UV-0003", 1, 1962, "Mujer", d(2026, 9, 10), "Recidiva", "Cistoscopia de control", "Bajo grado previo", "Negativa", "Único", "<1 cm", "Papilar", "Baja", "Fulguración en consulta",
         d(2026, 10, 5), reg="ADJ1")
    case("UV-0004", 1, 1950, "Hombre", d(2026, 9, 12), "Recidiva", "Cistoscopia de control", "Bajo grado previo", "Negativa", "2-7", "<1 cm", "Papilar", "Media", "RTU en quirófano",
         d(2026, 11, 20), "Convencional", "Sí", "Sí", "Carcinoma urotelial", "pTa", "Bajo grado", "No", "No", "No", "Intermedio", "No", "QT intravesical")
    case("UV-0005", 1, 1944, "Hombre", d(2026, 9, 20), "Primera", "Hallazgo en imagen", "Ninguno (primario)", "Atípica", "≥8", "≥3 cm", "Papilar", "Alta", "RTU en quirófano",
         d(2026, 10, 2), "Convencional", "Dudoso", "No – otro motivo", "Carcinoma urotelial", "pTa", "Alto grado", "Sí", "No", "No", "Muy alto", "Sí", "BCG")
    case("UV-0002", 2, 1956, "Hombre", d(2026, 9, 16), "Re-RTU", "Otro", "Alto grado o CIS previo", "No realizada", "No visible", "No aplica", "No aplica", "Alta", "RTU en quirófano",
         d(2026, 10, 20), "Convencional", "Sí", "No aplica", "No tumoral", reg="R4")
    case("UV-0006", 1, 1971, "Mujer", d(2026, 10, 1), "Primera", "Hematuria", "Ninguno (primario)", "Negativa", "Único", "<1 cm", "Papilar", "Media", "RTU en quirófano",
         d(2026, 11, 4), "En bloque", "Sí", "Sí", "Carcinoma urotelial", "pTa", "Bajo grado", "No", "No", "No", "Bajo", "Sí", "Ninguno")
    case("UV-0007", 1, 1953, "Hombre", d(2026, 10, 6), "Recidiva", "Cistoscopia de control", "Bajo grado previo", "Negativa", "Único", "<1 cm", "Papilar", "Media", "RTU en quirófano",
         d(2026, 11, 28), "Convencional", "Sí", "Sí", "Carcinoma urotelial", "pTa", "Bajo grado", "No", "Sí", "No", "Bajo", "No", "Ninguno")
    case("UV-0008", 1, 1940, "Hombre", d(2026, 10, 15), "Primera", "Hematuria", "Ninguno (primario)", "Negativa", "Único", "1-2,9 cm", "Papilar", "Media", "RTU en quirófano")
    case("UV-0009", 1, 1958, "Mujer", d(2026, 10, 20), "Primera", "Citología positiva", "Ninguno (primario)", "Positiva alto grado", "No visible", "No aplica", "Plano / sospecha CIS", "Alta", "RTU en quirófano")
    case("UV-0010", 1, 1966, "Hombre", d(2026, 11, 3), "Recidiva", "Cistoscopia de control", "Bajo grado previo", "Negativa", "Único", "<1 cm", "Papilar", "Baja", "RTU en quirófano")
    case("UV-0011", 1, 1949, "Hombre", d(2026, 11, 10), "Primera", "Hematuria", "Ninguno (primario)", "Negativa", "2-7", "1-2,9 cm", "Papilar", "Media", "RTU en quirófano")
    case("UV-0012", 1, 1960, "Hombre", d(2026, 8, 20), "Recidiva", "Cistoscopia de control", "Bajo grado previo", "Negativa", "Único", "<1 cm", "Papilar", "Baja", "Vigilancia activa", reg="ADJ2")
    return rows


def demo_followup():
    d = dt.date
    return [
        ["UV-0001", d(2026, 12, 4), "Cistoscopia flexible", "Sí", "Normal", "ADJ1", ""],
        ["UV-0002", d(2026, 11, 3), "BCG inducción (dosis)", "No", "Dosis administrada", "ADJ2", ""],
        ["UV-0002", d(2026, 11, 10), "BCG inducción (dosis)", "No", "Dosis administrada", "ADJ2", ""],
        ["UV-0002", d(2026, 11, 17), "BCG inducción (dosis)", "No", "Suspendido – desabastecimiento", "ADJ2", ""],
        ["UV-0005", d(2026, 11, 5), "BCG inducción (dosis)", "No", "Suspendido – toxicidad", "ADJ1", ""],
        ["UV-0003", d(2026, 12, 3), "Cistoscopia flexible", "Sí", "Recidiva confirmada", "R3", ""],
    ]


if __name__ == "__main__":
    build(demo="--demo" in sys.argv)
