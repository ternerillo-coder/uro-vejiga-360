"""Módulo de instilaciones (v0.3): hoja Instilaciones enlazada con Episodios, ficha imprimible para el paciente
y bloque de indicadores en el Panel. Lo invoca build_registro.build()."""
import datetime as dt
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

# Mantenimiento BCG tipo SWOG: 3 dosis semanales a los meses 3, 6, 12, 18, 24, 30 y 36 desde el inicio de la inducción.
BCG_MESES = [3, 6, 12, 18, 24, 30, 36]
NDOSIS = 6 + 3 * len(BCG_MESES)  # 27
ESQUEMAS = ["BCG inducción + mant. 1 año", "BCG inducción + mant. 3 años", "BCG solo inducción",
            "MMC esquema del servicio", "Otro (fechas a mano)"]
ESTADOS = ["Programado", "En inducción", "En mantenimiento", "Completado", "Suspendido – toxicidad",
           "Suspendido – desabastecimiento", "Suspendido – recidiva/progresión", "Suspendido – otro"]
FARMACOS = ["BCG", "MMC", "Gemcitabina", "Otro"]
WD = '"lunes","martes","miércoles","jueves","viernes","sábado","domingo"'


def bcg_label(i):
    if i <= 6:
        return f"Inducción · semana {i}"
    b, j = divmod(i - 7, 3)
    return f"Mantenimiento mes {BCG_MESES[b]} · dosis {j + 1}/3"


def add_instilaciones(wb, L, list_ref, demo, F, BORDER, header_cell, FIRST, LAST, version):
    GRAY = PatternFill("solid", fgColor="EEF1F3")
    YEL = PatternFill("solid", fgColor="FFF7CC")
    wsl = wb["Listas"]
    # parámetros MMC (editables, vacíos a propósito)
    header_cell(wsl["AG2"], "Parámetro MMC", "9B2226", 9)
    header_cell(wsl["AH2"], "Valor", "9B2226", 9)
    wsl["AG3"], wsl["AG4"] = "Nº dosis de inducción (semanales)", "Nº dosis de mantenimiento (mensuales)"
    for c in ("AH3", "AH4"):
        wsl[c].fill = YEL
        wsl[c].font = F(color="0000FF")
    wsl["AH3"].comment = Comment("Vacío a propósito: el servicio define su esquema de MMC. "
                                 "La guía EAU no fija un esquema óptimo de QT intravesical.", "URO-VEJIGA 360")
    wsl["AG6"] = "BCG: inducción 6 semanales + mantenimiento SWOG (3 dosis semanales a los meses " + \
                 ", ".join(map(str, BCG_MESES)) + "). Propuesta EAU para validar por el servicio."
    wsl["AG6"].font = F(italic=True, size=9)
    wsl.column_dimensions["AG"].width = 36
    wsl.column_dimensions["AH"].width = 8
    N_IND, N_MANT = "Listas!$AH$3", "Listas!$AH$4"

    # ------------------------------------------------ hoja Instilaciones
    idx = wb.sheetnames.index("Seguimiento") + 1
    ws = wb.create_sheet("Instilaciones", idx)
    ws.sheet_properties.tabColor = "6A3D8F"
    ws["A1"] = f"INSTILACIONES · PLAN, CALENDARIO Y CUMPLIMIENTO · {version}"
    ws["A1"].font = F(bold=True, size=13, color="12304A")
    ws["A2"] = ("Una fila por plan de tratamiento. El paciente debe existir en Episodios (mismo código y nº de episodio). "
                "Cada dosis administrada o suspendida se registra en Seguimiento. Gris = automático.")
    ws["A2"].font = F(italic=True, size=9, color="9B2226")
    cols = [("ID paciente", 12, "id"), ("Nº episodio", 8, "int"), ("Fármaco", 11, FARMACOS),
            ("Esquema", 24, ESQUEMAS), ("Fecha inicio inducción", 12, "date"), ("Estado", 20, ESTADOS),
            ("Riesgo EAU validado ⚙", 11, "f"), ("pT ⚙", 9, "f"), ("Grado ⚙", 10, "f"), ("CIS ⚙", 6, "f"),
            ("Coherencia riesgo-fármaco ⚙", 24, "f"), ("Inducción administradas ⚙", 10, "f"),
            ("Mantenimiento administradas ⚙", 12, "f"), ("BCG adecuado ⚙", 16, "f"), ("Próxima dosis ⚙", 12, "f")]
    for i in range(1, NDOSIS + 1):
        cols.append((f"Dosis {i} ⚙", 11, "dose"))
    cols.append(("Clave ⚙", 12, "f"))
    C = {name: get_column_letter(i) for i, (name, _, _) in enumerate(cols, 1)}
    for i, (name, w, kind) in enumerate(cols, 1):
        col = get_column_letter(i)
        color = "6A3D8F" if kind not in ("f", "dose") else "56636F"
        header_cell(ws[f"{col}3"], name, color, 9)
        ws.column_dimensions[col].width = w
    ws.row_dimensions[3].height = 54
    ws[f"{C['Dosis 1 ⚙']}3"].comment = Comment(
        "BCG: dosis 1-6 = inducción semanal; 7-27 = mantenimiento (3 semanales en los meses 3, 6, 12, 18, 24, 30, 36 "
        "desde el inicio, el mismo día de la semana que la inducción; NO considera festivos). "
        "MMC: según hoja Listas (AH3-AH4). Fechas ORIENTATIVAS: enfermería confirma cada cita.", "URO-VEJIGA 360", width=300, height=150)
    ws[f"{C['BCG adecuado ⚙']}3"].comment = Comment(
        "Definición FDA (2018) / IBCG de BCG adecuado: ≥5 de 6 dosis de inducción y ≥2 de 3 dosis del primer "
        "mantenimiento. Aquí se aproxima contando dosis de mantenimiento registradas.", "URO-VEJIGA 360", width=280, height=110)

    # validaciones
    def dv_add(dv, col):
        ws.add_data_validation(dv)
        dv.add(f"{col}{FIRST}:{col}{LAST}")
    epA = f"Episodios!${L['ID paciente']}${FIRST}:${L['ID paciente']}${LAST}"
    dv_add(DataValidation(type="custom", formula1=f'COUNTIF({epA},A{FIRST})>0', showErrorMessage=True,
                          errorTitle="Paciente no registrado", error="Ese código no existe en Episodios. Regístralo primero."), "A")
    dv_add(DataValidation(type="whole", operator="between", formula1="1", formula2="99", showErrorMessage=True), "B")
    for name, opts in (("Fármaco", FARMACOS), ("Esquema", ESQUEMAS), ("Estado", ESTADOS)):
        dv_add(DataValidation(type="list", formula1='"' + ",".join(opts) + '"', allow_blank=True, showErrorMessage=True,
                              error="Elija un valor del desplegable."), C[name])
    dv_add(DataValidation(type="date", operator="between", formula1="DATE(2015,1,1)", formula2="DATE(2040,12,31)",
                          showErrorMessage=True, error="Fecha dd/mm/aaaa."), C["Fecha inicio inducción"])

    seg = lambda c: f"Seguimiento!${c}${FIRST}:${c}${LAST}"
    ep = lambda n: f"Episodios!${L[n]}$4:${L[n]}${LAST}"  # incluye la fila de ejemplo
    d1, dN = C["Dosis 1 ⚙"], C[f"Dosis {NDOSIS} ⚙"]

    def row_formulas(r):
        a, b, far, esq, ini = f"A{r}", f"B{r}", f"{C['Fármaco']}{r}", f"{C['Esquema']}{r}", f"{C['Fecha inicio inducción']}{r}"
        key = f"{C['Clave ⚙']}{r}"
        m = f"MATCH({key},{ep('Clave episodio')},0)"
        look = lambda n: f'=IF({key}="","",IFERROR(INDEX({ep(n)},{m})&"","no encontrado"))'
        rv = f"{C['Riesgo EAU validado ⚙']}{r}"
        st = f"{C['Estado']}{r}"
        ev_i = f'IF({far}="BCG","BCG inducción (dosis)","QT intravesical inducción (dosis)")'
        ev_m = f'IF({far}="BCG","BCG mantenimiento (dosis)","QT intravesical mantenimiento (dosis)")'
        cnt = lambda ev: (f'=IF(OR({a}="",{ini}=""),"",COUNTIFS({seg("A")},{a},{seg("C")},{ev},{seg("E")},'
                          f'"Dosis administrada",{seg("B")},">="&{ini}))')
        ki, km = f"{C['Inducción administradas ⚙']}{r}", f"{C['Mantenimiento administradas ⚙']}{r}"
        f = {
            "Clave ⚙": f'=IF(OR({a}="",{b}=""),"",{a}&"#"&{b})',
            "Riesgo EAU validado ⚙": look("Riesgo EAU validado"),
            "pT ⚙": look("pT"), "Grado ⚙": look("Grado OMS 2004/2022"), "CIS ⚙": look("CIS concomitante"),
            "Coherencia riesgo-fármaco ⚙": (
                f'=IF(OR({far}="",{key}=""),"",IF({rv}="","Falta riesgo validado",'
                f'IF(AND({far}="BCG",{rv}="Bajo"),"Revisar: BCG en bajo riesgo",'
                f'IF(AND({far}<>"BCG",OR({rv}="Alto",{rv}="Muy alto")),"Revisar: no BCG en alto riesgo (¿desabastecimiento?)",'
                f'IF({rv}="Muy alto","Muy alto: ¿cistectomía comentada?","OK")))))'),
            "Inducción administradas ⚙": cnt(ev_i),
            "Mantenimiento administradas ⚙": cnt(ev_m),
            "BCG adecuado ⚙": (f'=IF(OR({far}<>"BCG",{ki}=""),"",IF(AND({ki}>=5,{km}>=2),"Sí",'
                               f'IF({ki}>=5,"Inducción adecuada","No / en curso")))'),
            "Próxima dosis ⚙": (f'=IF({ini}="","",IF(OR(LEFT({st},9)="Suspendid",{st}="Completado"),"—",IF(AND({esq}="MMC esquema del servicio",N({N_IND})=0),"Definir esquema MMC en Listas",IF(_xlfn.MINIFS({d1}{r}:{dN}{r},{d1}{r}:{dN}{r},">="&TODAY())=0,'
                                f'"Sin dosis pendientes",_xlfn.MINIFS({d1}{r}:{dN}{r},{d1}{r}:{dN}{r},">="&TODAY())))))'),
        }
        lim = (f'IF({esq}="BCG inducción + mant. 3 años",36,IF({esq}="BCG inducción + mant. 1 año",12,0))')
        for i in range(1, NDOSIS + 1):
            if i <= 6:
                bcg = f"{ini}+7*{i - 1}"
            else:
                blk, j = divmod(i - 7, 3)
                mes = BCG_MESES[blk]
                bcg = f'IF({mes}<={lim},EDATE({ini},{mes})+MOD(WEEKDAY({ini})-WEEKDAY(EDATE({ini},{mes})),7)+7*{j},"")'
            mmc = (f'IF({i}<=N({N_IND}),{ini}+7*{i - 1},IF({i}<=N({N_IND})+N({N_MANT}),'
                   f'EDATE({ini},{i}-N({N_IND}))+7*(N({N_IND})-1)+MOD(WEEKDAY({ini})-WEEKDAY(EDATE({ini},{i}-N({N_IND}))),7),""))')
            f[f"Dosis {i} ⚙"] = (f'=IF({ini}="","",IF(LEFT({esq},3)="BCG",{bcg},'
                                 f'IF({esq}="MMC esquema del servicio",{mmc},"")))')
        return f

    demo_rows = {}
    if demo:
        d = dt.date
        demo_rows = {
            FIRST: ["UV-0002", 1, "BCG", "BCG inducción + mant. 3 años", d(2026, 11, 3), "Suspendido – desabastecimiento"],
            FIRST + 1: ["UV-0005", 1, "BCG", "BCG inducción + mant. 3 años", d(2026, 11, 5), "Suspendido – toxicidad"],
            FIRST + 2: ["UV-0004", 1, "MMC", "MMC esquema del servicio", d(2026, 12, 1), "En inducción"],
            FIRST + 3: ["UV-0006", 1, "BCG", "BCG inducción + mant. 1 año", d(2026, 12, 9), "En inducción"],
        }
    for r in range(4, LAST + 1):
        fm = row_formulas(r)
        vals = demo_rows.get(r)
        if r == 4:
            vals = ["UV-0000", 1, "BCG", "BCG inducción + mant. 1 año", dt.date(2026, 12, 14), "Programado"]
        for i, (name, _, kind) in enumerate(cols, 1):
            cell = ws.cell(r, i)
            cell.border = BORDER
            cell.font = F(size=9, italic=(r == 4), color="7A4F00" if r == 4 else "000000")
            if name in fm:
                cell.value = fm[name]
                cell.fill = GRAY
            elif vals and i <= len(vals):
                cell.value = vals[i - 1]
            if kind in ("date", "dose") or name == "Próxima dosis ⚙":
                cell.number_format = "dd/mm/yyyy"
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A3:{C['Clave ⚙']}{LAST}"
    red = PatternFill("solid", fgColor="F8E4E4")
    co = C["Coherencia riesgo-fármaco ⚙"]
    ws.conditional_formatting.add(f"{co}{FIRST}:{co}{LAST}", FormulaRule(formula=[f'LEFT({co}{FIRST},6)="Revisa"'], fill=red,
                                                                         font=Font(color="9B2226", bold=True)))
    ws.conditional_formatting.add(f"{co}{FIRST}:{co}{LAST}", FormulaRule(formula=[f'OR(LEFT({co}{FIRST},5)="Falta",LEFT({co}{FIRST},4)="Muy ")'],
                                                                         fill=PatternFill("solid", fgColor="FBF1DC")))
    st = C["Estado"]
    ws.conditional_formatting.add(f"{st}{FIRST}:{st}{LAST}", FormulaRule(formula=[f'LEFT({st}{FIRST},9)="Suspendid"'], fill=red))

    # ------------------------------------------------ Ficha del paciente (imprimible)
    fp = wb.create_sheet("Ficha_paciente", idx + 1)
    fp.sheet_properties.tabColor = "0B6E66"
    for col, w in zip("ABCDEF", (6, 34, 13, 12, 9, 30)):
        fp.column_dimensions[col].width = w
    fp["A1"] = "CALENDARIO DE INSTILACIONES"
    fp["A1"].font = F(bold=True, size=16, color="12304A")
    fp["B2"], fp["B3"], fp["B5"], fp["D5"], fp["B10"], fp["B11"] = "Servicio:", "Teléfono de contacto:", "Código:", "Episodio:", "Tratamiento:", "Inicio:"
    for c in ("B2", "B3", "B5", "D5", "B10", "B11"):
        fp[c].font = F(bold=True)
        fp[c].alignment = Alignment(horizontal="right")
    for rng in ("C2:F2", "C3:F3", "C10:F10"):
        fp.merge_cells(rng)
    fp["C2"] = "Servicio de Urología"
    for c in ("C2", "C3", "C5", "E5"):
        fp[c].fill = YEL
        fp[c].font = F(bold=True, size=12, color="0000FF")
    fp["C3"].comment = Comment("Enfermería: escriba aquí el teléfono de contacto de la unidad.", "URO-VEJIGA 360")
    fp["C5"] = "UV-0000"
    fp["E5"] = 1
    inst = lambda c: f"Instilaciones!${c}${4}:${c}${LAST}"   # incluye la fila de ejemplo
    fp["H5"] = f'=IFERROR(MATCH(C5&"#"&E5,{inst(C["Clave ⚙"])},0),"")'
    fp["H6"] = f'=IF(H5="","",INDEX({inst(C["Fármaco"])},H5))'
    for c in ("H5", "H6"):
        fp[c].font = F(color="FFFFFF", size=8)
    fp["A6"] = (f'=IF(C5="","",IF(H5="","⚠ No hay plan de instilación con ese código y episodio",'
                f'IF(AND(H6="MMC",N({N_IND})=0),"⚠ Defina el esquema de MMC en la hoja Listas (AH3-AH4)","")))')
    fp["A6"].font = F(bold=True, color="9B2226")
    fp["A8"] = "Nombre del paciente (escribir a mano):  ______________________________________________"
    fp["A8"].font = F(size=11)
    fp["C10"] = f'=IF(H5="","",H6&" · "&INDEX({inst(C["Esquema"])},H5))'
    fp["C11"] = f'=IF(H5="","",INDEX({inst(C["Fecha inicio inducción"])},H5))'
    fp["C11"].number_format = "dd/mm/yyyy"
    fp["C11"].alignment = Alignment(horizontal="left")
    fp["C10"].font = F(bold=True, size=11)
    fp["C11"].font = F(bold=True, size=11)
    hdr = ["Nº", "Fase", "Fecha", "Día", "Hecha", "Observaciones (enfermería)"]
    for i, h in enumerate(hdr, 1):
        header_cell(fp.cell(13, i), h, "12304A", 10)
    for i in range(1, NDOSIS + 1):
        r = 13 + i
        dcol = C[f"Dosis {i} ⚙"]
        fp[f"A{r}"] = f'=IF(C{r}="","",{i})'
        fp[f"C{r}"] = f'=IF($H$5="","",IF(INDEX({inst(dcol)},$H$5)="","",INDEX({inst(dcol)},$H$5)))'
        fp[f"B{r}"] = (f'=IF(C{r}="","",IF($H$6="BCG","{bcg_label(i)}",IF({i}<=N({N_IND}),"Inducción · semana {i}",'
                       f'"Mantenimiento · mes "&({i}-N({N_IND})))))')
        fp[f"D{r}"] = f'=IF(C{r}="","",CHOOSE(WEEKDAY(C{r},2),{WD}))'
        fp[f"E{r}"] = f'=IF(C{r}="","","☐")'
        fp[f"C{r}"].number_format = "dd/mm/yyyy"
        for col in "ABCDEF":
            cell = fp[f"{col}{r}"]
            cell.border = BORDER
            cell.font = F(size=10, bold=(col == "C"))
            cell.alignment = Alignment(horizontal="center" if col in "ACDE" else "left", vertical="center")
        fp.row_dimensions[r].height = 18
    foot = 13 + NDOSIS + 2
    notas = ["• Fechas ORIENTATIVAS calculadas según su esquema. Enfermería le confirmará cada cita.",
             "• Traiga esta hoja a cada instilación. Si no puede acudir, llame al teléfono de contacto.",
             "• Lea la hoja informativa «Qué es y cómo prepararse», con los signos de alarma."]
    for k, t in enumerate(notas):
        fp[f"A{foot + k}"] = t
        fp[f"A{foot + k}"].font = F(size=10, italic=True)
    fp.print_area = f"A1:F{foot + len(notas)}"
    fp.page_setup.orientation = "portrait"
    fp.page_setup.paperSize = fp.PAPERSIZE_A4
    fp.page_setup.fitToWidth = 1
    fp.page_setup.fitToHeight = 1
    fp.sheet_properties.pageSetUpPr.fitToPage = True
    fp.print_options.horizontalCentered = True

    # ------------------------------------------------ Panel: bloque de instilaciones
    wsp = wb["Panel"]
    r0 = wsp.max_row + 2
    for col in "ABCDE":
        header_cell(wsp[f"{col}{r0}"], "", "6A3D8F", 10)
    wsp[f"A{r0}"] = "5 · INSTILACIONES"
    wsp[f"A{r0}"].alignment = Alignment(horizontal="left")
    wsp[f"B{r0}"], wsp[f"C{r0}"], wsp[f"D{r0}"], wsp[f"E{r0}"] = "Valor", "n / denom.", "Estándar", "Nota"
    I = lambda n: f"Instilaciones!${C[n]}${FIRST}:${C[n]}${LAST}"
    items = [
        ("Planes de instilación registrados", f'=COUNTA({I("ID paciente")})', None, False, ""),
        ("Planes con BCG", f'=COUNTIF({I("Fármaco")},"BCG")', None, False, ""),
        ("BCG adecuado (≥5/6 inducción y ≥2/3 mantenimiento)",
         f'=IFERROR(COUNTIF({I("BCG adecuado ⚙")},"Sí")/(COUNTIF({I("BCG adecuado ⚙")},"Sí")+COUNTIF({I("BCG adecuado ⚙")},"Inducción adecuada")+COUNTIF({I("BCG adecuado ⚙")},"No / en curso")),"")',
         f'=COUNTIF({I("BCG adecuado ⚙")},"Sí")', True, "Interpretar solo en planes con ≥6 meses de seguimiento."),
        ("Planes suspendidos por toxicidad", f'=COUNTIF({I("Estado")},"Suspendido – toxicidad")', None, False, ""),
        ("Planes suspendidos por desabastecimiento", f'=COUNTIF({I("Estado")},"Suspendido – desabastecimiento")', None, False, ""),
        ("Alertas de coherencia riesgo-fármaco", f'=COUNTIF({I("Coherencia riesgo-fármaco ⚙")},"Revisar*")', None, False,
         "BCG en bajo riesgo o no-BCG en alto riesgo: revisar en sesión."),
    ]
    for k, (lab, val, den, pct, note) in enumerate(items, 1):
        r = r0 + k
        wsp[f"A{r}"], wsp[f"B{r}"], wsp[f"E{r}"] = lab, val, note
        if den:
            wsp[f"C{r}"] = den
        wsp[f"B{r}"].number_format = "0.0%" if pct else "0"
        if pct:
            wsp[f"D{r}"].fill = YEL
            wsp[f"D{r}"].number_format = "0%"
        for col in "ABCDE":
            wsp[f"{col}{r}"].border = BORDER
            wsp[f"{col}{r}"].font = F(size=10, bold=(col == "B"))
        wsp[f"E{r}"].font = F(size=8, italic=True, color="56636F")
    return C
