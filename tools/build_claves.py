"""Genera la plantilla CLAVES_UV.xlsx (tabla de correspondencia UV <-> NHC). Uso: python tools/build_claves.py"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

N = 2000
A = "Arial"
thin = Side(style="thin", color="B6C3CC"); B = Border(left=thin, right=thin, top=thin, bottom=thin)
GRAY = PatternFill("solid", fgColor="EEF1F3"); YEL = PatternFill("solid", fgColor="FFF7CC")
RED = PatternFill("solid", fgColor="F8E4E4")

wb = Workbook()
# ---------------- Buscar
wsb = wb.active; wsb.title = "BUSCAR"
wsb.column_dimensions["A"].width = 38; wsb.column_dimensions["B"].width = 34
wsb["A1"] = "CLAVES UV · ¿Qué código tiene este paciente?"; wsb["A1"].font = Font(name=A, bold=True, size=14, color="12304A")
wsb["A3"] = "1 · Escribe el NHC aquí:"; wsb["A3"].font = Font(name=A, bold=True, size=12)
wsb["B3"].fill = YEL; wsb["B3"].font = Font(name=A, bold=True, size=14, color="0000FF"); wsb["B3"].border = B
wsb["A5"] = "2 · Resultado:"; wsb["A5"].font = Font(name=A, bold=True, size=12)
wsb["B5"] = ('=IF(B3="","",IFERROR("YA EXISTE → usar "&INDEX(Claves!$A$4:$A$' + str(N + 3) +
             ',MATCH(B3,Claves!$B$4:$B$' + str(N + 3) + ',0))&" (nuevo episodio)","NUEVO → ir a hoja Claves y dar de alta"))')
wsb["B5"].font = Font(name=A, bold=True, size=13); wsb["B5"].fill = GRAY; wsb["B5"].border = B
wsb["A7"] = "Siguiente código libre:"; wsb["A7"].font = Font(name=A, bold=True)
wsb["B7"] = '=Claves!$A$' + str(N + 5); wsb["B7"].font = Font(name=A, bold=True, size=13, color="0B6E66")
wsb["A9"] = "Búsqueda inversa · escribe un código UV:"; wsb["A9"].font = Font(name=A, bold=True)
wsb["B9"].fill = YEL; wsb["B9"].font = Font(name=A, bold=True, color="0000FF"); wsb["B9"].border = B
wsb["A10"] = "NHC correspondiente:"; wsb["A10"].font = Font(name=A, bold=True)
wsb["B10"] = ('=IF(B9="","",IFERROR(INDEX(Claves!$B$4:$B$' + str(N + 3) + ',MATCH(UPPER(B9),Claves!$A$4:$A$' + str(N + 3) +
              ',0)),"Código no encontrado"))')
wsb["B10"].fill = GRAY; wsb["B10"].border = B
for r in (5, 10):
    wsb[f"B{r}"].alignment = Alignment(horizontal="left")
wsb.conditional_formatting.add("B5", FormulaRule(formula=['LEFT(B5,8)="YA EXIST"'], fill=PatternFill("solid", fgColor="E6EEF9")))
wsb.conditional_formatting.add("B5", FormulaRule(formula=['LEFT(B5,5)="NUEVO"'], fill=PatternFill("solid", fgColor="E4F2E9")))
notes = [
    "NORMAS",
    "• Busca SIEMPRE aquí antes de registrar un paciente en el Registro CVNMI.",
    "• Recidiva o re-RTU de un paciente ya registrado = MISMO código, nuevo Nº de episodio.",
    "• Borra el NHC de la casilla amarilla al terminar.",
    "• Este archivo NO sale del hospital: ni correo, ni USB personal, ni IA.",
    "• Copia de seguridad semanal en otra carpeta restringida (responsable: ADJ1).",
]
for i, t in enumerate(notes, 13):
    wsb[f"A{i}"] = t; wsb[f"A{i}"].font = Font(name=A, bold=(i == 13), size=10, color="9B2226" if i == 13 else "000000")

# ---------------- Claves
ws = wb.create_sheet("Claves")
heads = [("Código UV (fijo)", 12), ("NHC", 14), ("Repetir NHC", 14), ("Comprobación ⚙", 24), ("Fecha alta", 12), ("Alta por", 9), ("Nota (sin datos clínicos)", 30)]
ws["A1"] = "TABLA DE CLAVES · UV ↔ NHC · CONFIDENCIAL"; ws["A1"].font = Font(name=A, bold=True, size=13, color="9B2226")
ws["A2"] = "Rellena la PRIMERA fila libre: NHC, repítelo, fecha y tu código. Usa el código UV de esa fila solo si la Comprobación dice OK. No borres ni ordenes filas; si te equivocas, avisa a ADJ1."
ws["A2"].font = Font(name=A, italic=True, size=9)
for i, (h, w) in enumerate(heads, 1):
    c = ws.cell(3, i, h); c.font = Font(name=A, bold=True, color="FFFFFF", size=9)
    c.fill = PatternFill("solid", fgColor="9B2226"); c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center"); c.border = B
    ws.column_dimensions[c.column_letter].width = w
ws.row_dimensions[3].height = 30
for r in range(4, N + 4):
    ws[f"A{r}"] = f"UV-{r - 3:04d}"  # código FIJO: no cambia aunque se ordene la tabla
    ws[f"D{r}"] = (f'=IF(B{r}="","",IF(COUNTIF($B$4:$B${N + 3},B{r})>1,"DUPLICADO: ya tiene código",'
                   f'IF(C{r}="","Falta repetir NHC",IF(TRIM(C{r}&"")<>TRIM(B{r}&""),"NO COINCIDE: revisar","OK"))))')
    for col in "AD":
        ws[f"{col}{r}"].fill = GRAY; ws[f"{col}{r}"].font = Font(name=A, size=10, bold=(col == "A"))
    for col in "ABCDEFG":
        ws[f"{col}{r}"].border = B
        if col not in "AD":
            ws[f"{col}{r}"].font = Font(name=A, size=10)
    ws[f"E{r}"].number_format = "dd/mm/yyyy"
    ws[f"B{r}"].number_format = "@"; ws[f"C{r}"].number_format = "@"
dv = DataValidation(type="custom", formula1=f"COUNTIF($B$4:$B${N + 3},B4)=1", showErrorMessage=True,
                    errorTitle="NHC ya registrado", error="Este NHC ya tiene código UV. Búscalo en la hoja BUSCAR y usa ese código.")
ws.add_data_validation(dv); dv.add(f"B4:B{N + 3}")
dvf = DataValidation(type="list", formula1='"ADJ1,ADJ2,R1,R2,R3,R4,R5"', allow_blank=True); ws.add_data_validation(dvf); dvf.add(f"F4:F{N + 3}")
ws.conditional_formatting.add(f"D4:D{N + 3}", FormulaRule(formula=['AND(D4<>"",D4<>"OK")'], fill=RED, font=Font(color="9B2226", bold=True)))
ws.conditional_formatting.add(f"D4:D{N + 3}", FormulaRule(formula=['D4="OK"'], fill=PatternFill("solid", fgColor="E4F2E9")))
# siguiente código libre
ws[f"A{N + 5}"] = f'=INDEX(A4:A{N + 3},COUNTA(B4:B{N + 3})+1)'
ws[f"A{N + 4}"] = "Siguiente libre:"
ws.freeze_panes = "A4"
wb.active = 0
wb.save("registro/CLAVES_UV_plantilla.xlsx"); print("registro/CLAVES_UV_plantilla.xlsx")
