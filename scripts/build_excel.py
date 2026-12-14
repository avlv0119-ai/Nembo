"""Genera entregables/NEMBO_Plan2027_Indicadores_y_Calendario.xlsx"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule, CellIsRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L

OUT = "entregables/NEMBO_Plan2027_Indicadores_y_Calendario.xlsx"

# Tokens NEMBO
INK, INK2, MUTED = "091925", "3A4650", "6C7378"
PAPER, SURF2 = "F4F3F0", "ECEAE5"
ACCENT, ACC_SOFT = "008FA9", "D8EEF2"
CLOUD, GOLD, CREAM, RISK = "B5DFEF", "E8C36A", "F4EFE2", "FBE3E3"
BODY, DISPLAY, MONO = "Manrope", "Bricolage Grotesque", "DM Mono"

fill = lambda c: PatternFill("solid", start_color=c, end_color=c)
thin = Side(style="thin", color="D5D7D8")
line = Border(bottom=thin)
INPUT = fill(CREAM)

def f(size=10, bold=False, color=INK, name=BODY, italic=False):
    if name == DISPLAY:  # Office: el peso 600 es su propia familia
        name, bold = "Bricolage Grotesque SemiBold", False
    return Font(name=name, size=size, bold=bold, color=color, italic=italic)

def title(ws, eyebrow, text, sub=None, width_cols=10):
    ws.sheet_view.showGridLines = False
    ws["B2"] = eyebrow.upper(); ws["B2"].font = f(9, color=MUTED, name=MONO)
    ws["B3"] = text; ws["B3"].font = f(24, True, INK, DISPLAY)
    ws.row_dimensions[3].height = 36
    if sub:
        ws["B4"] = sub; ws["B4"].font = f(10, color=INK2)
    ws.column_dimensions["A"].width = 3

def header(ws, row, col, labels):
    for i, lab in enumerate(labels):
        c = ws.cell(row, col + i, lab.upper())
        c.font = f(8.5, True, "FFFFFF", MONO); c.fill = fill(INK)
        c.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True, indent=1)
    ws.row_dimensions[row].height = 30

wb = Workbook()

# ------------------------------------------------------------------ Léeme
ws = wb.active; ws.title = "Léeme"
title(ws, "00 · Plan 2027", "Indicadores y calendario 2027.",
      "Archivo de seguimiento del plan NEMBO 2027. Las metas son una propuesta y están por validar.")
ws.column_dimensions["B"].width = 26; ws.column_dimensions["C"].width = 90
rows = [
    ("Hojas", None),
    ("Indicadores 2027", "Metas por área. Cada trimestre se captura el resultado real y el avance y el estado se calculan solos."),
    ("Calendario 2027", "Hitos del año: contrataciones, revisiones, metas y eventos. La línea de tiempo se colorea sola por mes."),
    ("Equipo", "Equipo actual (según la prenómina de Celioh) y los puestos nuevos de 2027, con su fecha de ingreso prevista."),
    ("Cómo se llena", None),
    ("Celdas crema", "Son las únicas que se editan: punto de partida 2026, metas y resultados por trimestre."),
    ("Celdas blancas", "Tienen fórmulas. No hace falta tocarlas."),
    ("Ejemplo de captura", "Marcas activas · T1 = 15 · T2 = 16 → el acumulado toma el último dato (16) y lo compara contra la meta de 20."),
    ("Tipo de cálculo", "Suma: se suman los trimestres (p. ej., diseños). Promedio: se promedian (p. ej., % a tiempo). Último: cuenta el dato más reciente (p. ej., plantilla)."),
    ("Estado", "Cumplida ≥ 100 % · En camino ≥ 80 % · En riesgo < 80 %. En los indicadores tipo Suma se compara contra la meta proporcional a los trimestres capturados."),
    ("Fuentes", None),
    ("Punto de partida público", "nembo.com.mx (consultado el 14 dic 2026): 1000+ diseños, 6+ eventos y 14 marcas activas, acumulados desde 2024."),
    ("Equipo", "Prenómina de Celioh, del 4 al 10 dic 2026. Solo se tomaron nombres, puestos y áreas."),
    ("Metas", "Propuesta de Claude para discutir en la sesión de arranque. Ninguna meta está aprobada."),
    ("Tipografía", "Manrope, Bricolage Grotesque y DM Mono (Google Fonts). Si no están instaladas, Excel usará otra fuente; los datos no cambian."),
]
r = 6
for k, v in rows:
    if v is None:
        r += 1
        ws.cell(r, 2, k.upper()).font = f(9, True, ACCENT, MONO)
        r += 1; continue
    ws.cell(r, 2, k).font = f(10, True)
    c = ws.cell(r, 3, v); c.font = f(10, color=INK2); c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.cell(r, 2).alignment = Alignment(vertical="top")
    for col in (2, 3): ws.cell(r, col).border = line
    if k == "Celdas crema": ws.cell(r, 2).fill = INPUT
    ws.row_dimensions[r].height = 30
    r += 1

# ------------------------------------------------------------- Indicadores
ws = wb.create_sheet("Indicadores 2027")
title(ws, "01 · Indicadores", "Lo que vamos a medir en 2027.",
      "Celdas crema = captura. Metas propuestas, por validar. Las cifras en blanco se llenan con los datos internos de NEMBO.")
cols = ["Área", "Indicador", "Unidad", "Mejor si", "Tipo de cálculo", "Partida 2026", "Meta 2027",
        "T1", "T2", "T3", "T4", "Real acumulado", "Meta a la fecha", "Avance", "Estado", "Responsable", "Nota"]
HR = 6
header(ws, HR, 2, cols)
widths = [20, 34, 9, 10, 12, 13, 13, 10, 10, 10, 10, 14, 14, 10, 12, 22, 52]
for i, w in enumerate(widths): ws.column_dimensions[L(2 + i)].width = w

# (área, indicador, unidad, mejor, tipo, partida, meta(valor o fórmula con {P}), resp, nota)
G = "{P}"  # celda de partida 2026 en la misma fila
inds = [
    ("Ingresos y clientes", "Facturación anual", "MXN", "Mayor", "Suma", None, "=IF({P}=\"\",\"\",{P}*(1+$D$29))",
     "Víctor Leal", "Meta = partida 2026 × (1 + crecimiento). Supuesto de crecimiento en D29. Falta capturar la facturación 2026."),
    ("Ingresos y clientes", "Marcas activas", "marcas", "Mayor", "Último", 14, 20,
     "Víctor Leal", "Partida: nembo.com.mx (14 marcas activas). Meta propuesta: +6 marcas, de la mano del nuevo ejecutivo de cuentas."),
    ("Ingresos y clientes", "Clientes nuevos", "clientes", "Mayor", "Suma", None, 8,
     "Ejecutivo de cuentas", "Propuesta: 2 por trimestre, a partir del ingreso de cuentas / ventas."),
    ("Ingresos y clientes", "Clientes que vuelven a contratar", "%", "Mayor", "Promedio", None, 0.6,
     "Ejecutivo de cuentas", "Porcentaje de clientes de 2026 que contratan de nuevo en 2027."),
    ("Ingresos y clientes", "Ticket promedio por proyecto", "MXN", "Mayor", "Promedio", None, "=IF({P}=\"\",\"\",{P}*(1+$D$30))",
     "Víctor Leal", "Meta = partida 2026 × (1 + aumento de ticket). Supuesto en D30."),
    ("Producción", "Diseños entregados", "diseños", "Mayor", "Suma", None, 700,
     "Alan Soria", "El sitio reporta 1000+ diseños acumulados desde 2024 (≈500 al año). Meta propuesta: 700 en 2027."),
    ("Producción", "Eventos corporativos producidos", "eventos", "Mayor", "Suma", None, 8,
     "Mariel Garza", "El sitio reporta 6+ eventos acumulados desde 2024. Meta propuesta: 8 en 2027."),
    ("Producción", "Videos entregados", "videos", "Mayor", "Suma", None, 24,
     "Montserrat Hernández", "Propuesta: 2 al mes, con apoyo de producción audiovisual desde junio."),
    ("Producción", "Entregas a tiempo", "%", "Mayor", "Promedio", None, 0.9,
     "Alan Soria", "Proyectos entregados en la fecha acordada ÷ proyectos entregados."),
    ("Equipo", "Contrataciones del plan", "personas", "Mayor", "Suma", 0, 3,
     "Víctor Leal", "Cuentas / ventas, producción audiovisual, software y web. Ver hoja Equipo."),
    ("Equipo", "Plantilla al cierre", "personas", "Mayor", "Último", 7, "={P}+H16",
     "Víctor Leal", "Partida: 7 personas en la prenómina de Celioh. Meta = plantilla actual + contrataciones."),
    ("Equipo", "Horas de capacitación por persona", "horas", "Mayor", "Suma", None, 20,
     "Alan Soria", "Propuesta: 2 capacitaciones de equipo al año (febrero y agosto)."),
    ("Equipo", "Asistencia registrada en Celioh", "%", "Mayor", "Promedio", None, 0.95,
     "Víctor Leal", "Días con checada ÷ días programados. En la prenómina del 4 al 10 dic 2026 no hubo checadas."),
    ("Equipo", "Rotación", "%", "Menor", "Último", None, 0.1,
     "Víctor Leal", "Bajas en el año ÷ plantilla promedio. Menos es mejor."),
]
start = HR + 1
dv_tipo = DataValidation(type="list", formula1='"Suma,Promedio,Último"', allow_blank=False)
dv_dir = DataValidation(type="list", formula1='"Mayor,Menor"', allow_blank=False)
ws.add_data_validation(dv_tipo); ws.add_data_validation(dv_dir)
prev_area = None
for i, (area, ind, unit, mejor, tipo, partida, meta, resp, nota) in enumerate(inds):
    r = start + i
    P = f"G{r}"
    vals = [area if area != prev_area else "", ind, unit, mejor, tipo, partida,
            meta.replace("{P}", P) if isinstance(meta, str) else meta]
    prev_area = area
    for j, v in enumerate(vals):
        c = ws.cell(r, 2 + j, v); c.font = f(10, j == 1 or (j == 0), INK if j else ACCENT)
    # trimestres
    T = f"I{r}:L{r}"
    ws.cell(r, 13, f'=IF(COUNT({T})=0,"",IF(F{r}="Suma",SUM({T}),IF(F{r}="Promedio",AVERAGE({T}),INDEX({T},COUNT({T})))))')
    ws.cell(r, 14, f'=IF(OR(H{r}="",COUNT({T})=0),"",IF(F{r}="Suma",H{r}*COUNT({T})/4,H{r}))')
    ws.cell(r, 15, f'=IF(OR(M{r}="",N{r}="",N{r}=0),"",IF(E{r}="Menor",IF(M{r}=0,1,N{r}/M{r}),M{r}/N{r}))')
    ws.cell(r, 16, f'=IF(O{r}="","Sin datos",IF(O{r}>=1,"Cumplida",IF(O{r}>=0.8,"En camino","En riesgo")))')
    ws.cell(r, 17, resp); ws.cell(r, 18, nota)
    dv_tipo.add(ws.cell(r, 6)); dv_dir.add(ws.cell(r, 5))
    # formatos
    if unit == "%": nf = "0%"
    elif unit == "MXN": nf = '"$"#,##0'
    else: nf = "#,##0"
    for col in (7, 8, 9, 10, 11, 12, 13, 14): ws.cell(r, col).number_format = nf
    ws.cell(r, 15).number_format = "0%"
    for col in range(2, 19):
        c = ws.cell(r, col); c.border = line
        c.alignment = Alignment(vertical="center", wrap_text=col in (3, 18), indent=1 if col != 18 else 0)
        if col in (3, 4, 5, 6, 17, 18, 16) and c.font.b is False: c.font = f(10, color=INK2)
    for col in (7, 8, 9, 10, 11, 12):  # captura
        if col == 8 and isinstance(meta, str): continue
        ws.cell(r, col).fill = INPUT
    for col in (8, 13, 14, 15, 16): ws.cell(r, col).font = f(10, True)
    ws.row_dimensions[r].height = 34
end = start + len(inds) - 1
# Estado: formato condicional
rng = f"P{start}:P{end}"
ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Cumplida"'], fill=fill(ACC_SOFT), font=Font(name=BODY, bold=True, color="005E70")))
ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"En camino"'], fill=fill(CLOUD), font=Font(name=BODY, bold=True, color=INK)))
ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"En riesgo"'], fill=fill(RISK), font=Font(name=BODY, bold=True, color="8A1F1F")))
ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Sin datos"'], font=Font(name=BODY, color=MUTED)))
ws.conditional_formatting.add(f"O{start}:O{end}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=ACCENT))

# Supuestos
sr = end + 3  # 23
sup = [("Crecimiento de facturación 2027", 0.30, "Propuesta: +30 % sobre 2026, apoyado en 3 contrataciones y en la venta activa."),
       ("Aumento de ticket promedio", 0.15, "Propuesta: +15 % al vender paquetes (branding + video + impresión).")]
# Ajusta a filas 29 y 30 usadas por las fórmulas
assert sr + 1 <= 29
for k, (lab, v, n) in enumerate(sup):
    rr = 29 + k
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=3)
    ws.cell(rr, 2, lab).font = f(10, True)
    c = ws.cell(rr, 4, v); c.number_format = "0%"; c.fill = INPUT; c.font = f(10, True)
    ws.cell(rr, 5, n).font = f(10, color=INK2)
    for col in (2, 3, 4): ws.cell(rr, col).border = line
ws.cell(29, 4).comment = Comment("Supuesto propuesto por Claude, por validar con dirección.", "Plan 2027")
ws.cell(28, 2, "SUPUESTOS · POR VALIDAR").font = f(9, True, ACCENT, MONO)
ws.freeze_panes = ws.cell(start, 4)

# --------------------------------------------------------------- Calendario
ws = wb.create_sheet("Calendario 2027")
title(ws, "02 · Calendario", "El año 2027, hito por hito.",
      "Calendario propuesto. La línea de tiempo de la derecha se colorea a partir de la fecha y el tipo de cada hito.")
ccols = ["Fecha", "Trimestre", "Hito", "Tipo", "Responsable"]
header(ws, 6, 2, ccols)
months = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
for m, name in enumerate(months):
    c = ws.cell(6, 8 + m, name.upper()); c.font = f(8.5, True, "FFFFFF", MONO); c.fill = fill(INK2)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.column_dimensions[L(8 + m)].width = 6.5
    ws.cell(5, 8 + m, m + 1).font = f(1, color=PAPER)  # número de mes (oculto) para la fórmula
for k, w in zip("BCDEFG", [12, 10, 50, 14, 22, 2]): ws.column_dimensions[k].width = w
D = dt.date
hitos = [
    (D(2027, 1, 11), "Arranque 2027: presentación del plan al equipo", "Revisión", "Víctor Leal"),
    (D(2027, 1, 15), "Todo el equipo checa en Celioh", "Meta", "Víctor Leal"),
    (D(2027, 1, 29), "Publicar vacante: ejecutivo de cuentas / ventas", "Contratación", "Víctor Leal"),
    (D(2027, 2, 12), "Capacitación de equipo · 1er semestre", "Equipo", "Alan Soria"),
    (D(2027, 3, 1), "Ingreso: ejecutivo de cuentas / ventas", "Contratación", "Víctor Leal"),
    (D(2027, 4, 9), "Revisión de indicadores T1", "Revisión", "Víctor Leal"),
    (D(2027, 4, 16), "Publicar vacante: producción audiovisual", "Contratación", "Víctor Leal"),
    (D(2027, 6, 1), "Ingreso: producción audiovisual", "Contratación", "Víctor Leal"),
    (D(2027, 7, 9), "Revisión de medio año (T2) y ajuste de metas", "Revisión", "Víctor Leal"),
    (D(2027, 7, 16), "Publicar vacante: software y web", "Contratación", "Víctor Leal"),
    (D(2027, 8, 13), "Capacitación de equipo · 2º semestre", "Equipo", "Alan Soria"),
    (D(2027, 9, 1), "Ingreso: software y web", "Contratación", "Víctor Leal"),
    (D(2027, 10, 8), "Revisión de indicadores T3", "Revisión", "Víctor Leal"),
    (D(2027, 11, 12), "Planeación 2028", "Meta", "Víctor Leal"),
    (D(2027, 12, 10), "Cierre de año: resultados 2027 y portafolio actualizado", "Revisión", "Víctor Leal"),
]
dv_t = DataValidation(type="list", formula1='"Contratación,Revisión,Meta,Equipo,Evento"')
ws.add_data_validation(dv_t)
cs = 7
for i, (d, h, t, resp) in enumerate(hitos):
    r = cs + i
    c = ws.cell(r, 2, d); c.number_format = "[$-080A]dd mmm"; c.fill = INPUT; c.font = f(10, True, name=MONO)
    ws.cell(r, 3, f'="T"&ROUNDUP(MONTH(B{r})/3,0)').font = f(10, color=MUTED, name=MONO)
    for col, v in ((4, h), (5, t), (6, resp)):
        c = ws.cell(r, col, v); c.fill = INPUT; c.font = f(10, col == 4, INK if col == 4 else INK2)
    dv_t.add(ws.cell(r, 5))
    for col in range(2, 7):
        ws.cell(r, col).border = line
        ws.cell(r, col).alignment = Alignment(vertical="center", indent=1)
    for m in range(12):
        cc = ws.cell(r, 8 + m); cc.border = Border(bottom=thin, left=Side(style="thin", color="E4E5E6"))
    ws.row_dimensions[r].height = 24
# filas vacías extra para nuevos hitos
extra = 5
for r in range(cs + len(hitos), cs + len(hitos) + extra):
    ws.cell(r, 3, f'=IF(B{r}="","","T"&ROUNDUP(MONTH(B{r})/3,0))').font = f(10, color=MUTED, name=MONO)
    for col in (2, 4, 5, 6):
        ws.cell(r, col).fill = INPUT; ws.cell(r, col).border = line
    ws.cell(r, 2).number_format = "[$-080A]dd mmm"; dv_t.add(ws.cell(r, 5))
cend = cs + len(hitos) + extra - 1
grid = f"H{cs}:S{cend}"
colors = {"Contratación": ACCENT, "Revisión": CLOUD, "Meta": GOLD, "Equipo": INK2, "Evento": "C9A24A"}
for t, col in colors.items():
    ws.conditional_formatting.add(grid, FormulaRule(
        formula=[f'AND($B{cs}<>"",MONTH($B{cs})=H$5,$E{cs}="{t}")'], fill=fill(col), stopIfTrue=True))
# Leyenda
lr = cend + 2
ws.cell(lr, 2, "TIPO DE HITO").font = f(9, True, ACCENT, MONO)
for k, (t, col) in enumerate(colors.items()):
    ws.cell(lr + 1 + k, 2).fill = fill(col)
    ws.cell(lr + 1 + k, 3, t).font = f(10, color=INK2)
ws.freeze_panes = "C7"

# ------------------------------------------------------------------- Equipo
ws = wb.create_sheet("Equipo")
title(ws, "03 · Equipo", "Quiénes somos y quiénes llegan.",
      "Equipo actual según la prenómina de Celioh (4–10 dic 2026). La estructura de reporte fue confirmada en la entrevista.")
ecols = ["Nombre", "Puesto", "Área", "Reporta a", "Estado", "Ingreso previsto"]
header(ws, 6, 2, ecols)
for k, w in zip("BCDEFG", [32, 44, 30, 28, 14, 16]): ws.column_dimensions[k].width = w
team = [
    ("Víctor Alfonso Leal Vélez", "Dueño", "Dirección", "—", "Actual", None),
    ("Alan Eliud Soria", "Gerente de Diseño Industrial", "Diseño Industrial", "Víctor Alfonso Leal Vélez", "Actual", None),
    ("Fernando Ayala", "Diseñador industrial", "Diseño Industrial", "Alan Eliud Soria", "Actual", None),
    ("Ricardo López", "Diseñador industrial junior", "Diseño Industrial", "Alan Eliud Soria", "Actual", None),
    ("Montserrat Hernández García", "Diseñadora gráfica y editora de video", "Diseño Gráfico, Video y Redes", "Víctor Alfonso Leal Vélez", "Actual", None),
    ("Emilio de los Santos Robledo", "Diseñador gráfico y community manager", "Diseño Gráfico, Video y Redes", "Víctor Alfonso Leal Vélez", "Actual", None),
    ("Mariel Garza Ramos", "Especialista en decoración y montaje en sitio", "Decoración y Montaje", "Víctor Alfonso Leal Vélez", "Actual", None),
    ("Por contratar", "Ejecutivo de cuentas / ventas", "Cuentas y Ventas", "Víctor Alfonso Leal Vélez", "Vacante 2027", "='Calendario 2027'!B11"),
    ("Por contratar", "Productor audiovisual", "Diseño Gráfico, Video y Redes", "Víctor Alfonso Leal Vélez", "Vacante 2027", "='Calendario 2027'!B14"),
    ("Por contratar", "Desarrollador de software y web", "Software y Web", "Víctor Alfonso Leal Vélez", "Vacante 2027", "='Calendario 2027'!B18"),
]
for i, row in enumerate(team):
    r = 7 + i
    for j, v in enumerate(row):
        c = ws.cell(r, 2 + j, v)
        c.font = f(10, j == 0, INK if j == 0 else INK2)
        c.border = line; c.alignment = Alignment(vertical="center", indent=1)
    if row[4] == "Vacante 2027":
        ws.cell(r, 2).font = f(10, True, ACCENT)
        ws.cell(r, 7).number_format = "[$-080A]dd mmm yyyy"
        ws.cell(r, 7).font = Font(name=BODY, size=10, color="008000")
    ws.row_dimensions[r].height = 24
ws.conditional_formatting.add("F7:F16", CellIsRule(operator="equal", formula=['"Vacante 2027"'], fill=fill(ACC_SOFT), font=Font(name=BODY, bold=True, color="005E70")))
ws.cell(18, 2, "RESUMEN").font = f(9, True, ACCENT, MONO)
for k, (lab, fm) in enumerate([("Equipo actual", '=COUNTIF(F7:F16,"Actual")'),
                                ("Vacantes 2027", '=COUNTIF(F7:F16,"Vacante 2027")'),
                                ("Plantilla meta al cierre 2027", "=C19+C20")]):
    ws.cell(19 + k, 2, lab).font = f(10, True)
    c = ws.cell(19 + k, 3, fm); c.font = f(14, True, INK, DISPLAY); c.alignment = Alignment(horizontal="left", indent=1)
    for col in (2, 3): ws.cell(19 + k, col).border = line
ws.cell(23, 2, "Las fechas de ingreso vienen del Calendario 2027 (texto verde = vínculo a otra hoja).").font = f(9, color=MUTED, italic=True)

for s in wb.worksheets:
    s.sheet_properties.tabColor = INK if s.title != "Léeme" else ACCENT
    s.page_setup.orientation = "landscape"
    s.page_setup.paperSize = s.PAPERSIZE_LETTER
    s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 0
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.page_margins.left = s.page_margins.right = 0.4
    s.oddFooter.left.text = "NEMBO · Plan 2027"; s.oddFooter.right.text = "&P / &N"
    s.oddFooter.left.font = s.oddFooter.right.font = "DM Mono"
wb.save(OUT)
print("ok", OUT)
