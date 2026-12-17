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
    ("Presupuesto 2027", "Gastos nuevos del plan mes por mes. Se llenan los montos (celdas crema) y el total sale solo."),
    ("Comedores KuNalé", "Las fases de cada proyecto semana por semana y cuántas personas ocupan. Se marca en dorado si pasan de 3 a la vez."),
    ("Proyectos", "Proyectos de los comedores de KuNalé (barras y arco publicitario) y la mudanza a oficina, con su estado y una alerta si se atrasan."),
    ("Equipo", "Equipo actual (según la prenómina de Celioh) y los puestos nuevos de 2027, con su fecha de ingreso prevista."),
    ("Cómo se llena", None),
    ("Celdas crema", "Son las únicas que se editan: punto de partida 2026, metas y resultados por trimestre."),
    ("Celdas blancas", "Tienen fórmulas. No hace falta tocarlas."),
    ("Ejemplo de captura", "Empresas directas · T1 = 9 · T2 = 12 → el acumulado toma el último dato (12) y lo compara contra la meta de 14."),
    ("Tipo de cálculo", "Suma: se suman los trimestres (p. ej., diseños). Promedio: se promedian (p. ej., % a tiempo). Último: cuenta el dato más reciente (p. ej., plantilla)."),
    ("Estado", "Cumplida ≥ 100 % · En camino ≥ 80 % · En riesgo < 80 %. En los indicadores tipo Suma se compara contra la meta proporcional a los trimestres capturados."),
    ("Fuentes", None),
    ("Punto de partida", "nembo.com.mx (consultado el 14 dic 2026): 1000+ diseños y 6+ eventos desde 2024. Dirección: 8 empresas directas y 14 clientes que llegan por KuNalé."),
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
    ("Ingresos y clientes", "Facturación anual", "MXN", "Mayor", "Suma", None, "=IF({P}=\"\",\"\",{P}*(1+{SG}))",
     "Víctor Leal", "Meta = partida 2026 × (1 + crecimiento). Supuesto de crecimiento abajo. Falta capturar la facturación 2026."),
    ("Ingresos y clientes", "Empresas con las que trabajamos directo", "empresas", "Mayor", "Último", 8, 14,
     "Ejecutivo de cuentas", "Partida: 8 empresas directas (TRMX, Aisin, KuNalé, Kuma, Compadres de Parrilla, Soñadores Teatro, Ayma y Weldu). Meta propuesta: +6."),
    ("Ingresos y clientes", "Clientes nuevos directos", "clientes", "Mayor", "Suma", None, 6,
     "Ejecutivo de cuentas", "Empresas que nos contratan por primera vez sin pasar por KuNalé. Propuesta: 2 por trimestre desde marzo."),
    ("Ingresos y clientes", "Clientes a través de KuNalé", "clientes", "Mayor", "Último", 14, 14,
     "Víctor Leal", "Partida: 14 clientes que llegan por KuNalé (dato de dirección). Meta: conservarlos todos."),
    ("Ingresos y clientes", "Clientes que vuelven a contratar", "%", "Mayor", "Promedio", None, 0.6,
     "Ejecutivo de cuentas", "Porcentaje de clientes de 2026 que contratan de nuevo en 2027."),
    ("Ingresos y clientes", "Ticket promedio por proyecto", "MXN", "Mayor", "Promedio", None, "=IF({P}=\"\",\"\",{P}*(1+{ST}))",
     "Víctor Leal", "Meta = partida 2026 × (1 + aumento de ticket). Supuesto abajo."),
    ("Control del dinero", "Semanas con cobros y gastos al día", "%", "Mayor", "Promedio", None, 1,
     "Víctor Leal", "Cada cobro y cada gasto anotado la misma semana, en un solo lugar."),
    ("Control del dinero", "Meses cerrados (ingresos, gastos y ganancia)", "meses", "Mayor", "Suma", 0, 12,
     "Víctor Leal", "Cierre de cada mes con el contador. El de enero se hace a principios de febrero."),
    ("Control del dinero", "Proyectos con ganancia calculada", "%", "Mayor", "Promedio", None, 1,
     "Víctor Leal", "Lo cobrado menos lo que costó cada proyecto (materiales, horas, proveedores)."),
    ("Control del dinero", "Reportes mensuales a socios", "reportes", "Mayor", "Suma", 0, 12,
     "Víctor Leal", "Una hoja al mes con ingresos, gastos y ganancia. Comparar con la hoja Presupuesto 2027."),
    ("Portafolio y ventas", "Propuestas enviadas a empresas nuevas", "propuestas", "Mayor", "Suma", None, 48,
     "Ejecutivo de cuentas", "Propuesta: 4 al mes. Cada propuesta lleva ejemplos del portafolio."),
    ("Portafolio y ventas", "Casos de estudio publicados en el sitio", "casos", "Mayor", "Suma", None, 4,
     "Emilio de los Santos", "Uno por trimestre: barras de comedores, arco publicitario y otros proyectos 2027."),
    ("Portafolio y ventas", "Reseñas nuevas en Google", "reseñas", "Mayor", "Suma", None, 10,
     "Ejecutivo de cuentas", "Pedir reseña al entregar cada proyecto."),
    ("Portafolio y ventas", "Publicaciones en redes sociales", "publicaciones", "Mayor", "Suma", None, 144,
     "Emilio de los Santos", "Propuesta: 3 por semana, con trabajos reales del portafolio."),
    ("Proyectos", "Proyectos de comedores KuNalé entregados", "proyectos", "Mayor", "Suma", None, 4,
     "Alan Soria", "Arco publicitario C1, barra C1 parte 1, barra C1 parte 2 y barra C2. Ver hoja Proyectos."),
    ("Producción", "Menús por semana (promedio)", "menús", "Mayor", "Promedio", 23, 23,
     "Emilio de los Santos", "Trabajo fijo: hoy se hacen de 23 a 26 menús cada semana (dato de dirección). Meta: no bajar de 23."),
    ("Producción", "Semanas con todos los menús a tiempo", "%", "Mayor", "Promedio", None, 1,
     "Emilio de los Santos", "Semanas en que se entregaron todos los menús a tiempo ÷ semanas del trimestre. Meta: todas."),
    ("Producción", "Diseños entregados (sin menús)", "diseños", "Mayor", "Suma", None, 700,
     "Alan Soria", "El sitio reporta 1000+ diseños acumulados desde 2024 (≈500 al año). Meta propuesta: 700 en 2027, sin contar menús."),
    ("Producción", "Eventos corporativos producidos", "eventos", "Mayor", "Suma", None, 8,
     "Víctor Leal", "El sitio reporta 6+ eventos acumulados desde 2024. Meta propuesta: 8 en 2027."),
    ("Producción", "Videos entregados", "videos", "Mayor", "Suma", None, 24,
     "Montserrat Hernández", "Propuesta: 2 al mes, con apoyo de producción audiovisual desde junio."),
    ("Producción", "Entregas a tiempo", "%", "Mayor", "Promedio", None, 0.9,
     "Alan Soria", "Proyectos entregados en la fecha acordada ÷ proyectos entregados."),
    ("Equipo", "Contrataciones del plan", "personas", "Mayor", "Suma", 0, 4,
     "Víctor Leal", "Cuentas / ventas, producción audiovisual, software y web, y decoración junior. Ver hoja Equipo."),
    ("Equipo", "Plantilla al cierre", "personas", "Mayor", "Último", 7, "={P}+{CONTR}",
     "Víctor Leal", "Partida: 7 personas en la prenómina de Celioh. Meta = plantilla actual + contrataciones."),
    ("Equipo", "Horas de capacitación por persona", "horas", "Mayor", "Suma", None, 20,
     "Alan Soria", "Propuesta: 2 capacitaciones de equipo al año (febrero y agosto)."),
    ("Equipo", "Asistencia registrada en Celioh", "%", "Mayor", "Promedio", None, 0.95,
     "Víctor Leal", "Días con checada ÷ días programados. En la prenómina del 4 al 10 dic 2026 no hubo checadas."),
    ("Equipo", "Rotación", "%", "Menor", "Último", None, 0.1,
     "Víctor Leal", "Bajas en el año ÷ plantilla promedio. Menos es mejor."),
    ("Equipo", "NEMBO registrada como empresa", "registro", "Mayor", "Último", 0, 1,
     "Víctor Leal", "Elegir contador el 29 ene y registrar a NEMBO el 26 feb (fechas propuestas)."),
    ("Equipo", "Registro de la marca NEMBO solicitado", "solicitud", "Mayor", "Último", 0, 1,
     "Víctor Leal", "Revisar que el nombre esté libre (29 ene) y pedir el registro el 12 mar, ya con la empresa registrada. El trámite puede tardar varios meses."),
    ("Equipo", "Personas dadas de alta en el Seguro Social", "personas", "Mayor", "Último", 0, 10,
     "Víctor Leal", "Los 6 chicos antes del 15 mar, más las 4 contrataciones desde su primer día. Dato de dirección: hoy no están dados de alta."),
    ("Equipo", "Oficina propia", "oficina", "Mayor", "Último", 0, 1,
     "Víctor Leal", "Buscar en mayo, elegir en julio y mudarnos el 1 de octubre (fechas propuestas)."),
]
start = HR + 1
END = start + len(inds) - 1
SUP_G, SUP_T = END + 4, END + 5
CONTR_ROW = start + [k for k, x in enumerate(inds) if x[1] == "Contrataciones del plan"][0]
dv_tipo = DataValidation(type="list", formula1='"Suma,Promedio,Último"', allow_blank=False)
dv_dir = DataValidation(type="list", formula1='"Mayor,Menor"', allow_blank=False)
ws.add_data_validation(dv_tipo); ws.add_data_validation(dv_dir)
prev_area = None
for i, (area, ind, unit, mejor, tipo, partida, meta, resp, nota) in enumerate(inds):
    r = start + i
    P = f"G{r}"
    if isinstance(meta, str):
        meta = meta.replace("{P}", P).replace("{SG}", f"$D${SUP_G}").replace("{ST}", f"$D${SUP_T}").replace("{CONTR}", f"H{CONTR_ROW}")
    vals = [area if area != prev_area else "", ind, unit, mejor, tipo, partida, meta]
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
sup = [("Crecimiento de facturación 2027", 0.30, "Propuesta: +30 % sobre 2026, apoyado en 3 contrataciones y en la venta activa."),
       ("Aumento de ticket promedio", 0.15, "Propuesta: +15 % al vender paquetes (branding + video + impresión).")]
for k, (lab, v, n) in enumerate(sup):
    rr = SUP_G + k
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=3)
    ws.cell(rr, 2, lab).font = f(10, True)
    c = ws.cell(rr, 4, v); c.number_format = "0%"; c.fill = INPUT; c.font = f(10, True)
    ws.cell(rr, 5, n).font = f(10, color=INK2)
    for col in (2, 3, 4): ws.cell(rr, col).border = line
ws.cell(SUP_G, 4).comment = Comment("Supuesto propuesto por Claude, por validar con dirección.", "Plan 2027")
ws.cell(SUP_G - 1, 2, "SUPUESTOS · POR VALIDAR").font = f(9, True, ACCENT, MONO)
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
for k, w in zip("BCDEFG", [12, 10, 60, 14, 22, 2]): ws.column_dimensions[k].width = w
D = dt.date
hitos = [
    (D(2027, 1, 11), "Arranque 2027: presentación del plan al equipo", "Revisión", "Víctor Leal"),
    (D(2027, 1, 15), "Todo el equipo checa en Celioh", "Meta", "Víctor Leal"),
    (D(2027, 1, 22), "Entrega: arco publicitario del Comedor 1 (KuNalé)", "Proyecto", "Ricardo López"),
    (D(2027, 1, 29), "Entrega: barra del Comedor 1 (KuNalé) · parte 1", "Proyecto", "Alan Soria"),
    (D(2027, 1, 29), "Publicar vacante: ejecutivo de cuentas / ventas", "Contratación", "Víctor Leal"),
    (D(2027, 1, 29), "Elegir contador: registro, marca libre y cómo llevar cobros y gastos", "Meta", "Víctor Leal"),
    (D(2027, 2, 5), "Primer cierre de mes (enero): ingresos, gastos y ganancia", "Meta", "Víctor Leal"),
    (D(2027, 2, 12), "Capacitación de equipo · 1er semestre", "Equipo", "Alan Soria"),
    (D(2027, 2, 26), "Registro de NEMBO como empresa", "Meta", "Víctor Leal"),
    (D(2027, 3, 1), "Ingreso: ejecutivo de cuentas / ventas", "Contratación", "Víctor Leal"),
    (D(2027, 3, 12), "Pedir el registro de la marca NEMBO", "Meta", "Víctor Leal"),
    (D(2027, 3, 15), "Dar de alta en el Seguro Social a los 6 chicos", "Equipo", "Víctor Leal"),
    (D(2027, 3, 26), "Publicar caso de estudio 1 en el sitio", "Meta", "Emilio de los Santos"),
    (D(2027, 3, 19), "Entrega: barra nueva del Comedor 2 (KuNalé)", "Proyecto", "Alan Soria"),
    (D(2027, 3, 26), "Entrega: barra del Comedor 1 (KuNalé) · parte 2", "Proyecto", "Alan Soria"),
    (D(2027, 4, 9), "Revisión de indicadores T1", "Revisión", "Víctor Leal"),
    (D(2027, 4, 16), "Publicar vacante: producción audiovisual", "Contratación", "Víctor Leal"),
    (D(2027, 5, 14), "Empezar la búsqueda de oficinas", "Meta", "Víctor Leal"),
    (D(2027, 6, 1), "Ingreso: producción audiovisual", "Contratación", "Víctor Leal"),
    (D(2027, 6, 25), "Publicar caso de estudio 2 en el sitio", "Meta", "Emilio de los Santos"),
    (D(2027, 7, 9), "Revisión de medio año (T2) y ajuste de metas", "Revisión", "Víctor Leal"),
    (D(2027, 7, 16), "Publicar vacante: software y web", "Contratación", "Víctor Leal"),
    (D(2027, 7, 30), "Elegir y apartar la oficina", "Meta", "Víctor Leal"),
    (D(2027, 8, 13), "Capacitación de equipo · 2º semestre", "Equipo", "Alan Soria"),
    (D(2027, 9, 1), "Ingreso: software y web", "Contratación", "Víctor Leal"),
    (D(2027, 9, 3), "Publicar vacante: decoración junior", "Contratación", "Víctor Leal"),
    (D(2027, 9, 24), "Publicar caso de estudio 3 en el sitio", "Meta", "Emilio de los Santos"),
    (D(2027, 10, 1), "Mudanza a la oficina nueva", "Meta", "Víctor Leal"),
    (D(2027, 10, 4), "Ingreso: decoración junior", "Contratación", "Víctor Leal"),
    (D(2027, 10, 8), "Revisión de indicadores T3", "Revisión", "Víctor Leal"),
    (D(2027, 11, 12), "Planeación 2028", "Meta", "Víctor Leal"),
    (D(2027, 12, 3), "Publicar caso de estudio 4 en el sitio", "Meta", "Emilio de los Santos"),
    (D(2027, 12, 10), "Cierre de año: resultados 2027 y portafolio actualizado", "Revisión", "Víctor Leal"),
]
dv_t = DataValidation(type="list", formula1='"Proyecto,Contratación,Revisión,Meta,Equipo"')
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
colors = {"Proyecto": ACCENT, "Contratación": INK, "Revisión": CLOUD, "Meta": GOLD, "Equipo": "9AA0A4"}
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
ecols = ["Nombre", "Puesto", "Área", "Reporta a", "Estado", "Ingreso previsto", "En qué está hoy (dic 2026)"]
header(ws, 6, 2, ecols)
for k, w in zip("BCDEFGH", [32, 44, 30, 28, 14, 16, 46]): ws.column_dimensions[k].width = w
def hito_row(txt):
    return cs + [k for k, h in enumerate(hitos) if h[1] == txt][0]
team = [
    ("Víctor Alfonso Leal Vélez", "Dueño", "Dirección", "—", "Actual", None, "Soporte y mantenimiento de la página web"),
    ("Alan Eliud Soria", "Gerente de Diseño Industrial", "Diseño Industrial", "Víctor Alfonso Leal Vélez", "Actual", None, "Diseño de la barra del Comedor 1 (KuNalé) y seguimiento"),
    ("Fernando Ayala", "Diseñador industrial", "Diseño Industrial", "Alan Eliud Soria", "Actual", None, "Diseño de la barra del Comedor 1 (KuNalé) y seguimiento"),
    ("Ricardo López", "Diseñador industrial junior", "Diseño Industrial", "Alan Eliud Soria", "Actual", None, "Diseño del arco del Comedor 1 (KuNalé), para imprimir"),
    ("Montserrat Hernández García", "Diseñadora gráfica y editora de video", "Diseño Gráfico, Video y Redes", "Víctor Alfonso Leal Vélez", "Actual", None, "Edición de video para Weldu (cliente nuevo)"),
    ("Emilio de los Santos Robledo", "Diseñador gráfico y community manager", "Diseño Gráfico, Video y Redes", "Víctor Alfonso Leal Vélez", "Actual", None, "Menús de la semana (23 a 26)"),
    ("Mariel Garza Ramos", "Especialista en decoración y montaje en sitio", "Decoración y Montaje", "Víctor Alfonso Leal Vélez", "Actual", None, "—"),
    ("Por contratar", "Ejecutivo de cuentas / ventas", "Cuentas y Ventas", "Víctor Alfonso Leal Vélez", "Vacante 2027", f"='Calendario 2027'!B{hito_row('Ingreso: ejecutivo de cuentas / ventas')}", "—"),
    ("Por contratar", "Productor audiovisual", "Diseño Gráfico, Video y Redes", "Víctor Alfonso Leal Vélez", "Vacante 2027", f"='Calendario 2027'!B{hito_row('Ingreso: producción audiovisual')}", "—"),
    ("Por contratar", "Desarrollador de software y web", "Software y Web", "Víctor Alfonso Leal Vélez", "Vacante 2027", f"='Calendario 2027'!B{hito_row('Ingreso: software y web')}", "—"),
    ("Por contratar", "Decoradora junior", "Decoración y Montaje", "Víctor Alfonso Leal Vélez", "Vacante 2027", f"='Calendario 2027'!B{hito_row('Ingreso: decoración junior')}", "—"),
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
ws.conditional_formatting.add("F7:F17", CellIsRule(operator="equal", formula=['"Vacante 2027"'], fill=fill(ACC_SOFT), font=Font(name=BODY, bold=True, color="005E70")))
ws.cell(18, 2, "RESUMEN").font = f(9, True, ACCENT, MONO)
for k, (lab, fm) in enumerate([("Equipo actual", '=COUNTIF(F7:F17,"Actual")'),
                                ("Vacantes 2027", '=COUNTIF(F7:F17,"Vacante 2027")'),
                                ("Plantilla meta al cierre 2027", "=C19+C20")]):
    ws.cell(19 + k, 2, lab).font = f(10, True)
    c = ws.cell(19 + k, 3, fm); c.font = f(14, True, INK, DISPLAY); c.alignment = Alignment(horizontal="left", indent=1)
    for col in (2, 3): ws.cell(19 + k, col).border = line
ws.cell(23, 2, "Las fechas de ingreso vienen del Calendario 2027 (texto verde = vínculo a otra hoja).").font = f(9, color=MUTED, italic=True)

# ---------------------------------------------------------- Presupuesto 2027
ws = wb.create_sheet("Presupuesto 2027", 2)
title(ws, "02 · Presupuesto", "Lo que cuesta el plan.",
      "Llena «Monto» en pesos (celdas crema). Mensual = se paga cada mes desde el mes de inicio. Una vez = solo ese mes. Montos por definir con dirección y el contador.")
bcols = ["Gasto", "Tipo de pago", "Mes de inicio", "Monto (MXN)"]
header(ws, 7, 2, bcols)
mnames = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
for m, name in enumerate(mnames):
    c = ws.cell(7, 6 + m, name.upper()); c.font = f(8.5, True, "FFFFFF", MONO); c.fill = fill(INK2)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(6, 6 + m, m + 1).font = f(1, color=PAPER)
    ws.column_dimensions[L(6 + m)].width = 10
c = ws.cell(7, 18, "TOTAL 2027"); c.font = f(8.5, True, "FFFFFF", MONO); c.fill = fill(INK); c.alignment = Alignment(horizontal="center", vertical="center")
for k, w in zip("BCDE", [34, 13, 12, 14]): ws.column_dimensions[k].width = w
ws.column_dimensions["R"].width = 14
gastos = [
    ("Sueldo · persona de ventas", "Mensual", 3), ("Sueldo · persona de video", "Mensual", 6),
    ("Sueldo · persona que programa", "Mensual", 9), ("Sueldo · decoradora junior", "Mensual", 10),
    ("Seguro Social del equipo", "Mensual", 3),
    ("Contador", "Mensual", 1), ("Registro de la empresa", "Una vez", 2), ("Registro de la marca", "Una vez", 3),
    ("Renta de la oficina", "Mensual", 10), ("Mudanza y muebles", "Una vez", 10),
    ("Capacitación · 1er semestre", "Una vez", 2), ("Capacitación · 2º semestre", "Una vez", 8),
]
dv_p = DataValidation(type="list", formula1='"Mensual,Una vez"'); ws.add_data_validation(dv_p)
dv_m = DataValidation(type="whole", operator="between", formula1="1", formula2="12"); ws.add_data_validation(dv_m)
g0 = 8
for i, (g, tp, mi) in enumerate(gastos):
    r = g0 + i
    for col, v in ((2, g), (3, tp), (4, mi), (5, None)):
        c = ws.cell(r, col, v); c.font = f(10, col == 2, INK if col == 2 else INK2); c.border = line
        c.alignment = Alignment(vertical="center", indent=1)
        if col in (3, 4, 5): c.fill = INPUT
    ws.cell(r, 5).number_format = '"$"#,##0'
    dv_p.add(ws.cell(r, 3)); dv_m.add(ws.cell(r, 4))
    for m in range(12):
        col = 6 + m; M = f"{L(col)}$6"
        c = ws.cell(r, col, f'=IF(OR($E{r}="",$D{r}=""),0,IF($C{r}="Mensual",IF({M}>=$D{r},$E{r},0),IF({M}=$D{r},$E{r},0)))')
        c.number_format = '"$"#,##0;-"$"#,##0;"–"'; c.font = f(9.5, name=MONO, color=INK2); c.border = line
    c = ws.cell(r, 18, f"=SUM(F{r}:Q{r})"); c.number_format = '"$"#,##0;-"$"#,##0;"–"'; c.font = f(10, True, name=MONO); c.border = line
    ws.row_dimensions[r].height = 22
ge = g0 + len(gastos) - 1
tr = ge + 1
ws.cell(tr, 2, "Gasto nuevo del mes").font = f(10, True)
ws.cell(tr + 1, 2, "Gasto nuevo acumulado").font = f(10, True, INK2)
for m in range(13):
    col = 6 + m if m < 12 else 18; cl = L(col)
    c = ws.cell(tr, col, f"=SUM({cl}{g0}:{cl}{ge})"); c.number_format = '"$"#,##0;-"$"#,##0;"–"'; c.font = f(10, True, name=MONO); c.fill = fill(ACC_SOFT)
    if m < 12:
        c = ws.cell(tr + 1, col, f"=SUM($F${tr}:{cl}{tr})"); c.number_format = '"$"#,##0;-"$"#,##0;"–"'; c.font = f(9.5, name=MONO, color=INK2)
# Comparación con 2026
cr = tr + 3
ws.cell(cr, 2, "COMPARAR CON LO QUE GANAMOS").font = f(9, True, ACCENT, MONO)
ws.cell(cr + 1, 2, "Lo que cobró NEMBO en 2026 (contador)").font = f(10, True)
c = ws.cell(cr + 1, 5); c.fill = INPUT; c.number_format = '"$"#,##0'; c.border = line
ws.cell(cr + 2, 2, "Cobro promedio al mes en 2026").font = f(10, color=INK2)
c = ws.cell(cr + 2, 5, f'=IF(E{cr + 1}="","",E{cr + 1}/12)'); c.number_format = '"$"#,##0'; c.font = f(10, True)
ws.cell(cr + 3, 2, "Gasto nuevo de diciembre vs. cobro promedio").font = f(10, color=INK2)
c = ws.cell(cr + 3, 5, f'=IF(OR(E{cr + 2}="",E{cr + 2}=0),"",Q{tr}/E{cr + 2})'); c.number_format = "0%"; c.font = f(10, True)
ws.cell(cr + 5, 2, "Regla de oro (propuesta): no contratar ni rentar si lo cobrado en el trimestre anterior no alcanza para pagarlo.").font = f(9, color=MUTED, italic=True)
ws.cell(cr + 6, 2, "Meses de inicio tomados del calendario del plan. Montos en blanco: no hay datos de 2026 todavía.").font = f(9, color=MUTED, italic=True)
ws.freeze_panes = "F8"

# ---------------------------------------------------------------- Proyectos
ws = wb.create_sheet("Proyectos", 3)
title(ws, "03 · Proyectos", "Proyectos de trabajo 2027.",
      "Fechas de inicio aproximadas, por confirmar. La alerta se enciende sola si pasa la fecha de entrega y el proyecto no está entregado.")
pcols = ["Proyecto", "Lugar", "Inicio", "Entrega", "Responsable", "Estado", "Alerta", "Nota"]
header(ws, 6, 2, pcols)
for k, w in zip("BCDEFGHI", [40, 22, 13, 13, 22, 14, 14, 50]): ws.column_dimensions[k].width = w
proys = [
    ("Restauración de la barra · parte 1", "KuNalé · Comedor 1", D(2026, 12, 14), D(2027, 1, 29), "Alan Soria", "En curso", "Alan y Fernando la diseñan y dan seguimiento (dic). Taller del 18 al 27 de enero, instalación el 28 y 29."),
    ("Arco publicitario", "KuNalé · Comedor 1", D(2026, 12, 14), D(2027, 1, 22), "Ricardo López", "En curso", "Ricardo lo diseña (dic) y se manda a imprimir. Impresión del 11 al 13 de enero, instalación el 14 y 15. Entrega formal el 22."),
    ("Restauración de la barra · parte 2", "KuNalé · Comedor 1", D(2027, 2, 8), D(2027, 3, 26), "Alan Soria", "Por iniciar", "Diseño en febrero, taller del 1 al 12 de marzo, instalación del 22 al 26 de marzo."),
    ("Barra nueva", "KuNalé · Comedor 2", D(2027, 2, 1), D(2027, 3, 19), "Alan Soria", "Por iniciar", "Diseño del 1 al 5 de febrero, taller del 8 al 26 de febrero, instalación del 15 al 19 de marzo."),
    ("Registro de empresa y marca, y altas en el Seguro Social", "NEMBO", D(2027, 1, 11), D(2027, 3, 15), "Víctor Leal", "Por iniciar", "Contador y revisión de marca el 29 ene, empresa el 26 feb, solicitud de marca el 12 mar, altas el 15 mar (propuesta)."),
    ("Búsqueda de oficinas y mudanza", "NEMBO", D(2027, 5, 14), D(2027, 10, 1), "Víctor Leal", "Por iniciar", "Buscar en mayo, elegir en julio, mudarnos en octubre (propuesta)."),
]
dv_e = DataValidation(type="list", formula1='"Por iniciar,En curso,Entregado,Pausado"')
ws.add_data_validation(dv_e)
for i, (pr, lug, ini, ent, resp, est, nota) in enumerate(proys):
    r = 7 + i
    for col, v in ((2, pr), (3, lug), (4, ini), (5, ent), (6, resp), (7, est), (9, nota)):
        c = ws.cell(r, col, v); c.font = f(10, col == 2, INK if col == 2 else INK2)
        if col in (2, 3, 4, 5, 6, 7): c.fill = INPUT
    for col in (4, 5): ws.cell(r, col).number_format = "[$-080A]dd mmm yyyy"
    ws.cell(r, 8, f'=IF(G{r}="Entregado","Entregado",IF(TODAY()>E{r},"Atrasado","A tiempo"))').font = f(10, True)
    dv_e.add(ws.cell(r, 7))
    for col in range(2, 10):
        ws.cell(r, col).border = line
        ws.cell(r, col).alignment = Alignment(vertical="center", indent=1, wrap_text=col == 9)
    ws.row_dimensions[r].height = 28
pe = 7 + len(proys) - 1
ws.conditional_formatting.add(f"H7:H{pe}", CellIsRule(operator="equal", formula=['"Atrasado"'], fill=fill(RISK), font=Font(name=BODY, bold=True, color="8A1F1F")))
ws.conditional_formatting.add(f"H7:H{pe}", CellIsRule(operator="equal", formula=['"A tiempo"'], fill=fill(ACC_SOFT), font=Font(name=BODY, bold=True, color="005E70")))
ws.conditional_formatting.add(f"H7:H{pe}", CellIsRule(operator="equal", formula=['"Entregado"'], fill=fill(SURF2), font=Font(name=BODY, bold=True, color=INK2)))
ws.cell(pe + 2, 2, "Comedores 1 y 2 de KuNalé, como los nombró dirección. Fechas exactas de inicio y entrega por confirmar.").font = f(9, color=MUTED, italic=True)

# ---------------------------------------------------------- Comedores KuNalé
ws = wb.create_sheet("Comedores KuNalé", 4)
title(ws, "04 · Comedores KuNalé", "Semana por semana.",
      "Cada fase ocupa solo a quien aparece en «Quién». La fila «Personas ocupadas» suma por semana; azul = en el tope de 3, dorado = se pasó del tope. Fases propuestas, por validar.")
ccols2 = ["Proyecto", "Fase", "Inicio", "Fin", "Quién", "Personas"]
header(ws, 7, 2, ccols2)
for k, w in zip("BCDEFG", [28, 13, 11, 11, 20, 10]): ws.column_dimensions[k].width = w
D0 = D(2026, 12, 14); NW = 16
for wk in range(NW):
    col = 8 + wk
    ws.column_dimensions[L(col)].width = 5.2
    c = ws.cell(6, col, D0 + dt.timedelta(days=7 * wk)); c.number_format = "[$-080A]mmm"; c.font = f(8, True, MUTED, MONO)
    c.alignment = Alignment(horizontal="center")
    c = ws.cell(7, col, f"={L(col)}6"); c.number_format = "dd"; c.font = f(8.5, True, "FFFFFF", MONO); c.fill = fill(INK)
    c.alignment = Alignment(horizontal="center", vertical="center")
fases = [
    ("Arco publicitario · Comedor 1", "Diseño", D(2026, 12, 14), D(2026, 12, 23), "Ricardo", 1),
    ("Arco publicitario · Comedor 1", "Impresión", D(2027, 1, 11), D(2027, 1, 13), "Ricardo", 1),
    ("Arco publicitario · Comedor 1", "Instalación", D(2027, 1, 14), D(2027, 1, 15), "Alan (con Ricardo)", 1),
    ("Barra · parte 1 · Comedor 1", "Diseño", D(2026, 12, 14), D(2026, 12, 23), "Alan y Fernando", 2),
    ("Barra · parte 1 · Comedor 1", "Taller", D(2027, 1, 18), D(2027, 1, 27), "Fernando y Ricardo", 2),
    ("Barra · parte 1 · Comedor 1", "Instalación", D(2027, 1, 28), D(2027, 1, 29), "Alan", 1),
    ("Barra nueva · Comedor 2", "Diseño", D(2027, 2, 1), D(2027, 2, 5), "Alan", 1),
    ("Barra nueva · Comedor 2", "Taller", D(2027, 2, 8), D(2027, 2, 26), "Fernando y Ricardo", 2),
    ("Barra nueva · Comedor 2", "Instalación", D(2027, 3, 15), D(2027, 3, 19), "Alan y Fernando", 2),
    ("Barra · parte 2 · Comedor 1", "Diseño", D(2027, 2, 8), D(2027, 2, 12), "Alan", 1),
    ("Barra · parte 2 · Comedor 1", "Taller", D(2027, 3, 1), D(2027, 3, 12), "Fernando y Ricardo", 2),
    ("Barra · parte 2 · Comedor 1", "Instalación", D(2027, 3, 22), D(2027, 3, 26), "Alan y Ricardo", 2),
]
dv_f = DataValidation(type="list", formula1='"Diseño,Taller,Impresión,Instalación"'); ws.add_data_validation(dv_f)
f0 = 8
for i, (pr, fa, ini, fin, qui, n) in enumerate(fases):
    r = f0 + i
    for col, v in ((2, pr), (3, fa), (4, ini), (5, fin), (6, qui), (7, n)):
        c = ws.cell(r, col, v); c.fill = INPUT; c.font = f(10, col == 2, INK if col == 2 else INK2)
        c.border = line; c.alignment = Alignment(vertical="center", indent=1)
    for col in (4, 5): ws.cell(r, col).number_format = "[$-080A]dd mmm"
    dv_f.add(ws.cell(r, 3))
    for wk in range(NW):
        col = 8 + wk; W_ = f"{L(col)}$6"
        c = ws.cell(r, col, f'=IF(AND($D{r}<={W_}+6,$E{r}>={W_}),$G{r},"")')
        c.alignment = Alignment(horizontal="center", vertical="center"); c.font = f(9, True, INK, MONO)
        c.border = Border(bottom=thin, left=Side(style="thin", color="E4E5E6"))
    ws.row_dimensions[r].height = 22
fe = f0 + len(fases) - 1
grid2 = f"H{f0}:{L(8 + NW - 1)}{fe}"
for fa, col in (("Diseño", CLOUD), ("Taller", ACCENT), ("Impresión", ACCENT), ("Instalación", INK)):
    ws.conditional_formatting.add(grid2, FormulaRule(formula=[f'AND(H{f0}<>"",$C{f0}="{fa}")'], fill=fill(col), font=Font(name=MONO, bold=True, color="FFFFFF" if fa != "Diseño" else INK), stopIfTrue=True))
# carga semanal
lr2 = fe + 1
ws.cell(lr2, 2, "Personas ocupadas").font = f(10, True)
ws.cell(lr2 + 1, 2, "Equipo total").font = f(10, color=INK2)
ws.cell(lr2 + 2, 2, "Máximo recomendado").font = f(10, color=INK2)
ws.cell(lr2 + 2, 7, 3).fill = INPUT
ws.cell(lr2 + 2, 7).font = f(10, True)
ing = f"'Calendario 2027'!B{hito_row('Ingreso: ejecutivo de cuentas / ventas')}"
for wk in range(NW):
    col = 8 + wk; cl = L(col)
    c = ws.cell(lr2, col, f"=SUM({cl}{f0}:{cl}{fe})"); c.font = f(10, True, INK, MONO); c.alignment = Alignment(horizontal="center")
    c = ws.cell(lr2 + 1, col, f"=7+IF({cl}$6>={ing},1,0)"); c.font = f(9, color=MUTED, name=MONO); c.alignment = Alignment(horizontal="center")
    for rr in (lr2, lr2 + 1): ws.cell(rr, col).border = line
ws.conditional_formatting.add(f"H{lr2}:{L(8 + NW - 1)}{lr2}", FormulaRule(formula=[f"H{lr2}>$G${lr2 + 2}"], fill=fill(GOLD), font=Font(name=MONO, bold=True, color=INK)))
ws.conditional_formatting.add(f"H{lr2}:{L(8 + NW - 1)}{lr2}", FormulaRule(formula=[f"H{lr2}=$G${lr2 + 2}"], fill=fill(CLOUD)))
ws.conditional_formatting.add(f"H{lr2}:{L(8 + NW - 1)}{lr2}", FormulaRule(formula=[f"AND(H{lr2}>0,H{lr2}<$G${lr2 + 2})"], fill=fill(ACC_SOFT)))
ws.cell(lr2 + 5, 2, "Aparte de estas fases, cada semana se hacen de 23 a 26 menús: es trabajo fijo que no se detiene.").font = f(9, color=MUTED, italic=True)
ws.cell(lr2 + 4, 2, "Si una persona aparece en dos fases de la misma semana, se cuenta dos veces: revisa la columna «Quién».").font = f(9, color=MUTED, italic=True)
ws.freeze_panes = "H8"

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
