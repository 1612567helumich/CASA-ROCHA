"""Un solo Excel sencillo para Casa Rocha: sismo estático (MDOC CFE 2015, 3.3.5) y revisión de muros (NTC 2023).

PB: muros de tabique y castillos de concreto K. PA: todo de tabique; los castillos de concreto K de PA se pegaron al
muro de tabique de al lado (muro corrido) o quedaron como muro de tabique suelto.
Las fuerzas de cada muro salen del mismo libro (hoja REPARTO), así el análisis y la revisión no se desfasan.

Uso: python3 hoja_sismo_muros.py SALIDA.xlsx
"""
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

SALIDA = sys.argv[1]

# ----------------------------------------------------------------------------- muros
# (muro, planta, dir., material, castillo, posición del eje (m), L a paños (m), t (cm), dónde (ejes del plano de Diego), nota)
# Posición: x del muro si va en Y; y del muro si va en X (modelo R1.2). L: la de la hoja de muros R1.1 (a paños, como el plano).
T, C = "TABIQUE", "CONCRETO"
MUROS = [
    ("PB-X-1.60-1", "PB", "Y", T, "", -1.600, 2.925, 15, "Eje A, de 7 a 8", ""),
    ("PB-A-1", "PB", "Y", T, "", 0.000, 24.371, 15, "Eje B, del frente al 8", ""),
    ("PB-B-1", "PB", "Y", C, "K7", 2.925, 0.45, 15, "Eje C, de 1 a 2", ""),
    ("PB-E-1", "PB", "Y", T, "", 4.925, 1.024, 15, "Eje D, desde 5", ""),
    ("PB-E-2", "PB", "Y", T, "", 4.925, 0.775, 15, "Eje D, desde 6", ""),
    ("PB-E-3", "PB", "Y", T, "", 4.925, 2.321, 15, "Eje D, hasta 7", ""),
    ("PB-G-1", "PB", "Y", C, "K6", 5.923, 0.85, 25, "Eje E, de 2 a 3", ""),
    ("PB-H-1", "PB", "Y", T, "", 7.250, 2.925, 15, "Eje F, de 7 a 8", ""),
    ("PB-J-1", "PB", "Y", T, "", 8.850, 24.371, 15, "Eje G, del frente al 8", ""),
    ("PB-4-2", "PB", "X", T, "", 5.346, 1.201, 15, "Eje 1, entre B y C", "Lleva malla 6x6-8/8 en una cara: no se cuenta."),
    ("PB-4-MB", "PB", "X", C, "K4", 5.346, 0.80, 15, "Eje 1, junto a C", ""),
    ("PB-5-1", "PB", "X", C, "K4", 5.946, 0.80, 15, "Eje 2, junto a C", ""),
    ("PB-5-2", "PB", "X", C, "K4", 5.946, 0.80, 15, "Eje 2, junto a E", ""),
    ("PB-6-MA", "PB", "X", C, "K3", 6.948, 0.70, 15, "Eje 3, junto a B", ""),
    ("PB-6-1", "PB", "X", T, "", 6.948, 1.55, 15, "Eje 3, entre B y C", ""),
    ("PB-6-MB", "PB", "X", C, "K4", 6.948, 0.80, 15, "Eje 3, junto a C", ""),
    ("PB-6-MG", "PB", "X", C, "K5", 6.948, 0.60, 15, "Eje 3, junto a E", ""),
    ("PB-6-MJ", "PB", "X", C, "K2", 6.948, 0.50, 15, "Eje 3, junto a G", ""),
    ("PB-8-1", "PB", "X", C, "K3", 9.950, 0.70, 15, "Eje 4, junto a G", ""),
    ("PB-11-ME", "PB", "X", C, "K3", 15.447, 0.70, 15, "Eje 5, junto a D", ""),
    ("PB-11-1", "PB", "X", T, "", 15.447, 2.675, 15, "Eje 5, entre D y G", ""),
    ("PB-11-MJ", "PB", "X", C, "K3", 15.447, 0.70, 15, "Eje 5, junto a G", ""),
    ("PB-12-ME", "PB", "X", C, "K3", 17.446, 0.70, 15, "Eje 6, junto a D", ""),
    ("PB-12-1", "PB", "X", T, "", 17.446, 2.675, 15, "Eje 6, entre D y G", ""),
    ("PB-12-MJ", "PB", "X", C, "K3", 17.446, 0.70, 15, "Eje 6, junto a G", ""),
    ("PB-14-1", "PB", "X", T, "", 21.446, 1.20, 15, "Eje 7, desde A", ""),
    ("PB-14-MA", "PB", "X", C, "K4", 21.446, 0.80, 15, "Eje 7, en el cruce con B", ""),
    ("PB-14-2", "PB", "X", C, "K4", 21.446, 0.80, 15, "Eje 7, en el cruce con D", ""),
    ("PB-14-3", "PB", "X", C, "K4", 21.446, 0.80, 15, "Eje 7, junto a G", ""),
    ("PB-15-1", "PB", "X", T, "", 24.371, 0.777, 15, "Eje 8, junto a B", ""),
    ("PA-A-1", "PA", "Y", T, "", 0.000, 12.102, 15, "Eje J, hasta 14", ""),
    ("PA-A-2", "PA", "Y", T, "", 0.000, 5.60, 15, "Eje J, de 15 a 17", ""),
    ("PA-X3.03-1", "PA", "Y", T, "", 3.029, 1.60, 15, "10 cm a la derecha del eje L, de 15 a 16", ""),
    ("PA-C-1", "PA", "Y", T, "", 3.427, 0.85, 15, "Eje M, desde 14", ""),
    ("PA-X4.33-1", "PA", "Y", T, "", 4.327, 2.20, 15, "10 cm a la izquierda del eje N, desde 9", ""),
    ("PA-X4.33-2", "PA", "Y", T, "", 4.327, 0.95, 15, "10 cm a la izquierda del eje N, hasta 12", ""),
    ("PA-D-1", "PA", "Y", T, "", 4.426, 4.00, 15, "Eje N, de 16 a 17", ""),
    ("PA-F-1", "PA", "Y", T, "", 5.422, 4.921, 15, "Eje P, hasta 15", ""),
    ("PA-X5.82-1", "PA", "Y", T, "", 5.822, 1.60, 15, "10 cm a la izquierda del eje Q, de 15 a 16", ""),
    ("PA-G-1", "PA", "Y", T, "", 5.923, 4.177, 15, "Eje Q, de 9 a 11",
     "Corrido: PA-G-1 + K6 (3.025 + 0.85 + 0.30 de los dos cruces)."),
    ("PA-J-1", "PA", "Y", T, "", 8.850, 14.498, 15, "Eje R, de 11 a 17", ""),
    ("PA-3-1", "PA", "X", T, "", 2.921, 1.00, 15, "Eje 9, desde J", ""),
    ("PA-3-2", "PA", "X", T, "", 2.921, 2.423, 15, "Eje 9, hasta Q", ""),
    ("PA-5-1", "PA", "X", T, "", 5.946, 1.721, 15, "Eje 10, hasta Q", "Corrido: PA-5-1 + K4 (0.921 + 0.80)."),
    ("PA-6-1", "PA", "X", T, "", 6.948, 0.60, 15, "Eje 11, desde Q", "Era el castillo K5 (60 cm)."),
    ("PA-6-2", "PA", "X", T, "", 6.948, 0.50, 15, "Eje 11, junto a R", "Era el castillo K2 (50 cm)."),
    ("PA-7-1", "PA", "X", T, "", 7.871, 4.327, 15, "Eje 12, desde J", ""),
    ("PA-8-1", "PA", "X", T, "", 9.950, 0.933, 15, "Eje 13, desde P", ""),
    ("PA-8-2", "PA", "X", T, "", 9.950, 1.15, 15, "Eje 13, hasta R", "Corrido: PA-8-2 + K3 (0.45 + 0.70)."),
    ("PA-Y14.02-1", "PA", "X", T, "", 14.021, 4.247, 15, "Eje 14, desde J", ""),
    ("PA-Y14.25-1", "PA", "X", T, "", 14.247, 2.603, 15, "23 cm arriba del eje 14, hasta R", ""),
    ("PA-Y15.85-1", "PA", "X", T, "", 15.846, 3.427, 15, "Eje 15, de J a M", ""),
    ("PA-Y15.85-2", "PA", "X", T, "", 15.846, 3.428, 15, "Eje 15, de P a R", ""),
    ("PA-12-1", "PA", "X", T, "", 17.446, 2.204, 15, "Eje 16, desde J", ""),
    ("PA-12-2", "PA", "X", T, "", 17.446, 0.475, 15, "Eje 16, hasta M", ""),
    ("PA-12-3", "PA", "X", T, "", 17.446, 0.55, 15, "Eje 16, desde P", "Era el castillo K9 (55 cm)."),
    ("PA-12-4", "PA", "X", T, "", 17.446, 2.278, 15, "Eje 16, hasta R", "Corrido: PA-12-4 + K3 (1.578 + 0.70)."),
    ("PA-14-1", "PA", "X", T, "", 21.446, 1.00, 15, "Eje 17, desde J", "Corrido: K2 + PA-14-1 (0.50 + 0.50)."),
    ("PA-14-2", "PA", "X", T, "", 21.446, 3.148, 15, "Eje 17, de L a Q",
     "Corrido: PA-14-2 + K4 + PA-14-2B (1.673 + 0.80 + 0.675)."),
    ("PA-14-3", "PA", "X", T, "", 21.446, 1.05, 15, "Eje 17, hasta R", "Era el castillo K8 (105 cm)."),
]
VARILLAS = {"K2": 4, "K3": 8, "K4": 8, "K5": 6, "K6": 10, "K7": 6}  # varillas #4 de cada castillo (plano de castillos)
N = len(MUROS)
R0, R1 = 5, 4 + N  # renglones de los muros en MUROS y REPARTO

# ----------------------------------------------------------------------------- estilos
A_ = "Arial"
f_tit = Font(name=A_, size=14, bold=True)
f_sec = Font(name=A_, size=11, bold=True, color="1F3864")
f_enc = Font(name=A_, size=9, bold=True)
f_txt = Font(name=A_, size=10)
f_nota = Font(name=A_, size=9, italic=True, color="595959")
f_in = Font(name=A_, size=10, color="0000FF")
f_res = Font(name=A_, size=10, bold=True)
amar = PatternFill("solid", fgColor="FFFF99")
gris = PatternFill("solid", fgColor="DDE4EE")
verde = PatternFill("solid", fgColor="E2EFDA")
fino = Side(style="thin", color="A6A6A6")
caja = Border(left=fino, right=fino, top=fino, bottom=fino)
centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
izq = Alignment(horizontal="left", vertical="center")
OK_FILL, OK_FONT = PatternFill("solid", fgColor="C6EFCE"), Font(name=A_, size=10, bold=True, color="006100")
NO_FILL, NO_FONT = PatternFill("solid", fgColor="FFC7CE"), Font(name=A_, size=10, bold=True, color="9C0006")
DOS, TRES = "0.00", "0.000"

wb = Workbook()


def hoja(nombre, anchos, color=None):
    ws = wb.create_sheet(nombre)
    for i, a in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = a
    ws.sheet_view.showGridLines = False
    if color:
        ws.sheet_properties.tabColor = color
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def put(ws, ref, valor, font=f_txt, fill=None, fmt=None, al=None, borde=True):
    c = ws[ref]
    c.value = valor
    c.font = font
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    if al:
        c.alignment = al
    if borde:
        c.border = caja
    return c


def texto(ws, ref, valor, font=f_nota):
    """Texto de una línea, sin caja ni ajuste: se sale a las celdas vacías de la derecha."""
    return put(ws, ref, valor, font, borde=False)


def encabezado(ws, fila, textos, alto=40, col0=1):
    for j, t in enumerate(textos):
        put(ws, f"{get_column_letter(col0 + j)}{fila}", t, f_enc, gris, al=centro)
    ws.row_dimensions[fila].height = alto


def semaforo(ws, rango, celda):
    """Verde si dice CUMPLE, rojo si empieza con NO."""
    ws.conditional_formatting.add(rango, FormulaRule(formula=[f'LEFT({celda},2)="NO"'], fill=NO_FILL, font=NO_FONT))
    ws.conditional_formatting.add(rango, FormulaRule(formula=[f'{celda}="CUMPLE"'], fill=OK_FILL, font=OK_FONT))


def rojo_si_pasa(ws, rango, celda):
    ws.conditional_formatting.add(rango, FormulaRule(formula=[f"AND(ISNUMBER({celda}),{celda}>1)"], fill=NO_FILL,
                                                     font=NO_FONT))


# ============================================================================= DATOS
ws_d = hoja("DATOS", [52, 12, 10, 14, 14, 14, 14])
ws = ws_d
texto(ws, "A1", "DATOS — se captura solo lo amarillo", f_tit)
filas = {}


def seccion(fila, titulo, cabeza=("Dato", "Valor", "Unidad", "De dónde sale")):
    texto(ws, f"A{fila}", titulo, f_sec)
    for j, t in enumerate(cabeza):
        put(ws, f"{get_column_letter(1 + j)}{fila + 1}", t, f_enc, gris, al=centro)
    ws.merge_cells(f"D{fila + 1}:G{fila + 1}")


def dato(fila, clave, nombre, valor, unidad, fuente, entrada=False, fmt=None):
    filas[clave] = f"DATOS!$B${fila}"
    put(ws, f"A{fila}", nombre)
    put(ws, f"B{fila}", valor, f_in if entrada else f_txt, amar if entrada else None, fmt, Alignment(horizontal="center"))
    put(ws, f"C{fila}", unidad, al=Alignment(horizontal="center"))
    put(ws, f"D{fila}", fuente, f_nota)
    ws.merge_cells(f"D{fila}:G{fila}")


seccion(3, "1. SISMO")
dato(5, "c", "c = V0/W (lo más alto de la curva verde de PRODISIS)", 0.1705, "g",
     "PRODISIS (Q 2, R0 2, ρ 0.8, α 0.8), ya reducido. CFE ec. 3.8, pág. 80", True, "0.0000")
dato(6, "FC", "FC: factor de carga con sismo", 1.1, "—", "NTC-Criterios 3.4.1 b (1-250 pág. 7)", True, "0.0")
dato(7, "cond", "Muros: Empotrado o Voladizo", "Empotrado", "—", "Empotrado: la losa no los deja girar (k con 12 EI)", True)
dato(8, "H", "H: altura libre de los muros", 2.75, "m", "Entrepiso de 3.00 m menos la losa", True, DOS)
dato(9, "Htot", "Altura de la casa", "=MAX(B38:B39)", "m", "CFE 3.3.5 (pág. 78): estático hasta 20 m si es irregular", fmt=DOS)
dato(10, "aplica", "¿Se puede usar el método estático?", '=IF(B9<=20,"SÍ","NO")', "—", "Tu casa es irregular (condición 11)")
dato(11, "esb", "Esbeltez H/t del tabique de 15 cm", "=B8*100/15", "—", "No más de 25: NTC-M 6.1.3 (1000-1486 pág. 380)",
     fmt="0.0")
ws_d.conditional_formatting.add("B10", FormulaRule(formula=['B10="NO"'], fill=NO_FILL, font=NO_FONT))
dv = DataValidation(type="list", formula1='"Empotrado,Voladizo"', allow_blank=False)
ws.add_data_validation(dv)
dv.add("B7")

seccion(13, "2. MATERIALES")
dato(15, "fm", "Tabique: f'm", 20, "kg/cm²", "NTC-M tabla 2.8.1.4 (1000-1486 pág. 344)", True)
dato(16, "vm", "Tabique: v'm", 2, "kg/cm²", "Criterio del calculista (el de la hoja de muros R1.1)", True)
dato(17, "Em", "Tabique: Em = 600·f'm", "=600*B15", "kg/cm²", "NTC-M 2.8.5.4 (pág. 348)", fmt="#,##0")
dato(18, "Gm", "Tabique: Gm = 0.2·Em", "=0.2*B17", "kg/cm²", "NTC-M 2.8.6.4.1 (pág. 349)", fmt="#,##0")
dato(19, "fc", "Concreto de los castillos K de PB: f'c", 250, "kg/cm²", "Plano de castillos (piers R1.2)", True)
dato(20, "Ec", "Concreto: Ec = 14,000·√f'c", "=14000*SQRT(B19)", "kg/cm²", "NTC-C, concreto clase 1", fmt="#,##0")
dato(21, "Gc", "Concreto: Gc = Ec/2.4", "=B20/2.4", "kg/cm²", "Con ν = 0.2", fmt="#,##0")
dato(22, "fy4", "Varillas #4 de los castillos K: fy", 4200, "kg/cm²", "Plano de castillos", True, "#,##0")
dato(23, "pt", "Estribos de los castillos K: pt", 0.0025, "—", "El mínimo: NTC-C 6.5.6.2 (751-1000 pág. 147)", True, "0.0000")
dato(24, "As1", "Castillo K1 (ARMEX 15×15-4): As", 1.96, "cm²", "4 varillas de 5/16\"", True)
dato(25, "fyA", "ARMEX: fy", 5000, "kg/cm²", "Nota del plano LA-18", True, "#,##0")
dato(26, "hc", "Castillo de la orilla del muro: lado hc", 15, "cm", "NTC-M 6.2.1.1", True)

seccion(28, "3. FACTORES DE RESISTENCIA")
dato(30, "FRm", "FR cortante, tabique", 0.7, "—", "NTC-M 6.5.1.5 (1000-1486 pág. 387)", True)
dato(31, "FRp", "FR compresión, tabique", 0.6, "—", "NTC-M 6.4.1.1 (pág. 385)", True)
dato(32, "FE", "FE, muros de orilla", 0.6, "—", "NTC-M 3.1.2.3.1 a (pág. 352)", True)
dato(33, "FRcv", "FR cortante, concreto", 0.75, "—", "NTC-C 3.8.2 (751-1000 pág. 64)", True)
dato(34, "FRcf", "FR flexión, concreto", 0.9, "—", "NTC-C 3.8.2 (751-1000 pág. 64)", True)

texto(ws, "A36", "4. NIVELES (del modelo R1.2)", f_sec)
for j, t in enumerate(["Nivel", "h sobre el piso (m)", "W del nivel (t)", "x CM (m)", "y CM (m)", "b en X (m)", "b en Y (m)"]):
    put(ws, f"{get_column_letter(1 + j)}37", t, f_enc, gris, al=centro)
ws.row_dimensions[37].height = 28
NIVELES = [("N+6.00 (techo de PA)", 6, 156.24, 4.298, 12.886, 8.85, 19.527),
           ("N+3.00 (techo de PB)", 3, 210.70, 4.172, 14.283, 10.85, 22.452)]
for i, nv in enumerate(NIVELES):
    r = 38 + i
    put(ws, f"A{r}", nv[0])
    for j, v in enumerate(nv[1:]):
        put(ws, f"{get_column_letter(2 + j)}{r}", v, f_in, amar, DOS if j < 2 else TRES, Alignment(horizontal="center"))
texto(ws, "A40", "CM: centro de masas. b: lado de la planta (para la torsión, CFE pág. 82).")
D = filas

# ============================================================================= MUROS
ws_m = hoja("MUROS", [4, 13, 7, 5, 11, 8, 38, 9, 8, 7, 52])
ws = ws_m
texto(ws, "A1", f"MUROS — {N} muros: 30 de PB y 30 de PA", f_tit)
texto(ws, "A2", "PB: tabique + 17 castillos de concreto K. PA: todo de tabique (los castillos K de PA se pegaron al muro de "
                "al lado). L a paños, como el plano. Dónde: con los ejes del plano de Diego (piers R1.2).")
encabezado(ws, 4, ["#", "Muro", "Planta", "Dir.", "Material", "Castillo", "Dónde (plano de Diego)",
                   "Posición (m)", "L (m)", "t (cm)", "Nota"], alto=30)
for i, (mu, pl, di, mat, k, pos, L, t, donde, nota) in enumerate(MUROS):
    r = R0 + i
    put(ws, f"A{r}", i + 1, al=Alignment(horizontal="center"))
    put(ws, f"B{r}", mu, f_res)
    put(ws, f"C{r}", pl, al=Alignment(horizontal="center"))
    put(ws, f"D{r}", di, al=Alignment(horizontal="center"))
    put(ws, f"E{r}", mat, f_in, amar, al=Alignment(horizontal="center"))
    put(ws, f"F{r}", k or None, al=Alignment(horizontal="center"))
    put(ws, f"G{r}", donde)
    put(ws, f"H{r}", pos, f_in, amar, TRES, Alignment(horizontal="center"))
    put(ws, f"I{r}", L, f_in, amar, TRES, Alignment(horizontal="center"))
    put(ws, f"J{r}", t, f_in, amar, al=Alignment(horizontal="center"))
    put(ws, f"K{r}", nota or None, f_nota)
texto(ws, f"A{R1 + 2}", "Posición: x del muro si va en Y, y del muro si va en X (m desde el eje B de PB / J de PA, y desde el "
                        "frente). Sale del modelo R1.2 y sirve para la torsión.")
dv = DataValidation(type="list", formula1='"TABIQUE,CONCRETO"', allow_blank=False)
ws.add_data_validation(dv)
dv.add(f"E{R0}:E{R1}")
ws.freeze_panes = "C5"

# ============================================================================= ESTATICO
ws_e = hoja("ESTATICO", [21, 9, 10, 11, 13, 13, 11, 10, 10, 10, 11, 10, 10])
ws = ws_e
texto(ws, "A1", "ESTÁTICO — cuánto empuja el sismo (MDOC CFE 2015, 3.3.5)", f_tit)
texto(ws, "A3", "1. FUERZA EN CADA NIVEL Y CORTANTE DE CADA PISO (ec. 3.8 y 3.10, pág. 80)", f_sec)
encabezado(ws, 4, ["Nivel", "h (m)", "W (t)", "W·h (t·m)", "F = V0·W·h/ΣW·h (t)", "Piso de abajo",
                   "V del piso (t)", "Vu = FC·V (t)"])
for i, (r, piso) in enumerate(((5, "PA"), (6, "PB"))):
    d = 38 + i
    put(ws, f"A{r}", f"=DATOS!A{d}")
    put(ws, f"B{r}", f"=DATOS!B{d}", fmt=DOS)
    put(ws, f"C{r}", f"=DATOS!C{d}", fmt=DOS)
    put(ws, f"D{r}", f"=B{r}*C{r}", fmt=DOS)
    put(ws, f"E{r}", f"=$B$10*D{r}/$D$7", f_res, fmt=DOS)
    put(ws, f"F{r}", piso, al=Alignment(horizontal="center"))
    put(ws, f"G{r}", "=E5" if r == 5 else "=E5+E6", f_res, fmt=DOS)
    put(ws, f"H{r}", f"=G{r}*{D['FC']}", f_res, fmt=DOS)
put(ws, "A7", "Total", f_res, verde)
put(ws, "B7", None, fill=verde)
put(ws, "C7", "=C5+C6", f_res, verde, DOS)
put(ws, "D7", "=D5+D6", f_res, verde, DOS)
put(ws, "E7", "=E5+E6", f_res, verde, DOS)
put(ws, "A9", "c = V0/W", f_res)
put(ws, "B9", f"={D['c']}", f_res, fmt="0.0000")
put(ws, "A10", "V0 = c·W (t)", f_res)
put(ws, "B10", "=B9*C7", f_res, verde, DOS)
texto(ws, "C10", "← el cortante en la base. Arriba empuja más porque se mueve más (F crece con la altura h).")

texto(ws, "A12", "2. TORSIÓN (3.3.5.3, ec. 3.15 y 3.16, págs. 81–82)", f_sec)
encabezado(ws, 13, ["Piso", "Sismo", "V (t)", "Σk de sus muros (t/m)", "Centro de torsión CT (m)",
                    "Centro de masas de arriba (m)", "es = CM − CT (m)", "b (m)", "e1 (m)", "e2 (m)", "J (t·m)",
                    "V·e1/J", "V·e2/J"], alto=42)
R_TOR = {("PA", "X"): 14, ("PA", "Y"): 15, ("PB", "X"): 16, ("PB", "Y"): 17}
rg = lambda col: f"REPARTO!${col}${R0}:${col}${R1}"
rgm = lambda col: f"MUROS!${col}${R0}:${col}${R1}"
for (piso, sis), r in R_TOR.items():
    put(ws, f"A{r}", piso, al=Alignment(horizontal="center"))
    put(ws, f"B{r}", sis, al=Alignment(horizontal="center"))
    put(ws, f"C{r}", "=G5" if piso == "PA" else "=G6", fmt=DOS)
    put(ws, f"D{r}", f'=SUMIFS({rg("G")},{rg("B")},"{piso}",{rg("C")},"{sis}")', fmt="#,##0")
    put(ws, f"E{r}", f'=SUMPRODUCT(({rg("B")}="{piso}")*({rg("C")}="{sis}")*{rg("G")}*{rgm("H")})/D{r}', fmt=TRES)
    cm = "E" if sis == "X" else "D"  # sismo X: el brazo es en y; sismo Y: en x
    if piso == "PA":
        put(ws, f"F{r}", f"=DATOS!{cm}38", fmt=TRES)
    else:
        put(ws, f"F{r}", f"=($E$5*DATOS!{cm}38+$E$6*DATOS!{cm}39)/($E$5+$E$6)", fmt=TRES)
    put(ws, f"G{r}", f"=F{r}-E{r}", fmt=TRES)
    put(ws, f"H{r}", f"=DATOS!{'G' if sis == 'X' else 'F'}{38 if piso == 'PA' else 39}", fmt=TRES)
    put(ws, f"I{r}", f"=IF(G{r}>=0,1,-1)*(1.5*ABS(G{r})+0.05*H{r})", f_res, fmt=TRES)
    put(ws, f"J{r}", f"=IF(G{r}>=0,1,-1)*(0.5*ABS(G{r})-0.05*H{r})", f_res, fmt=TRES)
    put(ws, f"K{r}", f'=SUMPRODUCT(({rg("B")}="{piso}")*{rg("G")}*{rg("H")}^2)', fmt="#,##0")
    put(ws, f"L{r}", f"=C{r}*I{r}/K{r}", fmt="0.000000")
    put(ws, f"M{r}", f"=C{r}*J{r}/K{r}", fmt="0.000000")
texto(ws, "A18", "Sismo X: CT, CM y es son en y; b es el lado en Y. Sismo Y: son en x; b es el lado en X (pág. 82).")
texto(ws, "A19", "e1 = 1.5·es + 0.05·b y e2 = 0.5·es − 0.05·b (ec. 3.15 y 3.16): a cada muro se le pone la que le dé más.")
texto(ws, "A20", "CT y J salen de las rigideces k de los muros (NTC-M 3.1.3.1.2, 1000-1486 pág. 353). J = Σ k·d².")

# ============================================================================= REPARTO
ws_r = hoja("REPARTO", [13, 7, 5, 11, 7, 6, 10, 9, 8, 9, 10, 10, 9, 9, 9, 9])
ws = ws_r
texto(ws, "A1", "REPARTO — cuánto cortante le toca a cada muro", f_tit)
texto(ws, "A2", "k = rigidez del muro (flexión + cortante, con H de DATOS). V directo = V del piso × k/Σk. "
                "Torsión = V·e·k·d/J. V = √(VX² + VY²) (ec. 3.25, pág. 85). Vu = FC·V.")
encabezado(ws, 4, ["Muro", "Planta", "Dir.", "Material", "L (m)", "t (cm)", "k (t/m)", "d al CT (m)",
                   "% de Σk", "V directo (t)", "Torsión sismo X (t)", "Torsión sismo Y (t)", "V sismo X (t)",
                   "V sismo Y (t)", "V (t)", "Vu (t)"], alto=42)
H_, cond = D["H"], D["cond"]
for i in range(N):
    r = R0 + i
    put(ws, f"A{r}", f"=MUROS!B{r}", f_res)
    for col, src in (("B", "C"), ("C", "D"), ("D", "E")):
        put(ws, f"{col}{r}", f"=MUROS!{src}{r}", al=Alignment(horizontal="center"))
    put(ws, f"E{r}", f"=MUROS!I{r}", fmt=TRES)
    put(ws, f"F{r}", f"=MUROS!J{r}", fmt="0")
    E = f'IF(D{r}="CONCRETO",{D["Ec"]},{D["Em"]})*10'
    G = f'IF(D{r}="CONCRETO",{D["Gc"]},{D["Gm"]})*10'
    put(ws, f"G{r}", (f'=1/({H_}^3/(IF({cond}="Voladizo",3,12)*{E}*F{r}/100*E{r}^3/12)'
                      f'+1.2*{H_}/({G}*F{r}/100*E{r}))'), fmt="#,##0")
    ct = (f'IF(B{r}="PA",IF(C{r}="X",ESTATICO!$E$14,ESTATICO!$E$15),'
          f'IF(C{r}="X",ESTATICO!$E$16,ESTATICO!$E$17))')
    put(ws, f"H{r}", f"=MUROS!H{r}-{ct}", fmt=TRES)
    sk = (f'IF(B{r}="PA",IF(C{r}="X",ESTATICO!$D$14,ESTATICO!$D$15),'
          f'IF(C{r}="X",ESTATICO!$D$16,ESTATICO!$D$17))')
    put(ws, f"I{r}", f"=G{r}/{sk}", fmt="0.0%")
    put(ws, f"J{r}", f'=I{r}*IF(B{r}="PA",ESTATICO!$G$5,ESTATICO!$G$6)', fmt=DOS)
    for col, sis in (("K", "X"), ("L", "Y")):
        a1 = f'IF(B{r}="PA",ESTATICO!$L${R_TOR[("PA", sis)]},ESTATICO!$L${R_TOR[("PB", sis)]})'
        a2 = f'IF(B{r}="PA",ESTATICO!$M${R_TOR[("PA", sis)]},ESTATICO!$M${R_TOR[("PB", sis)]})'
        s = f'IF(C{r}="{sis}",1,-1)'
        v0 = f'IF(C{r}="{sis}",J{r},0)'
        t1, t2 = f"{s}*{a1}*G{r}*H{r}", f"{s}*{a2}*G{r}*H{r}"
        put(ws, f"{col}{r}", f"=IF(ABS({v0}+{t1})>=ABS({v0}+{t2}),{t1},{t2})", fmt=DOS)
    put(ws, f"M{r}", f'=IF(C{r}="X",MAX(J{r},ABS(J{r}+K{r})),ABS(K{r}))', fmt=DOS)
    put(ws, f"N{r}", f'=IF(C{r}="Y",MAX(J{r},ABS(J{r}+L{r})),ABS(L{r}))', fmt=DOS)
    put(ws, f"O{r}", f"=SQRT(M{r}^2+N{r}^2)", fmt=DOS)
    put(ws, f"P{r}", f"=O{r}*{D['FC']}", f_res, verde, DOS)
texto(ws, f"A{R1 + 2}", "d: distancia del muro al centro de torsión de su piso. En la dirección del sismo el muro lleva el "
                        "directo más la torsión, nunca menos que el directo (pág. 81); el muro perpendicular solo la torsión.")
ws.freeze_panes = "B5"

# ============================================================================= revisión de muros
TAB = [i for i, m in enumerate(MUROS) if m[3] == T]
CON = [i for i, m in enumerate(MUROS) if m[3] == C]
RT0, RC0 = 6, 6
RT1, RC1 = RT0 + len(TAB) - 1, RC0 + len(CON) - 1

ws_t = hoja("TABIQUE", [13, 7, 38, 7, 9, 7, 6, 8, 8, 8, 8, 8, 9, 8, 24], "C00000")
ws = ws_t
texto(ws, "A1", "TABIQUE — ¿aguanta cada muro? (NTC-M 2023, confinados)", f_tit)
put(ws, "A2", f'=COUNTIF(O{RT0}:O{RT1},"CUMPLE")&" de {len(TAB)} cumplen"', f_res, borde=False)
texto(ws, "A3", "Cortante: VmR = FR·(0.5·v'm·AT + 0.3·P)·f ≤ 1.5·FR·v'm·AT·f (ec. 6.5.2.1, 1000-1486 pág. 387); "
                "f de ec. 6.5.2.4 (pág. 388). P = σ·AT: el peso del piso repartido parejo, sin factor (σ en ENTREPISO).")
texto(ws, "A4", "Flexión: MR con ec. 6.4.2.2.1 (pág. 386), PR con ec. 6.4.1.1 (pág. 385), castillos K1 en las orillas y "
                "Pu = FC·P. Mu = Vu·H/2 (empotrado) o Vu·H (voladizo).")
encabezado(ws, 5, ["Muro", "Planta", "Dónde (plano de Diego)", "L (m)", "AT (cm²)", "P (t)", "f", "VmR (t)", "Vu (t)",
                   "Vu / VmR", "PR (t)", "Mu (t·m)", "MR (t·m)", "Mu / MR", "Resultado"], alto=30)
sig = {"PA": "ENTREPISO!$E$5", "PB": "ENTREPISO!$E$7"}
for j, i in enumerate(TAB):
    r, m = RT0 + j, R0 + i
    put(ws, f"A{r}", f"=MUROS!B{m}", f_res)
    put(ws, f"B{r}", f"=MUROS!C{m}", al=Alignment(horizontal="center"))
    put(ws, f"C{r}", f"=MUROS!G{m}")
    put(ws, f"D{r}", f"=MUROS!I{m}", fmt=TRES)
    put(ws, f"E{r}", f"=D{r}*100*MUROS!J{m}", fmt="#,##0")
    put(ws, f"F{r}", f'=IF(B{r}="PA",{sig["PA"]},{sig["PB"]})*E{r}/1000', fmt=DOS)
    put(ws, f"G{r}", f"=MAX(1,MIN(1.5,1.5-0.625*({H_}/D{r}-0.2)))", fmt=DOS)
    put(ws, f"H{r}", (f"=MIN({D['FRm']}*(0.5*{D['vm']}*E{r}+0.3*F{r}*1000)*G{r},"
                      f"1.5*{D['FRm']}*{D['vm']}*E{r}*G{r})/1000"), fmt=DOS)
    put(ws, f"I{r}", f"=REPARTO!P{m}", fmt=DOS)
    put(ws, f"J{r}", f"=I{r}/H{r}", f_res, fmt=DOS)
    put(ws, f"K{r}", f"={D['FRp']}*{D['FE']}*({D['fm']}*E{r}+2*{D['As1']}*{D['fyA']})/1000", fmt=DOS)
    put(ws, f"L{r}", f'=I{r}*{H_}/IF({cond}="Voladizo",1,2)', fmt=DOS)
    pu = f"{D['FC']}*F{r}"
    m0 = f"{D['As1']}*{D['fyA']}*(D{r}*100-{D['hc']})"
    dd = f"(D{r}*100-{D['hc']}/2)"
    put(ws, f"M{r}", (f"=IF({pu}<=K{r}/3,0.8*{m0}+0.3*{pu}*1000*{dd},"
                      f"(1.5*0.6*{m0}+0.15*K{r}*1000*{dd})*(1-{pu}/K{r}))/100000"), fmt=DOS)
    put(ws, f"N{r}", f"=L{r}/M{r}", f_res, fmt=DOS)
    put(ws, f"O{r}", (f'=IF(AND(J{r}<=1,N{r}<=1),"CUMPLE","NO: "&IF(J{r}>1,"cortante","")'
                      f'&IF(AND(J{r}>1,N{r}>1)," y ","")&IF(N{r}>1,"flexión",""))'), al=Alignment(horizontal="center"))
semaforo(ws, f"O{RT0}:O{RT1}", f"O{RT0}")
rojo_si_pasa(ws, f"J{RT0}:J{RT1}", f"J{RT0}")
rojo_si_pasa(ws, f"N{RT0}:N{RT1}", f"N{RT0}")
ws.freeze_panes = "B6"

ws_c = hoja("CONCRETO_PB", [11, 8, 5, 26, 7, 8, 6, 6, 8, 8, 8, 9, 9, 8, 9, 9, 8, 20], "C00000")
ws = ws_c
texto(ws, "A1", "CONCRETO PB — castillos de concreto K de planta baja (NTC-C 2023, 6.5.5)", f_tit)
put(ws, "A2", f'=COUNTIF(R{RC0}:R{RC1},"CUMPLE")&" de {len(CON)} cumplen"', f_res, borde=False)
texto(ws, "A3", "Cortante: VR = FR·(αc·√f'c + pt·fy)·Acv (ec. 6.5.5.3.3, 751-1000 pág. 145), αc = 0.80 si H/L ≤ 1.5 y "
                "0.53 si H/L ≥ 2. Además Vu ≤ 2·√f'c·Acv (ec. 6.5.5.3.2).")
texto(ws, "A4", "Flexión: MR = FR·As·fy·z (ec. 6.5.5.1.2.a, pág. 144), z = 0.8·L si H/L ≥ 1; As = la mitad de las "
                "varillas (las del lado que tensa). Mu = Vu·H/2 (empotrado) o Vu·H (voladizo).")
encabezado(ws, 5, ["Muro", "Castillo", "Dir.", "Dónde (plano de Diego)", "L (m)", "Acv (cm²)", "H/L", "αc", "VR (t)",
                   "Vu (t)", "Vu / VR", "Vu máx. (t)", "Varillas #4", "As (cm²)", "Mu (t·m)", "MR (t·m)", "Mu / MR",
                   "Resultado"], alto=30)
for j, i in enumerate(CON):
    r, m = RC0 + j, R0 + i
    put(ws, f"A{r}", f"=MUROS!B{m}", f_res)
    put(ws, f"B{r}", f"=MUROS!F{m}", al=Alignment(horizontal="center"))
    put(ws, f"C{r}", f"=MUROS!D{m}", al=Alignment(horizontal="center"))
    put(ws, f"D{r}", f"=MUROS!G{m}")
    put(ws, f"E{r}", f"=MUROS!I{m}", fmt=TRES)
    put(ws, f"F{r}", f"=E{r}*100*MUROS!J{m}", fmt="#,##0")
    put(ws, f"G{r}", f"={H_}/E{r}", fmt=DOS)
    put(ws, f"H{r}", f"=IF(G{r}<=1.5,0.8,IF(G{r}>=2,0.53,0.8-(G{r}-1.5)*0.54))", fmt=DOS)
    put(ws, f"I{r}", f"={D['FRcv']}*(H{r}*SQRT({D['fc']})+{D['pt']}*{D['fy4']})*F{r}/1000", fmt=DOS)
    put(ws, f"J{r}", f"=REPARTO!P{m}", fmt=DOS)
    put(ws, f"K{r}", f"=J{r}/I{r}", f_res, fmt=DOS)
    put(ws, f"L{r}", f"=2*SQRT({D['fc']})*F{r}/1000", fmt=DOS)
    put(ws, f"M{r}", VARILLAS[MUROS[i][4]], f_in, amar, al=Alignment(horizontal="center"))
    put(ws, f"N{r}", f"=M{r}/2*1.267", fmt=DOS)
    put(ws, f"O{r}", f'=J{r}*{H_}/IF({cond}="Voladizo",1,2)', fmt=DOS)
    z = f"IF(G{r}>=1,0.8*E{r},IF(G{r}>0.5,0.4*(1+G{r})*E{r},1.2*{H_}))"
    put(ws, f"P{r}", f"={D['FRcf']}*N{r}*{D['fy4']}*{z}*100/100000", fmt=DOS)
    put(ws, f"Q{r}", f"=O{r}/P{r}", f_res, fmt=DOS)
    put(ws, f"R{r}", (f'=IF(AND(K{r}<=1,J{r}<=L{r},Q{r}<=1),"CUMPLE","NO: "&IF(OR(K{r}>1,J{r}>L{r}),"cortante","")'
                      f'&IF(AND(OR(K{r}>1,J{r}>L{r}),Q{r}>1)," y ","")&IF(Q{r}>1,"flexión",""))'),
        al=Alignment(horizontal="center"))
semaforo(ws, f"R{RC0}:R{RC1}", f"R{RC0}")
rojo_si_pasa(ws, f"K{RC0}:K{RC1}", f"K{RC0}")
rojo_si_pasa(ws, f"Q{RC0}:Q{RC1}", f"Q{RC0}")
texto(ws, f"A{RC1 + 2}", "Varillas #4 de cada castillo (plano de castillos): K2 4, K3 8, K4 8, K5 6, K6 10, K7 6.")
ws.freeze_panes = "B6"

# ============================================================================= ENTREPISO
ws_p = hoja("ENTREPISO", [10, 7, 10, 11, 10, 11, 11, 11, 11, 10, 9, 9, 14], "C00000")
ws = ws_p
texto(ws, "A1", "ENTREPISO — ¿aguanta cada piso completo? (NTC-M 4.1.10, 1000-1486 pág. 360)", f_tit)
texto(ws, "A2", "VR = FR·(0.5·v'm + 0.3·σ)·ΣAT de los tabiques en esa dirección (ec. 4.1.12.1, pág. 361) + VR de los "
                "castillos de concreto (4.1.12.4). Tiene que ser ≥ 0.8·Vu (ec. 4.1.10.1).")
encabezado(ws, 4, ["Piso", "Sismo", "W de arriba (t)", "ΣA de todos sus muros (cm²)", "σ = W/ΣA (kg/cm²)",
                   "σ usado ≤ 3.33·v'm", "ΣAT tabique en la dirección (cm²)", "VR tabique (t)", "VR concreto (t)",
                   "VR total (t)", "Vu (t)", "0.8·Vu (t)", "Resultado"], alto=42)
for r, (piso, sis) in zip(range(5, 9), (("PA", "X"), ("PA", "Y"), ("PB", "X"), ("PB", "Y"))):
    put(ws, f"A{r}", piso, al=Alignment(horizontal="center"))
    put(ws, f"B{r}", sis, al=Alignment(horizontal="center"))
    put(ws, f"C{r}", "=ESTATICO!C5" if piso == "PA" else "=ESTATICO!C7", fmt=DOS)
    put(ws, f"D{r}", f'=SUMPRODUCT(({rgm("C")}=A{r})*{rgm("I")}*{rgm("J")})*100', fmt="#,##0")
    put(ws, f"E{r}", f"=C{r}*1000/D{r}", fmt=DOS)
    put(ws, f"F{r}", f"=MIN(E{r},3.33*{D['vm']})", fmt=DOS)
    put(ws, f"G{r}", (f'=SUMPRODUCT(({rgm("C")}=A{r})*({rgm("D")}=B{r})*({rgm("E")}="TABIQUE")'
                      f'*{rgm("I")}*{rgm("J")})*100'), fmt="#,##0")
    put(ws, f"H{r}", f"={D['FRm']}*(0.5*{D['vm']}+0.3*F{r})*G{r}/1000", fmt=DOS)
    put(ws, f"I{r}", f'=IF(A{r}="PB",SUMIFS(CONCRETO_PB!$I${RC0}:$I${RC1},CONCRETO_PB!$C${RC0}:$C${RC1},B{r}),0)',
        fmt=DOS)
    put(ws, f"J{r}", f"=H{r}+I{r}", f_res, fmt=DOS)
    put(ws, f"K{r}", "=ESTATICO!H5" if piso == "PA" else "=ESTATICO!H6", fmt=DOS)
    put(ws, f"L{r}", f"=0.8*K{r}", f_res, fmt=DOS)
    put(ws, f"M{r}", f'=IF(J{r}>=L{r},"CUMPLE","NO CUMPLE")', al=Alignment(horizontal="center"))
semaforo(ws, "M5:M8", "M5")
texto(ws, "A10", "σ: el peso de arriba entre el área de todos los muros del piso (pág. 361). Con ese mismo σ sale la P de "
                 "cada muro en TABIQUE.")

# ============================================================================= RESUMEN
ws = wb.active
ws.title = "RESUMEN"
ws.sheet_properties.tabColor = "00B050"
ws.sheet_view.showGridLines = False
for col, a in zip("ABCD", (40, 12, 12, 80)):
    ws.column_dimensions[col].width = a
texto(ws, "A1", "CASA ROCHA — SISMO ESTÁTICO Y REVISIÓN DE MUROS", f_tit)
texto(ws, "A2", "PA todo de tabique (los castillos de concreto K de PA se pegaron al muro de al lado). Concreto solo en PB.",
      f_txt)
texto(ws, "A4", "CÓMO SE LEE (una hoja lleva a la otra)", f_sec)
pasos = ["1. DATOS: lo que se captura (amarillo): c de PRODISIS, materiales y pesos.",
         "2. MUROS: los 60 muros, dónde está cada uno en el plano y su largo.",
         "3. ESTATICO: V0 = c × W; cuánto va a cada nivel y la torsión.",
         "4. REPARTO: cuánto cortante le toca a cada muro (Vu).",
         "5. TABIQUE, CONCRETO_PB y ENTREPISO: ¿aguanta? Verde CUMPLE, rojo NO."]
for k, p in enumerate(pasos):
    texto(ws, f"A{5 + k}", p, f_txt)
texto(ws, "A11", "NÚMEROS CLAVE", f_sec)
for j, t in enumerate(["Dato", "Valor", "Unidad"]):
    put(ws, f"{'ABC'[j]}12", t, f_enc, gris, al=centro)
claves = [("Peso de la casa W", "=ESTATICO!C7", "t"), ("c (curva verde de PRODISIS)", f"={D['c']}", "g"),
          ("V0 = c·W (cortante en la base)", "=ESTATICO!B10", "t"), ("Vu del piso de PA (FC·V)", "=ESTATICO!H5", "t"),
          ("Vu del piso de PB (FC·V)", "=ESTATICO!H6", "t")]
for k, (n, f, u) in enumerate(claves):
    r = 13 + k
    put(ws, f"A{r}", n)
    put(ws, f"B{r}", f, f_res, fmt="0.0000" if u == "g" else DOS, al=Alignment(horizontal="center"))
    put(ws, f"C{r}", u, al=Alignment(horizontal="center"))
texto(ws, "A19", "RESULTADOS", f_sec)
for j, t in enumerate(["Revisión", "Cumplen", "No cumplen", "Cuáles no cumplen"]):
    put(ws, f"{'ABCD'[j]}20", t, f_enc, gris, al=centro)
nt = sum(1 for i in TAB if MUROS[i][1] == "PB")
filas_res = [
    (f"Muros de tabique de PB ({nt})", f'=COUNTIFS(TABIQUE!$B${RT0}:$B${RT1},"PB",TABIQUE!$O${RT0}:$O${RT1},"CUMPLE")', nt,
     f'=_xlfn.TEXTJOIN(", ",TRUE,IF((TABIQUE!$B${RT0}:$B${RT1}="PB")*(TABIQUE!$O${RT0}:$O${RT1}<>"CUMPLE"),'
     f'TABIQUE!$A${RT0}:$A${RT1},""))'),
    (f"Muros de tabique de PA ({len(TAB) - nt})",
     f'=COUNTIFS(TABIQUE!$B${RT0}:$B${RT1},"PA",TABIQUE!$O${RT0}:$O${RT1},"CUMPLE")', len(TAB) - nt,
     f'=_xlfn.TEXTJOIN(", ",TRUE,IF((TABIQUE!$B${RT0}:$B${RT1}="PA")*(TABIQUE!$O${RT0}:$O${RT1}<>"CUMPLE"),'
     f'TABIQUE!$A${RT0}:$A${RT1},""))'),
    (f"Castillos de concreto de PB ({len(CON)})", f'=COUNTIF(CONCRETO_PB!$R${RC0}:$R${RC1},"CUMPLE")', len(CON),
     f'=_xlfn.TEXTJOIN(", ",TRUE,IF(CONCRETO_PB!$R${RC0}:$R${RC1}<>"CUMPLE",CONCRETO_PB!$A${RC0}:$A${RC1},""))'),
    ("Entrepisos (PA y PB, en X y en Y)", '=COUNTIF(ENTREPISO!$M$5:$M$8,"CUMPLE")', 4,
     '=_xlfn.TEXTJOIN(", ",TRUE,IF(ENTREPISO!$M$5:$M$8<>"CUMPLE",ENTREPISO!$A$5:$A$8&" sismo "&ENTREPISO!$B$5:$B$8,""))'),
]
for k, (n, f, tot, cuales) in enumerate(filas_res):
    r = 21 + k
    put(ws, f"A{r}", n, al=Alignment(vertical="center"))
    put(ws, f"B{r}", f, f_res, al=Alignment(horizontal="center", vertical="center"))
    put(ws, f"C{r}", f"={tot}-B{r}", f_res, al=Alignment(horizontal="center", vertical="center"))
    put(ws, f"D{r}", None, al=Alignment(horizontal="left", vertical="center", wrap_text=True))
    ws[f"D{r}"] = ArrayFormula(f"D{r}", cuales)
    ws.row_dimensions[r].height = 20
    ws.conditional_formatting.add(f"C{r}", FormulaRule(formula=[f"C{r}>0"], fill=NO_FILL, font=NO_FONT))
    ws.conditional_formatting.add(f"C{r}", FormulaRule(formula=[f"C{r}=0"], fill=OK_FILL, font=OK_FONT))
texto(ws, "A26", "Las fuerzas de los muros salen de este mismo libro (REPARTO): si cambias algo en DATOS o en MUROS, todo "
                 "se recalcula.")
texto(ws, "A27", "Fuera de esta hoja: muro sobre viga (4.1.18) y compresión por carga vertical; siguen en la hoja de muros R1.1.")
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(SALIDA)
print(SALIDA, "muros:", N, "tabique:", len(TAB), "concreto:", len(CON))
