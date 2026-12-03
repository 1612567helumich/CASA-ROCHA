"""Hoja de Excel del análisis sísmico estático (MDOC CFE 2015, inciso 3.3.5), para capturar datos y que todo
se calcule con fórmulas: fuerzas por nivel (ec. 3.10), cortante y volteo por entrepiso (3.3.5.4), centro de
torsión, excentricidades de diseño y momentos torsionantes (3.3.5.3, ec. 3.15 y 3.16), rigidez de cada muro y
reparto del cortante directo y por torsión a cada muro, efectos combinados (3.3.5.7, ec. 3.25), periodo de
Schwartz (3.3.5.2, ec. 3.12) y revisión del cortante del espectral (3.3.6.3).

Cada fórmula y dato lleva la página del PDF "MDOC SISMO 2015.pdf" de donde sale (la del PDF es la misma que
la impresa); lo que no viene en el CFE lo dice, y lo que sale de las NTC 2023 (Criterios, Concreto, Mampostería)
lleva el archivo y la página del PDF. En DATOS van en dos columnas aparte.

Viene llenada de ejemplo con el modelo de STAAD R1.2 (pesos y centros de masa por nivel, dimensiones de las
losas y los 67 tramos de muro de altura completa del e2k).

Uso: python3 hoja_estatico.py MODELO.e2k story_forces.json SALIDA.xlsx [CAPTURAS.json]
CAPTURAS.json (de capturas_hoja_estatico.py): lo que ya se había capturado en una hoja anterior; se pone encima.
"""
import collections
import json
import sys

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import e2k_a_staad as C

e2k, fuerzas, salida = sys.argv[1:4]

# ----------------------------------------------------------------------------- datos del modelo
m = C.E2K(e2k)
rep = C.convertir(e2k, "/dev/null", fuerzas)
bot = {"N+3.00": 0.0, "N+6.00": 3.0}
top = {"N+3.00": 3.0, "N+6.00": 6.0}
niveles = []
for st in ("N+3.00", "N+6.00"):
    xs, ys = [], []
    for (n, s), d in m.aasg.items():
        if s == st and n in m.areas and m.areas[n][0] == "FLOOR" and not d.get("OPENING"):
            for p in m.areas[n][1]:
                xs.append(m.pts[p][0]); ys.append(m.pts[p][1])
    dia = next(v for k, v in rep["diafragmas"].items() if k.startswith(st))
    niveles.append(dict(nombre=st, h=top[st], W=round(rep["peso_masa_t"][f"z={top[st]}"], 2),
                        xcm=dia["centro_de_masa_xy"][0], ycm=dia["centro_de_masa_xy"][1],
                        bx=round(max(xs) - min(xs), 3), by=round(max(ys) - min(ys), 3)))

piers = collections.defaultdict(list)
for (n, st), d in m.aasg.items():
    if n not in m.areas or m.areas[n][0] != "PANEL" or not d.get("PIER"):
        continue
    t, ps, offs = m.areas[n]
    P = [(m.pts[p][0], m.pts[p][1], round(m.z(p, st, o), 4)) for p, o in zip(ps, offs)]
    xs = sorted({p[0] for p in P}); ys = sorted({p[1] for p in P}); zs = sorted({p[2] for p in P})
    eje, c, s0, s1 = ("X", ys[0], xs[0], xs[-1]) if len(ys) == 1 else ("Y", xs[0], ys[0], ys[-1])
    piers[(d["PIER"], st)].append(dict(eje=eje, c=c, s0=s0, s1=s1, z0=zs[0], z1=zs[-1], sec=d["SECTION"]))
muros = []
for (pier, st), pan in sorted(piers.items(), key=lambda k: (k[0][1], k[0][0])):
    bps = sorted({p["s0"] for p in pan} | {p["s1"] for p in pan})
    L = 0.0
    for a, b in zip(bps, bps[1:]):   # largo donde el muro cubre toda la altura del entrepiso
        mid = (a + b) / 2
        z = bot[st]
        for z0, z1 in sorted((p["z0"], p["z1"]) for p in pan if p["s0"] - 1e-6 <= mid <= p["s1"] + 1e-6):
            if z0 > z + 1e-6:
                break
            z = max(z, z1)
        if z >= top[st] - 1e-6:
            L += b - a
    sec = pan[0]["sec"]
    assert len({p["eje"] for p in pan}) == 1 and len({round(p["c"], 4) for p in pan}) == 1 and len({p["sec"] for p in pan}) == 1
    muros.append([pier, st, pan[0]["eje"], round(pan[0]["c"], 4), round(L, 4), 0.25 if "25" in sec else 0.15,
                  top[st] - bot[st], "CONCRETO" if "Concreto" in sec else "TABIQUE"])

# ----------------------------------------------------------------------------- estilos
ARIAL = "Arial"
f_tit = Font(name=ARIAL, size=13, bold=True)
f_sec = Font(name=ARIAL, size=11, bold=True)
f_enc = Font(name=ARIAL, size=9, bold=True)
f_txt = Font(name=ARIAL, size=9)
f_in = Font(name=ARIAL, size=9, color="0000FF")
f_link = Font(name=ARIAL, size=9, color="008000")
f_res = Font(name=ARIAL, size=9, bold=True)
amar = PatternFill("solid", fgColor="FFFF00")
gris = PatternFill("solid", fgColor="D9D9D9")
verde = PatternFill("solid", fgColor="E2EFDA")
fino = Side(style="thin", color="999999")
caja = Border(left=fino, right=fino, top=fino, bottom=fino)
envolver = Alignment(wrap_text=True, vertical="top")
centro = Alignment(horizontal="center", vertical="center", wrap_text=True)

wb = Workbook()


def hoja(nombre, anchos):
    ws = wb.create_sheet(nombre)
    for i, a in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = a
    ws.sheet_view.showGridLines = False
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


def encabezado(ws, fila, textos, col0=1):
    for j, t in enumerate(textos):
        put(ws, f"{get_column_letter(col0 + j)}{fila}", t, f_enc, gris, al=centro)


def renglones(texto, ancho):
    """Renglones que ocupa un texto (Arial 9) en una celda de ese ancho de columna."""
    if not texto:
        return 1
    por = max(1, int(ancho * 1.15))
    return sum(max(1, -(-len(p) // por)) for p in str(texto).split("\n"))


def ajustar_alto(ws, fila, celdas):
    """Alto del renglón para que se lea todo: Excel no lo ajusta solo. celdas: [(texto, ancho)]."""
    n = max(renglones(t, a) for t, a in celdas)
    if n > 1:
        ws.row_dimensions[fila].height = 12 * n + 3


# ============================================================================= LEEME
ws = wb.active
ws.title = "LEEME"
ws.column_dimensions["A"].width = 125
ws.sheet_view.showGridLines = False
lineas = [
    ("ANÁLISIS SÍSMICO ESTÁTICO — Casa Rocha", f_tit),
    ("Método estático del Manual de Diseño de Obras Civiles de CFE, Diseño por Sismo 2015 (MDOC 2015), inciso 3.3.5.", f_txt),
    ("Páginas: las del PDF 'MDOC SISMO 2015.pdf' del repositorio (la página del PDF es la misma que la impresa en la hoja).", f_txt),
    ("", f_txt),
    ("CÓMO SE USA", f_sec),
    ("1. DATOS: coeficiente sísmico, factor de carga, materiales, condición de los muros y un renglón por nivel (de abajo hacia arriba). Las dos últimas columnas dicen de dónde sale cada cosa (CFE y NTC 2023).", f_txt),
    ("2. MUROS: un renglón por tramo de muro de altura completa (entre vanos), con su nivel, dirección, eje, largo, espesor, altura y material.", f_txt),
    ("3. ESTATICO: sale solo. Fuerzas por nivel, cortante y volteo por entrepiso, centro de torsión, excentricidades y momentos torsionantes.", f_txt),
    ("4. REPARTO: sale solo. Cortante de cada muro: directo + torsión, el peor de las dos excentricidades, sismo X y sismo Y combinados.", f_txt),
    ("Solo se capturan las celdas AMARILLAS con texto AZUL. Lo negro son fórmulas; lo verde viene de otra hoja.", f_txt),
    ("Viene llenada con el modelo de STAAD R1.2 (3 dic 2026): pesos y centros de masa por nivel, dimensiones de las losas y 67 tramos de muro.", f_txt),
    ("Unidades: t, m.  Ejes: x a lo ancho de la casa (8.85 m), y a lo largo; los mismos del modelo de ETABS.", f_txt),
    ("", f_txt),
    ("FUNDAMENTO (MDOC CFE 2015) — pág. = página del PDF 'MDOC SISMO 2015.pdf'", f_sec),
    ("3.3.5 (pág. 78)  El método estático se puede usar en edificios regulares de hasta 30 m e irregulares de hasta 20 m (en terreno firme 40 y 30 m). Lo repite 3.3.3 (pág. 76).", f_txt),
    ("        Pasos (págs. 78–79): 1) fuerzas laterales en los centros de masa; 2) repartirlas, con sus momentos torsionantes, entre los muros; 3) analizar cada muro.", f_txt),
    ("3.3.5.1 (págs. 79–80)  Cortante basal V0 = WT · a(Ta,β) / [Q'(Ta,Q) · R(Ta,R0) · ρ] (ec. 3.8, pág. 80), sin importar el periodo. WT con cargas muertas y vivas (pág. 80).", f_txt),
    ("        Fuerza en el nivel n: Pn = Wn·hn · ΣW / Σ(W·h) · V0/WT (ec. 3.10, pág. 80). En suelos tipo II y III con degradación se multiplica por Acd(Ta) (ec. 3.11, pág. 80).", f_txt),
    ("        a(Ta,β): espectro de diseño transparente (3.1.6, ec. 1.8, pág. 32), en fracción de g (ec. 1.14, pág. 37).", f_txt),
    ("        Q: 3.3.1.1 (págs. 69–70).   Q'(Ta,Q) = 1 + (Q−1)·√(β/k)·Ta/Tb: 3.2.4, ec. 2.2 (pág. 49).   R(Ta,R0) = R0: ec. 2.4 (pág. 50); R0: 3.3.1.3 (pág. 71).   ρ: 3.3.1.4 (págs. 71–72).   Acd: 3.3.1.6 (pág. 73).", f_txt),
    ("3.3.2.4 (pág. 75)  Estructuras irregulares: Q' se multiplica por el factor α de la tabla 3.2, sin que α·Q' quede menor que 1. Regularidad: 3.3.2 (págs. 74–75).", f_txt),
    ("3.3.5.2 (pág. 81)  Se pueden usar fuerzas menores con el periodo de Schwartz, Te0 = 2π/√g · [ΣW·X² / ΣP·X]^½ (ec. 3.12), y a(Te0) en lugar de a(Ta) (ec. 3.13).", f_txt),
    ("3.3.5.3 (págs. 81–82)  Momento torsionante = Vn · excentricidad de diseño, la más desfavorable para cada muro (ec. 3.15, pág. 81):", f_txt),
    ("        e1 = 1.5·es + 0.05·b  (ec. 3.15 con edn = 1.5·es de la ec. 3.16, pág. 82)    y    e2 = 0.5·es − 0.05·b  (ec. 3.15, pág. 81).", f_txt),
    ("        es: entre el centro de torsión y la línea de acción del cortante (pág. 81).  b: dimensión máxima de la planta perpendicular al sismo (pág. 82).", f_txt),
    ("        Ningún muro con menos que su cortante directo (pág. 81): la hoja lo toma en cuenta en REPARTO.", f_txt),
    ("        Además (pág. 82): la excentricidad de diseño no menor que la mitad de la máxima de los entrepisos de abajo, y el momento no menor que la mitad del máximo de arriba. Esto se revisa a mano.", f_txt),
    ("3.3.5.4 (pág. 83)  Momento de volteo reducido: Mo = (0.8 + 0.2·h/H) · Σ V·Δh (ec. 3.21), no menor que V por la distancia al centro de gravedad de lo de arriba.", f_txt),
    ("3.3.5.7 (pág. 85)  Efectos combinados: raíz de la suma de los cuadrados de las direcciones (ec. 3.25). La componente vertical no se incluye (3.3.5.6, págs. 83–84: se pide para A+ y A1, y para A2, B1 y B2 en zonas C y D).", f_txt),
    ("3.3.6.3 (pág. 88)  Si se usa el espectral, su cortante basal no puede ser menor que 70% del estático; si lo es, se escala.", f_txt),
    ("", f_txt),
    ("LO QUE NO VIENE EN EL CFE (y de dónde sale)", f_sec),
    ("NTC 2023, págs. del PDF (las del visor, no las impresas): Criterios en NTC-2023-1-250.pdf; Concreto en NTC-2023-751-1000.pdf; Mampostería en NTC-2023-1000-1486.pdf (págs. 321 a 439).", f_txt),
    ("Coeficiente directo: ordenada máxima del espectro ya reducido de PRODISIS (la curva verde). Su fórmula sí es la ec. 3.8 (pág. 80).", f_txt),
    ("Factor de carga 1.1: NTC-Criterios 3.4.1 b) (NTC-2023-1-250.pdf, pág. 7); combinación accidental: 2.3.1 b) (pág. 5).", f_txt),
    ("", f_txt),
    ("RIGIDEZ DE LOS MUROS (para el reparto; no viene en el CFE)", f_sec),
    ("k = 1 / [h³/(c·E·I) + 1.2·h/(G·A)],  c = 3 en voladizo o 12 empotrado arriba y abajo;  I = t·L³/12,  A = t·L.", f_txt),
    ("Rigideces con deformaciones por cortante y por flexión: NTC-M 3.1.3.1.2; restricción al giro de losas, dinteles y pretiles: 3.1.3.1.5 (NTC-2023-1000-1486.pdf, pág. 353).", f_txt),
    ("Tabique: Em = 600·f'm (NTC-M ec. 2.8.5.4.c, pág. 348), f'm de la tabla 2.8.1.4.2 (pág. 345); Gm = 0.2·Em (ec. 2.8.6.4.1, pág. 349).", f_txt),
    ("Concreto: Ec = 14,000·√f'c, clase 1A con agregado calizo (NTC-C 2.2.8.1 y tabla 2.2.1; NTC-2023-751-1000.pdf, págs. 28 y 25). G = E / 2(1+ν), ν = 0.2.", f_txt),
    ("Ojo: NTC-C 3.3.4.3, tabla 3.3.4.3.a (NTC-2023-751-1000.pdf, pág. 46): en el análisis los muros de concreto van con 0.70·Ig (0.35·Ig agrietados). La hoja usa Ig.", f_txt),
    ("Centro de torsión: yCT = Σ(k·y) de los muros en X / Σk;  xCT = Σ(k·x) de los muros en Y / Σk.  J = Σk·d² de todos los muros del entrepiso.", f_txt),
    ("Muro i en la dirección del sismo: Vi = V·ki/Σk ± V·e·ki·di/J, no menor que V·ki/Σk (CFE pág. 81).  Muro perpendicular: solo la parte de torsión.", f_txt),
    ("Reparto con las rigideces relativas de los muros: NTC-M 3.1.3.1.2 (NTC-2023-1000-1486.pdf, pág. 353). El CFE (paso 2, pág. 79) solo pide repartir.", f_txt),
]
for i, (t, fnt) in enumerate(lineas, 1):
    c = ws.cell(row=i, column=1, value=t)
    c.font = fnt
    c.alignment = Alignment(wrap_text=True, vertical="top")

# ============================================================================= DATOS
CFE_ENC = "Referencia MDOC CFE 2015 (pág. del PDF 'MDOC SISMO 2015.pdf')"
NTC_ENC = "Referencia NTC 2023 (archivo y pág. del PDF)"
NTCM = "NTC-2023-1000-1486.pdf"   # Mampostería: págs. 321 a 439 de ese PDF
NTCC = "NTC-2023-751-1000.pdf"    # Concreto (empieza al final de NTC-2023-500-750.pdf y sigue en NTC-2023-1000-1486.pdf)
NTCCR = "NTC-2023-1-250.pdf"      # Criterios y Acciones: págs. 1 a 22 de ese PDF
ANCHOS_DATOS = [44, 14, 11, 11, 11, 12, 12, 50, 34, 50]
ANCHO_NOTA = sum(ANCHOS_DATOS[3:8])
ws = hoja("DATOS", ANCHOS_DATOS)
put(ws, "A1", "DATOS — análisis sísmico estático (MDOC CFE 2015, 3.3.5)", f_tit, borde=False)
put(ws, "A2", "Captura solo las celdas amarillas (texto azul). Las dos últimas columnas dicen de dónde sale cada cosa: "
              "CFE y NTC 2023.", f_txt, borde=False)


def cab_notas(fila):
    put(ws, f"D{fila}", "Nota", f_enc, gris, al=centro)
    ws.merge_cells(f"D{fila}:H{fila}")
    put(ws, f"I{fila}", CFE_ENC, f_enc, gris, al=centro)
    put(ws, f"J{fila}", NTC_ENC, f_enc, gris, al=centro)
    ws.row_dimensions[fila].height = 26


def notas(fila, nota, cfe, ntc, etiqueta=None):
    put(ws, f"D{fila}", nota, al=envolver)
    ws.merge_cells(f"D{fila}:H{fila}")
    put(ws, f"I{fila}", cfe, al=envolver)
    put(ws, f"J{fila}", ntc, al=envolver)
    ajustar_alto(ws, fila, [(etiqueta, ANCHOS_DATOS[0]), (nota, ANCHO_NOTA), (cfe, ANCHOS_DATOS[8]),
                            (ntc, ANCHOS_DATOS[9])])


put(ws, "A4", "1. COEFICIENTE SÍSMICO  V0/WT", f_sec, borde=False)
encabezado(ws, 5, ["Concepto", "Valor", "Unidad"])
cab_notas(5)
filas = [
    (6, "¿Usar el coeficiente directo? (SI / NO)", "SI", "—",
     "SI: usa el de la fila 7. NO: lo calcula con a, Q', α, R, ρ y Acd (filas 8 a 13).", None,
     "Ec. 3.8 (pág. 80).", "—"),
    (7, "Coeficiente directo V0/WT: espectro YA reducido (curva verde de PRODISIS)", 0.136386, "g",
     "Ordenada máxima del espectro de diseño ya reducido. El modelo de ETABS y STAAD trae 0.136386 (función 'Morelia CFE "
     "Diseño (Q2 R2 rho1 a0.8)'); PRODISIS con Q = 2, R0 = 2, ρ = 0.8 y α = 0.8 da 0.170482.", "0.0000",
     "No viene en el CFE: sale de PRODISIS. Su fórmula: ec. 3.8 (pág. 80).", "—"),
    (8, "a(Ta, β): espectro SIN reducir (curva naranja de PRODISIS)", None, "g",
     "Meseta del espectro de diseño transparente (con 5% de amortiguamiento, β = 1). Solo si la fila 6 dice NO.", "0.0000",
     "3.1.6, ec. 1.8 (pág. 32); en g, ec. 1.14 (pág. 37); en Ta, 3.3.5.1 (pág. 79); β: ec. 2.1 (pág. 49).", "—"),
    (9, "Q'(Ta, Q): reductor por ductilidad en Ta (no es Q)", 2, "—",
     "Q' = 1 + (Q−1)·√(β/k)·Ta/Tb. En una casa rígida sale chica y α·Q' se queda en 1: por eso la verde es la naranja "
     "entre R·ρ. Q = 2: mampostería de piezas macizas confinada.", "0.00",
     "Q': 3.2.4, ec. 2.2 (pág. 49) y 3.3.1.2 (pág. 70). Q: 3.3.1.1 (págs. 69–70).", "—"),
    (10, "α: corrección por irregularidad", 0.8, "—", "Regular: 1. α·Q' no menor que 1.", "0.00",
     "3.3.2.4, tabla 3.2 (pág. 75). Regularidad: 3.3.2 (págs. 74–75).", "—"),
    (11, "R(Ta, R0): sobrerresistencia", 2, "—",
     "En Ta, R = R0. R0 = 2 por los muros de concreto con Q = 2 (la mampostería maciza confinada sola daría 2.5).", "0.00",
     "3.2.5, ec. 2.4 (pág. 50). R0: 3.3.1.3 (pág. 71).", "—"),
    (12, "ρ: redundancia", 1, "—",
     "0.8: un solo muro por línea de defensa. 1: dos o más líneas con dos o más muros cada una. 1.25: tres o más con tres "
     "o más.", "0.00", "3.3.1.4 (págs. 71–72).", "—"),
    (13, "Acd(Ta): suelos tipo II y III con degradación", 1, "—",
     "Solo en terreno tipo II o III y si la estructura se degrada (la mampostería sí). Si no aplica: 1.", "0.00",
     "3.3.1.6, ec. 3.1 (pág. 73); entra en la ec. 3.11 (pág. 80).", "—"),
]
for r, txt, val, un, nota, fmt, cfe, ntc in filas:
    put(ws, f"A{r}", txt, al=envolver)
    put(ws, f"B{r}", val, f_in, amar, fmt or "General", Alignment(horizontal="center", vertical="center"))
    put(ws, f"C{r}", un, al=Alignment(horizontal="center", vertical="center"))
    notas(r, nota, cfe, ntc, txt)
put(ws, "A14", "Coeficiente calculado  a·Acd / [max(1, α·Q')·R·ρ]")
put(ws, "B14", '=IF(B8="","falta a",B8*B13/(MAX(1,B9*B10)*B11*B12))', fmt="0.0000", al=Alignment(horizontal="center"))
put(ws, "C14", "g", al=Alignment(horizontal="center"))
notas(14, "Con la fila 6 en NO.", "Ec. 3.8 y 3.11 (pág. 80) con 3.3.2.4 (pág. 75).", "—")
put(ws, "A15", "COEFICIENTE QUE SE USA  c = V0/WT", f_res, verde)
put(ws, "B15", '=IF(B6="SI",B7,B14)', f_res, verde, "0.0000", Alignment(horizontal="center"))
put(ws, "C15", "g", al=Alignment(horizontal="center"))
notas(15, "V0 = c·WT.", "Ec. 3.8 (pág. 80).", "—")

put(ws, "A17", "2. CARGA Y RIGIDEZ DE LOS MUROS", f_sec, borde=False)
encabezado(ws, 18, ["Concepto", "Valor", "Unidad"])
cab_notas(18)
for r, txt, val, un, nota, fmt, cfe, ntc in [
    (19, "Factor de carga para sismo", 1.1, "—", "Combinación accidental: carga muerta + viva instantánea + sismo.", "0.00",
     "No viene en el CFE.", f"NTC-Criterios 3.4.1 b): FC = 1.1; combinación 2.3.1 b) — {NTCCR}, págs. 7 y 5."),
    (20, "Condición de los muros (Voladizo / Empotrado)", "Voladizo", "—",
     "Voladizo: c = 3. Empotrado arriba y abajo (la losa y las dalas no lo dejan girar): c = 12.", None,
     "No viene en el CFE.",
     f"NTC-M 3.1.3.1.5: tomar en cuenta la restricción al giro que dan losas, dinteles y pretiles — {NTCM}, pág. 353."),
    (22, "Factor de forma para cortante", 1.2, "—", "Sección rectangular (mecánica de materiales).", "0.00",
     "No viene en el CFE.", "No viene en las NTC."),
]:
    put(ws, f"A{r}", txt, al=envolver)
    put(ws, f"B{r}", val, f_in, amar, fmt or "General", Alignment(horizontal="center", vertical="center"))
    put(ws, f"C{r}", un, al=Alignment(horizontal="center", vertical="center"))
    notas(r, nota, cfe, ntc, txt)
put(ws, "A21", "c para la flexión")
put(ws, "B21", '=IF(B20="Empotrado",12,3)', fmt="0", al=Alignment(horizontal="center", vertical="center"))
put(ws, "C21", "—", al=Alignment(horizontal="center", vertical="center"))
notas(21, "k = 1/[h³/(c·E·I) + 1.2·h/(G·A)]: flexión + cortante.", "No viene en el CFE.",
      f"NTC-M 3.1.3.1.2: rigideces con las deformaciones por cortante y por flexión — {NTCM}, pág. 353.")

put(ws, "A24", "3. MATERIALES", f_sec, borde=False)
encabezado(ws, 25, ["Material", "E (t/m²)", "G (t/m²)"])
cab_notas(25)
mats = [(26, "TABIQUE", 120000, "=0.2*B26",
         "E del modelo: tabique de arcilla con f'm = 20 kg/cm² (piezas de f'p = 60 kg/cm²); Em = 600·f'm = 12,000 kg/cm² "
         "= 120,000 t/m². Gm = 0.2·Em.", "No viene en el CFE.",
         f"NTC-M: f'm, tabla 2.8.1.4.2 (pág. 345); Em = 600·f'm, ec. 2.8.5.4.c (pág. 348); Gm = 0.2·Em, ec. 2.8.6.4.1 "
         f"(pág. 349) — {NTCM}."),
        (27, "CONCRETO", 2213594, "=B27/(2*(1+0.2))",
         "E del modelo: f'c = 250 kg/cm², clase 1A con agregado calizo; Ec = 14,000·√f'c = 221,359 kg/cm². "
         "G = E/2(1+ν), ν = 0.2 (las NTC no dan G).", "No viene en el CFE.",
         f"NTC-C 2.2.8.1 y tabla 2.2.1 — {NTCC}, págs. 28 y 25. Ojo: en el análisis los muros van con 0.70·Ig (0.35·Ig "
         f"agrietados), tabla 3.3.4.3.a, pág. 46; la hoja usa Ig."),
        (28, None, None, None, "Libre.", None, None),
        (29, None, None, None, "Libre.", None, None)]
for r, nom, E, G, nota, cfe, ntc in mats:
    put(ws, f"A{r}", nom, f_in, amar)
    put(ws, f"B{r}", E, f_in, amar, "#,##0")
    put(ws, f"C{r}", G if G else None, f_txt if G else f_in, None if G else amar, "#,##0")
    notas(r, nota, cfe, ntc)

put(ws, "A31", "4. NIVELES (de abajo hacia arriba)", f_sec, borde=False)
encabezado(ws, 32, ["Nivel", "h sobre el desplante (m)", "W del nivel (t)", "x CM (m)", "y CM (m)",
                    "b en X (m)", "b en Y (m)", "Nota", CFE_ENC, NTC_ENC])
ws.row_dimensions[32].height = 26
for i in range(6):
    r = 33 + i
    nv = niveles[i] if i < len(niveles) else None
    vals = [nv["nombre"], nv["h"], nv["W"], nv["xcm"], nv["ycm"], nv["bx"], nv["by"]] if nv else [None] * 7
    for j, (v, fmt) in enumerate(zip(vals, ["@", "0.00", "0.00", "0.000", "0.000", "0.000", "0.000"])):
        put(ws, f"{get_column_letter(j + 1)}{r}", v, f_in, amar, fmt, Alignment(horizontal="center", vertical="center"))
    nota = ("Del modelo de STAAD R1.2: masa del nivel (muerta + viva instantánea), centro de masa y dimensiones de la losa."
            if i == 0 else ("Igual." if nv else "Libre."))
    cfe = ("W con cargas muertas y vivas (pág. 80); masas concentradas en los niveles (pág. 79); b: dimensión máxima de "
           "la planta (pág. 82)." if i == 0 else None)
    ntc = (f"NTC-Criterios 2.3.1 b): con sismo, las cargas variables con su valor instantáneo — {NTCCR}, pág. 5."
           if i == 0 else None)
    put(ws, f"H{r}", nota, al=envolver)
    put(ws, f"I{r}", cfe, al=envolver)
    put(ws, f"J{r}", ntc, al=envolver)
    ajustar_alto(ws, r, [(nota, ANCHOS_DATOS[7]), (cfe, ANCHOS_DATOS[8]), (ntc, ANCHOS_DATOS[9])])
ws["A33"].comment = Comment("Nombre del nivel. En MUROS cada muro lleva el nombre del nivel de ARRIBA de su entrepiso "
                            "(muros de PB: N+3.00; muros de PA: N+6.00).", "Hoja")

put(ws, "A40", "5. APLICABILIDAD", f_sec, borde=False)
put(ws, "I40", CFE_ENC, f_enc, gris, al=centro)
put(ws, "J40", NTC_ENC, f_enc, gris, al=centro)
ws.row_dimensions[40].height = 26
for r, txt, val in [(41, "Regularidad (Regular / Irregular)", "Irregular"), (42, "Terreno (Firme / Otro)", "Otro")]:
    put(ws, f"A{r}", txt)
    put(ws, f"B{r}", val, f_in, amar, al=Alignment(horizontal="center"))
put(ws, "A43", "Altura total H (m)")
put(ws, "B43", "=MAX(B33:B38)", fmt="0.00", al=Alignment(horizontal="center"))
put(ws, "A44", "Altura máxima para el método estático (m)")
put(ws, "B44", '=IF(B42="Firme",IF(B41="Regular",40,30),IF(B41="Regular",30,20))', fmt="0", al=Alignment(horizontal="center"))
put(ws, "A45", "¿Se puede usar el método estático?", f_res, verde)
put(ws, "B45", '=IF(B43<=B44,"SÍ","NO: método dinámico (3.3.6)")', f_res, verde, al=Alignment(horizontal="center"))
ws.merge_cells("B45:D45")
put(ws, "C41", "Condiciones de regularidad.", borde=False)
put(ws, "C42", "En terreno firme los límites suben a 40 y 30 m.", borde=False)
put(ws, "C44", "Regulares 30 m, irregulares 20 m.", borde=False)
for r, cfe in ((41, "3.3.2 (págs. 74–75)."), (42, "3.3.5 (pág. 78)."), (43, None),
               (44, "3.3.5 (pág. 78); también 3.3.3 (pág. 76)."), (45, "Si no: método dinámico, 3.3.6 (pág. 87).")):
    put(ws, f"I{r}", cfe, al=envolver)
    put(ws, f"J{r}", "—" if cfe else None, al=envolver)

for rng, opciones in (("B6", '"SI,NO"'), ("B20", '"Voladizo,Empotrado"'), ("B41", '"Regular,Irregular"'),
                      ("B42", '"Firme,Otro"')):
    dv = DataValidation(type="list", formula1=opciones, allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(rng)

# ============================================================================= MUROS
N = 200
ws = hoja("MUROS", [5, 14, 9, 9, 11, 8, 7, 7, 11, 11, 11, 10, 9, 11, 12, 11, 12])
put(ws, "A1", "MUROS — un renglón por tramo de muro de altura completa", f_tit, borde=False)
put(ws, "A2", "Nivel: el de ARRIBA de su entrepiso, con el mismo nombre que en DATOS (PB: N+3.00; PA: N+6.00). "
              "Coordenada: y del eje para muros en X; x del eje para muros en Y.", f_txt, borde=False)
encabezado(ws, 4, ["#", "Muro", "Nivel", "Dirección (X/Y)", "Coordenada del eje (m)", "L (m)", "t (m)", "h (m)",
                   "Material", "E (t/m²)", "G (t/m²)", "I (m⁴)", "A (m²)", "k (t/m)", "k·coord (t)",
                   "d al centro de torsión (m)", "k·d² (t·m)"])
ws.row_dimensions[4].height = 42
put(ws, "A3", "Referencias de las columnas calculadas (págs. del PDF; NTC-M: NTC-2023-1000-1486.pdf; NTC-C: "
              "NTC-2023-751-1000.pdf) →", f_txt, al=Alignment(wrap_text=True, vertical="center", horizontal="right"),
    borde=False)
ws.merge_cells("A3:I3")
f_ref = Font(name=ARIAL, size=8, italic=True)
for col, t in {"J": "Tabique: NTC-M ec. 2.8.5.4.c (pág. 348). Concreto: NTC-C tabla 2.2.1 (pág. 25).",
               "K": "Tabique: NTC-M ec. 2.8.6.4.1 (pág. 349). Concreto: E/2(1+ν).",
               "L": "Ig. NTC-C tabla 3.3.4.3.a (pág. 46): 0.70·Ig en muros de concreto; la hoja usa Ig.",
               "M": "t·L. NTC-C tabla 3.3.4.3.a: bw·h (pág. 46).",
               "N": "Flexión + cortante: NTC-M 3.1.3.1.2 (pág. 353). No viene en el CFE.",
               "O": "—",
               "P": "es: CFE pág. 81.",
               "Q": "J: no viene en el CFE."}.items():
    put(ws, f"{col}3", t, f_ref, al=Alignment(wrap_text=True, vertical="top"))
ws.row_dimensions[3].height = 86
for i in range(N):
    r = 5 + i
    mu = muros[i] if i < len(muros) else [None] * 8
    put(ws, f"A{r}", i + 1, al=Alignment(horizontal="center"))
    for j, (v, fmt) in enumerate(zip(mu, ["@", "@", "@", "0.000", "0.000", "0.00", "0.00", "@"])):
        put(ws, f"{get_column_letter(j + 2)}{r}", v, f_in, amar, fmt, Alignment(horizontal="center"))
    put(ws, f"J{r}", f'=IF(I{r}="","",INDEX(DATOS!$B$26:$B$29,MATCH(I{r},DATOS!$A$26:$A$29,0)))', f_link, fmt="#,##0")
    put(ws, f"K{r}", f'=IF(I{r}="","",INDEX(DATOS!$C$26:$C$29,MATCH(I{r},DATOS!$A$26:$A$29,0)))', f_link, fmt="#,##0")
    put(ws, f"L{r}", f'=IF(F{r}="","",G{r}*F{r}^3/12)', fmt="0.0000")
    put(ws, f"M{r}", f'=IF(F{r}="","",G{r}*F{r})', fmt="0.0000")
    put(ws, f"N{r}", f'=IF(F{r}="","",1/(H{r}^3/(DATOS!$B$21*J{r}*L{r})+DATOS!$B$22*H{r}/(K{r}*M{r})))', fmt="#,##0")
    put(ws, f"O{r}", f'=IF(N{r}="","",N{r}*E{r})', fmt="#,##0")
    put(ws, f"P{r}", (f'=IF(N{r}="","",E{r}-IF(D{r}="X",INDEX(ESTATICO!$C$18:$C$23,MATCH(C{r},ESTATICO!$A$18:$A$23,0)),'
                      f'INDEX(ESTATICO!$E$18:$E$23,MATCH(C{r},ESTATICO!$A$18:$A$23,0))))'), f_link, fmt="0.000")
    put(ws, f"Q{r}", f'=IF(N{r}="","",N{r}*P{r}^2)', fmt="#,##0")
ws.freeze_panes = "C5"
ws["B5"].comment = Comment("Ejemplo: tramos de muro del modelo R1.2 (piers de ETABS), con el largo donde el muro cubre "
                           "toda la altura del entrepiso.", "Hoja")
for rng, opciones in ((f"D5:D{4 + N}", '"X,Y"'),):
    dv = DataValidation(type="list", formula1=opciones, allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(rng)

# ============================================================================= ESTATICO
ws = hoja("ESTATICO", [11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11])
put(ws, "A1", "ESTÁTICO — fuerzas, cortantes, volteo y torsión (MDOC CFE 2015, 3.3.5, págs. 78–85 del PDF 'MDOC SISMO 2015.pdf')", f_tit, borde=False)
put(ws, "A2", "Todo se calcula; no se captura nada en esta hoja salvo la sección 4 (opcional).", f_txt, borde=False)

put(ws, "A4", "1. FUERZAS POR NIVEL Y CORTANTE POR ENTREPISO (3.3.5.1, ec. 3.10, pág. 80; 3.3.5.4, ec. 3.21, pág. 83)", f_sec, borde=False)
encabezado(ws, 5, ["Nivel", "h (m)", "W (t) pág. 80", "W·h (t·m)", "P fuerza en el nivel (t) ec. 3.10 pág. 80",
                   "V cortante del entrepiso (t)", "Δh del entrepiso (m)", "V·Δh (t·m) ec. 3.21 pág. 83",
                   "0.8 + 0.2·h/H ec. 3.21 pág. 83", "Mo reducido (t·m) ec. 3.21 pág. 83", "h del c.g. de arriba (m) pág. 83",
                   "Mo mínimo (t·m) pág. 83", "Mo de diseño (t·m)", "x CM (m)", "y CM (m)", "b en X (m) pág. 82",
                   "b en Y (m) pág. 82"])
ws.row_dimensions[5].height = 66
cero = '0.00;-0.00;""'
for i in range(6):
    r = 6 + i
    d = 33 + i
    put(ws, f"A{r}", f'=IF(DATOS!A{d}="","",DATOS!A{d})', f_link, al=Alignment(horizontal="center"))
    put(ws, f"B{r}", f"=N(DATOS!B{d})", f_link, fmt=cero)
    put(ws, f"C{r}", f"=N(DATOS!C{d})", f_link, fmt=cero)
    put(ws, f"D{r}", f"=B{r}*C{r}", fmt=cero)
    put(ws, f"E{r}", f"=IF($D$12=0,0,DATOS!$B$15*$C$12*D{r}/$D$12)", fmt=cero)
    put(ws, f"F{r}", f'=IF(A{r}="",0,SUM(E{r}:E$11))', fmt=cero)
    put(ws, f"G{r}", (f'=IF(A{r}="",0,B{r})' if i == 0 else f'=IF(A{r}="",0,B{r}-B{r - 1})'), fmt=cero)
    put(ws, f"H{r}", f"=F{r}*G{r}", fmt=cero)
    put(ws, f"I{r}", f'=IF(A{r}="",0,0.8+0.2*(B{r}-G{r})/MAX(B$6:B$11))', fmt='0.000;-0.000;""')
    put(ws, f"J{r}", f'=IF(A{r}="",0,I{r}*SUM(H{r}:H$11))', fmt=cero)
    put(ws, f"K{r}", f'=IF(A{r}="",0,SUMPRODUCT(B{r}:B$11,C{r}:C$11)/SUM(C{r}:C$11))', fmt=cero)
    put(ws, f"L{r}", f'=IF(A{r}="",0,F{r}*(K{r}-(B{r}-G{r})))', fmt=cero)
    put(ws, f"M{r}", f'=IF(A{r}="",0,MAX(J{r},L{r}))', f_res, fmt=cero)
    for col, dc in (("N", "D"), ("O", "E"), ("P", "F"), ("Q", "G")):
        put(ws, f"{col}{r}", f"=N(DATOS!{dc}{d})", f_link, fmt='0.000;-0.000;""')
put(ws, "A12", "Total", f_res, verde)
put(ws, "B12", None, fill=verde)
put(ws, "C12", "=SUM(C6:C11)", f_res, verde, cero)
put(ws, "D12", "=SUM(D6:D11)", f_res, verde, cero)
put(ws, "E12", "=SUM(E6:E11)", f_res, verde, cero)
put(ws, "F12", "← V0 = c·WT (ec. 3.8, pág. 80)", f_txt, verde)
put(ws, "A13", "c = V0/WT", f_res)
put(ws, "B13", "=DATOS!B15", f_link, fmt="0.0000")
put(ws, "C13", "V0 (t)", f_res)
put(ws, "D13", "=E12", f_res, fmt="0.00")
put(ws, "E13", "¿Aplica?", f_res)
put(ws, "F13", "=DATOS!B45", f_link)
ws.merge_cells("F13:H13")

put(ws, "A16", "2. CENTRO DE TORSIÓN, EXCENTRICIDADES Y MOMENTOS TORSIONANTES (3.3.5.3, ec. 3.15, pág. 81, y ec. 3.16, pág. 82)", f_sec, borde=False)
encabezado(ws, 17, ["Entrepiso (nivel de arriba)", "Σk muros en X (t/m) NTC-M 3.1.3.1.2", "y CT (m) NTC-M 3.1.3.1.2",
                    "Σk muros en Y (t/m) NTC-M 3.1.3.1.2", "x CT (m) NTC-M 3.1.3.1.2",
                    "x de la línea de acción de V (m) pág. 81", "y de la línea de acción de V (m) pág. 81",
                    "J (t·m) NTC-M 3.1.3.1.2",
                    "SISMO X: es (m) pág. 81", "b ⟂ (m) pág. 82", "e1 = 1.5es+0.05b (m) ec. 3.15 y 3.16", "e2 = 0.5es−0.05b (m) ec. 3.15",
                    "Mt1 (t·m) ec. 3.15", "Mt2 (t·m) ec. 3.15",
                    "SISMO Y: es (m) pág. 81", "b ⟂ (m) pág. 82", "e1 = 1.5es+0.05b (m) ec. 3.15 y 3.16", "e2 = 0.5es−0.05b (m) ec. 3.15",
                    "Mt1 (t·m) ec. 3.15", "Mt2 (t·m) ec. 3.15"])
ws.row_dimensions[17].height = 66
rngC, rngN, rngD, rngO, rngQ = ("MUROS!$C$5:$C$204", "MUROS!$N$5:$N$204", "MUROS!$D$5:$D$204", "MUROS!$O$5:$O$204",
                                "MUROS!$Q$5:$Q$204")
for i in range(6):
    r = 18 + i
    n = 6 + i
    put(ws, f"A{r}", f"=A{n}", al=Alignment(horizontal="center"))
    put(ws, f"B{r}", f'=IF(A{r}="","",SUMIFS({rngN},{rngC},A{r},{rngD},"X"))', f_link, fmt="#,##0")
    put(ws, f"C{r}", f'=IF(OR(A{r}="",N(B{r})=0),"",SUMIFS({rngO},{rngC},A{r},{rngD},"X")/B{r})', f_link, fmt="0.000")
    put(ws, f"D{r}", f'=IF(A{r}="","",SUMIFS({rngN},{rngC},A{r},{rngD},"Y"))', f_link, fmt="#,##0")
    put(ws, f"E{r}", f'=IF(OR(A{r}="",N(D{r})=0),"",SUMIFS({rngO},{rngC},A{r},{rngD},"Y")/D{r})', f_link, fmt="0.000")
    put(ws, f"F{r}", f'=IF(OR(A{r}="",F{n}=0),"",SUMPRODUCT(E{n}:E$11,N{n}:N$11)/F{n})', fmt="0.000")
    put(ws, f"G{r}", f'=IF(OR(A{r}="",F{n}=0),"",SUMPRODUCT(E{n}:E$11,O{n}:O$11)/F{n})', fmt="0.000")
    put(ws, f"H{r}", f'=IF(A{r}="","",SUMIFS({rngQ},{rngC},A{r}))', f_link, fmt="#,##0")
    # sismo X: excentricidad en y, b en Y
    put(ws, f"I{r}", f'=IF(OR(A{r}="",C{r}="",G{r}=""),"",G{r}-C{r})', fmt="0.000")
    put(ws, f"J{r}", f'=IF(A{r}="","",Q{n})', fmt="0.000")
    put(ws, f"K{r}", f'=IF(I{r}="","",IF(I{r}>=0,1,-1)*(1.5*ABS(I{r})+0.05*J{r}))', fmt="0.000")
    put(ws, f"L{r}", f'=IF(I{r}="","",IF(I{r}>=0,1,-1)*(0.5*ABS(I{r})-0.05*J{r}))', fmt="0.000")
    put(ws, f"M{r}", f'=IF(K{r}="","",F{n}*K{r})', f_res, fmt="0.00")
    put(ws, f"N{r}", f'=IF(L{r}="","",F{n}*L{r})', f_res, fmt="0.00")
    # sismo Y: excentricidad en x, b en X
    put(ws, f"O{r}", f'=IF(OR(A{r}="",E{r}="",F{r}=""),"",F{r}-E{r})', fmt="0.000")
    put(ws, f"P{r}", f'=IF(A{r}="","",P{n})', fmt="0.000")
    put(ws, f"Q{r}", f'=IF(O{r}="","",IF(O{r}>=0,1,-1)*(1.5*ABS(O{r})+0.05*P{r}))', fmt="0.000")
    put(ws, f"R{r}", f'=IF(O{r}="","",IF(O{r}>=0,1,-1)*(0.5*ABS(O{r})-0.05*P{r}))', fmt="0.000")
    put(ws, f"S{r}", f'=IF(Q{r}="","",F{n}*Q{r})', f_res, fmt="0.00")
    put(ws, f"T{r}", f'=IF(R{r}="","",F{n}*R{r})', f_res, fmt="0.00")
put(ws, "A24", "es: distancia entre el centro de torsión y la línea de acción del cortante (pág. 81; resultante de las P de "
               "arriba en los centros de masa). b: dimensión máxima de la planta perpendicular al sismo (pág. 82). El signo de "
               "e1 y e2 sigue al de es (pág. 82); si es = 0, e1 = +0.05b y e2 = −0.05b. e1 lleva edn = 1.5·es (ec. 3.16, pág. 82).",
    f_txt, borde=False)
put(ws, "A25", "Σk, centro de torsión y J no vienen en el CFE: salen de repartir con las rigideces relativas, NTC-M 3.1.3.1.2 "
               "(NTC-2023-1000-1486.pdf, pág. 353). Revisión a mano (CFE pág. 82): e de diseño no menor que la mitad de la "
               "máxima de abajo y Mt no menor que la mitad del máximo de arriba.", f_txt, borde=False)

put(ws, "A26", "3. REVISIONES", f_sec, borde=False)
encabezado(ws, 27, ["Concepto", "", "", "Sismo X", "Sismo Y", "Nota"])
ws.merge_cells("A27:C27")
ws.merge_cells("F27:J27")
put(ws, "K27", "Referencia MDOC CFE 2015 (pág. del PDF)", f_enc, gris, al=centro)
ws.merge_cells("K27:M27")
put(ws, "N27", "Referencia NTC 2023", f_enc, gris, al=centro)
ws.merge_cells("N27:O27")
ws.row_dimensions[27].height = 26
revs = [
    (28, "Cortante basal del espectral (t)", None, None, "Captura: base shear CQC de STAAD (en este modelo, 41.00 y 39.41 t).", True,
     "3.3.6.1 (pág. 87)."),
    (29, "Cortante basal estático V0 (t)", "=$D$13", "=$D$13", "Sección 1.", False, "Ec. 3.8 (pág. 80)."),
    (30, "Espectral / estático", '=IF(N(D28)=0,"",D28/D29)', '=IF(N(E28)=0,"",E28/E29)', "No menor que 0.70.", False,
     "3.3.6.3 (pág. 88)."),
    (31, "Factor para escalar el espectral", '=IF(D30="","",MAX(1,0.7/D30))', '=IF(E30="","",MAX(1,0.7/E30))',
     "Si es mayor que 1, se multiplican las fuerzas y desplazamientos del espectral.", False, "3.3.6.3 (pág. 88)."),
]
for r, txt, fx, fy, nota, entrada, cfe in revs:
    put(ws, f"K{r}", cfe, al=envolver)
    ws.merge_cells(f"K{r}:M{r}")
    put(ws, f"N{r}", "—", al=Alignment(horizontal="center"))
    ws.merge_cells(f"N{r}:O{r}")
    put(ws, f"A{r}", txt)
    ws.merge_cells(f"A{r}:C{r}")
    if entrada:
        put(ws, f"D{r}", 41.0, f_in, amar, "0.00")
        put(ws, f"E{r}", 39.41, f_in, amar, "0.00")
    else:
        put(ws, f"D{r}", fx, fmt="0.000" if r in (30, 31) else "0.00")
        put(ws, f"E{r}", fy, fmt="0.000" if r in (30, 31) else "0.00")
    put(ws, f"F{r}", nota, al=envolver)
    ws.merge_cells(f"F{r}:J{r}")

put(ws, "A33", "4. PERIODO DE SCHWARTZ (opcional, 3.3.5.2, ec. 3.12, pág. 81): desplazamientos de los niveles con las fuerzas P",
    f_sec, borde=False)
encabezado(ws, 34, ["Nivel", "P (t)", "W (t)", "X sismo X (m)", "X sismo Y (m)", "W·X² en X", "P·X en X", "W·X² en Y",
                    "P·X en Y"])
for i in range(6):
    r = 35 + i
    n = 6 + i
    put(ws, f"A{r}", f"=A{n}", al=Alignment(horizontal="center"))
    put(ws, f"B{r}", f"=E{n}", fmt=cero)
    put(ws, f"C{r}", f"=C{n}", fmt=cero)
    put(ws, f"D{r}", None, f_in, amar, "0.00000")
    put(ws, f"E{r}", None, f_in, amar, "0.00000")
    put(ws, f"F{r}", f"=C{r}*N(D{r})^2", fmt='0.000000;-0.000000;""')
    put(ws, f"G{r}", f"=B{r}*N(D{r})", fmt='0.000000;-0.000000;""')
    put(ws, f"H{r}", f"=C{r}*N(E{r})^2", fmt='0.000000;-0.000000;""')
    put(ws, f"I{r}", f"=B{r}*N(E{r})", fmt='0.000000;-0.000000;""')
put(ws, "A41", "Te0 (s)", f_res, verde)
put(ws, "B41", "Sismo X:", f_res, verde)
put(ws, "C41", '=IF(SUM(G35:G40)=0,"",2*PI()*SQRT(SUM(F35:F40)/(9.81*SUM(G35:G40))))', f_res, verde, "0.000")
put(ws, "D41", "Sismo Y:", f_res, verde)
put(ws, "E41", '=IF(SUM(I35:I40)=0,"",2*PI()*SQRT(SUM(H35:H40)/(9.81*SUM(I35:I40))))', f_res, verde, "0.000")
put(ws, "F41", "Captura X del nivel (m) de un análisis con las fuerzas P. Si Te0 sale de la meseta, se puede usar a(Te0) "
               "en DATOS (fila 8) con la fila 6 en NO (ec. 3.13, pág. 81).", al=envolver)
ws.merge_cells("F41:J41")
ws.freeze_panes = "B6"

# ============================================================================= REPARTO
ws = hoja("REPARTO", [14, 9, 6, 10, 9, 10, 11, 9, 8, 8, 9, 9, 10, 8, 8, 9, 9, 10, 10, 10, 9])
put(ws, "A1", "REPARTO — cortante de cada muro: directo + torsión (3.3.5 paso 2, pág. 79; 3.3.5.3, págs. 81–82; 3.3.5.7, pág. 85)", f_tit, borde=False)
put(ws, "A2", "Muro en la dirección del sismo: V·k/Σk + V·e·k·d/J, no menor que el directo V·k/Σk (pág. 81). Muro perpendicular: "
              "−V·e·k·d/J. De e1 y e2 se toma el mayor en valor absoluto.", f_txt, borde=False)
put(ws, "A3", "Luego raíz de la suma de los cuadrados de sismo X y sismo Y (ec. 3.25, pág. 85), por el factor de carga "
              "(NTC-Criterios 3.4.1 b, NTC-2023-1-250.pdf pág. 7). El reparto con las rigideces relativas es de la NTC-M "
              "3.1.3.1.2 (NTC-2023-1000-1486.pdf pág. 353); el CFE (paso 2, pág. 79) solo pide repartir.", f_txt,
    borde=False)
encabezado(ws, 4, ["Muro", "Nivel", "Dir.", "k (t/m)", "d (m)", "Σk misma dir. (t/m)", "J (t·m)", "V entrepiso (t)",
                   "SX: e1 (m) ec. 3.15", "SX: e2 (m) ec. 3.15", "SX: V con e1 (t)", "SX: V con e2 (t)",
                   "V sismo X (t) ≥ directo, pág. 81", "SY: e1 (m) ec. 3.15", "SY: e2 (m) ec. 3.15", "SY: V con e1 (t)",
                   "SY: V con e2 (t)", "V sismo Y (t) ≥ directo, pág. 81", "V = √(VX²+VY²) (t) ec. 3.25 pág. 85",
                   "Vu = FC·V (t) FC: NTC-Criterios 3.4.1 b)", "% del cortante directo"])
ws.row_dimensions[4].height = 66
idx = "MATCH(B{r},ESTATICO!$A$18:$A$23,0)"
for i in range(N):
    r = 5 + i
    m_ = idx.format(r=r)
    put(ws, f"A{r}", f'=IF(MUROS!B{r}="","",MUROS!B{r})', f_link)
    put(ws, f"B{r}", f'=IF(A{r}="","",MUROS!C{r})', f_link, al=Alignment(horizontal="center"))
    put(ws, f"C{r}", f'=IF(A{r}="","",MUROS!D{r})', f_link, al=Alignment(horizontal="center"))
    put(ws, f"D{r}", f'=IF(A{r}="","",MUROS!N{r})', f_link, fmt="#,##0")
    put(ws, f"E{r}", f'=IF(A{r}="","",MUROS!P{r})', f_link, fmt="0.000")
    put(ws, f"F{r}", f'=IF(A{r}="","",SUMIFS(MUROS!$N$5:$N$204,MUROS!$C$5:$C$204,B{r},MUROS!$D$5:$D$204,C{r}))', fmt="#,##0")
    put(ws, f"G{r}", f'=IF(A{r}="","",INDEX(ESTATICO!$H$18:$H$23,{m_}))', f_link, fmt="#,##0")
    put(ws, f"H{r}", f'=IF(A{r}="","",INDEX(ESTATICO!$F$6:$F$11,{m_}))', f_link, fmt="0.00")
    put(ws, f"I{r}", f'=IF(A{r}="","",INDEX(ESTATICO!$K$18:$K$23,{m_}))', f_link, fmt="0.000")
    put(ws, f"J{r}", f'=IF(A{r}="","",INDEX(ESTATICO!$L$18:$L$23,{m_}))', f_link, fmt="0.000")
    for col, e in (("K", "I"), ("L", "J")):
        put(ws, f"{col}{r}", (f'=IF(A{r}="","",IF(C{r}="X",H{r}*D{r}/F{r}+H{r}*{e}{r}*D{r}*E{r}/G{r},'
                              f'-H{r}*{e}{r}*D{r}*E{r}/G{r}))'), fmt="0.000")
    put(ws, f"M{r}", f'=IF(A{r}="","",MAX(ABS(K{r}),ABS(L{r}),IF(C{r}="X",H{r}*D{r}/F{r},0)))', f_res, fmt="0.000")
    put(ws, f"N{r}", f'=IF(A{r}="","",INDEX(ESTATICO!$Q$18:$Q$23,{m_}))', f_link, fmt="0.000")
    put(ws, f"O{r}", f'=IF(A{r}="","",INDEX(ESTATICO!$R$18:$R$23,{m_}))', f_link, fmt="0.000")
    for col, e in (("P", "N"), ("Q", "O")):
        put(ws, f"{col}{r}", (f'=IF(A{r}="","",IF(C{r}="Y",H{r}*D{r}/F{r}+H{r}*{e}{r}*D{r}*E{r}/G{r},'
                              f'-H{r}*{e}{r}*D{r}*E{r}/G{r}))'), fmt="0.000")
    put(ws, f"R{r}", f'=IF(A{r}="","",MAX(ABS(P{r}),ABS(Q{r}),IF(C{r}="Y",H{r}*D{r}/F{r},0)))', f_res, fmt="0.000")
    put(ws, f"S{r}", f'=IF(A{r}="","",SQRT(M{r}^2+R{r}^2))', fmt="0.000")
    put(ws, f"T{r}", f'=IF(A{r}="","",DATOS!$B$19*S{r})', f_res, verde, "0.000")
    put(ws, f"U{r}", f'=IF(A{r}="","",D{r}/F{r})', fmt="0.0%")
ws.freeze_panes = "B5"
r = 6 + N
put(ws, f"A{r}", "Revisión: suma de los cortantes directos de cada entrepiso y dirección = V del entrepiso", f_res, borde=False)
encabezado(ws, r + 1, ["Entrepiso", "Dir.", "Σ directo (t)", "V (t)"])
k = r + 2
for i in range(6):
    for dd in ("X", "Y"):
        put(ws, f"A{k}", f"=ESTATICO!A{6 + i}", f_link, al=Alignment(horizontal="center"))
        put(ws, f"B{k}", dd, al=Alignment(horizontal="center"))
        put(ws, f"C{k}", (f'=IF(OR(A{k}="",SUMIFS($F$5:$F${4 + N},$B$5:$B${4 + N},A{k},$C$5:$C${4 + N},B{k})=0),"",'
                          f'SUMPRODUCT(($B$5:$B${4 + N}=A{k})*($C$5:$C${4 + N}=B{k}),$U$5:$U${4 + N})*ESTATICO!F{6 + i})'),
            fmt="0.00")
        put(ws, f"D{k}", f'=IF(A{k}="","",ESTATICO!F{6 + i})', f_link, fmt="0.00")
        k += 1

if len(sys.argv) > 4:   # lo ya capturado en una hoja anterior (sale de capturas_hoja_estatico.py)
    for nombre_hoja, celdas in json.load(open(sys.argv[4], encoding="utf-8")).items():
        for ref, v in celdas.items():
            wb[nombre_hoja][ref].value = v
    print("capturas puestas:", {h: len(c) for h, c in json.load(open(sys.argv[4], encoding="utf-8")).items()})

from openpyxl.worksheet.properties import PageSetupProperties
for ws in wb.worksheets:   # para imprimir: horizontal y a lo ancho de una hoja
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
wb.save(salida)
print("listo:", salida, "| niveles:", niveles, "| muros:", len(muros))
