"""Hoja 2 del PDF de piers: PLANTA BAJA — castillos con armado (mismo estilo que la hoja del 17 nov).

Castillos (contorno, estribo y varillas) del DXF con castillos (commit 063f85b): K6 centrado en G,
S a pano y sin escalones. Muros y vanos de la hoja vieja, corregidos donde cambio la arquitectura
(ventana del bano en el eje 4, vano del eje 5, ventanal del eje 6 y puerta del bano en B).
Etiquetas en el mismo lugar que la hoja vieja. Solo los ejes que llevan muro.

Uso: python3 piers_h2_pb.py DXF_CASTILLOS.dxf PIERS_VIEJO.pdf DATOS_DIR SALIDA.pdf
  DATOS_DIR tiene h2_viejo_muros.json y h2_etiquetas.json (sacados de la hoja vieja).
"""
import json
import sys
import ezdxf
from ezdxf import bbox
import pymupdf as fitz

DXF, VIEJO, DATOS, OUT = sys.argv[1:5]
FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
FR = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
fB, fR = fitz.Font(fontfile=FB), fitz.Font(fontfile=FR)

W, H = 1275.0, 1685.25
X = lambda x: 232.5 + (x - 31.936) * 60.0
Y = lambda y: 1591.5 - (y - 193.61) * 60.0
NARANJA, GRIS_D, AZUL = (0.77, 0.42, 0.24), (0.77, 0.77, 0.77), (0.11, 0.25, 0.54)
AZ_TXT, BURB, BURB_TXT, EJE = (0x1d / 255, 0x3f / 255, 0x8a / 255), (0.48, 0.53, 0.66), (0x33 / 255, 0x41 / 255, 0x5e / 255), (0.91, 0.91, 0.91)
FILL_C, NEGRO_B, K1C = (0.91, 0.93, 0.96), (0.07, 0.07, 0.07), (0.17, 0.17, 0.17)

# ---- ejes de PB con los nombres del barrido (renombrar_ejes.py): A a G y 1 a 8
EJES_V = {"A": 30.335, "B": 31.936, "C": 34.861, "D": 36.861, "E": 37.859, "F": 39.186, "G": 40.786}  # A: bano de afuera
EJES_H = {"1": 198.956, "2": 199.556, "3": 200.558, "4": 203.560, "5": 209.057, "6": 211.056,
          "7": 215.056, "8": 217.981}

# ---- castillos de PB del DXF
doc = ezdxf.readfile(DXF)
msp = doc.modelspace()
rects = []
for e in msp.query('LWPOLYLINE[layer=="030_Castillos"]'):
    xs = [p[0] for p in e.get_points()]
    ys = [p[1] for p in e.get_points()]
    if 29.26 < min(xs) < 43.46 and 190 < min(ys) < 223:
        rects.append((min(xs), min(ys), max(xs), max(ys)))
dentro = lambda a, b: a[0] > b[0] - 1e-4 and a[1] > b[1] - 1e-4 and a[2] < b[2] + 1e-4 and a[3] < b[3] + 1e-4 and a != b
outer = [r for r in rects if not any(dentro(r, o) for o in rects)]
TIPO = {(15, 15): "K1", (15, 50): "K2", (15, 70): "K3", (15, 80): "K4", (15, 60): "K5", (25, 85): "K6", (15, 45): "K7"}
dots = []
for h in msp.query('HATCH[layer=="031_Castillos_Relleno"]'):
    b = bbox.extents([h])
    if b.extmax.x - b.extmin.x < 0.05:
        dots.append(((b.extmin.x + b.extmax.x) / 2, (b.extmin.y + b.extmax.y) / 2))
cast = []
for r in outer:
    w, hh = r[2] - r[0], r[3] - r[1]
    k = TIPO[(round(min(w, hh) * 100), round(max(w, hh) * 100))]
    inner = [i for i in rects if dentro(i, r)]
    bars = [d for d in dots if r[0] < d[0] < r[2] and r[1] < d[1] < r[3]]
    cast.append({"k": k, "r": r, "in": inner[0] if inner else None, "bars": bars, "L": round(max(w, hh) * 100)})
conc = [c for c in cast if c["k"] != "K1"]
k1s = [c for c in cast if c["k"] == "K1"]
assert len(k1s) == 33 and len(conc) == 17, (len(k1s), len(conc))
assert all(c["in"] and len(c["bars"]) >= 4 for c in conc)

# ---- muros y vanos: hoja vieja, corregidos con el DXF
mv = json.load(open(f"{DATOS}/h2_viejo_muros.json"))
def quitar(lst, f):
    return [s for s in lst if not f(*s)]
en_h = lambda y: (lambda x0, y0, x1, y1: abs(y0 - y) < 0.01 and abs(y1 - y) < 0.01)
muros = {tuple(s) for s in mv["muro"]}
dint = {tuple(s) for s in mv["dintel"]}
muros = set(quitar(muros, lambda x0, y0, x1, y1: abs(y0 - 198.956) < .01 and abs(y1 - 198.956) < .01))
dint = set(quitar(dint, lambda x0, y0, x1, y1: abs(y0 - 198.956) < .01 and abs(y1 - 198.956) < .01))
dint = set(quitar(dint, lambda x0, y0, x1, y1: abs(y0 - 199.556) < .01 and abs(y1 - 199.556) < .01))
dint = set(quitar(dint, lambda x0, y0, x1, y1: abs(y0 - 200.558) < .01 and abs(y1 - 200.558) < .01 and x0 > 37))
dint = set(quitar(dint, lambda x0, y0, x1, y1: abs(x0 - 34.861) < .01 and abs(x1 - 34.861) < .01))
# eje 4: ventana del bano de 32.010 a 32.935 (sin la mocheta de la regadera), muro hasta el K4
dint.add((31.936, 198.956, 32.935, 198.956))
muros.add((32.935, 198.956, 34.137, 198.956))
# eje 5: vano de 1.60 entre las jambas (35.587 y 37.184)
dint.add((35.587, 199.556, 37.184, 199.556))
# eje 6: ventanal de G a J entre el K5 y el K2 (mochetas de 35 iguales)
dint.add((38.334, 200.558, 40.361, 200.558))
# eje B: puerta del bano de 0.80, del K4 del eje 5 al eje 6
dint.add((34.861, 199.635, 34.861, 200.558))

# ---- etiquetas de la hoja vieja
et = json.load(open(f"{DATOS}/h2_etiquetas.json"))
gruesos = []  # muros y vanos como rectangulos (para no pisarlos con las cajas)
for (x0, y0, x1, y1), w in [(s_, 9.0) for s_ in muros] + [(s_, 3.0) for s_ in dint]:
    gruesos.append(fitz.Rect(min(X(x0), X(x1)) - w / 2, min(Y(y0), Y(y1)) - w / 2,
                             max(X(x0), X(x1)) + w / 2, max(Y(y0), Y(y1)) + w / 2))
Xm = lambda xp: 31.936 + (xp - 232.5) / 60.0
Ym = lambda yp: 193.61 + (1591.5 - yp) / 60.0

page_doc = fitz.open()
page = page_doc.new_page(width=W, height=H)
sh = page.new_shape()

def linea(a, b, color, width, cap=0):
    sh.draw_line(a, b)
    sh.finish(color=color, width=width, lineCap=cap, closePath=False)

def texto(x, y, s, font, size, color, fname):
    page.insert_text((x, y), s, fontsize=size, fontname=fname, fontfile=FB if font is fB else FR, color=color)

def centrado(cx, cy, s, font, size, color, fname):
    w = font.text_length(s, fontsize=size)
    texto(cx - w / 2, cy + 0.3645 * size, s, font, size, color, fname)

# fondo
sh.draw_rect(fitz.Rect(0, 0, W, H)); sh.finish(fill=(1, 1, 1), color=None)
# ejes
for lab, x in EJES_V.items():
    linea((X(x), 91.5), (X(x), 1621.5), EJE, 0.75)
# revision de ejes: cada muro con su eje (se imprime abajo)
for lab, y in EJES_H.items():
    linea((76.5, Y(y)), (796.5, Y(y)), EJE, 0.75)
burbujas = []
for lab, x in EJES_V.items():
    for cy in (70.5, 1642.5):
        burbujas.append((X(x), cy, lab))
for lab, y in EJES_H.items():
    burbujas.append((52.5, Y(y), lab))
for cx, cy, lab in burbujas:
    sh.draw_circle((cx, cy), 9.0); sh.finish(color=BURB, fill=(1, 1, 1), width=0.75)
# vanos y muros
for x0, y0, x1, y1 in sorted(dint):
    linea((X(x0), Y(y0)), (X(x1), Y(y1)), GRIS_D, 3.0)
for x0, y0, x1, y1 in sorted(muros):
    linea((X(x0), Y(y0)), (X(x1), Y(y1)), NARANJA, 9.0)
# castillos
for c in k1s:
    x0, y0, x1, y1 = c["r"]
    sh.draw_rect(fitz.Rect(X(x0), Y(y1), X(x1), Y(y0))); sh.finish(fill=K1C, color=None)
for c in conc:
    x0, y0, x1, y1 = c["r"]
    sh.draw_rect(fitz.Rect(X(x0), Y(y1), X(x1), Y(y0))); sh.finish(color=AZUL, fill=FILL_C, width=1.2)
    a0, b0, a1, b1 = c["in"]
    R = fitz.Rect(X(a0), Y(b1), X(a1), Y(b0))
    sh.draw_rect(R, radius=(1.0 / R.width, 1.0 / R.height)); sh.finish(color=NARANJA, width=1.05)
    for bx, by in c["bars"]:
        sh.draw_circle((X(bx), Y(by)), 0.95); sh.finish(fill=NEGRO_B, color=None)
sh.commit()

# ---- etiquetas de castillos de concreto (posicion de la hoja vieja)
def rect_pt(r):
    return fitz.Rect(X(r[0]), Y(r[3]), X(r[2]), Y(r[1]))
usadas = set()
cajas, flechas = [], []
for lab in et["labels"]:
    oc = lab["cast"]
    ocx, ocy = Xm((oc[0] + oc[2]) / 2), Ym((oc[1] + oc[3]) / 2)
    vert_old = (oc[3] - oc[1]) > (oc[2] - oc[0])
    c = min((c for c in conc if id(c) not in usadas and ((c["r"][3] - c["r"][1]) > (c["r"][2] - c["r"][0])) == vert_old),
            key=lambda c: ((c["r"][0] + c["r"][2]) / 2 - ocx) ** 2 + ((c["r"][1] + c["r"][3]) / 2 - ocy) ** 2)
    usadas.add(id(c))
    R = rect_pt(c["r"])
    txt = f'{c["k"]} · {c["L"]} cm'
    bx0, by0, bx1, by1 = lab["box"]
    sx, sy = lab["start"]
    tx, ty = lab["tip"]
    # caja: mismo tamano que el texto nuevo, mismo lugar; se recorre si pisa un castillo
    tw = fB.text_length(txt, fontsize=9.4)
    bw = max(bx1 - bx0, tw + 2 * 4.5)
    cxb = (bx0 + bx1) / 2
    B = fitz.Rect(cxb - bw / 2, by0, cxb + bw / 2, by1)
    # si la caja pisa un castillo, un muro o un vano, se recorre de lado lo minimo
    fijos = [rect_pt(o["r"]) for o in cast if o is not c] + gruesos
    for _ in range(6):
        pis = [Ro for Ro in fijos if B.intersects(Ro)]
        if not pis:
            break
        Ro = pis[0]
        der, izq = Ro.x1 + 2.0 - B.x0, Ro.x0 - 2.0 - B.x1
        dx = der if abs(der) <= abs(izq) else izq
        B = fitz.Rect(B.x0 + dx, B.y0, B.x1 + dx, B.y1)
    if abs(tx - sx) < 0.01:  # flecha vertical
        ax = min(max(sx, R.x0 + 3, B.x0 + 1), R.x1 - 3, B.x1 - 1)
        y_box = B.y1 if ty > B.y1 else B.y0
        y_tip = R.y0 if ty > B.y1 else R.y1
        st, tp = (ax, y_box), (ax, y_tip)
    else:  # horizontal
        ay = min(max(sy, R.y0 + 3, B.y0 + 1), R.y1 - 3, B.y1 - 1)
        x_box = B.x1 if tx > B.x1 else B.x0
        x_tip = R.x0 if tx > B.x1 else R.x1
        st, tp = (x_box, ay), (x_tip, ay)
    cajas.append((B, txt, c))
    flechas.append((st, tp))

sh = page.new_shape()
for (st, tp) in flechas:
    dx, dy = tp[0] - st[0], tp[1] - st[1]
    L = (dx * dx + dy * dy) ** 0.5
    ux, uy = dx / L, dy / L
    base = (tp[0] - 5.0 * ux, tp[1] - 5.0 * uy)
    linea(st, base, AZUL, 0.9, cap=1)
    px, py = -uy, ux
    sh.draw_polyline([tp, (base[0] + 2.2 * px, base[1] + 2.2 * py), (base[0] - 2.2 * px, base[1] - 2.2 * py), tp])
    sh.finish(fill=AZUL, color=None, closePath=True)
for B, txt, c in cajas:
    sh.draw_rect(B, radius=(2.25 / B.width, 2.25 / B.height)); sh.finish(color=AZUL, fill=(1, 1, 1), width=1.05)
sh.commit()
for B, txt, c in cajas:
    centrado((B.x0 + B.x1) / 2, (B.y0 + B.y1) / 2, txt, fB, 9.4, AZ_TXT, "djb")
for cx, cy, lab in burbujas:
    centrado(cx, cy, lab, fB, 9.0, BURB_TXT, "djb")

# ---- K1: texto en el mismo lugar respecto a su castillo que en la hoja vieja
k1txt = []
for c in k1s:
    R = rect_pt(c["r"])
    o = min(et["k1"], key=lambda o: ((o["sq"][0] + o["sq"][2]) / 2 - (R.x0 + R.x1) / 2) ** 2 + ((o["sq"][1] + o["sq"][3]) / 2 - (R.y0 + R.y1) / 2) ** 2)
    dx, dy = R.x0 - o["sq"][0], R.y0 - o["sq"][1]
    tb = fitz.Rect(o["txt"]) + (dx, dy, dx, dy)
    k1txt.append(tb)
    texto(tb.x0, tb.y1 - 0.236 * 8.2 - 0.0, "K1", fB, 8.2, (0x2b / 255,) * 3, "djb")

# ---- titulo, simbologia, tabla y notas
texto(16.5, 29.25, "PLANTA BAJA — castillos con armado", fB, 15.75, (0x11 / 255,) * 3, "djb")
sh = page.new_shape()
sh.draw_rect(fitz.Rect(843.75, 45.75, 869.25, 60.75)); sh.finish(color=AZUL, fill=FILL_C, width=1.2)
sh.draw_rect(fitz.Rect(845.4, 47.4, 867.6, 59.1), radius=(1.0 / 22.2, 1.0 / 11.7)); sh.finish(color=NARANJA, width=1.05)
for bx in (847.125, 856.5, 865.875):
    for by in (49.355, 57.145):
        sh.draw_circle((bx, by), 1.425); sh.finish(fill=NEGRO_B, color=None)
sh.draw_rect(fitz.Rect(852.0, 65.25, 861.0, 74.25)); sh.finish(fill=K1C, color=None)
sh.draw_rect(fitz.Rect(843.0, 78.75, 870.0, 87.75)); sh.finish(fill=NARANJA, color=None)
sh.draw_rect(fitz.Rect(843.0, 96.0, 870.0, 98.25)); sh.finish(fill=GRIS_D, color=None)
COLS = [(843.0, 873.0), (873.0, 936.0), (936.0, 993.0), (993.0, 1164.0), (1164.0, 1195.5)]
for a, b in COLS:
    sh.draw_rect(fitz.Rect(a, 128.25, b, 129.0)); sh.finish(fill=(0.6, 0.6, 0.6), color=None)
FILAS = [147.0, 165.8, 184.5, 203.2, 222.0, 240.75, 259.5]
for i, yy in enumerate(FILAS):
    for j, (a, b) in enumerate(COLS):
        if yy == 184.5 and j in (2, 3):
            continue  # K3 y K4 comparten verticales y estribos
        sh.draw_rect(fitz.Rect(a, yy, b, yy + 0.75)); sh.finish(fill=(0.93,) * 3 if yy == 184.5 else (0.81,) * 3, color=None)
sh.commit()
NEG, GR5 = (0x11 / 255,) * 3, (0x55 / 255,) * 3
texto(876.0, 56.25, "Castillo de concreto K2 a K7: varillas #4 y estribo #3", fR, 9.0, NEG, "djr")
texto(876.0, 72.75, "Castillo K1 de ARMEX 15X15-4", fR, 9.0, NEG, "djr")
texto(876.0, 86.25, "Muro de tabique de 15 cm", fR, 9.0, NEG, "djr")
texto(876.0, 99.75, "Dintel / antepecho sobre vano", fR, 9.0, NEG, "djr")
for x, s in ((847.5, "Tipo"), (877.34, "Sección"), (940.79, "Verticales"), (997.49, "Estribos (toda la altura)"), (1169.67, "Pzas")):
    texto(x, 123.0, s, fB, 8.25, GR5, "djb")
pzas = {}
for c in cast:
    pzas[c["k"]] = pzas.get(c["k"], 0) + 1
FIL = [("K1", 140.5, "15 × 15 cm", "ARMEX 15X15-4", "", (0x33 / 255,) * 3),
       ("K2", 159.3, "15 × 50 cm", "4 #4", "#3 @ 20; @ 10 en los extremos", AZ_TXT),
       ("K3", 178.0, "15 × 70 cm", None, None, AZ_TXT),
       ("K4", 196.8, "15 × 80 cm", None, None, AZ_TXT),
       ("K5", 215.5, "15 × 60 cm", "6 #4", "#3 @ 20; @ 10 en los extremos", AZ_TXT),
       ("K6", 234.3, "25 × 85 cm", "10 #4", "#3 @ 20", AZ_TXT),
       ("K7", 253.05, "15 × 45 cm", "6 #4", "#3 @ 20; @ 10 en los extremos", AZ_TXT)]
for k, yb, sec, ver, est, colk in FIL:
    texto(847.5, yb, k, fB, 9.0, colk, "djb")
    texto(877.3, yb, sec, fR, 9.0, NEG, "djr")
    if ver:
        texto(940.8, yb, ver, fR, 9.0, NEG, "djr")
    if est:
        texto(997.5, yb, est, fR, 9.0, NEG, "djr")
    n = str(pzas[k])
    texto(1191.0 - fR.text_length(n, fontsize=9.0), yb, n, fR, 9.0, NEG, "djr")
texto(940.8, 187.4, "8 #4", fR, 9.0, NEG, "djr")
texto(997.5, 187.4, "#3 @ 20", fR, 9.0, NEG, "djr")
for yb, s in ((273.65, "Los castillos K2 a K7 van a escala: largo y espesor reales (15 cm; el K6, 25 cm)."),
              (283.4, "Las S de los ejes E y C se cuelan juntas, a paño y sin escalones; el K6 va centrado"),
              (293.15, "en el eje E. Concreto f'c = 250 kg/cm² en K2 a K7 y 200 en K1; f_y = 4 200 kg/cm²;"),
              (302.9, "rec. libre 2.5 cm.")):
    texto(843.0, yb, s, fR, 8.2, GR5, "djr")

page_doc.save(OUT, garbage=4, deflate=True)

# ---- revision: nada encimado
txtb = [(B, "caja") for B, _, _ in cajas] + [(t, "K1") for t in k1txt] + [(fitz.Rect(cx - 9, cy - 9, cx + 9, cy + 9), "burbuja") for cx, cy, _ in burbujas]
cuerpos = [(rect_pt(c["r"]), c["k"]) for c in cast]
for (x0, y0, x1, y1), w in [(s_, 9.0) for s_ in muros] + [(s_, 3.0) for s_ in dint]:
    a_, b_ = (X(x0), Y(y0)), (X(x1), Y(y1))
    cuerpos.append((fitz.Rect(min(a_[0], b_[0]) - w / 2, min(a_[1], b_[1]) - w / 2,
                              max(a_[0], b_[0]) + w / 2, max(a_[1], b_[1]) + w / 2), "muro"))
malos = []
for i, (a, ta) in enumerate(txtb):
    for b, tb in txtb[i + 1:]:
        if a.intersects(b):
            malos.append(("texto-texto", ta, tb, a, b))
    for b, kb in cuerpos:
        if a.intersects(b):
            malos.append(("texto-castillo", ta, kb, a, b))
def cruza(p1, p2, p3, p4):
    d = lambda a, b, c: (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0])
    return d(p1, p2, p3) * d(p1, p2, p4) < 0 and d(p3, p4, p1) * d(p3, p4, p2) < 0
for i, (a1, a2) in enumerate(flechas):
    for b1, b2 in flechas[i + 1:]:
        if cruza(a1, a2, b1, b2):
            malos.append(("flecha-flecha", a1, b1))
    for B, _, _ in cajas:
        if B.contains(fitz.Point(a2)):
            malos.append(("flecha-caja", a1, a2, B))
print("piezas:", pzas)
print("encimados:", len(malos))
for m in malos:
    print("  ", m)
