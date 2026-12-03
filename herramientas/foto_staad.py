"""Foto del modelo de STAAD (.std): vista 3D isométrica de la malla (muros de tabique, muros de concreto, losas,
vigas y columnas) leída del propio .std, más un cuadro con lo que trae. Sale PDF y PNG.

Uso: python3 foto_staad.py MODELO.std SALIDA.pdf SALIDA.png "renglón 1|renglón 2|..."
"""
import math
import re
import sys
from collections import defaultdict

import pymupdf as fitz

std, pdf_out, png_out = sys.argv[1:4]
notas = sys.argv[4].split("|") if len(sys.argv) > 4 else []
L = open(std).read().replace("\r", "").split("\n")


def bloque(cab):
    i = L.index(cab)
    out = []
    for l in L[i + 1:]:
        if re.match(r"^[A-Z*]", l):
            break
        out.append(l.rstrip("-").strip())
    return " ".join(out)


def expandir(txt):
    t, out, i = txt.split(), [], 0
    while i < len(t):
        if i + 2 < len(t) and t[i + 1] == "TO":
            out += range(int(t[i]), int(t[i + 2]) + 1)
            i += 3
        else:
            out.append(int(t[i]))
            i += 1
    return out


J = {int(a.split()[0]): tuple(map(float, a.split()[1:])) for a in bloque("JOINT COORDINATES").split(";") if a.strip()}
M = {int(a.split()[0]): tuple(map(int, a.split()[1:])) for a in bloque("MEMBER INCIDENCES").split(";") if a.strip()}
E = {int(a.split()[0]): tuple(map(int, a.split()[1:])) for a in bloque("ELEMENT INCIDENCES SHELL").split(";") if a.strip()}
mat = {}
i = L.index("CONSTANTS") + 1
act = None
while not L[i].startswith("MEMBER OFFSET"):
    s = L[i].rstrip("-").strip()
    mm = re.match(r"MATERIAL (\S+) MEMB (.*)", s)
    if mm:
        act = mm.group(1)
        s = mm.group(2)
    for k in expandir(s):
        mat[k] = act
    i += 1

# proyección isométrica (STAAD: Y vertical; la planta se ve en X y -Z)
az, el = math.radians(-50), math.radians(28)


def proy(p):
    x, y, z = p
    X = x * math.cos(az) - (-z) * math.sin(az)
    D = x * math.sin(az) + (-z) * math.cos(az)
    return X, -(y * math.cos(el) - D * math.sin(el)), D * math.cos(el) + y * math.sin(el)


ESC = 26.0
pp = {k: proy(v) for k, v in J.items()}
xs = [v[0] for v in pp.values()]
ys = [v[1] for v in pp.values()]
x0, y0 = min(xs), min(ys)
ancho_m, alto_m = max(xs) - x0, max(ys) - y0
MARG, PANEL = 30, 250
W = ancho_m * ESC + 2 * MARG + PANEL
Hh = max(alto_m * ESC + 2 * MARG, 420)


def P(k):
    v = pp[k]
    return fitz.Point(MARG + (v[0] - x0) * ESC, MARG + (v[1] - y0) * ESC)


COL = {"TABIQUE": (0.86, 0.55, 0.45), "CONC250": (0.62, 0.64, 0.68), "LOSA": (0.70, 0.82, 0.93)}
doc = fitz.open()
pg = doc.new_page(width=W, height=Hh)
items = []
for e, ns in E.items():
    prof = sum(pp[n][2] for n in ns) / len(ns)
    m_ = mat.get(e, "")
    if e >= 50001:
        c = COL["LOSA"]
    elif m_.startswith("TABIQUE"):
        c = COL["TABIQUE"]
    else:
        c = COL["CONC250"]
    items.append((prof, "e", ns, c))
for b, (a, c_) in M.items():
    vertical = abs(J[a][0] - J[c_][0]) < 1e-6 and abs(J[a][2] - J[c_][2]) < 1e-6
    items.append(((pp[a][2] + pp[c_][2]) / 2 + 0.05, "m", (a, c_), (0.55, 0.1, 0.1) if vertical else (0.15, 0.2, 0.45)))
items.sort(key=lambda t: t[0])
sh = pg.new_shape()   # una sola forma: se dibuja en orden de profundidad y se manda al final
for prof, tipo, ns, c in items:
    if tipo == "e":
        sh.draw_polyline([P(n) for n in ns] + [P(ns[0])])
        sh.finish(color=(0.25, 0.25, 0.25), fill=c, width=0.12, closePath=True)
    else:
        sh.draw_line(P(ns[0]), P(ns[1]))
        sh.finish(color=c, width=0.9)
sh.commit()

# cuadro de leyenda y datos (a la derecha, sin encimarse con el dibujo)
xL = W - PANEL + 10
y = MARG
pg.insert_text((xL, y + 10), "Casa Rocha - modelo de STAAD", fontsize=11, fontname="hebo")
y += 26
for nombre, c in (("Muro de tabique", COL["TABIQUE"]), ("Muro de concreto", COL["CONC250"]), ("Losa", COL["LOSA"])):
    pg.draw_rect(fitz.Rect(xL, y, xL + 14, y + 10), color=(0.25, 0.25, 0.25), fill=c, width=0.4)
    pg.insert_text((xL + 20, y + 9), nombre, fontsize=9)
    y += 16
for nombre, c in (("Viga / dala", (0.15, 0.2, 0.45)), ("Columna / castillo", (0.55, 0.1, 0.1))):
    pg.draw_line((xL, y + 5), (xL + 14, y + 5), color=c, width=1.6)
    pg.insert_text((xL + 20, y + 9), nombre, fontsize=9)
    y += 16
y += 8
for t in notas:
    pg.insert_text((xL, y + 9), t, fontsize=8.5)
    y += 13
doc.save(pdf_out)
pix = pg.get_pixmap(dpi=200)
pix.save(png_out)
print(pdf_out, png_out, pix.width, pix.height)
