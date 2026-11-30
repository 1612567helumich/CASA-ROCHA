"""Hoja 2 del piers R1.2 con la continuidad de muros: qué muros de PA tienen muro de PB abajo.

Verde: el muro de PA tiene abajo muro de PB de 0 a 3 m (tabique o concreto, sin vano). Rojo: no tiene
(va sobre dala, sobre un vano o sobre nada). Muros de PA: las líneas naranjas de la hoja (m del modelo:
x = (x_pt − 1047.506)/60, y = (1591.5 − y_pt)/60). Muros de PB: los paneles de N+3.00 del .e2k.
Lo que tapa un castillo de concreto de PA no se pinta; los K1 se vuelven a dibujar encima.

Uso: python3 continuidad_pa.py PIERS_R12.pdf MUROS.xlsx MODELO_R12.e2k SALIDA.pdf [FOTO.png]
"""
import sys
from collections import defaultdict
import openpyxl
import pymupdf as fitz
from e2k import E2K

PDF, XLSX, E2KF, OUT = sys.argv[1:5]
FOTO = sys.argv[5] if len(sys.argv) > 5 else None
FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
FR = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
fB, fR = fitz.Font(fontfile=FB), fitz.Font(fontfile=FR)
hexc = lambda h: tuple(int(h[i:i + 2], 16) / 255 for i in (1, 3, 5))
VERDE, ROJO = hexc("#0aac23"), hexc("#dc3c3d")            # estado: bien / mal (siempre con leyenda)
NEGRO, GRIS_T, K1C = (0.07, 0.07, 0.07), (1 / 3, 1 / 3, 1 / 3), (0.17, 0.17, 0.17)
X0, Y0, S = 1047.506, 1591.5, 60.0
mx, my = (lambda xp: (xp - X0) / S), (lambda yp: (Y0 - yp) / S)
X, Y = (lambda x: X0 + x * S), (lambda y: Y0 - y * S)


def union(iv):
    out = []
    for a, b in sorted(iv):
        if out and a <= out[-1][1] + 1e-3:
            out[-1][1] = max(out[-1][1], b)
        else:
            out.append([a, b])
    return out


# ---------------- muros de PB de 0 a 3 m, por línea
m = E2K(E2KF)
pb = []
for w in m.muros():
    if w["st"] == "N+3.00":
        (xa, ya), (xb, yb) = w["xy"][0], w["xy"][-1]
        if abs(ya - yb) < 1e-3:
            pb.append(("H", ya, min(xa, xb), max(xa, xb), w["z0"], w["z1"]))
        elif abs(xa - xb) < 1e-3:
            pb.append(("V", xa, min(ya, yb), max(ya, yb), w["z0"], w["z1"]))


def tramos_apoyados(ori, c, a, b):
    """Partes de [a, b] sobre la línea (ori, c) con muro de PB de 0 a 3 m: lista de (u, v, apoyado)."""
    cand = [p for p in pb if p[0] == ori and abs(p[1] - c) <= 0.08 and p[3] > a and p[2] < b]
    cortes = sorted(set([a, b] + [min(max(a, p[2]), b) for p in cand] + [min(max(a, p[3]), b) for p in cand]))
    out = []
    for u, v in zip(cortes, cortes[1:]):
        if v - u < 1e-4:
            continue
        mid = (u + v) / 2
        zs = union([(p[4], p[5]) for p in cand if p[2] <= mid <= p[3]])
        ok = bool(zs) and zs[0][0] <= 0.01 and zs[0][1] >= 2.99
        if out and out[-1][2] == ok and abs(out[-1][1] - u) < 1e-4:
            out[-1] = (out[-1][0], v, ok)
        else:
            out.append((u, v, ok))
    return out


# ---------------- hoja 2: muros naranjas, castillos de concreto y K1 de PA
src = fitz.open(PDF)
doc = fitz.open()
doc.insert_pdf(src, from_page=1, to_page=1)
page = doc[0]
muros, castillos, k1 = [], [], []
for g in page.get_drawings():
    col = tuple(round(v, 2) for v in (g.get("color") or ()))
    fil = tuple(round(v, 2) for v in (g.get("fill") or ()))
    r = g["rect"]
    if not 880 < r.x0 < 1640:
        continue
    if g["type"] == "s" and col == (0.77, 0.42, 0.24) and round(g["width"], 1) == 9.0:
        muros += [(it[1], it[2]) for it in g["items"] if it[0] == "l"]
    elif g["type"] == "fs" and col == (0.11, 0.25, 0.54) and fil == (0.91, 0.93, 0.96):
        castillos.append(fitz.Rect(r))
    elif g["type"] == "f" and fil == (0.17, 0.17, 0.17):
        k1.append(fitz.Rect(r))
assert len(castillos) == 10 and len(k1) == 55 and len(muros) == 65, (len(castillos), len(k1), len(muros))

pintar, largo = [], {True: 0.0, False: 0.0}
for a, b in muros:
    hor = abs(a.y - b.y) < 0.01
    ori, c = ("H", my(a.y)) if hor else ("V", mx(a.x))
    s0, s1 = sorted((mx(a.x), mx(b.x))) if hor else sorted((my(a.y), my(b.y)))
    for u, v, ok in tramos_apoyados(ori, c, s0, s1):
        largo[ok] += v - u
        p, q = ((X(u), Y(c)), (X(v), Y(c))) if hor else ((X(c), Y(u)), (X(c), Y(v)))
        # sin pintar lo que tapa un castillo de concreto
        k0, k1_ = (p[0], q[0]) if hor else (min(p[1], q[1]), max(p[1], q[1]))
        piezas = [[k0, k1_]]
        for R in castillos:
            if (R.y0 - 1 <= p[1] <= R.y1 + 1) if hor else (R.x0 - 1 <= p[0] <= R.x1 + 1):
                lo, hi = (R.x0, R.x1) if hor else (R.y0, R.y1)
                nuevas = []
                for e0, e1 in piezas:
                    if hi <= e0 or lo >= e1:
                        nuevas.append([e0, e1])
                        continue
                    if lo > e0:
                        nuevas.append([e0, lo])
                    if hi < e1:
                        nuevas.append([hi, e1])
                piezas = nuevas
        for e0, e1 in piezas:
            if e1 - e0 > 1:
                pintar.append((((e0, p[1]), (e1, p[1])) if hor else ((p[0], e0), (p[0], e1)), ok))

sh = page.new_shape()
for (p, q), ok in pintar:
    sh.draw_line(p, q)
    sh.finish(color=VERDE if ok else ROJO, width=11, lineCap=0, closePath=False)
for R in k1:
    sh.draw_rect(R)
    sh.finish(fill=K1C, color=None)
sh.commit()

# ---------------- los 20 que no pasan: cuánto muro tienen abajo
wb = openpyxl.load_workbook(XLSX, data_only=True)
est = {r[1]: str(r[152]).startswith("NO CUMPLE") for r in wb["MUROS"].iter_rows(min_row=6, values_only=True)
       if r[1] and r[2] == "N+6.00"}
lados = defaultdict(list)
for w in m.muros():
    if w["st"] == "N+6.00" and w["sec"] == "Muro 15 cm" and w["pier"] in est:
        (xa, ya), (xb, yb) = w["xy"][0], w["xy"][-1]
        lados[w["pier"]].append((xa, ya, xb, yb))
frac = {}
for pier, ss in lados.items():
    hor = abs(ss[0][1] - ss[0][3]) < 1e-3
    c = ss[0][1] if hor else ss[0][0]
    tr = union([(min(s[0], s[2]), max(s[0], s[2])) if hor else (min(s[1], s[3]), max(s[1], s[3])) for s in ss])
    L = sum(b - a for a, b in tr)
    ok = sum(v - u for a, b in tr for u, v, f in tramos_apoyados("H" if hor else "V", c, a, b) if f)
    frac[pier] = ok / L
no_pasan = [p for p in est if est[p]]
sin_abajo = [p for p in no_pasan if frac[p] < 0.1]
con_todo = [p for p in est if frac[p] > 0.99]
con_todo_pasan = [p for p in con_todo if not est[p]]


def texto(x, y, s, font, size, color):
    page.insert_text((x, y), s, fontsize=size, fontname="cb" if font is fB else "cr",
                     fontfile=FB if font is fB else FR, color=color)


x0, y = 1648.0, 668.0
tot = largo[True] + largo[False]
lineas = [
    ("t", "Continuidad: qué muros de PA tienen muro de PB abajo"),
    ("v", f"Con muro de PB completo abajo (0 a 3 m): {largo[True]:.1f} m ({100 * largo[True] / tot:.0f}%)"),
    ("r", f"Sin muro abajo (sobre dala, vano o nada): {largo[False]:.1f} m ({100 * largo[False] / tot:.0f}%)"),
    ("", ""),
    ("n", f"De los {len(no_pasan)} muros de PA que no pasan, {len(sin_abajo)} no tienen nada de"),
    ("n", "muro abajo: " + ", ".join(p for p in no_pasan if p not in sin_abajo)
          + f" lo tiene en {100 * min(frac[p] for p in no_pasan if p not in sin_abajo):.0f}%." if len(sin_abajo) < len(no_pasan) else "muro abajo."),
    ("n", f"Los {len(con_todo)} que tienen muro completo abajo pasan {len(con_todo_pasan)} de {len(con_todo)}."),
    ("n", "Corrida del 30 nov (modelo R1.2)."),
]
sh = page.new_shape()
nuevos = []
for tipo, s in lineas:
    if tipo == "t":
        texto(x0, y + 10.5, s, fB, 10.5, NEGRO)
        y += 24
        continue
    if tipo in ("v", "r"):
        sh.draw_rect(fitz.Rect(x0 + 2, y + 1.5, x0 + 29, y + 10.5))
        sh.finish(fill=VERDE if tipo == "v" else ROJO, color=None)
        texto(x0 + 36, y + 9.5, s, fR, 9.0, NEGRO)
        nuevos.append(x0 + 36 + fR.text_length(s, fontsize=9.0))
    elif s:
        texto(x0, y + 9.5, s, fR, 9.0, NEGRO)
        nuevos.append(x0 + fR.text_length(s, fontsize=9.0))
    y += 17 if tipo in ("v", "r") else 13 if s else 6
sh.commit()
assert max(nuevos) < 2068, max(nuevos)

doc.subset_fonts()
doc.save(OUT, garbage=4, deflate=True)
print(f"PA: {tot:.1f} m de muro; con muro abajo {largo[True]:.1f} m ({100 * largo[True] / tot:.0f}%)")
print("no pasan:", len(no_pasan), " sin nada abajo:", len(sin_abajo), " con muro completo abajo:", con_todo, "pasan", len(con_todo_pasan))
if FOTO:
    pix = doc[0].get_pixmap(clip=fitz.Rect(840, 245, 2075, 1660), matrix=fitz.Matrix(1.5, 1.5))
    pix.save(FOTO)
    print("foto", pix.width, pix.height)
