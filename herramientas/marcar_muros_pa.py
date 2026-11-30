"""Hoja 2 del piers R1.2 (la de Diego) con los muros de tabique de PA que no pasan marcados en rojo,
las 3 dalas que no pasan en amarillo y la columna a la mitad de cada dala.

Qué muros: hoja MUROS de la hoja de muros (ESTADO = NO CUMPLE en N+6.00, corrida del 30 nov).
Dónde: los tramos de cada pier en el .e2k de esa corrida (R1.2), en m del modelo. En la hoja 2 la PA
está a x_pt = 1047.506 + 60·x, y_pt = 1591.5 − 60·y (los muros naranjas de la hoja caen igual).
Etiquetas con el nombre del pier de ETABS; no se enciman con textos, castillos, muros ni otras etiquetas,
y las flechas no se cruzan (se revisa al final).

Con --concreto: propuesta de muros de concreto nuevos en PA, suponiendo ya la columna a la mitad de las 3 dalas.
Los que no pasan se vuelven de concreto (15 cm, f'c 250; V_R con NTC-C 6.5.5.3.3 y 6.5.5.3.4), menos PA-3-2,
PA-12-1 y PA-F-1: van sobre esas dalas, su V_R no es 0 y casi todo su V_u viene de la dala, así que con la
columna deben pasar de tabique (se confirma en la corrida).

Uso: python3 marcar_muros_pa.py PIERS_R12.pdf MUROS.xlsx MODELO_R12.e2k SALIDA.pdf [FOTO.png] [--concreto]
"""
import math
import sys
from collections import defaultdict
import openpyxl
import pymupdf as fitz
from e2k import E2K

ARGS = [a for a in sys.argv[1:] if not a.startswith("--")]
CONC = "--concreto" in sys.argv
PDF, XLSX, E2KF, OUT = ARGS[:4]
FOTO = ARGS[4] if len(ARGS) > 4 else None

FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
FR = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
fB, fR = fitz.Font(fontfile=FB), fitz.Font(fontfile=FR)

X0, Y0, S = 1047.506, 1591.5, 60.0
X = lambda x: X0 + x * S
Y = lambda y: Y0 - y * S
ROJO, ROJO_T = (0.85, 0.11, 0.11), (0.70, 0.05, 0.05)
AMAR, AMAR_B, AMAR_F = (1.0, 0.82, 0.0), (0.78, 0.56, 0.0), (1.0, 0.96, 0.66)
AZUL, AZ_TXT = (0.11, 0.25, 0.54), (0x1d / 255, 0x3f / 255, 0x8a / 255)
NEGRO, GRIS_T, K1C = (0.07, 0.07, 0.07), (1 / 3, 1 / 3, 1 / 3), (0.17, 0.17, 0.17)
ZONA = fitz.Rect(845, 250, 1640, 1655)  # donde pueden ir etiquetas (la PA, sin la columna de tablas)

# ---------------- muros que no pasan (hoja MUROS)
wb = openpyxl.load_workbook(XLSX, data_only=True)
ws = wb["MUROS"]
malos = {}
for r in ws.iter_rows(min_row=6, values_only=True):
    if r[1] and r[2] == "N+6.00" and str(r[152]).startswith("NO CUMPLE"):
        malos[r[1]] = dict(L=r[5], vu=r[62], pumin=r[65], vr=r[131], ratio=r[132], razon=str(r[150] or ""),
                           viga=r[35], lv=r[38], H=r[70])
ORDEN = ["PA-3-1", "PA-3-2", "PA-5-1", "PA-7-1", "PA-8-1", "PA-8-2", "PA-Y14.02-1", "PA-Y14.25-1",
         "PA-Y15.85-1", "PA-12-1", "PA-12-2", "PA-14-1", "PA-14-2", "PA-14-2B", "PA-X3.03-1", "PA-C-1",
         "PA-X4.33-1", "PA-X4.33-2", "PA-F-1", "PA-G-1"]
assert sorted(ORDEN) == sorted(malos), sorted(set(malos) ^ set(ORDEN))
# ejes de PA (barrido): J 0, L 2.925, M 3.427, N 4.426, P 5.422, Q 5.923, R 8.85;
# 9 2.921, 10 5.946, 11 6.948, 12 7.871, 13 9.95, 14 14.021, 15 15.846, 16 17.446, 17 21.446
DONDE = {
    "PA-3-1": ("Eje 9,", "junto a J"), "PA-3-2": ("Eje 9,", "de M a Q"), "PA-5-1": ("Eje 10,", "de N al K4"),
    "PA-7-1": ("Eje 12,", "de J a N"), "PA-8-1": ("Eje 13,", "junto a P"), "PA-8-2": ("Eje 13,", "junto al K3"),
    "PA-Y14.02-1": ("Eje 14,", "de J a N"), "PA-Y14.25-1": ("Arriba del 14,", "de Q a R (clóset)"),
    "PA-Y15.85-1": ("Eje 15,", "de J a M"), "PA-12-1": ("Eje 16,", "junto a J"), "PA-12-2": ("Eje 16,", "de L a M"),
    "PA-14-1": ("Eje 17,", "junto a J"), "PA-14-2": ("Eje 17,", "de L al K4"), "PA-14-2B": ("Eje 17,", "del K4 a Q"),
    "PA-X3.03-1": ("Eje L,", "de 15 a 16"), "PA-C-1": ("Eje M,", "arriba del 14"),
    "PA-X4.33-1": ("Eje N,", "arriba del 9"), "PA-X4.33-2": ("Eje N,", "de 11 a 12"),
    "PA-F-1": ("Eje P,", "de 13 a 15"), "PA-G-1": ("Eje Q,", "de 9 a 10"),
}
# dalas que no pasan (vigas de la losa de N+3.00 bajo esos muros): eje de la dala entre apoyos, m del modelo
DALAS = [("9", (0.0, 2.921, 4.327, 2.921), "NP-02"), ("16", (0.0, 17.446, 4.925, 17.446), "NP-15"),
         ("P", (5.422, 9.95, 5.422, 15.447), "NP-26")]
lv_viga = {d["viga"]: d["lv"] for d in malos.values() if "muro sobre viga" in d["razon"]}
assert sorted(lv_viga) == sorted(v for _, _, v in DALAS), lv_viga
for _, (xa, ya, xb, yb), v in DALAS:  # claro a paños = entre ejes − 2 medios muros de 15
    assert abs(abs(xb - xa) + abs(yb - ya) - 0.15 - lv_viga[v]) < 0.005, (v, lv_viga[v])

# parte del V_u que es carga vertical: (Max + Min)/2 de V2 en las combinaciones de sismo (PIER_FORCES)
pf = defaultdict(dict)
for r in wb["PIER_FORCES"].iter_rows(min_row=9, values_only=True):
    if r[1] == "N+6.00" and r[2] in malos:
        pf[r[2]][(r[3], r[5], r[6])] = r[8]
grav_pct = {}
for pier, g in pf.items():
    vg, vs = max(((abs((v + g[(c, "Min", l)]) / 2), abs((v - g[(c, "Min", l)]) / 2))
                  for (c, st, l), v in g.items() if st == "Max"), key=lambda t: t[0] + t[1])
    grav_pct[pier] = 100 * vg / (vg + vs)
SIGUEN = ["PA-3-2", "PA-12-1", "PA-F-1"] if CONC else []   # siguen de tabique (sobre las dalas con columna)
NUEVOS = [p for p in ORDEN if p not in SIGUEN]
assert all(malos[p]["viga"] in lv_viga and malos[p]["vr"] for p in SIGUEN)
FILL_C, GRIS_B, GRIS_TT = (0.91, 0.93, 0.96), (0.55, 0.55, 0.55), (0.25, 0.25, 0.25)


def vr_concreto(d):
    """V_R (t) del muro si es de concreto: 15 cm, f'c 250, p_t 0.003, f_yt 4200, F_R 0.75 (NTC-C 6.5.5.3.3 y .4)."""
    acv = 15 * d["L"] * 100
    hl = d["H"] / d["L"]
    ac = 0.80 if hl <= 1.5 else 0.53 if hl >= 2.0 else 0.80 - 0.27 * (hl - 1.5) / 0.5
    if d["pumin"] < 0:  # tensión neta
        ac = max(0.0, min(ac, 0.53 * (1 + d["pumin"] * 1000 / (35 * acv))))
    assert d["vu"] <= 2 * math.sqrt(250) * acv / 1000  # 6.5.5.3.2
    return 0.75 * (ac * math.sqrt(250) + 0.003 * 4200) * acv / 1000


# ---------------- tramos de cada pier en el modelo
m = E2K(E2KF)
lados = defaultdict(list)
for w in m.muros():
    if w["st"] == "N+6.00" and w["pier"] in malos and w["sec"] == "Muro 15 cm":
        (xa, ya), (xb, yb) = w["xy"][0], w["xy"][-1]
        lados[w["pier"]].append((xa, ya, xb, yb))
assert sorted(lados) == sorted(malos)


def union(iv):
    out = []
    for a, b in sorted(iv):
        if out and a <= out[-1][1] + 1e-3:
            out[-1][1] = max(out[-1][1], b)
        else:
            out.append([a, b])
    return out


# ---------------- hoja 2
src = fitz.open(PDF)
doc = fitz.open()
doc.insert_pdf(src, from_page=1, to_page=1)
page = doc[0]

textos = []
for b in page.get_text("dict")["blocks"]:
    for l in b.get("lines", []):
        for s in l["spans"]:
            if s["text"].strip():
                textos.append(fitz.Rect(s["bbox"]))
muros_n, dinteles, ejes, solidos, castillos, k1 = [], [], [], [], [], []
for g in page.get_drawings():
    col = tuple(round(v, 2) for v in (g.get("color") or ()))
    fil = tuple(round(v, 2) for v in (g.get("fill") or ()))
    wd = round(g.get("width") or 0, 2)
    lin = [(it[1], it[2]) for it in g["items"] if it[0] == "l"]
    if g["type"] == "s" and col == (0.77, 0.42, 0.24) and wd == 9.0:
        muros_n += lin
    elif g["type"] == "s" and col == (0.77, 0.77, 0.77) and wd == 3.0:
        dinteles += lin
    elif g["type"] == "s" and col == (0.91, 0.91, 0.91):
        ejes += lin
    elif g["rect"].width * g["rect"].height < 20000:
        solidos.append(fitz.Rect(g["rect"]))
        if g["type"] == "fs" and col == (0.11, 0.25, 0.54) and fil == (0.91, 0.93, 0.96) and 880 < g["rect"].x0 < 1640:
            castillos.append(fitz.Rect(g["rect"]))
        if g["type"] == "f" and fil == (0.17, 0.17, 0.17) and 880 < g["rect"].x0 < 1640:
            k1.append(fitz.Rect(g["rect"]))
assert len(castillos) == 10 and len(k1) == 55, (len(castillos), len(k1))


def rect_seg(a, b, h):
    return fitz.Rect(min(a[0], b[0]) - h, min(a[1], b[1]) - h, max(a[0], b[0]) + h, max(a[1], b[1]) + h)


# ---------------- tramos rojos (sin lo que tapa un castillo de concreto), en pt
rojos = {}
for pier, segs in lados.items():
    hor = abs(segs[0][1] - segs[0][3]) < 1e-3
    c = segs[0][1] if hor else segs[0][0]
    iv = union([(min(s[0], s[2]), max(s[0], s[2])) if hor else (min(s[1], s[3]), max(s[1], s[3])) for s in segs])
    out = []
    for a, b in iv:
        pa, pb = (X(a), X(b)) if hor else (Y(b), Y(a))
        cp = Y(c) if hor else X(c)
        cortes = [(R.x0, R.x1) if hor else (R.y0, R.y1) for R in castillos
                  if (R.y0 - 1 <= cp <= R.y1 + 1 if hor else R.x0 - 1 <= cp <= R.x1 + 1)]
        piezas = [[pa, pb]]
        for u, v in cortes:
            nuevas = []
            for s0, s1 in piezas:
                if v <= s0 or u >= s1:
                    nuevas.append([s0, s1])
                    continue
                if u > s0:
                    nuevas.append([s0, u])
                if v < s1:
                    nuevas.append([v, s1])
            piezas = nuevas
        for s0, s1 in piezas:
            if s1 - s0 > 2:
                out.append(((s0, cp), (s1, cp)) if hor else ((cp, s0), (cp, s1)))
    rojos[pier] = out
    assert out, pier

halos, columnas = [], []
for eje, (xa, ya, xb, yb), viga in DALAS:
    hor = abs(ya - yb) < 1e-3
    if hor:
        a, b = fitz.Point(X(xa + 0.075), Y(ya)), fitz.Point(X(xb - 0.075), Y(yb))
    else:
        a, b = fitz.Point(X(xa), Y(ya + 0.075)), fitz.Point(X(xb), Y(yb - 0.075))
    halos.append((a, b))
    mid = fitz.Point((a.x + b.x) / 2, (a.y + b.y) / 2)
    columnas.append((eje, viga, mid, hor))

# ---------------- obstáculos
OBS_CAJA = (textos + solidos + [rect_seg(a, b, 4.5) for a, b in muros_n] + [rect_seg(a, b, 1.5) for a, b in dinteles]
            + [rect_seg(a, b, 5.5) for v in rojos.values() for a, b in v] + [rect_seg(a, b, 11) for a, b in halos]
            + [fitz.Rect(p.x - 8, p.y - 8, p.x + 8, p.y + 8) for _, _, p, _ in columnas])
OBS_FLECHA = (textos + solidos + [rect_seg(a, b, 4.5) for a, b in muros_n] + [rect_seg(a, b, 1.5) for a, b in dinteles]
              + [rect_seg(a, b, 5.5) for v in rojos.values() for a, b in v]
              + [fitz.Rect(p.x - 8, p.y - 8, p.x + 8, p.y + 8) for _, _, p, _ in columnas])


def seg_rect(p, q, r):
    x0, y0 = p
    dx, dy = q[0] - x0, q[1] - y0
    t0, t1 = 0.0, 1.0
    for pp, qq in ((-dx, x0 - r.x0), (dx, r.x1 - x0), (-dy, y0 - r.y0), (dy, r.y1 - y0)):
        if abs(pp) < 1e-12:
            if qq < 0:
                return False
        else:
            t = qq / pp
            if pp < 0:
                if t > t1:
                    return False
                t0 = max(t0, t)
            elif t < t0:
                return False
            else:
                t1 = min(t1, t)
    return t0 <= t1


def cruza(p1, p2, p3, p4):
    d = lambda a, b, c: (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0])
    return d(p1, p2, p3) * d(p1, p2, p4) < 0 and d(p3, p4, p1) * d(p3, p4, p2) < 0


cajas, flechas = [], []  # (rect, lineas, estilo), (inicio, punta, estilo)


def candidatos(segs, w, h, tip_off):
    """Cajas alrededor de los tramos: flecha recta perpendicular al muro, punta en la orilla de la marca."""
    out = []
    for a, b in segs:
        hor = abs(a[1] - b[1]) < 1e-3
        Ls = abs(b[0] - a[0]) + abs(b[1] - a[1])
        fr = (0.5, 0.35, 0.65, 0.2, 0.8, 0.1, 0.9) if Ls > 30 else (0.5, 0.3, 0.7) if Ls > 14 else (0.5,)
        for f in fr:
            px, py = a[0] + f * (b[0] - a[0]), a[1] + f * (b[1] - a[1])
            for lado in (-1, 1):
                for gap in (9, 14, 20, 28, 38, 50, 64, 80, 98):
                    for sh in (0, -0.3, 0.3, -0.5, 0.5):
                        if hor:
                            cx = px + sh * (w - 10)
                            if lado < 0:
                                B = fitz.Rect(cx - w / 2, py - tip_off - gap - h, cx + w / 2, py - tip_off - gap)
                                st, tp = (px, B.y1), (px, py - tip_off)
                            else:
                                B = fitz.Rect(cx - w / 2, py + tip_off + gap, cx + w / 2, py + tip_off + gap + h)
                                st, tp = (px, B.y0), (px, py + tip_off)
                        else:
                            cy = py + sh * (h - 6)
                            if lado < 0:
                                B = fitz.Rect(px - tip_off - gap - w, cy - h / 2, px - tip_off - gap, cy + h / 2)
                                st, tp = (B.x1, py), (px - tip_off, py)
                            else:
                                B = fitz.Rect(px + tip_off + gap, cy - h / 2, px + tip_off + gap + w, cy + h / 2)
                                st, tp = (B.x0, py), (px + tip_off, py)
                        costo = gap + 6 * abs(sh) + 25 * abs(f - 0.5) + (0.5 if lado > 0 else 0)
                        out.append((costo, B, st, tp))
    return out


def libre(B, st, tp):
    if not ZONA.contains(B):
        return False
    Bi = B + (-2.5, -2.5, 2.5, 2.5)
    if any(Bi.intersects(R) for R in OBS_CAJA) or any(Bi.intersects(c[0] + (-2.5, -2.5, 2.5, 2.5)) for c in cajas):
        return False
    if any(seg_rect(s, t, Bi) for s, t, _ in flechas):
        return False
    # la flecha: sin tocar nada en el camino (se corta 1 pt antes de la punta)
    L = ((tp[0] - st[0]) ** 2 + (tp[1] - st[1]) ** 2) ** 0.5
    q = (tp[0] - (tp[0] - st[0]) / L * 1.0, tp[1] - (tp[1] - st[1]) / L * 1.0)
    p = (st[0] + (tp[0] - st[0]) / L * 0.5, st[1] + (tp[1] - st[1]) / L * 0.5)
    if any(seg_rect(p, q, R) for R in OBS_FLECHA) or any(seg_rect(p, q, c[0]) for c in cajas):
        return False
    return not any(cruza(st, tp, s, t) for s, t, _ in flechas)


def costo_ejes(B):
    return sum(4 for a, b in ejes if B.intersects(rect_seg(a, b, 0.4)))


# etiquetas de muros (rojas, una línea) y de dalas (amarillas, dos líneas)
tareas = []
L_NUEVO = {"PA-14-1": 0.50}  # en R1.3 la mitad de PA-14-1 ya es el K2 de 50
dos = {}
for pier in ORDEN:
    if not CONC:
        txt, tipo = pier, "muro"
    elif pier in SIGUEN:
        txt, tipo = f"{pier} · tabique", "tab"
    else:
        txt, tipo = f"{pier} · {L_NUEVO.get(pier, malos[pier]['L']):.2f} m", "conc"
    w = fB.text_length(txt, fontsize=9.4) + 9
    tareas.append((tipo, pier, [txt], w, 16.0, rojos[pier], 5.5))
    if " · " in txt:  # si no cabe en una línea, en dos: nombre arriba y lo demás abajo
        l1, l2 = txt.split(" · ")
        dos[pier] = ([l1, l2], max(fB.text_length(l1, fontsize=9.4), fR.text_length(l2, fontsize=8.6)) + 9, 27.0)
for eje, viga, p, hor in columnas:
    l1, l2 = f"Dala {lv_viga[viga]:.2f} m", "con columna a la mitad" if CONC else "columna a la mitad"
    w = max(fB.text_length(l1, fontsize=9.4), fR.text_length(l2, fontsize=8.6)) + 9
    seg = ((p.x - 0.01, p.y), (p.x + 0.01, p.y)) if hor else ((p.x, p.y - 0.01), (p.x, p.y + 0.01))
    tareas.append(("dala", eje, [l1, l2], w, 27.0, [seg], 7.5))
# primero las que tienen menos lugares libres
tareas.sort(key=lambda t: sum(1 for c in candidatos(t[5], t[3], t[4], t[6]) if libre(c[1], c[2], c[3])))
for tipo, clave, lineas, w, h, segs, off in tareas:
    cands = sorted((c for c in candidatos(segs, w, h, off) if libre(c[1], c[2], c[3])),
                   key=lambda c: c[0] + costo_ejes(c[1]))
    if not cands and clave in dos:
        lineas, w, h = dos[clave]
        cands = sorted((c for c in candidatos(segs, w, h, off) if libre(c[1], c[2], c[3])),
                       key=lambda c: c[0] + costo_ejes(c[1]))
    assert cands, ("sin lugar", clave)
    _, B, st, tp = cands[0]
    cajas.append((B, lineas, tipo))
    flechas.append((st, tp, tipo))

# ---------------- dibujo
sh = page.new_shape()
for a, b in halos:
    sh.draw_line(a, b)
    sh.finish(color=AMAR, width=22, lineCap=0, closePath=False, stroke_opacity=0.55)
sh.commit()
sh = page.new_shape()
interiores = []  # tramos de concreto nuevos: los K1 de en medio quedan dentro del concreto
for pier, segs in rojos.items():
    for a, b in segs:
        if CONC and pier in NUEVOS:
            sh.draw_rect(rect_seg(a, b, 4.6))
            sh.finish(color=AZUL, fill=FILL_C, width=1.2)
            interiores.append((a, b))
        elif not CONC:
            sh.draw_line(a, b)
            sh.finish(color=ROJO, width=11, lineCap=0, closePath=False)


def adentro(c, a, b):
    hor = abs(a[1] - b[1]) < 1e-3
    u, v0, v1 = (c.x, min(a[0], b[0]), max(a[0], b[0])) if hor else (c.y, min(a[1], b[1]), max(a[1], b[1]))
    off = abs(c.y - a[1]) if hor else abs(c.x - a[0])
    return off < 1.5 and v0 + 6 < u < v1 - 6


for R in k1:
    if any(adentro((R.tl + R.br) / 2, a, b) for a, b in interiores):
        continue
    sh.draw_rect(R)
    sh.finish(fill=K1C, color=None)
for eje, viga, p, hor in columnas:
    R = fitz.Rect(p.x - 7.5, p.y - 7.5, p.x + 7.5, p.y + 7.5)
    sh.draw_rect(R)
    sh.finish(color=AZUL, fill=(1, 1, 1), width=1.2, dashes="[2.2 1.6] 0")
    sh.draw_line(R.tl, R.br)
    sh.draw_line(R.tr, R.bl)
    sh.finish(color=AZUL, width=0.7, closePath=False)
ESTILO = {"muro": (ROJO, ROJO_T, (1, 1, 1)), "conc": (AZUL, AZ_TXT, (1, 1, 1)),
          "tab": (GRIS_B, GRIS_TT, (1, 1, 1)), "dala": (AMAR_B, NEGRO, AMAR_F)}
for st, tp, tipo in flechas:
    c = ESTILO[tipo][0]
    dx, dy = tp[0] - st[0], tp[1] - st[1]
    L = (dx * dx + dy * dy) ** 0.5
    ux, uy = dx / L, dy / L
    base = (tp[0] - 5.0 * ux, tp[1] - 5.0 * uy)
    sh.draw_line(st, base)
    sh.finish(color=c, width=0.9, lineCap=1, closePath=False)
    px, py = -uy, ux
    sh.draw_polyline([tp, (base[0] + 2.2 * px, base[1] + 2.2 * py), (base[0] - 2.2 * px, base[1] - 2.2 * py), tp])
    sh.finish(fill=c, color=None, closePath=True)
for B, lineas, tipo in cajas:
    sh.draw_rect(B, radius=(2.25 / B.width, 2.25 / B.height))
    sh.finish(color=ESTILO[tipo][0], fill=ESTILO[tipo][2], width=1.05)
sh.commit()


def texto(x, y, s, font, size, color):
    page.insert_text((x, y), s, fontsize=size, fontname="mrb" if font is fB else "mrr",
                     fontfile=FB if font is fB else FR, color=color)


def centrado(cx, cy, s, font, size, color):
    texto(cx - font.text_length(s, fontsize=size) / 2, cy + 0.3645 * size, s, font, size, color)


nuevos = []  # para revisar encimes de lo que se escribe
for B, lineas, tipo in cajas:
    cx, cy = (B.x0 + B.x1) / 2, (B.y0 + B.y1) / 2
    if tipo != "dala" and len(lineas) == 1:
        centrado(cx, cy, lineas[0], fB, 9.4, ESTILO[tipo][1])
    elif tipo != "dala":
        centrado(cx, cy - 5.6, lineas[0], fB, 9.4, ESTILO[tipo][1])
        centrado(cx, cy + 5.8, lineas[1], fR, 8.6, ESTILO[tipo][1])
    else:
        centrado(cx, cy - 5.6, lineas[0], fB, 9.4, NEGRO)
        centrado(cx, cy + 5.8, lineas[1], fR, 8.6, NEGRO)
    nuevos.append(B)

def tabla_no_pasan():
    global y, sh
    # ---------------- leyenda y tabla (columna de la derecha, abajo de las secciones K8 y K9)
    x0, y = 1648.0, 668.0
    texto(x0, y + 10.5, "Muros de tabique de PA que NO pasan: 20 de 28", fB, 10.5, NEGRO)
    nuevos.append(fitz.Rect(x0, y, x0 + fB.text_length("Muros de tabique de PA que NO pasan: 20 de 28", fontsize=10.5), y + 13))
    y += 24
    sh = page.new_shape()
    ley = [("rojo", "Muro que no pasa por cortante (etiqueta = pier de ETABS)"),
           ("amarillo", "Dala que no pasa (muro sobre viga, NTC-M 4.1.18)"),
           ("columna", "Columna a la mitad del claro, hasta la cimentación: así pasan las 3")]
    for tipo, s in ley:
        if tipo == "rojo":
            sh.draw_rect(fitz.Rect(x0 + 2, y + 1.5, x0 + 29, y + 10.5))
            sh.finish(fill=ROJO, color=None)
        elif tipo == "amarillo":
            sh.draw_rect(fitz.Rect(x0 + 2, y - 1, x0 + 29, y + 13))
            sh.finish(fill=AMAR, color=None, fill_opacity=0.55)
        else:
            R = fitz.Rect(x0 + 8.5, y - 1.5, x0 + 22.5, y + 12.5)
            sh.draw_rect(R)
            sh.finish(color=AZUL, fill=(1, 1, 1), width=1.2, dashes="[2.2 1.6] 0")
            sh.draw_line(R.tl, R.br)
            sh.draw_line(R.tr, R.bl)
            sh.finish(color=AZUL, width=0.7, closePath=False)
        texto(x0 + 36, y + 9.5, s, fR, 9.0, NEGRO)
        nuevos.append(fitz.Rect(x0 + 36, y, x0 + 36 + fR.text_length(s, fontsize=9.0), y + 11))
        y += 19
    y += 8
    COLS = [("Muro", 0), ("Dónde", 66), ("L m", 150), ("V_u t", 178), ("V_R t", 209), ("Por qué", 240)]
    for s, dx in COLS:
        texto(x0 + dx, y + 8.5, s, fB, 8.25, GRIS_T)
        nuevos.append(fitz.Rect(x0 + dx, y, x0 + dx + fB.text_length(s, fontsize=8.25), y + 10))
    y += 13
    sh.draw_rect(fitz.Rect(x0, y, 2062, y + 0.75))
    sh.finish(fill=(0.6, 0.6, 0.6), color=None)
    y += 5


    def porque(d):
        if not d["vr"]:
            a = ["Con sismo queda en tensión", f"(P = −{abs(d['pumin']):.2f} t), V_R = 0"]
        else:
            a = [f"V_u = {100 * d['ratio']:.0f}% de V_R"]
        if "muro sobre viga" in d["razon"]:
            a.append(f"y su dala de {d['lv']:.2f} m no pasa")
        return a


    for pier in ORDEN:
        d = malos[pier]
        cols = [([pier], fB, ROJO_T), (list(DONDE[pier]), fR, NEGRO), ([f"{d['L']:.2f}"], fR, NEGRO),
                ([f"{d['vu']:.2f}"], fR, NEGRO), ([f"{d['vr']:.2f}" if d["vr"] else "0"], fR, NEGRO), (porque(d), fR, NEGRO)]
        n = max(len(c[0]) for c in cols)
        for (lineas, font, color), (_, dx) in zip(cols, COLS):
            for i, s in enumerate(lineas):
                texto(x0 + dx, y + 9 + 10.6 * i, s, font, 8.6, color)
                nuevos.append(fitz.Rect(x0 + dx, y + 1 + 10.6 * i, x0 + dx + font.text_length(s, fontsize=8.6), y + 11 + 10.6 * i))
        y += 10.6 * n + 6
        sh.draw_rect(fitz.Rect(x0, y - 2.5, 2062, y - 1.75))
        sh.finish(fill=(0.81, 0.81, 0.81), color=None)
    y += 6
    notas = ["Fuerzas de la corrida del 30 nov (modelo R1.2), hoja de muros.",
             "En R1.3 ya van el K2 de 50 (eje 17, junto a J) y el K9 de 55",
             "(eje 16, junto a P): PA-14-1 queda de 0.50 m de tabique.",
             "PA-Y14.25-1 es el muro de 7.5 cm del clóset."]
    for s in notas:
        texto(x0, y + 9, s, fR, 9.0, NEGRO)
        nuevos.append(fitz.Rect(x0, y, x0 + fR.text_length(s, fontsize=9.0), y + 11))
        y += 13


def tabla_concreto():
    global y, sh
    n_l = sum(L_NUEVO.get(p, malos[p]["L"]) for p in NUEVOS)
    tit = f"Muros de concreto nuevos en PA: {len(NUEVOS)} (≈ {n_l:.0f} m)"
    texto(x0, y + 10.5, tit, fB, 10.5, NEGRO)
    nuevos.append(fitz.Rect(x0, y, x0 + fB.text_length(tit, fontsize=10.5), y + 13))
    y += 24
    sh = page.new_shape()
    ley = [("conc", "Muro de concreto nuevo, 15 cm, f'c 250 (pier de ETABS y largo)"),
           ("tab", "Sigue de tabique: va sobre una dala con columna"),
           ("amarillo", "Dala con la columna a la mitad (ya supuesta)")]
    for tipo, s_ in ley:
        if tipo == "conc":
            sh.draw_rect(fitz.Rect(x0 + 2, y + 1.5, x0 + 29, y + 10.5))
            sh.finish(color=AZUL, fill=FILL_C, width=1.2)
        elif tipo == "tab":
            B = fitz.Rect(x0 + 2, y - 1.5, x0 + 29, y + 12.5)
            sh.draw_rect(B, radius=(2.25 / B.width, 2.25 / B.height))
            sh.finish(color=GRIS_B, fill=(1, 1, 1), width=1.05)
        else:
            sh.draw_rect(fitz.Rect(x0 + 2, y - 1, x0 + 29, y + 13))
            sh.finish(fill=AMAR, color=None, fill_opacity=0.55)
            R = fitz.Rect(x0 + 8.5, y - 1.5, x0 + 22.5, y + 12.5)
            sh.draw_rect(R)
            sh.finish(color=AZUL, fill=(1, 1, 1), width=1.2, dashes="[2.2 1.6] 0")
            sh.draw_line(R.tl, R.br)
            sh.draw_line(R.tr, R.bl)
            sh.finish(color=AZUL, width=0.7, closePath=False)
        texto(x0 + 36, y + 9.5, s_, fR, 9.0, NEGRO)
        nuevos.append(fitz.Rect(x0 + 36, y, x0 + 36 + fR.text_length(s_, fontsize=9.0), y + 11))
        y += 19
    y += 8
    cols_x = [("Muro", 0), ("Dónde", 70), ("L m", 162), ("Hoy de tabique", 194), ("De concreto", 282)]
    for s_, dx in cols_x:
        texto(x0 + dx, y + 8.5, s_, fB, 8.25, GRIS_T)
        nuevos.append(fitz.Rect(x0 + dx, y, x0 + dx + fB.text_length(s_, fontsize=8.25), y + 10))
    y += 13
    sh.draw_rect(fitz.Rect(x0, y, 2062, y + 0.75))
    sh.finish(fill=(0.6, 0.6, 0.6), color=None)
    y += 5

    def renglon(pier, color, ultimo):
        global y
        d = malos[pier]
        hoy = [f"{100 * d['ratio']:.0f}% ✗"] if d["vr"] else ["V_R = 0 ✗", "(en tensión)"]
        if pier in SIGUEN:
            con = "debe pasar *"
        else:
            con = f"{100 * d['vu'] / vr_concreto(d):.0f}% ✓"
        lpz = L_NUEVO.get(pier, d["L"])
        cols = [([pier], fB, color), (list(DONDE[pier]), fR, NEGRO), ([f"{lpz:.2f}"], fR, NEGRO),
                (hoy, fR, NEGRO), ([con], fB if pier not in SIGUEN else fR, NEGRO)]
        n = max(len(c[0]) for c in cols)
        for (lineas, font, col), (_, dx) in zip(cols, cols_x):
            for i, s_ in enumerate(lineas):
                texto(x0 + dx, y + 9 + 10.6 * i, s_, font, 8.6, col)
                nuevos.append(fitz.Rect(x0 + dx, y + 1 + 10.6 * i, x0 + dx + font.text_length(s_, fontsize=8.6), y + 11 + 10.6 * i))
        y += 10.6 * n + 6
        if not ultimo:
            sh.draw_rect(fitz.Rect(x0, y - 2.5, 2062, y - 1.75))
            sh.finish(fill=(0.81, 0.81, 0.81), color=None)

    for k, pier in enumerate(NUEVOS):
        renglon(pier, AZ_TXT, k == len(NUEVOS) - 1)
    y += 8
    sub = "Siguen de tabique (sobre las dalas con columna)"
    texto(x0, y + 9, sub, fB, 9.0, NEGRO)
    nuevos.append(fitz.Rect(x0, y, x0 + fB.text_length(sub, fontsize=9.0), y + 11))
    y += 15
    sh.draw_rect(fitz.Rect(x0, y, 2062, y + 0.75))
    sh.finish(fill=(0.6, 0.6, 0.6), color=None)
    y += 5
    for k, pier in enumerate(SIGUEN):
        renglon(pier, GRIS_TT, k == len(SIGUEN) - 1)
    y += 8
    gmin = min(grav_pct[p] for p in SIGUEN)
    gmax = max(grav_pct[p] for p in SIGUEN)
    peor = max(NUEVOS, key=lambda p: malos[p]["vu"] / vr_concreto(malos[p]))
    rp = malos[peor]["vu"] / vr_concreto(malos[peor])
    notas = [f"* Hoy entre {gmin:.0f}% y {gmax:.0f}% de su V_u viene de la dala; con la columna eso se",
             "  cae. Confírmalo en la corrida.",
             f"De concreto: NTC-C 6.5.5.3.3 con el V_u de la corrida del 30 nov. El más justo es {peor}",
             f"({100 * rp:.0f}%). Al correrlo el V_u sube (el concreto es más rígido), pero aguanta",
             f"{1 / rp:.0f} veces o más lo de hoy.",
             "PA-14-1: los 0.50 m de tabique que quedan junto al K2 de 50 (R1.3).",
             "PA-Y14.25-1: si es el muro de 7.5 cm del clóset, mejor sácalo del modelo.",
             f"Pesan ≈ {n_l * 2.75 * 0.15 * (2.44 - 1.80):.0f} t más que de tabique (2.44 contra 1.80 t/m³ del modelo)."]
    for s_ in notas:
        texto(x0, y + 9, s_, fR, 9.0, NEGRO)
        nuevos.append(fitz.Rect(x0, y, x0 + fR.text_length(s_, fontsize=9.0), y + 11))
        y += 13


x0, y = 1648.0, 668.0
sh = page.new_shape()
if CONC:
    tabla_concreto()
else:
    tabla_no_pasan()
sh.commit()
assert y < 1675, y
assert max(R.x1 for R in nuevos) < 2070, max(R.x1 for R in nuevos)

# ---------------- revisión: nada encimado y flechas sin cruzarse
mal = []
for i, a in enumerate(nuevos):
    for b in nuevos[i + 1:]:
        if (a & b).width > 0.3 and (a & b).height > 0.3:
            mal.append(("nuevo-nuevo", a, b))
    for b in textos:
        if (a & b).width > 0.3 and (a & b).height > 0.3:
            mal.append(("nuevo-texto", a, b))
for i, (s1, t1, _) in enumerate(flechas):
    for s2, t2, _ in flechas[i + 1:]:
        if cruza(s1, t1, s2, t2):
            mal.append(("flecha-flecha", s1, s2))
    for R in textos + [c[0] for c in cajas]:
        L = ((t1[0] - s1[0]) ** 2 + (t1[1] - s1[1]) ** 2) ** 0.5
        p = (s1[0] + (t1[0] - s1[0]) / L * 0.5, s1[1] + (t1[1] - s1[1]) / L * 0.5)
        if seg_rect(p, t1, R):
            mal.append(("flecha-texto", s1, R))
print("etiquetas:", len(cajas), " encimados:", len(mal))
for x in mal:
    print("  ", x)

doc.subset_fonts()
doc.save(OUT, garbage=4, deflate=True)
if FOTO:
    pix = doc[0].get_pixmap(clip=fitz.Rect(840, 245, 2075, 1660), matrix=fitz.Matrix(1.5, 1.5))
    pix.save(FOTO)
    print("foto", pix.width, pix.height)
