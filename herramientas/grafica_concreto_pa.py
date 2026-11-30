"""Gráfica: los 20 muros de PA que no pasan, con tabique (hoy) y si fueran muros de concreto.

Tabique: V_u / V_R de la hoja MUROS (corrida del 30 nov). Concreto: el mismo V_u contra
V_R = F_R·(α_c·√f'c + p_t·f_yt)·A_cv (NTC-Concreto 6.5.5.3.3), muro de 15 cm, f'c 250, f_yt 4200, p_t 0.003,
F_R 0.75 (los mismos datos de la hoja MACHONES_CONCRETO); α_c = 0.80 si H/L ≤ 1.5 y 0.53 si H/L ≥ 2,
con tensión α_c = 0.53·(1 + P_u/35A_g) (6.5.5.3.4). Revisa también V_u ≤ 2·√f'c·A_cv (6.5.5.3.2).

Uso: python3 grafica_concreto_pa.py MUROS.xlsx SALIDA.png
"""
import math
import sys
import openpyxl
import pymupdf as fitz

XLSX, PNG = sys.argv[1:3]
FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
FR = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
fB, fR = fitz.Font(fontfile=FB), fitz.Font(fontfile=FR)
hexc = lambda h: tuple(int(h[i:i + 2], 16) / 255 for i in (1, 3, 5))
CONC, TAB = hexc("#257de0"), hexc("#f47230")
TXT, TXT2, GRID = hexc("#191919"), hexc("#666666"), hexc("#e6e6e6")
ORDEN = ["PA-3-1", "PA-3-2", "PA-5-1", "PA-7-1", "PA-8-1", "PA-8-2", "PA-Y14.02-1", "PA-Y14.25-1",
         "PA-Y15.85-1", "PA-12-1", "PA-12-2", "PA-14-1", "PA-14-2", "PA-14-2B", "PA-X3.03-1", "PA-C-1",
         "PA-X4.33-1", "PA-X4.33-2", "PA-F-1", "PA-G-1"]
EJE = {"PA-3-1": "eje 9", "PA-3-2": "eje 9", "PA-5-1": "eje 10", "PA-7-1": "eje 12", "PA-8-1": "eje 13",
       "PA-8-2": "eje 13", "PA-Y14.02-1": "eje 14", "PA-Y14.25-1": "arriba del 14", "PA-Y15.85-1": "eje 15",
       "PA-12-1": "eje 16", "PA-12-2": "eje 16", "PA-14-1": "eje 17", "PA-14-2": "eje 17", "PA-14-2B": "eje 17",
       "PA-X3.03-1": "eje L", "PA-C-1": "eje M", "PA-X4.33-1": "eje N", "PA-X4.33-2": "eje N",
       "PA-F-1": "eje P", "PA-G-1": "eje Q"}
FC, FYT, PT, FRV, T = 250.0, 4200.0, 0.003, 0.75, 15.0

wb = openpyxl.load_workbook(XLSX, data_only=True)
ex = {}
for r in wb["MUROS"].iter_rows(min_row=6, values_only=True):
    if r[1] and r[2] == "N+6.00":
        ex[r[1]] = dict(L=r[5], H=r[70], vu=r[62], vr=r[131] or 0.0, pumin=r[65], estado=str(r[152]))
assert sorted(p for p, e in ex.items() if e["estado"].startswith("NO CUMPLE")) == sorted(ORDEN)
filas = []
for p in ORDEN:
    e = ex[p]
    acv = T * e["L"] * 100
    hl = e["H"] / e["L"]
    ac = 0.80 if hl <= 1.5 else 0.53 if hl >= 2.0 else 0.80 - 0.27 * (hl - 1.5) / 0.5
    if e["pumin"] < 0:  # tensión neta (P_u en t, negativa)
        ac = max(0.0, min(ac, 0.53 * (1 + e["pumin"] * 1000 / (35 * acv))))
    vr_c = FRV * (ac * math.sqrt(FC) + PT * FYT) * acv / 1000
    assert e["vu"] <= 2 * math.sqrt(FC) * acv / 1000
    filas.append(dict(p=p, tab=100 * e["vu"] / e["vr"] if e["vr"] else None, con=100 * e["vu"] / vr_c, vu=e["vu"], vrc=vr_c))

W, X0, ESC = 860.0, 178.0, 1.75
ROW, BAR, Y0 = 27.0, 8.0, 124.0
H = Y0 + ROW * len(filas) + 96
doc = fitz.open()
page = doc.new_page(width=W, height=H)
sh = page.new_shape()
sh.draw_rect(page.rect)
sh.finish(fill=(1, 1, 1), color=None)
sh.commit()


def texto(x, y, s, font, size, color):
    page.insert_text((x, y), s, fontsize=size, fontname="gb" if font is fB else "gr",
                     fontfile=FB if font is fB else FR, color=color)


X = lambda pct: X0 + pct * ESC
peor = max(filas, key=lambda f: f["con"])
texto(24, 34, "Muros de PA que no pasan: si son de concreto, pasan los 20", fB, 16, TXT)
texto(24, 54, "V_u de la corrida del 30 nov contra lo que aguanta el muro (V_R). Concreto: 15 cm, f'c 250, NTC-Concreto 6.5.5.3.3.",
      fR, 9.5, TXT2)
sh = page.new_shape()
ly, lx = 72, 24
for c, s in ((TAB, "Con tabique (hoy)"), (CONC, "Si es de concreto")):
    sh.draw_rect(fitz.Rect(lx, ly, lx + 12, ly + 10))
    sh.finish(fill=c, color=None)
    texto(lx + 17, ly + 8.6, s, fR, 9.5, TXT)
    lx += 17 + fR.text_length(s, fontsize=9.5) + 22
sh.draw_line((lx, ly + 5), (lx + 14, ly + 5))
sh.finish(color=TXT, width=1.2, closePath=False)
texto(lx + 19, ly + 8.6, "Lo que aguanta el muro (V_R = 100%)", fR, 9.5, TXT)
ytop, ybot = Y0 - 10, Y0 + ROW * len(filas) - 4
for pct in range(0, 301, 50):
    if pct != 100:
        sh.draw_line((X(pct), ytop), (X(pct), ybot))
        sh.finish(color=GRID, width=0.75, closePath=False)
sh.commit()
for pct in range(0, 301, 50):
    s = f"{pct}%"
    texto(X(pct) - fR.text_length(s, fontsize=8.5) / 2, ybot + 13, s, fR, 8.5, TXT2)


def barra(x1, y0, y1, color):
    r = 2.0
    s = page.new_shape()
    if x1 - X0 <= 2 * r:
        s.draw_rect(fitz.Rect(X0, y0, x1, y1))
    else:
        s.draw_polyline([(X0, y0), (x1 - r, y0)])
        s.draw_curve((x1 - r, y0), (x1, y0), (x1, y0 + r))
        s.draw_line((x1, y0 + r), (x1, y1 - r))
        s.draw_curve((x1, y1 - r), (x1, y1), (x1 - r, y1))
        s.draw_line((x1 - r, y1), (X0, y1))
        s.draw_line((X0, y1), (X0, y0))
    s.finish(fill=color, color=None, closePath=True)
    s.commit()


xl100 = X(100) + 6
for i, f in enumerate(filas):
    yc = Y0 + ROW * i + ROW / 2 - 4
    yt0, yt1 = yc - BAR - 1, yc - 1          # tabique arriba, concreto abajo, 2 pt de hueco
    yc0, yc1 = yc + 1, yc + 1 + BAR
    texto(24, yc + 3.4, f["p"], fB, 9.5, TXT)
    texto(24 + fB.text_length(f["p"], fontsize=9.5) + 5, yc + 3.4, EJE[f["p"]], fR, 8.5, TXT2)
    if f["tab"] is not None:
        barra(X(min(f["tab"], 300)), yt0, yt1, TAB)
        s = f"{f['tab']:.0f}% ✗"
        xs = X(f["tab"]) + 5 if f["tab"] >= 100 else xl100
    else:
        s, xs = "V_R = 0 (en tensión) ✗", xl100
    texto(xs, yt1 - 0.6, s, fR, 8, TXT2)
    barra(X(f["con"]), yc0, yc1, CONC)
    s = f"{f['con']:.0f}% ✓"
    texto(X(f["con"]) + 5, yc1 - 0.6, s, fB, 8, TXT)
    assert X(f["con"]) + 5 + fB.text_length(s, fontsize=8) < X(100) - 3, f["p"]  # no cruza la línea del 100 %
sh = page.new_shape()
sh.draw_line((X(100), ytop - 4), (X(100), ybot))
sh.finish(color=TXT, width=1.2, closePath=False)
sh.commit()
texto(X(100) + 4, ytop + 1, "V_R", fB, 8.5, TXT)
yn = ybot + 34
notas = [f"El más justo con concreto es {peor['p']}: {peor['vu']:.2f} t contra {peor['vrc']:.1f} t ({peor['con']:.0f}%). Al correrlo con concreto el V_u sube",
         "(el concreto es mucho más rígido que el tabique y jala más), pero aguanta 5 veces o más lo de hoy."]
for k, s in enumerate(notas):
    texto(24, yn + 13 * k, s, fR, 8.6, TXT)
    assert 24 + fR.text_length(s, fontsize=8.6) < W - 10, s
pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
pix.save(PNG)
for f in filas:
    print(f"{f['p']:12s} tabique {('%.0f%%' % f['tab']) if f['tab'] is not None else 'V_R=0':>6s}  concreto {f['con']:4.1f}%  V_R conc {f['vrc']:.1f} t")
print("png", pix.width, pix.height)
