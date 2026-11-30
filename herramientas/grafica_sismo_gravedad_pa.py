"""Gráfica: de qué está hecho el cortante de los 20 muros de PA que no pasan (sismo contra carga vertical).

De PIER_FORCES (combinaciones de sismo Comb4.x, Max y Min): parte de carga vertical = (Max + Min)/2 y
parte del sismo = (Max − Min)/2, en el renglón que da el V_u de la hoja MUROS. Todo en % de V_R de MUROS.
Si en MUROS V_R = 0 (con sismo quedan en tensión, NTC-M 6.5.2.3), aquí se usa V_mR con P = 0:
F_R·0.5·v'm·A_T·f (6.5.2.1), con el A_T y el f de la hoja. La tensión «la pone el sismo» si con pura carga
vertical ese extremo del muro sí está comprimido (más de 0.3 t).

Uso: python3 grafica_sismo_gravedad_pa.py MUROS.xlsx SALIDA.png [SALIDA.pdf]
"""
import sys
from collections import defaultdict
import openpyxl
import pymupdf as fitz

XLSX, PNG = sys.argv[1:3]
PDF = sys.argv[3] if len(sys.argv) > 3 else None
FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
FR = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
fB, fR = fitz.Font(fontfile=FB), fitz.Font(fontfile=FR)
hexc = lambda h: tuple(int(h[i:i + 2], 16) / 255 for i in (1, 3, 5))
SISMO, GRAV = hexc("#257de0"), hexc("#f47230")          # categórico 1 y 2 (validados, modo claro)
TXT, TXT2, GRID = hexc("#191919"), hexc("#666666"), hexc("#e6e6e6")

ORDEN = ["PA-3-1", "PA-3-2", "PA-5-1", "PA-7-1", "PA-8-1", "PA-8-2", "PA-Y14.02-1", "PA-Y14.25-1",
         "PA-Y15.85-1", "PA-12-1", "PA-12-2", "PA-14-1", "PA-14-2", "PA-14-2B", "PA-X3.03-1", "PA-C-1",
         "PA-X4.33-1", "PA-X4.33-2", "PA-F-1", "PA-G-1"]
EJE = {"PA-3-1": "eje 9", "PA-3-2": "eje 9", "PA-5-1": "eje 10", "PA-7-1": "eje 12", "PA-8-1": "eje 13",
       "PA-8-2": "eje 13", "PA-Y14.02-1": "eje 14", "PA-Y14.25-1": "arriba del 14", "PA-Y15.85-1": "eje 15",
       "PA-12-1": "eje 16", "PA-12-2": "eje 16", "PA-14-1": "eje 17", "PA-14-2": "eje 17", "PA-14-2B": "eje 17",
       "PA-X3.03-1": "eje L", "PA-C-1": "eje M", "PA-X4.33-1": "eje N", "PA-X4.33-2": "eje N",
       "PA-F-1": "eje P", "PA-G-1": "eje Q"}

wb = openpyxl.load_workbook(XLSX, data_only=True)
ex = {}
for r in wb["MUROS"].iter_rows(min_row=6, values_only=True):
    if r[1] and r[2] == "N+6.00":
        ex[r[1]] = dict(vu=r[62], vr=r[131] or 0.0, AT=r[82], f=r[102], estado=str(r[152]))
assert sorted(p for p, e in ex.items() if e["estado"].startswith("NO CUMPLE")) == sorted(ORDEN)
vm, FR_V = 2.0, 0.7  # v'm = 2.00 kg/cm² (hoja RESUMEN) y F_R = 0.7 (NTC-M 4.1.6.4)
assert any("v'm | 2.00 kg/cm²" in " | ".join(str(c) for c in r if c is not None)
           for r in wb["RESUMEN"].iter_rows(values_only=True)), "v'm"
pf = defaultdict(dict)
for r in wb["PIER_FORCES"].iter_rows(min_row=9, values_only=True):
    st, pier, case, _, step, loc, P, V2 = r[1:9]
    if st == "N+6.00":
        pf[pier][(case, step, loc)] = (P, V2)

filas = []
for pier in ORDEN:
    e, g = ex[pier], pf[pier]
    best = tmax = None  # tmax: donde queda más en tensión (+ = tensión en ETABS) y su parte de carga vertical
    for (case, step, loc), (pmax, vmax) in g.items():
        if step != "Max":
            continue
        pmin, vmin = g[(case, "Min", loc)]
        vg, vs = abs((vmax + vmin) / 2), abs((vmax - vmin) / 2)
        if best is None or vg + vs > best[0] + best[1]:
            best = (vg, vs)
        if tmax is None or pmax > tmax[0]:
            tmax = (pmax, (pmax + pmin) / 2)
    vg, vs = best
    assert abs(vg + vs - e["vu"]) < 0.01, (pier, vg + vs, e["vu"])
    tension = e["vr"] == 0
    den = e["vr"] if not tension else FR_V * 0.5 * vm * e["AT"] * e["f"] / 1000
    filas.append(dict(pier=pier, g=100 * vg / den, s=100 * vs / den, t=100 * e["vu"] / den, tension=tension,
                      gpct=100 * vg / e["vu"], t_sismo=tension and tmax[1] < -0.3))

# ---------------- dibujo
W, X0, ESC = 900.0, 178.0, 1.85          # 1 % = 1.85 pt; 300 % en x = 733
ROW, BAR, Y0 = 25.0, 13.0, 128.0
H = Y0 + ROW * len(filas) + 128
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
texto(24, 34, "Muros de PA que no pasan: los tumba la carga vertical, no el sismo", fB, 16, TXT)
texto(24, 54, "Cortante de diseño V_u de cada muro, en % de lo que aguanta (V_R). Corrida de ETABS del 30 nov (modelo R1.2).",
      fR, 9.5, TXT2)
sh = page.new_shape()
ly, lx = 74, 24
for c, s in ((SISMO, "Parte del sismo"), (GRAV, "Parte de carga vertical (muro sobre dala)")):
    sh.draw_rect(fitz.Rect(lx, ly, lx + 12, ly + 10))
    sh.finish(fill=c, color=None)
    texto(lx + 17, ly + 8.6, s, fR, 9.5, TXT)
    lx += 17 + fR.text_length(s, fontsize=9.5) + 22
sh.draw_line((lx, ly + 5), (lx + 14, ly + 5))
sh.finish(color=TXT, width=1.2, closePath=False)
texto(lx + 19, ly + 8.6, "Lo que aguanta el muro (V_R = 100%)", fR, 9.5, TXT)
sh.commit()

sh = page.new_shape()
ytop, ybot = Y0 - 10, Y0 + ROW * len(filas) - 4
for pct in range(0, 301, 50):
    if pct != 100:
        sh.draw_line((X(pct), ytop), (X(pct), ybot))
        sh.finish(color=GRID, width=0.75, closePath=False)
sh.commit()
for pct in range(0, 301, 50):
    s = f"{pct}%"
    texto(X(pct) - fR.text_length(s, fontsize=8.5) / 2, ybot + 13, s, fR, 8.5, TXT2)

# barras: azul desde la base, 2 pt de hueco, naranja con punta redondeada de 2 pt
sh = page.new_shape()
for i, f in enumerate(filas):
    yc = Y0 + ROW * i + ROW / 2 - 4
    y0, y1 = yc - BAR / 2, yc + BAR / 2
    xs = X(f["s"])
    sh.draw_rect(fitz.Rect(X0, y0, xs, y1))
    sh.finish(fill=SISMO, color=None)
    xg0, xg1 = xs + 2, X(f["t"])
    if xg1 - xg0 > 4:
        r = 2.0
        sh.draw_polyline([(xg0, y0), (xg1 - r, y0)])
        sh.draw_curve((xg1 - r, y0), (xg1, y0), (xg1, y0 + r))
        sh.draw_line((xg1, y0 + r), (xg1, y1 - r))
        sh.draw_curve((xg1, y1 - r), (xg1, y1), (xg1 - r, y1))
        sh.draw_line((xg1 - r, y1), (xg0, y1))
        sh.draw_line((xg0, y1), (xg0, y0))
        sh.finish(fill=GRAV, color=None, closePath=True)
sh.commit()
sh = page.new_shape()
sh.draw_line((X(100), ytop - 4), (X(100), ybot))
sh.finish(color=TXT, width=1.2, closePath=False)
sh.commit()
texto(X(100) + 4, ytop + 1, "V_R", fB, 8.5, TXT)

for i, f in enumerate(filas):
    yc = Y0 + ROW * i + ROW / 2 - 4
    nombre = f["pier"] + ("*" if f["tension"] else "")
    texto(24, yc + 3.4, nombre, fB, 9.5, TXT)
    texto(24 + fB.text_length(nombre, fontsize=9.5) + 5, yc + 3.4, EJE[f["pier"]], fR, 8.5, TXT2)
    s1 = f"{f['t']:.0f}%"
    s2 = f"  sismo {f['s']:.0f}% " + ("· en tensión" if f["t_sismo"] else "✓")
    xt = X(f["t"]) + 6 if f["t"] >= 100 else X(100) + 6  # sin cruzar la línea del 100 %
    texto(xt, yc + 3.4, s1, fB, 9, TXT)
    texto(xt + fB.text_length(s1, fontsize=9), yc + 3.4, s2, fR, 8.5, TXT2)
    assert xt + fB.text_length(s1, fontsize=9) + fR.text_length(s2, fontsize=8.5) < W - 8, f["pier"]

yn = ybot + 34
n_grav = sum(f["gpct"] >= 50 for f in filas)
n_t, n_tg = sum(f["tension"] for f in filas), sum(f["tension"] and not f["t_sismo"] for f in filas)
ts = [f["pier"] for f in filas if f["t_sismo"]]
t_sis_txt = f"En {', '.join(ts)} la pone el sismo: lleva malla (6.5.1.3) o concreto." if ts else ""
assert max(f["s"] for f in filas) < 100
notas = [
    f"En {n_grav} de los 20, la mitad o más del V_u es carga vertical: el muro está sobre una dala que se flexiona y ETABS lo hace",
    "trabajar como viga (NTC-M 4.1.18.1, comentario: eso no lo representa bien un análisis lineal). Con puro sismo, ninguno pasa del 100%.",
    f"* En tu hoja V_R = 0 porque con sismo quedan en tensión (6.5.2.3); aquí se usa V_mR con P = 0 (6.5.2.1). En {n_tg} de esos {n_t} la",
    "  tensión ya sale de la carga vertical (el muro queda colgado de la losa o jalado por la dala). " + t_sis_txt,
]
for k, s in enumerate(notas):
    texto(24, yn + 13 * k, s, fR, 8.6, TXT if k < 2 else TXT2)
    assert 24 + fR.text_length(s, fontsize=8.6) < W - 10, s

print("filas:", len(filas))
for f in filas:
    print(f"  {f['pier']:12s} total {f['t']:4.0f}%  sismo {f['s']:3.0f}%  grav {f['g']:4.0f}%  grav/Vu {f['gpct']:3.0f}%  {'*' if f['tension'] else ''}")
print("sismo máx:", max(f["s"] for f in filas), " con grav/Vu ≥ 50%:", n_grav)
doc.subset_fonts()
if PDF:
    doc.save(PDF, garbage=4, deflate=True)
pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
pix.save(PNG)
print("png", pix.width, pix.height)
