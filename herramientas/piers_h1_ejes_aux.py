"""Hoja 1 del PDF de piers: agrega los ejes auxiliares A' (PB, 1.601 m a la izquierda de A)
y A'' (PA, 1.999 m a la izquierda de A), con el mismo estilo que los demas ejes.

Uso: python3 piers_h1_ejes_aux.py ENTRADA.pdf SALIDA.pdf
"""
import sys
import pymupdf as fitz

AUX = [("PB", 1.601, "A'"), ("PA", 1.999, "A''")]
COL_EJE = (0.3568627451, 0.4196078431, 0.5215686275)
COL_BURB = (0.12, 0.23, 0.41)
COL_TXT = (0.1215686275, 0.2274509804, 0.4078431373)
FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"


def planta(x):
    return "PB" if x < 448 else ("PA" if x < 890 else "AZ")


src, dst = sys.argv[1], sys.argv[2]
doc = fitz.open(src)
p = doc[0]
dr = p.get_drawings()
col = lambda d, k: tuple(round(v, 2) for v in (d.get(k) or ()))
ejes = [d for d in dr if col(d, "color") == (0.36, 0.42, 0.52)]
burb = [d for d in dr if col(d, "color") == (0.12, 0.23, 0.41)]
words = p.get_text("words")
font = fitz.Font(fontfile=FB)
sh = p.new_shape()
for pl, dist, nombre in AUX:
    def x_eje(letra):
        w = [w for w in words if w[4] == letra and planta(w[0]) == pl]
        cx = (w[0][0] + w[0][2]) / 2
        e = min((e for e in ejes if e["rect"].width < 0.5), key=lambda e: abs(e["rect"].x0 - cx))
        return e["rect"].x0, e
    xa, ea = x_eje("A")
    xj, _ = x_eje("J")
    k = (xj - xa) / 8.85
    xn = xa - dist * k
    r = ea["rect"]
    sh.draw_line((xn, r.y0), (xn, r.y1))
    sh.finish(color=COL_EJE, width=0.6, dashes="[4.8 1.8 0.6 1.8] 0", lineCap=0)
    ba = [b for b in burb if abs((b["rect"].x0 + b["rect"].x1) / 2 - xa) < 0.5]
    assert len(ba) == 2, len(ba)
    for b in ba:
        cy = (b["rect"].y0 + b["rect"].y1) / 2
        rad = b["rect"].width / 2
        R = fitz.Rect(xn - rad, cy - rad, xn + rad, cy + rad)
        otros = [d for d in dr if d["rect"].intersects(R) and d not in ejes]
        print(f"{pl} {nombre}: x = {xn:.1f} pt, burbuja en y = {cy:.1f}, cosas debajo: {len(otros)}")
        sh.draw_circle((xn, cy), rad)
        sh.finish(color=COL_BURB, fill=(1, 1, 1), width=1.0)
        b["_pos"] = (xn, cy)
    p_pos = [(xn, (b["rect"].y0 + b["rect"].y1) / 2) for b in ba]
    AUX_POS = p_pos
    sh.commit()
    sh = p.new_shape()
    for cx, cy in p_pos:
        w = font.text_length(nombre, fontsize=7.6)
        p.insert_text((cx - w / 2, cy + 0.3645 * 7.6), nombre, fontsize=7.6, fontname="djb", fontfile=FB, color=COL_TXT)
sh.commit()
doc.save(dst, garbage=4, deflate=True)
