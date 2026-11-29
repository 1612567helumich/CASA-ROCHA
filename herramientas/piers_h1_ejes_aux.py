"""Hoja 1 del PDF de piers: ejes propios donde hay muro y ningun eje cerca, con el mismo estilo
que los demas (mismos que agregar_ejes_auxiliares.py en el DXF):
  PB: L  vertical,   1.601 m a la izquierda de A (bano de afuera)
  PA: M  vertical,   1.999 m a la izquierda de A (tendido)
  PA: 16 horizontal, y = 207.631 (lavado y tendido)
  PA: 17 horizontal, y = 209.457 (banos)
Uso: python3 piers_h1_ejes_aux.py ENTRADA.pdf SALIDA.pdf
"""
import sys
import pymupdf as fitz

VERT = [("PB", 1.601, "L"), ("PA", 1.999, "M")]
HORI = [("PA", 207.631, "16"), ("PA", 209.457, "17")]
Y_EJE = {"8": 203.560, "12": 211.056}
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
nuevos = []  # (linea a, linea b, [centros de burbuja], radio, nombre, tamano)


def eje_de(letra, pl):
    """linea y burbujas del eje con esa letra o numero en esa planta."""
    w = [w for w in words if w[4] == letra and planta(w[0]) == pl]
    cx, cy = (w[0][0] + w[0][2]) / 2, (w[0][1] + w[0][3]) / 2
    b0 = min(burb, key=lambda b: ((b["rect"].x0 + b["rect"].x1) / 2 - cx) ** 2 + ((b["rect"].y0 + b["rect"].y1) / 2 - cy) ** 2)
    bc = ((b0["rect"].x0 + b0["rect"].x1) / 2, (b0["rect"].y0 + b0["rect"].y1) / 2)
    if letra.isalpha():
        e = min((e for e in ejes if e["rect"].width < 0.5), key=lambda e: abs(e["rect"].x0 - bc[0]))
        bs = [b for b in burb if abs((b["rect"].x0 + b["rect"].x1) / 2 - bc[0]) < 0.5]
    else:
        e = min((e for e in ejes if e["rect"].height < 0.5 and planta(e["rect"].x0 + 5) == pl), key=lambda e: abs(e["rect"].y0 - bc[1]))
        bs = [b for b in burb if abs((b["rect"].y0 + b["rect"].y1) / 2 - bc[1]) < 0.5 and planta((b["rect"].x0 + b["rect"].x1) / 2 + 5) == pl]
    assert len(bs) == 2, (letra, pl, len(bs))
    return e, bs


for pl, dist, nombre in VERT:
    ea, ba = eje_de("A", pl)
    ej, _ = eje_de("J", pl)
    k = (ej["rect"].x0 - ea["rect"].x0) / 8.85
    xn = ea["rect"].x0 - dist * k
    r = ea["rect"]
    cents = [(xn, (b["rect"].y0 + b["rect"].y1) / 2) for b in ba]
    nuevos.append(((xn, r.y0), (xn, r.y1), cents, ba[0]["rect"].width / 2, nombre, 7.6))
for pl, yn, nombre in HORI:
    e8, _ = eje_de("8", pl)
    e12, b12 = eje_de("12", pl)
    k = (e8["rect"].y0 - e12["rect"].y0) / (Y_EJE["12"] - Y_EJE["8"])
    yp = e12["rect"].y0 + (Y_EJE["12"] - yn) * k
    r = e12["rect"]
    cents = [((b["rect"].x0 + b["rect"].x1) / 2, yp) for b in b12]
    nuevos.append(((r.x0, yp), (r.x1, yp), cents, b12[0]["rect"].width / 2, nombre, 8.0))

sh = p.new_shape()
for a, b, cents, rad, nombre, size in nuevos:
    sh.draw_line(a, b)
    sh.finish(color=COL_EJE, width=0.6, dashes="[4.8 1.8 0.6 1.8] 0", lineCap=0)
for a, b, cents, rad, nombre, size in nuevos:
    for cx, cy in cents:
        sh.draw_circle((cx, cy), rad)
        sh.finish(color=COL_BURB, fill=(1, 1, 1), width=1.0)
sh.commit()
for a, b, cents, rad, nombre, size in nuevos:
    for cx, cy in cents:
        w = font.text_length(nombre, fontsize=size)
        p.insert_text((cx - w / 2, cy + 0.3645 * size), nombre, fontsize=size, fontname="djb", fontfile=FB, color=COL_TXT)
    print(f"eje {nombre}: de ({a[0]:.1f}, {a[1]:.1f}) a ({b[0]:.1f}, {b[1]:.1f})")
doc.save(dst, garbage=4, deflate=True)
