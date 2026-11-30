"""Hoja 1 del PDF de piers: ejes nuevos (L/M/16/17 antes de renombrar) y todos los ejes con los
nombres del barrido (tabla de renombrar_ejes.py).

1) Se borran del contenido todas las letras y numeros de los ejes (fuente Inter de la hoja).
2) Se dibujan los ejes propios (linea raya-punto y burbujas, mismo estilo):
     PB eje 1.601 m a la izquierda de A (bano de afuera), PA eje 1.999 m a la izquierda de A (tendido),
     PA ejes en y = 207.631 (lavado y tendido) y 209.457 (banos).
3) Se escriben todos los nombres nuevos (DejaVu Sans Bold) en sus burbujas.

Uso: python3 piers_h1_ejes.py ENTRADA.pdf TABLA.json SALIDA.pdf   (ENTRADA: salida de piers_h1_quitar_ejes.py)
"""
import io
import json
import sys
import pikepdf
import pymupdf as fitz

AUX_V = [("PB", 1.601, "L"), ("PA", 1.999, "M")]
AUX_H = [("PA", 207.631, "16"), ("PA", 209.457, "17")]
Y_EJE = {"8": 203.560, "12": 211.056}
COL_EJE = (0.3568627451, 0.4196078431, 0.5215686275)
COL_BURB = (0.12, 0.23, 0.41)
COL_TXT = (0.1215686275, 0.2274509804, 0.4078431373)
FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"


def planta(x):
    return "PB" if x < 448 else ("PA" if x < 890 else "AZ")


src, tabla_f, dst = sys.argv[1:4]
tabla = json.load(open(tabla_f))["plantas"]

# --- 0) burbujas y su nombre viejo
doc = fitz.open(src)
p = doc[0]
dr = p.get_drawings()
col = lambda d, k: tuple(round(v, 2) for v in (d.get(k) or ()))
ejes = [d for d in dr if col(d, "color") == (0.36, 0.42, 0.52)]
burb = [d for d in dr if col(d, "color") == (0.12, 0.23, 0.41)]
cen = lambda b: ((b["rect"].x0 + b["rect"].x1) / 2, (b["rect"].y0 + b["rect"].y1) / 2)
words = [w for w in p.get_text("words") if (w[4].isdigit() and len(w[4]) <= 2) or (len(w[4]) == 1 and w[4] in "ABCDEFGHJ")]
etiquetas = []  # (x, y, radio, planta, viejo)
for w in words:
    cx, cy = (w[0] + w[2]) / 2, (w[1] + w[3]) / 2
    b = min(burb, key=lambda b: (cen(b)[0] - cx) ** 2 + (cen(b)[1] - cy) ** 2)
    bx, by = cen(b)
    etiquetas.append((bx, by, b["rect"].width / 2, planta(bx), w[4]))
assert len(etiquetas) == len(burb), (len(etiquetas), len(burb))


def eje_de(letra, pl):
    e_ = [e for e in etiquetas if e[4] == letra and e[3] == pl]
    bx, by = e_[0][0], e_[0][1]
    if letra.isalpha():
        ln = min((e for e in ejes if e["rect"].width < 0.5), key=lambda e: abs(e["rect"].x0 - bx))
    else:
        ln = min((e for e in ejes if e["rect"].height < 0.5 and planta(e["rect"].x0 + 5) == pl), key=lambda e: abs(e["rect"].y0 - by))
    return ln, [(e[0], e[1]) for e in e_], e_[0][2]


nuevos = []  # (a, b, centros, radio, planta, viejo)
for pl, dist, viejo in AUX_V:
    ea, ba, rad = eje_de("A", pl)
    ej, _, _ = eje_de("J", pl)
    k = (ej["rect"].x0 - ea["rect"].x0) / 8.85
    xn = ea["rect"].x0 - dist * k
    nuevos.append(((xn, ea["rect"].y0), (xn, ea["rect"].y1), [(xn, c[1]) for c in ba], rad, pl, viejo))
for pl, yn, viejo in AUX_H:
    e8, _, _ = eje_de("8", pl)
    e12, b12, rad = eje_de("12", pl)
    k = (e8["rect"].y0 - e12["rect"].y0) / (Y_EJE["12"] - Y_EJE["8"])
    yp = e12["rect"].y0 + (Y_EJE["12"] - yn) * k
    nuevos.append(((e12["rect"].x0, yp), (e12["rect"].x1, yp), [(c[0], yp) for c in b12], rad, pl, viejo))
doc.close()

# --- 1) borrar las letras y numeros viejos (bloques q cm BT /F1 7.6|8 TJ ET Q)
pdf = pikepdf.open(src)
pg = pdf.pages[0]
ops = list(pikepdf.parse_content_stream(pg))
borrar = set()
pila = []
for i, o in enumerate(ops):
    op = str(o.operator)
    if op == "q":
        pila.append(i)
    elif op == "Q":
        ini = pila.pop()
        blk = ops[ini:i + 1]
        if any(str(x.operator) == "BT" for x in blk) and not any(str(x.operator) == "q" for x in blk[1:]):
            tf = [x.operands for x in blk if str(x.operator) == "Tf"]
            tj = [x.operands[0] for x in blk if str(x.operator) == "TJ"]
            if tf and tj and float(tf[0][1]) in (7.6, 8.0):
                txt = "".join(str(s) for s in tj[0] if isinstance(s, pikepdf.String))
                if (txt.isdigit() and len(txt) <= 2) or txt in list("ABCDEFGHJ"):
                    borrar |= set(range(ini, i + 1))
pg.Contents = pdf.make_stream(pikepdf.unparse_content_stream([o for i, o in enumerate(ops) if i not in borrar]))
buf = io.BytesIO()
pdf.save(buf)

# --- 2) y 3) ejes nuevos y nombres
doc = fitz.open("pdf", buf.getvalue())
p = doc[0]
font = fitz.Font(fontfile=FB)
sh = p.new_shape()
for a, b, cents, rad, pl, viejo in nuevos:
    sh.draw_line(a, b)
    sh.finish(color=COL_EJE, width=0.6, dashes="[4.8 1.8 0.6 1.8] 0", lineCap=0, closePath=False)
for a, b, cents, rad, pl, viejo in nuevos:
    for cx, cy in cents:
        sh.draw_circle((cx, cy), rad)
        sh.finish(color=COL_BURB, fill=(1, 1, 1), width=1.0)
sh.commit()
todas = etiquetas + [(cx, cy, rad, pl, viejo) for a, b, cents, rad, pl, viejo in nuevos for cx, cy in cents]
for cx, cy, rad, pl, viejo in todas:
    nuevo = tabla[pl][viejo]
    size = 8.0 if nuevo.isdigit() else 7.6
    w = font.text_length(nuevo, fontsize=size)
    p.insert_text((cx - w / 2, cy + 0.3645 * size), nuevo, fontsize=size, fontname="djb", fontfile=FB, color=COL_TXT)
doc.save(dst, garbage=4, deflate=True)
print(f"letras borradas: {sum(1 for _ in borrar) and len([1 for e in etiquetas])}, ejes nuevos: {len(nuevos)}, nombres escritos: {len(todas)}")
