"""Hoja 1 del PDF de piers (PB, PA y azotea arquitectonicas): quita los ejes sin muro.

Se borran del contenido de la pagina solo los bloques q...Q de: la linea del eje (raya-punto azul gris),
sus dos burbujas (circulo azul marino) y sus dos letras o numeros. Lo demas no se toca.

Uso: python3 piers_h1_quitar_ejes.py ENTRADA.pdf SALIDA.pdf
"""
import sys
import pikepdf

QUITAR = {  # de ejes_con_muro.py sobre el DXF de Diego (iguales en la version del 16 nov)
    "PB": set("C D F 1 2 3 7 9 10 13".split()),
    "PA": set("B E H 1 2 4 9 10 11 13 15".split()),
    "AZ": set("B C E F H 1 4 5 7 9 10 11 12 13 15".split()),
}
COL_EJE = (0.357, 0.420, 0.522)
COL_BURB = (0.12, 0.23, 0.41)


def planta(x):
    return "PB" if x < 448 else ("PA" if x < 890 else "AZ")


def cerca(a, b, tol=0.02):
    return all(abs(float(x) - y) < tol for x, y in zip(a, b))


src, dst = sys.argv[1], sys.argv[2]
pdf = pikepdf.open(src)
page = pdf.pages[0]
ops = list(pikepdf.parse_content_stream(page))

# bloques q...Q sin q adentro
pila, bloques = [], []
for i, o in enumerate(ops):
    op = str(o.operator)
    if op == "q":
        pila.append([i, False])
    elif op == "Q":
        ini, anidado = pila.pop()
        if not anidado:
            bloques.append((ini, i))
        if pila:
            pila[-1][1] = True

ejes, burbujas, letras = [], [], []
for ini, fin in bloques:
    blk = ops[ini:fin + 1]
    opn = [str(o.operator) for o in blk]
    rg = [o.operands for o in blk if str(o.operator) == "RG"]
    if "d" in opn and rg and cerca(rg[0], COL_EJE):
        pts = [tuple(float(v) for v in o.operands) for o in blk if str(o.operator) in ("m", "l")]
        ejes.append((ini, fin, pts))
    elif "B" in opn and rg and cerca(rg[0], COL_BURB, 0.01):
        pts = [float(v) for o in blk if str(o.operator) in ("m", "c") for v in o.operands]
        xs, ys = pts[0::2], pts[1::2]
        burbujas.append((ini, fin, ((min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2), (max(xs) - min(xs)) / 2))
    elif "BT" in opn:
        cm = [o.operands for o in blk if str(o.operator) == "cm"]
        tj = [o.operands[0] for o in blk if str(o.operator) == "TJ"]
        tf = [o.operands for o in blk if str(o.operator) == "Tf"]
        if cm and tj and tf and float(tf[0][1]) in (7.6, 8.0):
            txt = "".join(str(x) for x in tj[0] if isinstance(x, pikepdf.String))
            letras.append((ini, fin, txt, (float(cm[0][4]), float(cm[0][5]))))

print(f"ejes {len(ejes)}, burbujas {len(burbujas)}, letras {len(letras)}")
borrar = set()
cuenta = {p: [] for p in QUITAR}
for ini, fin, txt, (x, y) in letras:
    # burbuja que contiene la letra
    b = min(burbujas, key=lambda bb: (bb[2][0] - (x + 2.5)) ** 2 + (bb[2][1] - (y + 3)) ** 2)
    (cx, cy), r = b[2], b[3]
    assert abs(cx - (x + 2.5)) < r + 4 and abs(cy - (y + 3)) < r + 4, (txt, x, y, b)
    p = planta(cx)
    if txt not in QUITAR[p]:
        continue
    borrar |= set(range(ini, fin + 1)) | set(range(b[0], b[1] + 1))
    vertical = txt.isalpha()
    for e0, e1, pts in ejes:
        (x0, y0), (x1, y1) = pts[0], pts[-1]
        if vertical and abs(x0 - x1) < 0.01 and abs(x0 - cx) < 0.6 and planta(x0) == p:
            borrar |= set(range(e0, e1 + 1)); cuenta[p].append(txt)
        if not vertical and abs(y0 - y1) < 0.01 and abs(y0 - cy) < 0.6 and planta((x0 + x1) / 2) == p:
            borrar |= set(range(e0, e1 + 1)); cuenta[p].append(txt)

nuevo = [o for i, o in enumerate(ops) if i not in borrar]
page.Contents = pdf.make_stream(pikepdf.unparse_content_stream(nuevo))
pdf.save(dst)
for p, v in cuenta.items():
    print(p, "ejes quitados:", " ".join(sorted(set(v), key=lambda s: (s.isdigit(), int(s) if s.isdigit() else s))))
lineas = sum(1 for e0, e1, _ in ejes if e0 in borrar)
burb = sum(1 for b in burbujas if b[0] in borrar)
let = sum(1 for l in letras if l[0] in borrar)
print(f"se borran {lineas} lineas, {burb} burbujas y {let} letras")
