"""Que ejes llevan muro en cada planta del DXF (PB, PA, azotea).

Un eje lleva muro si:
  - hay un muro de la capa 001_Muros a lo largo del eje: alguna cara del muro paralela al eje y a
    entre DMIN y TOL de el (muro de 15 centrado: cara a 0.075), en un tramo de al menos LMIN; o
  - hay un muro corrido fuera del eje pero pegado a el (su centro a no mas de CERCA): en PA los
    muros a 10 cm de B, D y G. Los muros mas lejos de cualquier eje llevan eje propio
    (agregar_ejes_auxiliares.py): L, M, 16 y 17.
Una linea sola sobre el eje (borde de losa, lindero, linea punteada) no es muro.
Se mide el largo de muro sobre cada eje. Uso: python3 ejes_con_muro.py PLANO.dxf
"""
import sys
import ezdxf

LMIN = 0.30   # m de muro sobre el eje para contarlo
TOL = 0.08    # m: cara del muro a no mas de TOL del eje (muro de 15 centrado: 0.075)
DMIN = 0.03   # m: lineas mas cerca del eje son ejes de muro o bordes, no caras
CERCA = 0.12  # m: muro corrido que todavia es de este eje (a 10 cm si; a 17 cm ya lleva eje propio)

PLANTAS = {"PB": (29.26, 43.46), "PA": (46.237, 60.437), "AZ": (62.649, 76.849)}
Y0, Y1 = 190.935, 222.656


def segmentos(doc):
    out = []
    for e in doc.modelspace().query('LINE LWPOLYLINE[layer=="001_Muros"]'):
        if e.dxf.layer != "001_Muros":
            continue
        if e.dxftype() == "LINE":
            pts = [(e.dxf.start.x, e.dxf.start.y), (e.dxf.end.x, e.dxf.end.y)]
        else:
            pts = [(p[0], p[1]) for p in e.get_points()]
            if e.closed:
                pts.append(pts[0])
        out += [(pts[i], pts[i + 1]) for i in range(len(pts) - 1)]
    return out


def union(iv):
    iv = sorted(iv)
    res = []
    for a, b in iv:
        if res and a <= res[-1][1] + 1e-6:
            res[-1][1] = max(res[-1][1], b)
        else:
            res.append([a, b])
    return res


def inter(A, B):
    out = []
    for a0, a1 in A:
        for b0, b1 in B:
            lo, hi = max(a0, b0), min(a1, b1)
            if hi > lo:
                out.append([lo, hi])
    return union(out)


def largo(iv):
    return sum(b - a for a, b in iv)


def ejes(doc):
    """{planta: {'V': {letra: x}, 'H': {num: y}}} a partir de las lineas y burbujas EJE."""
    msp = doc.modelspace()
    burb = [(e.attribs[0].dxf.text, e.dxf.insert.x, e.dxf.insert.y) for e in msp.query('INSERT[name=="EJE"]')]
    res = {p: {"V": {}, "H": {}} for p in PLANTAS}
    for e in msp.query('LINE[layer=="002_EjesVerticales"]'):
        s, t = e.dxf.start, e.dxf.end
        for p, (xa, xb) in PLANTAS.items():
            if abs(s.x - t.x) < 1e-3 and xa <= s.x <= xb and min(s.y, t.y) < Y0 + 1 and max(s.y, t.y) > Y1 - 1:
                b = min((bb for bb in burb if bb[0].isalpha() and xa <= bb[1] <= xb),
                        key=lambda bb: abs(bb[1] - s.x))
                res[p]["V"][b[0]] = (s.x, e.dxf.handle)
            if abs(s.y - t.y) < 1e-3 and xa - 1 <= min(s.x, t.x) and max(s.x, t.x) <= xb + 1 and Y0 <= s.y <= Y1:
                b = min((bb for bb in burb if bb[0].isdigit() and xa - 2 <= bb[1] <= xb + 2),
                        key=lambda bb: abs(bb[2] - s.y))
                res[p]["H"][b[0]] = (s.y, e.dxf.handle)
    return res


def muro_en_eje(segs, ori, c, lo, hi):
    """largo de muro sobre el eje (ori 'V' en x=c, 'H' en y=c) dentro de [lo, hi]."""
    lados = {-1: [], 0: [], 1: []}
    for (x0, y0), (x1, y1) in segs:
        if ori == "V" and abs(x0 - x1) < 1e-4:
            d, a, b = x0 - c, min(y0, y1), max(y0, y1)
        elif ori == "H" and abs(y0 - y1) < 1e-4:
            d, a, b = y0 - c, min(x0, x1), max(x0, x1)
        else:
            continue
        if abs(d) > TOL or abs(d) < DMIN or b < lo or a > hi:
            continue
        lados[0 if abs(d) < 0.01 else (1 if d > 0 else -1)].append([max(a, lo), min(b, hi)])
    tramos = [t for t in union(lados[-1] + lados[0] + lados[1]) if t[1] - t[0] >= LMIN]
    return largo(tramos), tramos


def muros_cerca(segs, ori, c, lo, hi):
    """muros (par de caras de 0.10 a 0.26 m) paralelos al eje con su centro a no mas de CERCA."""
    L = []
    for (x0, y0), (x1, y1) in segs:
        if ori == "V" and abs(x0 - x1) < 1e-4 and abs(x0 - c) < CERCA + 0.2:
            L.append((x0, max(min(y0, y1), lo), min(max(y0, y1), hi)))
        elif ori == "H" and abs(y0 - y1) < 1e-4 and abs(y0 - c) < CERCA + 0.2:
            L.append((y0, max(min(x0, x1), lo), min(max(x0, x1), hi)))
    out = []
    for i, (c1, a1, b1) in enumerate(L):
        for c2, a2, b2 in L[i + 1:]:
            t = abs(c2 - c1)
            a, b = max(a1, a2), min(b1, b2)
            if 0.10 <= t <= 0.26 and b - a >= LMIN and abs((c1 + c2) / 2 - c) <= CERCA:
                out.append(((c1 + c2) / 2 - c, a, b))
    return out


def lleva_muro(segs, ori, c, lo, hi):
    return muro_en_eje(segs, ori, c, lo, hi)[0] > 0 or bool(muros_cerca(segs, ori, c, lo, hi))


if __name__ == "__main__":
    doc = ezdxf.readfile(sys.argv[1])
    segs = segmentos(doc)
    E = ejes(doc)
    for p, (xa, xb) in PLANTAS.items():
        print(f"== {p}")
        for ori in ("V", "H"):
            for lab, (c, h) in sorted(E[p][ori].items(), key=lambda kv: kv[1][0]):
                lo, hi = (Y0, Y1) if ori == "V" else (xa, xb)
                L, tr = muro_en_eje(segs, ori, c, lo, hi)
                cer = [] if L > 0 else muros_cerca(segs, ori, c, lo, hi)
                print(f"  {ori} {lab:>2} {c:8.3f}  muro {L:5.2f} m  {'SI' if L > 0 or cer else '--'}  "
                      + " ".join(f"[{a:.2f},{b:.2f}]" for a, b in tr)
                      + "".join(f" corrido {d:+.3f} [{a:.2f},{b:.2f}]" for d, a, b in cer))
