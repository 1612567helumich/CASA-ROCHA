"""Quita del DXF los ejes que no llevan muro (linea de eje y sus dos burbujas EJE).

- Plantas (PB, PA, azotea): cada planta por separado, con ejes_con_muro.py.
- Cortes: solo se quitan los ejes que no llevan muro en ninguna planta.

Uso: python3 quitar_ejes_sin_muro.py ENTRADA.dxf SALIDA.dxf
"""
import sys
import ezdxf
import ejes_con_muro as M

src, dst = sys.argv[1], sys.argv[2]
doc = ezdxf.readfile(src)
msp = doc.modelspace()
segs = M.segmentos(doc)
E = M.ejes(doc)
burbujas = list(msp.query('INSERT[name=="EJE"]'))


def borrar_eje(linea, lab):
    s, t = linea.dxf.start, linea.dxf.end
    n = 0
    for b in burbujas:
        if b.is_alive and b.attribs and b.attribs[0].dxf.text == lab:
            p = b.dxf.insert
            if min(((p.x - q.x) ** 2 + (p.y - q.y) ** 2) ** 0.5 for q in (s, t)) < 0.35:
                msp.delete_entity(b)
                n += 1
    msp.delete_entity(linea)
    return n


quitados = {}
for p, (xa, xb) in M.PLANTAS.items():
    quitados[p] = []
    for ori in ("V", "H"):
        for lab, (c, h) in sorted(E[p][ori].items(), key=lambda kv: kv[1][0]):
            lo, hi = (M.Y0, M.Y1) if ori == "V" else (xa, xb)
            if M.muro_en_eje(segs, ori, c, lo, hi)[0] > 0:
                continue
            nb = borrar_eje(doc.entitydb[h], lab)
            assert nb == 2, (p, lab, nb)
            quitados[p].append(lab)

# cortes: ejes sin muro en ninguna planta
todos = set.intersection(*(set(v) for v in quitados.values()))
cortes = []
for e in list(msp.query("LINE")):
    if e.dxf.layer not in ("002_EjesVerticales", "003_EjesHorizontales"):
        continue
    if not (50 < e.dxf.start.y < 70):  # zona de cortes
        continue
    s = e.dxf.start
    lab = min((b for b in burbujas if b.is_alive and b.attribs),
              key=lambda b: abs(b.dxf.insert.x - s.x) + abs(b.dxf.insert.y - max(e.dxf.start.y, e.dxf.end.y)))
    lab = lab.attribs[0].dxf.text
    if lab in todos:
        borrar_eje(e, lab)
        cortes.append(lab)

doc.saveas(dst)
for p, v in quitados.items():
    print(f"{p}: se quitan {' '.join(v)}")
print("cortes: se quitan", " ".join(cortes))
