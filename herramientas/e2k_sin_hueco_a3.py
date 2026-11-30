"""Quita el hueco A3 de la azotea (0.30 × 2.775 m dentro de la losa F4, entre los ejes 15 y 16 de PA, de J a 2.85 m),
que daba el aviso de ETABS «Check meshing, At N+6.00 area F4». Se borran su asignación (OPENING), su conectividad
y sus 4 puntos si nadie más los usa. F4 queda llena (unos 0.6 t más en la azotea).

Uso: python3 e2k_sin_hueco_a3.py ENTRADA.e2k SALIDA.e2k "nota del encabezado"
"""
import re
import sys
from e2k_editar import Editor

src, dst, nota = sys.argv[1:4]
ed = Editor(src)
m, L = ed.m, ed.L
AZ = "N+6.00"

tipo, ps, offs = m.areas["A3"]
assert tipo == "AREA" and any("OPENING" in L[i] for i in m.aasg[("A3", AZ)]["_i"])
ed.quitar_asignacion("AREA", "A3", AZ)
otros = set()
for n, (t, q, o) in m.areas.items():
    if n != "A3":
        otros |= set(q)
for n, (t, p1, p2, o) in m.lns.items():
    otros |= {p1, p2}
for p in ps:
    if p in otros:
        continue
    ed.borrar |= set(m.idx[("P", p)])
    for i, l in enumerate(L):
        if re.match(rf'(POINTASSIGN|POINTLOAD)\s+"{p}"\s', l.strip()):
            ed.borrar.add(i)
    print("punto borrado:", p, m.pts[p])
ed.guardar(dst, nota)
