"""Modelo para el STAAD R1.2 (3 dic 2026), sobre la R1.3:

1) Sin las 3 columnas intermedias de PB (C99001 eje 9, C99002 eje 16, C99003 eje P): ahí van a ir nervaduras
   grandes. Las dalas que se habían partido en la columna vuelven a ser una sola (B50059_1, B90002_1 y B90013_1)
   y se borran sus puntos y su empotramiento.
2) En PA solo van de concreto los castillos del piers (los que coinciden con PB): los 17 muros de la propuesta
   de concreto en PA (R1.4) regresan a tabique ("Muro 15 cm"), con su mismo pier.
Las dalas de 25 de los ejes 12 y 14 se quedan.

Uso: python3 e2k_sin_columnas_r12.py R1.3.e2k SALIDA.e2k
"""
import re
import sys
from e2k_editar import Editor

src, dst = sys.argv[1:3]
ed = Editor(src)
m, L = ed.m, ed.L
PA, PB = "N+6.00", "N+3.00"

# ---------------- 1) columnas fuera y dalas enteras
COLS = {"C99001": "B50059_1", "C99002": "B90002_1", "C99003": "B90013_1"}
for col, viga in COLS.items():
    tipo, p, p_, off = m.lns[col]
    assert tipo == "COLUMN" and p == p_
    t1, a, b, _ = m.lns[viga]
    t2, b2, c, _ = m.lns[viga + "c"]
    assert b == p and b2 == p, (viga, b, b2, p)
    for l in L:
        s = l.strip()
        assert not (s.startswith(("LINELOAD", "FRAMELOAD")) and re.search(rf'"{re.escape(viga)}c?"', s)), s
    i = m.idx[("L", viga)][0]
    ed.cambio[i] = re.sub(rf'(LINE\s+"{re.escape(viga)}"\s+BEAM\s+"{a}"\s+)"{p}"', rf'\1"{c}"', ed.linea(i))
    assert ed.cambio[i] != L[i]
    ed.quitar_asignacion("LINE", viga + "c", PB)
    ed.quitar_asignacion("LINE", col, PB)
    usado = any(p in q for n, (t, q, o) in m.areas.items()) or any(
        p in (q1, q2) for n, (t, q1, q2, o) in m.lns.items() if n not in (col, viga + "c", viga))
    assert not usado, p
    ed.borrar |= set(m.idx[("P", p)])
    for j, l in enumerate(L):
        if re.match(rf'\s*(POINTASSIGN|POINTLOAD)\s+"{p}"\s', l):
            ed.borrar.add(j)
    print(f"{col} fuera (punto {p}); {viga} otra vez de {a} a {c}")

# ---------------- 2) los 17 muros de PA de la propuesta regresan a tabique
NUEVOS = ["PA-3-1", "PA-5-1", "PA-7-1", "PA-8-1", "PA-8-2", "PA-Y14.02-1", "PA-Y14.25-1", "PA-Y15.85-1",
          "PA-12-2", "PA-14-1", "PA-14-2", "PA-14-2B", "PA-X3.03-1", "PA-C-1", "PA-X4.33-1", "PA-X4.33-2", "PA-G-1"]
cuenta = {p: 0 for p in NUEVOS}
for (n, st), d in list(m.aasg.items()):
    if st == PA and d.get("PIER") in cuenta:
        assert d.get("SECTION") == "MuroConcreto15", (n, d)
        ed.asignar(n, PA, "Muro 15 cm")
        cuenta[d["PIER"]] += 1
assert all(cuenta.values()), cuenta
print("áreas de PA de concreto a tabique:", sum(cuenta.values()))
quedan = sorted({d.get("PIER") for (n, st), d in m.aasg.items()
                 if st == PA and str(d.get("SECTION", "")).startswith("MuroConcreto") and d.get("PIER") not in cuenta})
print("piers de concreto que quedan en PA:", len(quedan), quedan)

ed.guardar(dst, "R1.2 STAAD: R1.3 sin las 3 columnas de PB y en PA solo los castillos de concreto del piers, 3 dic 2026")
