"""R1.6 = R1.4 sin el aviso de ETABS «Check meshing, At N+6.00 area F4 (… % Increment)».

Todas las losas del modelo (29) están en sentido horario menos F2 y F4 de azotea, que están al revés.
F4 trae adentro el hueco A3, y ETABS suma el hueco en vez de restarlo: el aviso da justo el área del hueco
(0.8325 m², el 17.18% de F4). Los huecos A1 y A2 están en losas horarias (F80026 y F80025) y no dan aviso.
Se voltea el orden de los puntos de F2 y F4 (y sus desfases) para que queden horarias como las demás.
(La R1.5, que partía F4 en la dala, no lo quitaba: daba 61.08%, el hueco contra el pedazo de F4.)

Uso: python3 e2k_cambios_r16.py R1.4.e2k R1.6.e2k
"""
import re
import sys
from e2k_editar import Editor

src, dst = sys.argv[1:3]
ed = Editor(src)
m = ed.m


def area_con_signo(n):
    P = [(m.pts[p][0], m.pts[p][1]) for p in m.areas[n][1]]
    return sum(P[i][0] * P[(i + 1) % len(P)][1] - P[(i + 1) % len(P)][0] * P[i][1] for i in range(len(P))) / 2


losas = [n for (n, st) in m.aasg if m.areas.get(n, ("",))[0] == "FLOOR"]
antihorarias = sorted({n for n in losas if area_con_signo(n) > 0})
assert antihorarias == ["F2", "F4"], antihorarias
for n in antihorarias:
    tipo, ps, offs = m.areas[n]
    i = m.idx[("A", n)][0]
    t = ed.linea(i)
    mm = re.match(rf'(\s*AREA\s+"{n}"\s+FLOOR\s+{len(ps)}\s+)', t)
    assert mm, t
    ed.cambio[i] = mm.group(1) + "  ".join(f'"{p}"' for p in ps[::-1]) + "  " + "  ".join(str(o) for o in offs[::-1]) + "  "
    m.areas[n] = (tipo, ps[::-1], offs[::-1])
    assert area_con_signo(n) < 0
    print(f"{n}: {ps} -> {ps[::-1]}")
ed.guardar(dst, "R1.6: R1.4 con las losas F2 y F4 de azotea en sentido horario como las demas (sin aviso de mallado), 30 nov 2026")
