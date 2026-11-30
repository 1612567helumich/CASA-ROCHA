"""R1.5 = R1.4 sin el aviso de ETABS «Check meshing, At N+6.00 area F4 (17.18% Increment)».

F4 (azotea, x 0 a 3.029, y 15.846 a 17.446) trae adentro el hueco A3 (0.30 × 2.775 m = 0.8325 m², el 17.18%
de F4) y la dala B50124 la cruza en y = 16.296. Se parte F4 en esa dala, igual que F80026 con su hueco A1
(que no da aviso): F4 de 15.846 a 16.296 con el hueco y F4b de 16.296 a 17.446. F4b lleva la misma
asignación, las mismas cargas y los mismos grupos.

Uso: python3 e2k_cambios_r15.py R1.4.e2k R1.5.e2k
"""
import re
import sys
from e2k_editar import Editor

src, dst = sys.argv[1:3]
ed = Editor(src)
m, L = ed.m, ed.L
AZ = "N+6.00"

tipo, ps, offs = m.areas["F4"]
assert tipo == "FLOOR" and ps == ["40", "41", "22", "21"] and "F4b" not in m.areas
a, b = ed.punto(3.029, 16.296, 0), ed.punto(0.0, 16.296, 0)   # extremos de la dala B50124
assert {a, b} == {m.lns["B50124"][1], m.lns["B50124"][2]}, (a, b, m.lns["B50124"])
i = m.idx[("A", "F4")][0]
t = ed.linea(i)
assert re.search(r'AREA\s+"F4"\s+FLOOR\s+4\s+"40"\s+"41"\s+"22"\s+"21"', t), t
fila = lambda n, q: f'  AREA "{n}"  FLOOR  4  ' + "  ".join(f'"{p}"' for p in q) + "  0  0  0  0  "
ed.cambio[i] = fila("F4", ["40", a, b, "21"])          # con el hueco A3
ed.despues[i].append(fila("F4b", [a, "41", "22", b]))  # de la dala a y = 17.446
copias = 0
for j, l in enumerate(L):
    s = l.strip()
    if (s.startswith(("AREAASSIGN", "AREALOAD", "SHELLLOAD")) and re.match(rf'\w+\s+"F4"\s+"{re.escape(AZ)}"', s)) or \
            (s.startswith("GROUP") and f'AREA "F4"  "{AZ}"' in s):
        ed.despues[j].append(l.replace('"F4"', '"F4b"'))
        copias += 1
print("líneas copiadas a F4b (asignación, cargas y grupos):", copias)
ed.guardar(dst, "R1.5: R1.4 con la losa F4 partida en la dala B50124 (sin aviso de mallado), 30 nov 2026")
