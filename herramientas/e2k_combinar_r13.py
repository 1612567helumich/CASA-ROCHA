"""R1.3 = R1.2 (la corrida del Libro1) + los arreglos que la otra sesión le hizo a su R1.1
(rama claude/wonderful-mendel-g9ginw, commits 6176895, 23d99ee y c4174d1):

1) Punto 53 de regreso a x = 4.327 (y = 14.021). En la R1.2 estaba en 4.247 y dejaba chueca la dala
   B50091_5 de N+3.00 (eje x = 4.327). Con 53 en 4.327 se quedan la dala B50071_3 (NP-25x30), B50091_5,
   B50120_3, la VP de azotea B50140_10 y las losas F80008 y F80032.
2) El muro del lavado de PA (WC163, pier PA-Y14.02-1) y su K1 (C53) terminan en su extremo real x = 4.247
   con un punto propio (aquí el 91028, porque el 91023 ya lo usa la R1.2).
3) K1 '001_K-15x15' en modo diseño (DESIGNCHECK "DESIGN"), con LONGBARAREA 7.1E-05 como la otra sesión.

Uso: python3 e2k_combinar_r13.py R1.2.e2k R1.3.e2k
"""
import re
import sys
from e2k_editar import Editor

src, dst = sys.argv[1:3]
ed = Editor(src)
m, L = ed.m, ed.L
assert m.pts["53"][:2] == (4.247, 14.021), m.pts["53"]

# 1) punto 53 a x = 4.327
i = m.idx[("P", "53")][0]
assert re.match(r'\s*POINT "53"\s+4\.247 14\.021\s*$', L[i]), L[i]
ed.cambio[i] = '  POINT "53"  4.327 14.021 '
m.pts["53"] = (4.327, 14.021, 0.0)

# 2) WC163 y C53 a su punto propio en x = 4.247
p = ed.punto(4.247, 14.021, 0)
assert p not in ("53",) and p == "91028", p
i = m.idx[("A", "WC163")][0]
t = ed.linea(i)
assert t.count('"53"') == 2, t
ed.cambio[i] = t.replace('"53"', f'"{p}"')
i = m.idx[("L", "C53")][0]
t = ed.linea(i)
assert re.match(r'\s*LINE\s+"C53"\s+COLUMN\s+"53"\s+"53"\s+1', t), t
ed.cambio[i] = t.replace('"53"', f'"{p}"')

# 3) K1 en modo diseño
i = next(i for i, l in enumerate(L) if l.strip().startswith('CONCRETESECTION  "001_K-15x15"'))
t = ed.linea(i)
assert 'DESIGNCHECK "CHECK"' in t and "LONGBARAREA 4.9E-05" in t, t
ed.cambio[i] = t.replace('DESIGNCHECK "CHECK"', 'DESIGNCHECK "DESIGN"').replace("LONGBARAREA 4.9E-05", "LONGBARAREA 7.1E-05")

ed.guardar(dst, "R1.3: R1.2 con el punto 53 en 4.327, el muro del lavado y su K1 a 4.247 y K1 en modo diseno, 1 dic 2026")
