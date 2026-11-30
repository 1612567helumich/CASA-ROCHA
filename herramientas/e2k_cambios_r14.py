"""R1.4 sobre la R1.3 (30 nov 2026):

1) Los 17 muros de PA de la propuesta pasan de tabique a concreto (MuroConcreto15, f'c 250), con su mismo pier:
   todos los de PA que no pasaban menos PA-3-2, PA-12-1 y PA-F-1, que van sobre las dalas con columna.
2) Dalas de N+3.00 bajo PA-7-1 (eje 12, B50068) y PA-Y14.02-1 (eje 14, B50071_2 y B50071_3) de 20x30 a 25x30.
   Sección NP-25x30 nueva, igual que las NP de 30 de peralte: modificadores de masa y peso 0.1/b = 0.4.
3) Columnas intermedias en PB, de N 0.00 a N+3.00 y empotradas abajo como los K1, a la mitad de las dalas
   que no pasaban: eje 9 (B50059_1, x 0 a 4.327), eje 16 (B90002_1, dala de x 0 a 4.925) y eje P
   (B90013_1, y 9.95 a 15.447). La viga se parte en la columna (grupos copiados a la mitad nueva).
   Sección de las que ya hay en el modelo: 20x30 con el lado de 30 a lo largo de la dala.

Uso: python3 e2k_cambios_r14.py R1.3.e2k R1.4.e2k
"""
import re
import sys
from e2k_editar import Editor

src, dst = sys.argv[1:3]
ed = Editor(src)
m, L = ed.m, ed.L
PA, PB = "N+6.00", "N+3.00"

# ---------------- 1) muros de concreto en PA
NUEVOS = ["PA-3-1", "PA-5-1", "PA-7-1", "PA-8-1", "PA-8-2", "PA-Y14.02-1", "PA-Y14.25-1", "PA-Y15.85-1",
          "PA-12-2", "PA-14-1", "PA-14-2", "PA-14-2B", "PA-X3.03-1", "PA-C-1", "PA-X4.33-1", "PA-X4.33-2", "PA-G-1"]
cuenta = {p: 0 for p in NUEVOS}
for (n, st), d in list(m.aasg.items()):
    if st == PA and d.get("PIER") in cuenta:
        assert d.get("SECTION") == "Muro 15 cm", (n, d)
        ed.asignar(n, PA, "MuroConcreto15")
        cuenta[d["PIER"]] += 1
assert all(cuenta.values()), cuenta
print("áreas de tabique a concreto:", sum(cuenta.values()), cuenta)


# ---------------- 2) sección NP-25x30 y dalas de 25
def despues_de(patron, nueva):
    i = next(i for i, l in enumerate(L) if re.search(patron, l))
    ed.despues[i].append(nueva)


despues_de(r'FRAMESECTION\s+"NP-20x30"\s+MATERIAL',
           '  FRAMESECTION  "NP-25x30"  MATERIAL "Concreto f\'c=250kg/cm2. Clase 1A"  SHAPE "Concrete Rectangular"  D 0.3 B 0.25 ')
despues_de(r'FRAMESECTION\s+"NP-20x30"\s+MMOD', '  FRAMESECTION  "NP-25x30"  MMOD 0.4 WMOD 0.4 ')
despues_de(r'CONCRETESECTION\s+"NP-20x30"',
           '  CONCRETESECTION  "NP-25x30"  LONGBARMATERIAL "Fy=4200"  CONFINEBARMATERIAL "Fy=4200"  TYPE "Beam"  '
           'COVERTOP 0.03 COVERBOTTOM 0.03 ATI 0 ABI 0 ATJ 0 ABJ 0 ')
for b in ("B50068", "B50071_2", "B50071_3"):
    for i in m.lasg[(b, PB)]["_i"]:
        t = ed.linea(i)
        assert 'SECTION "NP-20x30"' in t, t
        ed.cambio[i] = t.replace('SECTION "NP-20x30"', 'SECTION "NP-25x30"')

# ---------------- 3) columnas intermedias de PB
COLS = [("C99001", "B50059_1", (2.1635, 2.921), "COLUMNA DE 20X30 CM"),   # eje 9: 30 en X
        ("C99002", "B90002_1", (2.4625, 17.446), "COLUMNA DE 20X30 CM"),  # eje 16: 30 en X
        ("C99003", "B90013_1", (5.422, 12.6985), "COLUMNA 30X20 CM")]     # eje P: 30 en Y
fin_lineas = max(i for i, s in enumerate(m.sec_of) if s == "LINE CONNECTIVITIES" and L[i].strip().startswith("LINE "))
fin_lasg = max(i for i, l in enumerate(L) if l.strip().startswith("LINEASSIGN"))
fin_pasg = max(i for i, l in enumerate(L) if l.strip().startswith("POINTASSIGN"))
for col, viga, (x, y), sec in COLS:
    assert col not in m.lns and (viga + "c") not in m.lns
    tipo, p1, p2, ofs = m.lns[viga]
    (x1, y1, _), (x2, y2, _) = m.pts[p1], m.pts[p2]
    assert tipo == "BEAM" and min(x1, x2) - 1e-6 <= x <= max(x1, x2) + 1e-6 and min(y1, y2) - 1e-6 <= y <= max(y1, y2) + 1e-6
    p = ed.punto(x, y, 0)
    i = m.idx[("L", viga)][0]
    t = ed.linea(i)
    nuevo = re.sub(rf'(LINE\s+"{re.escape(viga)}"\s+BEAM\s+"{p1}"\s+)"{p2}"', rf'\1"{p}"', t)
    assert nuevo != t, t
    ed.cambio[i] = nuevo
    ed.despues[i].append(f'  LINE  "{viga}c"  BEAM  "{p}"  "{p2}"  0')
    for j in m.lasg[(viga, PB)]["_i"]:
        ed.despues[j].append(ed.linea(j).replace(f'"{viga}"', f'"{viga}c"'))
    for j, l in enumerate(L):
        s = l.strip()
        if s.startswith("GROUP") and f'LINE "{viga}"' in s:
            ed.despues[j].append(l.replace(f'"{viga}"', f'"{viga}c"'))
        assert not (s.startswith(("LINELOAD", "FRAMELOAD")) and f'"{viga}"' in s), s  # sin cargas que repartir
    ed.despues[fin_lineas].append(f'  LINE  "{col}"  COLUMN  "{p}"  "{p}"  1')
    ed.despues[fin_lasg].append(f'  LINEASSIGN  "{col}"  "{PB}"  SECTION "{sec}"  MINNUMSTA 3 AUTOMESH "YES"  MESHATINTERSECTIONS "YES"  ')
    ed.despues[fin_pasg].append(f'  POINTASSIGN  "{p}"  "N 0.00"  RESTRAINT "UX UY UZ RX RY RZ"  ')
    print(f"columna {col} ({sec}) en x {x}, y {y}: punto {p}; {viga} partida en {viga} y {viga}c")

ed.guardar(dst, "R1.4: 17 muros de concreto en PA, dalas de 25 en ejes 12 y 14 y 3 columnas en PB, 30 nov 2026")
