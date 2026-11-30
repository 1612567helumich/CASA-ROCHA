"""Modelo ETABS R1.2: el e2k R1.1 con los castillos de los planos (30 nov 2026).

PB
  - Se quita la mochetilla de 0.10 (muro de concreto en el eje C de PB, antes B, arriba del eje 2):
    WCM10 y WCM11 fuera; el muro sobre la puerta (WC19) y las dalas llegan al castillo.
  - Extremos de los castillos de concreto a las medidas de los planos: las S (K4 80 + K7 + K4 80 y
    K5 60 + K6 + K4 80, vano de 1.60), K5 y K2 del ventanal (mochetas de 35), K3 y K4 de los ejes
    de atras. Se mueven los puntos (en PA se mueve lo que sigue arriba).
  - Fuera las 24 columnas K1 que caian dentro de castillos de concreto (contaban doble).
PA
  - Castillos de concreto que siguen de PB: K6, K4 del eje de las S, K5, K2, dos K3 en J, K4 en el
    eje de atras y el K8 (15 x 105). Muro de concreto con su pier propio (PA-...-K#).
  - Fuera las 11 columnas K1 dentro de esos castillos (una es el K1 pegado al K3 del eje 8 en J);
    el K1 del lavado queda a pano del muro.
Limpieza
  - Fuera el apoyo del punto de la mochetilla y 4 puntos de usuario sueltos (sin elemento ni carga).
  - Los tinacos (1 500 kg c/u) quedaban en puntos sin elemento: la dala del eje 12 de azotea se parte
    en esos puntos para que la carga entre a la estructura.

Uso: python3 e2k_cambios_r12.py R1.1.e2k R1.2.e2k
"""
import re
import sys
from collections import defaultdict
from e2k import E2K

src, dst = sys.argv[1], sys.argv[2]
m = E2K(src)
L = m.lines
borrar, cambio, despues = set(), {}, defaultdict(list)
nuevos_puntos, nuevos_piers = [], []


def linea(i):
    return cambio.get(i, L[i])


def set_linea(i, txt):
    cambio[i] = txt


# ---------- utilidades
def puntos_en(x, y):
    return [p for p, (px, py, dz) in m.pts.items() if abs(px - x) < 0.0015 and abs(py - y) < 0.0015]


def mover_xy(x, y, nx, ny):
    ps = puntos_en(x, y)
    assert ps, ("no hay punto en", x, y)
    for p in ps:
        i = m.idx[("P", p)][0]
        t = L[i].split('"')
        resto = t[2].split()
        resto[0], resto[1] = f"{nx:g}", f"{ny:g}"
        set_linea(i, f'{t[0]}"{t[1]}"  ' + " ".join(resto) + " ")
        m.pts[p] = (nx, ny, m.pts[p][2])
    return ps


def punto(x, y, dz):
    """punto existente en (x, y, dz) o uno nuevo."""
    for p, (px, py, pdz) in m.pts.items():
        if abs(px - x) < 0.0015 and abs(py - y) < 0.0015 and abs(pdz - dz) < 1e-6:
            return p
    n = str(max(int(k) for k in m.pts if k.isdigit()) + 1)
    m.pts[n] = (x, y, dz)
    nuevos_puntos.append(f'  POINT "{n}"  {x:g} {y:g}' + (f" {dz:g}" if dz else "") + " ")
    return n


def quitar_asignacion(kind, nombre, nivel):
    """borra la asignacion del objeto en ese nivel y las lineas de grupos/cargas que lo nombran."""
    tabla = m.aasg if kind == "AREA" else m.lasg
    d = tabla.pop((nombre, nivel))
    for i in d["_i"]:
        borrar.add(i)
    pat = re.compile(rf'"{re.escape(nombre)}"\s+"{re.escape(nivel)}"')
    for i, l in enumerate(L):
        s = l.strip()
        if (s.startswith("GROUP") and f' {kind} "' in s) or s.startswith(("LINELOAD", "AREALOAD", "SHELLLOAD")):
            if pat.search(s):
                borrar.add(i)
    if not any(k[0] == nombre for k in tabla):  # ya no esta en ningun nivel
        for i in m.idx[("A" if kind == "AREA" else "L", nombre)]:
            borrar.add(i)


def cambiar_punto(kind, nombre, viejo, nuevo):
    i = m.idx[("A" if kind == "AREA" else "L", nombre)][0]
    t = linea(i)
    assert f'"{viejo}"' in t, (nombre, viejo)
    set_linea(i, t.replace(f'"{viejo}"', f'"{nuevo}"'))


def asignar(nombre, nivel, seccion=None, pier=None):
    for i in m.aasg[(nombre, nivel)]["_i"]:
        t = linea(i)
        if seccion:
            t = re.sub(r'SECTION "[^"]+"', f'SECTION "{seccion}"', t)
        if pier:
            if "PIER" in t:
                t = re.sub(r'PIER\s+"[^"]+"', f'PIER  "{pier}"', t)
            else:
                t = t.replace(f'SECTION "{seccion}"', f'SECTION "{seccion}"  PIER  "{pier}"')
        set_linea(i, t)
    if pier and pier not in nuevos_piers and not any(f'PIERNAME  "{pier}"' in l for l in L):
        nuevos_piers.append(pier)


def partir(nombre, nivel, ori, s, nuevo, seccion_nueva=None, pier_nuevo=None, lado="fin"):
    """parte el muro en s (x si ori=='H', y si 'V'); el pedazo nuevo es el del lado 'fin' (coordenada mayor)
    o 'ini' (menor). Devuelve el nombre del pedazo nuevo."""
    i = m.idx[("A", nombre)][0]
    t = linea(i)
    tipo, ps, offs = m.areas[nombre]
    coord = lambda p: m.pts[p][0] if ori == "H" else m.pts[p][1]
    lo, hi = min(coord(p) for p in ps), max(coord(p) for p in ps)
    assert lo + 0.01 < s < hi - 0.01, (nombre, lo, s, hi)
    fijo = lambda p: (m.pts[p][1] if ori == "H" else m.pts[p][0])
    nuevo_ps_orig, nuevo_ps_new = [], []
    for p in ps:
        x, y, dz = m.pts[p]
        sp = punto(s, fijo(p), dz) if ori == "H" else punto(fijo(p), s, dz)
        es_ini = abs(coord(p) - lo) < 0.001
        # original: conserva el lado contrario al nuevo
        if lado == "fin":
            nuevo_ps_orig.append(p if es_ini else sp)
            nuevo_ps_new.append(sp if es_ini else p)
        else:
            nuevo_ps_orig.append(sp if es_ini else p)
            nuevo_ps_new.append(p if es_ini else sp)

    def reescribe(txt, nps):
        q = re.findall(r'"([^"]+)"', txt)
        out = txt
        cab = out.split("PANEL")[0]
        cola = out.split("PANEL")[1]
        for a, b in zip(q[1:], nps):
            pass
        pts_txt = "  ".join(f'"{p}"' for p in nps)
        offs_txt = "  ".join(str(o) for o in offs)
        return f'{cab}PANEL  {len(nps)}  {pts_txt}  {offs_txt}  '

    set_linea(i, reescribe(t, nuevo_ps_orig))
    nueva = reescribe(t, nuevo_ps_new).replace(f'AREA "{nombre}"', f'AREA "{nuevo}"')
    despues[i].append(nueva)
    m.areas[nombre] = (tipo, nuevo_ps_orig, offs)
    m.areas[nuevo] = (tipo, nuevo_ps_new, offs)
    for j in m.aasg[(nombre, nivel)]["_i"]:
        a = linea(j).replace(f'AREAASSIGN  "{nombre}"', f'AREAASSIGN  "{nuevo}"')
        if seccion_nueva:
            a = re.sub(r'SECTION "[^"]+"', f'SECTION "{seccion_nueva}"', a)
        if pier_nuevo:
            a = re.sub(r'PIER\s+"[^"]+"', f'PIER  "{pier_nuevo}"', a) if "PIER" in a else a.replace(
                f'SECTION "{seccion_nueva}"', f'SECTION "{seccion_nueva}"  PIER  "{pier_nuevo}"')
        despues[j].append(a)
    if pier_nuevo and pier_nuevo not in nuevos_piers:
        nuevos_piers.append(pier_nuevo)
    return nuevo


# ================= PB
PB, PA = "N+3.00", "N+6.00"
# 1) mochetilla de 0.10 arriba del eje 2 en el eje C (antes B)
for n in ("WCM10", "WCM11"):
    quitar_asignacion("AREA", n, PB)
for n in ("B50088_2", "B90006_2"):
    quitar_asignacion("LINE", n, PB)
cambiar_punto("AREA", "WC19", "80013", "183")
cambiar_punto("AREA", "WC19", "500", "280")
cambiar_punto("LINE", "B50088_3", "80013", "183")
cambiar_punto("LINE", "B90006_3", "500", "280")
for p in ("500", "80013"):
    borrar.add(m.idx[("P", p)][0])
    # y todo lo que nombre a esos puntos (apoyos, cargas, grupos): si no, ETABS no abre el archivo
    for i, l in enumerate(L):
        s_ = l.strip()
        if re.match(rf'(POINTASSIGN|POINTLOAD)\s+"{p}"\s', s_) or re.match(rf'GROUP "[^"]+"\s+POINT\s+"{p}"\s', s_):
            borrar.add(i)

# 2) extremos de castillos de concreto (coordenadas del modelo = DXF - eje A, eje 1)
MOVER = [((5.2979, 5.946), (5.248, 5.946)), ((3.548, 5.946), (3.651, 5.946)), ((2.225, 5.346), (2.201, 5.346)),
         ((-0.35, 21.446), (-0.4, 21.446)), ((0.3504, 21.446), (0.4, 21.446)), ((8.1461, 21.446), (8.125, 21.446)),
         ((2.225, 6.948), (2.175, 6.948)), ((4.625, 21.446), (4.525, 21.446)), ((5.2754, 21.446), (5.325, 21.446)),
         ((8.144, 9.95), (8.225, 9.95)), ((6.372, 6.948), (6.398, 6.948)), ((8.5, 6.948), (8.425, 6.948)),
         ((5.625, 17.446), (5.55, 17.446)), ((8.15, 17.446), (8.225, 17.446)), ((5.625, 15.447), (5.55, 15.447)),
         ((8.15, 15.447), (8.225, 15.447)), ((0.7, 6.948), (0.625, 6.948)),
         # PA: K8 (jamba en 7.875) y lavado (muro hasta 4.247)
         ((7.92544, 21.446), (7.875, 21.446)), ((4.327, 14.021), (4.247, 14.021))]
for (x, y), (nx, ny) in MOVER:
    mover_xy(x, y, nx, ny)

# 3) columnas K1 dentro de castillos de concreto
for c in ("C15 C26 C39 C57 C59 C62 C10014 C10016 C73 C74 C91013 C10023 C10024 C95 C97 C9002 C101 C104 "
          "C60002 C60003 C60004 C60005 C90001 C88").split():
    quitar_asignacion("LINE", c, PB)

# ================= PA
asignar("WC125", PA, "MuroConcreto25", "PA-G-K6")
asignar("WC144", PA, "MuroConcreto15", "PA-5-K4")
asignar("WC145", PA, "MuroConcreto15", "PA-6-K5")
asignar("WC147", PA, "MuroConcreto15", "PA-6-K2")
for n in ("WC158", "WC159", "WC160"):
    asignar(n, PA, "MuroConcreto15", "PA-8-K3")
partir("WC183", PA, "H", 8.225, "WC183K", "MuroConcreto15", "PA-12-K3", "fin")
partir("WC184", PA, "H", 8.225, "WC184K", "MuroConcreto15", "PA-12-K3", "fin")
# eje de atras en E: K4 de 4.525 a 5.325 (el muro va de 4.426 a 5.925)
for n in ("WC190", "WC191"):
    partir(n, PA, "H", 5.325, n + "T", None, "PA-14-2B", "fin")              # 5.325-5.925 tabique, pier aparte
    partir(n, PA, "H", 4.525, n + "K", "MuroConcreto15", "PA-14-K4", "fin")  # 4.525-5.325 concreto
for n in ("WC193", "WC194"):
    asignar(n, PA, "MuroConcreto15", "PA-14-K8")
# C88: en PA quedaba en el arranque del K3 del eje 8 en J (el K1 del plano esta pegado al K3, sobra)
for c in "C73 C74 C10018 C10022 C87 C95 C97 C101 C104 C10014 C88".split():
    quitar_asignacion("LINE", c, PA)

# ================= limpieza: puntos sueltos y tinacos
# 4 puntos de usuario sin ningun elemento ni carga (ya venian en R1.1)
for p in ("99", "176", "217", "218"):
    borrar.add(m.idx[("P", p)][0])
    for i, l in enumerate(L):
        if re.match(rf'(POINTASSIGN|POINTLOAD)\s+"{p}"\s', l.strip()):
            borrar.add(i)
# tinacos (puntos 242 en x = 7.00 y 243 en x = 8.25, carga de 1 500 kg c/u) sobre la dala B50127_9
# del eje 12 en azotea (79 -> 101): se parte la dala en esos puntos para que la carga llegue a la estructura
i = m.idx[("L", "B50127_9")][0]
assert '"79"' in linea(i) and '"101"' in linea(i), linea(i)
set_linea(i, linea(i).replace('"101"', '"242"'))
despues[i] += ['  LINE  "B50127_9a"  BEAM  "242"  "243"  0', '  LINE  "B50127_9b"  BEAM  "243"  "101"  0']
for j in m.lasg[("B50127_9", PA)]["_i"]:
    despues[j] += [linea(j).replace('"B50127_9"', f'"B50127_9{s_}"') for s_ in ("a", "b")]
for j, l in enumerate(L):
    if l.strip().startswith("GROUP") and 'LINE "B50127_9"' in l:
        despues[j] += [l.replace('"B50127_9"', f'"B50127_9{s_}"') for s_ in ("a", "b")]

# ================= escribir
fin_puntos = max(i for i, s in enumerate(m.sec_of) if s == "POINT COORDINATES" and L[i].strip().startswith("POINT "))
fin_piers = max(i for i, s in enumerate(m.sec_of) if s and s.startswith("PIER/SPANDREL") and "PIERNAME" in L[i])
despues[fin_puntos] += nuevos_puntos
despues[fin_piers] += [f'  PIERNAME  "{p}"  ' for p in nuevos_piers]
out = []
for i, l in enumerate(L):
    if i not in borrar:
        out.append(cambio.get(i, l))
    out += despues.get(i, [])
for i, l in enumerate(out):
    if l.startswith("$ File "):
        out[i] = l + "  (R1.2: castillos de los planos, 30 nov 2026)"
        break
open(dst, "w", encoding="latin-1", newline="\r\n").write("\n".join(out))

# ---------- revision: todo lo que se nombra debe existir
r = E2K(dst)
txt = [l.strip() for l in r.lines]
piers = {re.match(r'PIERNAME\s+"([^"]+)"', t).group(1) for t in txt if t.startswith("PIERNAME")}
secs = set(re.findall(r'(?:SHELLPROP|FRAMESECTION)\s+"([^"]+)"', "\n".join(txt)))
errores = []
for t in txt:
    mm = re.match(r'(POINTASSIGN|POINTLOAD)\s+"([^"]+)"', t)
    if mm and mm.group(2) not in r.pts:
        errores.append(t)
    mm = re.match(r'GROUP "[^"]+"\s+(POINT|LINE|AREA)\s+"([^"]+)"\s+"([^"]+)"', t)
    if mm:
        k, n, st = mm.groups()
        if (k == "POINT" and n not in r.pts) or (k == "LINE" and (n, st) not in r.lasg) or (k == "AREA" and (n, st) not in r.aasg):
            errores.append(t)
    mm = re.match(r'(LINELOAD|AREALOAD)\s+"([^"]+)"\s+"([^"]+)"', t)
    if mm and (mm.group(2), mm.group(3)) not in (r.lasg if mm.group(1) == "LINELOAD" else r.aasg):
        errores.append(t)
    if t.startswith(("AREAASSIGN", "LINEASSIGN")):
        pp = re.search(r'PIER\s+"([^"]+)"', t)
        if pp and pp.group(1) not in piers:
            errores.append(t)
        ss = re.search(r'SECTION "([^"]+)"', t)
        if ss and ss.group(1) not in secs and ss.group(1) != "None":
            errores.append("seccion? " + t)
for n, (tp, ps, o) in r.areas.items():
    errores += [f"area {n} punto {q}" for q in ps if q not in r.pts]
for n, (tp, p1, p2, o) in r.lns.items():
    errores += [f"linea {n} punto {q}" for q in (p1, p2) if q not in r.pts]
print("revision de referencias:", "sin errores" if not errores else errores[:10])
assert not errores
print(f"lineas borradas {len(borrar)}, cambiadas {len(cambio)}, agregadas {sum(len(v) for v in despues.values())}")
print("puntos nuevos:", [p.split('"')[1] for p in nuevos_puntos], "| piers nuevos:", nuevos_piers)
