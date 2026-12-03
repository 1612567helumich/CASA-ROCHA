"""Convierte el modelo de ETABS (.e2k) a STAAD.Pro (.std): geometría, mallado, materiales, secciones, desfases,
apoyos, diafragmas, cargas, masa, espectros, torsión accidental, combinaciones y grupos.

Ejes: STAAD X = x de ETABS, STAAD Y = z de ETABS (vertical, hacia arriba), STAAD Z = −y de ETABS.
Unidades: METER MTON (las fuerzas de ETABS vienen en kgf y se dividen entre 1000).

Malla (con nodos compartidos; MALLA = "local", la de siempre):
- Coordenadas a menos de TOL_JUNTA (4 cm) se juntan en una (se mueve lo que menos objetos usa, ≤ 5 cm).
- Cada muro y cada losa lleva su propia cuadrícula: sus líneas propias (orillas, extremos de vigas, muros y
  columnas que caen en ella, cruces entre todo eso) más una retícula a cada H (1.0 m) que no quede pegada a
  una línea propia. Las alturas de los muros son las mismas en todo el modelo (0, 0.9, 2.1, 3.0, 3.9, 4.1, 5.1,
  6.0 y a cada H). Donde una cara recibe en su orilla nodos de la vecina que ella no tiene, esa celda se parte
  (cuadrilátero + triángulo o abanico) para que todo quede conectado. Las líneas no cruzan todo el edificio.
- Vigas y columnas se parten en todos los nodos que caen sobre ellas.
- Se revisa que no queden nodos colgados ni placas repetidas y que cada muro y cada losa sume su área exacta.
- MALLA = "global" hace la malla anterior (todas las líneas cruzan todo; más placas y tiras delgadas).
- Apoyos: empotrados todos los nodos en z = 0 (ETABS empotra la base con ADDRESTRAINT en los muros).
- Diafragmas: SLAVE ZX por nivel con los nodos de las losas y los puntos con DIAPH; el maestro es el nodo
  más cercano al centro de masa del nivel.
- Vigas con CARDINALPT 8 (arriba al centro) bajan D/2 y con CARDINALPT 2 (abajo al centro) suben D/2
  (MEMBER OFFSET), como ETABS.
- Modificadores MMOD/WMOD de las secciones NP: material propio con densidad × WMOD.

Cargas: un caso de STAAD por cada caso lineal de ETABS con cargas. Viento y sismo estático (automáticos de
ETABS) se meten como fuerzas por nivel en el maestro del diafragma, con su momento de torsión, sacadas de
la tabla Story Forces de la corrida de ETABS (JSON de story_forces_a_json.py).
Masa (fuente de masa de ETABS: peso propio + patrones con su factor, solo lateral y concentrada en los
pisos, LUMPATSTORIES): se calcula por nodo y lo que queda entre pisos se reparte al piso de arriba y al de
abajo en proporción a la altura (lo que va a la base se pierde, igual que en ETABS). Va como JOINT LOAD FX y
FZ en cada caso de espectro.
Espectros: SPECTRUM CQC con la función de ETABS (remuestreada) y su factor.
Torsión accidental de los espectros (ECCENRATIOTYPICAL): casos estáticos aparte con el momento por piso
que dio ETABS (~Static±Ecc menos ~Static de la tabla Story Forces).
Combinaciones lineales de ETABS aplanadas, con sus signos. Las que llevan espectro salen doble: +ECC y −ECC
(la torsión accidental con el signo de cada espectro, y al revés).

Uso: python3 e2k_a_staad.py MODELO.e2k SALIDA.std [--fuerzas story_forces.json] [--reporte reporte.json]
"""
import argparse
import json
import math
import re
from collections import Counter, OrderedDict, defaultdict

H = 1.0            # tamaño de elemento (m): la retícula de la malla local va a cada H
MALLA = "local"    # "local": cada muro y cada losa con su propia cuadrícula y transiciones en las orillas;
                   # "global": las líneas de todo el modelo cruzan todo (más placas y tiras delgadas)
DELTA = 0.25       # malla local: una línea de la retícula se quita si queda a menos de DELTA·H de una línea propia
TIRA = 8.0         # malla local: en una cara con una tira delgada, la retícula se cierra para que la tira quede ≤ TIRA:1
ANG_MAX = 155.0    # ángulo interior máximo que se acepta en las placas de transición (STAAD avisa arriba de ~160°)
TOL_JUNTA = 0.04   # líneas de malla a menos de esto se juntan (m); el punto se mueve ≤ 1.25·TOL_JUNTA


# ======================================================================= lectura del e2k
def q(s):
    return re.findall(r'"([^"]*)"', s)


class E2K:
    def __init__(self, path):
        self.L = []
        for b in open(path, "rb").read().replace(b"\r", b"").split(b"\n"):
            try:  # ETABS escribe UTF-8; las notas viejas del final vienen en latin-1
                self.L.append(b.decode("utf-8").strip())
            except UnicodeDecodeError:
                self.L.append(b.decode("latin-1").strip())
        sec = None
        self.sec_of = []
        for l in self.L:
            if l.startswith("$ "):
                sec = l[2:].strip()
            self.sec_of.append(sec)
        self.stories = []
        self.pts, self.lns, self.areas = {}, {}, {}
        self.lasg, self.aasg = defaultdict(dict), defaultdict(dict)
        self.pasg = defaultdict(dict)
        self.framesec, self.shellprop, self.mat = {}, {}, defaultdict(dict)
        self.patterns, self.cases, self.funcs, self.combos = OrderedDict(), OrderedDict(), defaultdict(list), OrderedDict()
        self.seismic = {}
        self.ptload, self.lnload, self.arload = [], [], []
        self.groups = defaultdict(list)
        self.mass = {"loads": [], "elements": True, "lateral": True, "vertical": False, "lump": True}
        for i, s in enumerate(self.L):
            sec = self.sec_of[i]
            if sec and sec.startswith("STORIES") and s.startswith("STORY "):
                n = q(s)[0]
                mh = re.search(r"HEIGHT\s+([\d.Ee+-]+)", s)
                me = re.search(r"ELEV\s+([\d.Ee+-]+)", s)
                self.stories.append((n, float(mh.group(1)) if mh else None, float(me.group(1)) if me else None))
            elif sec == "POINT COORDINATES" and s.startswith("POINT "):
                t = s.split()
                self.pts[q(s)[0]] = (float(t[2]), float(t[3]), float(t[4]) if len(t) > 4 else 0.0)
            elif sec == "LINE CONNECTIVITIES" and s.startswith("LINE "):
                mm = re.match(r'LINE\s+"([^"]+)"\s+(\w+)\s+"([^"]+)"\s+"([^"]+)"\s+(\d+)', s)
                self.lns[mm.group(1)] = (mm.group(2), mm.group(3), mm.group(4), int(mm.group(5)))
            elif sec == "AREA CONNECTIVITIES" and s.startswith("AREA "):
                mm = re.match(r'AREA\s+"([^"]+)"\s+(\w+)\s+(\d+)\s+(.*)', s)
                k = int(mm.group(3))
                names = re.findall(r'"([^"]+)"', mm.group(4))[:k]
                rest = re.sub(r'"[^"]+"', "", mm.group(4)).split()
                self.areas[mm.group(1)] = (mm.group(2), names, [int(o) for o in rest[:k]])
            elif s.startswith("LINEASSIGN"):
                n, st = q(s)[:2]
                d = self.lasg[(n, st)]
                for key in ("SECTION", "PIER"):
                    mm = re.search(r"\b" + key + r'\s+"([^"]+)"', s)
                    if mm:
                        d[key] = mm.group(1)
                mm = re.search(r"CARDINALPT\s+(\d+)", s)
                if mm:
                    d["CARDINALPT"] = int(mm.group(1))
                for bad in ("ANG", "RELEASE", "PROPMODIFIERS", "LENGTHOFFI", "SPRING", "OFFSETX", "OFFSETYI"):
                    assert re.search(r"\b" + bad + r"\b", s) is None, ("sin soporte", s)
            elif s.startswith("AREAASSIGN"):
                n, st = q(s)[:2]
                d = self.aasg[(n, st)]
                for key in ("SECTION", "PIER", "DIAPH"):
                    mm = re.search(r"\b" + key + r'\s+"([^"]+)"', s)
                    if mm:
                        d[key] = mm.group(1)
                if re.search(r'OPENING\s+"Yes"', s):
                    d["OPENING"] = True
                mm = re.search(r'TRANSFORMSTIFFNESSFOROFFSETS\s+"(\w+)"', s)
                if mm and mm.group(1) != "No":
                    d["OFFSET_RIGIDO"] = True
            elif s.startswith("POINTASSIGN"):
                n, st = q(s)[:2]
                mm = re.search(r'RESTRAINT\s+"([^"]+)"', s)
                if mm:
                    self.pasg[(n, st)]["RESTRAINT"] = mm.group(1)
                mm = re.search(r'DIAPH\s+"([^"]+)"', s)
                if mm:
                    self.pasg[(n, st)]["DIAPH"] = mm.group(1)
                assert "SPRING" not in s and "MASS" not in s, s
            elif sec == "FRAME SECTIONS" and s.startswith("FRAMESECTION"):
                n = q(s)[0]
                d = self.framesec.setdefault(n, {"MMOD": 1.0, "WMOD": 1.0})
                mm = re.search(r'\bMATERIAL\s+"([^"]+)"', s)
                if mm:
                    d["MAT"] = mm.group(1)
                mm = re.search(r'\bSHAPE\s+"([^"]+)"', s)
                if mm:
                    d["SHAPE"] = mm.group(1)
                for key in ("D", "B", "MMOD", "WMOD", "AMOD", "A2MOD", "A3MOD", "JMOD", "I2MOD", "I3MOD"):
                    mm = re.search(r"\b" + key + r"\s+([\d.Ee+-]+)", s)
                    if mm:
                        d[key] = float(mm.group(1))
            elif s.startswith("SHELLPROP"):
                n = q(s)[0]
                d = self.shellprop.setdefault(n, {})
                for key in ("PROPTYPE", "MATERIAL", "MODELINGTYPE"):
                    mm = re.search(r"\b" + key + r'\s+"([^"]+)"', s)
                    if mm:
                        d[key] = mm.group(1)
                mm = re.search(r"(?:SLABTHICKNESS|WALLTHICKNESS)\s+([\d.Ee+-]+)", s)
                if mm:
                    d["T"] = float(mm.group(1))
                if "F11MOD" in s or "M11MOD" in s:
                    d["MODS"] = s
            elif sec == "MATERIAL PROPERTIES" and s.startswith("MATERIAL "):
                n = q(s)[0]
                d = self.mat[n]
                for key, pat in (("W", r"WEIGHTPERVOLUME\s+([\d.Ee+-]+)"), ("E", r"\bE\s+([\d.Ee+-]+)"),
                                 ("U", r"\bU\s+([\d.Ee+-]+)"), ("A", r"\bA\s+([\d.Ee+-]+)"),
                                 ("FC", r"\bFC\s+([\d.Ee+-]+)"), ("FM", r"\bFM\s+([\d.Ee+-]+)")):
                    mm = re.search(pat, s)
                    if mm:
                        d[key] = float(mm.group(1))
                mm = re.search(r'\bTYPE\s+"([^"]+)"', s)
                if mm:
                    d["TYPE"] = mm.group(1)
            elif s.startswith("LOADPATTERN"):
                n = q(s)[0]
                mm = re.search(r'\bTYPE\s+"([^"]+)"\s+SELFWEIGHT\s+([\d.Ee+-]+)', s)
                self.patterns[n] = {"type": mm.group(1), "sw": float(mm.group(2))}
            elif s.startswith("SEISMIC "):
                mm = re.search(r'DIR\s+"([^"]+)"', s)
                self.seismic[q(s)[0]] = mm.group(1).split() if mm else ["X"]
            elif s.startswith("POINTLOAD"):
                p, st = q(s)[:2]
                lc = re.search(r'\bLC\s+"([^"]+)"', s).group(1)
                assert re.search(r'\bTYPE\s+"FORCE"', s), s
                fz = {k: float(v) for k, v in re.findall(r"\b(FX|FY|FZ|MX|MY|MZ)\s+([\d.Ee+-]+)", s)}
                self.ptload.append((p, st, lc, fz))
            elif s.startswith("LINELOAD"):
                n, st = q(s)[:2]
                tp = re.search(r'\bTYPE\s+"(\w+)"', s).group(1)
                dr = re.search(r'\bDIR\s+"(\w+)"', s).group(1)
                lc = re.search(r'\bLC\s+"([^"]+)"', s).group(1)
                vals = {k: float(v) for k, v in re.findall(r"\b(FVAL|FSTART|FEND|RDSTART|RDEND|DSTART|DEND)\s+([\d.Ee+-]+)", s)}
                self.lnload.append((n, st, tp, dr, lc, vals))
            elif s.startswith(("AREALOAD", "SHELLLOAD")):
                n, st = q(s)[:2]
                tp = re.search(r'\bTYPE\s+"(\w+)"', s).group(1)
                dr = re.search(r'\bDIR\s+"(\w+)"', s).group(1)
                lc = re.search(r'\bLC\s+"([^"]+)"', s).group(1)
                v = float(re.search(r"FVAL\s+([\d.Ee+-]+)", s).group(1))
                self.arload.append((n, st, tp, dr, lc, v))
            elif s.startswith("LOADCASE"):
                n = q(s)[0]
                d = self.cases.setdefault(n, {"pats": []})
                mm = re.search(r'\bTYPE\s+"([^"]+)"', s)
                if mm:
                    d["type"] = mm.group(1)
                mm = re.search(r'LOADPAT\s+"([^"]+)"\s+SF\s+([\d.Ee+-]+)', s)
                if mm:
                    d["pats"].append((mm.group(1), float(mm.group(2))))
                mm = re.search(r'ACCEL\s+"(\w+)"\s+FUNC\s+"([^"]+)"\s+SF\s+([\d.Ee+-]+)', s)
                if mm:
                    assert "accel" not in d, ("espectro con dos direcciones", n)
                    d["accel"] = (mm.group(1), mm.group(2), float(mm.group(3)))
                mm = re.search(r"CONSTDAMP\s+([\d.Ee+-]+)", s)
                if mm:
                    d["damp"] = float(mm.group(1))
                mm = re.search(r"MAXMODES\s+(\d+)", s)
                if mm:
                    d["modes"] = int(mm.group(1))
                mm = re.search(r"ECCENRATIOTYPICAL\s+([\d.Ee+-]+)", s)
                if mm:
                    d["ecc"] = float(mm.group(1))
                mm = re.search(r'MODALCOMBO\s+"([^"]+)"', s)
                if mm:
                    d["modalcombo"] = mm.group(1)
            elif s.startswith("FUNCTION") and "TIMEVAL" in s:
                n = q(s)[0]
                vals = [float(v) for v in re.search(r'TIMEVAL\s+"([^"]+)"', s).group(1).split()]
                self.funcs[n] += list(zip(vals[0::2], vals[1::2]))
            elif s.startswith("COMBO "):
                n = q(s)[0]
                d = self.combos.setdefault(n, {"type": None, "items": []})
                mm = re.match(r'COMBO\s+"[^"]+"\s+TYPE\s+"([^"]+)"', s)
                if mm:
                    d["type"] = mm.group(1)
                mm = re.search(r'(LOADCASE|LOADCOMBO)\s+"([^"]+)"\s+SF\s+([\d.Ee+-]+)', s)
                if mm:
                    d["items"].append((mm.group(1), mm.group(2), float(mm.group(3))))
            elif s.startswith("GROUP ") and len(q(s)) >= 3:
                g, n, st = q(s)[:3]
                kind = re.match(r'GROUP\s+"[^"]+"\s+(\w+)', s).group(1)
                self.groups[g].append((kind, n, st))
            elif s.startswith("MASSSOURCELOAD"):
                t = q(s)
                self.mass["loads"].append((t[1], float(s.split()[-1])))
            elif s.startswith("MASSSOURCE "):
                self.mass["elements"] = 'INCLUDEELEMENTS "Yes"' in s
                self.mass["lateral"] = 'INCLUDELATERALMASS "Yes"' in s
                self.mass["vertical"] = 'INCLUDEVERTICALMASS "Yes"' in s
                self.mass["lump"] = 'LUMPATSTORIES "Yes"' in s
        # elevaciones de los pisos (la base trae ELEV; los demás, altura sobre el de abajo)
        self.elev = {}
        z = None
        for n, h, e in reversed(self.stories):
            z = e if e is not None else z + h
            self.elev[n] = z
        orden = [n for n, h, e in reversed(self.stories)]
        self.below = dict(zip(orden[1:], orden))

    def z(self, p, story, off):
        st = story
        for _ in range(off):
            st = self.below[st]
        return self.elev[st] - self.pts[p][2]


# ======================================================================= utilidades
def juntar(vals, tol, span_max=None, peso=None):
    """Junta valores que quedan a menos de tol (en cadena). Si una cadena abarca más de span_max se parte en su
    hueco más grande. El representante es el valor del grupo que usan más objetos (peso); si empatan, el más
    cercano a la mitad del grupo (prefiere los redondos a mm). Así se mueve lo que menos objetos tiene.
    Devuelve {valor: representante} y los grupos de más de un valor."""
    peso = peso or {}
    span_max = 1.25 * tol if span_max is None else span_max
    vals = sorted(set(vals))
    cadenas, act = [], [vals[0]]
    for v in vals[1:]:
        if v - act[-1] < tol:
            act.append(v)
        else:
            cadenas.append(act)
            act = [v]
    cadenas.append(act)
    grupos = []
    while cadenas:
        g = cadenas.pop()
        if len(g) > 1 and g[-1] - g[0] > span_max:
            i = max(range(len(g) - 1), key=lambda k: g[k + 1] - g[k])
            cadenas += [g[:i + 1], g[i + 1:]]
        else:
            grupos.append(g)
    grupos.sort()
    rep = {}
    for g in grupos:
        mid = (g[0] + g[-1]) / 2
        r = min(g, key=lambda v: (-peso.get(v, 0), round(abs(v - mid), 4), abs(v * 1000 - round(v * 1000)) > 1e-6))
        for v in g:
            rep[v] = r
    return rep, [g for g in grupos if len(g) > 1]


def refinar(lineas, h):
    out = [lineas[0]]
    for a, b in zip(lineas, lineas[1:]):
        n = max(1, math.ceil((b - a) / h - 1e-9))
        for k in range(1, n + 1):
            out.append(round(a + (b - a) * k / n, 5))
    return out


def dentro(x, y, poly):
    c = False
    n = len(poly)
    for i in range(n):
        x1, y1 = poly[i]
        x2, y2 = poly[(i + 1) % n]
        if (y1 > y) != (y2 > y) and x < (x2 - x1) * (y - y1) / (y2 - y1) + x1:
            c = not c
    return c


def rangos(nums):
    nums = sorted(set(nums))
    out, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        if j - i >= 2:
            out.append(f"{nums[i]} TO {nums[j]}")
        else:
            out += [str(v) for v in nums[i:j + 1]]
        i = j + 1
    return out


def lista(nums, pref="", cola="", ancho=78):
    """Lista de STAAD con rangos: renglones de ≤ ancho, con ' -' de continuación; pref al inicio, cola al final."""
    lines, act = [], pref.rstrip()
    for tk in rangos(nums):
        if act and len(act) + 1 + len(tk) > ancho - 2:
            lines.append(act + " -")
            act = tk
        else:
            act = (act + " " + tk).strip()
    if cola:
        if len(act) + 1 + len(cola) > ancho:
            lines.append(act + " -")
            act = cola
        else:
            act = act + " " + cola
    lines.append(act)
    return lines


def renglones(tokens, sep=" ", ancho=78):
    """Junta tokens en renglones de ≤ ancho (para datos que STAAD separa con ';')."""
    out, act = [], ""
    for tk in tokens:
        if act and len(act) + len(sep) + len(tk) > ancho:
            out.append(act)
            act = tk
        else:
            act = (act + sep + tk) if act else tk
    if act:
        out.append(act)
    return out


def f(v, nd=5):
    s = f"{v:.{nd}f}".rstrip("0").rstrip(".")
    return "0" if s in ("-0", "") else s


def nombre_staad(s, pref="_", maxlen=24):
    s = re.sub(r"[^A-Za-z0-9]+", "_", ascii(s)).strip("_").upper()
    return (pref + s)[:maxlen]


def ascii(s):
    tr = str.maketrans("áéíóúÁÉÍÓÚñÑüÜ", "aeiouAEIOUnNuU")
    return re.sub(r"[^A-Za-z0-9 .,+\-/=()#]", "", s.translate(tr))


def remuestrear(datos):
    """Función de espectro de ETABS -> ~80 pares (T, a) para STAAD, sin el periodo 0. Devuelve también el error
    máximo relativo contra los puntos de ETABS."""
    datos = sorted(datos)
    T0, Tmax = datos[0][0], datos[-1][0]
    Ts = [0.01 * i for i in range(0, 21)] + [0.2 + 0.05 * i for i in range(1, 17)] + \
        [1.0 + 0.1 * i for i in range(1, 31)] + [4.0 + 0.5 * i for i in range(1, 13)]
    Ts = sorted({round(t, 3) for t in Ts if T0 - 1e-9 <= t <= Tmax + 1e-9} | {T0, Tmax})

    def interp(tab, t):
        if t <= tab[0][0]:
            return tab[0][1]
        for (t0, a0), (t1, a1) in zip(tab, tab[1:]):
            if t0 <= t <= t1:
                return a0 + (a1 - a0) * (t - t0) / (t1 - t0) if t1 > t0 else a0
        return tab[-1][1]

    out = [(t, interp(datos, t)) for t in Ts if t > 0]   # STAAD: periodos > 0 (abajo del primero toma ese valor)
    err = max(abs(interp(out, t) - a) / max(a, 1e-9) for t, a in datos if t >= out[0][0])
    return out, err


def area_poligono(P):
    """Área de un polígono plano en 3D (método de Newell)."""
    nx = ny = nz = 0.0
    for (x1, y1, z1), (x2, y2, z2) in zip(P, P[1:] + P[:1]):
        nx += (y1 - y2) * (z1 + z2)
        ny += (z1 - z2) * (x1 + x2)
        nz += (x1 - x2) * (y1 + y2)
    return 0.5 * math.sqrt(nx * nx + ny * ny + nz * nz)


def calidad(P):
    """Relación de forma de una placa: lado mayor² / área (rectángulo a×b: a/b); triángulo: lado mayor² / (2·área)
    (equilátero 1.15, rectángulo isósceles 2)."""
    lados = [math.dist(a, b) for a, b in zip(P, P[1:] + P[:1])]
    A = area_poligono([tuple(p) + (0.0,) * (3 - len(p)) for p in P])
    if A < 1e-12:
        return float("inf")
    return max(lados) ** 2 / (A * (2 if len(P) == 3 else 1))


def convexo(P):
    s = None
    for i in range(len(P)):
        (x1, y1), (x2, y2), (x3, y3) = P[i - 1], P[i], P[(i + 1) % len(P)]
        c = (x2 - x1) * (y3 - y2) - (y2 - y1) * (x3 - x2)
        if abs(c) < 1e-12:
            return False
        if s is None:
            s = c > 0
        elif (c > 0) != s:
            return False
    return True


def angulo_max(P):
    """Ángulo interior máximo (grados) de un polígono plano en 2D."""
    out = 0.0
    for i in range(len(P)):
        (x1, y1), (x2, y2), (x3, y3) = P[i - 1], P[i], P[(i + 1) % len(P)]
        u, v = (x1 - x2, y1 - y2), (x3 - x2, y3 - y2)
        cu, cv = math.hypot(*u), math.hypot(*v)
        out = max(out, math.degrees(math.acos(max(-1.0, min(1.0, (u[0] * v[0] + u[1] * v[1]) / (cu * cv))))))
    return out


def partir_celda(anillo, esquinas, centro):
    """Celda rectangular con nodos de más en sus lados (anillo en sentido antihorario, esquinas = índices de las 4
    esquinas). Sin nodos de más: un cuadrilátero. Con uno: cuadrilátero + triángulo (el reparto con mejor forma).
    Con más: abanico desde el centro, juntando de a dos los triángulos de cada esquina cuando quedan bien."""
    n = len(anillo)
    if n == 4:
        return [anillo]
    if n == 5:
        h = next(i for i in range(5) if i not in esquinas)
        r = anillo[h:] + anillo[:h]          # r[0] = el nodo de más; r[1] y r[4] sus vecinos en el lado
        ops = [[[r[0], r[1], r[2], r[3]], [r[3], r[4], r[0]]],
               [[r[4], r[0], r[2], r[3]], [r[0], r[1], r[2]]]]
        ops = [o for o in ops if convexo(o[0])]
        return min(ops, key=lambda o: (max(angulo_max(e) for e in o) > ANG_MAX, max(calidad(e) for e in o)))
    tri = [[centro, anillo[i], anillo[(i + 1) % n]] for i in range(n)]
    usado = [False] * n
    out = []
    for j in esquinas:
        a, b = (j - 1) % n, j
        if usado[a] or usado[b]:
            continue
        q = [centro, anillo[(j - 1) % n], anillo[j], anillo[(j + 1) % n]]
        if convexo(q) and angulo_max(q) <= ANG_MAX and calidad(q) <= max(calidad(tri[a]), calidad(tri[b])) * 1.5:
            out.append(q)
            usado[a] = usado[b] = True
    out += [t for i, t in enumerate(tri) if not usado[i]]
    return out


# ======================================================================= conversión
def convertir(e2k_path, std_path, fuerzas_json=None):
    m = E2K(e2k_path)
    rep = {"avisos": []}
    aviso = rep["avisos"].append

    # ---------- objetos que existen (con asignación)
    lineas = {}
    for (n, st), d in m.lasg.items():
        if n not in m.lns or "SECTION" not in d:
            continue
        tipo, p1, p2, off = m.lns[n]
        lineas[(n, st)] = dict(tipo=tipo, p1=p1, p2=p2, off=off, sec=d["SECTION"], pier=d.get("PIER"),
                               card=d.get("CARDINALPT", 10))
    areas = {}
    for (n, st), d in m.aasg.items():
        if n not in m.areas:
            continue
        tipo, ps, offs = m.areas[n]
        areas[(n, st)] = dict(tipo=tipo, ps=ps, offs=offs, sec=d.get("SECTION"), pier=d.get("PIER"),
                              diaph=d.get("DIAPH"), opening=d.get("OPENING", False))
        if d.get("OFFSET_RIGIDO"):
            aviso(f"área {n} ({st}) con desfase de rigidez: en STAAD va en el plano de sus nodos")
        if tipo not in ("PANEL", "FLOOR") and not d.get("OPENING"):
            aviso(f"área {n} ({st}) tipo {tipo} sin equivalente: se omite")

    # ---------- líneas de malla en planta (juntadas) y alturas
    xs, ys, zs = Counter(), Counter(), set()   # cuántos objetos usan cada x y cada y
    for (n, st), o in lineas.items():
        ps = ((o["p1"], 0), (o["p2"], o["off"]))
        xs.update({m.pts[p][0] for p, of in ps}); ys.update({m.pts[p][1] for p, of in ps})
        zs.update(round(m.z(p, st, of), 4) for p, of in ps)
    for (n, st), o in areas.items():
        ps = list(zip(o["ps"], o["offs"]))
        xs.update({m.pts[p][0] for p, of in ps}); ys.update({m.pts[p][1] for p, of in ps})
        zs.update(round(m.z(p, st, of), 4) for p, of in ps)
    for (p, st), d in m.pasg.items():
        if p in m.pts and ("DIAPH" in d or "RESTRAINT" in d):
            xs[m.pts[p][0]] += 0; ys[m.pts[p][1]] += 0
    for p, st, lc, fz in m.ptload:
        xs[m.pts[p][0]] += 0; ys[m.pts[p][1]] += 0
    rx, gx = juntar(list(xs), TOL_JUNTA, peso=xs)
    ry, gy = juntar(list(ys), TOL_JUNTA, peso=ys)
    rep["x_juntadas"] = gx
    rep["y_juntadas"] = gy
    rep["movimiento_max_m"] = max([abs(v - r) for v, r in list(rx.items()) + list(ry.items())] or [0])
    X = lambda v: round(rx[v], 4)   # todo a 4 decimales, igual que las claves de los nodos
    Y = lambda v: round(ry[v], 4)
    XL = refinar(sorted({round(v, 4) for v in rx.values()}), H)
    YL = refinar(sorted({round(v, 4) for v in ry.values()}), H)
    ZL = refinar(sorted(zs), H)

    def entre(lin, a, b):
        lo, hi = min(a, b), max(a, b)
        return [v for v in lin if lo - 1e-6 <= v <= hi + 1e-6]

    def clave(x, y, z):
        return (round(x, 4), round(y, 4), round(z, 4))

    nodos = {}

    def nodo(x, y, z):
        k = clave(x, y, z)
        nodos.setdefault(k, None)
        return k

    if MALLA == "global":
        # ---------- placas de muros
        placas = []
        for (n, st), o in sorted(areas.items()):
            if o["tipo"] != "PANEL":
                continue
            pts = [(X(m.pts[p][0]), Y(m.pts[p][1]), round(m.z(p, st, of), 4)) for p, of in zip(o["ps"], o["offs"])]
            xs_ = sorted({p[0] for p in pts}); ys_ = sorted({p[1] for p in pts}); zs_ = sorted({p[2] for p in pts})
            if len(pts) != 4 or len(zs_) != 2 or (len(xs_) == 1) == (len(ys_) == 1):
                aviso(f"muro {n} ({st}) no es un rectángulo vertical tras juntar líneas: se omite")
                continue
            z0, z1 = zs_
            if len(ys_) == 1:
                c, s0, s1, ss = ys_[0], xs_[0], xs_[-1], XL
                P = (lambda c: (lambda s, z: (s, c, z)))(c)
            else:
                c, s0, s1, ss = xs_[0], ys_[0], ys_[-1], YL
                P = (lambda c: (lambda s, z: (c, s, z)))(c)
            S = entre(ss, s0, s1)
            Z = entre(ZL, z0, z1)
            for a, b in zip(S, S[1:]):
                for za, zb in zip(Z, Z[1:]):
                    ks = [nodo(*P(a, za)), nodo(*P(b, za)), nodo(*P(b, zb)), nodo(*P(a, zb))]
                    placas.append(dict(nodes=ks, sec=o["sec"], obj=n, st=st, pier=o["pier"], kind="muro"))

        # ---------- placas de losas
        huecos = defaultdict(list)
        for (n, st), o in areas.items():
            if o["opening"]:
                huecos[st].append([(X(m.pts[p][0]), Y(m.pts[p][1])) for p in o["ps"]])
        for (n, st), o in sorted(areas.items()):
            if o["tipo"] != "FLOOR" or o["opening"]:
                continue
            z = round(m.elev[st], 4)
            assert all(of == 0 and abs(m.pts[p][2]) < 1e-9 for p, of in zip(o["ps"], o["offs"])), ("losa inclinada", n)
            poly = [(X(m.pts[p][0]), Y(m.pts[p][1])) for p in o["ps"]]
            bx = entre(XL, min(p[0] for p in poly), max(p[0] for p in poly))
            by = entre(YL, min(p[1] for p in poly), max(p[1] for p in poly))
            n_el = 0
            for xa, xb in zip(bx, bx[1:]):
                for ya, yb in zip(by, by[1:]):
                    cx, cy = (xa + xb) / 2, (ya + yb) / 2
                    if not dentro(cx, cy, poly) or any(dentro(cx, cy, h) for h in huecos[st]):
                        continue
                    ks = [nodo(xa, ya, z), nodo(xb, ya, z), nodo(xb, yb, z), nodo(xa, yb, z)]
                    placas.append(dict(nodes=ks, sec=o["sec"], obj=n, st=st, pier=None, kind="losa", diaph=o["diaph"]))
                    n_el += 1
            if n_el == 0:
                aviso(f"losa {n} ({st}) sin elementos")

        # ---------- barras (vigas partidas en las líneas de malla, columnas en las alturas)
        barras = []
        for (n, st), o in sorted(lineas.items()):
            p1, p2 = o["p1"], o["p2"]
            A = (X(m.pts[p1][0]), Y(m.pts[p1][1]), round(m.z(p1, st, 0), 4))
            B = (X(m.pts[p2][0]), Y(m.pts[p2][1]), round(m.z(p2, st, o["off"]), 4))
            Ltot = math.dist(A, B)
            if Ltot < 1e-6:
                aviso(f"barra {n} ({st}) de largo cero tras juntar líneas: se omite")
                continue
            dx, dy, dz = (abs(A[i] - B[i]) > 1e-6 for i in range(3))
            if dx and not dy and not dz:
                cortes = [(v, A[1], A[2]) for v in entre(XL, A[0], B[0])]
            elif dy and not dx and not dz:
                cortes = [(A[0], v, A[2]) for v in entre(YL, A[1], B[1])]
            elif dz and not dx and not dy:
                cortes = [(A[0], A[1], v) for v in entre(ZL, A[2], B[2])]
            else:
                cortes = [A, B]
                aviso(f"barra {n} ({st}) inclinada: no se parte")
            cortes = sorted(set(cortes), key=lambda p: math.dist(A, p))
            invertida = o["tipo"] == "COLUMN" and A[2] > B[2]   # columnas de abajo hacia arriba
            if invertida:
                cortes = cortes[::-1]
                A, B = B, A
            for a, b in zip(cortes, cortes[1:]):
                barras.append(dict(a=nodo(*a), b=nodo(*b), sec=o["sec"], obj=n, st=st, tipo=o["tipo"], card=o["card"],
                                   pier=o["pier"], s0=math.dist(A, a), s1=math.dist(A, b), L=Ltot, invertida=invertida))

    else:
        placas, barras = [], []
        huecos = defaultdict(list)
        for (n, st), o in areas.items():
            if o["opening"]:
                huecos[st].append([(round(X(m.pts[p][0]), 4), round(Y(m.pts[p][1]), 4)) for p in o["ps"]])

        def seg3(a, b):
            d = [i for i in range(3) if abs(a[i] - b[i]) > 1e-9]
            if len(d) != 1:
                return None
            i = d[0]
            return (i, tuple(round(a[j], 4) for j in range(3) if j != i), round(min(a[i], b[i]), 4),
                    round(max(a[i], b[i]), 4))

        def punto(i, fijos, t):
            p = list(fijos)
            p.insert(i, t)
            return tuple(p)

        caras, segs = [], []
        for (n, st), o in sorted(areas.items()):
            if o["tipo"] == "PANEL":
                pts = [clave(X(m.pts[p][0]), Y(m.pts[p][1]), m.z(p, st, of)) for p, of in zip(o["ps"], o["offs"])]
                xs_ = sorted({p[0] for p in pts}); ys_ = sorted({p[1] for p in pts}); zs_ = sorted({p[2] for p in pts})
                if len(pts) != 4 or len(zs_) != 2 or (len(xs_) == 1) == (len(ys_) == 1):
                    aviso(f"muro {n} ({st}) no es un rectángulo vertical tras juntar líneas: se omite")
                    continue
                z0, z1 = zs_
                if len(ys_) == 1:
                    cara = dict(kind="muro", eje=0, c=ys_[0], s0=xs_[0], s1=xs_[-1], z0=z0, z1=z1)
                    a3 = (lambda c: (lambda u, v: (u, c, v)))(ys_[0])
                else:
                    cara = dict(kind="muro", eje=1, c=xs_[0], s0=ys_[0], s1=ys_[-1], z0=z0, z1=z1)
                    a3 = (lambda c: (lambda u, v: (c, u, v)))(xs_[0])
                cara.update(a3=a3, a2=(lambda p: (p[0], p[2])) if len(ys_) == 1 else (lambda p: (p[1], p[2])),
                            sec=o["sec"], obj=n, st=st, pier=o["pier"])
                caras.append(cara)
                c0, c1 = cara["s0"], cara["s1"]
                for a, b in (((c0, z0), (c1, z0)), ((c0, z1), (c1, z1)), ((c0, z0), (c0, z1)), ((c1, z0), (c1, z1))):
                    segs.append(seg3(a3(*a), a3(*b)))
            elif o["tipo"] == "FLOOR" or o["opening"]:
                z = round(m.elev[st], 4)
                assert all(of == 0 and abs(m.pts[p][2]) < 1e-9 for p, of in zip(o["ps"], o["offs"])), ("losa inclinada", n)
                poly = [(round(X(m.pts[p][0]), 4), round(Y(m.pts[p][1]), 4)) for p in o["ps"]]
                for a, b in zip(poly, poly[1:] + poly[:1]):
                    sg = seg3(a + (z,), b + (z,))
                    if sg:
                        segs.append(sg)
                if not o["opening"]:
                    caras.append(dict(kind="losa", z=z, poly=poly, huecos=huecos[st], a3=(lambda z: (lambda u, v: (u, v, z)))(z),
                                      a2=lambda p: (p[0], p[1]),
                                      sec=o["sec"], obj=n, st=st, pier=None, diaph=o["diaph"]))
        geo_barras = []
        for (n, st), o in sorted(lineas.items()):
            p1, p2 = o["p1"], o["p2"]
            A = clave(X(m.pts[p1][0]), Y(m.pts[p1][1]), m.z(p1, st, 0))
            B = clave(X(m.pts[p2][0]), Y(m.pts[p2][1]), m.z(p2, st, o["off"]))
            if math.dist(A, B) < 1e-6:
                aviso(f"barra {n} ({st}) de largo cero tras juntar líneas: se omite")
                continue
            sg = seg3(A, B)
            if sg is None:
                aviso(f"barra {n} ({st}) inclinada: no se parte")
            else:
                segs.append(sg)
            geo_barras.append((n, st, o, A, B))

        # puntos duros: extremos de todo y cruces entre segmentos (vigas, orillas de muros y de losas, columnas)
        duros = set()
        for i, fj, lo, hi in segs:
            duros.add(punto(i, fj, lo))
            duros.add(punto(i, fj, hi))
        por_eje = defaultdict(list)
        for sg in segs:
            por_eje[sg[0]].append(sg)
        for i in range(3):
            for j in range(i + 1, 3):
                k = 3 - i - j
                oi = [a for a in range(3) if a != i]
                oj = [a for a in range(3) if a != j]
                cub = defaultdict(list)
                for sg in por_eje[j]:
                    cub[sg[1][oj.index(k)]].append((sg[1][oj.index(i)], sg))
                for v in cub.values():
                    v.sort()
                for sg in por_eje[i]:
                    kv, aj = sg[1][oi.index(k)], sg[1][oi.index(j)]
                    lst = cub.get(kv)
                    if not lst:
                        continue
                    import bisect as _b
                    a = _b.bisect_left(lst, (sg[2] - 1e-6,))
                    while a < len(lst) and lst[a][0] <= sg[3] + 1e-6:
                        bi, sj = lst[a]
                        if sj[2] - 1e-6 <= aj <= sj[3] + 1e-6:
                            p = [0.0, 0.0, 0.0]
                            p[i], p[j], p[k] = bi, aj, kv
                            duros.add(tuple(round(t, 4) for t in p))
                        a += 1
        for (p, st), d in m.pasg.items():
            if "DIAPH" in d and p in m.pts:
                duros.add(clave(X(m.pts[p][0]), Y(m.pts[p][1]), m.elev[st] - m.pts[p][2]))
        for p, st, lc, fz in m.ptload:
            duros.add(clave(X(m.pts[p][0]), Y(m.pts[p][1]), m.elev[st] - m.pts[p][2]))
        duros_z, duros_y, duros_x = defaultdict(list), defaultdict(list), defaultdict(list)
        for d in duros:
            duros_z[d[2]].append(d)
            duros_y[d[1]].append(d)
            duros_x[d[0]].append(d)

        def en_borde(x, y, poly):
            for (x1, y1), (x2, y2) in zip(poly, poly[1:] + poly[:1]):
                if min(x1, x2) - 1e-6 <= x <= max(x1, x2) + 1e-6 and min(y1, y2) - 1e-6 <= y <= max(y1, y2) + 1e-6:
                    return True
            return False

        def propias(duras, lo, hi):
            return sorted({round(v, 4) for v in duras if lo - 1e-6 <= v <= hi + 1e-6} | {round(lo, 4), round(hi, 4)})

        # retícula común a todo el modelo: cada línea a cada H se pega al eje real más cercano si está a menos
        # de DELTA·H, para que dos caras vecinas no queden con líneas a 2 cm una de otra
        def reticula_global(vals):
            vals = sorted(vals)
            out = []
            for k in range(math.floor(vals[0] / H) - 1, math.ceil(vals[-1] / H) + 2):
                l = k * H
                j = bisect.bisect_left(vals, l)
                cerca = [v for v in vals[max(0, j - 1):j + 1] if abs(v - l) < DELTA * H]
                out.append(round(min(cerca, key=lambda v: abs(v - l)) if cerca else l, 4))
            return sorted(set(out))

        import bisect
        RET = {0: reticula_global({d[0] for d in duros}), 1: reticula_global({d[1] for d in duros})}

        def lineas_cara(duras, eje):
            """Líneas propias (duras) + la retícula común que no quede pegada a una propia."""
            lo, hi = duras[0], duras[-1]
            ret = [r for r in RET[eje] if lo + 1e-6 < r < hi - 1e-6]
            ret = [r for r in ret if min(abs(r - d) for d in duras) < 1e-6 or min(abs(r - d) for d in duras) >= DELTA * H - 1e-9]
            return sorted(set(duras) | set(ret))

        celdas = []
        for cara in caras:
            if cara["kind"] == "losa":
                poly, z = cara["poly"], cara["z"]
                pts = [d for d in duros_z.get(z, []) if dentro(d[0], d[1], poly) or en_borde(d[0], d[1], poly)]
                xs_ = [p[0] for p in poly]; ys_ = [p[1] for p in poly]
                du = propias([d[0] for d in pts] + xs_, min(xs_), max(xs_))
                dv = propias([d[1] for d in pts] + ys_, min(ys_), max(ys_))
                U = lineas_cara(du, 0)
                V = lineas_cara(dv, 1)
                n_el = 0
                for ua, ub in zip(U, U[1:]):
                    for va, vb in zip(V, V[1:]):
                        cx, cy = (ua + ub) / 2, (va + vb) / 2
                        if not dentro(cx, cy, poly) or any(dentro(cx, cy, h_) for h_ in cara["huecos"]):
                            continue
                        celdas.append((cara, ua, ub, va, vb))
                        n_el += 1
                if n_el == 0:
                    aviso(f"losa {cara['obj']} ({cara['st']}) sin elementos")
            else:
                if cara["eje"] == 0:
                    pts = [d for d in duros_y.get(cara["c"], []) if cara["s0"] - 1e-6 <= d[0] <= cara["s1"] + 1e-6
                           and cara["z0"] - 1e-6 <= d[2] <= cara["z1"] + 1e-6]
                    us = [d[0] for d in pts]
                else:
                    pts = [d for d in duros_x.get(cara["c"], []) if cara["s0"] - 1e-6 <= d[1] <= cara["s1"] + 1e-6
                           and cara["z0"] - 1e-6 <= d[2] <= cara["z1"] + 1e-6]
                    us = [d[1] for d in pts]
                du = propias(us, cara["s0"], cara["s1"])
                V0 = entre(ZL, cara["z0"], cara["z1"])
                U = lineas_cara(du, cara["eje"])
                V = V0
                for ua, ub in zip(U, U[1:]):
                    for va, vb in zip(V, V[1:]):
                        celdas.append((cara, ua, ub, va, vb))
        for cara, ua, ub, va, vb in celdas:
            for u, v in ((ua, va), (ub, va), (ub, vb), (ua, vb)):
                nodo(*cara["a3"](u, v))
        for n, st, o, A, B in geo_barras:
            nodo(*A)
            nodo(*B)
        import bisect
        idx = defaultdict(list)

        def indexar():
            idx.clear()
            for k in nodos:
                idx[(0, k[1], k[2])].append(k[0])
                idx[(1, k[0], k[2])].append(k[1])
                idx[(2, k[0], k[1])].append(k[2])
            for v in idx.values():
                v.sort()

        indexar()

        def en_lado(a, b):
            """Nodos que quedan estrictamente dentro del lado a–b (alineado a un eje), en orden de a a b."""
            i = next(t for t in range(3) if abs(a[t] - b[t]) > 1e-9)
            fj = tuple(a[t] for t in range(3) if t != i)
            lst = idx.get((i,) + fj, [])
            lo, hi = sorted((a[i], b[i]))
            vals = lst[bisect.bisect_right(lst, lo + 1e-6):bisect.bisect_left(lst, hi - 1e-6)]
            if a[i] > b[i]:
                vals = vals[::-1]
            return [punto(i, fj, t) for t in vals]

        def lados_largos(ua, ub, va, vb):
            """Celda delgada (más de 4:1): sus dos lados largos en 2D, (de, a) cada uno, y el eje que corre a lo largo."""
            w, h = ub - ua, vb - va
            if max(w, h) <= 4 * min(w, h):
                return None
            if w >= h:
                return ((ua, va), (ub, va)), ((ua, vb), (ub, vb)), 0
            return ((ua, va), (ua, vb)), ((ub, va), (ub, vb)), 1

        # tiras delgadas: se parten en escalera a lo largo (pasos de ≤ TIRA veces su ancho) y lo que llega a un
        # lado largo se pasa al otro; las celdas vecinas reciben esos nodos como transición
        for _ in range(30):
            nuevos = 0
            for cara, ua, ub, va, vb in celdas:
                ll = lados_largos(ua, ub, va, vb)
                if not ll:
                    continue
                (a1, b1), (a2_, b2), ej = ll
                a3, a2f = cara["a3"], cara["a2"]
                pos = []
                for a, b in ((a1, b1), (a2_, b2)):
                    pos.append({round(a2f(p)[ej], 4) for p in en_lado(clave(*a3(*a)), clave(*a3(*b)))})
                grueso = min(ub - ua, vb - va)
                todas = sorted(pos[0] | pos[1] | {round(a1[ej], 4), round(b1[ej], 4)})
                extra = set()
                for t0, t1 in zip(todas, todas[1:]):
                    k = math.ceil((t1 - t0) / (TIRA * grueso) - 1e-9)
                    extra |= {round(t0 + (t1 - t0) * i / k, 4) for i in range(1, k)}
                for (a, b), falta in (((a1, b1), (pos[1] | extra) - pos[0]), ((a2_, b2), (pos[0] | extra) - pos[1])):
                    for t in falta:
                        q = (t, a[1]) if ej == 0 else (a[0], t)
                        k = clave(*a3(*q))
                        if k not in nodos:
                            nodo(*k)
                            nuevos += 1
            if not nuevos:
                break
            indexar()
        else:
            aviso("tiras delgadas: no se terminó de pasar nodos de un lado al otro")

        n_trans = 0
        n_escalera = 0
        for cara, ua, ub, va, vb in celdas:
            a3 = cara["a3"]
            c2 = [(ua, va), (ub, va), (ub, vb), (ua, vb)]
            c3 = [clave(*a3(u, v)) for u, v in c2]
            anillo3, esq = [], []
            for t in range(4):
                esq.append(len(anillo3))
                anillo3.append(c3[t])
                anillo3 += en_lado(c3[t], c3[(t + 1) % 4])
            # a 2D de la cara
            if cara["kind"] == "losa":
                a2 = lambda p: (p[0], p[1])
            elif cara["eje"] == 0:
                a2 = lambda p: (p[0], p[2])
            else:
                a2 = lambda p: (p[1], p[2])
            anillo2 = [a2(p) for p in anillo3]
            cen2 = ((ua + ub) / 2, (va + vb) / 2)
            de2a3 = dict(zip(anillo2, anillo3))
            elems = None
            ll = lados_largos(ua, ub, va, vb)
            if ll and len(anillo2) > 4:
                (a1, b1), (a2_, b2), ej = ll
                p1 = sorted({round(p[ej], 4) for p in anillo2 if abs(p[1 - ej] - a1[1 - ej]) < 1e-6})
                p2 = sorted({round(p[ej], 4) for p in anillo2 if abs(p[1 - ej] - a2_[1 - ej]) < 1e-6})
                if p1 == p2 and len(anillo2) == 2 * len(p1):      # escalera: nada en los lados cortos
                    w0, w1 = a1[1 - ej], a2_[1 - ej]
                    mk = (lambda t, w: (t, w)) if ej == 0 else (lambda t, w: (w, t))
                    elems = [[mk(t0, w0), mk(t1, w0), mk(t1, w1), mk(t0, w1)] for t0, t1 in zip(p1, p1[1:])]
                    if ej == 1:
                        elems = [e[::-1] for e in elems]
                    n_escalera += 1
            if elems is None:
                elems = partir_celda(anillo2, esq, cen2)
            if len(anillo2) > 4:
                n_trans += 1
            for e in elems:
                ks = [de2a3[p] if p in de2a3 else nodo(*a3(*p)) for p in e]
                d = dict(nodes=ks, sec=cara["sec"], obj=cara["obj"], st=cara["st"], pier=cara["pier"], kind=cara["kind"])
                if cara["kind"] == "losa":
                    d["diaph"] = cara["diaph"]
                placas.append(d)
        rep["celdas_con_transicion"] = n_trans
        rep["tiras_en_escalera"] = n_escalera

        def area2(P):
            return abs(sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(P, P[1:] + P[:1]))) / 2

        suma = defaultdict(float)
        for pl in placas:
            suma[(pl["obj"], pl["st"])] += area_poligono(pl["nodes"])
        malas = []
        for cara in caras:
            if cara["kind"] == "muro":
                A = (cara["s1"] - cara["s0"]) * (cara["z1"] - cara["z0"])
            else:
                A = area2(cara["poly"]) - sum(area2(h_) for h_ in cara["huecos"]
                                              if dentro(sum(p[0] for p in h_) / len(h_), sum(p[1] for p in h_) / len(h_), cara["poly"]))
            if abs(suma[(cara["obj"], cara["st"])] - A) > 1e-4 * max(A, 1):
                malas.append((cara["obj"], cara["st"], round(A, 4), round(suma[(cara["obj"], cara["st"])], 4)))
        rep["caras_con_area_distinta"] = malas
        # barras partidas en todos los nodos que caen sobre ellas
        for n, st, o, A, B in geo_barras:
            Ltot = math.dist(A, B)
            if seg3(A, B) is None:
                cortes = [A, B]
            else:
                cortes = [A] + en_lado(A, B) + [B]
            invertida = o["tipo"] == "COLUMN" and A[2] > B[2]
            if invertida:
                cortes = cortes[::-1]
                A, B = B, A
            for a, b in zip(cortes, cortes[1:]):
                barras.append(dict(a=nodo(*a), b=nodo(*b), sec=o["sec"], obj=n, st=st, tipo=o["tipo"], card=o["card"],
                                   pier=o["pier"], s0=math.dist(A, a), s1=math.dist(A, b), L=Ltot, invertida=invertida))

    # ---------- numeración
    orden = sorted(nodos, key=lambda k: (k[2], k[1], k[0]))
    for i, k in enumerate(orden, 1):
        nodos[k] = i
    for i, b in enumerate(barras, 1):
        b["id"] = i
    assert len(barras) < 10000
    nm = 10001
    for pl in placas:
        if pl["kind"] == "muro":
            pl["id"] = nm
            nm += 1
    assert nm < 50001
    nm = 50001
    for pl in placas:
        if pl["kind"] == "losa":
            pl["id"] = nm
            nm += 1
    placa_id = {pl["id"]: pl for pl in placas}

    def area_pl(pl):
        return area_poligono(pl["nodes"])

    # ---------- revisión de la malla: nodos colgados en lados de placas o de barras, placas repetidas
    por_linea = defaultdict(list)
    for k in nodos:
        por_linea[("x", k[1], k[2])].append(k[0])
        por_linea[("y", k[0], k[2])].append(k[1])
        por_linea[("z", k[0], k[1])].append(k[2])
    for v in por_linea.values():
        v.sort()
    import bisect

    def colgados(a, b):
        for eje, i in (("x", 0), ("y", 1), ("z", 2)):
            otros = [j for j in range(3) if j != i]
            if all(abs(a[j] - b[j]) < 1e-9 for j in otros):
                key = (eje,) + tuple(a[j] for j in otros)
                lst = por_linea[key]
                lo, hi = sorted((a[i], b[i]))
                return bisect.bisect_right(lst, hi - 1e-6) - bisect.bisect_left(lst, lo + 1e-6)
        return 0

    n_colg = sum(colgados(pl["nodes"][i], pl["nodes"][(i + 1) % len(pl["nodes"])]) for pl in placas
                 for i in range(len(pl["nodes"])))
    n_colg += sum(colgados(b["a"], b["b"]) for b in barras)
    rep["nodos_colgados"] = n_colg
    firmas = defaultdict(list)
    for pl in placas:
        firmas[frozenset(pl["nodes"])].append(pl["obj"])
    rep["placas_repetidas"] = [v for v in firmas.values() if len(v) > 1]
    def forma(pl):
        P = pl["nodes"]
        lados = [math.dist(a, b) for a, b in zip(P, P[1:] + P[:1])]
        return max(lados) ** 2 / (area_pl(pl) * (2 if len(P) == 3 else 1))

    asp = [forma(pl) for pl in placas]
    rep["relacion_aspecto"] = dict(max=round(max(asp), 1), mayores_a_4=sum(a > 4 for a in asp),
                                   mayores_a_10=sum(a > 10 for a in asp), total=len(asp),
                                   triangulos=sum(1 for pl in placas if len(pl["nodes"]) == 3))

    # ---------- materiales y propiedades
    mats = OrderedDict()
    cortos = {"Concreto f'c=250kg/cm2. Clase 1A": "CONC250", "Concreto f'c=200kg/cm2. Clase 2": "CONC200",
              "Tabique rojo recocido f'm=20kg/cm2": "TABIQUE",
              "Concreto f'c=250kg/cm2. Clase 1A (LR-30 NP equiv)": "LR30NP",
              "Concreto f'c=250kg/cm2. Clase 1A (LR-30 equiv)": "LR30"}

    def mat_staad(nombre_etabs, wmod=1.0):
        d = m.mat[nombre_etabs]
        base = cortos.get(nombre_etabs) or nombre_staad(nombre_etabs, "", 12)
        nombre = base if abs(wmod - 1) < 1e-9 else f"{base}_W{int(round(wmod * 1000)):03d}"
        mats[nombre] = dict(E=d["E"] / 1000, U=d["U"], DEN=d["W"] / 1000 * wmod, A=d.get("A", 0),
                            FC=d.get("FC"), TYPE=d.get("TYPE"), etabs=nombre_etabs, wmod=wmod)
        return nombre

    for b in barras:
        fs = m.framesec[b["sec"]]
        assert fs.get("SHAPE") == "Concrete Rectangular", (b["sec"], fs)
        for k in ("AMOD", "A2MOD", "A3MOD", "JMOD", "I2MOD", "I3MOD"):
            assert abs(fs.get(k, 1.0) - 1) < 1e-9, ("modificador de rigidez sin soporte", b["sec"], k)
        if abs(fs["MMOD"] - fs["WMOD"]) > 1e-9:
            aviso(f"{b['sec']}: MMOD {fs['MMOD']} distinto de WMOD {fs['WMOD']}; se usa WMOD para peso y masa")
        b["mat"] = mat_staad(fs["MAT"], fs["WMOD"])
        b["D"], b["B"] = fs["D"], fs["B"]
    for pl in placas:
        sp = m.shellprop[pl["sec"]]
        if "MODS" in sp:
            aviso(f"{pl['sec']} trae modificadores de rigidez de área que STAAD no toma en placas")
        if sp.get("MODELINGTYPE") == "Membrane":
            aviso(f"{pl['sec']} es membrana en ETABS; en STAAD va como placa completa")
        pl["mat"] = mat_staad(sp["MATERIAL"])
        pl["t"] = sp["T"]

    # ---------- apoyos
    apoyos = sorted(nodos[k] for k in nodos if abs(k[2]) < 1e-6)
    for (p, st), d in m.pasg.items():
        if d.get("RESTRAINT") not in (None, "No", "Yes", "UX UY UZ RX RY RZ"):
            aviso(f"apoyo {p} con {d['RESTRAINT']}: en STAAD va empotrado")

    # ---------- cargas por patrón (t, m; GY hacia abajo)
    barras_de = defaultdict(list)
    for b in barras:
        barras_de[(b["obj"], b["st"])].append(b)
    placas_de = defaultdict(list)
    for pl in placas:
        placas_de[(pl["obj"], pl["st"])].append(pl)
    cargas = defaultdict(lambda: {"elem": defaultdict(list), "memb": [], "joint": defaultdict(float)})
    for n, st, tp, dr, lc, v in m.arload:
        assert tp == "UNIFF" and dr == "GRAV", (n, tp, dr)
        if not placas_de[(n, st)]:
            aviso(f"carga de área en {n} ({st}) sin placas")
        for pl in placas_de[(n, st)]:
            cargas[lc]["elem"][round(v / 1000, 6)].append(pl["id"])
    for n, st, tp, dr, lc, vals in m.lnload:
        assert dr == "GRAV", (n, dr)
        subs = barras_de[(n, st)]
        if not subs:
            aviso(f"carga de línea en {n} ({st}) sin barra")
            continue
        assert not subs[0]["invertida"], ("carga en columna", n)
        Lt = subs[0]["L"]
        if tp == "UNIFF":
            d1, d2, w1, w2 = 0.0, Lt, vals["FVAL"], vals["FVAL"]
        elif tp == "TRAPF":
            if "RDSTART" in vals:
                d1, d2 = vals["RDSTART"] * Lt, vals["RDEND"] * Lt
            else:
                d1, d2 = vals["DSTART"], vals["DEND"]
            w1, w2 = vals["FSTART"], vals["FEND"]
        else:
            raise ValueError(tp)
        for b in subs:
            a, c = max(b["s0"], d1), min(b["s1"], d2)
            if c - a < 1e-4:
                continue
            wa = w1 + (w2 - w1) * ((a - d1) / (d2 - d1) if d2 > d1 else 0)
            wc = w1 + (w2 - w1) * ((c - d1) / (d2 - d1) if d2 > d1 else 0)
            completo = a - b["s0"] < 1e-4 and b["s1"] - c < 1e-4
            cargas[lc]["memb"].append((b["id"], wa / 1000, wc / 1000, a - b["s0"], c - b["s0"], completo))
    for p, st, lc, fz in m.ptload:
        k = clave(X(m.pts[p][0]), Y(m.pts[p][1]), m.elev[st] - m.pts[p][2])
        assert k in nodos, ("carga puntual fuera de la malla", p, st)
        assert set(fz) <= {"FZ"}, fz
        cargas[lc]["joint"][nodos[k]] += fz.get("FZ", 0) / 1000

    # ---------- masa: fuente de masa de ETABS por nodo, concentrada en los pisos
    nodo_de = {i: k for k, i in nodos.items()}
    barra_id = {b["id"]: b for b in barras}
    peso = defaultdict(float)
    if m.mass["elements"]:
        for pl in placas:
            w = area_pl(pl) * pl["t"] * mats[pl["mat"]]["DEN"]
            for k in pl["nodes"]:
                peso[k] += w / len(pl["nodes"])
        for b in barras:
            w = math.dist(b["a"], b["b"]) * b["D"] * b["B"] * mats[b["mat"]]["DEN"]
            peso[b["a"]] += w / 2
            peso[b["b"]] += w / 2
    for pat, sf in m.mass["loads"]:
        c = cargas[pat]
        for v, ids in c["elem"].items():
            for i in ids:
                pl = placa_id[i]
                for k in pl["nodes"]:
                    peso[k] += v * sf * area_pl(pl) / len(pl["nodes"])
        for (mid, wa, wc, d1, d2, comp) in c["memb"]:
            b = barra_id[mid]
            tot = (wa + wc) / 2 * (d2 - d1) * sf
            if abs(wa + wc) < 1e-12:
                continue
            xc = d1 + (d2 - d1) * (wa + 2 * wc) / (3 * (wa + wc))
            fb = xc / math.dist(b["a"], b["b"])
            peso[b["a"]] += tot * (1 - fb)
            peso[b["b"]] += tot * fb
        for nid, v in c["joint"].items():
            peso[nodo_de[nid]] += -v * sf
    niveles = sorted({round(e, 4) for e in m.elev.values()})
    base = niveles[0]
    por_nivel = defaultdict(list)
    for k in nodos:
        if k[2] in niveles and k[2] > base:
            por_nivel[k[2]].append(k)
    masa = defaultdict(float)
    perdida = 0.0
    for k, w in peso.items():
        z = k[2]
        if z <= base + 1e-6:
            perdida += w
            continue
        if not m.mass["lump"] or z in niveles:
            masa[k] += w
            continue
        abajo = max(v for v in niveles if v < z)
        arriba = [v for v in niveles if v > z]
        partes = [(abajo, 1.0)] if not arriba else [(arriba[0], (z - abajo) / (arriba[0] - abajo)),
                                                     (abajo, (arriba[0] - z) / (arriba[0] - abajo))]
        for zl, fr in partes:
            if zl <= base + 1e-6:
                perdida += w * fr
                continue
            kk = (k[0], k[1], zl)
            if kk not in nodos:
                kk = min(por_nivel[zl], key=lambda j: (j[0] - k[0]) ** 2 + (j[1] - k[1]) ** 2)
            masa[kk] += w * fr
    rep["peso_masa_t"] = {f"z={z}": round(sum(w for k, w in masa.items() if k[2] == z), 2) for z in niveles if z > base}
    rep["peso_masa_a_la_base_t"] = round(perdida, 2)

    # ---------- diafragmas (maestro = nodo más cercano al centro de masa del nivel)
    diaf = defaultdict(set)
    for pl in placas:
        if pl["kind"] == "losa" and pl.get("diaph"):
            for k in pl["nodes"]:
                diaf[(pl["st"], pl["diaph"])].add(k)
    for (p, st), d in m.pasg.items():
        if "DIAPH" in d and p in m.pts:
            k = clave(X(m.pts[p][0]), Y(m.pts[p][1]), m.elev[st] - m.pts[p][2])
            if k in nodos:
                diaf[(st, d["DIAPH"])].add(k)
            else:
                aviso(f"punto {p} con diafragma {d['DIAPH']} no está en la malla")
    ya = set()
    for key in sorted(diaf, key=lambda k: m.elev[k[0]]):
        diaf[key] -= ya
        ya |= diaf[key]
    maestros, cm = {}, {}
    for key, ks in diaf.items():
        z = ks and next(iter(ks))[2]
        mk = [(k, w) for k, w in masa.items() if k[2] == z and w > 0]
        W = sum(w for k, w in mk)
        cx = sum(k[0] * w for k, w in mk) / W
        cy = sum(k[1] * w for k, w in mk) / W
        cm[key] = (cx, cy, W)
        maestros[key] = min(ks, key=lambda k: (k[0] - cx) ** 2 + (k[1] - cy) ** 2)
    rep["diafragmas"] = {f"{k[0]} {k[1]}": dict(nodos=len(v), maestro=nodos[maestros[k]],
                                                  maestro_xy_etabs=maestros[k][:2],
                                                  centro_de_masa_xy=(round(cm[k][0], 3), round(cm[k][1], 3)),
                                                  peso_t=round(cm[k][2], 2)) for k, v in diaf.items()}
    maestro_piso = {}
    for key, k in maestros.items():
        assert key[0] not in maestro_piso, ("dos diafragmas en un piso", key)
        maestro_piso[key[0]] = k

    # ---------- casos de STAAD
    fz_json = json.load(open(fuerzas_json, encoding="utf-8")) if fuerzas_json else {"casos": {}}
    sf_casos = fz_json["casos"]
    pisos = sorted(m.elev, key=lambda s: -m.elev[s])
    tipos_staad = {"Dead": "Dead", "Super Dead": "Dead", "Live": "Live", "Reducible Live": "Live",
                   "Pattern Live": "Live", "Wind": "Wind", "Snow": "Snow", "Seismic": "None"}

    def titulo(nombre):
        nombre = ascii(nombre)
        mm = re.match(r"(\S+) - ([^(]+)", nombre)
        t = f"{mm.group(1)} {mm.group(2).strip()}" if mm else nombre
        return t.upper()

    def por_nivel_aplicado(datos):
        """Story Forces (Bottom, acumuladas, con signo de reacción) -> fuerza aplicada por piso (Fx, Fy, T)."""
        out, prev = {}, (0.0, 0.0, 0.0)
        for st in pisos:
            if st not in datos:
                continue
            P, VX, VY, T, MX, MY = datos[st]
            out[st] = (-(VX - prev[0]), -(VY - prev[1]), -(T - prev[2]))
            prev = (VX, VY, T)
        return out

    casos = []
    vacios = []
    for n, d in m.cases.items():
        if d.get("type") != "Linear Static":
            continue
        pats = d["pats"]
        auto = [p for p, sf in pats if m.patterns.get(p, {}).get("type") in ("Wind", "Seismic")]
        if auto:
            assert len(pats) == 1, ("caso automático combinado", n)
            p = auto[0]
            pasos = [(p, n)] if p not in m.seismic else [(f"{p}#{i}", f"{n} ESTATICO {dd}") for i, dd in enumerate(m.seismic[p], 1)]
            for clave_sf, tit in pasos:
                if clave_sf not in sf_casos:
                    aviso(f"caso automático {clave_sf} sin Story Forces: no se pasa")
                    continue
                casos.append(dict(etabs=n if clave_sf == p else clave_sf, titulo=titulo(tit), tipo=tipos_staad[m.patterns[p]["type"]],
                                  lateral=por_nivel_aplicado(sf_casos[clave_sf])))
            continue
        tiene = any(m.patterns.get(p, {}).get("sw", 0) or cargas[p]["elem"] or cargas[p]["memb"] or cargas[p]["joint"]
                    for p, sf in pats)
        if not tiene:
            vacios.append(n)
            continue
        casos.append(dict(etabs=n, titulo=titulo(n), tipo=tipos_staad.get(m.patterns[pats[0][0]]["type"], "None"), pats=pats))
    rep["casos_vacios_omitidos"] = vacios
    espectros, torsiones = [], []
    for n, d in m.cases.items():
        if d.get("type") != "Response Spectrum":
            continue
        acc, func, sf = d["accel"]
        if d.get("modalcombo", "CQC") != "CQC":
            aviso(f"{n}: combinación modal {d['modalcombo']}; en STAAD va CQC")
        datos, err = remuestrear(m.funcs[func])
        e = dict(etabs=n, titulo=titulo(n), tipo="None", dir={"U1": "X", "U2": "Z"}[acc], func=func, sf=sf, damp=d.get("damp", 0.05),
                 datos=datos, err=err)
        espectros.append(e)
        if d.get("ecc"):
            corto = re.match(r"(\S+)", n).group(1)
            st_ = next((k for k in sf_casos if k == "~Static" + n), None)
            mas = next((k for k in sf_casos if k == "~Static+Ecc" + n), None)
            if st_ and mas:
                t0 = por_nivel_aplicado(sf_casos[st_])
                t1 = por_nivel_aplicado(sf_casos[mas])
                e["torsion"] = dict(etabs=n, titulo=f"TORSION ACCIDENTAL {ascii(corto).upper()}", tipo="None",
                                    momentos={s: t1[s][2] - t0[s][2] for s in t0})
                torsiones.append(e["torsion"])
            else:
                aviso(f"{corto}: excentricidad {d['ecc']} sin datos de ETABS (~Static+Ecc): no se pasa")
    modos = max([d.get("modes", 12) for d in m.cases.values() if d.get("type") == "Modal - Eigen"] or [12])
    todos = casos + torsiones + espectros
    for i, c in enumerate(todos, 1):
        c["num"] = i

    # ---------- combinaciones (aplanadas, con sus signos)
    num_caso = {c["etabs"]: c["num"] for c in casos}
    num_esp = {e["etabs"]: e["num"] for e in espectros}
    esp_por_num = {e["num"]: e for e in espectros}

    def aplanar(nombre, fac, out):
        for kind, n, sf in m.combos[nombre]["items"]:
            if kind == "LOADCOMBO":
                aplanar(n, fac * sf, out)
            elif n in num_caso:
                out[num_caso[n]] += fac * sf
            elif n in num_esp:
                out[num_esp[n]] += fac * sf
            elif n not in vacios:
                aviso(f"combinación {nombre}: caso {n} sin equivalente en STAAD")
        return out

    combos = []
    firmas_c = set()
    for n, d in m.combos.items():
        if d["type"] != "Linear Add" or not d["items"] or n == "SUPERDEAD_TOTAL":
            if d["type"] not in ("Linear Add", None):
                aviso(f"combinación {n} tipo {d['type']}: no se pasa (en STAAD se arma con DEFINE ENVELOPE o en resultados)")
            continue
        fac = {k: v for k, v in aplanar(n, 1.0, defaultdict(float)).items() if abs(v) > 1e-12}
        if not fac:
            continue
        esp = [k for k in fac if k in esp_por_num]
        if esp and all("torsion" in esp_por_num[k] for k in esp):
            for tag, sg in (("+ECC", 1), ("-ECC", -1)):
                ff = dict(fac)
                for k in esp:
                    ff[esp_por_num[k]["torsion"]["num"]] = sg * fac[k]
                combos.append(dict(titulo=f"{ascii(n).upper()} {tag}", fac=ff))
        else:
            combos.append(dict(titulo=ascii(n).upper(), fac=fac))
        firmas_c.add(tuple(sorted((k, round(v, 6)) for k, v in fac.items())))
    for c in list(combos):   # que cada combinación con espectro tenga su contraria (espectros con signo -)
        esp = [k for k in c["fac"] if k in esp_por_num]
        if not esp:
            continue
        base_ = {k: v for k, v in c["fac"].items() if k in num_caso.values() or k in esp_por_num}
        contra = tuple(sorted((k, round(-v if k in esp_por_num else v, 6)) for k, v in base_.items()))
        if contra not in firmas_c:
            firmas_c.add(contra)
            combos.append(dict(titulo=c["titulo"] + " NEG", fac={k: (-v if k in esp_por_num or k in [t["num"] for t in torsiones] else v)
                                                                for k, v in c["fac"].items()}))
    for i, c in enumerate(combos, 101):
        c["num"] = i

    # ---------- grupos
    grupos = OrderedDict()

    def grupo(nombre, tipo, ids):
        if ids:
            grupos.setdefault((nombre, tipo), set()).update(ids)

    for pl in placas:
        if pl["pier"]:
            grupo(nombre_staad(pl["pier"]), "ELEMENT", [pl["id"]])
    for b in barras:
        if b["pier"]:
            grupo(nombre_staad(b["pier"], "_K_"), "MEMBER", [b["id"]])
    for g, objs in m.groups.items():
        ids_m, ids_e = [], []
        for kind, n, st in objs:
            if kind == "LINE":
                ids_m += [b["id"] for b in barras_de.get((n, st), [])]
            elif kind == "AREA":
                ids_e += [pl["id"] for pl in placas_de.get((n, st), [])]
        grupo(nombre_staad(g), "MEMBER", ids_m)
        grupo(nombre_staad(g) if not ids_m else nombre_staad(g + " E"), "ELEMENT", ids_e)
    grupo("_COLUMNAS_PB_NUEVAS", "MEMBER", [b["id"] for b in barras if b["sec"].startswith("COLUMNA")])
    nombres = [g for g, t in grupos]
    assert len(nombres) == len(set(nombres)), "nombres de grupo repetidos"

    # ======================================================================= escritura
    W = []
    w = W.append
    w("STAAD SPACE")
    w("START JOB INFORMATION")
    w("ENGINEER DATE 01-Dec-26")
    w("JOB NAME CASA ROCHA")
    w("JOB COMMENT MODELO CONVERTIDO DE ETABS")
    w("END JOB INFORMATION")
    w("* Convertido de " + re.sub(r"[^\x21-\x7e]", "", e2k_path.split("/")[-1]) + " con e2k_a_staad.py")
    w("* Ejes: X = x de ETABS, Y = z de ETABS (vertical), Z = -y de ETABS.")
    w("* Unidades: t, m.")
    w("INPUT WIDTH 79")
    w("UNIT METER MTON")
    w("JOINT COORDINATES")
    for line in renglones([f"{nodos[k]} {f(k[0], 4)} {f(k[2], 4)} {f(-k[1], 4)};" for k in orden]):
        w(line)
    w("MEMBER INCIDENCES")
    for line in renglones([f"{b['id']} {nodos[b['a']]} {nodos[b['b']]};" for b in barras]):
        w(line)
    w("ELEMENT INCIDENCES SHELL")
    for line in renglones([f"{pl['id']} " + " ".join(str(nodos[k]) for k in pl["nodes"]) + ";"
                           for pl in sorted(placas, key=lambda p: p["id"])]):
        w(line)
    w("START GROUP DEFINITION")
    for tipo in ("MEMBER", "ELEMENT"):
        gs = [(g, ids) for (g, t), ids in grupos.items() if t == tipo]
        if gs:
            w(tipo)
            for g, ids in gs:
                for line in lista(sorted(ids), g):
                    w(line)
    w("END GROUP DEFINITION")
    w("DEFINE MATERIAL START")
    for nmat, d in mats.items():
        w(f"ISOTROPIC {nmat}")
        w(f"E {d['E']:.6g}")
        w(f"POISSON {d['U']:g}")
        w(f"DENSITY {d['DEN']:.6g}")
        w(f"ALPHA {d['A']:.6g}")
        w("DAMP 0.05")
        if d["TYPE"] == "Concrete" and d["FC"]:
            w("TYPE CONCRETE")
            w(f"STRENGTH FCU {d['FC'] / 1000:g}")
    w("END DEFINE MATERIAL")
    w("MEMBER PROPERTY")
    porprop = defaultdict(list)
    for b in barras:
        porprop[(b["D"], b["B"])].append(b["id"])
    for (D, B), ids in porprop.items():
        for line in lista(ids, "", f"PRIS YD {f(D)} ZD {f(B)}"):
            w(line)
    w("ELEMENT PROPERTY")
    port = defaultdict(list)
    for pl in placas:
        port[pl["t"]].append(pl["id"])
    for t, ids in port.items():
        for line in lista(ids, "", f"THICKNESS {f(t)}"):
            w(line)
    w("CONSTANTS")
    pormat = defaultdict(list)
    for b in barras:
        pormat[b["mat"]].append(b["id"])
    for pl in placas:
        pormat[pl["mat"]].append(pl["id"])
    for nmat, ids in pormat.items():
        for line in lista(ids, f"MATERIAL {nmat} MEMB"):
            w(line)
    w("MEMBER OFFSET")
    porof = defaultdict(list)
    for b in barras:
        if b["tipo"] != "BEAM" or b["card"] in (5, 10, 11):
            continue
        if b["card"] in (7, 8, 9):
            porof[-b["D"] / 2].append(b["id"])
        elif b["card"] in (1, 2, 3):
            porof[b["D"] / 2].append(b["id"])
        if b["card"] not in (2, 8):
            aviso(f"viga {b['obj']} con CARDINALPT {b['card']}: solo se pasa el desfase vertical")
    rep["desfases"] = {f(k): len(v) for k, v in porof.items()}
    for dy, ids in porof.items():
        for extremo in ("START", "END"):
            for line in lista(ids, "", f"{extremo} 0 {f(dy)} 0"):
                w(line)
    w("SUPPORTS")
    for line in lista(apoyos, "", "FIXED"):
        w(line)
    for key, ks in diaf.items():
        mst = nodos[maestros[key]]
        esclavos = sorted(nodos[k] for k in ks if nodos[k] != mst)
        w(f"* Diafragma rigido {ascii(key[1])} ({key[0]})")
        for line in lista(esclavos, f"SLAVE ZX MASTER {mst} JOINT"):
            w(line)
    w(f"CUT OFF MODE SHAPE {modos}")

    def escribir_cargas(pats):
        elem, memb, joint = defaultdict(list), [], defaultdict(float)
        for pat, sf in pats:
            c = cargas[pat]
            for v, ids in c["elem"].items():
                elem[round(v * sf, 6)] += ids
            for (mid, wa, wc, d1, d2, comp) in c["memb"]:
                memb.append((mid, wa * sf, wc * sf, d1, d2, comp))
            for nid, v in c["joint"].items():
                joint[nid] += v * sf
        if elem:
            w("ELEMENT LOAD")
            for v, ids in elem.items():
                for line in lista(sorted(ids), "", f"PR GY {f(-v, 6)}"):
                    w(line)
        if memb:
            w("MEMBER LOAD")
            uni = defaultdict(list)
            for (mid, wa, wc, d1, d2, comp) in memb:
                if comp and abs(wa - wc) < 1e-9:
                    uni[round(wa, 6)].append(mid)
                elif abs(wa - wc) < 1e-9:
                    w(f"{mid} UNI GY {f(-wa, 6)} {f(d1, 4)} {f(d2, 4)}")
                else:
                    w(f"{mid} TRAP GY {f(-wa, 6)} {f(-wc, 6)} {f(d1, 4)} {f(d2, 4)}")
            for v, ids in uni.items():
                for line in lista(sorted(ids), "", f"UNI GY {f(-v, 6)}"):
                    w(line)
        if joint:
            w("JOINT LOAD")
            for nid, v in joint.items():
                w(f"{nid} FY {f(v, 6)}")

    def cabeza(c):
        t = f"LOAD {c['num']} LOADTYPE {c['tipo']} TITLE "
        w(t + c["titulo"][:79 - len(t)])

    for c in casos:
        cabeza(c)
        if "lateral" in c:
            w("JOINT LOAD")
            for st, (fx, fy, tz) in c["lateral"].items():
                if st not in maestro_piso:
                    aviso(f"{c['etabs']}: piso {st} sin diafragma para la fuerza")
                    continue
                xm, ym = maestro_piso[st][:2]
                my = tz - (xm * fy - ym * fx)
                w(f"{nodos[maestro_piso[st]]} FX {f(fx, 4)} FZ {f(-fy, 4)} MY {f(my, 4)}")
            continue
        sw = sum(m.patterns[p]["sw"] * sf for p, sf in c["pats"] if p in m.patterns)
        if sw:
            w(f"SELFWEIGHT Y {f(-sw)}")
        escribir_cargas(c["pats"])
    for t in torsiones:
        cabeza(t)
        w("JOINT LOAD")
        for st, tz in t["momentos"].items():
            w(f"{nodos[maestro_piso[st]]} MY {f(tz, 4)}")
    masas = defaultdict(list)   # masa por nodo redondeada a 2 cifras significativas para que quepa en pocos renglones
    for k, v in masa.items():
        if v > 1e-7:
            masas[float(f"{v:.2g}")].append(nodos[k])
    for z in {k[2] for k in masa}:
        exacta = [(k, v) for k, v in masa.items() if k[2] == z]
        redon = [(k, float(f"{v:.2g}")) for k, v in exacta]
        We, Wr = sum(v for k, v in exacta), sum(v for k, v in redon)
        ce = [sum(k[i] * v for k, v in exacta) / We for i in (0, 1)]
        cr = [sum(k[i] * v for k, v in redon) / Wr for i in (0, 1)]
        rep.setdefault("masa_redondeo", {})[f"z={z}"] = dict(cambio_pct=round((Wr / We - 1) * 100, 3),
                                                             cm_se_mueve_cm=round(math.dist(ce, cr) * 100, 2))
    for i, e in enumerate(espectros):
        cabeza(e)
        if i == 0:   # STAAD toma la masa del primer caso con espectro para todos los demás
            w("* Masa: fuente de masa de ETABS concentrada en los pisos, en X y en Z")
            w("* (STAAD usa esta masa para todos los espectros)")
            w("JOINT LOAD")
            for v, ids in sorted(masas.items()):
                for line in lista(sorted(ids), "", f"FX {f(v, 5)} FZ {f(v, 5)}"):
                    w(line)
        else:
            w(f"* Masa: la del caso {espectros[0]['num']}")
        # SIGN: resultados con signo (el de la suma de cuadrados mayor de los modos), para que las
        # combinaciones y la suma por muro tengan sentido
        w(f"SPECTRUM CQC {e['dir']} 1 ACC SCALE {f(e['sf'], 5)} DAMP {f(e['damp'])} LIN SIGN")
        rl = renglones([f"{f(T, 4)} {f(a, 6)}" for T, a in e["datos"]], sep="; ")
        for j, line in enumerate(rl):
            w(line + (";" if j < len(rl) - 1 else ""))
    for c in combos:
        w(f"LOAD COMBINATION {c['num']} {c['titulo']}"[:79])
        for line in renglones([f"{k} {f(v, 4)}" for k, v in sorted(c["fac"].items())]):
            w(line)
    w("PERFORM ANALYSIS")

    # ---------- lo que se imprime en el .ANL para la hoja de muros, las dalas y la cimentación
    def nums(pref):
        return [c["num"] for c in combos if c["titulo"].startswith(pref)]

    esp = {e["titulo"].split()[0]: e["num"] for e in espectros}
    muros_hoja = sorted({esp.get("SXSV"), esp.get("SYSV")} - {None}) + nums("COMB2.2") + nums("COMB4.")
    derivas = sorted(v for k, v in esp.items() if k in ("SXLD", "SYLD", "SXSV", "SYSV"))
    cimentacion = nums("COMB0") + nums("COMB6.")
    z_piso = {st: (m.elev[m.below[st]] if st in m.below else m.elev[st], m.elev[st]) for st in m.elev}
    orillas = sorted(pl["id"] for pl in placas if pl["kind"] == "muro" and
                     any(abs(k[2] - z_piso[pl["st"]][0]) < 1e-6 or abs(k[2] - z_piso[pl["st"]][1]) < 1e-6 for k in pl["nodes"]))
    en_pisos = sorted(nodos[k] for k in nodos if k[2] > base + 1e-6 and k[2] in niveles)
    rep["impresion"] = dict(casos_muros=muros_hoja, casos_derivas=derivas, casos_cimentacion=cimentacion,
                            placas_de_muro_impresas=len(orillas), nodos_de_piso=len(en_pisos))
    w("* Para la hoja de muros: fuerzas en las esquinas de las placas de muro de")
    w("* abajo y de arriba de cada piso (ejes globales) y fuerzas en barras")
    for line in lista(muros_hoja, "LOAD LIST"):
        w(line)
    for line in lista(orillas, "PRINT ELEMENT FORCES LIST"):
        w(line)
    w("PRINT MEMBER FORCES ALL")
    w("* Distorsiones: desplazamientos de los nodos de los pisos")
    for line in lista(derivas, "LOAD LIST"):
        w(line)
    for line in lista(en_pisos, "PRINT JOINT DISPLACEMENTS LIST"):
        w(line)
    w("* Cimentacion: reacciones en servicio y con sismo de cimentacion")
    for line in lista(cimentacion, "LOAD LIST"):
        w(line)
    w("PRINT SUPPORT REACTION ALL")
    w("FINISH")
    for line in W:
        assert len(line) <= 79, line
        assert line.isascii(), line
    open(std_path, "w", encoding="ascii", newline="\r\n").write("\n".join(W) + "\n")

    # ---------- reporte
    tot = {"peso propio": sum(area_pl(pl) * pl["t"] * mats[pl["mat"]]["DEN"] for pl in placas) +
           sum(math.dist(b["a"], b["b"]) * b["D"] * b["B"] * mats[b["mat"]]["DEN"] for b in barras)}
    for pat in list(cargas):
        c = cargas[pat]
        s = sum(v * sum(area_pl(placa_id[i]) for i in ids) for v, ids in c["elem"].items())
        s += sum((wa + wc) / 2 * (d2 - d1) for (mid, wa, wc, d1, d2, comp) in c["memb"])
        s -= sum(c["joint"].values())
        if s:
            tot[pat] = s
    rep.update(dict(nodos=len(nodos), barras=len(barras), placas_muro=sum(1 for p in placas if p["kind"] == "muro"),
                    placas_losa=sum(1 for p in placas if p["kind"] == "losa"), apoyos=len(apoyos), materiales=list(mats),
                    casos=[(c["num"], c["titulo"]) for c in todos],
                    espectros=[(e["num"], e["titulo"], e["dir"], e["sf"], round(e["err"], 4)) for e in espectros],
                    combinaciones=len(combos), grupos=len(grupos), totales_t={k: round(v, 3) for k, v in tot.items()},
                    modos=modos, lineas=dict(x=len(XL), y=len(YL), z=len(ZL)), renglones=len(W)))
    return rep


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("e2k")
    ap.add_argument("std")
    ap.add_argument("--fuerzas")
    ap.add_argument("--reporte")
    a = ap.parse_args()
    r = convertir(a.e2k, a.std, a.fuerzas)
    if a.reporte:
        json.dump(r, open(a.reporte, "w"), indent=1, ensure_ascii=False, default=str)
    for k in ("nodos", "barras", "placas_muro", "placas_losa", "apoyos", "nodos_colgados", "placas_repetidas",
              "relacion_aspecto", "movimiento_max_m", "materiales", "desfases", "casos", "espectros", "combinaciones",
              "grupos", "totales_t", "peso_masa_t", "peso_masa_a_la_base_t", "masa_redondeo", "diafragmas", "lineas",
              "renglones", "impresion"):
        print(f"{k}: {r.get(k)}")
    print("avisos:")
    for x in sorted(set(r["avisos"])):
        print("  -", x)
