"""Editor de .e2k por lineas (para los cambios de revision): mover puntos, partir muros, cambiar
seccion/pier, quitar asignaciones con sus grupos y cargas, y revisar todas las referencias al guardar."""
import re
from collections import defaultdict
from e2k import E2K


class Editor:
    def __init__(self, src):
        self.m = E2K(src)
        self.L = self.m.lines
        self.borrar, self.cambio, self.despues = set(), {}, defaultdict(list)
        self.nuevos_puntos, self.nuevos_piers = [], []

    def linea(self, i):
        return self.cambio.get(i, self.L[i])

    def punto(self, x, y, dz):
        m = self.m
        for p, (px, py, pdz) in m.pts.items():
            if abs(px - x) < 0.0015 and abs(py - y) < 0.0015 and abs(pdz - dz) < 1e-6:
                return p
        n = str(max(int(k) for k in m.pts if k.isdigit()) + 1)
        m.pts[n] = (x, y, dz)
        self.nuevos_puntos.append(f'  POINT "{n}"  {x:g} {y:g}' + (f" {dz:g}" if dz else "") + " ")
        return n

    def quitar_asignacion(self, kind, nombre, nivel):
        m = self.m
        tabla = m.aasg if kind == "AREA" else m.lasg
        d = tabla.pop((nombre, nivel))
        self.borrar |= set(d["_i"])
        pat = re.compile(rf'"{re.escape(nombre)}"\s+"{re.escape(nivel)}"')
        for i, l in enumerate(self.L):
            s = l.strip()
            if ((s.startswith("GROUP") and f' {kind} "' in s) or s.startswith(("LINELOAD", "AREALOAD", "SHELLLOAD"))) and pat.search(s):
                self.borrar.add(i)
        if not any(k[0] == nombre for k in tabla):
            self.borrar |= set(m.idx[("A" if kind == "AREA" else "L", nombre)])

    def _pier(self, pier):
        if pier and pier not in self.nuevos_piers and not any(f'PIERNAME  "{pier}"' in l for l in self.L):
            self.nuevos_piers.append(pier)

    def asignar(self, nombre, nivel, seccion=None, pier=None):
        for i in self.m.aasg[(nombre, nivel)]["_i"]:
            t = self.linea(i)
            if seccion:
                t = re.sub(r'SECTION "[^"]+"', f'SECTION "{seccion}"', t)
            if pier:
                t = re.sub(r'PIER\s+"[^"]+"', f'PIER  "{pier}"', t) if "PIER" in t else re.sub(
                    r'(SECTION "[^"]+")', rf'\1  PIER  "{pier}"', t, count=1)
            self.cambio[i] = t
        self._pier(pier)

    def partir(self, nombre, nivel, ori, s, nuevo, seccion_nueva=None, pier_nuevo=None, lado="fin"):
        m = self.m
        i = m.idx[("A", nombre)][0]
        tipo, ps, offs = m.areas[nombre]
        coord = lambda p: m.pts[p][0] if ori == "H" else m.pts[p][1]
        fijo = lambda p: m.pts[p][1] if ori == "H" else m.pts[p][0]
        lo, hi = min(coord(p) for p in ps), max(coord(p) for p in ps)
        assert lo + 0.01 < s < hi - 0.01, (nombre, lo, s, hi)
        orig, new = [], []
        for p in ps:
            dz = m.pts[p][2]
            sp = self.punto(s, fijo(p), dz) if ori == "H" else self.punto(fijo(p), s, dz)
            es_ini = abs(coord(p) - lo) < 0.001
            if lado == "fin":
                orig.append(p if es_ini else sp); new.append(sp if es_ini else p)
            else:
                orig.append(sp if es_ini else p); new.append(p if es_ini else sp)
        t = self.linea(i)
        cab = t.split("PANEL")[0]
        fila = lambda nps: f'{cab}PANEL  {len(nps)}  ' + "  ".join(f'"{p}"' for p in nps) + "  " + "  ".join(str(o) for o in offs) + "  "
        self.cambio[i] = fila(orig)
        self.despues[i].append(fila(new).replace(f'AREA "{nombre}"', f'AREA "{nuevo}"'))
        m.areas[nombre] = (tipo, orig, offs)
        m.areas[nuevo] = (tipo, new, offs)
        for j in m.aasg[(nombre, nivel)]["_i"]:
            a = self.linea(j).replace(f'AREAASSIGN  "{nombre}"', f'AREAASSIGN  "{nuevo}"')
            if seccion_nueva:
                a = re.sub(r'SECTION "[^"]+"', f'SECTION "{seccion_nueva}"', a)
            if pier_nuevo:
                a = re.sub(r'PIER\s+"[^"]+"', f'PIER  "{pier_nuevo}"', a) if "PIER" in a else re.sub(
                    r'(SECTION "[^"]+")', rf'\1  PIER  "{pier_nuevo}"', a, count=1)
            self.despues[j].append(a)
        self._pier(pier_nuevo)

    def guardar(self, dst, nota):
        m, L = self.m, self.L
        fin_puntos = max(i for i, s in enumerate(m.sec_of) if s == "POINT COORDINATES" and L[i].strip().startswith("POINT "))
        fin_piers = max(i for i, s in enumerate(m.sec_of) if s and s.startswith("PIER/SPANDREL") and "PIERNAME" in L[i])
        self.despues[fin_puntos] += self.nuevos_puntos
        self.despues[fin_piers] += [f'  PIERNAME  "{p}"  ' for p in self.nuevos_piers]
        out = []
        for i, l in enumerate(L):
            if i not in self.borrar:
                out.append(self.cambio.get(i, l))
            out += self.despues.get(i, [])
        for i, l in enumerate(out):
            if l.startswith("$ File "):
                out[i] = l.split("  (R1.")[0] + f"  ({nota})"
                break
        open(dst, "w", encoding="latin-1", newline="\r\n").write("\n".join(out))
        errores = revisar(dst)
        print("revision de referencias:", "sin errores" if not errores else errores[:10])
        assert not errores
        print(f"lineas borradas {len(self.borrar)}, cambiadas {len(self.cambio)}, agregadas {sum(len(v) for v in self.despues.values())}")


def revisar(path):
    r = E2K(path)
    txt = [l.strip() for l in r.lines]
    piers = {re.match(r'PIERNAME\s+"([^"]+)"', t).group(1) for t in txt if t.startswith("PIERNAME")}
    secs = set(re.findall(r'(?:SHELLPROP|FRAMESECTION)\s+"([^"]+)"', "\n".join(txt)))
    err = []
    for t in txt:
        mm = re.match(r'(POINTASSIGN|POINTLOAD)\s+"([^"]+)"', t)
        if mm and mm.group(2) not in r.pts:
            err.append(t)
        mm = re.match(r'GROUP "[^"]+"\s+(POINT|LINE|AREA)\s+"([^"]+)"\s+"([^"]+)"', t)
        if mm:
            k, n, st = mm.groups()
            if (k == "POINT" and n not in r.pts) or (k == "LINE" and (n, st) not in r.lasg) or (k == "AREA" and (n, st) not in r.aasg):
                err.append(t)
        mm = re.match(r'(LINELOAD|AREALOAD)\s+"([^"]+)"\s+"([^"]+)"', t)
        if mm and (mm.group(2), mm.group(3)) not in (r.lasg if mm.group(1) == "LINELOAD" else r.aasg):
            err.append(t)
        if t.startswith(("AREAASSIGN", "LINEASSIGN")):
            pp = re.search(r'PIER\s+"([^"]+)"', t)
            if pp and pp.group(1) not in piers:
                err.append(t)
            ss = re.search(r'SECTION "([^"]+)"', t)
            if ss and ss.group(1) not in secs and ss.group(1) != "None":
                err.append("seccion? " + t)
    for n, (tp, ps, o) in r.areas.items():
        err += [f"area {n} punto {q}" for q in ps if q not in r.pts]
    for n, (tp, p1, p2, o) in r.lns.items():
        err += [f"linea {n} punto {q}" for q in (p1, p2) if q not in r.pts]
    usados = set()
    for n, (tp, ps, o) in r.areas.items():
        usados |= set(ps)
    for n, (tp, p1, p2, o) in r.lns.items():
        usados |= {p1, p2}
    err += [f"punto suelto {p}" for p in r.pts if p not in usados]
    return err
