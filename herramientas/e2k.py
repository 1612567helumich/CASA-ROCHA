"""Lectura y edicion simple de un .e2k de ETABS (formato de texto), conservando todo lo demas.

Guarda las lineas tal cual y da indices por objeto:
  puntos {nombre: (x, y, dz)}, areas {nombre: (tipo, [puntos], [offsets])},
  lineas {nombre: (tipo, p1, p2, offset)}, asignaciones de areas y lineas por (nombre, nivel).
"""
import re
from collections import defaultdict

NIVELES = {"N+3.00": 3.0, "N+6.00": 6.0, "N 0.00": 0.0}


class E2K:
    def __init__(self, path):
        self.lines = open(path, encoding="latin-1").read().split("\n")
        self.reindex()

    def reindex(self):
        self.sec_of = []
        sec = None
        for l in self.lines:
            if l.startswith("$ "):
                sec = l[2:].strip()
            self.sec_of.append(sec)
        self.pts, self.areas, self.lns = {}, {}, {}
        self.aasg, self.lasg = defaultdict(dict), defaultdict(dict)
        self.idx = defaultdict(list)  # (clase, nombre) -> indices de linea
        for i, l in enumerate(self.lines):
            s = l.strip()
            sec = self.sec_of[i]
            if sec == "POINT COORDINATES" and s.startswith("POINT "):
                t = s.split()
                n = t[1].strip('"')
                self.pts[n] = (float(t[2]), float(t[3]), float(t[4]) if len(t) > 4 else 0.0)
                self.idx[("P", n)].append(i)
            elif sec == "AREA CONNECTIVITIES" and s.startswith("AREA "):
                m = re.match(r'AREA\s+"([^"]+)"\s+(\w+)\s+(\d+)\s+(.*)', s)
                k = int(m.group(3))
                toks = re.findall(r'"([^"]+)"', m.group(4))[:k]
                rest = re.sub(r'"[^"]+"', "", m.group(4)).split()
                self.areas[m.group(1)] = (m.group(2), toks, [int(o) for o in rest[:k]])
                self.idx[("A", m.group(1))].append(i)
            elif sec == "LINE CONNECTIVITIES" and s.startswith("LINE "):
                m = re.match(r'LINE\s+"([^"]+)"\s+(\w+)\s+"([^"]+)"\s+"([^"]+)"\s+(\d+)', s)
                self.lns[m.group(1)] = (m.group(2), m.group(3), m.group(4), int(m.group(5)))
                self.idx[("L", m.group(1))].append(i)
            elif s.startswith("AREAASSIGN"):
                m = re.match(r'AREAASSIGN\s+"([^"]+)"\s+"([^"]+)"(.*)', s)
                d = self.aasg[(m.group(1), m.group(2))]
                for key in ("SECTION", "PIER", "SPANDREL", "DIAPH"):
                    mm = re.search(key + r'\s+"([^"]+)"', m.group(3))
                    if mm:
                        d[key] = mm.group(1)
                d.setdefault("_i", []).append(i)
            elif s.startswith("LINEASSIGN"):
                m = re.match(r'LINEASSIGN\s+"([^"]+)"\s+"([^"]+)"(.*)', s)
                d = self.lasg[(m.group(1), m.group(2))]
                for key in ("SECTION", "PIER"):
                    mm = re.search(key + r'\s+"([^"]+)"', m.group(3))
                    if mm:
                        d[key] = mm.group(1)
                d.setdefault("_i", []).append(i)
            else:
                # cualquier otra linea que mencione un objeto por nombre (cargas, grupos, etc.)
                for kind, pat in (("AL", r'^(AREALOAD|SHELLLOAD)\s+"([^"]+)"\s+"([^"]+)"'),
                                  ("LL", r'^LINELOAD\s+"([^"]+)"\s+"([^"]+)"'),
                                  ("PL", r'^POINTLOAD\s+"([^"]+)"\s+"([^"]+)"'),
                                  ("PA", r'^POINTASSIGN\s+"([^"]+)"\s+"([^"]+)"')):
                    m = re.match(pat, s)
                    if m:
                        g = m.groups()
                        self.idx[(kind, g[-2])].append(i)

    # -- geometria
    def z(self, p, story, off):
        return NIVELES[story] - 3.0 * off - self.pts[p][2]

    def muros(self):
        out = []
        for (n, st), d in self.aasg.items():
            a = self.areas.get(n)
            if not a or a[0] != "PANEL":
                continue
            xy = sorted(set((round(self.pts[p][0], 4), round(self.pts[p][1], 4)) for p in a[1]))
            zs = [self.z(p, st, o) for p, o in zip(a[1], a[2])]
            out.append({"n": n, "st": st, "sec": d.get("SECTION"), "pier": d.get("PIER"),
                        "xy": xy, "z0": round(min(zs), 3), "z1": round(max(zs), 3)})
        return out

    def columnas(self):
        out = []
        for (n, st), d in self.lasg.items():
            l = self.lns.get(n)
            if l and l[0] == "COLUMN":
                x, y, _ = self.pts[l[1]]
                out.append({"n": n, "st": st, "sec": d.get("SECTION"), "pier": d.get("PIER"), "x": round(x, 4), "y": round(y, 4), "p": l[1]})
        return out

    def save(self, path):
        open(path, "w", encoding="latin-1", newline="\r\n").write("\n".join(self.lines))
