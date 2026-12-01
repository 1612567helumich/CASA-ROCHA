"""Saca de la tabla Story Forces de ETABS (Excel exportado) las fuerzas de los casos estáticos laterales
(viento y sismo estático, con sus pasos de excentricidad) y las guarda en un JSON para e2k_a_staad.py.

Por cada caso y piso guarda P, VX, VY, T, MX, MY (t, t·m) en la ubicación Bottom (o Top si no hay Bottom).
Los casos con varios pasos (Sismo: X, Y, X+ecc, Y+ecc, X−ecc, Y−ecc) quedan como "Sismo#1" … "Sismo#6".

Los casos se dan por nombre o por principio del nombre: "~Static" trae los estáticos equivalentes de los
espectros (~StaticSXSV…, ~Static+EccSXSV…, ~Static-EccSXSV…), de donde sale la torsión accidental.

Uso: python3 -I story_forces_a_json.py LIBRO.xlsx SALIDA.json "Viento X" "Viento Y" "Sismo" "~Static"
"""
import json
import sys
from collections import OrderedDict

import openpyxl

xlsx, salida, *casos = sys.argv[1:]
ws = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)["Story Forces"]
filas = list(ws.iter_rows(values_only=True))
enc = list(filas[1])
col = {k: enc.index(k) for k in ("Story", "Output Case", "Step Number", "Location", "P", "VX", "VY", "T", "MX", "MY")}
datos = OrderedDict()
ubic = {}
for r in filas[3:]:
    caso = r[col["Output Case"]]
    if not any(caso == c or caso.startswith(c) for c in casos):
        continue
    paso = r[col["Step Number"]]
    nombre = caso if paso in (None, "") else f"{caso}#{int(paso)}"
    loc = r[col["Location"]]
    if ubic.setdefault(nombre, loc) != loc:
        if loc == "Bottom":
            datos.pop(nombre, None)
            ubic[nombre] = loc
        else:
            continue
    datos.setdefault(nombre, OrderedDict())[r[col["Story"]]] = [float(r[col[k]] or 0) for k in ("P", "VX", "VY", "T", "MX", "MY")]
faltan = [c for c in casos if not any(n.startswith(c) for n in datos)]
assert not faltan, f"sin datos: {faltan}"
json.dump({"fuente": f"{xlsx.split('/')[-1]}, tabla Story Forces", "ubicacion": ubic, "columnas": ["P", "VX", "VY", "T", "MX", "MY"],
           "casos": datos}, open(salida, "w"), indent=1, ensure_ascii=False)
for n, d in datos.items():
    print(n, ubic[n], {s: [round(v, 3) for v in d[s][1:4]] for s in d})
