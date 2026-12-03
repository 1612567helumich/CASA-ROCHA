"""Saca lo capturado (celdas amarillas) de una hoja del análisis estático ya llenada, para volver a generarla con
hoja_estatico.py sin perderlo. Si el libro viene de fuera, correr con python3 -I.

Uso: python3 -I capturas_hoja_estatico.py LIBRO.xlsx SALIDA.json
"""
import json
import sys

from openpyxl import load_workbook

RANGOS = {"DATOS": ["B6:B13", "B19:B20", "B22:B22", "A26:C29", "A33:G38", "B41:B42"],
          "MUROS": ["B5:I204"],
          "ESTATICO": ["D28:E28", "D35:E40"]}

libro, salida = sys.argv[1:3]
wb = load_workbook(libro)
out = {}
for nombre, rangos in RANGOS.items():
    ws = wb[nombre]
    d = out.setdefault(nombre, {})
    for rng in rangos:
        for fila in ws[rng]:
            for c in fila:
                if c.value is None or isinstance(c.value, (int, float, str)):
                    d[c.coordinate] = c.value
with open(salida, "w", encoding="utf-8") as fh:
    json.dump(out, fh, ensure_ascii=False, indent=0)
print(salida, {h: len(v) for h, v in out.items()})
