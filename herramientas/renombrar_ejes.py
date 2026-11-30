"""Nombres de ejes por barrido (Diego, 29 nov 2026):
  numeros de abajo hacia arriba y letras de izquierda a derecha; primero PB, luego PA, luego azotea;
  cada planta con sus propios nombres (no se repiten los de PB en PA). El 1 y la A empiezan en PB.
  Letras sin I, O ni K (la K es de los castillos).
En los cortes, cada eje lleva el nombre de la primera planta (PB, PA, azotea) que tiene ese eje.

Uso: python3 renombrar_ejes.py ENTRADA.dxf SALIDA.dxf [tabla.json]
"""
import json
import sys
import ezdxf
from ezdxf.math import Vec3
import ejes_con_muro as M

LETRAS = list("ABCDEFGHJLMNPQRSTUVWXYZ")
src, dst = sys.argv[1], sys.argv[2]
doc = ezdxf.readfile(src)
msp = doc.modelspace()
E = M.ejes(doc)

tabla = {}  # planta -> {viejo: nuevo}
pos = {}    # planta -> {viejo: coordenada}
li, nu = 0, 1
for p in ("PB", "PA", "AZ"):
    tabla[p], pos[p] = {}, {}
    for lab, (c, h) in sorted(E[p]["V"].items(), key=lambda kv: kv[1][0]):
        tabla[p][lab] = LETRAS[li]; pos[p][lab] = c; li += 1
    for lab, (c, h) in sorted(E[p]["H"].items(), key=lambda kv: kv[1][0]):
        tabla[p][lab] = str(nu); pos[p][lab] = c; nu += 1


def planta_de(x):
    for p, (xa, xb) in M.PLANTAS.items():
        if xa - 1 <= x <= xb + 1:
            return p
    return None


def poner(b, nuevo):
    a = b.attribs[0]
    a.dxf.text = nuevo
    ap = a.dxf.align_point
    a.dxf.insert = Vec3(ap.x - 0.055 * (len(nuevo) + 1), ap.y - 0.1, 0)


# posiciones de los ejes originales (para los cortes): letra vieja -> x en PB/PA/AZ; numero viejo -> y
X_VIEJA = {"A": 0.0, "B": 2.925, "C": 3.427, "D": 4.426, "E": 4.925, "F": 5.422, "G": 5.923, "H": 7.250, "J": 8.850}
Y_VIEJA = {"1": 193.610, "2": 195.529, "3": 196.531, "4": 198.956, "5": 199.556, "6": 200.558, "7": 201.481,
           "8": 203.560, "9": 205.631, "10": 207.456, "11": 209.057, "12": 211.056, "13": 213.057, "14": 215.056, "15": 217.981}
A_PLANTA = {"PB": 31.936, "PA": 48.913, "AZ": 65.325}

cambios = 0
cortes = {}
for b in msp.query('INSERT[name=="EJE"]'):
    if not b.attribs:
        continue
    viejo = b.attribs[0].dxf.text
    x, y = b.dxf.insert.x, b.dxf.insert.y
    if M.Y0 - 1 <= y <= M.Y1 + 1:  # plantas
        p = planta_de(x)
        nuevo = tabla[p][viejo]
    else:  # cortes: nombre de la primera planta que tiene ese eje
        nuevo = None
        for p in ("PB", "PA", "AZ"):
            for lab, c in pos[p].items():
                if viejo.isalpha() and lab.isalpha() and viejo in X_VIEJA and abs(c - (A_PLANTA[p] + X_VIEJA[viejo])) < 0.01:
                    nuevo = tabla[p][lab]
                if viejo.isdigit() and lab.isdigit() and viejo in Y_VIEJA and abs(c - Y_VIEJA[viejo]) < 0.01:
                    nuevo = tabla[p][lab]
            if nuevo:
                break
        assert nuevo, ("corte", viejo)
        cortes[viejo] = nuevo
    poner(b, nuevo)
    cambios += 1
# textos de los cortes que nombran un eje (vista hacia el eje J / 15 de antes): nombre de PB
TEXTOS = {"48D0": ("VISTA HACIA EJE J", "J"), "49DA": ("VISTA HACIA EJE 15", "15"), "6C07": ("VISTA HACIA EJE 15", "15")}
for h, (frase, viejo) in TEXTOS.items():
    t = doc.entitydb.get(h)
    if t is not None and frase in t.text:
        nuevo = cortes[viejo]
        t.text = t.text.replace(frase, f"VISTA HACIA EJE {nuevo}")
        print("texto:", t.text)
doc.saveas(dst)
for p in tabla:
    print(p, " ".join(f"{v}->{n}" for v, n in tabla[p].items()))
print("cortes", " ".join(f"{v}->{n}" for v, n in sorted(cortes.items(), key=lambda kv: (kv[0].isdigit(), int(kv[0]) if kv[0].isdigit() else kv[0]))))
print("burbujas cambiadas:", cambios)
if len(sys.argv) > 3:
    json.dump({"plantas": tabla, "cortes": cortes, "pos": pos}, open(sys.argv[3], "w"), indent=1, ensure_ascii=False)
