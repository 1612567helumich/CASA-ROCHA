"""Ejes propios donde hay muro y ningun eje cerca (Diego: en cada planta, eje donde haya muro;
no repetir en PA los ejes de PB; nombres que no se confundan).

Nombres nuevos siguiendo la numeracion (no A' ni B', que son los cortes; tampoco K, que es de los castillos):
  PB: L  vertical   x = 30.335  (muro del bano de afuera, 1.60 m a la izquierda de A)
  PA: M  vertical   x = 46.914  (muro del tendido, 2.00 m a la izquierda de A)
  PA: 16 horizontal y = 207.631 (muro del lavado y del tendido; el eje 10 queda a 17 cm)
  PA: 17 horizontal y = 209.457 (muro de los banos; el eje 11 queda a 40 cm)
Ademas, en el corte longitudinal el eje 15 decia "16": se corrige a 15.

Se copian una linea de eje de esa planta y sus dos burbujas y se les cambia el nombre.
Uso: python3 agregar_ejes_auxiliares.py ENTRADA.dxf SALIDA.dxf
"""
import sys
import ezdxf
from ezdxf.math import Vec3

VERT = [("PB", "ADAE", "A", 30.335, "L"), ("PA", "AE56", "A", 46.914, "M")]
HORI = [("PA", "AEE2", "12", 207.631, "16"), ("PA", "AEE2", "12", 209.457, "17")]

src, dst = sys.argv[1], sys.argv[2]
doc = ezdxf.readfile(src)
msp = doc.modelspace()
burbujas = list(msp.query('INSERT[name=="EJE"]'))


def copiar(h, lab_viejo, dx, dy, nombre):
    lin = doc.entitydb[h]
    s, t = lin.dxf.start, lin.dxf.end
    nl = lin.copy()
    msp.add_entity(nl)
    nl.translate(dx, dy, 0)
    bs = [b for b in burbujas if b.attribs and b.attribs[0].dxf.text == lab_viejo
          and min((b.dxf.insert - q).magnitude for q in (s, t)) < 0.35]
    assert len(bs) == 2, (h, len(bs))
    for b in bs:
        nb = b.copy()
        msp.add_entity(nb)
        nb.translate(dx, dy, 0)
        a = nb.attribs[0]
        a.dxf.text = nombre
        ap = a.dxf.align_point
        a.dxf.insert = Vec3(ap.x - 0.055 * (len(nombre) + 1), ap.y - 0.1, 0)


for planta, h, lab, xn, nombre in VERT:
    copiar(h, lab, xn - doc.entitydb[h].dxf.start.x, 0, nombre)
    print(f"{planta}: eje {nombre} en x = {xn:.3f}")
for planta, h, lab, yn, nombre in HORI:
    copiar(h, lab, 0, yn - doc.entitydb[h].dxf.start.y, nombre)
    print(f"{planta}: eje {nombre} en y = {yn:.3f}")
# corte longitudinal: el eje 15 decia 16
for b in burbujas:
    if b.attribs and b.attribs[0].dxf.text == "16" and 50 < b.dxf.insert.y < 70 and abs(b.dxf.insert.x - 55.878) < 0.01:
        b.attribs[0].dxf.text = "15"
        print("corte: eje 16 -> 15")
doc.saveas(dst)
