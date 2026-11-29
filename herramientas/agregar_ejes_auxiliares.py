"""Ejes auxiliares donde hay muro y no hay eje (Diego: "donde haya muro pones eje, coincida o no").

  PB: A'  en x = 30.335 (muro del bano de afuera, 1.60 m a la izquierda de A)
  PA: A'' en x = 46.914 (muro del tendido, 2.00 m a la izquierda de A)

Se copian la linea del eje A de esa planta y sus dos burbujas, y se les cambia la letra.
Uso: python3 agregar_ejes_auxiliares.py ENTRADA.dxf SALIDA.dxf
"""
import sys
import ezdxf
from ezdxf.math import Vec3

NUEVOS = [  # (planta, linea del eje A, x nueva, nombre)
    ("PB", "ADAE", 30.335, "A'"),
    ("PA", "AE56", 46.914, "A''"),
]

src, dst = sys.argv[1], sys.argv[2]
doc = ezdxf.readfile(src)
msp = doc.modelspace()
for planta, h, xn, nombre in NUEVOS:
    lin = doc.entitydb[h]
    x0 = lin.dxf.start.x
    dx = xn - x0
    nl = lin.copy()
    msp.add_entity(nl)
    nl.translate(dx, 0, 0)
    burb = [b for b in msp.query('INSERT[name=="EJE"]')
            if b.attribs and b.attribs[0].dxf.text == "A" and abs(b.dxf.insert.x - x0) < 1e-6]
    assert len(burb) == 2, (planta, len(burb))
    for b in burb:
        nb = b.copy()
        msp.add_entity(nb)
        nb.translate(dx, 0, 0)
        a = nb.attribs[0]
        a.dxf.text = nombre
        ap = a.dxf.align_point
        a.dxf.insert = Vec3(ap.x - 0.055 * (len(nombre) + 1), a.dxf.insert.y, 0)
    print(f"{planta}: eje {nombre} en x = {xn:.3f}")
doc.saveas(dst)
