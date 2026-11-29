"""Casa Rocha R1.1 - cambios al DXF del plano (29 nov 2026).

1) Bano de PB (eje 5, entre A y B): la puerta pasa de 0.70 a 0.80 para llegar al
   pano del K4 del eje 5 (y = 199.631), donde estaba el remate de 0.10 que ya se quito.
   Solo se alarga: arco 8CFF r 0.70 -> 0.80 y hoja 8D00 de x 34.157 a 34.057.
   Textos y cotas se quedan como estan.
2) Castillos de concreto (K2 a K8) sin relleno: se borran las 25 HATCH SOLID color 253
   de la capa 031_Castillos_Relleno. Se quedan contorno, estribo y varillas.
3) Simbologia del layout 01_PLANTAS: sin relleno gris y 'K2 a K8 · castillo de concreto'.

Uso: python3 plano_puerta_bano_sin_relleno.py ENTRADA.dxf SALIDA.dxf
"""
import sys
import ezdxf

src, dst = sys.argv[1], sys.argv[2]
doc = ezdxf.readfile(src)
db = doc.entitydb
msp = doc.modelspace()

# 1) puerta del bano de PB
arc = db["8CFF"]
assert arc.dxftype() == "ARC" and abs(arc.dxf.radius - 0.70) < 1e-6
assert abs(arc.dxf.center.x - 34.857) < 1e-4 and abs(arc.dxf.center.y - 200.431) < 1e-4
arc.dxf.radius = 0.80  # cierra en (34.857, 199.631) = pano del K4 del eje 5
hoja = db["8D00"]
pts = [(34.057 if abs(x - 34.157) < 1e-4 else x, y) for x, y, *_ in hoja.get_points()]
assert sum(abs(x - 34.057) < 1e-9 for x, _ in pts) == 2
hoja.set_points(pts, format="xy")

# 2) sin relleno en los castillos de concreto (modelspace)
grises = [h for h in msp.query('HATCH[layer=="031_Castillos_Relleno"]')
          if h.dxf.solid_fill and h.dxf.color == 253]
assert len(grises) == 25, len(grises)
for h in grises:
    msp.delete_entity(h)

# 3) simbologia en 01_PLANTAS
lay = doc.layouts.get("01_PLANTAS")
lay.delete_entity(db["B8D8"])  # relleno gris de la muestra
t = db["B8D9"]
assert t.dxf.text == "K2 a K7 · machón de concreto"
t.dxf.text = "K2 a K8 · castillo de concreto"

doc.saveas(dst)
print("ok:", dst)
