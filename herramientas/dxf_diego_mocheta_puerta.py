"""DXF de Diego (arquitectonico, sin castillos) con solo dos cambios en el bano de PB (29 nov 2026):

  1) Se recorta la mocheta de 0.10 que sobresalia arriba del muro del eje 5 (lado derecho del bano):
     se borran 8A93, 8A94 y AB8E; 8A6C y 8A95 terminan en 199.631 (pano del muro del eje 5)
     y la cara de arriba del muro del eje 5 (8A85) arranca en 34.782 para cerrar la esquina.
  2) La puerta pasa de 0.70 a 0.80 hasta ese pano: arco 8CFF r 0.80 y hoja 8D00 hasta x = 34.057.

Entrada: la version del usuario que esta en el commit 556aedd (entregables/001_PLANO_CROCHA_R1.1.dxf).
Se quitan las capas de castillos (030-034, 040-042) y el layout 04_CASTILLOS.
Todo lo demas queda igual.

Uso: python3 dxf_diego_mocheta_puerta.py ENTRADA.dxf SALIDA.dxf
"""
import sys
import ezdxf

CAPAS = {"030_Castillos", "031_Castillos_Relleno", "032_Castillos_Texto", "033_Castillos_Etiqueta",
         "034_Cotas_Castillos", "040_Detalle_Castillos", "041_Detalle_Texto", "042_Detalle_Cotas"}

src, dst = sys.argv[1], sys.argv[2]
doc = ezdxf.readfile(src)
db = doc.entitydb

# sin castillos
for L in list(doc.layouts):
    for e in [e for e in L if e.dxf.layer in CAPAS]:
        blk = e.dxf.get("geometry") if e.dxftype() == "DIMENSION" else None
        L.delete_entity(e)
        if blk and blk in doc.blocks:
            doc.blocks.delete_block(blk, safe=False)
if "04_CASTILLOS" in doc.layouts:
    doc.layouts.delete("04_CASTILLOS")
for c in CAPAS:
    if c in doc.layers:
        doc.layers.remove(c)

# 1) mocheta de 0.10
msp = doc.modelspace()
for h in ("8A93", "8A94", "AB8E"):
    msp.delete_entity(db[h])
l = db["8A6C"]
assert abs(l.dxf.start.x - 34.782) < 1e-4 and abs(l.dxf.start.y - 199.731) < 1e-4
l.dxf.start = (34.782, 199.631, 0)
l = db["8A95"]
assert abs(l.dxf.end.x - 34.857) < 1e-4 and abs(l.dxf.end.y - 199.731) < 1e-4
l.dxf.end = (34.857, 199.631, 0)
p = db["8A85"]
pts = [(34.782 if abs(x - 34.932) < 1e-4 else x, y) for x, y, *_ in p.get_points()]
assert pts[0][0] == 34.782 and pts[1][0] == 34.782
p.set_points(pts, format="xy")

# 2) puerta de 0.80
arc = db["8CFF"]
assert abs(arc.dxf.radius - 0.70) < 1e-6
arc.dxf.radius = 0.80
hoja = db["8D00"]
pts = [(34.057 if abs(x - 34.157) < 1e-4 else x, y) for x, y, *_ in hoja.get_points()]
hoja.set_points(pts, format="xy")

doc.saveas(dst)
print("ok:", dst)
