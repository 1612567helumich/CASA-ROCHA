"""Modelo ETABS R1.3 = R1.2 + los dos castillos de concreto nuevos de PA del piers R1.2:
  - K2 de 50 en el eje 17 (antes 14) junto a J: muro de 0 a 0.425 (el castillo va de -0.075 a 0.425);
    se quita el K1 de la esquina (C26).
  - K9 de 55 en el eje 16 (antes 12) junto a P: el tramo de muro entre los muros de 5.422 y 5.822
    (castillo de 5.347 a 5.897); se quitan los K1 de sus puntas (C10015 y C70).
Uso: python3 e2k_cambios_r13.py R1.2.e2k R1.3.e2k
"""
import sys
from e2k_editar import Editor

src, dst = sys.argv[1], sys.argv[2]
ed = Editor(src)
PA = "N+6.00"
for n in ("WC185", "WC186"):
    ed.partir(n, PA, "H", 0.425, n + "K", "MuroConcreto15", "PA-14-K2", "ini")   # 0 - 0.425 concreto
ed.quitar_asignacion("LINE", "C26", PA)
for n in ("WC178", "WC179"):
    ed.asignar(n, PA, "MuroConcreto15", "PA-12-K9")
for c in ("C10015", "C70"):
    ed.quitar_asignacion("LINE", c, PA)
ed.guardar(dst, "R1.3: castillos del piers R1.2, 30 nov 2026")
print("puntos nuevos:", [p.split('"')[1] for p in ed.nuevos_puntos], "| piers nuevos:", ed.nuevos_piers)
