"""Muros y vanos de una planta sobre sus ejes, sacados del DXF (para el dibujo de castillos estilo piers).

Para cada eje con muro: tramos de muro (caras a 0.03-0.08 m del eje) y, entre tramos, los vanos
(hueco con puerta o ventana de las capas 011_Puertas / 012_Ventanas).
"""
import ezdxf
from ezdxf import bbox
import ejes_con_muro as M


def muros_y_vanos(doc, planta="PB", lmin=0.10):
    xa, xb = M.PLANTAS[planta]
    segs = M.segmentos(doc)
    E = M.ejes(doc)
    msp = doc.modelspace()
    abert = []
    for e in msp:
        if e.dxf.layer in ("011_Puertas", "012_Ventanas"):
            try:
                b = bbox.extents([e])
            except Exception:
                continue
            if b.has_data and xa <= b.extmin.x <= xb:
                abert.append(b)
    out = {}
    for ori in ("V", "H"):
        for lab, (c, h) in E[planta][ori].items():
            lo, hi = (M.Y0, M.Y1) if ori == "V" else (xa, xb)
            lados = []
            for (x0, y0), (x1, y1) in segs:
                if ori == "V" and abs(x0 - x1) < 1e-4:
                    d, a, b = x0 - c, min(y0, y1), max(y0, y1)
                elif ori == "H" and abs(y0 - y1) < 1e-4:
                    d, a, b = y0 - c, min(x0, x1), max(x0, x1)
                else:
                    continue
                if M.DMIN <= abs(d) <= M.TOL and b > lo and a < hi:
                    lados.append([max(a, lo), min(b, hi)])
            tramos = [t for t in M.union(lados) if t[1] - t[0] >= lmin]
            if not tramos or M.largo(tramos) < M.LMIN:
                continue
            vanos = []
            for (a0, a1), (b0, b1) in zip(tramos, tramos[1:]):
                g0, g1 = a1, b0
                for bb in abert:
                    if ori == "V":
                        hit = bb.extmin.x - 0.2 <= c <= bb.extmax.x + 0.2 and bb.extmax.y > g0 + 0.05 and bb.extmin.y < g1 - 0.05
                    else:
                        hit = bb.extmin.y - 0.2 <= c <= bb.extmax.y + 0.2 and bb.extmax.x > g0 + 0.05 and bb.extmin.x < g1 - 0.05
                    if hit:
                        vanos.append([g0, g1])
                        break
            out[(ori, lab)] = {"c": c, "muros": tramos, "vanos": vanos}
    return out


if __name__ == "__main__":
    import sys
    doc = ezdxf.readfile(sys.argv[1])
    for (ori, lab), v in sorted(muros_y_vanos(doc).items(), key=lambda kv: (kv[0][0], kv[1]["c"])):
        print(ori, lab, f"{v['c']:.3f}", "muros", " ".join(f"[{a:.3f},{b:.3f}]" for a, b in v["muros"]),
              "| vanos", " ".join(f"[{a:.3f},{b:.3f}]" for a, b in v["vanos"]))
