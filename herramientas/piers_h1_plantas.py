"""Hoja 1 del PDF de piers sacada de nuevo del DXF de Diego: PB, PA y azotea arquitectonicas,
con el mismo acomodo y escala que la hoja del 17 nov (26.974 pt/m) y los ejes del DXF
(nombres del barrido) dibujados encima con el estilo de piers.

Muros en gris casi negro y todo lo demas en gris, linea de 0.25 mm. Los titulos se copian de la
hoja vieja.

Uso: python3 piers_h1_plantas.py DXF_DIEGO.dxf PIERS_VIEJO.pdf LAYOUT.json SALIDA.pdf
  LAYOUT.json: posiciones de la hoja vieja (escala, eje A de cada planta, eje 15, burbujas).
"""
import io
import json
import sys
import ezdxf
import pikepdf
import pymupdf as fitz
from ezdxf import bbox
from ezdxf.math import BoundingBox2d
from ezdxf.addons.drawing import Frontend, RenderContext, layout
from ezdxf.addons.drawing.pymupdf import PyMuPdfBackend
from ezdxf.addons.drawing.config import Configuration, LineweightPolicy
from ezdxf.addons.drawing.properties import LayoutProperties
sys.path.insert(0, __file__.rsplit("/", 1)[0])
import ejes_con_muro as M

DXF, VIEJO, LAYOUT, OUT = sys.argv[1:5]
lay = json.load(open(LAYOUT))
A_MODELO = {"PB": 31.936, "PA": 48.913, "AZ": 65.325}   # eje A de antes en cada planta
Y15 = 217.981
W, H = 1339.0, 964.8
FRANJA = {"PB": (0.0, 441.0), "PA": (441.0, 883.0), "AZ": (883.0, W)}
COL_EJE = (0.3568627451, 0.4196078431, 0.5215686275)
COL_BURB = (0.12, 0.23, 0.41)
COL_TXT = (0.1215686275, 0.2274509804, 0.4078431373)
FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
SIN = {"002_EjesVerticales", "003_EjesHorizontales"}

doc = ezdxf.readfile(DXF)
msp = doc.modelspace()


def a_pt(p, x, y):
    k = lay[p]["kx"]
    return lay[p]["xA_pt"] + (x - A_MODELO[p]) * k, lay[p]["y15_pt"] + (Y15 - y) * k


def a_modelo(p, xp, yp):
    k = lay[p]["kx"]
    return A_MODELO[p] + (xp - lay[p]["xA_pt"]) / k, Y15 - (yp - lay[p]["y15_pt"]) / k


# --- 1) pagina: solo los titulos de la hoja vieja
pdf = pikepdf.open(VIEJO)
pg = pdf.pages[0]
ops = list(pikepdf.parse_content_stream(pg))
quedan, pila = [], []
for i, o in enumerate(ops):
    if str(o.operator) == "q":
        pila.append(i)
    elif str(o.operator) == "Q":
        ini = pila.pop()
        blk = ops[ini:i + 1]
        tf = [x.operands for x in blk if str(x.operator) == "Tf"]
        if tf and float(tf[0][1]) == 13.0 and not any(str(x.operator) == "q" for x in blk[1:]):
            quedan += blk
pg.Contents = pdf.make_stream(pikepdf.unparse_content_stream(quedan))
new = pikepdf.Pdf.new()
new.pages.append(pg)
buf = io.BytesIO()
new.save(buf)
out = fitz.open("pdf", buf.getvalue())
page = out[0]

# --- 2) cada planta dibujada del DXF en su lugar
for p, (fx0, fx1) in FRANJA.items():
    x0, y1 = a_modelo(p, fx0, 50.0)
    x1, y0 = a_modelo(p, fx1, H)
    keep = set()
    for e in msp:
        if e.dxf.layer in SIN:
            continue
        try:
            b = bbox.extents([e])
        except Exception:
            continue
        if b.has_data and b.extmin.x >= x0 - 0.5 and b.extmax.x <= x1 + 0.5 and b.extmax.y > y0 and b.extmin.y < y1:
            keep.add(e.dxf.handle)
    be = PyMuPdfBackend()
    fe = Frontend(RenderContext(doc), be, config=Configuration(lineweight_policy=LineweightPolicy.ABSOLUTE))

    def gris(e, prop):
        prop.color = "#1a1a1a" if e.dxf.layer == "001_Muros" else "#7a7a7a"
        prop.lineweight = 0.25
    fe.push_property_override_function(gris)
    lp = LayoutProperties.from_layout(msp)
    lp.set_colors("#ffffff")
    fe.draw_layout(msp, filter_func=lambda e: e.dxf.handle in keep, layout_properties=lp)
    wpt, hpt = fx1 - fx0, H - 50.0
    pg_ = layout.Page(wpt * 25.4 / 72, hpt * 25.4 / 72, layout.Units.mm, margins=layout.Margins.all(0))
    src = fitz.open("pdf", be.get_pdf_bytes(pg_, settings=layout.Settings(fit_page=True),
                                             render_box=BoundingBox2d([(x0, y0), (x1, y1)])))
    page.show_pdf_page(fitz.Rect(fx0, 50.0, fx1, H), src, 0)

# --- 3) ejes del DXF con el estilo de piers
E = M.ejes(doc)
font = fitz.Font(fontfile=FB)
sh = page.new_shape()
etiquetas = []
for p in FRANJA:
    L = lay[p]
    for lab, (x, h) in E[p]["V"].items():
        xp, _ = a_pt(p, x, Y15)
        sh.draw_line((xp, L["v_y0"]), (xp, L["v_y1"]))
        sh.finish(color=COL_EJE, width=0.6, dashes="[4.8 1.8 0.6 1.8] 0", lineCap=0, closePath=False)
        etiquetas += [(xp, L["bub_y_arr"], lab), (xp, L["bub_y_aba"], lab)]
    for lab, (y, h) in E[p]["H"].items():
        _, yp = a_pt(p, A_MODELO[p], y)
        sh.draw_line((L["h_x0"], yp), (L["h_x1"], yp))
        sh.finish(color=COL_EJE, width=0.6, dashes="[4.8 1.8 0.6 1.8] 0", lineCap=0, closePath=False)
        etiquetas += [(L["bub_x_izq"], yp, lab), (L["bub_x_der"], yp, lab)]
for cx, cy, lab in etiquetas:
    sh.draw_circle((cx, cy), lay["PB"]["r"])
    sh.finish(color=COL_BURB, fill=(1, 1, 1), width=1.0)
sh.commit()
for cx, cy, lab in etiquetas:
    size = 8.0 if lab.isdigit() else 7.6
    w = font.text_length(lab, fontsize=size)
    page.insert_text((cx - w / 2, cy + 0.3645 * size), lab, fontsize=size, fontname="djb", fontfile=FB, color=COL_TXT)
out.save(OUT, garbage=4, deflate=True)
print("ejes:", {p: (len(E[p]["V"]), len(E[p]["H"])) for p in FRANJA}, "burbujas:", len(etiquetas))
