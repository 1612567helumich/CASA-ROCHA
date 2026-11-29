# foto.py DXF x0 y0 x1 y1 salida.png [px_ancho] [fondo] [capas_ocultas,...]
import sys, ezdxf
from ezdxf import bbox
from ezdxf.math import BoundingBox2d
from ezdxf.addons.drawing import Frontend, RenderContext, layout
from ezdxf.addons.drawing.pymupdf import PyMuPdfBackend
from ezdxf.addons.drawing.properties import LayoutProperties
from ezdxf.addons.drawing.config import Configuration, LineweightPolicy
f=sys.argv[1]; x0,y0,x1,y1=map(float,sys.argv[2:6]); out=sys.argv[6]
W=int(sys.argv[7]) if len(sys.argv)>7 else 1600
bg=sys.argv[8] if len(sys.argv)>8 else '#000000'
hide=set(sys.argv[9].split(',')) if len(sys.argv)>9 and sys.argv[9] else set()
doc=ezdxf.readfile(f); msp=doc.modelspace()
keep=set()
for e in msp:
    if e.dxf.layer in hide: continue
    try: b=bbox.extents([e])
    except Exception: continue
    if not b.has_data: continue
    if b.extmax.x<x0 or b.extmin.x>x1 or b.extmax.y<y0 or b.extmin.y>y1: continue
    keep.add(e.dxf.handle)
ctx=RenderContext(doc)
be=PyMuPdfBackend()
cfg=Configuration(lineweight_policy=LineweightPolicy.RELATIVE)
fe=Frontend(ctx,be,config=cfg)
lp=LayoutProperties.from_layout(msp); lp.set_colors(bg)
fe.draw_layout(msp, filter_func=lambda e: e.dxf.handle in keep, layout_properties=lp)
w_mm=200.0; h_mm=w_mm*(y1-y0)/(x1-x0)
page=layout.Page(w_mm,h_mm,layout.Units.mm,margins=layout.Margins.all(0))
st=layout.Settings(fit_page=True)
dpi=int(W/(w_mm/25.4))
png=be.get_pixmap_bytes(page,fmt='png',settings=st,dpi=dpi,render_box=BoundingBox2d([(x0,y0),(x1,y1)]))
open(out,'wb').write(png); print(out, len(png))
