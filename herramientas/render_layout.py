# render_layout.py DXF LAYOUT salida.pdf : imprime un layout de papel (mm) a PDF vectorial, fondo blanco
import sys, ezdxf
from ezdxf.addons.drawing import Frontend, RenderContext, layout
from ezdxf.addons.drawing.pymupdf import PyMuPdfBackend
from ezdxf.addons.drawing.properties import LayoutProperties
from ezdxf.addons.drawing.config import Configuration, ColorPolicy, BackgroundPolicy, LineweightPolicy
f,name,out=sys.argv[1:4]
cp=sys.argv[4] if len(sys.argv)>4 else 'COLOR'
doc=ezdxf.readfile(f); L=doc.layouts.get(name)
ctx=RenderContext(doc); be=PyMuPdfBackend()
cfg=Configuration(background_policy=BackgroundPolicy.WHITE, color_policy=getattr(ColorPolicy,cp))
Frontend(ctx,be,config=cfg).draw_layout(L, finalize=True)
w,h=L.dxf.paper_width,L.dxf.paper_height
page=layout.Page(w,h,layout.Units.mm,margins=layout.Margins.all(0))
st=layout.Settings(fit_page=False, scale=1.0)
open(out,'wb').write(be.get_pdf_bytes(page,settings=st)); print(out)
