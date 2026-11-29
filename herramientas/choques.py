# choques.py DXF x0 y0 x1 y1 : textos que se enciman con otros textos o con lineas/arcos
import sys, math, ezdxf
from ezdxf import bbox
f=sys.argv[1]; X0,Y0,X1,Y1=map(float,sys.argv[2:6])
doc=ezdxf.readfile(f); msp=doc.modelspace()
skip={'002_EjesVerticales','003_EjesHorizontales','Defpoints','031_Castillos_Relleno','017_LineaDeCorte'}
texts=[]; segs=[]
def inreg(b): return not(b.extmax.x<X0 or b.extmin.x>X1 or b.extmax.y<Y0 or b.extmin.y>Y1)
def add(e,owner):
    t=e.dxftype()
    if e.dxf.layer in skip: return
    if t in('MTEXT','TEXT'):
        b=bbox.extents([e],fast=False)
        if b.has_data and inreg(b):
            s=e.text if t=='MTEXT' else e.dxf.text
            texts.append((owner,s,b))
    elif t=='LINE':
        segs.append((owner,[(e.dxf.start.x,e.dxf.start.y),(e.dxf.end.x,e.dxf.end.y)]))
    elif t=='LWPOLYLINE':
        p=[(x,y) for x,y,*_ in e.get_points()]
        if e.closed: p.append(p[0])
        segs.append((owner,p))
    elif t in('ARC','CIRCLE'):
        c=e.dxf.center; r=e.dxf.radius
        a0,a1=(e.dxf.start_angle,e.dxf.end_angle) if t=='ARC' else (0,360)
        if a1<a0: a1+=360
        n=64; segs.append((owner,[(c.x+r*math.cos(math.radians(a0+(a1-a0)*i/n)),c.y+r*math.sin(math.radians(a0+(a1-a0)*i/n))) for i in range(n+1)]))
for e in msp:
    try: b=bbox.extents([e])
    except Exception: continue
    if not b.has_data or not inreg(b): continue
    if e.dxftype()=='DIMENSION':
        for v in e.virtual_entities():
            v.dxf.layer=e.dxf.layer; add(v, e.dxf.handle)
    elif e.dxftype()=='INSERT':
        for v in e.virtual_entities(): add(v, e.dxf.handle)
    else: add(e, e.dxf.handle)
def seg_box(p,q,b):
    # Liang-Barsky
    x0,y0=p; dx=q[0]-x0; dy=q[1]-y0; t0,t1=0.0,1.0
    for pp,qq in ((-dx,x0-b.extmin.x),(dx,b.extmax.x-x0),(-dy,y0-b.extmin.y),(dy,b.extmax.y-y0)):
        if abs(pp)<1e-12:
            if qq<0: return False
        else:
            r=qq/pp
            if pp<0: t0=max(t0,r)
            else: t1=min(t1,r)
            if t0>t1: return False
    return True
n=0
for i,(o,s,b) in enumerate(texts):
    for j,(o2,s2,b2) in enumerate(texts):
        if j<=i: continue
        if b.extmin.x<b2.extmax.x and b2.extmin.x<b.extmax.x and b.extmin.y<b2.extmax.y and b2.extmin.y<b.extmax.y:
            print('TEXTO-TEXTO',repr(s),o,'x',repr(s2),o2); n+=1
    for o2,p in segs:
        if o2==o: continue
        if any(seg_box(p[k],p[k+1],b) for k in range(len(p)-1)):
            print('TEXTO-LINEA',repr(s),o,'x',o2); n+=1
print('choques:',n)
