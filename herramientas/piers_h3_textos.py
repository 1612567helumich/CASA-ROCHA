"""Hoja 3 del PDF de piers (secciones): piezas de K3 y K4 al dia y sin los largos de 74, 78 y 84.

Solo se cambian tres renglones de texto (se borra el texto viejo y se escribe el nuevo en el
mismo lugar, misma letra, tamano y color). Las secciones no se tocan.

Uso: python3 piers_h3_textos.py ENTRADA.pdf SALIDA.pdf   (hoja 3 = pagina indice 2)
"""
import sys
import pymupdf as fitz

FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
FR = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
CAMBIOS = [
    ("K4 · castillo 15 × 80 cm (4 pzas)", "K4 · castillo 15 × 80 cm (7 pzas)"),
    ("K3 · castillo 15 × 70 cm (9 pzas; en las S: 74, 78 y 84 cm)", "K3 · castillo 15 × 70 cm (6 pzas)"),
    ("Eje G: K5 + K6 de 85 + K3 de 84 · Eje B: K3 de 78 + K7 de 45 + K3 de 74.",
     "Eje E: K5 de 60 + K6 de 85 (centrado en E) + K4 de 80 · Eje C: K4 de 80 + K7 de 45 + K4 de 80."),
    ("Muros en S (ejes G y B): cada castillo lleva su armado y se cuelan juntos, sin encimarse.",
     "Muros en S (ejes E y C de PB): cada castillo lleva su armado y se cuelan juntos, sin encimarse."),
]

src, dst = sys.argv[1], sys.argv[2]
doc = fitz.open(src)
p = doc[2]
lineas = []
for b in p.get_text("dict")["blocks"]:
    for l in b.get("lines", []):
        t = "".join(s["text"] for s in l["spans"])
        lineas.append((t, l))
nuevos = []
for viejo, nuevo in CAMBIOS:
    hit = [l for t, l in lineas if t == viejo]
    assert len(hit) == 1, viejo
    l = hit[0]
    s = l["spans"][0]
    p.add_redact_annot(fitz.Rect(l["bbox"]), fill=False)
    c = s["color"]
    nuevos.append((s["origin"], nuevo, s["size"], FB if "Bold" in s["font"] else FR,
                   ((c >> 16 & 255) / 255, (c >> 8 & 255) / 255, (c & 255) / 255)))
p.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE,
                   text=fitz.PDF_REDACT_TEXT_REMOVE)
for (x, y), t, size, ff, col in nuevos:
    p.insert_text((x, y), t, fontsize=size, fontname="djb" if ff == FB else "djr", fontfile=ff, color=col)
doc.save(dst, garbage=4, deflate=True)
print("ok")
