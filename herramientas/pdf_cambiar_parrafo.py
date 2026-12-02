"""Cambia el texto de un párrafo de una hoja de PDF (como la de Notas y Preguntas del piers) con la misma letra,
tamaño y color, y lo vuelve a acomodar al mismo ancho. Si el párrafo nuevo tiene más o menos renglones, lo que
sigue abajo se recorre lo mismo. Lo demás de la hoja no se toca.

El párrafo se busca por cómo empieza (p. ej. "3.-"); termina donde el renglón siguiente ya no va pegado.
Letras: DejaVu Sans y DejaVu Sans Bold del sistema (las del PDF vienen recortadas).

Uso: python3 pdf_cambiar_parrafo.py ENTRADA.pdf SALIDA.pdf HOJA(1..n) "inicio del párrafo" "texto nuevo"
"""
import sys

import pymupdf as fitz

FUENTES = {"DejaVuSans": "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
           "DejaVuSans-Bold": "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"}

entrada, salida, hoja, inicio, nuevo = sys.argv[1:6]
doc = fitz.open(entrada)
pg = doc[int(hoja) - 1]
renglones = []
for b in pg.get_text("dict")["blocks"]:
    for l in b.get("lines", []):
        sp = [s for s in l["spans"] if s["text"].strip()]
        if sp:
            renglones.append(dict(spans=sp, y=sp[0]["origin"][1], x=sp[0]["origin"][0], bbox=fitz.Rect(l["bbox"])))
renglones.sort(key=lambda r: r["y"])
paso = min(b["y"] - a["y"] for a, b in zip(renglones, renglones[1:]) if b["y"] - a["y"] > 1)  # renglón a renglón
i0 = next(i for i, r in enumerate(renglones) if "".join(s["text"] for s in r["spans"]).startswith(inicio))
i1 = i0 + 1
while i1 < len(renglones) and renglones[i1]["y"] - renglones[i1 - 1]["y"] < paso * 1.2:
    i1 += 1
viejo = renglones[i0:i1]
s0 = viejo[0]["spans"][0]
fuente = fitz.Font(fontfile=FUENTES[s0["font"]])
ancho = max(r["bbox"].x1 for r in renglones) - viejo[0]["x"]   # el renglón más largo de la hoja
lineas, act = [], ""
for p in nuevo.split():
    prueba = (act + " " + p).strip()
    if act and fuente.text_length(prueba, fontsize=s0["size"]) > ancho:
        lineas.append(act)
        act = p
    else:
        act = prueba
lineas.append(act)
delta = (len(lineas) - len(viejo)) * paso
quitar = renglones[i0:] if delta else viejo
for r in quitar:
    pg.add_redact_annot(r["bbox"] + (-1, -1, 1, 1))
pg.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
color = fitz.sRGB_to_pdf(s0["color"])
tw = fitz.TextWriter(pg.rect)
for k, t in enumerate(lineas):
    tw.append((viejo[0]["x"], viejo[0]["y"] + k * paso), t, font=fuente, fontsize=s0["size"])
tw.write_text(pg, color=color)
if delta:
    for r in renglones[i1:]:
        for s in r["spans"]:
            t2 = fitz.TextWriter(pg.rect)
            t2.append((s["origin"][0], s["origin"][1] + delta), s["text"], font=fitz.Font(fontfile=FUENTES[s["font"]]),
                      fontsize=s["size"])
            t2.write_text(pg, color=fitz.sRGB_to_pdf(s["color"]))
doc.save(salida, garbage=3, deflate=True)
print(f"párrafo de {len(viejo)} renglones -> {len(lineas)}; lo de abajo se recorre {delta:.1f} pt")
for t in lineas:
    print("  ", t)
