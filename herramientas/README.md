# Herramientas del plano (Casa Rocha)

Scripts de Python (ezdxf 1.4, PyMuPDF) para el DXF `entregables/001_PLANO_CROCHA_R1.1.dxf`.

| Script | Para qué |
|---|---|
| `render_layout.py DXF LAYOUT salida.pdf` | Imprime un layout de papel a PDF vectorial con fondo blanco. Con `01_PLANTAS` sale igual a la hoja 1 de `001_PLANO_CROCHA_R1.1.pdf` (comparado píxel por píxel). Tarda unos 2 min. |
| `foto.py DXF x0 y0 x1 y1 salida.png [px] [fondo] [capas_ocultas]` | Foto PNG de una zona del model space (coordenadas en m). |
| `choques.py DXF x0 y0 x1 y1` | Busca textos encimados con otros textos o con líneas y arcos dentro de una zona. |
| `plano_puerta_bano_sin_relleno.py ENTRADA.dxf SALIDA.dxf` | Cambio del 29 nov 2026: puerta del baño de PB de 0.70 a 0.80, quita el relleno de los castillos de concreto (K2 a K8) y corrige la simbología. |

Instalación: `pip install ezdxf pymupdf pillow`.
