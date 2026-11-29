# Herramientas del plano (Casa Rocha)

Scripts de Python (ezdxf 1.4, PyMuPDF) para el DXF `entregables/001_PLANO_CROCHA_R1.1.dxf`.

| Script | Para qué |
|---|---|
| `render_layout.py DXF LAYOUT salida.pdf` | Imprime un layout de papel a PDF vectorial con fondo blanco. Con `01_PLANTAS` sale igual a la hoja 1 de `001_PLANO_CROCHA_R1.1.pdf` (comparado píxel por píxel). Tarda unos 2 min. |
| `foto.py DXF x0 y0 x1 y1 salida.png [px] [fondo] [capas_ocultas]` | Foto PNG de una zona del model space (coordenadas en m). |
| `choques.py DXF x0 y0 x1 y1` | Busca textos encimados con otros textos o con líneas y arcos dentro de una zona. |
| `dxf_diego_mocheta_puerta.py ENTRADA.dxf SALIDA.dxf` | DXF de Diego (sin castillos) con solo la mocheta de 0.10 recortada y la puerta del baño de PB de 0.80. Entrada: la versión del usuario del commit 556aedd. Es el `entregables/001_PLANO_CROCHA_R1.1.dxf` actual. |
| `plano_puerta_bano_sin_relleno.py ENTRADA.dxf SALIDA.dxf` | Para el DXF con castillos (el del PDF del plano, commit 063f85b): puerta de 0.80, castillos de concreto sin relleno y simbología corregida. |

Instalación: `pip install ezdxf pymupdf pillow`.

El DXF con castillos (del que sale `001_PLANO_CROCHA_R1.1.pdf`) ya no está en `entregables/`: se saca con `git show 063f85b:entregables/001_PLANO_CROCHA_R1.1.dxf`.
