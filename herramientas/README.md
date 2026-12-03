# Herramientas del plano (Casa Rocha)

Scripts de Python (ezdxf 1.4, PyMuPDF) para los DXF: el de Diego (sin castillos) es `entregables/dxf_diego/001_PLANO_CROCHA_R1.1.dxf` y el de castillos es `entregables/001_PLANO_CROCHA_R1.1.dxf` (así quedaron al juntar la otra sesión, rama claude/wonderful-mendel-g9ginw).

| Script | Para qué |
|---|---|
| `render_layout.py DXF LAYOUT salida.pdf` | Imprime un layout de papel a PDF vectorial con fondo blanco. Con `01_PLANTAS` sale igual a la hoja 1 de `001_PLANO_CROCHA_R1.1.pdf` (comparado píxel por píxel). Tarda unos 2 min. |
| `foto.py DXF x0 y0 x1 y1 salida.png [px] [fondo] [capas_ocultas]` | Foto PNG de una zona del model space (coordenadas en m). |
| `choques.py DXF x0 y0 x1 y1` | Busca textos encimados con otros textos o con líneas y arcos dentro de una zona. |
| `dxf_diego_mocheta_puerta.py ENTRADA.dxf SALIDA.dxf` | DXF de Diego (sin castillos) con solo la mocheta de 0.10 recortada y la puerta del baño de PB de 0.80. Entrada: la versión del usuario del commit 556aedd. Es la base de `entregables/dxf_diego/001_PLANO_CROCHA_R1.1.dxf` (la otra sesión le agregó el eje 18 en PA, y = 14.247). |
| `plano_puerta_bano_sin_relleno.py ENTRADA.dxf SALIDA.dxf` | Para el DXF con castillos (el del PDF del plano, commit 063f85b): puerta de 0.80, castillos de concreto sin relleno y simbología corregida. |

Instalación: `pip install ezdxf pymupdf pillow`.
| `ejes_con_muro.py PLANO.dxf` | Qué ejes llevan muro en PB, PA y azotea (el eje pasa por el muro: cara a 0.03–0.08 m; una línea sola sobre el eje no cuenta). |
| `quitar_ejes_sin_muro.py ENTRADA.dxf SALIDA.dxf` | Quita del DXF los ejes sin muro (línea y burbujas) por planta; en cortes, solo los que no tienen muro en ninguna planta. |
| `piers_h1_quitar_ejes.py ENTRADA.pdf SALIDA.pdf` | Hoja 1 del PDF de piers: quita los mismos ejes (línea, burbujas y letras) sin tocar lo demás. |
| `piers_h2_pb.py DXF_CASTILLOS.dxf PIERS_VIEJO.pdf datos/ SALIDA.pdf` | Hoja 2 del PDF de piers (PB, castillos con armado), con los castillos del DXF de castillos y los ejes de PB (A–G, 1–8). `datos/` trae muros, vanos y etiquetas de la hoja del 17 nov. |
| `piers_h3_textos.py ENTRADA.pdf SALIDA.pdf` | Hoja 3 del PDF de piers: K3 6 pzas, K4 7 pzas y la nota de las S sin 74, 78 y 84. |
| `agregar_ejes_auxiliares.py ENTRADA.dxf SALIDA.dxf` | Ejes propios donde hay muro y ningún eje cerca: baño de afuera (PB), tendido, lavado y baños (PA). |
| `renombrar_ejes.py ENTRADA.dxf SALIDA.dxf tabla.json` | Nombres por barrido: números de abajo hacia arriba y letras de izquierda a derecha, primero PB, luego PA, luego azotea (sin I, O ni K). PB: A–G y 1–8; PA: H–R y 9–17; azotea: S–V y 18–22. |
| `piers_h1_plantas.py DXF_DIEGO.dxf PIERS_VIEJO.pdf datos/h1_layout.json SALIDA.pdf` | Hoja 1 de piers sacada de nuevo del DXF de Diego (mismo acomodo y escala que la del 17 nov) con sus ejes encima. Es la que va en el PDF. |
| `piers_h1_ejes.py ENTRADA.pdf tabla.json SALIDA.pdf` | (Anterior) renombraba los ejes sobre la hoja vieja. |
| `pdf_cambiar_parrafo.py ENTRADA.pdf SALIDA.pdf HOJA "inicio" "texto nuevo"` | Cambia un párrafo de una hoja del PDF con la misma letra, tamaño y color (si cambia de renglones, recorre lo de abajo). Con él se cambió el punto 3 de la hoja 6 (Notas y Preguntas) del piers R1.3: sin lo del perfil IR, ahora las nervaduras de hasta 70 cm y la regla L/h ≤ 14; y en la duda de las dalas ya no dice que la del eje 12 se pretende mover. |
| `muros_pb.py PLANO.dxf` | Muros y vanos sobre cada eje sacados del DXF (para revisar). |

El DXF con castillos (del que sale `001_PLANO_CROCHA_R1.1.pdf`) está otra vez en `entregables/001_PLANO_CROCHA_R1.1.dxf` (versión de la otra sesión, sin el K1 de PA pegado al K3 del eje 8); el de Diego está en `entregables/dxf_diego/`.

Orden para rehacer el DXF: `quitar_ejes_sin_muro.py` → `agregar_ejes_auxiliares.py` → `renombrar_ejes.py`. Para la hoja 1 de piers: `piers_h1_plantas.py` (sale directo del DXF).

## Modelo ETABS

| Script | Para qué |
|---|---|
| `e2k.py` | Lee un .e2k (puntos, muros, columnas, asignaciones) y deja editarlo sin tocar lo demás. Guarda con saltos de línea de Windows. |
| `e2k_cambios_r12.py R1.1.e2k R1.2.e2k` | R1.2: castillos de los planos (quita la mochetilla de 0.10, extremos de castillos de concreto de PB a la medida, castillos de concreto de PA con su pier, K8, fuera las columnas K1 dentro de concreto). |
| `e2k_editar.py` | Editor de e2k (mover puntos, partir muros, sección y pier, quitar con grupos y cargas) y revisión de todas las referencias al guardar. |
| `e2k_cambios_r13.py R1.2.e2k R1.3.e2k` | R1.3: los dos castillos nuevos de PA del piers R1.2 (K2 de 50 en el eje 17 junto a J y K9 de 55 en el eje 16 junto a P). |
| `marcar_muros_pa.py PIERS_R12.pdf MUROS.xlsx MODELO_R12.e2k SALIDA.pdf [FOTO.png] [--concreto]` | Hoja 2 del piers R1.2 con los muros de PA que no pasan (hoja MUROS, corrida del 30 nov) en rojo con el nombre del pier, las 3 dalas que no pasan en amarillo con la columna a la mitad, y la tabla de por qué. Revisa que no se encime nada y que las flechas no se crucen. Sale `entregables/001_MUROS_PA_NO_PASAN_R1.2.pdf` y `.png`. |
| `grafica_concreto_pa.py MUROS.xlsx SALIDA.png` | Los 20 muros de PA que no pasan: V_u/V_R con tabique (hoja MUROS) y si fueran muros de concreto de 15 cm, f'c 250 (NTC-C 6.5.5.3.3 y 6.5.5.3.4, mismos datos que MACHONES_CONCRETO). Sale `entregables/001_MUROS_PA_CONCRETO_R1.2.png`. |
| `marcar_muros_pa.py ... --concreto` | Propuesta de muros de concreto nuevos en PA con la columna a la mitad de las 3 dalas: los que no pasan van de concreto (15 cm, f'c 250, NTC-C 6.5.5.3.3), menos PA-3-2, PA-12-1 y PA-F-1, que siguen de tabique. Sale `entregables/001_MUROS_CONCRETO_PA_PROPUESTA_R1.2.pdf` y `.png`. |
| `grafica_sismo_gravedad_pa.py MUROS.xlsx SALIDA.png [SALIDA.pdf]` | Los 20 muros de PA que no pasan: qué parte del V_u es sismo y qué parte carga vertical (de PIER_FORCES: (Max ± Min)/2 de las combinaciones de sismo), en % de V_R. Sale `entregables/001_MUROS_PA_SISMO_VS_CARGA_VERTICAL_R1.2.png`. |
| `continuidad_pa.py PIERS_R12.pdf MUROS.xlsx MODELO_R12.e2k SALIDA.pdf [FOTO.png]` | Hoja 2 del piers con la continuidad de muros: en verde los muros de PA con muro de PB de 0 a 3 m abajo, en rojo los que van sobre dala, vano o nada, y cuántos de los que no pasan tienen muro abajo. Sale `entregables/001_CONTINUIDAD_MUROS_PA_R1.2.pdf` y `.png`. |
| `e2k_cambios_r14.py R1.3.e2k R1.4.e2k` | R1.4: los 17 muros de PA de la propuesta a concreto (MuroConcreto15, mismo pier), dalas de los ejes 12 y 14 de 25x30 (sección NP-25x30 nueva) y 3 columnas de 20x30 en PB, empotradas, a la mitad de las dalas de los ejes 9, 16 y P (la viga se parte en la columna). |
| `e2k_cambios_r16.py R1.4.e2k R1.6.e2k` | R1.6 = R1.4 sin el aviso «Check meshing, area F4»: F2 y F4 de azotea eran las únicas losas en sentido antihorario y F4 trae el hueco A3 adentro (ETABS lo sumaba en vez de restarlo). Se voltea el orden de sus puntos. (La R1.5, que partía F4, no lo quitaba y se borró.) |
| `e2k_sin_hueco_a3.py ENTRADA.e2k SALIDA.e2k "nota"` | Quita el hueco A3 de azotea (dentro de la losa F4) con sus 4 puntos; con él salía el aviso de mallado de F4. |

| `e2k_combinar_r13.py R1.2.e2k R1.3.e2k` | R1.3 = R1.2 (corrida del Libro1) + los arreglos de la otra sesión: punto 53 de regreso a x = 4.327 (la dala B50091_5 ya no queda chueca), muro del lavado WC163 y su K1 C53 a x = 4.247 con punto propio 91028, y K1 en modo diseño. Es el e2k del que sale el modelo de STAAD. |
| `e2k_sin_columnas_r12.py R1.3.e2k SALIDA.e2k` | Fuente del STAAD R1.2 (3 dic): la R1.3 sin las 3 columnas de PB (ahí van nervaduras; las dalas vuelven a ser una sola) y en PA solo los 10 castillos de concreto del piers (los 17 muros de la propuesta regresan a tabique). Sale `entregables/001_EST_CROCHA_R1.2_STAAD.e2k`. |

**e2k vigente:** `entregables/001_EST_CROCHA_R1.3.e2k` (1 dic) = la R1.2 de la corrida del Libro1 (17 muros de concreto en PA, dalas de 25 en los ejes 12 y 14, 3 columnas de 20x30 en PB, losas F2 y F4 en sentido horario, sin el hueco A3) más los arreglos de la otra sesión (punto 53, muro del lavado, K1 en diseño). El R1.2 anterior (el de la corrida del 30 nov) es `git show 5afddae:entregables/001_EST_CROCHA_R1.2.e2k`; las intermedias R1.3 (2f0a0f9), R1.4 (e9be93d) y R1.6 (1e6313a) también están en git.

## Análisis sísmico estático

| Script | Para qué |
|---|---|
| `hoja_estatico.py MODELO.e2k story_forces.json SALIDA.xlsx [CAPTURAS.json]` | Hoja de Excel del método estático (MDOC CFE 2015, 3.3.5) con todo en fórmulas: coeficiente V0/WT (directo, o con a, Q', α, R, ρ y Acd, ec. 3.8 y 3.3.2.4), fuerzas por nivel (ec. 3.10), cortante y volteo reducido por entrepiso (ec. 3.21), rigidez de cada muro (flexión + cortante; tabique con Gm = 0.2 Em, NTC-M 2.8.6.4.1), centro de torsión, excentricidades de diseño e1 = 1.5es + 0.05b y e2 = 0.5es − 0.05b y momentos torsionantes (ec. 3.15 y 3.16), cortante de cada muro (directo + torsión, el peor de e1 y e2, no menor que el directo, sismo X y Y combinados por la raíz de la suma de cuadrados, ec. 3.25, por el factor de carga), periodo de Schwartz (ec. 3.12) y revisión del cortante del espectral contra el 70% del estático (3.3.6.3). Cada dato y fórmula dice la página del PDF `MDOC SISMO 2015.pdf` de donde sale (la del PDF es la impresa); lo que no viene en el CFE (factor de carga, E y G, rigidez de los muros y reparto por rigideces) lo dice. Lo que sale de las NTC 2023 (Criterios: factor de carga y combinación; Mampostería: f'm, Em, Gm, rigideces con flexión y cortante; Concreto: Ec, y el 0.70·Ig de la tabla 3.3.4.3.a, que la hoja no aplica) lleva el archivo y la página del PDF; en DATOS el CFE y las NTC van en dos columnas aparte. Con `CAPTURAS.json` se pone encima lo que ya se había capturado. Sale llenada con el modelo de STAAD R1.2: pesos y centros de masa por nivel, dimensiones de las losas y los 67 tramos de muro de altura completa. Sale `entregables/001_ANALISIS_ESTATICO_CROCHA_R1.0.xlsx`. |
| `capturas_hoja_estatico.py LIBRO.xlsx SALIDA.json` | Saca lo capturado (celdas amarillas) de una hoja del estático ya llenada, para volver a generarla con `hoja_estatico.py` sin perderlo. Correr con `python3 -I` si el libro viene de fuera. `datos/capturas_hoja_estatico.json` es la que mandó Diego el 3 dic (fila 6 en NO, a = 0.1705, ρ = 0.8, muros empotrados). |

## Modelo de STAAD

| Script | Para qué |
|---|---|
| `e2k_a_staad.py MODELO.e2k SALIDA.std [--fuerzas datos/story_forces.json] [--reporte rep.json]` | Pasa el e2k a STAAD.Pro. Malla local de 1.0 m: cada muro y cada losa con su propia cuadrícula (sus líneas propias más una retícula común a cada metro, pegada al eje real más cercano si queda a menos de 25 cm) y celdas de transición en las orillas donde la vecina trae nodos distintos; las tiras delgadas (entre ejes a 5–10 cm) se parten en escalera a pasos de ≤ 8 veces su ancho, sin triángulos, para que STAAD no las marque. Coordenadas a menos de 4 cm se juntan (se mueve ≤ 3.8 cm). Muros y losas con su espesor y material, vigas y columnas partidas en todos sus nodos con su sección (PRIS), desfase de vigas por CARDINALPT, densidad × WMOD de las NP, base empotrada, diafragmas rígidos (SLAVE ZX), cargas por patrón, viento y sismo estático por piso con su torsión (de Story Forces), masa de ETABS concentrada en los pisos (solo en el primer espectro: STAAD la usa para todos), 6 espectros CQC con SIGN (resultados con signo), torsión accidental como caso aparte, combinaciones aplanadas (las de espectro van +ECC y −ECC), grupos por pier y por grupo de ETABS, y al final lo que se imprime en el .ANL: fuerzas en las esquinas de las placas de muro de abajo y de arriba de cada piso y fuerzas en barras (SXSV, SYSV, Comb2.2 y Comb4.x), desplazamientos de los nodos de los pisos (espectros) y reacciones (Comb0 y Comb6.x). Revisa nodos colgados, placas repetidas, áreas por cara, pesos y masas. |
| `story_forces_a_json.py LIBRO.xlsx SALIDA.json "Viento X" "Viento Y" "Sismo" "~Static" "SX" "SY"` | Saca de la tabla Story Forces de ETABS las fuerzas por piso de viento, sismo estático (6 pasos con excentricidad), estáticos equivalentes de los espectros (para la torsión accidental) y cortantes de los espectros. Correr con `python3 -I`. `datos/story_forces_R1.2.json` es el del Libro1 (corrida R1.2). |
| `foto_staad.py MODELO.std SALIDA.pdf SALIDA.png "renglón 1\|renglón 2"` | Vista 3D de la malla del .std (tabique, concreto, losas, vigas y columnas) con un cuadro de datos. |

**STAAD vigente:** `entregables/001_EST_CROCHA_R1.2.std` (3 dic; Diego lo maneja como R1.2), sacado con `python3 herramientas/e2k_a_staad.py entregables/001_EST_CROCHA_R1.2_STAAD.e2k entregables/001_EST_CROCHA_R1.2.std --fuerzas herramientas/datos/story_forces_R1.2.json`: sin columnas en PB, concreto en 17 castillos de PB y 10 de PA, 2,331 nodos, 1,097 barras y 2,562 placas, 0 placas que STAAD marque como mal formadas (la corrida del 2 dic de la malla anterior marcaba 142). Peso propio 291.1 t; masa N+3.00 210.7 t y N+6.00 156.2 t. El viento, el sismo estático y la torsión accidental vienen de la corrida R1.2 de ETABS (con columnas y los 17 muros de concreto en PA, unos 2% más pesada). `001_EST_CROCHA_R1.3.std` es el anterior (con columnas y los 17 muros). Lo que no pasa: la envolvente de ETABS y el armado de las secciones de concreto.
