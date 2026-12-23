# -*- coding: utf-8 -*-
"""
Catálogo con EAN — Kbas Office
Sube el PDF del catálogo (Bags, Home, Resort…) tal cual sale de InDesign y el Excel (o varios) del ERP.
La herramienta busca cada referencia en el PDF y dibuja su código de barras EAN-13 al lado,
en vectorial, sin tocar nada más. Probado con la PDA Unitech (láser) de las ferias.
"""

import io
import os
import re

import pandas as pd
import streamlit as st
from pdfminer.high_level import extract_pages
from pdfminer.layout import LTTextContainer, LTTextLine
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas

MM = 72 / 25.4
PATRON_REF = re.compile(r"^[A-Z]{2}\d{5,}_\d{2,}$")      # KB1472717_30, VB…, VF…
COLUMNAS_EAN = ("Barcode", "EAN", "Código de barras", "Codigo de barras")

# ---------------- EAN-13 ----------------
_L = ["0001101", "0011001", "0010011", "0111101", "0100011",
      "0110001", "0101111", "0111011", "0110111", "0001011"]
_R = ["".join("1" if b == "0" else "0" for b in c) for c in _L]
_G = [c[::-1] for c in _R]
_PARIDAD = ["LLLLLL", "LLGLGG", "LLGGLG", "LLGGGL", "LGLLGG",
            "LGGLLG", "LGGGLL", "LGLGLG", "LGLGGL", "LGGLGL"]
_GUARDAS = set(range(0, 3)) | set(range(45, 50)) | set(range(92, 95))


def _control(doce):
    s = sum(int(d) * (3 if i % 2 else 1) for i, d in enumerate(doce))
    return str((10 - s % 10) % 10)


def limpiar_ean(v):
    """EAN-13 válido como texto, o None. Arregla el cero inicial que Excel se come."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    t = str(v).strip()
    try:
        t = str(int(float(t.replace(",", "."))))
    except ValueError:
        t = "".join(ch for ch in t if ch.isdigit())
    if len(t) == 12 and _control("0" + t[:11]) == t[-1]:
        t = "0" + t
    if len(t) == 13 and t.isdigit() and _control(t[:12]) == t[12]:
        return t
    return None


def modulos(ean):
    par = _PARIDAD[int(ean[0])]
    izq = "".join((_L if par[i] == "L" else _G)[int(d)] for i, d in enumerate(ean[1:7]))
    der = "".join(_R[int(d)] for d in ean[7:13])
    return "101" + izq + "01010" + der + "101"


def ancho_barras(modulo_mm):
    return 95 * modulo_mm * MM


def dibujar_ean(c, x0, arriba, ean, modulo_mm, alto_mm, fuente):
    """x0 = primera barra. El primer número queda un poco a su izquierda. arriba = borde superior (pt)."""
    m = modulo_mm * MM
    alto, guarda = alto_mm * MM, 1.2 * MM
    c.setFillColorRGB(0, 0, 0)
    for i, b in enumerate(modulos(ean)):
        if b == "1":
            h = alto + (guarda if i in _GUARDAS else 0)
            c.rect(x0 + i * m, arriba - h, m, h, stroke=0, fill=1)
    c.setFont("Helvetica", fuente)
    base = arriba - alto - fuente * 0.95
    posiciones = [-4.5] + [3 + 7 * i + 3.5 for i in range(6)] + [50 + 7 * i + 3.5 for i in range(6)]
    for d, px in zip(ean, posiciones):
        c.drawCentredString(x0 + px * m, base, d)


# ---------------- Lógica ----------------
def leer_eans(excels):
    eans, malos, recolocados = {}, [], []
    for f in excels:
        df = pd.read_excel(io.BytesIO(f.getvalue()))
        if "Ref." not in df.columns:
            raise ValueError(f"{f.name}: falta la columna 'Ref.'")
        col = next((c for c in COLUMNAS_EAN if c in df.columns), None)
        if col is None:
            raise ValueError(f"{f.name}: falta la columna 'Barcode' (el EAN)")
        for _, fila in df.iterrows():
            ref = str(fila["Ref."]).strip().upper()
            b = fila[col]
            e = limpiar_ean(b)
            if not e:
                # fila descuadrada (p. ej. composición larga con FORRO): busca el EAN en el resto de la fila
                candidatos = {limpiar_ean(v) for k, v in fila.items() if k not in ("Ref.", col)} - {None}
                if len(candidatos) == 1:
                    e = candidatos.pop()
                    recolocados.append(ref)
            if e:
                eans[ref] = e
            elif str(b).strip() not in ("", "nan", "None"):
                malos.append(f"{ref}: '{b}'")
    return eans, malos, recolocados


def poner_codigos(pdf_bytes, eans, modulo_mm, minimo_mm, alto_mm, margen_mm, separacion_mm, progreso=None):
    # el escritor es una copia del PDF original: así cada página pertenece al escritor (pypdf 7 lo exige)
    escritor = PdfWriter(clone_from=io.BytesIO(pdf_bytes))
    paginas = list(extract_pages(io.BytesIO(pdf_bytes)))
    puestos, sin_ean, sin_sitio, reducidos, a_la_izquierda = [], [], [], [], []

    for n, (lp, pp) in enumerate(zip(paginas, escritor.pages), 1):
        ancho_pag = float(pp.mediabox.width)
        alto_pag = float(pp.mediabox.height)
        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=(ancho_pag, alto_pag))
        dibujados = 0
        lineas = [l for caja in lp if isinstance(caja, LTTextContainer)
                  for l in caja if isinstance(l, LTTextLine) and l.get_text().strip()]
        # zonas ocupadas: todos los textos de la página + los códigos que vamos poniendo
        ocupado = [(l.x0, l.y0, l.x1, l.y1) for l in lineas]
        sep, borde, hueco = separacion_mm * MM, margen_mm * MM, 1.0 * MM
        tamanos = (modulo_mm, minimo_mm) if minimo_mm < modulo_mm else (modulo_mm,)

        def libre(r):
            return all(r[2] + hueco <= o[0] or r[0] >= o[2] + hueco or r[3] <= o[1] or r[1] >= o[3]
                       for o in ocupado)

        for linea in lineas:
            ref = linea.get_text().strip().upper()
            if not PATRON_REF.match(ref):
                continue
            ean = eans.get(ref)
            if not ean:
                sin_ean.append(f"{ref} (pág. {n})")
                continue
            colocado = False
            # orden: derecha (tamaño elegido), derecha (mínimo), izquierda (elegido), izquierda (mínimo)
            intentos = [(lado, mod, sep) for lado in ("der", "izq") for mod in tamanos]
            if sep > 1.5 * MM:   # último recurso: el tamaño mínimo un poco más pegado al texto
                intentos += [(lado, tamanos[-1], 1.5 * MM) for lado in ("der", "izq")]
            for lado, mod, sep_usada in intentos:
                if True:
                    w, digito = ancho_barras(mod), 1.6 * MM
                    alto_bloque = (alto_mm + 3.5) * MM
                    # el bloque de la ficha: la referencia y las líneas que tiene debajo (precio, medidas…)
                    # a la altura del código. El código va al lado de todo el bloque, no solo de la referencia:
                    # si la línea de medidas es más larga que la referencia, se pondría encima.
                    abajo = linea.y1 - alto_bloque
                    bloque = [l for l in lineas
                              if l.y1 > abajo and l.y0 < linea.y1
                              and l.x0 < linea.x1 + 3 * MM and l.x1 > linea.x0 - 3 * MM]
                    if lado == "der":
                        x0 = max(l.x1 for l in bloque) + sep_usada
                    else:
                        x0 = min(l.x0 for l in bloque) - sep_usada - w
                    caja_cod = (x0 - digito, abajo, x0 + w, linea.y1)
                    if caja_cod[0] < borde or caja_cod[2] > ancho_pag - borde:
                        continue
                    propias = {(l.x0, l.y0, l.x1, l.y1) for l in bloque}
                    otros = [o for o in ocupado if o not in propias]
                    guard = ocupado
                    ocupado = otros
                    ok = libre(caja_cod)
                    ocupado = guard
                    if not ok:
                        continue
                    dibujar_ean(c, x0, linea.y1, ean, mod, alto_mm, 5.5 if mod >= 0.2 else 5)
                    ocupado.append(caja_cod)
                    dibujados += 1
                    puestos.append(ref)
                    if lado == "izq":
                        a_la_izquierda.append(f"{ref} (pág. {n})")
                    if mod != modulo_mm or sep_usada != sep:
                        reducidos.append(f"{ref} (pág. {n})" + (" · muy justo, compruébalo con la PDA"
                                                               if sep_usada != sep else ""))
                    colocado = True
                    break
            if not colocado:
                sin_sitio.append(f"{ref} (pág. {n})")
        c.showPage()
        c.save()
        if dibujados:
            buf.seek(0)
            pp.merge_page(PdfReader(buf).pages[0])
        if progreso:
            progreso(n / len(paginas))

    salida = io.BytesIO()
    escritor.write(salida)
    salida.seek(0)
    return salida, puestos, sin_ean, sin_sitio, reducidos, a_la_izquierda


# ---------------- Pantalla ----------------
st.set_page_config(page_title="Catálogo con EAN · Kbas", page_icon="🏷️")
st.title("🏷️ Catálogo con EAN")
st.caption("Sube el PDF del catálogo tal cual y el Excel del ERP. Te devuelve el mismo PDF con el código "
           "de barras al lado de cada referencia, listo para leer con la PDA en la feria.")

pdf = st.file_uploader("1 · Catálogo en PDF", type=["pdf"])
excels = st.file_uploader("2 · Excel del ERP con la columna Barcode (puedes subir varios: uno por proveedor o toda la temporada)",
                          type=["xlsx", "xls"], accept_multiple_files=True)

with st.expander("⚙️ Tamaño y posición (lo probado con la Unitech ya viene puesto)"):
    c1, c2 = st.columns(2)
    modulo = c1.select_slider("Tamaño del código (grosor de barra)", [0.18, 0.20, 0.22, 0.26, 0.33], value=0.20,
                              help="0,20 mm = 60 % del estándar (~20 mm de ancho). La Unitech lee hasta 0,18; 0,16 ya no.")
    minimo = c2.select_slider("Si no cabe, reducir hasta", [0.18, 0.20], value=0.18)
    alto = c1.slider("Alto de las barras (mm)", 6.0, 12.0, 7.5, 0.5)
    margen = c2.slider("Margen de seguridad al borde de la hoja (mm)", 3.0, 15.0, 4.0, 0.5,
                       help="4 mm vale para imprenta. Para imprimir en la impresora de la oficina sin que corte, "
                            "imprime con «Ajustar al área imprimible» (queda al ~95 % y la Unitech lo sigue leyendo).")
    separacion = c1.slider("Separación con el texto de la referencia (mm)", 1.0, 5.0, 2.5, 0.5)

if not (pdf and excels):
    st.info("Sube el PDF del catálogo y el Excel del ERP para empezar.")
    st.stop()

if st.button("Poner códigos EAN", type="primary"):
    st.session_state.pop("ean_resultado", None)
    try:
        eans, malos, recolocados = leer_eans(excels)
    except Exception as e:
        st.error(f"No he podido leer el Excel: {e}")
        st.stop()
    barra = st.progress(0.0, text="Poniendo códigos…")
    try:
        salida, puestos, sin_ean, sin_sitio, reducidos, izq = poner_codigos(
            pdf.getvalue(), eans, modulo, minimo, alto, margen, separacion,
            progreso=lambda p: barra.progress(p, text=f"Poniendo códigos… {int(p * 100)}%"))
    except Exception as e:
        st.error(f"No he podido procesar el PDF: {e}")
        st.stop()
    barra.empty()
    # se guarda el resultado para que no se pierda cuando la página se recarga (p. ej. al descargar)
    st.session_state["ean_resultado"] = dict(
        salida=salida.getvalue() if hasattr(salida, "getvalue") else salida, puestos=puestos, sin_ean=sin_ean, sin_sitio=sin_sitio, reducidos=reducidos, izq=izq,
        malos=malos, recolocados=recolocados, minimo=minimo, nombre=f"{os.path.splitext(pdf.name)[0]}_EAN.pdf")

r = st.session_state.get("ean_resultado")
if r:
    if not r["puestos"] and not r["sin_ean"]:
        st.error("No he encontrado ninguna referencia en el PDF. ¿Las referencias están como texto "
                 "(se pueden seleccionar y copiar) o convertidas a contornos?")
        st.stop()
    st.success(f"{len(r['puestos'])} códigos puestos.")
    if r["sin_ean"]:
        st.warning(f"**{len(r['sin_ean'])} referencias sin EAN** (no están en los Excel subidos o el EAN está vacío): "
                   + ", ".join(r["sin_ean"]))
    if r["recolocados"]:
        with st.expander(f"{len(r['recolocados'])} filas descuadradas en el Excel: EAN encontrado en otra columna"):
            st.text("\n".join(r["recolocados"]))
    if r["malos"]:
        st.warning(f"**EAN incorrectos en el ERP** (dígito de control mal): " + ", ".join(r["malos"]))
    if r["sin_sitio"]:
        st.error(f"**Sin sitio para el código** (revisa la maqueta): " + ", ".join(r["sin_sitio"]))
    if r["izq"]:
        with st.expander(f"{len(r['izq'])} códigos puestos a la izquierda de la referencia (a la derecha no cabían)"):
            st.text("\n".join(r["izq"]))
    if r["reducidos"]:
        with st.expander(f"{len(r['reducidos'])} códigos reducidos a {r['minimo']} mm o más pegados al texto para que cupieran"):
            st.text("\n".join(r["reducidos"]))

    mb = len(r["salida"]) / 1_000_000
    args = dict(label=f"⬇ Descargar catálogo con EAN ({mb:.0f} MB)", data=r["salida"], file_name=r["nombre"],
                mime="application/pdf", type="primary")
    try:
        st.download_button(**args, on_click="ignore")   # descargar sin recargar la página
    except TypeError:
        st.download_button(**args)                       # Streamlit antiguo
    if mb > 40:
        st.caption(f"Es un PDF grande ({mb:.0f} MB): la descarga puede tardar un poco en empezar. Pulsa una sola vez y espera.")
    st.caption("Para imprenta, el PDF tal cual. En la impresora de la oficina, imprime con «Ajustar al área imprimible» "
               "para que no corte los bordes. Prueba siempre alguna página con la PDA antes de la tirada completa.")
