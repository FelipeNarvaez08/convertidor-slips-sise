import io
import os
import re
import unicodedata
import fitz  # PyMuPDF
import streamlit as st
from PIL import Image
from docx import Document
from docx.shared import Pt
from google import genai
from google.genai import types

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(page_title="Convertidor de Slips a SISE", layout="wide")
st.title("📄 Convertidor de Slips de Cotización a Texto Plano")
st.markdown(
    "Convierte slips en PDF (incluso de 30+ páginas o con tablas en imagen) "
    "a texto en **MAYÚSCULAS, sin tildes, sin Ñ y con tablas alineadas por espacios**."
)

# --- FUNCIONES DE LIMPIEZA Y EXPORTACIÓN ---
def limpiar_texto_sise(texto: str) -> str:
    """Garantiza mayúsculas, sin tildes, sin Ñ, viñetas en '-' y sin caracteres problemáticos."""
    # Reemplazar viñetas (• y similares) por guion '-'
    texto = re.sub(r"[•●▪▫◦‣*∙·]", "-", texto)

    # Reemplazar Ñ / ñ por N antes de normalizar
    texto = texto.replace("ñ", "n").replace("Ñ", "N")

    # Separar letras de sus tildes y eliminar marcas diacríticas
    nfkd = unicodedata.normalize("NFKD", texto)
    sin_tildes = "".join([c for c in nfkd if not unicodedata.combining(c)])

    # Convertir a mayúsculas
    texto_limpio = sin_tildes.upper()

    # Limpiar bordes de tablas si la IA llega a incluirlos
    texto_limpio = re.sub(r"[│┃┆┇┊┋┌┐└┘├┤┬┴┼═║╔╗╚╝╠╣╦╩╬]", " ", texto_limpio)

    # Limpiar espacios sobrantes al final de cada línea
    lineas = [linea.rstrip() for linea in texto_limpio.splitlines()]
    return "\n".join(lineas)

def eliminar_encabezados_repetidos(resultados_lotes: list[str], min_apariciones: int = 3) -> list[str]:
    """Elimina líneas cortas repetidas (logos/membretes) que aparecen en múltiples lotes."""
    contador_lineas = {}
    for lote in resultados_lotes:
        lineas_unicas_lote = set()
        for linea in lote.splitlines():
            limpia = re.sub(r"\s+", " ", linea.strip())
            # Evita borrar líneas largas de cláusulas o filas de tablas
            if 3 <= len(limpia) <= 65 and not re.search(r"\d{2,}", limpia):
                lineas_unicas_lote.add(limpia)
        for limpia in lineas_unicas_lote:
            contador_lineas[limpia] = contador_lineas.get(limpia, 0) + 1

    repetidas = {k for k, v in contador_lineas.items() if v >= min_apariciones}
    # Asegurar que el membrete/logo de Seguros del Estado siempre se filtre si se repite
    repetidas.add("SEGUROS DEL ESTADO")

    filtrados = []
    for lote in resultados_lotes:
        nuevas_lineas = []
        for linea in lote.splitlines():
            limpia = re.sub(r"\s+", " ", linea.strip())
            if limpia in repetidas:
                continue
            nuevas_lineas.append(linea)
        filtrados.append("\n".join(nuevas_lineas))
    return filtrados

def generar_docx(texto: str) -> io.BytesIO:
    """Genera un Word con fuente monoespaciada (Courier New) para no descuadrar tablas."""
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Courier New"
    style.font.size = Pt(8)  # Tamaño ideal para que quepan tablas anchas
    for linea in texto.splitlines():
        p = doc.add_paragraph(linea)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def pdf_a_imagenes(pdf_bytes: bytes, dpi: int = 150) -> list[Image.Image]:
    """Convierte cada página del PDF en imagen usando PyMuPDF."""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    imagenes = []
    zoom = dpi / 72
    matriz = fitz.Matrix(zoom, zoom)
    for pagina in doc:
        pix = pagina.get_pixmap(matrix=matriz, alpha=False)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        imagenes.append(img)
    doc.close()
    return imagenes

def procesar_lote_gemini(client, imagenes: list[Image.Image], max_ancho: int) -> str:
    """Envía un lote de páginas a Gemini para extraer texto y tablas alineadas."""
    prompt = f"""
Eres un experto en suscripción y emisión de pólizas de seguros en Colombia.
Extrae TODO el contenido visible de estas imágenes (correspondientes a páginas de un slip de cotización) en orden exacto de lectura.

REGLAS ESTRICTAS DE FORMATO:
1. TEXTO: Todo debe estar en MAYÚSCULAS, sin tildes (A, E, I, O, U) y reemplazando la Ñ por N.
2. SIN RESÚMENES: Transcribe absolutamente todo el texto, cláusulas, coberturas, deducibles, sublímites, notas y exclusiones. No omitas nada.
3. TABLAS (MUY IMPORTANTE): Si encuentras tablas (ya sea en texto o en imagen), consérvalas como texto plano alineado con ESPACIOS en fuente monoespaciada.
   - NO uses líneas verticales (|), NO uses guiones para bordes horizontales (---), NO uses formato Markdown.
   - Alinea cada columna con espacios en blanco para que mantenga la forma visual de tabla.
4. ANCHO MÁXIMO: Intenta mantener las líneas y tablas ajustadas a un ancho aproximado de {max_ancho} caracteres por línea para evitar que se desborden al pegarlas en el sistema de emisión.
5. NO agregues comentarios tuyos, saludos, ni explicaciones. Entrega únicamente el texto extraído.
6. OMITE MEMBRETES/LOGOS: No transcribas logos, marcas de agua ni encabezados repetidos como "SEGUROS DEL ESTADO" (ni pies de página repetitivos de numeración de hoja si no aportan al clausulado).
"""
    contenido = [prompt] + imagenes
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=contenido,
        config=types.GenerateContentConfig(temperature=0.0),
    )
    return response.text or ""
    
# --- BARRA LATERAL (CONFIGURACIÓN) ---
with st.sidebar:
    st.header("⚙️ Configuración")
    # Prioridad: 1) Streamlit secrets, 2) Variable de entorno del sistema
    api_key = (
        st.secrets.get("GEMINI_API_KEY", "")
        if hasattr(st, "secrets")
        else ""
    ) or os.getenv("GEMINI_API_KEY", "")

    if not api_key:
        st.error("No se encontró GEMINI_API_KEY en .streamlit/secrets.toml ni en el entorno.")
        st.stop()

    lote_paginas = st.slider(
        "Páginas por lote",
        min_value=1,
        max_value=5,
        value=2,
        help="2 o 3 páginas por lote es ideal para no perder calidad en tablas largas.",
    )
    max_ancho = st.number_input(
        "Ancho máx. de caracteres por línea",
        min_value=60,
        max_value=180,
        value=100,
        step=5,
    )
    dpi = st.select_slider(
        "Calidad de lectura (DPI)",
        options=[120, 150, 200],
        value=150,
        help="150 DPI es el punto óptimo entre velocidad y nitidez para tablas en imagen.",
    )

# --- INTERFAZ PRINCIPAL ---
archivo_pdf = st.file_uploader("Sube el slip de cotización (PDF)", type=["pdf"])

if archivo_pdf is not None:
    if st.button("🚀 Procesar Slip", type="primary"):
        if not api_key:
            st.error("Por favor ingresa tu API Key de Gemini en la barra lateral.")
            st.stop()

        client = genai.Client(api_key=api_key)
        pdf_bytes = archivo_pdf.read()

        with st.spinner("Convirtiendo páginas del PDF a imagen..."):
            imagenes = pdf_a_imagenes(pdf_bytes, dpi=dpi)

        total_paginas = len(imagenes)
        st.info(f"Se detectaron **{total_paginas} páginas**. Procesando en lotes de {lote_paginas}...")

        barra = st.progress(0)
        estado = st.empty()
        resultados = []

        for i in range(0, total_paginas, lote_paginas):
            lote = imagenes[i : i + lote_paginas]
            fin = min(i + lote_paginas, total_paginas)
            estado.text(f"Leyendo páginas {i + 1} a {fin} de {total_paginas}...")

            try:
                texto_lote = procesar_lote_gemini(client, lote, max_ancho=max_ancho)
                resultados.append(limpiar_texto_sise(texto_lote))
            except Exception as e:
                resultados.append(f"\n[ERROR EN PAGINAS {i+1}-{fin}: {str(e)}]\n")

            barra.progress(fin / total_paginas)

        estado.text("✅ ¡Procesamiento completado!")
        resultados_filtrados = eliminar_encabezados_repetidos(resultados, min_apariciones=3)
        texto_final = "\n\n".join(resultados_filtrados)
        st.session_state["texto_final"] = texto_final
        st.session_state["nombre_archivo"] = archivo_pdf.name.rsplit(".", 1)[0]


# --- MOSTRAR RESULTADO Y DESCARGAS ---
if "texto_final" in st.session_state:
    texto_final = st.session_state["texto_final"]
    nombre_base = st.session_state.get("nombre_archivo", "slip_procesado")

    st.divider()
    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            label="📥 Descargar en .TXT (Listo para SISE)",
            data=texto_final.encode("utf-8"),
            file_name=f"{nombre_base}_aclaraciones.txt",
            mime="text/plain",
            use_container_width=True,
        )
    with col2:
        docx_bytes = generar_docx(texto_final)
        st.download_button(
            label="📄 Descargar en Word (.DOCX en Courier New)",
            data=docx_bytes,
            file_name=f"{nombre_base}_aclaraciones.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )

    st.subheader("Vista previa (puedes copiar desde el ícono de la esquina)")
    # st.code usa fuente monoespaciada y trae botón nativo de "Copiar"
    st.code(texto_final, language=None)
