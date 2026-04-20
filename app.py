import io
import base64
import requests
import streamlit as st
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import column_index_from_string
from openpyxl.utils.units import pixels_to_EMU
from PIL import Image

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
LOGO_PATH = "logo.jpg"

# ── Página ─────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Tribuna Alta — Automatización Pedidos",
    page_icon="👑",
    layout="centered",
)

# ── CSS personalizado ──────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700;900&display=swap');

html, body, [class*="css"] {
    font-family: 'Inter', sans-serif;
}

/* Fondo oscuro */
.stApp {
    background-color: #0d1a0c;
}

/* Sidebar */
section[data-testid="stSidebar"] {
    background-color: #111f10;
    border-right: 1px solid #2a3d29;
}
section[data-testid="stSidebar"] * {
    color: #d4d4d4 !important;
}
section[data-testid="stSidebar"] .stSlider label,
section[data-testid="stSidebar"] .stNumberInput label {
    color: #e8c43a !important;
    font-weight: 600;
}

/* Header de la app */
.ta-header {
    display: flex;
    align-items: center;
    gap: 20px;
    padding: 24px 0 8px 0;
    border-bottom: 2px solid #e8c43a;
    margin-bottom: 28px;
}
.ta-logo {
    width: 72px;
    height: 72px;
    border-radius: 14px;
    object-fit: cover;
    border: 2px solid #4f9447;
}
.ta-title {
    color: #f0f0f0;
    font-size: 28px;
    font-weight: 900;
    line-height: 1.1;
    letter-spacing: -0.5px;
}
.ta-subtitle {
    color: #e8c43a;
    font-size: 13px;
    font-weight: 600;
    letter-spacing: 2px;
    text-transform: uppercase;
    margin-top: 4px;
}
.ta-desc {
    color: #8aad87;
    font-size: 14px;
    margin-top: 2px;
}

/* Uploader */
[data-testid="stFileUploader"] {
    background-color: #111f10;
    border: 2px dashed #4f9447;
    border-radius: 12px;
    padding: 8px;
}
[data-testid="stFileUploader"]:hover {
    border-color: #e8c43a;
}
[data-testid="stFileUploader"] label {
    color: #d4d4d4 !important;
}

/* Info/success/error boxes */
[data-testid="stAlert"] {
    border-radius: 10px;
    border: none;
}

/* Botón primario */
.stButton > button[kind="primary"],
[data-testid="stBaseButton-primary"] {
    background: linear-gradient(135deg, #4f9447, #3a7034) !important;
    color: #fff !important;
    font-weight: 700 !important;
    font-size: 15px !important;
    border: none !important;
    border-radius: 10px !important;
    padding: 12px 24px !important;
    transition: all 0.2s !important;
    letter-spacing: 0.3px !important;
}
.stButton > button[kind="primary"]:hover,
[data-testid="stBaseButton-primary"]:hover {
    background: linear-gradient(135deg, #e8c43a, #c9a820) !important;
    color: #0d1a0c !important;
    transform: translateY(-1px) !important;
    box-shadow: 0 6px 20px rgba(232,196,58,0.3) !important;
}

/* Barra de progreso */
[data-testid="stProgressBar"] > div > div {
    background: linear-gradient(90deg, #4f9447, #e8c43a) !important;
    border-radius: 99px !important;
}
[data-testid="stProgressBar"] {
    background-color: #1e2f1d !important;
    border-radius: 99px !important;
}

/* Métricas */
[data-testid="stMetric"] {
    background-color: #111f10;
    border: 1px solid #2a3d29;
    border-radius: 12px;
    padding: 16px 20px;
}
[data-testid="stMetricLabel"] {
    color: #8aad87 !important;
    font-size: 13px !important;
}
[data-testid="stMetricValue"] {
    color: #e8c43a !important;
    font-size: 32px !important;
    font-weight: 900 !important;
}

/* Log container */
.log-box {
    background-color: #0a120a;
    border: 1px solid #2a3d29;
    border-radius: 10px;
    padding: 14px 18px;
    font-family: 'Courier New', monospace;
    font-size: 13px;
    color: #8aad87;
    max-height: 260px;
    overflow-y: auto;
    line-height: 1.8;
}

/* Slider */
.stSlider > div > div > div > div {
    background-color: #4f9447 !important;
}

/* Texto general */
p, label, .stMarkdown {
    color: #d4d4d4;
}

/* Divider */
hr {
    border-color: #2a3d29;
}

/* Footer */
.ta-footer {
    text-align: center;
    color: #3a5438;
    font-size: 12px;
    margin-top: 40px;
    padding-top: 16px;
    border-top: 1px solid #1e2f1d;
}
</style>
""", unsafe_allow_html=True)


# ── Logo en base64 ─────────────────────────────────────────────────────
def logo_base64(path):
    try:
        with open(path, "rb") as f:
            return base64.b64encode(f.read()).decode()
    except Exception:
        return None

logo_b64 = logo_base64(LOGO_PATH)

# ── Header ─────────────────────────────────────────────────────────────
logo_tag = f'<img src="data:image/jpeg;base64,{logo_b64}" class="ta-logo">' if logo_b64 else "👑"
st.markdown(f"""
<div class="ta-header">
    {logo_tag}
    <div>
        <div class="ta-title">Tribuna Alta</div>
        <div class="ta-subtitle">Automatización de Pedidos</div>
        <div class="ta-desc">Inserta imágenes desde Yupoo directamente en tu Excel</div>
    </div>
</div>
""", unsafe_allow_html=True)


# ── Sidebar ────────────────────────────────────────────────────────────
with st.sidebar:
    if logo_b64:
        st.markdown(f"""
        <div style="text-align:center; padding: 16px 0 8px 0;">
            <img src="data:image/jpeg;base64,{logo_b64}"
                 style="width:80px; border-radius:12px; border:2px solid #4f9447;">
        </div>""", unsafe_allow_html=True)

    st.markdown("### ⚙️ Configuración")
    celda_px = st.slider("Tamaño máximo de imagen (px)", 60, 300, 120, 10)
    fila_inicio = st.number_input("Primera fila de datos", min_value=2, max_value=10, value=2, step=1)
    st.markdown("---")
    st.markdown("""
    <div style="font-size:12px; color:#3a5438; line-height:1.8;">
        📌 El archivo debe tener columnas con encabezado <b style="color:#8aad87">LINK</b>
        y <b style="color:#8aad87">PICTURE</b>.<br><br>
        🔗 Compatible con <b style="color:#8aad87">Yupoo</b>, y la mayoría de tiendas online.
    </div>
    """, unsafe_allow_html=True)


# ── Funciones core ─────────────────────────────────────────────────────
def detectar_columnas(ws):
    col_links = col_imagenes = None
    for cell in ws[1]:
        if cell.value and str(cell.value).strip().upper() == "LINK":
            col_links = cell.column_letter
        if cell.value and str(cell.value).strip().upper() == "PICTURE":
            col_imagenes = cell.column_letter
    return col_links, col_imagenes

def descargar_imagen(src, referer=None):
    headers = {"User-Agent": UA}
    if referer:
        headers["Referer"] = referer
    try:
        r = requests.get(src, headers=headers, timeout=10)
        if r.status_code == 200 and "image" in r.headers.get("Content-Type", ""):
            return r.content
    except Exception:
        pass
    return None

def obtener_imagen(url_pagina):
    try:
        r = requests.get(url_pagina, headers={"User-Agent": UA}, timeout=10)
        soup = BeautifulSoup(r.text, "html.parser")

        # 1. Yupoo: imagen directa con Referer obligatorio
        if "yupoo.com" in url_pagina:
            for img in soup.find_all("img"):
                src = img.get("src", "")
                if "photo.yupoo.com" in src:
                    return descargar_imagen(src, referer=url_pagina)

        # 2. Open Graph image (funciona en la mayoría de e-commerce)
        og = soup.find("meta", property="og:image") or soup.find("meta", attrs={"name": "og:image"})
        if og and og.get("content"):
            data = descargar_imagen(og["content"], referer=url_pagina)
            if data:
                return data

        # 3. Twitter Card image
        tw = soup.find("meta", attrs={"name": "twitter:image"}) or soup.find("meta", property="twitter:image")
        if tw and tw.get("content"):
            data = descargar_imagen(tw["content"], referer=url_pagina)
            if data:
                return data

        # 4. Imagen más grande de la página (por tamaño de descarga)
        from urllib.parse import urljoin
        candidatos = []
        for img in soup.find_all("img"):
            src = img.get("src") or img.get("data-src") or img.get("data-lazy-src", "")
            if not src or src.startswith("data:"):
                continue
            if not src.startswith("http"):
                src = urljoin(url_pagina, src)
            candidatos.append(src)

        mejor, mejor_tamano = None, 0
        for src in candidatos[:10]:
            data = descargar_imagen(src, referer=url_pagina)
            if data and len(data) > mejor_tamano:
                mejor_tamano = len(data)
                mejor = data
        return mejor

    except Exception:
        return None

def insertar_imagen_centrada(ws, imagen_bytes, fila, col_letter, max_px):
    img = Image.open(io.BytesIO(imagen_bytes))
    img.thumbnail((max_px, max_px), Image.LANCZOS)
    actual_w, actual_h = img.size
    cell_w, cell_h = actual_w * 1.1, actual_h * 1.1
    out = io.BytesIO()
    img.save(out, format="PNG")
    out.seek(0)
    xl_img = XLImage(out)
    offset_x = int(pixels_to_EMU((cell_w - actual_w) / 2))
    offset_y = int(pixels_to_EMU((cell_h - actual_h) / 2))
    col_idx = column_index_from_string(col_letter) - 1
    marker = AnchorMarker(col=col_idx, colOff=offset_x, row=fila - 1, rowOff=offset_y)
    size = XDRPositiveSize2D(pixels_to_EMU(actual_w), pixels_to_EMU(actual_h))
    xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
    ws.add_image(xl_img)
    return cell_h


# ── Uploader ───────────────────────────────────────────────────────────
archivo = st.file_uploader("📂 Sube tu archivo Excel de pedidos", type=["xlsx"])

if archivo:
    wb = load_workbook(io.BytesIO(archivo.read()))
    ws = wb.active
    col_links, col_imagenes = detectar_columnas(ws)

    if not col_links or not col_imagenes:
        st.error("❌ No se encontraron columnas **LINK** y/o **PICTURE**. Verifica los encabezados del archivo.")
    else:
        st.success(f"✅ **{archivo.name}** cargado — LINK en columna **{col_links}** · PICTURE en columna **{col_imagenes}**")

        filas = []
        fila = int(fila_inicio)
        while ws[f"{col_links}{fila}"].value is not None:
            filas.append(fila)
            fila += 1

        st.markdown(f"""
        <div style="background:#111f10; border:1px solid #2a3d29; border-radius:10px;
                    padding:14px 20px; margin:12px 0; color:#8aad87; font-size:14px;">
            📋 Se encontraron <b style="color:#e8c43a; font-size:18px;">{len(filas)}</b> pedidos listos para procesar.
        </div>
        """, unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        if st.button("▶ Procesar imágenes", type="primary", use_container_width=True):
            barra = st.progress(0, text="Iniciando proceso...")
            log_placeholder = st.empty()
            ws.column_dimensions[col_imagenes].width = (celda_px * 1.1 - 5) / 7

            ok, fail = 0, 0
            mensajes = []

            for i, fila in enumerate(filas):
                url = str(ws[f"{col_links}{fila}"].value).strip()
                pct = (i + 1) / len(filas)
                barra.progress(pct, text=f"Procesando fila {fila} — {i+1} de {len(filas)}...")

                img_bytes = obtener_imagen(url)
                if img_bytes:
                    cell_h = insertar_imagen_centrada(ws, img_bytes, fila, col_imagenes, celda_px)
                    ws.row_dimensions[fila].height = cell_h * 0.75
                    mensajes.append(f"✅ Fila {fila}: imagen insertada")
                    ok += 1
                else:
                    mensajes.append(f"❌ Fila {fila}: sin imagen (link inválido o eliminado)")
                    fail += 1

                log_html = "<br>".join(mensajes[-20:])
                log_placeholder.markdown(
                    f'<div class="log-box">{log_html}</div>',
                    unsafe_allow_html=True
                )

            barra.progress(1.0, text="✅ ¡Proceso completado!")
            st.markdown("<br>", unsafe_allow_html=True)

            col1, col2 = st.columns(2)
            col1.metric("✅ Insertadas", ok)
            col2.metric("❌ Fallos", fail)

            st.markdown("<br>", unsafe_allow_html=True)

            output = io.BytesIO()
            wb.save(output)
            output.seek(0)
            nombre_salida = archivo.name.replace(".xlsx", "_con_imagenes.xlsx")

            st.download_button(
                label="⬇️  Descargar Excel con imágenes",
                data=output,
                file_name=nombre_salida,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

# ── Footer ─────────────────────────────────────────────────────────────
st.markdown("""
<div class="ta-footer">
    Tribuna Alta © 2026 · Herramienta interna de automatización
</div>
""", unsafe_allow_html=True)
