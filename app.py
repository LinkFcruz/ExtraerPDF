import io
import zipfile
import streamlit as st
import pdfplumber
import pandas as pd
import fitz  # PyMuPDF
from PIL import Image
import pytesseract

st.set_page_config(page_title="Extractor PDF + OCR", layout="centered")

st.title("Extractor de texto y tablas desde PDF (con OCR)")

st.markdown(
    """
👋 **¡Bienvenido!**

Esta app extrae:
- ✅ **Texto digital** (seleccionable) y **tablas digitales** desde PDF
- ✅ **Texto por OCR** si el PDF es un escaneo (imagen)

⚠️ **Tablas desde escaneos** (OCR) no siempre se reconstruyen bien. Aquí priorizamos texto OCR y tablas digitales.
"""
)

st.divider()

uploaded = st.file_uploader("📤 Sube tu PDF", type=["pdf"])

col1, col2, col3 = st.columns(3)
with col1:
    extract_text = st.checkbox("Extraer texto", value=True)
with col2:
    extract_tables = st.checkbox("Extraer tablas (solo digital)", value=True)
with col3:
    use_ocr = st.checkbox("Usar OCR (para escaneos)", value=True)

ocr_lang = st.selectbox("Idioma OCR", ["spa", "eng"], index=0, help="spa=español, eng=inglés")
max_pages = st.number_input("Máximo de páginas a procesar (0 = todas)", min_value=0, max_value=5000, value=0)

st.caption("Consejo: si es un PDF grande, prueba primero con 5–20 páginas para validar resultados.")

# ----------------------------
# Helpers
# ----------------------------
def safe_extract_text_plumber(page) -> str:
    try:
        return page.extract_text() or ""
    except Exception:
        return ""

def safe_extract_tables_plumber(page) -> list:
    try:
        tables = page.extract_tables() or []
        cleaned = []
        for tbl in tables:
            if not tbl:
                continue
            nonempty = sum(
                1 for row in tbl for cell in (row or [])
                if (cell or "").strip()
            )
            if nonempty > 0:
                cleaned.append(tbl)
        return cleaned
    except Exception:
        return []

def tables_to_dfs(tables):
    return [pd.DataFrame(t) for t in tables]

def make_xlsx_bytes(dfs_with_names):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for sheet, df in dfs_with_names:
            sheet = sheet[:31]
            df.to_excel(writer, index=False, header=False, sheet_name=sheet)
    return out.getvalue()

def ocr_page_with_pymupdf(doc: fitz.Document, page_index: int, dpi: int, lang: str) -> str:
    """
    Renderiza página con PyMuPDF -> PIL -> Tesseract OCR.
    """
    page = doc[page_index]
    pix = page.get_pixmap(dpi=dpi)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    text = pytesseract.image_to_string(img, lang=lang) or ""
    return text

def make_zip_bytes(text_bytes, xlsx_bytes, csv_files):
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        if text_bytes is not None:
            z.writestr("texto_extraido.txt", text_bytes)
        if xlsx_bytes is not None:
            z.writestr("tablas_extraidas.xlsx", xlsx_bytes)
        for fname, b in csv_files:
            z.writestr(fname, b)
    return zbuf.getvalue()

# ----------------------------
# Main
# ----------------------------
if uploaded and (extract_text or extract_tables):
    if st.button("🔎 Extraer"):
        pdf_bytes = uploaded.read()

        # Contenedores
        text_chunks = []
        all_tables_dfs = []  # (sheet_name, df)
        csv_files = []       # (filename, bytes)
        total_tables = 0

        with st.spinner("Procesando PDF..."):
            # Abrimos por ambos motores:
            # - pdfplumber: texto/tablas digitales
            # - pymupdf: OCR
            pdfp = pdfplumber.open(io.BytesIO(pdf_bytes))
            doc = fitz.open(stream=pdf_bytes, filetype="pdf")

            total_pages = len(doc)
            pages_to_process = total_pages if max_pages == 0 else min(int(max_pages), total_pages)

            overall_bar = st.progress(0)
            status = st.empty()

            # Parámetros OCR
            ocr_dpi = 200  # buen balance para OCR
            # Si quieres más rápido: 150; más exacto: 250-300

            for i in range(pages_to_process):
                pnum = i + 1
                status.write(f"Página {pnum}/{pages_to_process}...")
                overall_bar.progress(int((pnum / pages_to_process) * 100))

                plumber_page = pdfp.pages[i]

                # 1) Texto digital
                page_text = ""
                if extract_text:
                    page_text = safe_extract_text_plumber(plumber_page).strip()

                # 2) Si no hay texto digital y OCR activado => OCR
                if extract_text:
                    if (not page_text) and use_ocr:
                        # progreso "interno" por OCR
                        ocr_note = st.empty()
                        ocr_note.write("↪️ Ejecutando OCR en esta página...")
                        ocr_text = ocr_page_with_pymupdf(doc, i, dpi=ocr_dpi, lang=ocr_lang).strip()
                        ocr_note.empty()

                        if ocr_text:
                            text_chunks.append(f"\n\n--- Página {pnum} (OCR) ---\n\n{ocr_text}")
                    else:
                        if page_text:
                            text_chunks.append(f"\n\n--- Página {pnum} ---\n\n{page_text}")

                # 3) Tablas digitales (pdfplumber)
                if extract_tables:
                    tables = safe_extract_tables_plumber(plumber_page)
                    dfs = tables_to_dfs(tables)

                    for j, df in enumerate(dfs, start=1):
                        total_tables += 1
                        name = f"P{pnum}_T{j}"
                        all_tables_dfs.append((name, df))

                        csv_buf = io.StringIO()
                        df.to_csv(csv_buf, index=False, header=False)
                        csv_files.append((f"tablas/{name}.csv", csv_buf.getvalue().encode("utf-8")))

            pdfp.close()
            doc.close()

            status.write("✅ Extracción finalizada")
            overall_bar.progress(100)

        # ----------------------------
        # Salidas / Descargas
        # ----------------------------
        text_bytes = None
        if extract_text:
            full_text = "".join(text_chunks).strip()
            text_bytes = (full_text if full_text else "").encode("utf-8")
            st.write(f"**Texto extraído (incluye OCR si aplicó):** {len(text_bytes)} bytes")
            st.download_button(
                "⬇️ Descargar texto (.txt)",
                data=text_bytes,
                file_name="texto_extraido.txt",
                mime="text/plain"
            )

        xlsx_bytes = None
        if extract_tables:
            st.write(f"**Tablas digitales detectadas:** {total_tables}")
            if total_tables > 0:
                xlsx_bytes = make_xlsx_bytes(all_tables_dfs)
                st.download_button(
                    "⬇️ Descargar tablas (.xlsx)",
                    data=xlsx_bytes,
                    file_name="tablas_extraidas.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

                st.subheader("Vista previa (primeras 3 tablas)")
                for (name, df) in all_tables_dfs[:3]:
                    st.write(f"**{name}**")
                    st.dataframe(df.head(15), use_container_width=True)
            else:
                st.warning("No se detectaron tablas digitales con el método actual.")

        zip_bytes = make_zip_bytes(
            text_bytes if extract_text else None,
            xlsx_bytes if (extract_tables and total_tables > 0) else None,
            csv_files if (extract_tables and total_tables > 0) else []
        )

        st.download_button(
            "📦 Descargar todo (.zip)",
            data=zip_bytes,
            file_name="extraccion_pdf.zip",
            mime="application/zip"
        )

st.divider()
st.caption(
    "ℹ️ Nota: OCR requiere Tesseract instalado (en Streamlit Cloud se instala con packages.txt). "
    "Las tablas OCR desde imágenes no siempre se reconstruyen bien."
)
