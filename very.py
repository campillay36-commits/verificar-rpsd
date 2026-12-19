import io
import os
import re
import shutil
import zipfile
import pandas as pd
import streamlit as st
from pypdf import PdfReader
import openpyxl
from openpyxl.styles import PatternFill, Font

try:
    import pymupdf
    import pytesseract
    from PIL import Image

    if os.name == "nt":
        pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
    else:
        ruta_tess = shutil.which("tesseract")
        if ruta_tess:
            pytesseract.pytesseract.tesseract_cmd = ruta_tess

    OCR_DISPONIBLE = shutil.which("tesseract") is not None or os.name == "nt"
except Exception:
    OCR_DISPONIBLE = False


def leer_pagina_con_ocr(pdf_bytes, num_pagina):
    if not OCR_DISPONIBLE:
        return ""
    try:
        doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
        pix = doc[num_pagina].get_pixmap(dpi=250, colorspace=pymupdf.csGRAY)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        texto = pytesseract.image_to_string(img, lang="eng", config="--psm 3")
        doc.close()
        return texto
    except Exception:
        return ""


def limpiar_nombre(raw):
    nom = re.sub(r"^(?:DON\s+|DOÑA\s+|DONA\s+|D\.\s+|DÑA\.\s+)", "", raw.strip(), flags=re.IGNORECASE)
    nom = re.sub(r"[^A-ZÁÉÍÓÚÜÑ\s]", " ", nom.upper())
    return re.sub(r"\s+", " ", nom).strip()


def extraer_datos_h2(txt):
    op = "NO DETECTADO"
    m_k = re.search(r"(?:KATHY/GSI\s+CHILE|Código\s*:)\s*(\d{6,9})", txt, re.IGNORECASE)
    if m_k:
        op = m_k.group(1).strip()
    else:
        for n in re.findall(r"\b\d{7,8}\b", txt):
            if n not in ("15446843", "79678590", "12345746"):
                op = n
                break

    nom = "NO DETECTADO"
    patron_a = (
        r"(?:según\s+se\s+acreditará,?|en\s+representación|en\s+nombre|por\s+una\s+parte,?\s+y)\s+(?:de\s+)?"
        r"(?:DON\s+|DOÑA\s+|DONA\s+|D\.\s+|DÑA\.\s+)?"
        r"([A-ZÁÉÍÓÚÜÑ\s\.]{5,65}?)"
        r"(?:,|\s+Chilen[ao]|\s+nacionalidad|\s+Solter[ao]|\s+Casad[ao]|\s+Divorciad[ao]|\s+Viud[ao]|\s+Separad[ao]|\s+DEPENDIENTE|\s+Cédula|\s+RUN|\s+RUT)"
    )
    for pos in re.findall(patron_a, txt, re.IGNORECASE):
        limpio = limpiar_nombre(pos)
        if len(limpio) > 5 and not any(x in limpio for x in ("MITSUI", "PRENDA", "ABARCA", "OKAMOTO", "HORMAZABAL", "LIMITADA")):
            nom = limpio
            break

    if nom == "NO DETECTADO":
        patron_b = (
            r"(?:DON\s+|DOÑA\s+|DONA\s+|y\s+)"
            r"([A-ZÁÉÍÓÚÜÑ\s]{6,60}?)"
            r"(?:,\s*(?:Chilen[ao]|Solter[ao]|Casad[ao]|Divorciad[ao]|Viud[ao]|nacionalidad|Cédula|RUN|RUT))"
        )
        for pos in re.findall(patron_b, txt, re.IGNORECASE):
            limpio = limpiar_nombre(pos)
            if len(limpio) > 5 and not any(x in limpio for x in ("MITSUI", "PRENDA", "ABARCA", "OKAMOTO", "HORMAZABAL", "LIMITADA")):
                nom = limpio
                break

    return op, nom


st.set_page_config(page_title="Auditoría de Contratos", page_icon="🔍", layout="wide")

st.title("🔍 Auditoría Interna de Contratos (H1 vs H2)")
st.write("Sube los contratos PDF (sueltos o dentro de un archivo .ZIP) para validar Repertorio, Operación y Nombre.")

archivos_subidos = st.file_uploader(
    "Seleccionar PDFs o un archivo .ZIP",
    type=["pdf", "zip"],
    accept_multiple_files=True,
)

if st.button("🚀 INICIAR AUDITORÍA", type="primary", use_container_width=True):
    if not archivos_subidos:
        st.warning("⚠️ Sube al menos un archivo PDF o un archivo ZIP.")
        st.stop()

    lista_pdfs = []
    for item in archivos_subidos:
        if item.name.lower().endswith(".pdf"):
            lista_pdfs.append((item.name, item.read()))
        elif item.name.lower().endswith(".zip"):
            with zipfile.ZipFile(item, "r") as zf:
                for nombre_interno in zf.namelist():
                    if nombre_interno.lower().endswith(".pdf") and not nombre_interno.startswith("__MACOSX"):
                        nombre_base = os.path.basename(nombre_interno)
                        if nombre_base:
                            lista_pdfs.append((nombre_base, zf.read(nombre_interno)))

    if not lista_pdfs:
        st.warning("⚠️ No se encontraron archivos PDF válidos.")
        st.stop()

    filas_reporte = []
    conteo_bien = 0
    conteo_mal = 0

    barra = st.progress(0, text="Analizando contratos...")
    total = len(lista_pdfs)

    for idx, (archivo, pdf_bytes) in enumerate(lista_pdfs):
        barra.progress((idx + 1) / total, text=f"Revisando ({idx + 1}/{total}): {archivo}")

        patron_nombre = re.search(r"\d+-\d+", archivo)
        rep_archivo = patron_nombre.group().strip() if patron_nombre else None

        if not rep_archivo:
            filas_reporte.append([archivo, "N/A", "N/A", "N/A", "N/A", "N/A", "MAL", "Nombre sin repertorio válido."])
            conteo_mal += 1
            continue

        try:
            reader = PdfReader(io.BytesIO(pdf_bytes))
            if len(reader.pages) < 2:
                filas_reporte.append([archivo, "N/A", "N/A", "N/A", "N/A", "N/A", "MAL", "Menos de 2 páginas."])
                conteo_mal += 1
                continue

            t1_raw = reader.pages[0].extract_text() or ""
            t2_raw = reader.pages[1].extract_text() or ""

            if len(t2_raw.strip()) < 80 and OCR_DISPONIBLE:
                t2_raw = leer_pagina_con_ocr(pdf_bytes, 1)

            t1 = re.sub(r"\s+", " ", t1_raw).strip()
            t2 = re.sub(r"\s+", " ", t2_raw).strip()

            # Hoja 1
            m_rep = re.search(r"REPERTORIO\s*N[°ºo]?\s*:\s*(\d+-\d+)", t1, re.IGNORECASE)
            rep_h1 = m_rep.group(1).strip() if m_rep else "NO DETECTADO"

            op_h1 = "NO DETECTADO"
            m_ot = re.search(r"OT\s*N[°ºo]?\s*(\d+)", t1, re.IGNORECASE)
            if m_ot:
                ot_num = m_ot.group(1)
                m_op = re.search(ot_num + r"\s*(\d+)", t1)
                if m_op:
                    op_h1 = m_op.group(1).strip()
                else:
                    for n in re.findall(r"\b\d{7,8}\b", t1):
                        if n != ot_num:
                            op_h1 = n
                            break

            nom_h1 = "NO DETECTADO"
            m_nom1 = re.search(
                r"CONTRATO\s+PRIVADO\s+DE\s+PRENDA.*?\s+([A-ZÁÉÍÓÚÑ\s]+?)\s+(?:A\s+MITSUI|MITSUI)",
                t1,
                re.IGNORECASE,
            )
            if not m_nom1:
                m_nom1 = re.search(
                    r"LEY\s+20\.190\s+([A-ZÁÉÍÓÚÑ\s]+?)\s+(?:A\s+MITSUI|MITSUI)",
                    t1,
                    re.IGNORECASE,
                )
            if m_nom1:
                nom_h1 = limpiar_nombre(m_nom1.group(1))

            # Hoja 2
            op_h2, nom_h2 = extraer_datos_h2(t2)

            if (op_h2 == "NO DETECTADO" or nom_h2 == "NO DETECTADO") and OCR_DISPONIBLE:
                t_ocr = re.sub(r"\s+", " ", leer_pagina_con_ocr(pdf_bytes, 1)).strip()
                op_ocr, nom_ocr = extraer_datos_h2(t_ocr)
                if op_h2 == "NO DETECTADO":
                    op_h2 = op_ocr
                if nom_h2 == "NO DETECTADO":
                    nom_h2 = nom_ocr

            # Validaciones
            errores = []
            if rep_h1 == "NO DETECTADO":
                errores.append("Falta Repertorio Interno")
            elif rep_archivo != rep_h1:
                errores.append("Repertorio no coincide con archivo físico")

            if op_h1 == "NO DETECTADO" or op_h2 == "NO DETECTADO":
                errores.append("Falta código de Operación")
            elif op_h1 != op_h2:
                errores.append("Operación no coincide")

            if nom_h1 == "NO DETECTADO" or nom_h2 == "NO DETECTADO":
                errores.append("Falta extraer Nombre")
            else:
                n1 = re.sub(r"[^A-ZÁÉÍÓÚÜÑ]", "", nom_h1)
                n2 = re.sub(r"[^A-ZÁÉÍÓÚÜÑ]", "", nom_h2)
                if n1 not in n2 and n2 not in n1:
                    errores.append("Nombre no coincide")

            estado = "MAL" if errores else "BIEN"
            detalle = " | ".join(errores) if errores else "COINCIDE"
            filas_reporte.append([archivo, rep_h1, op_h1, op_h2, nom_h1, nom_h2, estado, detalle])

            if errores:
                conteo_mal += 1
            else:
                conteo_bien += 1

        except Exception as ex:
            filas_reporte.append([archivo, "Error", "Error", "Error", "Error", "Error", "MAL", f"Error: {ex}"])
            conteo_mal += 1

    barra.empty()

    col1, col2 = st.columns(2)
    col1.success(f"✅ BIEN: **{conteo_bien}**")
    col2.error(f"❌ MAL: **{conteo_mal}**")

    columnas = [
        "Archivo PDF",
        "Repertorio Interno H1",
        "Operación H1",
        "Operación H2",
        "Nombre H1",
        "Nombre H2",
        "Estado",
        "Detalle del Error",
    ]
    df = pd.DataFrame(filas_reporte, columns=columnas)
    st.dataframe(df, use_container_width=True)

    # Generar Excel con colores
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Auditoría"

    verde = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
    rojo = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
    azul = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    ws.append(columnas)
    for cell in ws[1]:
        cell.fill = azul
        cell.font = Font(bold=True)

    for fila in filas_reporte:
        ws.append(fila)
        relleno = verde if fila[6] == "BIEN" else rojo
        for cell in ws[ws.max_row]:
            cell.fill = relleno

    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = max_len + 4

    excel_buffer = io.BytesIO()
    wb.save(excel_buffer)

    st.download_button(
        label="⬇️ DESCARGAR REPORTE_REVISION_CONTRATOS.xlsx",
        data=excel_buffer.getvalue(),
        file_name="REPORTE_REVISION_CONTRATOS.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
