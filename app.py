import io
from typing import List, Optional

import streamlit as st
import pandas as pd
import pdfplumber


st.set_page_config(page_title="ITA → Excel", page_icon="📄", layout="wide")


def clean_cell(x: Optional[str]) -> str:
    if x is None:
        return ""
    return " ".join(str(x).replace("\n", " ").split())


def extract_ita_datos_trabajador(pdf_bytes: bytes) -> pd.DataFrame:
    """
    Extrae únicamente la tabla 'DATOS DE TRABAJADOR' del ITA,
    respetando el orden original de columnas y filas.
    """
    all_rows: List[List[str]] = []
    header: Optional[List[str]] = None

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            if not tables:
                continue

            for table in tables:
                if not table:
                    continue

                # Buscamos la fila de cabecera (APELLIDOS Y NOMBRE ...)
                header_idx = None
                for idx, row in enumerate(table):
                    if not row:
                        continue
                    first_cell = clean_cell(row[0])
                    if first_cell.upper().startswith("APELLIDOS Y NOMBRE"):
                        header_idx = idx
                        header = [clean_cell(c) for c in row]
                        break

                if header_idx is None:
                    continue  # tabla no deseada

                # Filas de datos: desde la fila siguiente a la cabecera
                for row in table[header_idx + 1:]:
                    first_cell = clean_cell(row[0]) if row and row[0] else ""
                    if first_cell.startswith("*-") or "R - Relevo" in first_cell:
                        break

                    row_clean = [clean_cell(c) for c in row]

                    # Ajustar longitud exactamente a la cabecera
                    if header is not None:
                        if len(row_clean) < len(header):
                            row_clean += [""] * (len(header) - len(row_clean))
                        elif len(row_clean) > len(header):
                            row_clean = row_clean[:len(header)]

                    # Ignorar filas totalmente vacías
                    if any(cell != "" for cell in row_clean):
                        all_rows.append(row_clean)

    if not header or not all_rows:
        raise ValueError("No se pudo localizar la tabla de 'DATOS DE TRABAJADOR' en el PDF.")

    df = pd.DataFrame(all_rows, columns=header)

    # Orden oficial de columnas del ITA
    column_order = [
        "APELLIDOS Y NOMBRE",
        "NAF",
        "IPF",
        "F.ALTA",
        "GC/M",
        "TC",
        "CTP",
        "CATEG.",
        "RLCE",
        "R*",
        "CE*",
        "P.IT*",
        "P.IMS*",
        "P.T*",
        "O*",
        "COE*",
        "T.P*",
        "F/C.",
        "COL*",
        "C/M*",
        "%",
        "F.DESDE",
        "F.HASTA",
        "CLV",
    ]

    cols_present = [c for c in column_order if c in df.columns]
    df = df[cols_present]

    # 🔧 Ajustar IPF → tomar siempre los últimos 9 caracteres
    if "IPF" in df.columns:
        df["IPF"] = df["IPF"].astype(str).str[-9:]

    return df


def df_to_excel_bytes(df: pd.DataFrame, sheet_name: str = "DATOS_TRABAJADOR") -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    return output.getvalue()


# =========================
# UI Streamlit
# =========================

st.title("📄 ITA → Excel (Datos de Trabajador)")

st.write(
    "Sube un **ITA en PDF** y la herramienta generará un Excel con la tabla "
    "**DATOS DE TRABAJADOR**, respetando exactamente el orden de columnas y filas originales."
)

uploaded_file = st.file_uploader("Subir ITA en PDF", type=["pdf"])

if uploaded_file is not None:
    try:
        pdf_bytes = uploaded_file.read()
        df = extract_ita_datos_trabajador(pdf_bytes)

        st.success(f"Se han extraído {len(df)} filas de trabajadores.")
        st.dataframe(df, use_container_width=True, height=400)

        excel_bytes = df_to_excel_bytes(df)
        st.download_button(
            label="⬇️ Descargar Excel (ita_datos_trabajador.xlsx)",
            data=excel_bytes,
            file_name="ita_datos_trabajador.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as e:
        st.error(f"Error al procesar el PDF: {e}")
else:
    st.info("Sube un archivo PDF para empezar.")