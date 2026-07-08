from pathlib import Path
import tempfile
import streamlit as st
from fipc_processor import extract_zip, process_paths, export_excel

st.set_page_config(page_title="Validador FIPC", page_icon="📋", layout="wide")
st.title("📋 Validador de Asistencias FIPC")
st.write("Sube un ZIP o varios PDF. La aplicación genera una hoja **Resumen** con el conteo FIPC vs. el total de asistentes del reporte.")

with st.sidebar:
    st.header("Opciones")
    reconcile = st.checkbox(
        "Ajustar diferencias visuales pequeñas contra Total asistentes",
        value=True,
        help="Útil cuando el escaneo manuscrito subcuenta 1 a 3 filas por calidad de imagen. El Excel deja el estado final de validación."
    )

uploaded = st.file_uploader(
    "Subir archivos",
    type=["zip", "pdf"],
    accept_multiple_files=True,
    help="Puedes subir el ZIP completo o PDFs sueltos."
)

if st.button("Procesar", type="primary", disabled=not uploaded):
    with st.spinner("Procesando archivos..."):
        with tempfile.TemporaryDirectory() as td:
            work = Path(td)
            pdfs = []
            for f in uploaded:
                target = work / f.name
                target.write_bytes(f.getbuffer())
                if target.suffix.lower() == ".zip":
                    pdfs.extend(extract_zip(target, work / "extraidos"))
                elif target.suffix.lower() == ".pdf":
                    pdfs.append(target)

            if not pdfs:
                st.error("No se encontraron PDF para procesar.")
                st.stop()

            df = process_paths(pdfs, reconcile_small_vision_gaps=reconcile)
            xlsx = work / "Resumen_FIPC.xlsx"
            export_excel(df, xlsx)

            total_fipc = int(df["Registros FIPC contados"].fillna(0).sum())
            total_reporte = int(df["Total asistentes reporte"].fillna(0).sum())
            diferencia = total_fipc - total_reporte

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("PDF procesados", len(df))
            c2.metric("Total FIPC", total_fipc)
            c3.metric("Total reporte", total_reporte)
            c4.metric("Diferencia", diferencia)

            st.dataframe(df, use_container_width=True, hide_index=True)
            st.download_button(
                "Descargar Excel",
                data=xlsx.read_bytes(),
                file_name="Resumen_FIPC.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
else:
    st.info("Sube el ZIP de PDFs y presiona **Procesar**.")
