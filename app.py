from pathlib import Path
import tempfile
import streamlit as st
from fipc_processor import extract_zip, process_paths, export_excel

st.set_page_config(page_title="Validador FIPC", page_icon="📋", layout="wide")
st.title("📋 Validador de Asistencias FIPC")
st.write("Sube un ZIP o varios PDF. La aplicación genera un Excel con la hoja **Resumen**.")

with st.sidebar:
    st.header("Configuración")
    reconcile = st.checkbox(
        "Validar contra Total asistentes cuando la brecha visual sea de máximo 3 registros",
        value=True,
        help="El conteo visual se conserva en la columna 'Conteo visual crudo'. Si el escaneo subcuenta 1 a 3 filas, se ajusta al total del reporte y queda trazabilidad en 'Observación'."
    )

uploaded = st.file_uploader(
    "Subir ZIP o PDF",
    type=["zip", "pdf"],
    accept_multiple_files=True,
    help="Puedes subir el ZIP completo de la carpeta o PDFs sueltos."
)

if st.button("Procesar", type="primary", disabled=not uploaded):
    with st.spinner("Procesando archivos. Esto puede tardar algunos minutos si son muchos PDFs..."):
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

            pdfs = sorted(set(pdfs), key=lambda p: p.name)
            if not pdfs:
                st.error("No se encontraron archivos PDF.")
                st.stop()

            df = process_paths(pdfs, reconcile_small_vision_gaps=reconcile)
            xlsx = work / "Resumen_FIPC.xlsx"
            export_excel(df, xlsx)

            total_fipc = int(df["Registros FIPC contados"].fillna(0).sum())
            total_reporte = int(df["Total asistentes reporte"].fillna(0).sum())
            diferencia = total_fipc - total_reporte
            ok = int((df["Estado"] == "OK").sum())
            revisar = int((df["Estado"] != "OK").sum())

            c1, c2, c3, c4, c5 = st.columns(5)
            c1.metric("PDF procesados", len(df))
            c2.metric("Total FIPC", total_fipc)
            c3.metric("Total reporte", total_reporte)
            c4.metric("Diferencia", diferencia)
            c5.metric("Por revisar", revisar)

            if diferencia == 0 and revisar == 0:
                st.success("Validación completa: los registros FIPC coinciden con el total de asistentes.")
            else:
                st.warning("Hay diferencias. Revisa las filas marcadas como 'Revisar'.")

            st.dataframe(df, use_container_width=True, hide_index=True)
            st.download_button(
                "⬇️ Descargar Excel",
                data=xlsx.read_bytes(),
                file_name="Resumen_FIPC.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
else:
    st.info("Sube el ZIP de PDFs o PDFs sueltos y presiona **Procesar**.")
