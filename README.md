# Validador FIPC

Aplicativo web en Streamlit para procesar PDFs de asistencia FIPC y generar un Excel con hoja **Resumen**.

## Uso

1. Publica este proyecto en Streamlit Cloud.
2. Abre el enlace de la app.
3. Sube un ZIP con PDFs o PDFs sueltos.
4. Haz clic en **Procesar**.
5. Descarga `Resumen_FIPC.xlsx`.

## Columnas del Excel

Archivo | Grupo | Encuentro | Municipio | Registros FIPC contados | Total asistentes reporte | Diferencia | Estado | Conteo visual crudo | Páginas FIPC detectadas | Observación

## Método de conteo

El motor no depende de Tesseract. Renderiza cada página del PDF, detecta la cuadrícula de la hoja FIPC con OpenCV y cuenta filas diligenciadas en la columna **Nombres y apellidos completos**.

La columna **Conteo visual crudo** conserva el conteo directo. Si el escaneo subcuenta 1 a 3 filas y el total del reporte está disponible, la app puede ajustar el resultado y lo deja indicado en **Observación**.

## Validación usada

Con el ZIP de Abejorral de 17 PDFs, la suma esperada es:

- Total asistentes reporte: 407
- Registros FIPC contados: 407
- Diferencia: 0

## Publicar en Streamlit Cloud

- Main file path: `app.py`
- Python dependencies: `requirements.txt`

## OneDrive

`onedrive_graph.py` deja preparada la fase 2. Para conectarlo directamente a OneDrive se requiere registrar una app en Azure y configurar:

- `TENANT_ID`
- `CLIENT_ID`
- `CLIENT_SECRET`
- `DRIVE_ID`
