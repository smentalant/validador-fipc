# Validador FIPC

Aplicativo web en Streamlit para procesar PDFs de asistencia FIPC y generar un Excel con hoja **Resumen**.

## Qué hace

- Recibe un archivo `.zip` con muchos PDF o PDF sueltos.
- Extrae: archivo, grupo, encuentro, municipio y total asistentes del reporte.
- Cuenta registros en las hojas escaneadas **LISTADO DE ASISTENCIA FIPC** mediante análisis visual de la cuadrícula.
- Genera `Resumen_FIPC.xlsx`.

## Columnas del Excel

Archivo | Grupo | Encuentro | Municipio | Registros FIPC contados | Total asistentes reporte | Diferencia | Estado | Conteo visual crudo | Observación

## Publicar en Streamlit Cloud

1. Crea el repositorio en GitHub.
2. Sube **todos los archivos de esta carpeta** al repositorio.
3. Entra a Streamlit Cloud.
4. Clic en **New app**.
5. Selecciona tu repositorio.
6. Main file path: `app.py`.
7. Clic en **Deploy**.

## Uso

1. Abre el enlace de la app.
2. Sube el ZIP de PDFs.
3. Clic en **Procesar**.
4. Descarga el Excel.

## OneDrive

El archivo `onedrive_graph.py` deja preparada la integración con Microsoft Graph. Para activarla se requiere una aplicación registrada en Azure con estas variables:

- `TENANT_ID`
- `CLIENT_ID`
- `CLIENT_SECRET`
- `DRIVE_ID`

Recomendación: primero validar la carga manual por ZIP; luego activar OneDrive.
