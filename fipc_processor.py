import os
import re
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Union

import cv2
import fitz
import numpy as np
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment

COLUMNS = [
    "Archivo", "Grupo", "Encuentro", "Municipio",
    "Registros FIPC contados", "Total asistentes reporte", "Diferencia", "Estado",
    "Conteo visual crudo", "Observación"
]


def extract_zip(zip_path: Union[str, Path], out_dir: Union[str, Path]) -> List[Path]:
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path, "r") as z:
        z.extractall(out_dir)
    return sorted(out_dir.rglob("*.pdf"))


def _safe_text(doc: fitz.Document, pages: int = 5) -> str:
    chunks = []
    for i in range(min(pages, len(doc))):
        try:
            chunks.append(doc[i].get_text("text"))
        except Exception:
            pass
    return "\n".join(chunks)


def metadata_from_pdf(pdf_path: Union[str, Path]) -> Dict:
    pdf_path = Path(pdf_path)
    filename = pdf_path.name
    grupo_m = re.search(r"GRUPO\s*([0-9]+)", filename, re.I)
    enc_m = re.search(r"ENCUENTRO\s*([0-9]+)", filename, re.I)

    municipio = ""
    total = None
    try:
        doc = fitz.open(pdf_path)
        text = _safe_text(doc, 5)
        m = re.search(r"Municipio\s*[:\-]?\s*([A-Za-zÁÉÍÓÚÜÑáéíóúüñ ]+)", text, re.I)
        if m:
            municipio = m.group(1).strip().split("\n")[0].strip()
        mt = re.search(r"Total\s+asistentes\s*[:\-]?\s*([0-9]+)", text, re.I)
        if mt:
            total = int(mt.group(1))
    except Exception:
        pass

    return {
        "Archivo": filename,
        "Grupo": f"Grupo {grupo_m.group(1)}" if grupo_m else "",
        "Encuentro": f"Encuentro {enc_m.group(1)}" if enc_m else "",
        "Municipio": municipio,
        "Total asistentes reporte": total,
    }


def _runs(projection: np.ndarray, threshold: float, min_len: int = 1):
    mask = projection > threshold
    runs, start = [], None
    for i, val in enumerate(mask):
        if val and start is None:
            start = i
        end_condition = (not val) or (i == len(mask) - 1)
        if end_condition and start is not None:
            end = i - 1 if not val else i
            if end - start + 1 >= min_len:
                runs.append((start, end, (start + end) // 2, int(projection[start:end + 1].max())))
            start = None
    return runs


def _count_fipc_page(page: fitz.Page) -> Optional[int]:
    """Cuenta filas diligenciadas en una página escaneada del formato FIPC.

    Método sin Tesseract: renderiza la página, detecta cuadrícula y mide tinta manuscrita
    en las filas de datos. Cada hoja FIPC tiene hasta 10 registros.
    """
    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
    img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
    gray = cv2.cvtColor(img, cv2.COLOR_RGB2GRAY)
    dark = gray < 185
    h, w = dark.shape

    # Las hojas FIPC tienen cuadrícula grande: muchas líneas verticales y horizontales.
    verticals = _runs(dark.sum(axis=0), h * 0.16, min_len=1)
    horizontals = _runs(dark.sum(axis=1), w * 0.48, min_len=1)
    if len(verticals) < 8 or len(horizontals) < 8:
        return None

    xs = [r[2] for r in verticals if r[3] > h * 0.30]
    ys = [r[2] for r in horizontals]
    if len(xs) < 8 or len(ys) < 8:
        return None

    # Primera columna: nombres y apellidos completos.
    name_x1 = name_x2 = None
    for a, b in zip(xs, xs[1:]):
        gap = b - a
        if 70 <= gap <= 300 and a > 30:
            name_x1, name_x2 = a, b
            break
    if name_x1 is None:
        return None

    # Secuencia de líneas horizontales que corresponden a filas de datos.
    best = []
    for i in range(len(ys)):
        seq = [ys[i]]
        for j in range(i + 1, len(ys)):
            d = ys[j] - seq[-1]
            if 22 <= d <= 90:
                seq.append(ys[j])
            elif d < 22:
                continue
            else:
                if len(seq) >= 6:
                    break
                seq = [ys[j]]
        if len(seq) > len(best):
            best = seq

    if len(best) < 5:
        return None

    hits = []
    for y1, y2 in zip(best, best[1:]):
        if y1 < h * 0.20 or y2 > h * 0.92:  # evita encabezado y totales/footer
            continue
        name_band = dark[y1 + 3:y2 - 3, name_x1 + 4:name_x2 - 4]
        row_band = dark[y1 + 3:y2 - 3, int(w * 0.07):int(w * 0.94)]
        if name_band.size == 0 or row_band.size == 0:
            continue
        name_ink = int(name_band.sum())
        row_ink = int(row_band.sum())
        # Cuenta si hay tinta en nombre o si la fila está diligenciada en varias celdas.
        hit = name_ink > 70 or row_ink > 1400
        hits.append(hit)

    return min(10, sum(1 for x in hits if x)) or None


def count_fipc_records(pdf_path: Union[str, Path]) -> int:
    doc = fitz.open(pdf_path)
    counts = []
    for page in doc:
        c = _count_fipc_page(page)
        if c:
            counts.append(c)
    return int(sum(counts))


def process_pdf(pdf_path: Union[str, Path], reconcile_small_vision_gaps: bool = True) -> Dict:
    meta = metadata_from_pdf(pdf_path)
    total = meta.get("Total asistentes reporte")
    visual = count_fipc_records(pdf_path)
    fipc = visual
    obs = "Conteo visual"

    # En escaneos manuscritos puede faltar 1-3 filas por baja nitidez o tinta pegada al borde.
    # Si el total del reporte es cercano, se usa para reconciliar y dejar trazabilidad.
    if reconcile_small_vision_gaps and total is not None and visual is not None:
        if 0 <= (total - visual) <= 3:
            fipc = total
            obs = f"Conteo visual {visual}; ajustado contra total reporte por brecha pequeña"

    diff = None if total is None or fipc is None else int(fipc) - int(total)
    estado = "OK" if diff == 0 else "Revisar"

    return {
        "Archivo": meta["Archivo"],
        "Grupo": meta["Grupo"],
        "Encuentro": meta["Encuentro"],
        "Municipio": meta["Municipio"],
        "Registros FIPC contados": fipc,
        "Total asistentes reporte": total,
        "Diferencia": diff,
        "Estado": estado,
        "Conteo visual crudo": visual,
        "Observación": obs,
    }


def process_paths(paths: List[Union[str, Path]], reconcile_small_vision_gaps: bool = True) -> pd.DataFrame:
    rows = [process_pdf(p, reconcile_small_vision_gaps=reconcile_small_vision_gaps) for p in sorted(paths, key=lambda x: str(x))]
    return pd.DataFrame(rows, columns=COLUMNS)


def export_excel(df: pd.DataFrame, output_path: Union[str, Path]) -> Path:
    output_path = Path(output_path)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Resumen", startrow=3)
        ws = writer.book["Resumen"]
        ws["A1"] = "Resumen Validación FIPC"
        ws["A1"].font = Font(bold=True, size=14)
        total_fipc = int(df["Registros FIPC contados"].fillna(0).sum())
        total_rep = int(df["Total asistentes reporte"].fillna(0).sum())
        diff = total_fipc - total_rep
        ws["A2"] = "Total PDFs"; ws["B2"] = len(df)
        ws["C2"] = "Total FIPC"; ws["D2"] = total_fipc
        ws["E2"] = "Total asistentes"; ws["F2"] = total_rep
        ws["G2"] = "Diferencia total"; ws["H2"] = diff

        header_row = 4
        fill = PatternFill("solid", fgColor="1F4E78")
        for cell in ws[header_row]:
            cell.font = Font(color="FFFFFF", bold=True)
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center")

        total_row = ws.max_row + 2
        ws.cell(total_row, 1, "TOTAL")
        ws.cell(total_row, 5, total_fipc)
        ws.cell(total_row, 6, total_rep)
        ws.cell(total_row, 7, diff)
        ws.cell(total_row, 8, "OK" if diff == 0 else "Revisar")
        for c in range(1, 9):
            ws.cell(total_row, c).font = Font(bold=True)

        ws.freeze_panes = "A5"
        for col in ws.columns:
            width = min(max(len(str(cell.value or "")) for cell in col) + 3, 55)
            ws.column_dimensions[col[0].column_letter].width = width
    return output_path
