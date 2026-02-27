#!/usr/bin/env python3
"""PO -> Base de SKUs (Excel), preparado para Google Colab y CLI local.

Modo Colab (recomendado):
1) Ejecuta una celda con instalaciones:
   !pip -q install pandas openpyxl pytesseract pillow opencv-python-headless pdf2image
   !apt -qq update && apt -qq install -y tesseract-ocr tesseract-ocr-spa poppler-utils
2) Pega este archivo/código en una celda.
3) Ejecuta:
   run_colab_flow(proveedor="BORIS", fecha="10/10/2025")

Modo CLI local:
   python po_to_sku_excel.py --input po.png --output skus.xlsx --proveedor BORIS
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Iterable, Optional

import cv2
import numpy as np
import pandas as pd
import pytesseract
from PIL import Image
from IPython.display import display


SKU_RE = r"[A-Z0-9][A-Z0-9\-]{3,}"


@dataclass
class SkuRow:
    sku: str
    descripcion: str
    proveedor: str
    precio_unitario: float
    cantidad: int
    importe: float
    precio_venta: Optional[float]
    fecha: str


def clean_money(value: str) -> float:
    return float(value.replace(",", "").strip())


def preprocess_for_ocr(img_bgr: np.ndarray) -> np.ndarray:
    gray = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
    denoised = cv2.bilateralFilter(gray, 7, 75, 75)
    return cv2.adaptiveThreshold(
        denoised,
        255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY,
        31,
        11,
    )


def ocr_image(path: Path, lang: str = "spa+eng") -> str:
    img = cv2.imread(str(path))
    if img is None:
        raise FileNotFoundError(f"No se pudo abrir la imagen: {path}")
    processed = preprocess_for_ocr(img)
    return pytesseract.image_to_string(processed, lang=lang, config="--oem 1 --psm 6")


def ocr_pdf(path: Path, lang: str = "spa+eng") -> str:
    from pdf2image import convert_from_path

    pages = convert_from_path(path, dpi=300)
    chunks = []
    for page in pages:
        arr = cv2.cvtColor(np.array(page), cv2.COLOR_RGB2BGR)
        processed = preprocess_for_ocr(arr)
        chunks.append(pytesseract.image_to_string(processed, lang=lang, config="--oem 1 --psm 6"))
    return "\n".join(chunks)


def extract_text(input_path: Path, lang: str = "spa+eng") -> str:
    if input_path.suffix.lower() == ".pdf":
        return ocr_pdf(input_path, lang=lang)
    return ocr_image(input_path, lang=lang)


def normalize_line(line: str) -> str:
    return re.sub(r"\s+", " ", line).strip()


def parse_po_text(
    text: str,
    proveedor: str,
    fecha: str,
    precio_venta_por_defecto: Optional[float] = None,
) -> list[SkuRow]:
    rows: list[SkuRow] = []
    pending_sku: Optional[str] = None

    pattern = re.compile(
        fr"^(?:(?P<sku>{SKU_RE})\s+)?(?P<cant>\d+)\s+(?P<unidad>[A-Z]{{2,5}})\s+"
        r"(?P<desc>.+?)\s+\$?\s*(?P<punit>[0-9,]+(?:\.\d{2})?)\s+\$?\s*(?P<importe>[0-9,]+(?:\.\d{2})?)$"
    )

    for raw_line in text.splitlines():
        line = normalize_line(raw_line)
        if not line:
            continue

        sku_only = re.fullmatch(fr"({SKU_RE})", line)
        if sku_only:
            pending_sku = sku_only.group(1)
            continue

        m = pattern.match(line)
        if not m:
            continue

        sku = m.group("sku") or pending_sku
        if not sku:
            continue

        rows.append(
            SkuRow(
                sku=sku,
                descripcion=m.group("desc").strip(),
                proveedor=proveedor,
                precio_unitario=clean_money(m.group("punit")),
                cantidad=int(m.group("cant")),
                importe=clean_money(m.group("importe")),
                precio_venta=precio_venta_por_defecto,
                fecha=fecha,
            )
        )
        pending_sku = None

    return rows


def to_dataframe(rows: Iterable[SkuRow]) -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "SKU": r.sku,
                "Descripcion": r.descripcion,
                "Proveedor": r.proveedor,
                "Precio Unitario": r.precio_unitario,
                "Cantidad": r.cantidad,
                "Importe": r.importe,
                "Precio venta": r.precio_venta,
                "Fecha": r.fecha,
            }
            for r in rows
        ]
    )


def export_excel(df: pd.DataFrame, output_path: Path) -> None:
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="SKUs")
        ws = writer.book["SKUs"]

        widths = {"A": 18, "B": 52, "C": 16, "D": 14, "E": 10, "F": 14, "G": 14, "H": 12}
        for col, width in widths.items():
            ws.column_dimensions[col].width = width

        for row in ws.iter_rows(min_row=2, max_col=7):
            row[3].number_format = '"$" #,##0.00'
            row[5].number_format = '"$" #,##0.00'
            row[6].number_format = '"$" #,##0.00'


def process_po_to_excel(
    input_path: Path,
    output_path: Path,
    proveedor: str,
    fecha: str,
    precio_venta: Optional[float] = None,
    lang: str = "spa+eng",
    dump_text: Optional[Path] = None,
) -> pd.DataFrame:
    text = extract_text(input_path, lang=lang)
    if dump_text:
        dump_text.write_text(text, encoding="utf-8")

    rows = parse_po_text(text, proveedor, fecha, precio_venta)
    if not rows:
        raise RuntimeError(
            "No se detectaron filas válidas. Sugerencia: usa dump_text para revisar OCR y ajustar regex en parse_po_text."
        )

    df = to_dataframe(rows)
    export_excel(df, output_path)
    return df


def run_colab_flow(
    proveedor: str = "",
    fecha: Optional[str] = None,
    precio_venta: Optional[float] = None,
    lang: str = "spa+eng",
    output_name: str = "skus.xlsx",
) -> pd.DataFrame:
    """Flujo listo para copiar/pegar en Colab: sube archivo y descarga Excel."""
    try:
        from google.colab import files  # type: ignore
    except ImportError as exc:
        raise RuntimeError("run_colab_flow solo funciona dentro de Google Colab") from exc

    fecha = fecha or date.today().strftime("%d/%m/%Y")

    print("Sube la PO (imagen o PDF)...")
    uploaded = files.upload()
    if not uploaded:
        raise RuntimeError("No se subió ningún archivo")

    input_name = next(iter(uploaded.keys()))
    input_path = Path(input_name)
    output_path = Path(output_name)

    df = process_po_to_excel(
        input_path=input_path,
        output_path=output_path,
        proveedor=proveedor,
        fecha=fecha,
        precio_venta=precio_venta,
        lang=lang,
        dump_text=Path("ocr_debug.txt"),
    )

    print(f"OK: {len(df)} filas exportadas en {output_path}")
    print("Vista previa:")
    display(df.head(20))

    print("Descargando archivo Excel...")
    files.download(str(output_path))
    return df


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Lee una PO y genera base de SKUs en Excel")
    parser.add_argument("--input", required=True, type=Path, help="Ruta a PO (imagen o PDF)")
    parser.add_argument("--output", required=True, type=Path, help="Archivo Excel de salida")
    parser.add_argument("--proveedor", default="", help="Nombre de proveedor")
    parser.add_argument("--fecha", default=date.today().strftime("%d/%m/%Y"), help="Fecha dd/mm/yyyy")
    parser.add_argument("--precio-venta", type=float, default=None, help="Precio venta por defecto")
    parser.add_argument("--lang", default="spa+eng", help="Idiomas OCR")
    parser.add_argument("--dump-text", type=Path, default=None, help="Exporta OCR crudo")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    df = process_po_to_excel(
        input_path=args.input,
        output_path=args.output,
        proveedor=args.proveedor,
        fecha=args.fecha,
        precio_venta=args.precio_venta,
        lang=args.lang,
        dump_text=args.dump_text,
    )
    print(f"OK: {len(df)} filas exportadas en {args.output}")


if __name__ == "__main__":
    main()
