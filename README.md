# PO -> Base de SKUs (Excel) | listo para Google Colab

Este proyecto convierte una **PO escaneada** (imagen o PDF) en una base de SKUs con el formato:

`SKU | Descripcion | Proveedor | Precio Unitario | Cantidad | Importe | Precio venta | Fecha`

## Opción recomendada: Google Colab (copiar y pegar)

### 1) Instala dependencias en una celda
```python
!pip -q install pandas openpyxl pytesseract pillow opencv-python-headless pdf2image
!apt -qq update && apt -qq install -y tesseract-ocr tesseract-ocr-spa poppler-utils
```

### 2) Pega el contenido de `po_to_sku_excel.py` en otra celda

### 3) Ejecuta el flujo principal para subir tu PO y descargar el Excel
```python
df = run_colab_flow(
    proveedor="BORIS",        # o el proveedor que quieras
    fecha="10/10/2025",       # opcional, por defecto hoy
    precio_venta=None,          # opcional
    lang="spa+eng",            # OCR español + inglés
    output_name="skus.xlsx"
)
```

## Uso por línea de comandos (local)

```bash
python po_to_sku_excel.py \
  --input ./mi_po.png \
  --output ./skus.xlsx \
  --proveedor BORIS \
  --fecha 10/10/2025
```

Opcional para depurar OCR:

```bash
python po_to_sku_excel.py --input po.png --output skus.xlsx --dump-text ocr.txt
```

## Notas

- El parser está afinado para estructuras como la PO de tu ejemplo (SKU/cantidad/unidad/descripción/precio/importe).
- Si un proveedor usa otro formato, revisa `ocr_debug.txt` o `ocr.txt` y ajusta `parse_po_text`.
