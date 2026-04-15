# excel_reader.py - Integración con archivos Excel
"""
Lee archivos Excel abiertos o recientes, extrae datos clave
(cantidades, fechas, totales) y los provee al analyzer para
comparar contra texto detectado.
"""
import os
import re
import logging
from typing import Optional

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

try:
    import win32com.client
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False

from config import EXCEL_EXTENSIONS, EXCEL_MAX_ROWS, EXCEL_MAX_COLS

logger = logging.getLogger(__name__)


class ExcelReader:
    """Lee y extrae datos relevantes de archivos Excel."""

    def __init__(self):
        self._cache: dict[str, tuple[dict, float]] = {}  # path → (data, mtime)
        if not OPENPYXL_AVAILABLE:
            logger.warning("openpyxl no disponible — integración Excel desactivada")

    # ─── Archivos abiertos en Windows ─────────────────────────────────────────

    def get_open_excel_files(self) -> list[str]:
        """Obtiene rutas de archivos Excel actualmente abiertos via COM."""
        paths = []
        if not WIN32_AVAILABLE:
            return paths
        try:
            xl = win32com.client.GetObject(Class="Excel.Application")
            for wb in xl.Workbooks:
                if wb.FullName and any(wb.FullName.endswith(ext) for ext in EXCEL_EXTENSIONS):
                    paths.append(wb.FullName)
        except Exception:
            pass  # Excel no está abierto o COM no disponible
        return paths

    # ─── Lectura de archivo ───────────────────────────────────────────────────

    def read_file(self, path: str) -> Optional[dict]:
        """Lee un archivo Excel y devuelve un resumen estructurado."""
        if not OPENPYXL_AVAILABLE or not os.path.exists(path):
            return None

        # Caché por mtime
        mtime = os.path.getmtime(path)
        if path in self._cache:
            cached_data, cached_mtime = self._cache[path]
            if cached_mtime == mtime:
                return cached_data

        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            result = {
                "file": os.path.basename(path),
                "sheets": [],
                "numbers": [],
                "dates": [],
                "totals": [],
            }

            for sheet_name in wb.sheetnames[:3]:  # máximo 3 hojas
                ws = wb[sheet_name]
                sheet_data = self._extract_sheet(ws)
                sheet_data["name"] = sheet_name
                result["sheets"].append(sheet_data)
                result["numbers"].extend(sheet_data.get("numbers", []))
                result["dates"].extend(sheet_data.get("dates", []))
                result["totals"].extend(sheet_data.get("totals", []))

            wb.close()
            self._cache[path] = (result, mtime)
            logger.debug("Excel leído: %s — %d números, %d fechas",
                         os.path.basename(path), len(result["numbers"]), len(result["dates"]))
            return result

        except Exception as e:
            logger.warning("Error al leer Excel %s: %s", path, e)
            return None

    def _extract_sheet(self, ws) -> dict:
        """Extrae números, fechas y posibles totales de una hoja."""
        from datetime import datetime, date

        numbers = []
        dates = []
        totals = []
        headers = []

        for row_idx, row in enumerate(ws.iter_rows(max_row=EXCEL_MAX_ROWS,
                                                    max_col=EXCEL_MAX_COLS,
                                                    values_only=True)):
            if row_idx == 0:
                headers = [str(c).strip() if c is not None else "" for c in row]
                continue

            for col_idx, cell in enumerate(row):
                if cell is None:
                    continue
                col_name = headers[col_idx] if col_idx < len(headers) else f"Col{col_idx}"

                if isinstance(cell, (int, float)):
                    entry = {"col": col_name, "value": cell, "row": row_idx + 1}
                    numbers.append(entry)
                    # Heurística para detectar totales
                    if any(kw in col_name.lower() for kw in
                           ["total", "suma", "subtotal", "importe", "monto", "amount"]):
                        totals.append(entry)

                elif isinstance(cell, (datetime, date)):
                    dates.append({"col": col_name, "value": str(cell), "row": row_idx + 1})

        return {
            "headers": headers,
            "numbers": numbers[:100],   # limitar
            "dates": dates[:50],
            "totals": totals[:20],
        }

    # ─── Datos para el analyzer ───────────────────────────────────────────────

    def get_context_for_analysis(self, path: str) -> Optional[dict]:
        """Devuelve un resumen compacto para enviar a la IA."""
        data = self.read_file(path)
        if not data:
            return None

        # Solo los datos más relevantes para el prompt
        return {
            "archivo": data["file"],
            "totales": [{"col": t["col"], "valor": t["value"]} for t in data["totals"][:10]],
            "numeros_muestra": [
                {"col": n["col"], "valor": n["value"]}
                for n in data["numbers"][:15]
            ],
            "fechas": [d["value"] for d in data["dates"][:5]],
        }

    def get_all_numbers(self, path: str) -> list[float]:
        """Lista plana de todos los valores numéricos en el archivo."""
        data = self.read_file(path)
        if not data:
            return []
        return [n["value"] for n in data.get("numbers", []) if isinstance(n["value"], (int, float))]

    def extract_numbers_from_text(self, text: str) -> list[float]:
        """Extrae números del texto para comparar contra Excel."""
        raw = re.findall(r'\b\d+(?:[,\.]\d+)*\b', text)
        results = []
        for r in raw:
            try:
                results.append(float(r.replace(",", ".")))
            except ValueError:
                pass
        return results
