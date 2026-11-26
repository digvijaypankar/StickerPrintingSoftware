"""
Excel loader module for importing warehouse sticker data from .xlsx files.
Uses pandas (with automatic fallback to openpyxl) and validates required columns.
"""

import os
from typing import List, Dict, Any, Tuple, Optional


class ExcelLoader:
    """Parses Excel files and extracts standardized sticker records."""

    REQUIRED_LOGICAL_COLUMNS = {
        "invoice_no": ["invoice number", "invoice no", "invoiceno", "inv no", "bill no", "tran no", "invoice"],
        "item_code": ["item code", "itemcode", "part no", "part code", "sku", "material code", "item no", "code"],
        "item_name": ["item name", "itemname", "item description", "description", "material name", "product name", "product"],
        "qty": ["quantity", "qty", "dispatch qty", "count", "units", "pcs", "chln qty"]
    }

    @classmethod
    def load_excel(cls, file_path: str) -> Tuple[List[Dict[str, Any]], Optional[str]]:
        """
        Loads and parses an Excel file (.xlsx or .xls).
        Returns: (records: List[Dict], error_message: Optional[str])
        """
        if not os.path.exists(file_path):
            return [], f"File not found: '{file_path}'"

        raw_rows: List[Dict[str, Any]] = []

        # Strategy 1: Try using pandas
        pandas_used = False
        try:
            import pandas as pd
            df = pd.read_excel(file_path, engine="openpyxl")
            # Drop entirely empty rows
            df = df.dropna(how="all")
            # Convert NaN to empty strings
            df = df.fillna("")
            raw_rows = df.to_dict(orient="records")
            pandas_used = True
        except ImportError:
            pass
        except Exception as e:
            # If pandas encountered an engine/parsing error, attempt openpyxl directly
            pass

        # Strategy 2: Fallback to openpyxl if pandas was not available or failed
        if not pandas_used:
            try:
                import openpyxl
                wb = openpyxl.load_workbook(file_path, data_only=True)
                ws = wb.active
                iter_rows = ws.iter_rows(values_only=True)
                header_row = next(iter_rows, None)
                if not header_row:
                    return [], "The uploaded Excel sheet is empty."

                headers = [str(h).strip() if h is not None else f"Column_{idx}" for idx, h in enumerate(header_row)]
                
                for row in iter_rows:
                    if all(v is None or str(v).strip() == "" for v in row):
                        continue
                    row_dict = {}
                    for idx, h in enumerate(headers):
                        val = row[idx] if idx < len(row) else ""
                        row_dict[h] = str(val).strip() if val is not None else ""
                    raw_rows.append(row_dict)
            except Exception as e:
                return [], f"Failed to parse Excel file '{os.path.basename(file_path)}':\n{str(e)}"

        if not raw_rows:
            return [], "The selected Excel file contains no data rows."

        # Detect column mapping
        first_row = raw_rows[0]
        col_mapping, missing = cls._map_columns(list(first_row.keys()))

        if missing:
            available_cols = ", ".join([f"'{k}'" for k in first_row.keys()])
            missing_cols = ", ".join([f"'{m.upper()}'" for m in missing])
            return [], (
                f"Missing required columns in Excel sheet:\n"
                f"Missing: {missing_cols}\n\n"
                f"Detected columns in file: [{available_cols}]\n\n"
                f"Please ensure your Excel file includes columns for: "
                f"Invoice Number, Item Code, Item Name, and Quantity."
            )

        # Standardize rows into application format
        standardized_records: List[Dict[str, Any]] = []
        for idx, row in enumerate(raw_rows, start=1):
            inv_no = str(row.get(col_mapping["invoice_no"], "")).strip()
            item_code = str(row.get(col_mapping["item_code"], "")).strip()
            item_name = str(row.get(col_mapping["item_name"], "")).strip()
            qty_raw = row.get(col_mapping["qty"], "1")

            # Parse quantity safely
            try:
                qty_clean = int(float(str(qty_raw).strip()))
                if qty_clean <= 0:
                    qty_clean = 1
            except (ValueError, TypeError):
                qty_clean = 1

            # Skip rows where core identifying data is completely missing
            if not inv_no and not item_code and not item_name:
                continue

            standardized_records.append({
                "id": idx,
                "invoice_no": inv_no or f"INV-MAN-{idx:03d}",
                "item_code": item_code or f"SKU-MAN-{idx:03d}",
                "item_name": item_name or "Unnamed Item",
                "qty": qty_clean,
                "invoice_date": "",
                "customer_name": "",
                "status": "Imported (Excel)",
                "raw_data": {str(k): str(v) for k, v in row.items()},
                "source": "Excel File"
            })

        if not standardized_records:
            return [], "No valid records could be extracted from the Excel file."

        return standardized_records, None

    @classmethod
    def _map_columns(cls, file_headers: List[str]) -> Tuple[Dict[str, str], List[str]]:
        """Matches file headers against required logical fields."""
        cleaned_headers = {h: h.strip().lower().replace("_", " ").replace("-", " ") for h in file_headers}
        mapping: Dict[str, str] = {}
        missing: List[str] = []

        for logical_field, aliases in cls.REQUIRED_LOGICAL_COLUMNS.items():
            matched_header = None
            # Exact alias match first
            for alias in aliases:
                for original_h, cleaned_h in cleaned_headers.items():
                    if cleaned_h == alias:
                        matched_header = original_h
                        break
                if matched_header:
                    break

            # Substring alias match if no exact match found
            if not matched_header:
                for alias in aliases:
                    for original_h, cleaned_h in cleaned_headers.items():
                        if alias in cleaned_h:
                            matched_header = original_h
                            break
                    if matched_header:
                        break

            if matched_header:
                mapping[logical_field] = matched_header
            else:
                missing.append(logical_field)

        return mapping, missing
