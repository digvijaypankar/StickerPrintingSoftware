"""
Label layout and sticker generation engine.
Renders high-definition labels as PIL Images (for GUI live preview & direct GDI thermal printing)
and multi-page PDF documents via ReportLab.
"""

import io
from typing import Dict, Any, List, Tuple
from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.pagesizes import inch
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader

from barcode_generator import BarcodeGenerator
from config import config


class LabelDesigner:
    """Designs and produces warehouse dispatch sticker labels."""

    SUPPORTED_SIZES = {
        "4x2.5": {"name": '4.0" x 2.5" (Standard Thermal)', "width": 4.0, "height": 2.5},
        "4x2.0": {"name": '4.0" x 2.0" (Compact Thermal)', "width": 4.0, "height": 2.0},
        "4x3.0": {"name": '4.0" x 3.0" (Detailed Dispatch)', "width": 4.0, "height": 3.0},
        "4x6.0": {"name": '4.0" x 6.0" (Carton / Shipping)', "width": 4.0, "height": 6.0},
    }

    @classmethod
    def get_fonts(cls, scale: float = 1.0) -> Dict[str, ImageFont.ImageFont]:
        """Loads TrueType fonts with fallback to default bitmap font."""
        try:
            return {
                "header": ImageFont.truetype("arialbd.ttf", int(22 * scale)),
                "sub": ImageFont.truetype("arial.ttf", int(13 * scale)),
                "label": ImageFont.truetype("arial.ttf", int(14 * scale)),
                "value_lg": ImageFont.truetype("arialbd.ttf", int(26 * scale)),
                "value_md": ImageFont.truetype("arialbd.ttf", int(19 * scale)),
                "value_sm": ImageFont.truetype("arialbd.ttf", int(15 * scale)),
                "footer": ImageFont.truetype("arial.ttf", int(12 * scale)),
            }
        except Exception:
            default_f = ImageFont.load_default()
            return {k: default_f for k in ["header", "sub", "label", "value_lg", "value_md", "value_sm", "footer"]}

    @classmethod
    def render_label_image(
        cls,
        record: Dict[str, Any],
        size_key: str = "4x2.5",
        barcode_source: str = "item_code",
        dpi: int = 203
    ) -> Image.Image:
        """
        Renders a single sticker as a high-resolution PIL Image.
        :param record: Dictionary containing invoice_no, item_code, item_name, qty
        :param size_key: Key in SUPPORTED_SIZES (e.g. "4x2.5")
        :param barcode_source: 'item_code' or 'invoice_no'
        :param dpi: 203 DPI (standard thermal) or 300 DPI
        """
        size_info = cls.SUPPORTED_SIZES.get(size_key, cls.SUPPORTED_SIZES["4x2.5"])
        width_px = int(size_info["width"] * dpi)
        height_px = int(size_info["height"] * dpi)

        # Scale factor relative to 800x500 base resolution
        scale = width_px / 800.0
        fonts = cls.get_fonts(scale)

        # Extract values
        inv_no = str(record.get("invoice_no", "N/A")).strip()
        item_code = str(record.get("item_code", "N/A")).strip()
        item_name = str(record.get("item_name", "N/A")).strip()
        qty = str(record.get("qty", "1")).strip()
        barcode_val = item_code if barcode_source == "item_code" else inv_no

        # 1. Canvas Setup
        img = Image.new("RGB", (width_px, height_px), color="white")
        draw = ImageDraw.Draw(img)

        # 2. Outer Border (Solid black, warehouse standard)
        border_w = max(2, int(3 * scale))
        draw.rectangle([(border_w, border_w), (width_px - border_w - 1, height_px - border_w - 1)], outline="#0F172A", width=border_w)

        # 3. Header Banner (Solid dark accent)
        header_h = int(60 * scale)
        draw.rectangle([(border_w, border_w), (width_px - border_w - 1, header_h)], fill="#0F172A")
        
        # Header Text
        draw.text((int(20 * scale), int(16 * scale)), config.label.header_title, fill="white", font=fonts["header"])
        draw.text((width_px - int(180 * scale), int(22 * scale)), config.label.subheader_title, fill="#94A3B8", font=fonts["sub"])

        # 4. Top Row: Invoice Number & Quantity Badge
        y1 = header_h + int(14 * scale)
        draw.text((int(20 * scale), y1), "INVOICE NUMBER", fill="#64748B", font=fonts["label"])
        draw.text((int(20 * scale), y1 + int(18 * scale)), inv_no, fill="#0F172A", font=fonts["value_md"])

        # Quantity Box (Top Right)
        qty_box_w = int(180 * scale)
        qty_box_h = int(64 * scale)
        qty_box_x = width_px - qty_box_w - int(20 * scale)
        qty_box_y = header_h + int(10 * scale)

        draw.rectangle(
            [(qty_box_x, qty_box_y), (qty_box_x + qty_box_w, qty_box_y + qty_box_h)],
            outline="#0F172A", fill="#F8FAFC", width=max(1, int(2 * scale))
        )
        draw.text((qty_box_x + int(14 * scale), qty_box_y + int(6 * scale)), "QUANTITY", fill="#475569", font=fonts["label"])
        draw.text((qty_box_x + int(14 * scale), qty_box_y + int(24 * scale)), f"{qty} PCS", fill="#0F172A", font=fonts["value_lg"])

        # 5. Middle Row 1: Item Code
        y2 = y1 + int(56 * scale)
        draw.text((int(20 * scale), y2), "ITEM CODE / SKU", fill="#64748B", font=fonts["label"])
        draw.text((int(20 * scale), y2 + int(18 * scale)), item_code, fill="#0F172A", font=fonts["value_md"])

        # Horizontal Divider
        div_y1 = y2 + int(48 * scale)
        draw.line([(int(18 * scale), div_y1), (width_px - int(18 * scale), div_y1)], fill="#CBD5E1", width=max(1, int(2 * scale)))

        # 6. Middle Row 2: Item Description
        y3 = div_y1 + int(8 * scale)
        draw.text((int(20 * scale), y3), "ITEM DESCRIPTION", fill="#64748B", font=fonts["label"])
        
        # Word wrapping / truncation for Item Name
        max_chars = int(45 * scale)
        display_name = item_name
        if len(display_name) > max_chars:
            display_name = display_name[:max_chars - 3] + "..."
        draw.text((int(20 * scale), y3 + int(18 * scale)), display_name, fill="#0F172A", font=fonts["value_sm"])

        # Horizontal Divider above Barcode
        div_y2 = y3 + int(45 * scale)
        draw.line([(int(18 * scale), div_y2), (width_px - int(18 * scale), div_y2)], fill="#CBD5E1", width=max(1, int(2 * scale)))

        # 7. Barcode Rendering
        bc_y = div_y2 + int(8 * scale)
        bc_avail_h = height_px - bc_y - int(38 * scale)
        bc_w = width_px - int(60 * scale)
        
        if bc_avail_h > 40:
            try:
                bc_img = BarcodeGenerator.generate_image(
                    barcode_val,
                    target_size=(bc_w, bc_avail_h),
                    show_text=True,
                    font_size=max(8, int(10 * scale))
                )
                img.paste(bc_img, (int(30 * scale), bc_y))
            except Exception as e:
                # Fallback if barcode string fails
                draw.text((int(30 * scale), bc_y + 10), f"[BARCODE ERROR: {e}]", fill="red", font=fonts["label"])

        # 8. Bottom Footer
        foot_y = height_px - int(28 * scale)
        draw.line([(int(18 * scale), foot_y - int(4 * scale)), (width_px - int(18 * scale), foot_y - int(4 * scale))], fill="#E2E8F0", width=1)
        draw.text((int(20 * scale), foot_y), f"BARCODE: {barcode_source.upper()} ({barcode_val})", fill="#64748B", font=fonts["footer"])
        draw.text((width_px - int(190 * scale), foot_y), "WAREHOUSE DISPATCH SYSTEM", fill="#64748B", font=fonts["footer"])

        return img

    @classmethod
    def generate_batch_pdf(
        cls,
        records: List[Dict[str, Any]],
        output_path: str,
        size_key: str = "4x2.5",
        barcode_source: str = "item_code"
    ) -> None:
        """
        Creates a multi-page PDF where each page corresponds to one sticker label.
        Uses exact physical dimensions (inches) for direct printing on thermal sticker rolls.
        """
        size_info = cls.SUPPORTED_SIZES.get(size_key, cls.SUPPORTED_SIZES["4x2.5"])
        page_w = size_info["width"] * inch
        page_h = size_info["height"] * inch

        pdf_canvas = canvas.Canvas(output_path, pagesize=(page_w, page_h))

        for rec in records:
            inv_no = str(rec.get("invoice_no", "N/A")).strip()
            item_code = str(rec.get("item_code", "N/A")).strip()
            item_name = str(rec.get("item_name", "N/A")).strip()
            qty = str(rec.get("qty", "1")).strip()
            barcode_val = item_code if barcode_source == "item_code" else inv_no

            # Outer Border
            pdf_canvas.setLineWidth(1.5)
            pdf_canvas.setStrokeColorRGB(0.1, 0.1, 0.1)
            pdf_canvas.rect(4, 4, page_w - 8, page_h - 8, fill=0)

            # Header Banner
            header_h = 24
            pdf_canvas.setFillColorRGB(0.06, 0.09, 0.16) # Dark Navy
            pdf_canvas.rect(4, page_h - header_h - 4, page_w - 8, header_h, fill=1, stroke=0)

            pdf_canvas.setFillColorRGB(1, 1, 1)
            pdf_canvas.setFont("Helvetica-Bold", 10)
            pdf_canvas.drawString(10, page_h - 20, config.label.header_title)

            pdf_canvas.setFont("Helvetica", 7.5)
            pdf_canvas.drawRightString(page_w - 10, page_h - 20, config.label.subheader_title)

            # Top Left: Invoice Number
            pdf_canvas.setFillColorRGB(0.4, 0.45, 0.5)
            pdf_canvas.setFont("Helvetica", 6.5)
            pdf_canvas.drawString(10, page_h - 38, "INVOICE NUMBER")

            pdf_canvas.setFillColorRGB(0.05, 0.08, 0.15)
            pdf_canvas.setFont("Helvetica-Bold", 10.5)
            pdf_canvas.drawString(10, page_h - 50, inv_no)

            # Top Right: Quantity Box
            qty_w = 64
            qty_h = 28
            pdf_canvas.setFillColorRGB(0.96, 0.97, 0.99)
            pdf_canvas.setStrokeColorRGB(0.1, 0.1, 0.1)
            pdf_canvas.setLineWidth(1)
            pdf_canvas.roundRect(page_w - qty_w - 10, page_h - 58, qty_w, qty_h, 3, fill=1, stroke=1)

            pdf_canvas.setFillColorRGB(0.35, 0.4, 0.45)
            pdf_canvas.setFont("Helvetica-Bold", 6.5)
            pdf_canvas.drawCentredString(page_w - 10 - qty_w / 2, page_h - 38, "QUANTITY")

            pdf_canvas.setFillColorRGB(0.05, 0.08, 0.15)
            pdf_canvas.setFont("Helvetica-Bold", 13)
            pdf_canvas.drawCentredString(page_w - 10 - qty_w / 2, page_h - 52, f"{qty} PCS")

            # Item Code
            pdf_canvas.setFillColorRGB(0.4, 0.45, 0.5)
            pdf_canvas.setFont("Helvetica", 6.5)
            pdf_canvas.drawString(10, page_h - 66, "ITEM CODE / SKU")

            pdf_canvas.setFillColorRGB(0.05, 0.08, 0.15)
            pdf_canvas.setFont("Helvetica-Bold", 10.5)
            pdf_canvas.drawString(10, page_h - 78, item_code)

            # Divider line
            pdf_canvas.setLineWidth(0.6)
            pdf_canvas.setStrokeColorRGB(0.8, 0.85, 0.9)
            pdf_canvas.line(8, page_h - 84, page_w - 8, page_h - 84)

            # Item Description
            pdf_canvas.setFillColorRGB(0.4, 0.45, 0.5)
            pdf_canvas.setFont("Helvetica", 6.5)
            pdf_canvas.drawString(10, page_h - 94, "ITEM DESCRIPTION")

            pdf_canvas.setFillColorRGB(0.05, 0.08, 0.15)
            pdf_canvas.setFont("Helvetica-Bold", 8.5)
            clean_name = item_name if len(item_name) <= 42 else item_name[:39] + "..."
            pdf_canvas.drawString(10, page_h - 105, clean_name)

            # Divider line above Barcode
            pdf_canvas.line(8, page_h - 110, page_w - 8, page_h - 110)

            # Barcode Image embedding
            try:
                bc_bytes = BarcodeGenerator.generate_bytes(barcode_val, show_text=True)
                bc_w = page_w - 20
                bc_h = page_h - 128
                if bc_h > 20:
                    pdf_canvas.drawImage(
                        ImageReader(bc_bytes),
                        10, 10, width=bc_w, height=bc_h,
                        preserveAspectRatio=True, anchor="s"
                    )
            except Exception:
                pdf_canvas.drawString(10, 20, f"Barcode: {barcode_val}")

            pdf_canvas.showPage()

        pdf_canvas.save()
