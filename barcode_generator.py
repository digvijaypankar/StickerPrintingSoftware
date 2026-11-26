"""
Barcode generation module using python-barcode (Code 128 standard).
Produces high-resolution barcodes for UI preview, raster printing, and PDF rendering.
"""

import io
from typing import Optional, Tuple
from PIL import Image
import barcode
from barcode.writer import ImageWriter


class BarcodeGenerator:
    """Generates Code 128 barcodes with scannable contrast and clear typography."""

    @staticmethod
    def sanitize_input(value: str, max_length: int = 40) -> str:
        """Sanitizes text for Code 128 (printable ASCII characters)."""
        if not value:
            return "UNKNOWN"
        # Keep only ASCII printable characters (32 to 126)
        cleaned = "".join([c for c in str(value).strip() if 32 <= ord(c) <= 126])
        if not cleaned:
            return "UNKNOWN"
        return cleaned[:max_length]

    @classmethod
    def generate_image(
        cls,
        data: str,
        target_size: Optional[Tuple[int, int]] = None,
        module_width: float = 0.35,
        module_height: float = 14.0,
        show_text: bool = True,
        font_size: int = 11
    ) -> Image.Image:
        """
        Generates a Code 128 barcode as a PIL Image.
        :param data: The string to encode (Item Code or Invoice Number)
        :param target_size: Optional (width, height) to resize for UI or thermal output
        :param module_width: Barcode bar width multiplier
        :param module_height: Barcode bar height in mm
        :param show_text: Whether to print human-readable text beneath the bars
        :param font_size: Font size for the text below the barcode
        """
        clean_data = cls.sanitize_input(data)
        code128_cls = barcode.get_barcode_class("code128")

        writer = ImageWriter()
        writer.set_options({
            "module_width": module_width,
            "module_height": module_height,
            "font_size": font_size,
            "text_distance": 3.5,
            "quiet_zone": 2.0,
            "write_text": show_text
        })

        # Render barcode to in-memory PIL image
        bc = code128_cls(clean_data, writer=writer)
        raw_img = bc.render()

        if target_size:
            # High-quality Lanczos resampling
            return raw_img.resize(target_size, Image.Resampling.LANCZOS)
        return raw_img

    @classmethod
    def generate_bytes(cls, data: str, show_text: bool = True) -> io.BytesIO:
        """Returns in-memory BytesIO containing the barcode PNG."""
        img = cls.generate_image(data, show_text=show_text)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        return buf
