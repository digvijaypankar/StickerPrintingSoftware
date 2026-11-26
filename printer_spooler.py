"""
Printer spooling module for Windows thermal and document printers.
Handles printer enumeration, native GDI bitmap printing via win32ui,
and PDF spooling via Windows Shell.
"""

import os
import sys
import tempfile
from typing import List, Tuple, Optional, Callable, Dict, Any
from PIL import Image, ImageWin

from label_designer import LabelDesigner
from config import config

# Windows-specific printing modules
try:
    import win32print
    import win32ui
    import win32api
    import win32con
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False


class PrinterSpooler:
    """Manages Windows print spooling for stickers and dispatch labels."""

    @classmethod
    def get_printers(cls) -> List[str]:
        """Returns a list of all local and network printer names installed on Windows."""
        if not WIN32_AVAILABLE:
            return ["Default System Printer (Simulated)"]

        try:
            flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            printers = win32print.EnumPrinters(flags)
            printer_names = [p[2] for p in printers]
            return printer_names if printer_names else ["No Printers Found"]
        except Exception as e:
            return [f"Printer Detection Error: {e}"]

    @classmethod
    def get_default_printer(cls) -> str:
        """Retrieves the default Windows printer name."""
        if config.label.default_printer:
            return config.label.default_printer

        if not WIN32_AVAILABLE:
            return "Default System Printer"

        try:
            return win32print.GetDefaultPrinter()
        except Exception:
            printers = cls.get_printers()
            return printers[0] if printers else "Default Printer"

    @classmethod
    def print_image_gdi(cls, img: Image.Image, printer_name: Optional[str] = None, job_name: str = "Sticker Label") -> Tuple[bool, str]:
        """
        Natively prints a PIL Image directly onto a Windows printer Device Context.
        Does not require Adobe Acrobat or external PDF viewers.
        Ideal for thermal sticker rolls (Zebra, TVS, TSC, Brother, Rollo, etc.).
        """
        if not WIN32_AVAILABLE:
            return False, "win32print / pywin32 is not installed or available on this system."

        target_printer = printer_name or cls.get_default_printer()
        hprinter = None
        hdc = None

        try:
            # Open printer handle
            hprinter = win32print.OpenPrinter(target_printer)
            
            # Create a device context for the printer
            hdc = win32ui.CreateDC()
            hdc.CreatePrinterDC(target_printer)
            
            # Query printer physical printable area
            printable_w = hdc.GetDeviceCaps(win32con.HORZRES)
            printable_h = hdc.GetDeviceCaps(win32con.VERTRES)
            dpi_x = hdc.GetDeviceCaps(win32con.LOGPIXELSX)
            dpi_y = hdc.GetDeviceCaps(win32con.LOGPIXELSY)

            # Start document and page
            hdc.StartDoc(job_name)
            hdc.StartPage()

            # Ensure image is in RGB mode
            if img.mode != "RGB":
                img = img.convert("RGB")

            # Calculate scaling to fit the printable area or match label aspect ratio
            img_w, img_h = img.size
            aspect = img_w / img_h

            target_w = printable_w
            target_h = int(target_w / aspect)
            if target_h > printable_h:
                target_h = printable_h
                target_w = int(target_h * aspect)

            # Center on the page/label
            x_offset = max(0, (printable_w - target_w) // 2)
            y_offset = max(0, (printable_h - target_h) // 2)

            # Draw the image using ImageWin.Dib directly into the GDI device context
            dib = ImageWin.Dib(img)
            dib.draw(hdc.GetHandleOutput(), (x_offset, y_offset, x_offset + target_w, y_offset + target_h))

            # Finish page and document
            hdc.EndPage()
            hdc.EndDoc()

            return True, f"Print job sent successfully to '{target_printer}'."

        except Exception as e:
            return False, f"Failed to print to '{target_printer}':\n{str(e)}"
        finally:
            if hdc:
                try:
                    hdc.DeleteDC()
                except Exception:
                    pass
            if hprinter:
                try:
                    win32print.ClosePrinter(hprinter)
                except Exception:
                    pass

    @classmethod
    def print_pdf_spool(cls, pdf_path: str, printer_name: Optional[str] = None) -> Tuple[bool, str]:
        """
        Sends a generated PDF to the target printer via Windows ShellExecute.
        """
        if not os.path.exists(pdf_path):
            return False, f"PDF file not found: {pdf_path}"

        target_printer = printer_name or cls.get_default_printer()

        try:
            # Use Windows ShellExecute 'printto' verb
            win32api.ShellExecute(
                0,
                "printto",
                pdf_path,
                f'"{target_printer}"',
                ".",
                0
            )
            return True, f"PDF spool job queued to '{target_printer}'."
        except Exception as e:
            return False, f"Windows PDF Print Error:\n{str(e)}"

    @classmethod
    def bulk_print_records(
        cls,
        records: List[Dict[str, Any]],
        printer_name: Optional[str] = None,
        size_key: str = "4x2.5",
        barcode_source: str = "item_code",
        progress_callback: Optional[Callable[[int, int, str], None]] = None
    ) -> Tuple[int, int, List[str]]:
        """
        Loops through selected records and prints stickers in bulk.
        Returns: (success_count, error_count, list_of_errors)
        """
        target_printer = printer_name or cls.get_default_printer()
        total = len(records)
        successes = 0
        errors: List[str] = []

        for idx, rec in enumerate(records, start=1):
            inv_no = rec.get("invoice_no", f"REC-{idx}")
            item_code = rec.get("item_code", "SKU")
            
            if progress_callback:
                progress_callback(idx, total, f"Printing {idx}/{total}: {inv_no} ({item_code})")

            try:
                # Render label image
                label_img = LabelDesigner.render_label_image(
                    rec,
                    size_key=size_key,
                    barcode_source=barcode_source
                )
                
                # Spool to printer
                ok, msg = cls.print_image_gdi(
                    label_img,
                    printer_name=target_printer,
                    job_name=f"Sticker_{inv_no}_{item_code}"
                )
                if ok:
                    successes += 1
                else:
                    errors.append(f"Row {idx} ({inv_no}): {msg}")
            except Exception as e:
                errors.append(f"Row {idx} ({inv_no}): {str(e)}")

        return successes, len(errors), errors
