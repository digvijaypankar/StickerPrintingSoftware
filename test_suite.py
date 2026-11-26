"""
Automated End-to-End Test Suite for Sticker Printing Software.
Validates Database connection, Stored Procedure, Excel Loader,
Barcode Generator, Label Designer, and Printer Spooler.
"""

import os
import unittest
from config import config
from database import DatabaseManager
from excel_loader import ExcelLoader
from barcode_generator import BarcodeGenerator
from label_designer import LabelDesigner
from printer_spooler import PrinterSpooler


class TestStickerPrintingSystem(unittest.TestCase):

    def test_01_config_loading(self):
        """Verifies environment credentials load correctly."""
        self.assertEqual(config.db.server, "DIGVIJAY-PANKAR")
        self.assertEqual(config.db.username, "BWAYS")
        self.assertEqual(config.db.password, "DONTSHARE%#")
        print("\n[PASS] Config loading verified.")

    def test_02_database_connection(self):
        """Tests live SQL Server connection."""
        db = DatabaseManager()
        ok, msg = db.test_connection()
        self.assertTrue(ok, f"Database connection failed: {msg}")
        print(f"[PASS] SQL Server connection verified: {msg.splitlines()[0]}")

    def test_03_stored_procedure_execution(self):
        """Tests fetching records from stored procedure."""
        db = DatabaseManager()
        recs, err = db.fetch_recent_invoices(top_count=5)
        self.assertIsNone(err, f"Stored procedure returned error: {err}")
        self.assertGreater(len(recs), 0, "No records returned from stored procedure")
        first = recs[0]
        self.assertIn("invoice_no", first)
        self.assertIn("item_code", first)
        self.assertIn("item_name", first)
        self.assertIn("qty", first)
        print(f"[PASS] Stored procedure returned {len(recs)} records. Sample: {first['invoice_no']} - {first['item_code']}")

    def test_04_excel_loading_and_validation(self):
        """Tests Excel parsing and column mapping."""
        sample_path = os.path.join(os.path.dirname(__file__), "sample_dispatch_data.xlsx")
        self.assertTrue(os.path.exists(sample_path), "sample_dispatch_data.xlsx missing")
        recs, err = ExcelLoader.load_excel(sample_path)
        self.assertIsNone(err, f"Excel parsing error: {err}")
        self.assertGreater(len(recs), 0)
        self.assertEqual(recs[0]["invoice_no"], "INV-2026-1001")
        print(f"[PASS] Excel loader parsed {len(recs)} rows successfully.")

    def test_05_barcode_generation(self):
        """Tests Code 128 barcode creation."""
        img = BarcodeGenerator.generate_image("ITM-PUMP-01", target_size=(400, 100))
        self.assertEqual(img.size, (400, 100))
        print("[PASS] Code 128 barcode generated successfully.")

    def test_06_label_designer_image_and_pdf(self):
        """Tests rendering label image and multi-page PDF."""
        rec = {
            "invoice_no": "INV-2026-9001",
            "item_code": "ITM-PUMP-01",
            "item_name": "Submersible Monobloc Pump 1.5HP",
            "qty": 15
        }
        # Image preview
        img = LabelDesigner.render_label_image(rec, size_key="4x2.5", barcode_source="item_code")
        self.assertGreater(img.width, 500)
        self.assertGreater(img.height, 300)

        # PDF generation
        out_pdf = os.path.join(os.path.dirname(__file__), "test_suite_labels.pdf")
        LabelDesigner.generate_batch_pdf([rec, rec], out_pdf, size_key="4x2.5")
        self.assertTrue(os.path.exists(out_pdf))
        self.assertGreater(os.path.getsize(out_pdf), 1000)
        print(f"[PASS] Label Designer generated image ({img.size}) and multi-page PDF successfully.")

    def test_07_printer_spooler_enumeration(self):
        """Tests printer detection."""
        printers = PrinterSpooler.get_printers()
        self.assertIsInstance(printers, list)
        self.assertGreater(len(printers), 0)
        default_p = PrinterSpooler.get_default_printer()
        print(f"[PASS] Printer Spooler detected {len(printers)} printers. Default: '{default_p}'")


if __name__ == "__main__":
    unittest.main()
