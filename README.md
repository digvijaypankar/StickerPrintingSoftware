# Warehouse Dispatch Bulk Sticker & Label Printing Software

A modern Python desktop application built with **CustomTkinter** for high-throughput warehouse dispatch sticker and barcode label printing.

Supports direct live synchronization with **Microsoft SQL Server** stored procedures as well as manual **Excel (.xlsx)** imports, featuring interactive row multi-selection, real-time scannable barcode generation (Code 128), live visual print previews, PDF export via ReportLab, and direct Windows GDI thermal print spooling.

---

## 🚀 Key Features

* **In-App SQL Server Configuration (Cross-PC Deployment)**:
  * Full GUI configuration dialog accessible via the top toolbar or by clicking the SQL status pill.
  * Supports both **SQL Server Authentication** (`UID` + `PWD`) and **Windows Authentication** (`Trusted_Connection=yes`).
  * Live **"Test Connection"** diagnostic button before saving.
  * Persists configuration to a portable `db_config.json` next to the executable, or in `%APPDATA%\StickerPrintingSoftware\db_config.json` if run from protected folders.
  * When launched on a new PC where the server is not reachable, automatically prompts the operator to configure the connection.
* **Dual Data Workflows**:
  * **Mode A: SQL Server (Live Invoices)**: Executes stored procedures (`usp_GetRecentDirectSaleInvoices`) to fetch direct sales entries in real time.
  * **Mode B: Manual Excel Import**: Parses `.xlsx` files using `pandas` / `openpyxl` and maps variable column headers automatically.
* **Interactive Data Grid (Table)**:
  * Checkbox column on every row for fast batch selection.
  * Real-time search filter across Invoice Number, Item Code, Item Name, and Customer.
  * Selection helper controls: `Select All`, `Deselect All`, `Invert Selection`.
  * Click any row to instantly see its live sticker preview in the side panel.
* **High-Clarity Label Design (Code 128 Barcodes)**:
  * Dynamic data points: **Invoice Number**, **Item Code**, **Item Name**, **Quantity (Qty)**, and a **Code 128 Scannable Barcode**.
  * Switchable barcode encoding: encodes either **Item Code** or **Invoice Number**.
  * Multiple standard label dimensions: `4.0" x 2.5"` (Standard Thermal), `4.0" x 2.0"`, `4.0" x 3.0"`, `4.0" x 6.0"`.
* **Live Print Preview**:
  * Real-time 203 DPI canvas showing exactly how the printed label will look before spooling.
  * Pagination arrows (`◀ Prev`, `Next ▶`) to inspect individual stickers in a batch.
* **Dual Print Spooling Engine**:
  * **Direct Windows GDI Printing**: Natively prints rendered label bitmaps directly to Windows thermal printer device contexts (`win32ui` / `win32print`) without needing Adobe Acrobat or third-party PDF viewers.
  * **Multi-Page PDF Generation**: Exports selected stickers as single-page labels via `reportlab` for archiving or PDF printing.
* **Standalone Executable (.exe)**:
  * Compiled standalone executable ready for distribution to other workstations.

---

## 📦 Deployment to Other PCs (Standalone .EXE)

You can run this application on any other Windows PC without installing Python:

1. **Copy the Executable**:
   Copy [`dist\WarehouseStickerPrinter.exe`](file:///d:/Digvijay/StickerPrintingSoftware/dist/WarehouseStickerPrinter.exe) to any folder or USB drive.
2. **Run on Target PC**:
   Double-click `WarehouseStickerPrinter.exe`.
3. **Configure SQL Server**:
   * If the host server is not reachable, the app will automatically prompt you to configure the connection.
   * Or click the **"⚙️ SQL Server Config"** button (or click the green/red SQL status pill in the top-right header).
   * Enter the host server's IP address (e.g., `192.168.1.50`, `192.168.1.50,1433`) or machine name, select Authentication mode, enter credentials, and click **"Test Connection"**.
   * Click **"Save & Connect"**. The application saves the settings into a portable `db_config.json` file next to the `.exe` and loads the invoice data immediately!

---

## 🔨 Rebuilding the Standalone .EXE

To rebuild the executable after any code changes, double-click [`build_exe.bat`](file:///d:/Digvijay/StickerPrintingSoftware/build_exe.bat) or run:

```powershell
pyinstaller StickerPrintingSoftware.spec --noconfirm --clean
```

The resulting binary is generated at:
`d:\Digvijay\StickerPrintingSoftware\dist\WarehouseStickerPrinter.exe`

---

## 📁 Project Structure

```text
d:\Digvijay\StickerPrintingSoftware\
├── dist\
│   └── WarehouseStickerPrinter.exe   # Compiled Standalone Windows Executable
├── build_exe.bat                     # 1-click batch script to rebuild the .exe
├── StickerPrintingSoftware.spec      # PyInstaller spec file bundling assets
├── db_config.json                    # Portable persisted SQL configuration
├── .env                              # Development environment fallback credentials
├── config.py                         # Configuration loader with JSON persistence
├── database.py                       # SQL Server manager, testing, & stored proc executor
├── excel_loader.py                   # Excel parsing (pandas/openpyxl) & column mapping
├── barcode_generator.py              # Code 128 barcode engine using python-barcode & PIL
├── label_designer.py                 # High-DPI sticker renderer & ReportLab PDF generator
├── printer_spooler.py                # Windows GDI / Shell spooler & printer enumeration
├── gui.py                            # CustomTkinter GUI + SQL Server Config Dialog
├── main.py                           # Application bootstrap & dependency verifier
├── sample_dispatch_data.xlsx         # Ready-to-use Excel test file
├── create_database_objects.sql       # SQL Server schema & stored procedure creation script
├── requirements.txt                  # Pip dependency manifest
├── run_app.bat                       # Windows batch launcher (Python mode)
└── README.md                         # Documentation
```
