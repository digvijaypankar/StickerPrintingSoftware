"""
Modern Graphical User Interface for Warehouse Dispatch Sticker Printing.
Built with CustomTkinter. Supports SQL Server stored procedure retrieval,
manual Excel import, interactive data grid with multi-selection checkboxes,
live sticker preview, bulk print spooling, and an in-app SQL Server configuration
dialog that persists portable settings across different PCs.
"""

import os
import threading
import tempfile
from typing import List, Dict, Any, Optional
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image, ImageTk
import customtkinter as ctk

from config import config
from database import DatabaseManager
from excel_loader import ExcelLoader
from label_designer import LabelDesigner
from printer_spooler import PrinterSpooler

# Set default CustomTkinter appearance
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")


class SQLServerConfigDialog(ctk.CTkToplevel):
    """
    Dedicated modal dialog for configuring SQL Server connection parameters.
    Allows testing connections live and saving settings to db_config.json so the .exe
    can be deployed to any workstation or warehouse PC.
    """

    def __init__(self, parent, db_manager: DatabaseManager, on_save_callback=None):
        super().__init__(parent)
        self.parent = parent
        self.db_manager = db_manager
        self.on_save_callback = on_save_callback

        self.title("SQL Server Connection Configuration")
        self.geometry("640x740")
        self.minsize(560, 640)
        self.transient(parent)
        self.grab_set()

        self._password_visible = False
        self._setup_ui()
        self._populate_fields()

    def _setup_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # Header Frame
        header = ctk.CTkFrame(self, height=70, corner_radius=0, fg_color=("#1E293B", "#0F172A"))
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            header,
            text="⚙️ SQL Server Configuration",
            font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
            text_color="#F8FAFC"
        ).pack(anchor="w", padx=20, pady=(12, 2))

        cfg_dest = str(config.get_config_filepath())
        ctk.CTkLabel(
            header,
            text=f"Configuration file: {cfg_dest}",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color="#94A3B8"
        ).pack(anchor="w", padx=20, pady=(0, 10))

        # Scrollable form container
        scroll_form = ctk.CTkScrollableFrame(self, fg_color="transparent")
        scroll_form.grid(row=1, column=0, sticky="nsew", padx=16, pady=10)
        scroll_form.grid_columnconfigure(1, weight=1)

        row = 0

        # 1. Server Address
        ctk.CTkLabel(scroll_form, text="Server / Instance:", font=ctk.CTkFont(size=12, weight="bold")).grid(row=row, column=0, sticky="w", pady=6)
        self.ent_server = ctk.CTkEntry(scroll_form, placeholder_text="e.g. DIGVIJAY-PANKAR or 192.168.1.100 or SERVER\\SQLEXPRESS", height=32)
        self.ent_server.grid(row=row, column=1, sticky="ew", padx=(10, 0), pady=6)
        row += 1

        lbl_srv_hint = ctk.CTkLabel(scroll_form, text="Enter hostname, IP address (with port e.g. 192.168.1.50,1433), or named instance", font=ctk.CTkFont(size=10), text_color="#64748B")
        lbl_srv_hint.grid(row=row, column=1, sticky="w", padx=(10, 0), pady=(0, 6))
        row += 1

        # 2. Database Name
        ctk.CTkLabel(scroll_form, text="Database Name:", font=ctk.CTkFont(size=12, weight="bold")).grid(row=row, column=0, sticky="w", pady=6)
        self.ent_database = ctk.CTkEntry(scroll_form, placeholder_text="e.g. Global_Infotech_Billing", height=32)
        self.ent_database.grid(row=row, column=1, sticky="ew", padx=(10, 0), pady=6)
        row += 1

        # 3. Authentication Mode
        ctk.CTkLabel(scroll_form, text="Authentication:", font=ctk.CTkFont(size=12, weight="bold")).grid(row=row, column=0, sticky="w", pady=6)
        self.combo_auth = ctk.CTkSegmentedButton(
            scroll_form,
            values=["SQL Server Authentication", "Windows Authentication"],
            command=self._on_auth_mode_change,
            selected_color="#2563EB"
        )
        self.combo_auth.grid(row=row, column=1, sticky="ew", padx=(10, 0), pady=6)
        row += 1

        # 4. Username
        self.lbl_user = ctk.CTkLabel(scroll_form, text="Username (UID):", font=ctk.CTkFont(size=12, weight="bold"))
        self.lbl_user.grid(row=row, column=0, sticky="w", pady=6)
        self.ent_user = ctk.CTkEntry(scroll_form, placeholder_text="e.g. BWAYS or sa", height=32)
        self.ent_user.grid(row=row, column=1, sticky="ew", padx=(10, 0), pady=6)
        row += 1

        # 5. Password
        self.lbl_pwd = ctk.CTkLabel(scroll_form, text="Password (PWD):", font=ctk.CTkFont(size=12, weight="bold"))
        self.lbl_pwd.grid(row=row, column=0, sticky="w", pady=6)
        
        pwd_frame = ctk.CTkFrame(scroll_form, fg_color="transparent")
        pwd_frame.grid(row=row, column=1, sticky="ew", padx=(10, 0), pady=6)
        pwd_frame.grid_columnconfigure(0, weight=1)

        self.ent_pwd = ctk.CTkEntry(pwd_frame, show="*", placeholder_text="Enter SQL Server password", height=32)
        self.ent_pwd.grid(row=0, column=0, sticky="ew")

        self.btn_toggle_pwd = ctk.CTkButton(pwd_frame, text="👁️", width=36, height=32, command=self._toggle_password, fg_color="#334155")
        self.btn_toggle_pwd.grid(row=0, column=1, padx=(4, 0))
        row += 1

        # 6. Stored Procedure
        ctk.CTkLabel(scroll_form, text="Stored Procedure:", font=ctk.CTkFont(size=12, weight="bold")).grid(row=row, column=0, sticky="w", pady=6)
        self.ent_sp = ctk.CTkEntry(scroll_form, placeholder_text="e.g. usp_GetRecentDirectSaleInvoices", height=32)
        self.ent_sp.grid(row=row, column=1, sticky="ew", padx=(10, 0), pady=6)
        row += 1

        lbl_sp_hint = ctk.CTkLabel(scroll_form, text="Procedure returning direct sale invoice records (InvoiceNo, ItemCode, ItemName, Qty)", font=ctk.CTkFont(size=10), text_color="#64748B")
        lbl_sp_hint.grid(row=row, column=1, sticky="w", padx=(10, 0), pady=(0, 6))
        row += 1

        # 7. Advanced Section Card
        adv_card = ctk.CTkFrame(scroll_form, corner_radius=6, fg_color="#1E293B")
        adv_card.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(10, 6))
        adv_card.grid_columnconfigure(1, weight=1)
        row += 1

        adv_row = 0
        ctk.CTkLabel(adv_card, text="Advanced Connection Options", font=ctk.CTkFont(size=12, weight="bold"), text_color="#93C5FD").grid(row=adv_row, column=0, columnspan=2, sticky="w", padx=12, pady=(10, 4))
        adv_row += 1

        # ODBC Driver selection
        ctk.CTkLabel(adv_card, text="ODBC Driver:", font=ctk.CTkFont(size=11, weight="bold")).grid(row=adv_row, column=0, sticky="w", padx=12, pady=4)
        available_drivers = DatabaseManager.get_system_drivers()
        self.combo_driver = ctk.CTkComboBox(adv_card, values=available_drivers, height=28)
        self.combo_driver.grid(row=adv_row, column=1, sticky="ew", padx=12, pady=4)
        adv_row += 1

        # Trust Certificate
        ctk.CTkLabel(adv_card, text="Trust Server Cert:", font=ctk.CTkFont(size=11, weight="bold")).grid(row=adv_row, column=0, sticky="w", padx=12, pady=4)
        self.combo_trust = ctk.CTkComboBox(adv_card, values=["yes", "no"], height=28)
        self.combo_trust.grid(row=adv_row, column=1, sticky="ew", padx=12, pady=4)
        adv_row += 1

        # Encrypt
        ctk.CTkLabel(adv_card, text="Connection Encrypt:", font=ctk.CTkFont(size=11, weight="bold")).grid(row=adv_row, column=0, sticky="w", padx=12, pady=4)
        self.combo_encrypt = ctk.CTkComboBox(adv_card, values=["optional", "yes", "no"], height=28)
        self.combo_encrypt.grid(row=adv_row, column=1, sticky="ew", padx=12, pady=4)
        adv_row += 1

        # Timeout
        ctk.CTkLabel(adv_card, text="Timeout (seconds):", font=ctk.CTkFont(size=11, weight="bold")).grid(row=adv_row, column=0, sticky="w", padx=12, pady=(4, 10))
        self.ent_timeout = ctk.CTkEntry(adv_card, height=28)
        self.ent_timeout.grid(row=adv_row, column=1, sticky="ew", padx=12, pady=(4, 10))
        adv_row += 1

        # Result box for connection test
        self.result_card = ctk.CTkFrame(scroll_form, corner_radius=6, fg_color="#0F172A")
        self.result_card.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(8, 4))
        self.result_card.grid_columnconfigure(0, weight=1)
        row += 1

        self.lbl_result = ctk.CTkLabel(
            self.result_card,
            text="Click 'Test Connection' to verify settings before saving.",
            font=ctk.CTkFont(size=11),
            text_color="#94A3B8",
            wraplength=500,
            justify="left"
        )
        self.lbl_result.grid(row=0, column=0, padx=12, pady=10, sticky="w")

        # Bottom Button Bar
        btn_bar = ctk.CTkFrame(self, height=55, corner_radius=0, fg_color=("#1E293B", "#0F172A"))
        btn_bar.grid(row=2, column=0, sticky="ew")

        ctk.CTkButton(
            btn_bar,
            text="↺ Reset Defaults",
            width=110,
            command=self._reset_defaults,
            fg_color="#475569",
            hover_color="#334155"
        ).pack(side="left", padx=(16, 6), pady=12)

        ctk.CTkButton(
            btn_bar,
            text="Cancel",
            width=90,
            command=self.destroy,
            fg_color="#334155"
        ).pack(side="left", padx=6, pady=12)

        self.btn_save = ctk.CTkButton(
            btn_bar,
            text="💾 Save & Connect",
            width=140,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._save_and_apply,
            fg_color="#2563EB",
            hover_color="#1D4ED8"
        )
        self.btn_save.pack(side="right", padx=(6, 16), pady=12)

        self.btn_test = ctk.CTkButton(
            btn_bar,
            text="🔍 Test Connection",
            width=140,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._run_connection_test,
            fg_color="#059669",
            hover_color="#047857"
        )
        self.btn_test.pack(side="right", padx=6, pady=12)

    def _populate_fields(self):
        """Loads values from active config into input fields."""
        self.ent_server.delete(0, "end")
        self.ent_server.insert(0, config.db.server)

        self.ent_database.delete(0, "end")
        self.ent_database.insert(0, config.db.database)

        self.combo_auth.set(config.db.auth_mode)
        self._on_auth_mode_change(config.db.auth_mode)

        self.ent_user.delete(0, "end")
        self.ent_user.insert(0, config.db.username)

        self.ent_pwd.delete(0, "end")
        self.ent_pwd.insert(0, config.db.password)

        self.ent_sp.delete(0, "end")
        self.ent_sp.insert(0, config.db.stored_proc)

        self.combo_driver.set(getattr(config.db, "driver", "Auto-detect") or "Auto-detect")
        self.combo_trust.set(config.db.trust_cert)
        self.combo_encrypt.set(config.db.encrypt)

        self.ent_timeout.delete(0, "end")
        self.ent_timeout.insert(0, str(config.db.timeout))

    def _on_auth_mode_change(self, mode: str):
        """Toggles username/password availability based on Windows vs SQL Authentication."""
        is_windows = "windows" in mode.lower()
        if is_windows:
            self.ent_user.configure(state="disabled")
            self.ent_pwd.configure(state="disabled")
            self.lbl_user.configure(text_color="#64748B")
            self.lbl_pwd.configure(text_color="#64748B")
        else:
            self.ent_user.configure(state="normal")
            self.ent_pwd.configure(state="normal")
            self.lbl_user.configure(text_color="#F8FAFC")
            self.lbl_pwd.configure(text_color="#F8FAFC")

    def _toggle_password(self):
        """Switches between masked and unmasked password text."""
        self._password_visible = not self._password_visible
        if self._password_visible:
            self.ent_pwd.configure(show="")
            self.btn_toggle_pwd.configure(text="🔒")
        else:
            self.ent_pwd.configure(show="*")
            self.btn_toggle_pwd.configure(text="👁️")

    def _collect_form_data(self) -> Dict[str, Any]:
        """Gathers values from UI controls."""
        try:
            t = int(self.ent_timeout.get().strip())
        except ValueError:
            t = 5

        return {
            "server": self.ent_server.get().strip(),
            "database": self.ent_database.get().strip(),
            "auth_mode": self.combo_auth.get(),
            "username": self.ent_user.get().strip(),
            "password": self.ent_pwd.get(),
            "stored_proc": self.ent_sp.get().strip() or "usp_GetRecentDirectSaleInvoices",
            "driver": self.combo_driver.get(),
            "trust_cert": self.combo_trust.get(),
            "encrypt": self.combo_encrypt.get(),
            "timeout": t
        }

    def _run_connection_test(self):
        """Executes connection test in background thread with live form inputs."""
        data = self._collect_form_data()
        self.btn_test.configure(state="disabled")
        self.lbl_result.configure(text="Testing connection to SQL Server...", text_color="#94A3B8")
        self.result_card.configure(fg_color="#0F172A")

        def test_worker():
            ok, msg = DatabaseManager.test_custom_connection(
                server=data["server"],
                database=data["database"],
                auth_mode=data["auth_mode"],
                username=data["username"],
                password=data["password"],
                timeout=data["timeout"],
                trust_cert=data["trust_cert"],
                encrypt=data["encrypt"],
                driver=data["driver"]
            )
            self.after(0, lambda: self._on_test_finished(ok, msg))

        threading.Thread(target=test_worker, daemon=True).start()

    def _on_test_finished(self, ok: bool, msg: str):
        self.btn_test.configure(state="normal")
        if ok:
            self.result_card.configure(fg_color="#064E3B") # dark green
            self.lbl_result.configure(text=f"✓ {msg}", text_color="#6EE7B7")
        else:
            self.result_card.configure(fg_color="#450A0A") # dark red
            self.lbl_result.configure(text=f"✗ {msg}", text_color="#FCA5A5")

    def _save_and_apply(self):
        """Saves settings to disk and applies them to the running app."""
        data = self._collect_form_data()
        if not data["server"]:
            messagebox.showerror("Validation Error", "Server address cannot be blank.", parent=self)
            return

        ok, msg = config.save_db_config(data)
        if not ok:
            messagebox.showerror("Save Failed", msg, parent=self)
            return

        if self.on_save_callback:
            self.on_save_callback(data)

        messagebox.showinfo(
            "Settings Saved",
            f"SQL Server configuration saved successfully!\n\n"
            f"File: {config.active_config_path}\n"
            f"Connected Server: {data['server']}\n"
            f"Database: {data['database']}",
            parent=self
        )
        self.destroy()

    def _reset_defaults(self):
        """Restores development defaults."""
        confirm = messagebox.askyesno(
            "Confirm Reset",
            "Reset all settings to default development parameters (DIGVIJAY-PANKAR)?",
            parent=self
        )
        if confirm:
            config.reset_to_defaults()
            self._populate_fields()
            self.lbl_result.configure(text="Restored default connection parameters.", text_color="#94A3B8")
            self.result_card.configure(fg_color="#0F172A")


class StickerPrintingApp(ctk.CTk):
    """Main Application Window."""

    def __init__(self):
        super().__init__()

        self.title("Warehouse Dispatch - Bulk Sticker & Label Printing System")
        self.geometry("1320x800")
        self.minsize(1050, 650)

        # Application state
        self.db_manager = DatabaseManager()
        self.all_records: List[Dict[str, Any]] = []
        self.filtered_records: List[Dict[str, Any]] = []
        self.selected_ids: set = set()
        self.active_preview_idx: int = 0
        self.current_preview_image: Optional[Image.Image] = None

        # Build UI Layout
        self._setup_layout()

        # Initialize background connection check and load printers
        self._refresh_printer_list()
        self.after(300, self._initial_load)

    # =========================================================================
    # UI SETUP & LAYOUT
    # =========================================================================

    def _setup_layout(self):
        """Constructs the application layout."""
        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._create_header_bar()
        self._create_toolbar()
        self._create_main_content()
        self._create_status_bar()

    def _create_header_bar(self):
        """Creates top application header with title and status indicators."""
        header_frame = ctk.CTkFrame(self, height=65, corner_radius=0, fg_color=("#1E293B", "#0F172A"))
        header_frame.grid(row=0, column=0, sticky="ew")
        header_frame.grid_columnconfigure(1, weight=1)

        # Title & Subtitle
        title_box = ctk.CTkFrame(header_frame, fg_color="transparent")
        title_box.grid(row=0, column=0, padx=20, pady=10, sticky="w")

        lbl_title = ctk.CTkLabel(
            title_box,
            text="WAREHOUSE DISPATCH LABEL STUDIO",
            font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
            text_color="#F8FAFC"
        )
        lbl_title.pack(anchor="w")

        lbl_sub = ctk.CTkLabel(
            title_box,
            text="Bulk Barcode Sticker Printing | Direct Invoice Entries & Excel Dispatch",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color="#94A3B8"
        )
        lbl_sub.pack(anchor="w")

        # Right-side status pills
        status_box = ctk.CTkFrame(header_frame, fg_color="transparent")
        status_box.grid(row=0, column=2, padx=20, pady=12, sticky="e")

        # Clickable Database status pill
        self.pill_db = ctk.CTkLabel(
            status_box,
            text="● SQL Server: Checking...",
            fg_color="#334155",
            corner_radius=12,
            padx=12,
            pady=4,
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#CBD5E1",
            cursor="hand2"
        )
        self.pill_db.pack(side="left", padx=6)
        self.pill_db.bind("<Button-1>", lambda e: self._open_db_settings_dialog())

        self.pill_selection = ctk.CTkLabel(
            status_box,
            text="Selected: 0 / 0",
            fg_color="#1E3A8A",
            corner_radius=12,
            padx=12,
            pady=4,
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#93C5FD"
        )
        self.pill_selection.pack(side="left", padx=6)

    def _create_toolbar(self):
        """Creates the primary workflow toolbar."""
        toolbar = ctk.CTkFrame(self, height=55, corner_radius=0, fg_color=("#334155", "#1E293B"))
        toolbar.grid(row=1, column=0, sticky="ew", padx=0, pady=(1, 0))

        # Workflow Mode Selector
        lbl_mode = ctk.CTkLabel(toolbar, text="Data Mode:", font=ctk.CTkFont(size=13, weight="bold"))
        lbl_mode.pack(side="left", padx=(15, 8), pady=10)

        self.mode_var = ctk.StringVar(value="Mode A: SQL Server")
        self.mode_segmented = ctk.CTkSegmentedButton(
            toolbar,
            values=["Mode A: SQL Server", "Mode B: Excel Import"],
            variable=self.mode_var,
            command=self._on_mode_switched,
            font=ctk.CTkFont(size=12, weight="bold"),
            selected_color="#2563EB",
            selected_hover_color="#1D4ED8"
        )
        self.mode_segmented.pack(side="left", padx=5, pady=10)

        # Action Buttons for Mode A (SQL Server)
        self.sql_actions_frame = ctk.CTkFrame(toolbar, fg_color="transparent")
        self.sql_actions_frame.pack(side="left", padx=10)

        self.btn_fetch_sql = ctk.CTkButton(
            self.sql_actions_frame,
            text="🔄 Fetch Invoices (Stored Proc)",
            command=self._fetch_sql_data,
            fg_color="#059669",
            hover_color="#047857",
            font=ctk.CTkFont(size=12, weight="bold"),
            width=210
        )
        self.btn_fetch_sql.pack(side="left", padx=4)

        self.btn_db_settings = ctk.CTkButton(
            self.sql_actions_frame,
            text="⚙️ SQL Server Config",
            command=self._open_db_settings_dialog,
            fg_color="#475569",
            hover_color="#334155",
            width=150
        )
        self.btn_db_settings.pack(side="left", padx=4)

        # Action Buttons for Mode B (Excel)
        self.excel_actions_frame = ctk.CTkFrame(toolbar, fg_color="transparent")

        self.btn_import_excel = ctk.CTkButton(
            self.excel_actions_frame,
            text="📂 Upload Excel (.xlsx)",
            command=self._import_excel_file,
            fg_color="#0284C7",
            hover_color="#0369A1",
            font=ctk.CTkFont(size=12, weight="bold"),
            width=180
        )
        self.btn_import_excel.pack(side="left", padx=4)

        self.btn_sample_excel = ctk.CTkButton(
            self.excel_actions_frame,
            text="📄 Sample Template",
            command=self._load_sample_excel,
            fg_color="#475569",
            hover_color="#334155",
            width=140
        )
        self.btn_sample_excel.pack(side="left", padx=4)

        # Selection Helpers (Right-aligned in toolbar)
        sel_frame = ctk.CTkFrame(toolbar, fg_color="transparent")
        sel_frame.pack(side="right", padx=15)

        ctk.CTkButton(sel_frame, text="Select All", width=85, command=self._select_all_rows, fg_color="#3B82F6").pack(side="left", padx=3)
        ctk.CTkButton(sel_frame, text="Deselect All", width=95, command=self._deselect_all_rows, fg_color="#64748B").pack(side="left", padx=3)
        ctk.CTkButton(sel_frame, text="Invert", width=65, command=self._invert_selection, fg_color="#64748B").pack(side="left", padx=3)

    def _create_main_content(self):
        """Constructs split-pane: Left Data Grid and Right Sticker Preview & Spooler."""
        content_frame = ctk.CTkFrame(self, fg_color="transparent")
        content_frame.grid(row=2, column=0, sticky="nsew", padx=12, pady=10)
        content_frame.grid_columnconfigure(0, weight=65)
        content_frame.grid_columnconfigure(1, weight=35)
        content_frame.grid_rowconfigure(0, weight=1)

        self._create_data_grid_panel(content_frame)
        self._create_preview_panel(content_frame)

    def _create_data_grid_panel(self, parent):
        """Creates the data grid card with search filter, treeview table, and row checkboxes."""
        grid_card = ctk.CTkFrame(parent, corner_radius=8, fg_color=("#1E293B", "#1E293B"))
        grid_card.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        grid_card.grid_rowconfigure(1, weight=1)
        grid_card.grid_columnconfigure(0, weight=1)

        search_bar = ctk.CTkFrame(grid_card, height=45, fg_color="transparent")
        search_bar.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))
        search_bar.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(search_bar, text="Filter Invoices / Items:", font=ctk.CTkFont(size=12, weight="bold")).grid(row=0, column=0, padx=(0, 8))

        self.search_entry = ctk.CTkEntry(
            search_bar,
            placeholder_text="Type Invoice No, Item Code, or Name to filter...",
            height=32
        )
        self.search_entry.grid(row=0, column=1, sticky="ew", padx=4)
        self.search_entry.bind("<KeyRelease>", self._on_filter_changed)

        ctk.CTkButton(search_bar, text="Clear", width=60, height=32, command=self._clear_filter, fg_color="#475569").grid(row=0, column=2, padx=(4, 0))

        table_container = ctk.CTkFrame(grid_card, fg_color="#0F172A", corner_radius=6)
        table_container.grid(row=1, column=0, sticky="nsew", padx=12, pady=6)
        table_container.grid_rowconfigure(0, weight=1)
        table_container.grid_columnconfigure(0, weight=1)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "StickerTreeview.Treeview",
            background="#0F172A",
            foreground="#F8FAFC",
            fieldbackground="#0F172A",
            rowheight=32,
            font=("Segoe UI", 10),
            borderwidth=0
        )
        style.configure(
            "StickerTreeview.Treeview.Heading",
            background="#1E293B",
            foreground="#93C5FD",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padding=6
        )
        style.map(
            "StickerTreeview.Treeview",
            background=[("selected", "#1D4ED8")],
            foreground=[("selected", "#FFFFFF")]
        )

        columns = ("select", "index", "invoice_no", "item_code", "item_name", "qty", "customer", "source")
        self.tree = ttk.Treeview(
            table_container,
            columns=columns,
            show="headings",
            style="StickerTreeview.Treeview",
            selectmode="browse"
        )

        self.tree.heading("select", text="[✓] Print", command=self._toggle_all_selection_header)
        self.tree.heading("index", text="#")
        self.tree.heading("invoice_no", text="Invoice Number")
        self.tree.heading("item_code", text="Item Code / SKU")
        self.tree.heading("item_name", text="Item Description")
        self.tree.heading("qty", text="Quantity (Qty)")
        self.tree.heading("customer", text="Customer / Info")
        self.tree.heading("source", text="Data Source")

        self.tree.column("select", width=80, anchor="center")
        self.tree.column("index", width=45, anchor="center")
        self.tree.column("invoice_no", width=140, anchor="w")
        self.tree.column("item_code", width=130, anchor="w")
        self.tree.column("item_name", width=240, anchor="w")
        self.tree.column("qty", width=95, anchor="center")
        self.tree.column("customer", width=140, anchor="w")
        self.tree.column("source", width=100, anchor="center")

        y_scroll = ttk.Scrollbar(table_container, orient="vertical", command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<ButtonRelease-1>", self._on_tree_click)
        self.tree.bind("<space>", self._on_tree_spacebar)
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_selection_changed)

        grid_footer = ctk.CTkFrame(grid_card, height=36, fg_color="transparent")
        grid_footer.grid(row=2, column=0, sticky="ew", padx=12, pady=(4, 8))

        self.lbl_grid_stats = ctk.CTkLabel(
            grid_footer,
            text="Ready. 0 records loaded.",
            font=ctk.CTkFont(size=12),
            text_color="#94A3B8"
        )
        self.lbl_grid_stats.pack(side="left")

        lbl_hint = ctk.CTkLabel(
            grid_footer,
            text="Tip: Click row to preview sticker. Click checkbox column or press SPACE to toggle.",
            font=ctk.CTkFont(size=11, slant="italic"),
            text_color="#64748B"
        )
        lbl_hint.pack(side="right")

    def _create_preview_panel(self, parent):
        """Creates the right-side Sticker Live Preview, Settings, and Print Spooling Panel."""
        preview_card = ctk.CTkFrame(parent, corner_radius=8, fg_color=("#1E293B", "#1E293B"))
        preview_card.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        preview_card.grid_rowconfigure(1, weight=1)
        preview_card.grid_columnconfigure(0, weight=1)

        preview_header = ctk.CTkFrame(preview_card, height=45, fg_color="transparent")
        preview_header.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 4))

        lbl_p_title = ctk.CTkLabel(
            preview_header,
            text="Sticker Live Preview",
            font=ctk.CTkFont(size=15, weight="bold"),
            text_color="#F8FAFC"
        )
        lbl_p_title.pack(side="left")

        self.lbl_preview_index = ctk.CTkLabel(
            preview_header,
            text="Item 0 of 0",
            font=ctk.CTkFont(size=11),
            text_color="#94A3B8"
        )
        self.lbl_preview_index.pack(side="right", padx=(6, 0))

        ctk.CTkButton(preview_header, text="▶", width=30, height=26, command=self._preview_next, fg_color="#334155").pack(side="right", padx=2)
        ctk.CTkButton(preview_header, text="◀", width=30, height=26, command=self._preview_prev, fg_color="#334155").pack(side="right", padx=2)

        self.preview_canvas_frame = ctk.CTkFrame(preview_card, fg_color="#0F172A", corner_radius=6)
        self.preview_canvas_frame.grid(row=1, column=0, sticky="nsew", padx=14, pady=6)
        self.preview_canvas_frame.grid_rowconfigure(0, weight=1)
        self.preview_canvas_frame.grid_columnconfigure(0, weight=1)

        self.preview_label = ctk.CTkLabel(
            self.preview_canvas_frame,
            text="[ No Sticker Selected ]\n\nLoad records and select a row to preview the live label.",
            font=ctk.CTkFont(size=13),
            text_color="#64748B"
        )
        self.preview_label.grid(row=0, column=0, padx=10, pady=10)

        controls_frame = ctk.CTkFrame(preview_card, fg_color="transparent")
        controls_frame.grid(row=2, column=0, sticky="ew", padx=14, pady=(4, 10))
        controls_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(controls_frame, text="Barcode Data:", font=ctk.CTkFont(size=12, weight="bold")).grid(row=0, column=0, sticky="w", pady=4)
        self.combo_barcode_source = ctk.CTkComboBox(
            controls_frame,
            values=["Item Code", "Invoice Number"],
            command=self._on_label_setting_changed,
            height=30
        )
        self.combo_barcode_source.set("Item Code" if config.label.barcode_source == "item_code" else "Invoice Number")
        self.combo_barcode_source.grid(row=0, column=1, sticky="ew", padx=(10, 0), pady=4)

        ctk.CTkLabel(controls_frame, text="Label Size:", font=ctk.CTkFont(size=12, weight="bold")).grid(row=1, column=0, sticky="w", pady=4)
        size_display_values = [v["name"] for v in LabelDesigner.SUPPORTED_SIZES.values()]
        self.combo_label_size = ctk.CTkComboBox(
            controls_frame,
            values=size_display_values,
            command=self._on_label_setting_changed,
            height=30
        )
        self.combo_label_size.set(LabelDesigner.SUPPORTED_SIZES["4x2.5"]["name"])
        self.combo_label_size.grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=4)

        ctk.CTkLabel(controls_frame, text="Target Printer:", font=ctk.CTkFont(size=12, weight="bold")).grid(row=2, column=0, sticky="w", pady=4)

        printer_select_frame = ctk.CTkFrame(controls_frame, fg_color="transparent")
        printer_select_frame.grid(row=2, column=1, sticky="ew", padx=(10, 0), pady=4)
        printer_select_frame.grid_columnconfigure(0, weight=1)

        self.combo_printer = ctk.CTkComboBox(printer_select_frame, values=["Detecting..."], height=30)
        self.combo_printer.grid(row=0, column=0, sticky="ew")

        ctk.CTkButton(
            printer_select_frame,
            text="🔄",
            width=32,
            height=30,
            command=self._refresh_printer_list,
            fg_color="#334155"
        ).grid(row=0, column=1, padx=(4, 0))

        sep = ctk.CTkFrame(preview_card, height=2, fg_color="#334155")
        sep.grid(row=3, column=0, sticky="ew", padx=14, pady=6)

        actions_area = ctk.CTkFrame(preview_card, fg_color="transparent")
        actions_area.grid(row=4, column=0, sticky="ew", padx=14, pady=(4, 14))

        self.btn_bulk_print = ctk.CTkButton(
            actions_area,
            text="🖨️ PRINT SELECTED LABELS (BULK)",
            command=self._execute_bulk_print,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            height=44
        )
        self.btn_bulk_print.pack(fill="x", pady=4)

        sec_buttons = ctk.CTkFrame(actions_area, fg_color="transparent")
        sec_buttons.pack(fill="x", pady=4)
        sec_buttons.grid_columnconfigure(0, weight=1)
        sec_buttons.grid_columnconfigure(1, weight=1)

        self.btn_export_pdf = ctk.CTkButton(
            sec_buttons,
            text="📄 Export PDF",
            command=self._export_to_pdf,
            fg_color="#0D9488",
            hover_color="#0F766E",
            height=34
        )
        self.btn_export_pdf.grid(row=0, column=0, sticky="ew", padx=(0, 4))

        self.btn_test_print = ctk.CTkButton(
            sec_buttons,
            text="👁️ Print Single Label",
            command=self._print_single_current_label,
            fg_color="#475569",
            hover_color="#334155",
            height=34
        )
        self.btn_test_print.grid(row=0, column=1, sticky="ew", padx=(4, 0))

    def _create_status_bar(self):
        """Creates the bottom status and progress bar."""
        self.status_frame = ctk.CTkFrame(self, height=32, corner_radius=0, fg_color=("#1E293B", "#0F172A"))
        self.status_frame.grid(row=3, column=0, sticky="ew")

        self.lbl_status = ctk.CTkLabel(
            self.status_frame,
            text="System initialized. Ready.",
            font=ctk.CTkFont(size=12),
            text_color="#94A3B8"
        )
        self.lbl_status.pack(side="left", padx=16, pady=4)

        self.progress_bar = ctk.CTkProgressBar(self.status_frame, width=200, height=12)
        self.progress_bar.set(0)

    # =========================================================================
    # CORE WORKFLOWS: DATA LOADING & SWITCHING
    # =========================================================================

    def _initial_load(self):
        """Initial connection check and default mode loading."""
        threading.Thread(target=self._test_db_and_autoload, daemon=True).start()

    def _test_db_and_autoload(self):
        """Tests SQL connection in background and loads default direct sale invoices."""
        ok, msg = self.db_manager.test_connection()
        if ok:
            self.after(0, lambda: self._update_db_status_pill(True, config.db.server))
            self.after(0, self._fetch_sql_data)
        else:
            self.after(0, lambda: self._update_db_status_pill(False, msg))
            self.after(0, lambda: self._set_status(f"SQL Server offline: {msg.splitlines()[0]}", is_error=True))
            # On another PC, prompt the operator to configure connection
            self.after(700, self._prompt_db_setup_on_startup_failure)

    def _prompt_db_setup_on_startup_failure(self):
        """Prompt shown if SQL Server is not reachable on launch (e.g. running on new PC)."""
        resp = messagebox.askyesno(
            "SQL Server Connection Needed",
            f"Could not connect to SQL Server at '{config.db.server}'.\n\n"
            f"If you are running this software on a new PC or another workstation, "
            f"you can configure the server address (IP/Instance) and credentials now.\n\n"
            f"Would you like to open SQL Server Configuration?",
            parent=self
        )
        if resp:
            self._open_db_settings_dialog()

    def _update_db_status_pill(self, connected: bool, details: str):
        if connected:
            self.pill_db.configure(
                text=f"● SQL: Connected [{config.db.server}]",
                fg_color="#065F46",
                text_color="#6EE7B7"
            )
        else:
            self.pill_db.configure(
                text="● SQL: Disconnected (Click to Config)",
                fg_color="#7F1D1D",
                text_color="#FCA5A5"
            )

    def _on_mode_switched(self, selected_mode: str):
        """Switches toolbar between SQL Server Mode and Excel Mode."""
        if selected_mode == "Mode A: SQL Server":
            self.excel_actions_frame.pack_forget()
            self.sql_actions_frame.pack(side="left", padx=10)
            self._set_status("Switched to Mode A: SQL Server Direct Sale Invoices.")
        else:
            self.sql_actions_frame.pack_forget()
            self.excel_actions_frame.pack(side="left", padx=10)
            self._set_status("Switched to Mode B: Manual Excel Import.")

    def _fetch_sql_data(self):
        """Triggers background fetch of invoices from SQL Server stored procedure."""
        self._set_status(f"Executing stored procedure '{config.db.stored_proc}' on {config.db.server}...")
        self.btn_fetch_sql.configure(state="disabled")

        def task():
            records, error = self.db_manager.fetch_recent_invoices()
            self.after(0, lambda: self._on_sql_data_received(records, error))

        threading.Thread(target=task, daemon=True).start()

    def _on_sql_data_received(self, records: List[Dict[str, Any]], error: Optional[str]):
        """Callback when SQL stored procedure completes."""
        self.btn_fetch_sql.configure(state="normal")
        if error:
            self._set_status(f"Database Error: {error}", is_error=True)
            open_cfg = messagebox.askyesno(
                "SQL Server Stored Procedure Error",
                f"Failed to fetch invoices from SQL Server.\n\n"
                f"Server: {config.db.server}\n"
                f"Database: {config.db.database}\n"
                f"Stored Procedure: {config.db.stored_proc}\n\n"
                f"Error Details:\n{error}\n\n"
                f"Would you like to open SQL Server Configuration to check your settings?",
                parent=self
            )
            if open_cfg:
                self._open_db_settings_dialog()
            return

        self.all_records = records
        self.selected_ids = {r["id"] for r in records}
        self._apply_filter_and_populate()
        self._set_status(f"Successfully retrieved {len(records)} direct sale invoice entries from SQL Server [{config.db.server}].")

    def _import_excel_file(self):
        """Opens file dialog and loads an Excel spreadsheet."""
        file_path = filedialog.askopenfilename(
            title="Select Dispatch Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")]
        )
        if not file_path:
            return

        self._load_excel_path(file_path)

    def _load_sample_excel(self):
        """Loads the pre-generated sample Excel template from workspace."""
        sample_path = os.path.join(os.path.dirname(__file__), "sample_dispatch_data.xlsx")
        if os.path.exists(sample_path):
            self._load_excel_path(sample_path)
        else:
            messagebox.showinfo("Sample Template", f"Sample file not found at: {sample_path}", parent=self)

    def _load_excel_path(self, file_path: str):
        """Processes an Excel file with error handling."""
        self._set_status(f"Parsing Excel file '{os.path.basename(file_path)}'...")
        records, error = ExcelLoader.load_excel(file_path)

        if error:
            self._set_status("Excel import failed.", is_error=True)
            messagebox.showerror(
                "Excel Import Error",
                f"Unable to import Excel data:\n\n{error}",
                parent=self
            )
            return

        self.all_records = records
        self.selected_ids = {r["id"] for r in records}
        self._apply_filter_and_populate()
        self._set_status(f"Loaded {len(records)} records from '{os.path.basename(file_path)}'.")

    # =========================================================================
    # DATA GRID POPULATION & SELECTION MANAGEMENT
    # =========================================================================

    def _apply_filter_and_populate(self):
        """Filters records according to search text and refreshes treeview."""
        query = self.search_entry.get().strip().lower()
        if not query:
            self.filtered_records = list(self.all_records)
        else:
            self.filtered_records = [
                r for r in self.all_records
                if query in str(r.get("invoice_no", "")).lower()
                or query in str(r.get("item_code", "")).lower()
                or query in str(r.get("item_name", "")).lower()
                or query in str(r.get("customer_name", "")).lower()
            ]

        for item in self.tree.get_children():
            self.tree.delete(item)

        for idx, rec in enumerate(self.filtered_records, start=1):
            rec_id = rec["id"]
            is_selected = rec_id in self.selected_ids
            check_mark = "  ☑" if is_selected else "  ☐"

            self.tree.insert(
                "",
                "end",
                iid=str(rec_id),
                values=(
                    check_mark,
                    idx,
                    rec.get("invoice_no", ""),
                    rec.get("item_code", ""),
                    rec.get("item_name", ""),
                    rec.get("qty", 1),
                    rec.get("customer_name", "-"),
                    rec.get("source", "")
                )
            )

        total_qty = sum([r.get("qty", 0) for r in self.all_records if r["id"] in self.selected_ids])
        self.lbl_grid_stats.configure(
            text=f"Showing {len(self.filtered_records)} of {len(self.all_records)} records | Selected: {len(self.selected_ids)} items (Total Qty: {total_qty})"
        )
        self.pill_selection.configure(
            text=f"Selected: {len(self.selected_ids)} / {len(self.all_records)}"
        )

        if self.filtered_records:
            self.active_preview_idx = 0
            self._update_preview()
        else:
            self._clear_preview()

    def _on_filter_changed(self, event=None):
        self._apply_filter_and_populate()

    def _clear_filter(self):
        self.search_entry.delete(0, "end")
        self._apply_filter_and_populate()

    def _on_tree_click(self, event):
        """Handles clicks on treeview cells (specifically the Checkbox column)."""
        region = self.tree.identify_region(event.x, event.y)
        if region not in ("cell", "tree"):
            return

        column = self.tree.identify_column(event.x)
        row_id_str = self.tree.identify_row(event.y)
        if not row_id_str:
            return

        rec_id = int(row_id_str)

        if column == "#1":
            self._toggle_selection_for_id(rec_id)

        self._set_active_preview_by_id(rec_id)

    def _on_tree_spacebar(self, event):
        selection = self.tree.selection()
        if not selection:
            return
        for row_id_str in selection:
            rec_id = int(row_id_str)
            self._toggle_selection_for_id(rec_id)

    def _on_tree_selection_changed(self, event):
        selection = self.tree.selection()
        if not selection:
            return
        rec_id = int(selection[0])
        self._set_active_preview_by_id(rec_id)

    def _toggle_selection_for_id(self, rec_id: int):
        if rec_id in self.selected_ids:
            self.selected_ids.remove(rec_id)
            new_mark = "  ☐"
        else:
            self.selected_ids.add(rec_id)
            new_mark = "  ☑"

        if self.tree.exists(str(rec_id)):
            current_vals = list(self.tree.item(str(rec_id), "values"))
            current_vals[0] = new_mark
            self.tree.item(str(rec_id), values=current_vals)

        total_qty = sum([r.get("qty", 0) for r in self.all_records if r["id"] in self.selected_ids])
        self.pill_selection.configure(text=f"Selected: {len(self.selected_ids)} / {len(self.all_records)}")
        self.lbl_grid_stats.configure(
            text=f"Showing {len(self.filtered_records)} of {len(self.all_records)} records | Selected: {len(self.selected_ids)} items (Total Qty: {total_qty})"
        )

    def _select_all_rows(self):
        for r in self.filtered_records:
            self.selected_ids.add(r["id"])
        self._apply_filter_and_populate()

    def _deselect_all_rows(self):
        self.selected_ids.clear()
        self._apply_filter_and_populate()

    def _invert_selection(self):
        for r in self.filtered_records:
            rid = r["id"]
            if rid in self.selected_ids:
                self.selected_ids.remove(rid)
            else:
                self.selected_ids.add(rid)
        self._apply_filter_and_populate()

    def _toggle_all_selection_header(self):
        if len(self.selected_ids) == len(self.filtered_records):
            self._deselect_all_rows()
        else:
            self._select_all_rows()

    # =========================================================================
    # LIVE STICKER PREVIEW & RENDERING
    # =========================================================================

    def _set_active_preview_by_id(self, rec_id: int):
        for idx, r in enumerate(self.filtered_records):
            if r["id"] == rec_id:
                self.active_preview_idx = idx
                self._update_preview()
                break

    def _preview_next(self):
        if not self.filtered_records:
            return
        self.active_preview_idx = (self.active_preview_idx + 1) % len(self.filtered_records)
        self._update_preview()
        active_rec = self.filtered_records[self.active_preview_idx]
        self.tree.selection_set(str(active_rec["id"]))
        self.tree.see(str(active_rec["id"]))

    def _preview_prev(self):
        if not self.filtered_records:
            return
        self.active_preview_idx = (self.active_preview_idx - 1) % len(self.filtered_records)
        self._update_preview()
        active_rec = self.filtered_records[self.active_preview_idx]
        self.tree.selection_set(str(active_rec["id"]))
        self.tree.see(str(active_rec["id"]))

    def _on_label_setting_changed(self, choice=None):
        self._update_preview()

    def _get_active_size_key(self) -> str:
        choice = self.combo_label_size.get()
        for k, v in LabelDesigner.SUPPORTED_SIZES.items():
            if v["name"] == choice:
                return k
        return "4x2.5"

    def _get_active_barcode_source(self) -> str:
        return "item_code" if self.combo_barcode_source.get() == "Item Code" else "invoice_no"

    def _update_preview(self):
        """Renders and displays the sticker preview on the right panel."""
        if not self.filtered_records or self.active_preview_idx >= len(self.filtered_records):
            self._clear_preview()
            return

        rec = self.filtered_records[self.active_preview_idx]
        self.lbl_preview_index.configure(text=f"Item {self.active_preview_idx + 1} of {len(self.filtered_records)}")

        size_key = self._get_active_size_key()
        barcode_source = self._get_active_barcode_source()

        try:
            label_img = LabelDesigner.render_label_image(
                rec,
                size_key=size_key,
                barcode_source=barcode_source,
                dpi=203
            )
            self.current_preview_image = label_img

            target_w = 410
            aspect = label_img.width / label_img.height
            target_h = int(target_w / aspect)

            preview_scaled = label_img.resize((target_w, target_h), Image.Resampling.LANCZOS)
            ctk_img = ctk.CTkImage(light_image=preview_scaled, dark_image=preview_scaled, size=(target_w, target_h))
            self.preview_label.configure(image=ctk_img, text="")
            self.preview_label.image = ctk_img

        except Exception as e:
            self.preview_label.configure(image=None, text=f"Preview Render Error:\n{str(e)}")

    def _clear_preview(self):
        self.preview_label.configure(image=None, text="[ No Sticker Selected ]\n\nLoad records and select a row to preview.")
        self.lbl_preview_index.configure(text="Item 0 of 0")

    # =========================================================================
    # PRINT SPOOLING & PDF GENERATION
    # =========================================================================

    def _refresh_printer_list(self):
        """Scans Windows spooler for all installed printers."""
        printers = PrinterSpooler.get_printers()
        default_printer = PrinterSpooler.get_default_printer()
        self.combo_printer.configure(values=printers)
        if default_printer in printers:
            self.combo_printer.set(default_printer)
        elif printers:
            self.combo_printer.set(printers[0])

    def _get_selected_records(self) -> List[Dict[str, Any]]:
        return [r for r in self.all_records if r["id"] in self.selected_ids]

    def _execute_bulk_print(self):
        """Executes batch printing of all selected stickers to the chosen printer."""
        selected_recs = self._get_selected_records()
        if not selected_recs:
            messagebox.showwarning("No Rows Selected", "Please select at least one row via checkboxes before printing.", parent=self)
            return

        target_printer = self.combo_printer.get()
        size_key = self._get_active_size_key()
        barcode_source = self._get_active_barcode_source()
        total_labels = len(selected_recs)

        confirm = messagebox.askyesno(
            "Confirm Bulk Print",
            f"Are you ready to send {total_labels} sticker(s) to:\n\n"
            f"Printer: '{target_printer}'\n"
            f"Label Size: {self.combo_label_size.get()}\n"
            f"Barcode Data: {self.combo_barcode_source.get()}\n\n"
            f"Proceed with print spooling?",
            parent=self
        )
        if not confirm:
            return

        self.btn_bulk_print.configure(state="disabled")
        self.progress_bar.pack(side="right", padx=16, pady=6)
        self.progress_bar.set(0)

        def print_worker():
            def progress(current, total, status_msg):
                val = current / max(1, total)
                self.after(0, lambda: self.progress_bar.set(val))
                self.after(0, lambda: self._set_status(status_msg))

            successes, error_count, errors = PrinterSpooler.bulk_print_records(
                selected_recs,
                printer_name=target_printer,
                size_key=size_key,
                barcode_source=barcode_source,
                progress_callback=progress
            )

            self.after(0, lambda: self._on_bulk_print_completed(successes, error_count, errors, target_printer))

        threading.Thread(target=print_worker, daemon=True).start()

    def _on_bulk_print_completed(self, successes: int, error_count: int, errors: List[str], printer_name: str):
        self.btn_bulk_print.configure(state="normal")
        self.progress_bar.pack_forget()

        if error_count == 0:
            self._set_status(f"Bulk Print Complete: Successfully spooled {successes} stickers to '{printer_name}'.")
            messagebox.showinfo(
                "Bulk Printing Successful",
                f"Successfully sent all {successes} stickers to printer:\n\n'{printer_name}'",
                parent=self
            )
        else:
            err_summary = "\n".join(errors[:5])
            if len(errors) > 5:
                err_summary += f"\n...and {len(errors) - 5} more errors."
            self._set_status(f"Bulk print completed with {error_count} error(s).", is_error=True)
            messagebox.showwarning(
                "Printing Finished with Warnings",
                f"Spooled {successes} stickers successfully.\n"
                f"Failed on {error_count} stickers.\n\n"
                f"Error Details:\n{err_summary}",
                parent=self
            )

    def _print_single_current_label(self):
        """Prints only the currently previewed single sticker."""
        if not self.filtered_records or self.active_preview_idx >= len(self.filtered_records):
            messagebox.showwarning("No Item", "Please select a record to print.", parent=self)
            return

        rec = self.filtered_records[self.active_preview_idx]
        target_printer = self.combo_printer.get()
        size_key = self._get_active_size_key()
        barcode_source = self._get_active_barcode_source()

        img = LabelDesigner.render_label_image(rec, size_key=size_key, barcode_source=barcode_source)
        ok, msg = PrinterSpooler.print_image_gdi(img, printer_name=target_printer, job_name=f"Single_{rec.get('invoice_no')}")

        if ok:
            messagebox.showinfo("Single Print Spooled", f"Single sticker ({rec.get('invoice_no')}) spooled to '{target_printer}'.", parent=self)
            self._set_status(f"Single label spooled to '{target_printer}'.")
        else:
            messagebox.showerror("Print Failed", f"Failed to print single label:\n\n{msg}", parent=self)
            self._set_status("Print failed.", is_error=True)

    def _export_to_pdf(self):
        """Generates a multi-page PDF containing all selected stickers."""
        selected_recs = self._get_selected_records()
        if not selected_recs:
            messagebox.showwarning("No Rows Selected", "Please select at least one row via checkboxes before exporting.", parent=self)
            return

        file_path = filedialog.asksaveasfilename(
            title="Save Stickers as PDF",
            defaultextension=".pdf",
            filetypes=[("PDF Document", "*.pdf")]
        )
        if not file_path:
            return

        size_key = self._get_active_size_key()
        barcode_source = self._get_active_barcode_source()

        try:
            LabelDesigner.generate_batch_pdf(
                selected_recs,
                output_path=file_path,
                size_key=size_key,
                barcode_source=barcode_source
            )
            self._set_status(f"Exported {len(selected_recs)} stickers to PDF: '{os.path.basename(file_path)}'")

            open_now = messagebox.askyesno(
                "PDF Export Complete",
                f"Successfully generated PDF with {len(selected_recs)} labels:\n\n{file_path}\n\nWould you like to open it now?",
                parent=self
            )
            if open_now:
                os.startfile(file_path)
        except Exception as e:
            self._set_status("PDF export failed.", is_error=True)
            messagebox.showerror("PDF Export Error", f"Failed to generate PDF:\n\n{str(e)}", parent=self)

    # =========================================================================
    # SQL SERVER SETTINGS DIALOG INTEGRATION
    # =========================================================================

    def _open_db_settings_dialog(self):
        """Opens the full SQL Server Configuration dialog."""
        SQLServerConfigDialog(self, self.db_manager, on_save_callback=self._on_db_settings_saved)

    def _on_db_settings_saved(self, new_data: Dict[str, Any]):
        """Callback invoked when user saves SQL configuration."""
        self.db_manager.reload_config()
        self._update_db_status_pill(True, config.db.server)
        self._set_status(f"SQL Server settings saved for [{config.db.server}]. Fetching invoice data...")
        self._fetch_sql_data()

    def _set_status(self, text: str, is_error: bool = False):
        color = "#F87171" if is_error else "#94A3B8"
        self.lbl_status.configure(text=text, text_color=color)


def run_app():
    """Application launcher."""
    app = StickerPrintingApp()
    app.mainloop()


if __name__ == "__main__":
    run_app()
