"""
Configuration module for Sticker Printing Software.
Supports both development environment and standalone frozen .exe on client PCs.
Persists database configuration in a portable db_config.json next to the executable,
or in %APPDATA%/StickerPrintingSoftware/db_config.json if running from a protected path.
"""

import os
import sys
import json
from pathlib import Path
from dataclasses import dataclass, asdict, field
from typing import Dict, Any, Tuple, Optional


def get_base_dir() -> Path:
    """Returns the base application directory (next to .exe when frozen)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


@dataclass
class DatabaseConfig:
    server: str = "DIGVIJAY-PANKAR"
    database: str = "Global_Infotech_Billing"
    auth_mode: str = "SQL Server Authentication"  # "SQL Server Authentication" or "Windows Authentication"
    username: str = "BWAYS"
    password: str = "DONTSHARE%#"
    trust_cert: str = "yes"
    encrypt: str = "optional"
    timeout: int = 5
    stored_proc: str = "usp_GetRecentDirectSaleInvoices"
    top_limit: int = 100
    driver: str = "Auto-detect"


@dataclass
class LabelConfig:
    barcode_source: str = "item_code"  # "item_code" or "invoice_no"
    width_inches: float = 4.0
    height_inches: float = 2.5
    header_title: str = "WAREHOUSE DISPATCH LABEL"
    subheader_title: str = "PRIORITY / DISPATCH"
    default_printer: str = ""


class AppConfig:
    """Central Application Configuration Manager."""

    def __init__(self):
        self.app_dir = get_base_dir()
        self.appdata_dir = Path(os.environ.get("APPDATA", str(Path.home()))) / "StickerPrintingSoftware"
        self.db = DatabaseConfig()
        self.label = LabelConfig()
        self.active_config_path: Optional[Path] = None
        self.load_all()

    def get_config_filepath(self) -> Path:
        """Determines the active config file path (portable next to exe preferred)."""
        portable_json = self.app_dir / "db_config.json"
        appdata_json = self.appdata_dir / "db_config.json"

        # If portable file exists or app directory is writable, use portable
        if portable_json.exists():
            return portable_json
        if appdata_json.exists():
            return appdata_json

        # Test if app_dir is writable
        try:
            test_file = self.app_dir / ".write_test"
            test_file.touch()
            test_file.unlink()
            return portable_json
        except (PermissionError, OSError):
            self.appdata_dir.mkdir(parents=True, exist_ok=True)
            return appdata_json

    def load_all(self):
        """Loads configuration from db_config.json, .env, or default fallback."""
        # 1. First attempt loading from .env if present
        try:
            from dotenv import load_dotenv
            env_file = self.app_dir / ".env"
            if env_file.exists():
                load_dotenv(dotenv_path=env_file)
            else:
                load_dotenv()
            
            # Map environment variables if present
            if os.getenv("DB_SERVER"):
                self.db.server = os.getenv("DB_SERVER", self.db.server)
                self.db.database = os.getenv("DB_DATABASE", self.db.database)
                self.db.username = os.getenv("DB_USERNAME", self.db.username)
                self.db.password = os.getenv("DB_PASSWORD", self.db.password)
                self.db.trust_cert = os.getenv("DB_TRUST_SERVER_CERT", self.db.trust_cert)
                self.db.encrypt = os.getenv("DB_ENCRYPT", self.db.encrypt)
                self.db.timeout = int(os.getenv("DB_TIMEOUT", str(self.db.timeout)))
                self.db.stored_proc = os.getenv("DB_STORED_PROCEDURE", self.db.stored_proc)
                self.db.top_limit = int(os.getenv("DB_PROCEDURE_TOP_LIMIT", str(self.db.top_limit)))

            if os.getenv("DEFAULT_BARCODE_SOURCE"):
                self.label.barcode_source = os.getenv("DEFAULT_BARCODE_SOURCE", self.label.barcode_source)
                self.label.width_inches = float(os.getenv("LABEL_WIDTH_INCHES", str(self.label.width_inches)))
                self.label.height_inches = float(os.getenv("LABEL_HEIGHT_INCHES", str(self.label.height_inches)))
                self.label.header_title = os.getenv("LABEL_HEADER_TITLE", self.label.header_title)
                self.label.subheader_title = os.getenv("LABEL_SUBHEADER_TITLE", self.label.subheader_title)
                self.label.default_printer = os.getenv("DEFAULT_PRINTER", self.label.default_printer)
        except Exception:
            pass

        # 2. Override with persistent JSON configuration (takes highest priority)
        cfg_path = self.get_config_filepath()
        self.active_config_path = cfg_path
        if cfg_path.exists():
            try:
                with open(cfg_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                
                db_data = data.get("database", {})
                for k, v in db_data.items():
                    if hasattr(self.db, k):
                        setattr(self.db, k, v)

                label_data = data.get("label", {})
                for k, v in label_data.items():
                    if hasattr(self.label, k):
                        setattr(self.label, k, v)
            except Exception as e:
                print(f"Warning: Could not read {cfg_path}: {e}")

    def save_db_config(self, new_db_data: Dict[str, Any]) -> Tuple[bool, str]:
        """
        Saves updated SQL Server connection settings into db_config.json.
        Returns: (success: bool, path_or_error_message: str)
        """
        try:
            # Update in-memory dataclass
            for k, v in new_db_data.items():
                if hasattr(self.db, k):
                    setattr(self.db, k, v)

            cfg_path = self.get_config_filepath()
            cfg_path.parent.mkdir(parents=True, exist_ok=True)

            payload = {
                "database": asdict(self.db),
                "label": asdict(self.label)
            }

            with open(cfg_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, indent=4)

            self.active_config_path = cfg_path
            return True, str(cfg_path)
        except Exception as e:
            return False, f"Failed to save configuration: {str(e)}"

    def reset_to_defaults(self) -> Tuple[bool, str]:
        """Restores original defaults."""
        default_db = DatabaseConfig()
        return self.save_db_config(asdict(default_db))


# Global config instance
config = AppConfig()
