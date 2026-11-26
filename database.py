"""
Database module for SQL Server connection and stored procedure execution.
Supports both SQL Server Authentication and Windows Authentication,
dynamic driver fallback, live parameter testing from GUI, and seamless config reloads.
"""

import pyodbc
from typing import List, Dict, Any, Tuple, Optional
from config import config, DatabaseConfig


class DatabaseManager:
    """Manages connections to SQL Server and executes stored procedures."""

    PREFERRED_DRIVERS = [
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 17 for SQL Server",
        "SQL Server"
    ]

    def __init__(self, db_config: Optional[DatabaseConfig] = None):
        self.cfg = db_config or config.db
        self.active_driver: Optional[str] = None

    def reload_config(self):
        """Refreshes configuration from central config."""
        self.cfg = config.db
        self.active_driver = None

    def get_available_driver(self) -> str:
        """Finds the best available ODBC driver on the host system."""
        if hasattr(self.cfg, "driver") and self.cfg.driver and self.cfg.driver != "Auto-detect":
            return self.cfg.driver

        try:
            installed = pyodbc.drivers()
            for drv in self.PREFERRED_DRIVERS:
                if drv in installed:
                    self.active_driver = drv
                    return drv
            for drv in installed:
                if "sql server" in drv.lower():
                    self.active_driver = drv
                    return drv
        except Exception:
            pass
        return "SQL Server"

    @classmethod
    def get_system_drivers(cls) -> List[str]:
        """Returns all SQL Server capable drivers installed on the current machine."""
        try:
            installed = pyodbc.drivers()
            sql_drivers = [d for d in installed if "sql" in d.lower()]
            return ["Auto-detect"] + (sql_drivers if sql_drivers else ["SQL Server"])
        except Exception:
            return ["Auto-detect", "SQL Server"]

    def build_connection_string(
        self,
        driver: Optional[str] = None,
        database: Optional[str] = None,
        server: Optional[str] = None,
        auth_mode: Optional[str] = None,
        username: Optional[str] = None,
        password: Optional[str] = None,
        trust_cert: Optional[str] = None,
        encrypt: Optional[str] = None
    ) -> str:
        """Constructs an ODBC connection string compatible with SQL Server."""
        drv = driver or self.active_driver or self.get_available_driver()
        srv = server or self.cfg.server
        db = database if database is not None else self.cfg.database
        auth = auth_mode or self.cfg.auth_mode
        t_cert = trust_cert or self.cfg.trust_cert
        enc = encrypt or self.cfg.encrypt

        parts = [
            f"DRIVER={{{drv}}}",
            f"SERVER={srv}",
        ]

        if db:
            parts.append(f"DATABASE={db}")

        # Authentication mode handling
        is_windows_auth = "windows" in auth.lower()
        if is_windows_auth:
            parts.append("Trusted_Connection=yes")
        else:
            u = username if username is not None else self.cfg.username
            p = password if password is not None else self.cfg.password
            parts.append(f"UID={u}")
            parts.append(f"PWD={p}")

        # Specific flags for newer drivers (Driver 18 enforces encryption by default)
        if "18" in drv:
            parts.append(f"TrustServerCertificate={t_cert}")
            parts.append(f"Encrypt={enc}")
        elif "17" in drv:
            parts.append(f"TrustServerCertificate={t_cert}")

        return ";".join(parts) + ";"

    def test_connection(self) -> Tuple[bool, str]:
        """Tests active configuration against SQL Server."""
        return self.test_custom_connection(
            server=self.cfg.server,
            database=self.cfg.database,
            auth_mode=self.cfg.auth_mode,
            username=self.cfg.username,
            password=self.cfg.password,
            timeout=self.cfg.timeout,
            trust_cert=self.cfg.trust_cert,
            encrypt=self.cfg.encrypt,
            driver=self.cfg.driver
        )

    @classmethod
    def test_custom_connection(
        cls,
        server: str,
        database: str,
        auth_mode: str,
        username: str,
        password: str,
        timeout: int = 5,
        trust_cert: str = "yes",
        encrypt: str = "optional",
        driver: str = "Auto-detect"
    ) -> Tuple[bool, str]:
        """
        Tests arbitrary connection parameters before saving them to disk.
        Returns: (success: bool, detailed_message: str)
        """
        if not server or not server.strip():
            return False, "Server address cannot be blank."

        temp_mgr = cls(db_config=None)
        drv = driver if driver and driver != "Auto-detect" else temp_mgr.get_available_driver()

        try:
            conn_str = temp_mgr.build_connection_string(
                driver=drv,
                database=database.strip() if database else None,
                server=server.strip(),
                auth_mode=auth_mode,
                username=username.strip(),
                password=password,
                trust_cert=trust_cert,
                encrypt=encrypt
            )

            with pyodbc.connect(conn_str, timeout=max(1, timeout)) as conn:
                cursor = conn.cursor()
                cursor.execute("SELECT @@VERSION, DB_NAME()")
                row = cursor.fetchone()
                version = row[0].split("\n")[0] if row else "Unknown"
                connected_db = row[1] if row else database
                return True, f"Connection Successful!\nServer: {server}\nDatabase: {connected_db}\nDriver: {drv}\n{version}"

        except pyodbc.InterfaceError as e:
            return False, f"ODBC Driver Error: Unable to communicate with driver '{drv}'.\nDetails: {e}"
        except pyodbc.OperationalError as e:
            err_msg = str(e)
            if "login failed" in err_msg.lower():
                return False, f"Login Failed: Bad username or password for server '{server}'.\n\nDetails: {err_msg}"
            return False, f"Server Unreachable: Cannot connect to '{server}'. Check hostname/IP, SQL Server instance name, and firewall.\n\nDetails: {err_msg}"
        except pyodbc.ProgrammingError as e:
            err_msg = str(e)
            if "database" in err_msg.lower():
                return False, f"Database '{database}' does not exist on server '{server}'.\n\nDetails: {err_msg}"
            return False, f"SQL Server Error: {err_msg}"
        except Exception as e:
            return False, f"Connection Failed: {str(e)}"

    def fetch_recent_invoices(self, top_count: Optional[int] = None, search_keyword: str = "") -> Tuple[List[Dict[str, Any]], Optional[str]]:
        """Calls the stored procedure to retrieve recent direct sale invoice records."""
        limit = top_count or self.cfg.top_limit
        sp_name = self.cfg.stored_proc

        try:
            drv = self.get_available_driver()
            conn_str = self.build_connection_string(driver=drv)

            with pyodbc.connect(conn_str, timeout=self.cfg.timeout) as conn:
                cursor = conn.cursor()

                # Call stored procedure with parameters
                try:
                    cursor.execute(f"EXEC {sp_name} @TopCount = ?, @SearchKeyword = ?", (limit, search_keyword or None))
                except pyodbc.Error:
                    try:
                        cursor.execute(f"EXEC {sp_name} ?", (limit,))
                    except pyodbc.Error:
                        cursor.execute(f"EXEC {sp_name}")

                if not cursor.description:
                    return [], f"Stored procedure '{sp_name}' executed but returned no result set."

                columns = [col[0] for col in cursor.description]
                rows = cursor.fetchall()

                records = []
                for row_idx, row in enumerate(rows, start=1):
                    row_dict = {}
                    for col_idx, col_name in enumerate(columns):
                        val = row[col_idx]
                        row_dict[col_name] = str(val) if val is not None else ""

                    standardized = self._standardize_record(row_dict, row_idx)
                    records.append(standardized)

                return records, None

        except pyodbc.Error as e:
            error_code = e.args[0] if e.args else "UNKNOWN"
            error_msg = e.args[1] if len(e.args) > 1 else str(e)
            return [], f"SQL Stored Procedure Execution Failed [{error_code}]:\n{error_msg}"
        except Exception as e:
            return [], f"Unexpected error while fetching invoices:\n{str(e)}"

    def _standardize_record(self, raw_dict: Dict[str, str], row_id: int) -> Dict[str, Any]:
        """Normalizes varying column names into standard keys."""
        normalized = {k.strip().lower().replace("_", " ").replace("-", " "): v for k, v in raw_dict.items()}

        def find_val(candidates: List[str], default: str = "") -> str:
            for c in candidates:
                if c in normalized and normalized[c]:
                    return normalized[c].strip()
            return default

        inv_no = find_val(["invoice number", "invoice no", "invoiceno", "inv no", "bill no", "tran no", "ref tranno"])
        item_code = find_val(["item code", "itemcode", "part code", "mat code", "material code", "code", "sku"])
        item_name = find_val(["item name", "itemname", "material name", "inv name", "description", "item description", "name"])
        qty_str = find_val(["quantity", "qty", "chln qty", "dispatch qty", "sale qty", "cr qty"], default="1")

        try:
            qty_clean = int(float(qty_str))
        except ValueError:
            qty_clean = 1

        inv_date = find_val(["invoice date", "date", "tran date", "sys date"], default="")
        cust_name = find_val(["customer name", "customer", "party name", "user name"], default="")
        status = find_val(["status", "invoice status", "status code"], default="Active")

        return {
            "id": row_id,
            "invoice_no": inv_no or f"INV-GEN-{row_id:04d}",
            "item_code": item_code or f"SKU-{row_id:04d}",
            "item_name": item_name or "Industrial Component",
            "qty": qty_clean,
            "invoice_date": inv_date,
            "customer_name": cust_name,
            "status": status,
            "raw_data": raw_dict,
            "source": "SQL Server"
        }
