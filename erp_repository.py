"""Access Fardan ERP sales orders and record production-sheet preparation."""
import os
import keyring
import pyodbc


def _extract_delivery_time(conditions):
    """Extract the third numbered proforma condition when present."""
    if not conditions:
        return None
    import re
    match = re.search(
        r"(?ims)^\s*(?:۳|3)[.٫،)\-]\s*زمان\s*تحویل\s*[:：]?\s*(.*?)(?=^\s*(?:[۰-۹0-9]+)[.٫،)\-]|\Z)",
        str(conditions),
    )
    return match.group(1).strip() if match and match.group(1).strip() else None


class ErpRepository:
    """Provides parameterized queries and production-sheet status updates for Fardan OLTP."""

    def __init__(self, settings):
        self.settings = settings

    @staticmethod
    def credential_service(settings):
        """Return a per-server credential key for Windows Credential Manager."""
        server = (settings.get("sql_server") or "").strip()
        database = (settings.get("sql_database") or "FARDAN_OLTP").strip()
        return f"FardanApex.ProdPlanGenerator|{server}|{database}"

    def _connect(self, password_override=None):
        server = os.getenv("FARDAN_SQL_SERVER") or self.settings.get("sql_server", "")
        database = os.getenv("FARDAN_SQL_DATABASE") or self.settings.get("sql_database", "FARDAN_OLTP")
        username = os.getenv("FARDAN_SQL_USERNAME") or self.settings.get("sql_username", "")
        driver = self.settings.get("sql_driver", "ODBC Driver 18 for SQL Server")
        authentication = self.settings.get("sql_authentication", "sql" if username else "windows")
        if not server:
            raise RuntimeError("آدرس SQL Server را در تنظیمات برنامه وارد کنید.")
        if not database:
            raise RuntimeError("نام پایگاه داده را در تنظیمات برنامه وارد کنید.")
        if authentication == "sql":
            if not username:
                raise RuntimeError("برای احراز هویت SQL، نام کاربری را در تنظیمات وارد کنید.")
            password = (
                password_override
                or os.getenv("FARDAN_SQL_PASSWORD")
                or keyring.get_password(self.credential_service(self.settings), username)
            )
            if not password:
                raise RuntimeError(
                    "رمز SQL ذخیره نشده است. رمز را در تنظیمات وارد و ذخیره کنید، "
                    "یا متغیر محیطی FARDAN_SQL_PASSWORD را تنظیم کنید."
                )
            auth = f"UID={username};PWD={password};"
        else:
            auth = "Trusted_Connection=yes;"
        connection_string = (
            f"DRIVER={{{driver}}};SERVER={server};DATABASE={database};"
            f"{auth}Encrypt=yes;TrustServerCertificate=yes;Connection Timeout=8;"
        )
        return pyodbc.connect(connection_string, autocommit=False)

    def test_connection(self, password_override=None):
        """Open a connection and run a harmless connectivity check."""
        with self._connect(password_override=password_override) as connection:
            connection.cursor().execute("SELECT 1").fetchone()

    @staticmethod
    def _same_text(actual, expected):
        return str(actual or "").strip() == str(expected or "").strip()

    @classmethod
    def _validate_order_for_sheet(cls, cursor, order_number, expected_order):
        """Lock and compare every order field used by the generated production sheet."""
        cursor.execute("""
            SELECT o.order_id, o.order_status, o.order_date, o.notes, c.company_name,
                   pf.delivery_time, pf.sales_conditions,
                   od.order_detail_id, od.product_id, od.ordered_quantity, od.production_serial,
                   COALESCE(NULLIF(pd.item_notes, N''), od.item_notes) AS item_notes,
                   pd.delivery_commitment, p.technical_code, p.customer_part_name,
                   p.unit_of_measure, pt.product_type_code
            FROM sales.orders o WITH (UPDLOCK, HOLDLOCK)
            INNER JOIN sales.companies c WITH (UPDLOCK, HOLDLOCK)
                ON c.company_id = o.company_id
            LEFT JOIN sales.proformas pf WITH (UPDLOCK, HOLDLOCK)
                ON pf.proforma_id = o.proforma_id
            LEFT JOIN sales.order_details od WITH (UPDLOCK, HOLDLOCK)
                ON od.order_id = o.order_id AND od.is_cancelled = 0
            LEFT JOIN sales.proforma_details pd WITH (UPDLOCK, HOLDLOCK)
                ON pd.proforma_detail_id = od.proforma_detail_id
            LEFT JOIN sales.products p WITH (UPDLOCK, HOLDLOCK)
                ON p.product_id = od.product_id
            LEFT JOIN lookup.product_types pt WITH (UPDLOCK, HOLDLOCK)
                ON pt.product_type_id = p.product_type_id
            WHERE o.order_number = ? AND o.is_active = 1
            ORDER BY od.order_detail_id
        """, (order_number,))
        rows = cursor.fetchall()
        if not rows:
            raise RuntimeError(f"سفارش فعال {order_number} در ERP پیدا نشد.")
        if any(row[1] != "ارسال به برنامه‌ریزی تولید" for row in rows):
            raise RuntimeError(f"وضعیت سفارش {order_number} اجازه تولید برگه را نمی‌دهد.")

        expected_items = expected_order.get("items") or []
        active_rows = [row for row in rows if row[7] is not None]
        if not active_rows or any(row[10] is None for row in active_rows):
            raise RuntimeError(f"تمام اقلام فعال سفارش {order_number} باید سریال تولید داشته باشند.")

        expected_by_id = {
            int(item["order_detail_id"]): item for item in expected_items
        }
        actual_ids = [int(row[7]) for row in active_rows]
        if len(expected_by_id) != len(expected_items) or actual_ids != sorted(expected_by_id):
            raise RuntimeError(
                f"فهرست اقلام سفارش {order_number} هنگام تولید برگه تغییر کرده است."
            )

        if rows[0][2] != expected_order.get("order_date"):
            raise RuntimeError(f"تاریخ سفارش {order_number} هنگام تولید برگه تغییر کرده است.")
        if not cls._same_text(rows[0][3], expected_order.get("notes")):
            raise RuntimeError(f"توضیحات سفارش {order_number} هنگام تولید برگه تغییر کرده است.")
        if not cls._same_text(rows[0][4], expected_order.get("company_name")):
            raise RuntimeError(f"اطلاعات مشتری سفارش {order_number} هنگام تولید برگه تغییر کرده است.")
        current_delivery_time = _extract_delivery_time(rows[0][6]) or rows[0][5]
        if not cls._same_text(current_delivery_time, expected_order.get("delivery_time")):
            raise RuntimeError(f"اطلاعات تحویل سفارش {order_number} هنگام تولید برگه تغییر کرده است.")

        for row in active_rows:
            item = expected_by_id[int(row[7])]
            if (
                int(row[8]) != int(item["product_id"])
                or int(row[9]) != int(item["quantity"])
                or not cls._same_text(row[10], item.get("serial"))
                or not cls._same_text(row[11], item.get("item_notes"))
                or not cls._same_text(row[12], item.get("delivery_time"))
                or not cls._same_text(row[13], item.get("technical_code"))
                or not cls._same_text(row[14], item.get("product_name"))
                or not cls._same_text(row[15], item.get("unit"))
                or not cls._same_text(row[16], item.get("product_type_code"))
            ):
                raise RuntimeError(
                    f"اطلاعات قلم سفارش {order_number} هنگام تولید برگه تغییر کرده است."
                )
        return int(rows[0][0])

    def begin_production_sheet_generation(self, order_number, expected_order):
        """Invalidate the previous sheet before rebuilding it, preserving its last-success timestamp."""
        if not expected_order.get("items"):
            raise RuntimeError(f"سفارش {order_number} فاقد اقلام فعال است.")
        with self._connect() as connection:
            cursor = connection.cursor()
            order_id = self._validate_order_for_sheet(
                cursor, order_number, expected_order
            )
            cursor.execute("""
                UPDATE sales.orders
                SET production_sheet_prepared = 0
                WHERE order_id = ? AND is_active = 1
            """, (order_id,))
            if cursor.rowcount != 1:
                connection.rollback()
                raise RuntimeError(
                    f"شروع بازتولید برگه سفارش {order_number} در ERP ثبت نشد."
                )
            connection.commit()

    def mark_production_sheet_prepared(self, order_number, expected_order):
        """Record success only if all order data used in the PDF is still unchanged."""
        if not expected_order.get("items"):
            raise RuntimeError(f"سفارش {order_number} فاقد اقلام فعال است.")
        with self._connect() as connection:
            cursor = connection.cursor()
            order_id = self._validate_order_for_sheet(
                cursor, order_number, expected_order
            )
            cursor.execute("""
                UPDATE sales.orders
                SET production_sheet_prepared = 1,
                    production_sheet_prepared_at = SYSUTCDATETIME()
                WHERE order_id = ? AND is_active = 1
            """, (order_id,))
            if cursor.rowcount != 1:
                connection.rollback()
                raise RuntimeError(
                    f"وضعیت برگه تولید برای سفارش {order_number} در ERP به‌روزرسانی نشد."
                )
            connection.commit()

    def list_prepared_orders(self, days=30):
        """List active orders whose production sheets were prepared within the last N days."""
        days = max(1, int(days))
        with self._connect() as connection:
            cursor = connection.cursor()
            cursor.execute("""
                SELECT
                    o.order_number,
                    o.production_sheet_prepared_at AS prepared_at,
                    c.company_name,
                    COUNT(od.order_detail_id) AS item_count
                FROM sales.orders o
                INNER JOIN sales.companies c ON c.company_id = o.company_id
                LEFT JOIN sales.order_details od ON od.order_id = o.order_id
                WHERE o.is_active = 1
                  AND o.production_sheet_prepared = 1
                  AND o.production_sheet_prepared_at >= DATEADD(
                      DAY, -?, SYSUTCDATETIME()
                  )
                GROUP BY
                    o.order_id, o.order_number,
                    o.production_sheet_prepared_at, c.company_name
                ORDER BY o.production_sheet_prepared_at DESC, o.order_id DESC
            """, (days,))
            columns = [column[0] for column in cursor.description]
            return [dict(zip(columns, row)) for row in cursor.fetchall()]

    @staticmethod
    def _has_serial_timestamp(cursor):
        cursor.execute("""
            SELECT c.name
            FROM sys.columns c
            INNER JOIN sys.tables t ON t.object_id = c.object_id
            INNER JOIN sys.schemas s ON s.schema_id = t.schema_id
            WHERE s.name = N'sales'
              AND t.name = N'order_details'
              AND c.name IN (N'production_serial_created_at', N'serial_created_at')
        """)
        row = cursor.fetchone()
        return row[0] if row else None

    def list_ready_orders(self):
        """Only orders whose every item has a production serial are eligible."""
        with self._connect() as connection:
            cursor = connection.cursor()
            timestamp_column = self._has_serial_timestamp(cursor)
            serial_date_expression = (
                f"MAX(od.[{timestamp_column}])" if timestamp_column else "CAST(NULL AS DATETIME2)"
            )
            if timestamp_column:
                order_by = (
                    f"CASE WHEN {serial_date_expression} IS NULL THEN 1 ELSE 0 END, "
                    f"{serial_date_expression} DESC, o.order_date DESC, o.order_id DESC"
                )
            else:
                order_by = "o.order_date DESC, o.order_id DESC"

            cursor.execute(f"""
                SELECT
                    o.order_id, o.order_number, o.order_date, c.company_name,
                    COUNT(od.order_detail_id) AS item_count,
                    {serial_date_expression} AS serial_approved_at
                FROM sales.orders o
                INNER JOIN sales.companies c ON c.company_id = o.company_id
                INNER JOIN sales.order_details od
                    ON od.order_id = o.order_id AND od.is_cancelled = 0
                WHERE o.is_active = 1
                  AND o.order_status = N'ارسال به برنامه‌ریزی تولید'
                  AND ISNULL(o.production_sheet_prepared, 0) = 0
                GROUP BY o.order_id, o.order_number, o.order_date, c.company_name
                HAVING COUNT(od.order_detail_id) > 0
                   AND COUNT(od.production_serial) = COUNT(od.order_detail_id)
                ORDER BY {order_by}
            """)
            columns = [column[0] for column in cursor.description]
            return [dict(zip(columns, row)) for row in cursor.fetchall()], bool(timestamp_column)

    @staticmethod
    def _attach_prepared_by(cursor, orders):
        """Best effort: full name of the user who registered each order.

        Kept in its own try/except so a missing SELECT permission on the security/hr
        schemas can never break order processing; the sheet then simply omits the name.
        """
        order_ids = [order["order_id"] for order in orders.values()]
        names = {}
        if order_ids:
            try:
                placeholders = ",".join("?" for _ in order_ids)
                cursor.execute(f"""
                    SELECT o.order_id, e.first_name, e.last_name
                    FROM sales.orders o
                    INNER JOIN security.users u ON u.user_id = o.created_by
                    INNER JOIN hr.employees e ON e.employee_id = u.employee_id
                    WHERE o.order_id IN ({placeholders})
                """, order_ids)
                for order_id, first_name, last_name in cursor.fetchall():
                    names[order_id] = f"{first_name or ''} {last_name or ''}".strip()
            except Exception:
                names = {}
        for order in orders.values():
            order["prepared_by"] = names.get(order["order_id"], "")

    def get_orders_for_processing(self, order_numbers):
        """Fetch order headers and line details for manually entered or listed orders."""
        if not order_numbers:
            return {}
        placeholders = ",".join("?" for _ in order_numbers)
        with self._connect() as connection:
            cursor = connection.cursor()
            cursor.execute(f"""
                SELECT
                    o.order_id, o.order_number, o.order_date, o.notes,
                    c.company_name, pf.delivery_time, pf.sales_conditions,
                    od.order_detail_id, od.product_id, od.ordered_quantity,
                    od.production_serial, od.item_notes,
                    p.technical_code, p.customer_part_name, p.unit_of_measure,
                    pt.product_type_code,
                    pd.delivery_commitment AS item_delivery_time,
                    pd.item_notes AS proforma_item_notes
                FROM sales.orders o
                INNER JOIN sales.companies c ON c.company_id = o.company_id
                INNER JOIN sales.order_details od
                    ON od.order_id = o.order_id AND od.is_cancelled = 0
                INNER JOIN sales.products p ON p.product_id = od.product_id
                INNER JOIN lookup.product_types pt ON pt.product_type_id = p.product_type_id
                LEFT JOIN sales.proformas pf ON pf.proforma_id = o.proforma_id
                LEFT JOIN sales.proforma_details pd
                    ON pd.proforma_detail_id = od.proforma_detail_id
                WHERE o.is_active = 1
                  AND o.order_status = N'ارسال به برنامه‌ریزی تولید'
                  AND o.order_number IN ({placeholders})
                  AND NOT EXISTS (
                      SELECT 1
                      FROM sales.order_details pending
                      WHERE pending.order_id = o.order_id
                        AND pending.is_cancelled = 0
                        AND pending.production_serial IS NULL
                  )
                ORDER BY o.order_date, o.order_id, od.order_detail_id
            """, order_numbers)
            columns = [column[0] for column in cursor.description]
            result = {}
            for row in cursor.fetchall():
                item = dict(zip(columns, row))
                number = str(item["order_number"]).strip()
                order = result.setdefault(number, {
                    "order_id": item["order_id"],
                    "order_number": number,
                    "order_date": item["order_date"],
                    "notes": item["notes"],
                    "company_name": item["company_name"],
                    "delivery_time": _extract_delivery_time(item.get("sales_conditions")) or item["delivery_time"],
                    "items": [],
                })
                order["items"].append({
                    "order_detail_id": item["order_detail_id"],
                    "product_id": item["product_id"],
                    "quantity": item["ordered_quantity"],
                    "serial": item["production_serial"],
                    "technical_code": item["technical_code"],
                    "product_name": item["customer_part_name"],
                    "unit": item["unit_of_measure"],
                    "product_type_code": item["product_type_code"],
                    "item_notes": item["proforma_item_notes"] or item["item_notes"],
                    "delivery_time": item["item_delivery_time"],
                })
            self._attach_prepared_by(cursor, result)
            return result
