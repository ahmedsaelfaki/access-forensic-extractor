"""إدارة الاتصال بقاعدة بيانات Microsoft Access عبر win32com (DAO مع fallback إلى ADO)."""

from __future__ import annotations

import hashlib
import logging
import os
import platform
import sys
from contextlib import contextmanager
from typing import Any

import win32com.client  # type: ignore
import pythoncom  # type: ignore

logger = logging.getLogger(__name__)


def compute_file_sha256(file_path: str) -> str:
    """حساب بصمة SHA-256 لملف قاعدة البيانات دون تعديله."""
    sha256_hash = hashlib.sha256()
    with open(file_path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            sha256_hash.update(chunk)
    return sha256_hash.hexdigest()


def resolve_dao_database(db_or_conn: Any) -> Any:
    """إرجاع كائن DAO Database سواء مُرّر AccessConnection أو DAO Database مباشرة."""
    if hasattr(db_or_conn, "provider") and hasattr(db_or_conn, "database"):
        if db_or_conn.provider != "DAO":
            raise RuntimeError(
                f"المزود الحالي هو '{db_or_conn.provider}' وليس 'DAO'. "
                "استخراج المخطط الكامل والعلاقات والاستعلامات يتطلب DAO."
            )
        return db_or_conn.database
    return db_or_conn


class AccessConnection:
    """مدخل عام للاتصال بأي ملف .mdb أو .accdb.

    يحاول أولاً استخدام DAO (للوصول إلى TableDefs, Relations, QueryDefs).
    إذا لم يكن Microsoft Access Database Engine مثبتاً، ينتقل تلقائياً إلى ADO
    الذي يتوفر مع ويندوز افتراضياً (يدعم استخراج الجداول والأعمدة فقط).
    """

    def __init__(self, db_path: str, password: str | None = None, read_only: bool = True):
        self.db_path = os.path.abspath(db_path)
        self.password = password
        self.read_only = read_only
        self._engine: Any | None = None
        self._database: Any | None = None
        self._connection: Any | None = None  # ADO Connection
        self._access_app: Any | None = None  # Access.Application (out-of-process COM)
        self._provider: str | None = None  # "DAO" أو "ADO"
        self._dao_progid: str | None = None
        self._sha256: str | None = None
        self._initialized_com = False

    def _try_dao(self) -> bool:
        """محاولة الاتصال عبر DAO."""
        for progid in ("DAO.DBEngine.120", "DAO.DBEngine.360"):
            try:
                self._engine = win32com.client.Dispatch(progid)
                self._dao_progid = progid
                break
            except Exception:
                continue
        if self._engine is None:
            return False

        options = 0 if self.read_only else 1

        try:
            if self.password:
                connect_string = f";PWD={self.password}"
                self._database = self._engine.OpenDatabase(
                    self.db_path,
                    Options=options,
                    ReadOnly=self.read_only,
                    Connect=connect_string,
                )
            else:
                self._database = self._engine.OpenDatabase(
                    self.db_path,
                    Options=options,
                    ReadOnly=self.read_only,
                )
            self._provider = "DAO"
            logger.info("تم الاتصال عبر DAO (%s): %s", self._dao_progid, self.db_path)
            return True
        except Exception as exc:
            logger.warning("فشل الاتصال عبر DAO: %s", exc)
            self._engine = None
            self._database = None
            self._dao_progid = None
            return False

    def _try_ado(self) -> bool:
        """محاولة الاتصال عبر ADO (بديل عن DAO)."""
        try:
            self._connection = win32com.client.Dispatch("ADODB.Connection")
        except Exception as exc:
            logger.warning("فشل إنشاء كائن ADODB.Connection: %s", exc)
            return False

        if self.read_only:
            try:
                self._connection.Mode = 1  # adModeRead
            except Exception:
                pass

        if self.db_path.lower().endswith(".accdb"):
            provider = "Microsoft.ACE.OLEDB.12.0"
        else:
            provider = "Microsoft.Jet.OLEDB.4.0"

        conn_str = (
            f"Provider={provider};"
            f"Data Source={self.db_path};"
        )
        if self.password:
            conn_str += f"Jet OLEDB:Database Password={self.password};"

        try:
            self._connection.Open(conn_str)
            self._provider = "ADO"
            logger.info("تم الاتصال عبر ADO: %s", self.db_path)
            return True
        except Exception as exc:
            logger.warning("فشل الاتصال عبر ADO (%s): %s", provider, exc)
            if provider == "Microsoft.ACE.OLEDB.12.0":
                try:
                    conn_str = (
                        "Provider=Microsoft.Jet.OLEDB.4.0;"
                        f"Data Source={self.db_path};"
                    )
                    if self.password:
                        conn_str += f"Jet OLEDB:Database Password={self.password};"
                    self._connection.Open(conn_str)
                    self._provider = "ADO"
                    logger.info("تم الاتصال عبر ADO (JET): %s", self.db_path)
                    return True
                except Exception as exc2:
                    logger.warning("فشل الاتصال عبر ADO (JET): %s", exc2)
            return False

    def _try_access_app_dao(self) -> bool:
        """محاولة الاتصال عبر Access.Application (يعمل حتى بين Python 64-bit و Office 32-bit)."""
        app = None
        try:
            app = win32com.client.DispatchEx("Access.Application")
            app.Visible = False
            try:
                app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            except Exception:
                pass

            if self.password:
                app.OpenCurrentDatabase(self.db_path, False, self.password)
            else:
                app.OpenCurrentDatabase(self.db_path, False)

            db = app.CurrentDb()
            if db is None:
                raise RuntimeError("CurrentDb() returned None")

            self._access_app = app
            self._database = db
            self._provider = "DAO"
            self._dao_progid = "Access.Application.CurrentDb"
            logger.info("تم الاتصال عبر Access.Application (DAO CurrentDb): %s", self.db_path)
            return True
        except Exception as exc:
            logger.warning("فشل الاتصال عبر Access.Application: %s", exc)
            if app is not None:
                try:
                    app.CloseCurrentDatabase()
                except Exception:
                    pass
                try:
                    app.Quit()
                except Exception:
                    pass
            self._access_app = None
            self._database = None
            return False

    def connect(self) -> None:
        """فتح الاتصال بقاعدة البيانات (DAO أولاً، ثم Access.Application، ثم ADO كبديل)."""
        if not os.path.exists(self.db_path):
            raise FileNotFoundError(f"ملف قاعدة البيانات غير موجود: {self.db_path}")

        self._sha256 = compute_file_sha256(self.db_path)

        pythoncom.CoInitialize()
        self._initialized_com = True

        if self._try_dao():
            return

        if self._try_access_app_dao():
            return

        if self._try_ado():
            return

        pythoncom.CoUninitialize()
        self._initialized_com = False
        raise RuntimeError(
            "فشل الاتصال عبر DAO و Access.Application و ADO. تأكد من تثبيت Microsoft Access Database Engine "
            "أو أن ملف قاعدة البيانات غير تالف."
        )

    def close(self) -> None:
        """إغلاق الاتصال وإطلاق موارد COM."""
        if self._access_app is not None:
            self._database = None
            try:
                self._access_app.CloseCurrentDatabase()
            except Exception as exc:
                logger.warning("فشل إغلاق قاعدة البيانات في Access.Application: %s", exc)
            try:
                self._access_app.Quit()
            except Exception as exc:
                logger.warning("فشل إغلاق Access.Application: %s", exc)
            self._access_app = None

        if self._database is not None:
            try:
                self._database.Close()
            except Exception as exc:
                logger.warning("فشل إغلاق قاعدة البيانات (DAO): %s", exc)
            self._database = None

        if self._connection is not None:
            try:
                self._connection.Close()
            except Exception as exc:
                logger.warning("فشل إغلاق الاتصال (ADO): %s", exc)
            self._connection = None

        if self._engine is not None:
            try:
                self._engine = None
            except Exception as exc:
                logger.warning("فشل تحرير DBEngine: %s", exc)

        if self._initialized_com:
            try:
                pythoncom.CoUninitialize()
            except Exception as exc:
                logger.warning("فشل إنهاء COM: %s", exc)
            self._initialized_com = False

    @property
    def database(self) -> Any:
        if self._database is None:
            raise RuntimeError("الاتصال غير مفتوح (لا يوجد كائن DAO Database).")
        return self._database

    @property
    def connection(self) -> Any:
        """إرجاع كائن ADO Connection إذا كان الاتصال عبر ADO."""
        if self._connection is None:
            raise RuntimeError("لا يوجد كائن ADO Connection مفتوح.")
        return self._connection

    @property
    def provider(self) -> str | None:
        """إرجاع موفر الاتصال المستخدم ('DAO' أو 'ADO')."""
        return self._provider

    @property
    def access_app(self) -> Any | None:
        """إرجاع كائن Access.Application إن كان مفتوحاً."""
        return self._access_app

    @property
    def sha256(self) -> str:
        """إرجاع بصمة SHA-256 لملف قاعدة البيانات."""
        if self._sha256 is None:
            self._sha256 = compute_file_sha256(self.db_path)
        return self._sha256

    def get_metadata(self) -> dict[str, Any]:
        """جمع بيانات الملف والبيئة (بدون أي بيانات صفوف حساسة)."""
        dao_version = None
        database_version = None
        if self._engine is not None:
            try:
                dao_version = str(getattr(self._engine, "Version", None))
            except Exception:
                pass
        if self._database is not None:
            try:
                database_version = str(getattr(self._database, "Version", None))
            except Exception:
                pass

        return {
            "file_name": os.path.basename(self.db_path),
            "file_size_bytes": os.path.getsize(self.db_path) if os.path.exists(self.db_path) else None,
            "sha256": self.sha256,
            "read_only": self.read_only,
            "provider": self._provider,
            "dao_progid": self._dao_progid,
            "dao_version": dao_version,
            "database_version": database_version,
            "python_version": sys.version.split()[0],
            "platform": platform.platform(),
        }

    def __enter__(self) -> "AccessConnection":
        self.connect()
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.close()


@contextmanager
def open_access(db_path: str, password: str | None = None, read_only: bool = True):
    """مدخل سياق (context manager) لفتح قاعدة بيانات أكسيس."""
    conn = AccessConnection(db_path, password=password, read_only=read_only)
    try:
        conn.connect()
        yield conn
    finally:
        conn.close()