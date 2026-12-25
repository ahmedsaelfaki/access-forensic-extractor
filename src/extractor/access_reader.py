"""قارئ Pure Python لملفات Microsoft Access (.accdb/.mdb) باستخدام access-parser.

لا يحتاج إلى تثبيت Microsoft Access Database Engine أو win32com.
يقرأ الجداول، الأعمدة، وعدد الصفوف مباشرة من ملف Access (المخطط الهيكلي فقط،
بدون طباعة بيانات الصفوف الفعلية).
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from typing import Any

try:
    import access_parser  # type: ignore
except Exception:  # pragma: no cover
    access_parser = None  # type: ignore

logger = logging.getLogger(__name__)


@dataclass
class ColumnInfo:
    name: str
    type_name: str
    size: int | None = None


@dataclass
class TableInfo:
    name: str
    columns: list[ColumnInfo] = field(default_factory=list)
    row_count: int = 0


@dataclass
class AccessData:
    tables: list[TableInfo] = field(default_factory=list)


class AccessParserReader:
    """قارئ لملفات .accdb/.mdb باستخدام مكتبة access-parser (بدون الحاجة لمحرك أكسيس).

    واجهة المكتبة المثبتة تعتمد على claseة ``access_parser.AccessParser`` التي
    تقوم بتحليل الملف في المنشئ وتوفر:
      - ``.catalog``: قاموس {اسم_الجدول: offset} للجداول العادية.
      - ``.get_table(name)``: يعيد كائن ``AccessTable`` للجدول المطلوب.
      - ``AccessTable.columns``: قاموس {الفهرس: كائن_عمود} حيث كل عمود يحمل
        ``col_name_str`` و ``type`` و ``size``.
      - ``AccessTable.parsed_table``: ``defaultdict(list)`` يحتوي على بيانات الصفوف
        (يُستخدم فقط لحساب عدد الصفوف، لا يُprinted).
    """

    def __init__(self, db_path: str):
        if access_parser is None:
            raise ImportError(
                "مكتبة access-parser غير مثبتة. شغّل: pip install access-parser"
            )
        self.db_path = db_path
        self._parser: Any | None = None

    def open(self) -> None:
        """فتح وتحليل ملف قاعدة البيانات."""
        try:
            self._parser = access_parser.AccessParser(self.db_path)
            logger.info("تم فتح ملف قاعدة البيانات: %s", self.db_path)
        except Exception as exc:  # noqa: BLE001
            logger.error("فشل فتح ملف %s: %s", self.db_path, exc)
            raise

    def close(self) -> None:
        """إطلاق موارد المحلل."""
        self._parser = None

    def _get_table_names(self) -> list[str]:
        """استخراج أسماء الجداول من كتالوج المحلل."""
        if self._parser is None:
            raise RuntimeError("الملف غير مفتوح. استدعِ open() أولاً.")

        catalog = getattr(self._parser, "catalog", None)
        if catalog is None:
            return []
        if isinstance(catalog, dict):
            return list(catalog.keys())
        return list(catalog)

    def _get_columns(self, table_obj: Any) -> list[ColumnInfo]:
        """استخراج أعمدة الجدول من كائن AccessTable."""
        columns: list[ColumnInfo] = []

        try:
            cols = getattr(table_obj, "columns", None)
            if cols is None:
                return columns

            # columns هو قاموس {الفهرس: كائن_عمود}
            col_iter = cols.values() if isinstance(cols, dict) else cols

            for col in col_iter:
                col_name = (
                    getattr(col, "col_name_str", None)
                    or getattr(col, "name", None)
                    or str(col)
                )
                col_type = getattr(col, "type", "unknown")
                col_size = getattr(col, "size", None)
                columns.append(
                    ColumnInfo(
                        name=str(col_name),
                        type_name=str(col_type),
                        size=col_size,
                    )
                )
        except Exception as exc:  # noqa: BLE001
            logger.warning("فشل استخراج الأعمدة: %s", exc)

        return columns

    def _get_row_count(self, table_obj: Any) -> int:
        """استخراج عدد الصفوف من بيانات الجدول المحللة (بدون طباعة البيانات)."""
        try:
            parsed = getattr(table_obj, "parsed_table", None)
            if parsed is None:
                return 0
            if isinstance(parsed, dict):
                for values in parsed.values():
                    return len(list(values))
            return 0
        except Exception as exc:  # noqa: BLE001
            logger.warning("فشل استخراج عدد الصفوف: %s", exc)
        return 0

    def read_all(self) -> AccessData:
        """قراءة جميع الجداول وأعمدةها وعدد الصفوف (المخطط الهيكلي فقط)."""
        if self._parser is None:
            raise RuntimeError("الملف غير مفتوح. استدعِ open() أولاً.")

        result = AccessData()
        table_names = self._get_table_names()

        for table_name in table_names:
            try:
                table_obj = self._parser.get_table(table_name)
                if table_obj is None:
                    logger.debug("تخطي الجدول %s (لم يتم العثور عليه)", table_name)
                    continue

                columns = self._get_columns(table_obj)
                row_count = self._get_row_count(table_obj)

                result.tables.append(
                    TableInfo(
                        name=table_name,
                        columns=columns,
                        row_count=row_count,
                    )
                )
                logger.debug(
                    "تم قراءة الجدول: %s (%d عمود، %d صف)",
                    table_name,
                    len(columns),
                    row_count,
                )
            except Exception as exc:  # noqa: BLE001
                logger.warning("تخطي الجدول %s: %s", table_name, exc)

        return result

    def __enter__(self) -> "AccessParserReader":
        self.open()
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.close()


def extract_with_access_parser(db_path: str) -> AccessData:
    """دالة مساعدة لقراءة ملف Access وإرجاع بياناته (المخطط الهيكلي فقط)."""
    reader = AccessParserReader(db_path)
    try:
        reader.open()
        return reader.read_all()
    finally:
        reader.close()