"""استخراج الاستعلامات المحفوظة (Queries) من قاعدة بيانات أكسيس."""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from extractor.connection import resolve_dao_database

logger = logging.getLogger(__name__)

# ثوابت DAO لـ QueryDef.Type
DAO_QUERY_TYPES: dict[int, str] = {
    0: "select",
    16: "crosstab",
    32: "delete",
    48: "update",
    64: "append",
    80: "make_table",
    96: "ddl",
    112: "pass_through",
    128: "union",
    144: "spt_bulk",
    160: "compound",
}


@dataclass
class Query:
    name: str
    sql: str
    query_type: str
    is_parameter_query: bool = False
    is_system: bool = False

    @property
    def type_name(self) -> str:
        """اسم متوافق للخلف مع الإصدار السابق."""
        return self.query_type


def _infer_query_type(qd: Any, sql: str) -> str:
    """تحديد نوع الاستعلام من QueryDef.Type أو من نص SQL."""
    raw_type = getattr(qd, "Type", None)
    if isinstance(raw_type, int) and raw_type in DAO_QUERY_TYPES:
        return DAO_QUERY_TYPES[raw_type]

    upper = sql.lstrip().upper()
    if upper.startswith("TRANSFORM"):
        return "crosstab"
    if upper.startswith("INSERT"):
        return "append"
    if upper.startswith("UPDATE"):
        return "update"
    if upper.startswith("DELETE"):
        return "delete"
    if upper.startswith("CREATE") or upper.startswith("ALTER") or upper.startswith("DROP"):
        return "ddl"
    if " INTO " in upper and upper.startswith("SELECT"):
        return "make_table"
    if " UNION " in upper:
        return "union"
    if upper.startswith("SELECT") or upper.startswith("PARAMETERS"):
        return "select"
    return "unknown"


def sanitize_filename(name: str) -> str:
    """تنظيف اسم الكائن ليصبح اسم ملف صالحاً."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name.strip())
    return cleaned or "unnamed"


def extract_queries(db_or_conn: Any, include_system: bool = False) -> list[Query]:
    """استخراج جميع الاستعلامات المحفوظة في QueryDefs."""
    database = resolve_dao_database(db_or_conn)
    queries: list[Query] = []

    try:
        query_defs = database.QueryDefs
    except Exception as exc:
        logger.warning("تعذر الوصول إلى QueryDefs: %s", exc)
        return queries

    for qd in query_defs:
        try:
            name = str(qd.Name)
            is_system = name.startswith("~") or name.startswith("MSys")
            if is_system and not include_system:
                continue

            sql = str(getattr(qd, "SQL", "") or "")
            query_type = _infer_query_type(qd, sql)

            queries.append(
                Query(
                    name=name,
                    sql=sql,
                    query_type=query_type,
                    is_parameter_query="PARAMETERS" in sql.upper(),
                    is_system=is_system,
                )
            )
            logger.debug("تم استخراج الاستعلام: %s (%s)", name, query_type)
        except Exception as exc:
            logger.warning("تخطي استعلام غير قابل للقراءة: %s", exc)

    return queries


def save_queries_to_dir(queries: list[Query], output_dir: str | Path) -> list[str]:
    """حفظ كل استعلام كملف .sql مستقل داخل مجلد الاستعلامات."""
    target_dir = Path(output_dir)
    target_dir.mkdir(parents=True, exist_ok=True)

    written_files: list[str] = []
    used_names: dict[str, int] = {}

    for query in queries:
        base = sanitize_filename(query.name)
        count = used_names.get(base.lower(), 0)
        used_names[base.lower()] = count + 1
        filename = f"{base}.sql" if count == 0 else f"{base}_{count}.sql"

        file_path = target_dir / filename
        header = (
            f"-- Query: {query.name}\n"
            f"-- Type: {query.query_type}\n"
            f"-- ParameterQuery: {query.is_parameter_query}\n\n"
        )
        file_path.write_text(header + query.sql.rstrip() + "\n", encoding="utf-8")
        written_files.append(str(file_path))

    return written_files
