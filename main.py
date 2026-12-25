"""نقطة الدخول الرئيسية (CLI) لاستخراج مخطط وبنية قاعدة بيانات Microsoft Access."""

from __future__ import annotations

import argparse
import json
import logging
import os
import sys
from pathlib import Path
from typing import Any

# السماح بالتشغيل المباشر عبر `python main.py`
_SRC_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "src")
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)

from extractor.access_reader import extract_with_access_parser  # noqa: E402
from extractor.connection import AccessConnection, compute_file_sha256  # noqa: E402
from extractor.forms import FormObject, extract_forms_with_warnings  # noqa: E402
from extractor.queries import Query, extract_queries, sanitize_filename, save_queries_to_dir  # noqa: E402
from extractor.schema import extract_schema  # noqa: E402

logger = logging.getLogger("access_extractor")


def _write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _build_agent_brief(
    metadata: dict[str, Any],
    schema_data: dict[str, Any],
    queries: list[Query],
    forms: list[FormObject],
    warnings: list[str],
) -> str:
    tables = schema_data.get("tables", [])
    relationships = schema_data.get("relationships", [])
    vba_count = sum(1 for f in forms if f.vba_code)

    lines = [
        "# Access Forensic Extraction — Agent Brief",
        "",
        "## 1. Privacy & Scope Guarantee",
        "- **No raw table rows or sensitive records were extracted.** Only structural metadata and `row_count` are included.",
        "- Read-only extraction; no automatic SQL conversion or database writes were performed.",
        "",
        "## 2. Source Database Metadata",
        f"- **File:** `{metadata.get('file_name')}`",
        f"- **SHA-256:** `{metadata.get('sha256')}`",
        f"- **Provider:** `{metadata.get('provider')}` (DAO: `{metadata.get('dao_version')}`, DB: `{metadata.get('database_version')}`)",
        "",
        "## 3. Extracted Inventory",
        f"- **Tables:** {len(tables)}",
        f"- **Relationships:** {len(relationships)}",
        f"- **Queries:** {len(queries)}",
        f"- **Forms / Reports / Modules:** {len(forms)} (with VBA code: {vba_count})",
        "",
        "## 4. Directory Layout",
        "- `extraction.json`: Complete unified manifest (`metadata`, `schema`, `queries`, `forms`, `warnings`).",
        "- `schema/`: Per-table JSON definitions under `schema/tables/` and `schema/relationships.json`.",
        "- `queries/`: Individual `.sql` files preserving original Access SQL and query type.",
        "- `forms_reports/`: Per-form/report JSON files with `record_source`, `controls`, and `events`.",
        "- `vba/`: Extracted VBA source files (`.vba`) for modules, forms, and reports when `Access.Application` is available.",
        "",
        "## 5. Recommended Workflow for AI Agent",
        "1. Read `schema/relationships.json` and `schema/tables/*.json` to design target PostgreSQL DDL (`PRIMARY KEY`, `FOREIGN KEY`, `IDENTITY`, `UNIQUE`, `CHECK`, `ON UPDATE/DELETE CASCADE`).",
        "2. Inspect `queries/*.sql` to translate Access queries/views/parameters into PostgreSQL views or application queries.",
        "3. Inspect `forms_reports/*.json` and `vba/*.vba` to map UI forms, `record_source`, `control_source`, `row_source`, and event handlers.",
    ]

    if warnings:
        lines.extend(["", "## 6. Warnings"])
        for w in warnings:
            lines.append(f"- {w}")

    return "\n".join(lines) + "\n"


def run_extraction(
    db_path: str,
    output_dir: str | Path,
    password: str | None = None,
    include_system: bool = False,
    use_access_app: bool = True,
) -> Path:
    """تنفيذ الاستخراج الكامل وكتابة مجلد المخرجات الجاهز للوكيل."""
    out_path = Path(output_dir)
    out_path.mkdir(parents=True, exist_ok=True)

    warnings: list[str] = []
    queries: list[Query] = []
    forms: list[FormObject] = []
    schema_data: dict[str, Any] = {"tables": [], "relationships": []}
    metadata: dict[str, Any] = {}

    try:
        with AccessConnection(db_path, password=password, read_only=True) as db:
            metadata = db.get_metadata()
            if db.provider == "DAO":
                schema_data = extract_schema(db, include_system=include_system)
                queries = extract_queries(db, include_system=include_system)
                forms, form_warnings = extract_forms_with_warnings(
                    db,
                    include_system=include_system,
                    use_access_app=use_access_app,
                )
                warnings.extend(form_warnings)
            else:
                warnings.append(
                    f"تم الاتصال عبر {db.provider} وليس DAO؛ تم استخدام access-parser للجداول والأعمدة فقط "
                    "ولن تتوفر العلاقات أو الفهارس أو الاستعلامات أو الفورمز."
                )
                ap_data = extract_with_access_parser(db_path)
                schema_data = {
                    "tables": [
                        {
                            "name": t.name,
                            "row_count": t.row_count,
                            "record_count": t.row_count,
                            "is_system": t.name.startswith("MSys") or t.name.startswith("~"),
                            "primary_key": [],
                            "indexes": [],
                            "columns": [
                                {
                                    "name": c.name,
                                    "type": c.type_name,
                                    "size": c.size,
                                }
                                for c in t.columns
                            ],
                        }
                        for t in ap_data.tables
                    ],
                    "relationships": [],
                }
    except Exception as exc:
        logger.warning("تعذر الاتصال عبر win32com (%s)، محاولة القراءة عبر access-parser...", exc)
        warnings.append(f"فشل الاتصال عبر win32com ({exc})؛ تم اللجوء إلى access-parser (جداول وأعمدة فقط).")
        ap_data = extract_with_access_parser(db_path)
        metadata = {
            "file_name": os.path.basename(db_path),
            "file_size_bytes": os.path.getsize(db_path) if os.path.exists(db_path) else None,
            "sha256": compute_file_sha256(db_path),
            "read_only": True,
            "provider": "access-parser",
        }
        schema_data = {
            "tables": [
                {
                    "name": t.name,
                    "row_count": t.row_count,
                    "record_count": t.row_count,
                    "is_system": t.name.startswith("MSys") or t.name.startswith("~"),
                    "primary_key": [],
                    "indexes": [],
                    "columns": [
                        {"name": c.name, "type": c.type_name, "size": c.size}
                        for c in t.columns
                    ],
                }
                for t in ap_data.tables
            ],
            "relationships": [],
        }

    # 1. كتابة extraction.json الموحد
    extraction_payload = {
        "metadata": metadata,
        "schema": schema_data,
        "queries": [
            {
                "name": q.name,
                "sql": q.sql,
                "query_type": q.query_type,
                "is_parameter_query": q.is_parameter_query,
            }
            for q in queries
        ],
        "forms": [f.to_dict() for f in forms],
        "warnings": warnings,
    }
    _write_json(out_path / "extraction.json", extraction_payload)

    # 2. مجلد schema/
    schema_dir = out_path / "schema"
    tables_dir = schema_dir / "tables"
    tables_dir.mkdir(parents=True, exist_ok=True)
    for tbl in schema_data.get("tables", []):
        _write_json(tables_dir / f"{sanitize_filename(tbl['name'])}.json", tbl)
    _write_json(schema_dir / "relationships.json", schema_data.get("relationships", []))

    # 3. مجلد queries/
    save_queries_to_dir(queries, out_path / "queries")

    # 4. مجلد forms_reports/ ومجلد vba/
    forms_dir = out_path / "forms_reports"
    vba_dir = out_path / "vba"
    forms_dir.mkdir(parents=True, exist_ok=True)
    vba_dir.mkdir(parents=True, exist_ok=True)

    for obj in forms:
        safe_name = sanitize_filename(obj.name)
        if obj.object_type in ("Form", "Report", "Script"):
            _write_json(forms_dir / f"{obj.object_type.lower()}_{safe_name}.json", obj.to_dict())
        if obj.vba_code:
            (vba_dir / f"{obj.object_type.lower()}_{safe_name}.vba").write_text(
                obj.vba_code, encoding="utf-8"
            )

    # 5. ملف AGENT_BRIEF.md
    brief_text = _build_agent_brief(metadata, schema_data, queries, forms, warnings)
    (out_path / "AGENT_BRIEF.md").write_text(brief_text, encoding="utf-8")

    return out_path


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]

    parser = argparse.ArgumentParser(
        description="استخراج المخطط الهيكلي وبنية الفورمز والاستعلامات من قاعدة بيانات Access (بدون بيانات صفوف)."
    )
    parser.add_argument("db_path", help="مسار ملف قاعدة البيانات (.accdb أو .mdb)")
    parser.add_argument(
        "-o",
        "--output",
        default=None,
        help="مسار مجلد الإخراج (الافتراضي: ./output/<db_name>)",
    )
    parser.add_argument("-p", "--password", default=None, help="كلمة مرور قاعدة البيانات إن وجدت")
    parser.add_argument(
        "--include-system",
        action="store_true",
        help="تضمين الجداول والكائنات النظامية (MSys* / ~*)",
    )
    parser.add_argument(
        "--no-access-app",
        action="store_true",
        help="تخطي فتح Access.Application (أسرع، لكن بدون تفاصيل الفورمز و VBA)",
    )

    args = parser.parse_args(argv)
    db_path = args.db_path.strip()

    if not os.path.exists(db_path):
        print(f"❌ الملف غير موجود: {db_path}", file=sys.stderr)
        return 1

    output_dir = args.output or os.path.join("output", Path(db_path).stem)
    out_path = run_extraction(
        db_path=db_path,
        output_dir=output_dir,
        password=args.password,
        include_system=args.include_system,
        use_access_app=not args.no_access_app,
    )
    print(f"✅ تم الاستخراج بنجاح إلى: {out_path.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
