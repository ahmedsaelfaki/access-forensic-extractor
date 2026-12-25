"""استخراج المخطط الهيكلي (جداول، أعمدة، مفاتيح، فهارس، علاقات) من قاعدة بيانات أكسيس."""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from typing import Any

from extractor.connection import resolve_dao_database

logger = logging.getLogger(__name__)

# ثوابت DAO لخصائص الحقول والعلاقات
DAO_ATTR_AUTO_INCREMENT = 16       # dbAutoIncrField (0x10)
DAO_REL_UNIQUE = 1                 # dbRelationUnique (0x1) -> 1:1
DAO_REL_DONT_ENFORCE = 2           # dbRelationDontEnforce (0x2)
DAO_REL_UPDATE_CASCADE = 256       # dbRelationUpdateCascade (0x100)
DAO_REL_DELETE_CASCADE = 4096      # dbRelationDeleteCascade (0x1000)


@dataclass
class Column:
    name: str
    type_name: str
    type_code: int
    size: int
    required: bool
    allow_zero_length: bool
    default_value: Any = None
    auto_increment: bool = False
    validation_rule: str | None = None


@dataclass
class IndexInfo:
    name: str
    columns: list[str] = field(default_factory=list)
    unique: bool = False
    primary: bool = False


@dataclass
class Table:
    name: str
    columns: list[Column] = field(default_factory=list)
    primary_key: list[str] = field(default_factory=list)
    indexes: list[IndexInfo] = field(default_factory=list)
    record_count: int | None = None
    is_system: bool = False


@dataclass
class Relationship:
    name: str
    table: str
    foreign_table: str
    columns: list[str] = field(default_factory=list)
    foreign_columns: list[str] = field(default_factory=list)
    relationship_type: str = "1:N"
    cascade_update: bool = False
    cascade_delete: bool = False
    enforce_referential_integrity: bool = True


def _dao_type_name(type_code: int) -> str:
    """تحويل رمز نوع DAO إلى اسم تقريبي."""
    type_map = {
        1: "boolean",
        2: "byte",
        3: "integer",
        4: "long",
        5: "currency",
        6: "single",
        7: "double",
        8: "datetime",
        10: "text",
        11: "ole_object",
        12: "memo",
        13: "hyperlink",
        14: "replication_id",
        15: "guid",
        16: "big_int",
        17: "decimal",
        18: "varbinary",
        19: "long_binary",
        20: "decimal",
        101: "attachment",
        102: "short_text",
        103: "long_text",
        104: "complex_byte",
        105: "complex_integer",
        106: "complex_long",
        107: "complex_single",
        108: "complex_double",
        109: "complex_guid",
        110: "complex_decimal",
    }
    return type_map.get(type_code, f"unknown_{type_code}")


def _clean_optional_str(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text if text else None


def _extract_indexes(table_def: Any) -> tuple[list[str], list[IndexInfo]]:
    """استخراج الفهارس والمفتاح الأساسي من TableDef.Indexes."""
    primary_key: list[str] = []
    indexes: list[IndexInfo] = []

    try:
        raw_indexes = table_def.Indexes
    except Exception:
        return primary_key, indexes

    for idx in raw_indexes:
        try:
            idx_name = str(getattr(idx, "Name", ""))
            is_primary = bool(getattr(idx, "Primary", False))
            is_unique = bool(getattr(idx, "Unique", False))
            cols: list[str] = []
            try:
                for f in idx.Fields:
                    cols.append(str(f.Name))
            except Exception:
                pass

            indexes.append(
                IndexInfo(
                    name=idx_name,
                    columns=cols,
                    unique=is_unique,
                    primary=is_primary,
                )
            )
            if is_primary and cols:
                primary_key = list(cols)
        except Exception as exc:
            logger.warning("تخطي فهرس غير قابل للقراءة في %s: %s", getattr(table_def, "Name", "?"), exc)

    return primary_key, indexes


def extract_tables(db_or_conn: Any, include_system: bool = False) -> list[Table]:
    """استخراج جميع الجداول وأعمدةها وفهارسها ومفاتيحها الأساسية (بدون أي صفوف)."""
    database = resolve_dao_database(db_or_conn)
    tables: list[Table] = []

    for table_def in database.TableDefs:
        name = table_def.Name

        if name.startswith("MSys") or name.startswith("~"):
            if not include_system:
                continue
            is_system = True
        else:
            is_system = False

        try:
            record_count = int(table_def.RecordCount)
        except Exception:
            record_count = None

        primary_key, indexes = _extract_indexes(table_def)
        table = Table(
            name=name,
            primary_key=primary_key,
            indexes=indexes,
            record_count=record_count,
            is_system=is_system,
        )

        for field_obj in table_def.Fields:
            attrs = int(getattr(field_obj, "Attributes", 0) or 0)
            col = Column(
                name=field_obj.Name,
                type_name=_dao_type_name(field_obj.Type),
                type_code=field_obj.Type,
                size=getattr(field_obj, "Size", 0),
                required=bool(getattr(field_obj, "Required", False)),
                allow_zero_length=bool(getattr(field_obj, "AllowZeroLength", True)),
                default_value=_clean_optional_str(getattr(field_obj, "DefaultValue", None)),
                auto_increment=bool(attrs & DAO_ATTR_AUTO_INCREMENT),
                validation_rule=_clean_optional_str(getattr(field_obj, "ValidationRule", None)),
            )
            table.columns.append(col)

        tables.append(table)
        logger.debug("تم استخراج الجدول: %s (%d عمود)", name, len(table.columns))

    return tables


def extract_relationships(db_or_conn: Any) -> list[Relationship]:
    """استخراج العلاقات بين الجداول مع نوعها وخيارات التتالي (Cascade)."""
    database = resolve_dao_database(db_or_conn)
    relationships: list[Relationship] = []

    try:
        relation_defs = database.Relations
    except Exception as exc:
        logger.warning("تعذر استخراج العلاقات: %s", exc)
        return relationships

    for rel in relation_defs:
        try:
            attrs = int(getattr(rel, "Attributes", 0) or 0)
            rel_type = "1:1" if (attrs & DAO_REL_UNIQUE) else "1:N"
            cascade_update = bool(attrs & DAO_REL_UPDATE_CASCADE)
            cascade_delete = bool(attrs & DAO_REL_DELETE_CASCADE)
            enforce_ri = not bool(attrs & DAO_REL_DONT_ENFORCE)

            rel_obj = Relationship(
                name=rel.Name,
                table=rel.Table,
                foreign_table=rel.ForeignTable,
                relationship_type=rel_type,
                cascade_update=cascade_update,
                cascade_delete=cascade_delete,
                enforce_referential_integrity=enforce_ri,
            )

            try:
                for field_obj in rel.Fields:
                    rel_obj.columns.append(field_obj.Name)
                    rel_obj.foreign_columns.append(field_obj.ForeignName)
            except Exception:
                pass

            relationships.append(rel_obj)
            logger.debug(
                "تم استخراج العلاقة: %s (%s -> %s, %s)",
                rel.Name,
                rel.Table,
                rel.ForeignTable,
                rel_type,
            )
        except Exception as exc:
            logger.warning("تخطي علاقة غير صالحة: %s", exc)

    return relationships


def extract_schema(db_or_conn: Any, include_system: bool = False) -> dict[str, Any]:
    """استخراج المخطط الكامل كقاموس قابل للتسلسل (JSON/YAML) بدون أي صفوف."""
    tables = extract_tables(db_or_conn, include_system=include_system)
    relationships = extract_relationships(db_or_conn)

    return {
        "tables": [
            {
                "name": t.name,
                "row_count": t.record_count,
                "record_count": t.record_count,
                "is_system": t.is_system,
                "primary_key": t.primary_key,
                "indexes": [
                    {
                        "name": idx.name,
                        "columns": idx.columns,
                        "unique": idx.unique,
                        "primary": idx.primary,
                    }
                    for idx in t.indexes
                ],
                "columns": [
                    {
                        "name": c.name,
                        "type": c.type_name,
                        "type_code": c.type_code,
                        "size": c.size,
                        "required": c.required,
                        "allow_zero_length": c.allow_zero_length,
                        "default_value": c.default_value,
                        "auto_increment": c.auto_increment,
                        "validation_rule": c.validation_rule,
                    }
                    for c in t.columns
                ],
            }
            for t in tables
        ],
        "relationships": [
            {
                "name": r.name,
                "table": r.table,
                "foreign_table": r.foreign_table,
                "columns": r.columns,
                "foreign_columns": r.foreign_columns,
                "relationship_type": r.relationship_type,
                "type": r.relationship_type,
                "cascade_update": r.cascade_update,
                "cascade_delete": r.cascade_delete,
                "enforce_referential_integrity": r.enforce_referential_integrity,
            }
            for r in relationships
        ],
    }
