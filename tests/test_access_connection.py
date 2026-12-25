"""اختبار الاتصال بقاعدة بيانات أكسيس.

يدعم طريقتين (بالترتيب):
1. access-parser (Pure Python - لا يحتاج لتثبيت محرك أكسيس) - المفضل
2. win32com (DAO/ADO - يحتاج Microsoft Access Database Engine)

يطبع فقط المخطط الهيكلي (جداول، أعمدة، عدد صفوف) دون طباعة بيانات الصفوف الفعلية.
"""

from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))

from extractor.access_reader import AccessParserReader  # noqa: E402


def test_with_access_parser(db_path: str) -> bool:
    """محاولة قراءة القاعدة باستخدام access-parser (المخطط الهيكلي فقط)."""
    try:
        reader = AccessParserReader(db_path)
        reader.open()
        data = reader.read_all()
        reader.close()

        print(f"✅ القراءة ناجحة! (طريقة: access-parser - Pure Python)")
        print(f"📂 عدد الجداول: {len(data.tables)}")

        for table in data.tables:
            cols_info = ", ".join(
                f"{c.name}({c.type_name})" for c in table.columns[:5]
            )
            if len(table.columns) > 5:
                cols_info += "..."
            print(f"   - {table.name}: {len(table.columns)} عمود، {table.row_count} صف")
            print(f"     الأعمدة: {cols_info}")

        return True
    except ImportError as exc:
        print(f"⚠️  access-parser غير مثبت: {exc}")
        return False
    except Exception as exc:  # noqa: BLE001
        print(f"❌ فشل القراءة عبر access-parser: {exc}")
        return False


def test_with_win32com(db_path: str) -> bool:
    """محاولة قراءة القاعدة باستخدام win32com (DAO مع fallback إلى ADO).

    يستخرج فقط المخطط الهيكلي (جداول، أعمدة، عدد صفوف) دون طباعة بيانات
    الصفوف الفعلية.
    """
    try:
        from extractor.connection import AccessConnection  # noqa: E402
    except ImportError as exc:
        print(f"⚠️  win32com/pywin32 غير مثبت: {exc}")
        return False

    try:
        with AccessConnection(db_path, read_only=True) as db:
            provider = db.provider or "غير معروف"
            print(f"✅ الاتصال ناجح! (طريقة: win32com - {provider})")

            database = db.database
            tables = list(database.TableDefs)
            print(f"📂 عدد الجداول: {len(tables)}")

            for table_def in tables:
                name = table_def.Name
                # تخطي الجداول النظامية والمؤقتة
                if name.startswith("MSys") or name.startswith("~"):
                    continue

                try:
                    record_count = table_def.RecordCount
                except Exception:
                    record_count = None

                try:
                    fields = list(table_def.Fields)
                except Exception:
                    fields = []

                cols_info = ", ".join(
                    f"{f.Name}({getattr(f, 'Type', '?')})" for f in fields[:5]
                )
                if len(fields) > 5:
                    cols_info += "..."

                print(f"   - {name}: {len(fields)} عمود، {record_count} صف")
                print(f"     الأعمدة: {cols_info}")

        return True
    except Exception as exc:  # noqa: BLE001
        print(f"❌ فشل القراءة عبر win32com: {exc}")
        return False


def main() -> None:
    # تأكد من طباعة آمنة للرموز (emoji / العربية) على ترميزات Windows (cp1252).
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]

    if len(sys.argv) < 2:
        print("الاستخدام: python tests/test_access_connection.py <مسار_قاعدة_البيانات>")
        sys.exit(1)

    db_path = sys.argv[1].strip()

    if not os.path.exists(db_path):
        print(f"❌ الملف غير موجود: {db_path}")
        sys.exit(1)

    print(f"🔍 قراءة الملف: {db_path}\n")

    # المحاولة الأولى: access-parser (بدون need لمحرك أكسيس)
    if test_with_access_parser(db_path):
        sys.exit(0)

    # المحاولة الثانية: win32com (DAO/ADO) كبديل
    print("\n🔄 جرب الطريقة البديلة (win32com / DAO)...\n")
    if test_with_win32com(db_path):
        sys.exit(0)

    print("\n❌ جميع الطرق فشلت.")
    print("\n💡 الحلول المقترحة:")
    print("   1. ثبّت access-parser: pip install access-parser")
    print("   2. أو ثبّت Microsoft Access Database Engine واستخدم win32com")
    print("      (pip install pywin32)")
    sys.exit(1)


if __name__ == "__main__":
    main()