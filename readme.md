# Access Forensic Extractor

أداة مفتوحة المصدر لاستخراج المخطط الهيكلي وبنية الاستعلامات والنماذج من أي قاعدة بيانات Microsoft Access (`.mdb` / `.accdb`) بطريقة القراءة فقط (Read-Only) **ودون تفريغ أي صفوف أو سجلات حساسة**، لإنتاج مجلد منظّم وجاهز للهندسة العكسية وبناء قواعد البيانات (مثل PostgreSQL) وتطوير الواجهات.

## الميزات الرئيسية

- ✅ **الخصوصية أولاً (Read-Only & No Row Data):** لا يتم تفريغ أي سجلات أو بيانات فعلية من الجداول؛ يُكتفى بعدد الصفوف (`row_count`) مع تسجيل بصمة `SHA-256` وبيانات البيئة.
- ✅ **استخراج المخطط الكامل (`schema.py`):** الجداول، الأعمدة (`type`, `size`, `required`, `allow_zero_length`, `default_value`, `auto_increment`, `validation_rule`)، `primary_key`، الفهارس (`indexes`)، والعلاقات (`1:1` / `1:N`، `cascade_update`، `cascade_delete`).
- ✅ **استخراج الاستعلامات (`queries.py`):** `name`, `sql` الأصلي، و`query_type`، مع حفظ كل استعلام كملف `.sql` مستقل.
- ✅ **استخراج النماذج والتقارير و VBA (`forms.py`):** استخراج `record_source`، وعناصر التحكم `controls` (`control_source`, `row_source`, `events`)، وأكواد `vba_code` عبر `Access.Application` (`SaveAsText`) عند توفره، مع تسجيل أي تحذيرات دون إسقاط العملية.
- ✅ **اتصال مرن (`connection.py` & `access_reader.py`):** يدعم `DAO` المباشر، أو `Access.Application.CurrentDb` (يعمل حتى بين Python 64-bit و Office 32-bit)، مع بديل `ADO` و `access-parser` (Pure Python للجداول والأعمدة).
- ✅ **حزمة مخرجات جاهزة لوكيل الذكاء الاصطناعي:** `extraction.json` ومجلدات مجزأة (`schema/`, `queries/`, `forms_reports/`, `vba/`) وملف `AGENT_BRIEF.md`.

## المتطلبات

- نظام تشغيل Windows
- بايثون 3.10+
- Microsoft Access أو Microsoft Access Database Engine (اختياري؛ في حال عدم توفره يعمل `access-parser` لاستخراج الجداول والأعمدة)

```bash
pip install -e .
# أو لتثبيت الاعتماديات فقط:
pip install -r requirements.txt
```

## الاستخدام السريع

### 1. اختبار الاتصال فقط
```bash
python tests/test_access_connection.py "C:/path/to/database.accdb"
```

### 2. استخراج المجلد الكامل عبر CLI
```bash
access-extractor "C:/path/to/database.accdb" -o "./output/my_db"
# أو مباشرة عبر بايثون:
python main.py "C:/path/to/database.accdb" -o "./output/my_db"
```

خيارات إضافية:
- `-p <password>` / `--password <password>`: كلمة مرور قاعدة البيانات إن وجدت.
- `--include-system`: تضمين الجداول والكائنات النظامية (`MSys*` / `~*`).
- `--no-access-app`: تخطي تشغيل `Access.Application` (أسرع لاستخراج المخطط والاستعلامات فقط).

### 3. الاستخراج البرمجي (Python API)
```python
from extractor.connection import AccessConnection
from extractor.schema import extract_schema
from extractor.queries import extract_queries
from extractor.forms import extract_forms
import json

with AccessConnection("C:/path/to/database.accdb", read_only=True) as db:
    result = {
        "schema": extract_schema(db),
        "queries": [
            {"name": q.name, "sql": q.sql, "query_type": q.query_type}
            for q in extract_queries(db)
        ],
        "forms": [f.to_dict() for f in extract_forms(db)],
    }

with open("extraction.json", "w", encoding="utf-8") as f:
    json.dump(result, f, ensure_ascii=False, indent=2)
```

## بنية مجلد المخرجات

```text
output/my_db/
├── AGENT_BRIEF.md        # ملخص وإرشادات العمل للوكيل مع التحذيرات
├── extraction.json       # الملف الموحد (metadata, schema, queries, forms, warnings)
├── schema/
│   ├── relationships.json
│   └── tables/*.json
├── queries/*.sql
├── forms_reports/*.json
└── vba/*.vba
```

## هيكل المشروع

```text
access-forensic-extractor/
├── pyproject.toml                  # إعدادات الحزمة وأمر access-extractor
├── main.py                         # نقطة تشغيل متوافقة للـ CLI
├── requirements.txt
├── config/
│   └── database.example.yaml
├── src/
│   └── extractor/
│       ├── __init__.py
│       ├── cli.py                  # منطق CLI وتجميع مجلد المخرجات
│       ├── connection.py           # إدارة اتصال DAO / Access.Application / ADO + SHA-256
│       ├── access_reader.py        # قارئ Pure Python عبر access-parser
│       ├── schema.py               # الجداول، الأعمدة، المفاتيح، الفهارس، العلاقات
│       ├── queries.py              # الاستعلامات المحفوظة وتصدير .sql
│       └── forms.py                # النماذج، التقارير، الموديولات، وعناصر التحكم/VBA
└── tests/
    ├── test_access_connection.py   # اختبار الاتصال بقاعدة بيانات فعلية
    └── test_extractor_unit.py      # اختبارات الوحدة
```

## الاختبارات

```bash
python -m unittest tests/test_extractor_unit.py -v
```

## المساهمة

هذه أداة عامة (General-purpose). نرحب بالمساهمات لتحسين دعم إصدارات Access المختلفة وتوسيع اختبارات التوافق.

## الترخيص

MIT
