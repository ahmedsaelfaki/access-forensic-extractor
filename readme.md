# Access Forensic Extractor

أداة مفتوحة المصدر لاستخراج المخطط الهيكلي من أي قاعدة بيانات Microsoft Access (`.mdb` / `.accdb`) باستخدام `win32com.client` (DAO)، بهدف تحويلها لاحقًا إلى تطبيقات ويب وقواعد بيانات مثل PostgreSQL.

## الميزات الحالية

- ✅ قراءة فقط (Read-Only) مع تسجيل بصمة `SHA-256` وبيانات البيئة، **ودون تفريغ أي صفوف أو سجلات حساسة** (الاكتفاء بـ `row_count`)
- ✅ استخراج الجداول والأعمدة (`type`, `size`, `required`, `allow_zero_length`, `default_value`, `auto_increment`, `validation_rule`)
- ✅ استخراج `primary_key` والفهارس (`indexes`) والعلاقات (`1:1` / `1:N` و `cascade_update` / `cascade_delete`)
- ✅ استخراج الاستعلامات المحفوظة (`name`, `sql`, `query_type`) وحفظها كملفات `.sql` مستقلة
- ✅ استخراج الفورم والتقارير والموديولات (`record_source`, `controls`, `events`, `vba_code` عبر `Access.Application` عند توفره)
- ✅ إخراج مجلد منظم وجاهز لوكيل الذكاء الاصطناعي (`extraction.json`, `schema/`, `queries/`, `forms_reports/`, `vba/`, `AGENT_BRIEF.md`)

## المتطلبات

- نظام تشغيل Windows
- Microsoft Access أو Microsoft Access Engine مثبت
- بايثون 3.8+

```bash
pip install -r requirements.txt
```

## الاستخدام السريع

### 1. اختبار الاتصال فقط
```bash
python tests/test_access_connection.py "C:/path/to/database.accdb"
```

### 2. استخراج المجلد الكامل عبر CLI
```bash
python main.py "C:/path/to/database.accdb" -o "./output/my_db"
```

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

## هيكل المشروع

```
access-forensic-extractor/
├── config/
│   └── database.example.yaml
├── requirements.txt
├── tests/
│   └── test_access_connection.py
└── src/
    └── extractor/
        ├── __init__.py
        ├── connection.py   # إدارة اتصال win32com DAO
        ├── schema.py       # جداول، أعمدة، علاقات
        ├── queries.py      # استعلامات محفوظة
        └── forms.py        # فورم، تقارير، موديولات
```

## المساهمة

هذه أداة عامة (General-purpose). ساهمت في تحسين دعم الإصدارات المختلفة من أكسيس أو إضافة مخرجات لتنسيقات أخرى (CSV, SQL, PostgreSQL DDL).

## الترخيص

MIT
