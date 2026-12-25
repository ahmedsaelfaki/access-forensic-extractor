"""نقطة الدخول الرئيسية (CLI) لاستخراج مخطط وبنية قاعدة بيانات Microsoft Access."""

from __future__ import annotations

import os
import sys

_SRC_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "src")
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)

from extractor.cli import main, run_extraction  # noqa: E402, F401

if __name__ == "__main__":
    raise SystemExit(main())
