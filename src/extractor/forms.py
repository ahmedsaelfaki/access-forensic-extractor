"""استخراج الفورم (Forms) والتقارير والموديولات وأكواد VBA من قاعدة بيانات أكسيس."""

from __future__ import annotations

import logging
import os
import re
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from extractor.connection import resolve_dao_database

logger = logging.getLogger(__name__)

# ثوابت أنواع عناصر التحكم في Microsoft Access
ACCESS_CONTROL_TYPES: dict[int, str] = {
    100: "Label",
    101: "Rectangle",
    102: "Line",
    103: "Image",
    104: "CommandButton",
    105: "OptionButton",
    106: "CheckBox",
    107: "OptionGroup",
    108: "BoundObjectFrame",
    109: "TextBox",
    110: "ListBox",
    111: "ComboBox",
    112: "SubForm",
    114: "ObjectFrame",
    118: "PageBreak",
    119: "CustomControl",
    122: "ToggleButton",
    123: "TabControl",
    124: "Page",
    126: "Attachment",
    127: "WebBrowser",
    128: "NavigationControl",
    129: "NavigationButton",
}

EVENT_PROPERTIES: tuple[str, ...] = (
    "OnClick",
    "OnDblClick",
    "OnChange",
    "AfterUpdate",
    "BeforeUpdate",
    "OnEnter",
    "OnExit",
    "OnGotFocus",
    "OnLostFocus",
    "OnKeyDown",
    "OnKeyPress",
    "OnKeyUp",
    "OnMouseDown",
    "OnMouseUp",
    "OnLoad",
    "OnOpen",
    "OnClose",
    "OnCurrent",
    "OnInsert",
    "OnDelete",
    "OnFormat",
    "OnPrint",
    "OnNoData",
)


@dataclass
class ControlInfo:
    name: str
    control_type: str
    control_source: str | None = None
    row_source: str | None = None
    events: dict[str, str] = field(default_factory=dict)


@dataclass
class FormObject:
    name: str
    object_type: str
    is_system: bool = False
    record_source: str | None = None
    controls: list[ControlInfo] = field(default_factory=list)
    vba_code: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "type": self.object_type,
            "is_system": self.is_system,
            "record_source": self.record_source,
            "controls": [
                {
                    "name": c.name,
                    "type": c.control_type,
                    "control_source": c.control_source,
                    "row_source": c.row_source,
                    "events": c.events,
                }
                for c in self.controls
            ],
            "vba_code": self.vba_code,
        }


def _clean_str(val: Any) -> str | None:
    if val is None:
        return None
    s = str(val).strip()
    return s if s else None


def _extract_events(com_obj: Any) -> dict[str, str]:
    events: dict[str, str] = {}
    for prop in EVENT_PROPERTIES:
        try:
            val = _clean_str(getattr(com_obj, prop, None))
            if val:
                events[prop] = val
        except Exception:
            continue
    return events


def _extract_controls_from_container(container_obj: Any) -> list[ControlInfo]:
    controls: list[ControlInfo] = []
    try:
        raw_controls = container_obj.Controls
    except Exception:
        return controls

    for ctrl in raw_controls:
        try:
            ctrl_name = str(getattr(ctrl, "Name", ""))
            raw_type = getattr(ctrl, "ControlType", None)
            ctrl_type = ACCESS_CONTROL_TYPES.get(raw_type, f"ControlType_{raw_type}")
            control_source = _clean_str(getattr(ctrl, "ControlSource", None))
            row_source = _clean_str(getattr(ctrl, "RowSource", None))
            events = _extract_events(ctrl)

            controls.append(
                ControlInfo(
                    name=ctrl_name,
                    control_type=ctrl_type,
                    control_source=control_source,
                    row_source=row_source,
                    events=events,
                )
            )
        except Exception as exc:
            logger.debug("تخطي عنصر تحكم غير قابل للقراءة: %s", exc)
    return controls


def _read_module_lines(module_obj: Any) -> str | None:
    try:
        count = int(getattr(module_obj, "CountOfLines", 0) or 0)
        if count <= 0:
            return None
        return str(module_obj.Lines(1, count))
    except Exception:
        return None


_STRUCTURAL_BLOCKS: frozenset[str] = frozenset(
    {
        "Form",
        "Report",
        "Section",
        "FormHeader",
        "FormFooter",
        "PageHeaderSection",
        "PageFooterSection",
        "Detail",
        "GroupHeader",
        "GroupFooter",
    }
)

_EVENT_PROP_SET: frozenset[str] = frozenset(EVENT_PROPERTIES)


def _read_exported_text(file_path: Path) -> str:
    """قراءة ملف نصي مُصدَّر عبر Access SaveAsText مع اكتشاف الترميز."""
    raw = file_path.read_bytes()
    if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
        return raw.decode("utf-16", errors="replace")
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig", errors="replace")
    for enc in ("utf-8", "cp1256", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _unquote_access_prop(val: str) -> str:
    s = val.strip()
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        return s[1:-1].replace('""', '"')
    return s


def parse_save_as_text(text: str, object_type: str) -> tuple[str | None, list[ControlInfo], str | None]:
    """تحليل مخرجات Access SaveAsText لاستخراج record_source و controls و vba_code."""
    if object_type == "Module":
        cleaned = text.strip()
        return None, [], (cleaned if cleaned else None)

    vba_code: str | None = None
    design_text = text

    marker = re.search(r"^\s*CodeBehindForm\s*$", text, flags=re.MULTILINE)
    if marker:
        design_text = text[: marker.start()]
        code_part = text[marker.end() :].strip()
        vba_code = code_part if code_part else None

    record_source: str | None = None
    controls: list[ControlInfo] = []
    stack: list[dict[str, Any]] = []

    for raw_line in design_text.splitlines():
        stripped = raw_line.strip()
        if not stripped:
            continue

        if stripped.startswith("Begin ") or stripped == "Begin":
            block_type = stripped[6:].strip() if stripped.startswith("Begin ") else "Unknown"
            stack.append({"block_type": block_type, "props": {}})
            continue

        if stripped == "End":
            if not stack:
                continue
            finished = stack.pop()
            btype = finished["block_type"]
            props = finished["props"]
            if btype in ("Form", "Report") and record_source is None:
                rs = _clean_str(props.get("RecordSource"))
                if rs:
                    record_source = rs
            elif btype not in _STRUCTURAL_BLOCKS:
                ctrl_name = _clean_str(props.get("Name"))
                if ctrl_name:
                    events = {
                        k: v for k, v in props.items() if k in _EVENT_PROP_SET and _clean_str(v)
                    }
                    controls.append(
                        ControlInfo(
                            name=ctrl_name,
                            control_type=btype,
                            control_source=_clean_str(props.get("ControlSource")),
                            row_source=_clean_str(props.get("RowSource")),
                            events=events,
                        )
                    )
            continue

        if "=" in stripped and stack:
            key, _, val = stripped.partition("=")
            key = key.strip()
            val_clean = _unquote_access_prop(val)
            stack[-1]["props"][key] = val_clean
            if len(stack) == 1 and key == "RecordSource" and record_source is None:
                record_source = _clean_str(val_clean)

    return record_source, controls, vba_code


def _open_access_app(db_path: str, password: str | None = None) -> Any:
    import win32com.client  # type: ignore

    app = win32com.client.DispatchEx("Access.Application")
    app.Visible = False
    try:
        app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
    except Exception:
        pass
    abs_path = os.path.abspath(db_path)
    if password:
        app.OpenCurrentDatabase(abs_path, False, password)
    else:
        app.OpenCurrentDatabase(abs_path, False)
    try:
        app.DoCmd.SetWarnings(False)
    except Exception:
        pass
    return app


def _enrich_with_access_app(
    objects: list[FormObject],
    db_path: str,
    password: str | None = None,
    existing_app: Any | None = None,
) -> list[str]:
    """استخراج تصميم الفورمز والتقارير وأكواد VBA عبر SaveAsText في Access.Application."""
    warnings: list[str] = []
    if not objects:
        return warnings

    app = existing_app
    owns_app = existing_app is None
    opened_db = False

    if owns_app:
        try:
            app = _open_access_app(db_path, password=password)
            opened_db = True
        except Exception as exc:
            warnings.append(
                f"تعذر تشغيل Microsoft Access (Access.Application) لاستخراج تفاصيل الفورمز و VBA: {exc}. "
                "تم الاكتفاء بأسماء الكائنات من DAO."
            )
            return warnings

    ac_type_map = {
        "Form": 2,    # acForm
        "Report": 3,  # acReport
        "Module": 5,  # acModule
    }

    try:
        try:
            app.DoCmd.SetWarnings(False)
        except Exception:
            pass

        with tempfile.TemporaryDirectory() as tmpdir:
            for idx, obj in enumerate(objects):
                if obj.is_system:
                    continue
                ac_type = ac_type_map.get(obj.object_type)
                if ac_type is None:
                    continue

                tmp_file = Path(tmpdir) / f"obj_{idx}.txt"
                try:
                    app.SaveAsText(ac_type, obj.name, str(tmp_file))
                    exported = _read_exported_text(tmp_file)
                    record_source, controls, vba_code = parse_save_as_text(
                        exported, obj.object_type
                    )
                    obj.record_source = record_source
                    obj.controls = controls
                    obj.vba_code = vba_code
                except Exception as exc:
                    warnings.append(
                        f"تعذر استخراج تفاصيل {obj.object_type} '{obj.name}': {exc}"
                    )
                    err_str = str(exc)
                    if db_path and ("-2147023170" in err_str or "-2147023174" in err_str or "RPC" in err_str):
                        try:
                            app = _open_access_app(db_path, password=password)
                            owns_app = True
                            opened_db = True
                        except Exception:
                            pass
    finally:
        if owns_app:
            if opened_db:
                try:
                    app.CloseCurrentDatabase()
                except Exception:
                    pass
            try:
                app.Quit()
            except Exception:
                pass

    return warnings


def extract_forms_with_warnings(
    db_or_conn: Any,
    db_path: str | None = None,
    password: str | None = None,
    include_system: bool = False,
    use_access_app: bool = True,
) -> tuple[list[FormObject], list[str]]:
    """استخراج الفورم والتقارير والموديولات مع تفاصيلها وتحذيراتها إن وُجدت."""
    database = resolve_dao_database(db_or_conn)
    if db_path is None and hasattr(db_or_conn, "db_path"):
        db_path = db_or_conn.db_path
    if password is None and hasattr(db_or_conn, "password"):
        password = db_or_conn.password

    objects: list[FormObject] = []
    warnings: list[str] = []

    container_names = ("Forms", "Reports", "Modules", "Scripts")

    for container_name in container_names:
        try:
            container = database.Containers(container_name)
        except Exception:
            continue

        try:
            documents = container.Documents
        except Exception as exc:
            msg = f"تعذر الوصول إلى مستندات حاوية {container_name}: {exc}"
            logger.warning(msg)
            warnings.append(msg)
            continue

        for doc in documents:
            try:
                name = str(doc.Name)
                is_system = name.startswith("~") or name.startswith("MSys")
                if is_system and not include_system:
                    continue
                objects.append(
                    FormObject(
                        name=name,
                        object_type=container_name.rstrip("s"),
                        is_system=is_system,
                    )
                )
            except Exception as exc:
                logger.warning("تخطي كائن غير قابل للقراءة في %s: %s", container_name, exc)

    existing_app = getattr(db_or_conn, "access_app", None)
    if use_access_app and objects:
        if db_path or existing_app is not None:
            warnings.extend(
                _enrich_with_access_app(
                    objects,
                    db_path or "",
                    password=password,
                    existing_app=existing_app,
                )
            )
        else:
            warnings.append(
                "لم يتم تمرير مسار الملف (db_path)، لذا تعذر فتح Access.Application لاستخراج "
                "تفاصيل الفورمز و VBA (vba_code = null)."
            )

    return objects, warnings


def extract_forms(
    db_or_conn: Any,
    include_system: bool = False,
    use_access_app: bool = True,
) -> list[FormObject]:
    """استخراج قائمة الفورم والتقارير والموديولات (واجهة متوافقة مع README)."""
    objects, _ = extract_forms_with_warnings(
        db_or_conn,
        include_system=include_system,
        use_access_app=use_access_app,
    )
    return objects
