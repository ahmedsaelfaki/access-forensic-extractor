"""اختبارات وحدة شاملة للتحقق من عقد الاستخراج والمخرجات دون لمس بيانات حساسة."""

from __future__ import annotations

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

ROOT_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
SRC_DIR = os.path.join(ROOT_DIR, "src")
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)
if SRC_DIR not in sys.path:
    sys.path.insert(0, SRC_DIR)

import main as cli_main  # noqa: E402
from extractor.connection import AccessConnection, compute_file_sha256, resolve_dao_database  # noqa: E402
from extractor.forms import extract_forms, extract_forms_with_warnings, parse_save_as_text  # noqa: E402
from extractor.queries import extract_queries, save_queries_to_dir  # noqa: E402
from extractor.schema import extract_schema  # noqa: E402


def _make_mock_dao_db():
    col_id = SimpleNamespace(
        Name="PatientID",
        Type=4,
        Size=4,
        Required=True,
        AllowZeroLength=False,
        DefaultValue=None,
        Attributes=16,  # AutoIncrement
        ValidationRule=">0",
    )
    col_name = SimpleNamespace(
        Name="FullName",
        Type=10,
        Size=100,
        Required=True,
        AllowZeroLength=False,
        DefaultValue="",
        Attributes=0,
        ValidationRule="",
    )
    idx_pk = SimpleNamespace(
        Name="PrimaryKey",
        Primary=True,
        Unique=True,
        Fields=[SimpleNamespace(Name="PatientID")],
    )
    idx_name = SimpleNamespace(
        Name="IX_FullName",
        Primary=False,
        Unique=False,
        Fields=[SimpleNamespace(Name="FullName")],
    )
    tbl_patients = SimpleNamespace(
        Name="Patients",
        RecordCount=42,
        Fields=[col_id, col_name],
        Indexes=[idx_pk, idx_name],
    )
    tbl_sys = SimpleNamespace(
        Name="MSysObjects",
        RecordCount=99,
        Fields=[],
        Indexes=[],
    )

    rel_1n = SimpleNamespace(
        Name="Patients_Visits",
        Table="Patients",
        ForeignTable="Visits",
        Attributes=256 | 4096,  # Cascade update + delete, 1:N
        Fields=[SimpleNamespace(Name="PatientID", ForeignName="PatientID")],
    )
    rel_11 = SimpleNamespace(
        Name="Patients_Profile",
        Table="Patients",
        ForeignTable="PatientProfiles",
        Attributes=1,  # dbRelationUnique -> 1:1
        Fields=[SimpleNamespace(Name="PatientID", ForeignName="PatientID")],
    )

    q_select = SimpleNamespace(
        Name="qryActivePatients",
        SQL="SELECT PatientID, FullName FROM Patients;",
        Type=0,
    )
    q_hidden = SimpleNamespace(
        Name="~sq_fPatients",
        SQL="SELECT * FROM Patients;",
        Type=0,
    )

    containers = {
        "Forms": SimpleNamespace(Documents=[SimpleNamespace(Name="frmPatients")]),
        "Reports": SimpleNamespace(Documents=[SimpleNamespace(Name="rptSummary")]),
        "Modules": SimpleNamespace(Documents=[SimpleNamespace(Name="modHelpers")]),
    }

    class MockDB:
        Version = "12.0"
        TableDefs = [tbl_patients, tbl_sys]
        Relations = [rel_1n, rel_11]
        QueryDefs = [q_select, q_hidden]

        def Containers(self, name: str):
            if name not in containers:
                raise KeyError(name)
            return containers[name]

    return MockDB()


class MockAccessConnection:
    def __init__(self, db_path: str, mock_db):
        self.db_path = db_path
        self.password = None
        self.read_only = True
        self._database = mock_db
        self._provider = "DAO"

    @property
    def database(self):
        return self._database

    @property
    def provider(self):
        return self._provider

    def get_metadata(self):
        return {
            "file_name": os.path.basename(self.db_path),
            "file_size_bytes": os.path.getsize(self.db_path),
            "sha256": compute_file_sha256(self.db_path),
            "read_only": True,
            "provider": "DAO",
            "dao_version": "12.0",
            "database_version": "12.0",
        }

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        return None


class TestExtractorUpgrade(unittest.TestCase):
    def test_resolve_dao_database_accepts_conn_and_raw_db(self):
        mock_db = _make_mock_dao_db()
        conn = MockAccessConnection("dummy.accdb", mock_db)
        self.assertIs(resolve_dao_database(conn), mock_db)
        self.assertIs(resolve_dao_database(mock_db), mock_db)

        ado_conn = SimpleNamespace(provider="ADO", database=None)
        with self.assertRaises(RuntimeError):
            resolve_dao_database(ado_conn)

    def test_schema_extraction_keys_indexes_relationships(self):
        mock_db = _make_mock_dao_db()
        conn = MockAccessConnection("dummy.accdb", mock_db)
        schema_from_conn = extract_schema(conn)
        schema_from_db = extract_schema(mock_db)
        self.assertEqual(schema_from_conn, schema_from_db)

        self.assertEqual(len(schema_from_conn["tables"]), 1)
        tbl = schema_from_conn["tables"][0]
        self.assertEqual(tbl["name"], "Patients")
        self.assertEqual(tbl["row_count"], 42)
        self.assertEqual(tbl["primary_key"], ["PatientID"])
        self.assertEqual(len(tbl["indexes"]), 2)
        self.assertTrue(tbl["indexes"][0]["primary"])
        self.assertTrue(tbl["indexes"][0]["unique"])

        col_id = tbl["columns"][0]
        self.assertTrue(col_id["auto_increment"])
        self.assertEqual(col_id["validation_rule"], ">0")

        rels = schema_from_conn["relationships"]
        self.assertEqual(rels[0]["relationship_type"], "1:N")
        self.assertTrue(rels[0]["cascade_update"])
        self.assertTrue(rels[0]["cascade_delete"])
        self.assertEqual(rels[1]["relationship_type"], "1:1")
        self.assertFalse(rels[1]["cascade_delete"])

    def test_queries_and_save_files(self):
        mock_db = _make_mock_dao_db()
        queries = extract_queries(mock_db)
        self.assertEqual(len(queries), 1)
        self.assertEqual(queries[0].name, "qryActivePatients")
        self.assertEqual(queries[0].query_type, "select")

        with tempfile.TemporaryDirectory() as tmpdir:
            files = save_queries_to_dir(queries, tmpdir)
            self.assertEqual(len(files), 1)
            content = Path(files[0]).read_text(encoding="utf-8")
            self.assertIn("SELECT PatientID, FullName FROM Patients;", content)

    def test_forms_graceful_warning_when_access_app_unavailable(self):
        mock_db = _make_mock_dao_db()
        with patch("win32com.client.DispatchEx", side_effect=RuntimeError("No Access installed")):
            objs, warnings = extract_forms_with_warnings(mock_db, db_path="dummy.accdb", use_access_app=True)
        self.assertEqual(len(objs), 3)
        self.assertTrue(any("Access.Application" in w for w in warnings))
        self.assertIsNone(objs[0].vba_code)
        self.assertEqual(objs[0].to_dict()["type"], "Form")

        # توافق extract_forms مع README
        objs2 = extract_forms(mock_db, use_access_app=False)
        self.assertEqual(len(objs2), 3)

    def test_parse_save_as_text_form_and_vba(self):
        sample = """Version =20
Begin Form
    RecordSource ="Patients"
    Begin Section
        Begin TextBox
            Name ="txtFullName"
            ControlSource ="FullName"
            AfterUpdate ="[Event Procedure]"
        End
        Begin CommandButton
            Name ="btnSave"
            OnClick ="[Event Procedure]"
        End
    End
End
CodeBehindForm
Attribute VB_GlobalNameSpace = False
Option Compare Database
Private Sub btnSave_Click()
    DoCmd.Save
End Sub
"""
        rs, ctrls, vba = parse_save_as_text(sample, "Form")
        self.assertEqual(rs, "Patients")
        self.assertEqual(len(ctrls), 2)
        self.assertEqual(ctrls[0].name, "txtFullName")
        self.assertEqual(ctrls[0].control_type, "TextBox")
        self.assertEqual(ctrls[0].control_source, "FullName")
        self.assertEqual(ctrls[0].events, {"AfterUpdate": "[Event Procedure]"})
        self.assertEqual(ctrls[1].name, "btnSave")
        self.assertEqual(ctrls[1].events, {"OnClick": "[Event Procedure]"})
        self.assertIn("Private Sub btnSave_Click()", vba)

    def test_cli_run_extraction_bundle_without_row_data(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            db_file = Path(tmpdir) / "sample.accdb"
            db_file.write_bytes(b"mock-access-binary")
            out_dir = Path(tmpdir) / "out"
            mock_db = _make_mock_dao_db()

            with patch("extractor.cli.AccessConnection", return_value=MockAccessConnection(str(db_file), mock_db)):
                with patch("win32com.client.DispatchEx", side_effect=RuntimeError("No Access")):
                    cli_main.run_extraction(str(db_file), out_dir, use_access_app=True)

            extraction = json.loads((out_dir / "extraction.json").read_text(encoding="utf-8"))
            self.assertIn("schema", extraction)
            self.assertIn("queries", extraction)
            self.assertIn("forms", extraction)
            self.assertIn("warnings", extraction)
            self.assertIn("sha256", extraction["metadata"])
            self.assertEqual(len(extraction["warnings"]), 1)

            self.assertTrue((out_dir / "schema" / "tables" / "Patients.json").exists())
            self.assertTrue((out_dir / "schema" / "relationships.json").exists())
            self.assertTrue((out_dir / "queries" / "qryActivePatients.sql").exists())
            self.assertTrue((out_dir / "forms_reports" / "form_frmPatients.json").exists())
            self.assertTrue((out_dir / "AGENT_BRIEF.md").exists())


if __name__ == "__main__":
    unittest.main()
