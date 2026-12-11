import os
import tempfile
import unittest
from io import BytesIO
from pathlib import Path

import openpyxl

import gradetracker as gt


class TestSeafileGradeTracker(unittest.TestCase):
    def test_normalize_cell_handles_excel_float_student_ids(self):
        self.assertEqual(gt.normalize_cell(22401234.0), "22401234")
        self.assertEqual(gt.normalize_cell(" 22401234 "), "22401234")
        self.assertEqual(gt.normalize_cell(15.5), "15.5")
        self.assertEqual(gt.normalize_cell(None), "")

    def test_extract_grades_from_french_semicolon_csv_with_bom(self):
        raw = "\ufeffNumEtudiant;CC1;CC2;Moyenne\n22401234;14,5;16,0;15,25\n22409999;10;11;10,5\n".encode(
            "utf-8"
        )
        grades = gt.extract_grades("notes.csv", raw, "22401234")
        self.assertEqual(grades, {"CC1": "14,5", "CC2": "16,0", "Moyenne": "15,25"})

    def test_extract_grades_from_comma_csv(self):
        raw = b"StudentID,Exam,Lab\n22405555,17.5,18\n"
        grades = gt.extract_grades("results.csv", raw, "22405555")
        self.assertEqual(grades, {"Exam": "17.5", "Lab": "18"})

    def test_extract_grades_from_excel_float_student_id(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "L2_Algo"
        ws.append(["Numero", "CC1", "TP", "Final"])
        ws.append([22401234.0, 15.5, 18.0, 16.75])
        ws.append([22408888.0, 9.0, 12.0, 10.5])

        buf = BytesIO()
        wb.save(buf)

        grades = gt.extract_grades("algo.xlsx", buf.getvalue(), "22401234")
        self.assertEqual(
            grades,
            {
                "L2_Algo — CC1": "15.5",
                "L2_Algo — TP": "18",
                "L2_Algo — Final": "16.75",
            },
        )

    def test_resolve_config_prefers_env_vars(self):
        old_user = os.environ.get("SEAFILE_USERNAME")
        old_id = os.environ.get("SEAFILE_STUDENT_NUMBER")
        try:
            os.environ["SEAFILE_USERNAME"] = "student@etu.unistra.fr"
            os.environ["SEAFILE_STUDENT_NUMBER"] = "22401234"
            cfg = gt.resolve_config()
            self.assertEqual(cfg["username"], "student@etu.unistra.fr")
            self.assertEqual(cfg["student_number"], "22401234")
            self.assertEqual(cfg["results_path"], "/")
        finally:
            if old_user is None:
                os.environ.pop("SEAFILE_USERNAME", None)
            else:
                os.environ["SEAFILE_USERNAME"] = old_user
            if old_id is None:
                os.environ.pop("SEAFILE_STUDENT_NUMBER", None)
            else:
                os.environ["SEAFILE_STUDENT_NUMBER"] = old_id

    def test_state_roundtrip_and_file_hash(self):
        with tempfile.TemporaryDirectory() as tmp:
            state_path = str(Path(tmp) / "state.json")
            self.assertEqual(gt.load_state(state_path), {"seen_files": {}, "first_run": True})
            sample = {"seen_files": {"abc": {"path": "/CC1.pdf"}}, "first_run": False}
            gt.save_state(sample, state_path)
            self.assertEqual(gt.load_state(state_path), sample)

        h1 = gt.file_hash({"full_path": "/a.pdf", "mtime": 100, "size": 50})
        h2 = gt.file_hash({"full_path": "/a.pdf", "mtime": 101, "size": 50})
        self.assertNotEqual(h1, h2)
        self.assertEqual(len(h1), 16)

    def test_failed_download_is_not_marked_seen(self):
        class FakeClient:
            def find_library(self, name):
                return {"id": "repo-1", "name": name}

            def list_all_files(self, repo_id, path):
                return [
                    {"name": "cc1.csv", "full_path": "/Algo/cc1.csv", "mtime": 123, "size": 45}
                ]

            def download_file(self, repo_id, path):
                raise RuntimeError("timeout")

        with tempfile.TemporaryDirectory() as tmp:
            state_path = str(Path(tmp) / "state.json")
            gt.save_state({"seen_files": {}, "first_run": False}, state_path)
            cfg = {
                "library_name": "Resultats",
                "results_path": "/",
                "student_number": "22401234",
                "state_file": state_path,
                "webhook_url": "",
            }
            matched = gt.run_check(FakeClient(), cfg, check_all=False, dry_run=False)
            self.assertEqual(matched, 0)
            self.assertEqual(gt.load_state(state_path)["seen_files"], {})


if __name__ == "__main__":
    unittest.main()
