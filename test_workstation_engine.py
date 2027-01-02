#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unit test suite untuk workstation_engine.py (engine cepat versi GUI).
Dapat dijalankan tanpa tkinter, openpyxl, maupun cryptography (mocked Fernet).
"""

import os
import tempfile
import threading
import unittest
from unittest import mock

import workstation_engine as eng


class DummyFernet:
    """Mock sederhana kompatibel antarmuka Fernet untuk verifikasi alur encrypt/decrypt."""

    def __init__(self, key: bytes):
        self.key = key

    def encrypt(self, data: bytes) -> bytes:
        return b"ENC:" + self.key[:8] + b":" + data[::-1]

    def decrypt(self, token: bytes) -> bytes:
        prefix = b"ENC:" + self.key[:8] + b":"
        if not token.startswith(prefix):
            raise eng.InvalidToken("bad token")
        return token[len(prefix):][::-1]


class TestWorkstationEngine(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory()
        self.dir = self.tmpdir.name

    def tearDown(self) -> None:
        self.tmpdir.cleanup()

    def _write_text(self, name: str, content: str) -> str:
        path = os.path.join(self.dir, name)
        with open(path, "w", encoding="utf-8", newline="") as f:
            f.write(content)
        return path

    def test_clean_path_and_delimiter(self) -> None:
        self.assertEqual(eng.clean_path('  & "C:\\data\\file.csv"  '), r"C:\data\file.csv")
        self.assertEqual(eng.detect_text_delimiter("a,b,c\n1,2,3\n"), ",")
        self.assertEqual(eng.detect_text_delimiter("a;b;c\n1;2;3\n"), ";")
        self.assertEqual(eng.detect_text_delimiter("a|b|c\n1|2|3\n"), "|")
        self.assertIsNone(eng.detect_text_delimiter("0012345678CR 0000150\n"))

    def test_reject_legacy_xls(self) -> None:
        p = self._write_text("legacy.xls", "dummy")
        with self.assertRaises(ValueError):
            eng.inspect_file_sheets(p)
        with self.assertRaises(ValueError):
            eng.load_sheets_fast(p)

    def test_profile_and_whitespace_sanitizer(self) -> None:
        p = self._write_text(
            "raw.csv",
            "ID,NO_REK,NAMA\n1,  0012345678 ,Budi\n2,0012345679,  \n3,0012345680,Ani\n",
        )
        prof = eng.profile_file(p)
        metrics = prof["sheets"]["Text_Data"]["metrics"]
        self.assertEqual(metrics[1]["whitespace_count"], 1)
        self.assertEqual(metrics[2]["empty"], 1)

        an = eng.analyze_whitespace(p, None)
        self.assertEqual(an["analysis"][1]["dirty_count"], 1)
        self.assertEqual(an["analysis"][2]["dirty_count"], 1)

        res = eng.sanitize_whitespace(p, None, ["NO_REK", "NAMA"], "CSV_MIN", self.dir, "clean")
        self.assertEqual(res["cleaned_cells"], 2)
        with open(res["output_file"], "r", encoding="utf-8") as f:
            txt = f.read()
        self.assertIn("1,0012345678,Budi", txt)

    def test_split_and_merge(self) -> None:
        src = self._write_text("big.csv", "ID,VAL\n" + "\n".join(f"{i},V{i}" for i in range(1, 11)) + "\n")
        sp = eng.split_file(src, None, 4, "CSV_MIN", self.dir, "part")
        self.assertEqual(sp["parts"], 3)
        self.assertEqual(sp["total_rows"], 10)

        found = eng.collect_merge_files("prefix", self.dir, prefix="part_")
        self.assertEqual(len(found), 3)
        mg = eng.merge_files(found, "CSV_MIN", self.dir, "joined")
        self.assertEqual(mg["files_merged"], 3)
        self.assertEqual(mg["total_rows"], 10)

    def test_validate_workbook_all_8_rules(self) -> None:
        src = self._write_text(
            "audit.csv",
            "ID,CAB,REF,NIK,TGL_ISO,TGL_AS,EMAIL,STATUS,NOMINAL,KODE\n"
            "T1,01,R1,1234567890123456,20260115,1260115,ok@mail.com,OPEN,5000,CR\n"
            "T1,01,R1,12345,20260229,9260115,bademail,OPEN,ABC,XX\n"
            "T2,02,,1234567890123456,20261231,1261231,a@b.co,CLOSED,1000,DR\n",
        )
        rules = eng.empty_sheet_rules()
        rules["unique_cols"] = ["ID"]
        rules["composite_unique_rules"] = [["CAB", "REF"]]
        rules["required_cols"] = ["REF"]
        rules["numeric_cols"] = ["NOMINAL"]
        rules["length_rules"] = {"NIK": {"mode": "exact", "val": 16}}
        rules["date_rules"] = {"TGL_ISO": "iso", "TGL_AS": "as400"}
        rules["regex_rules"] = {"EMAIL": {"pattern": eng.REGEX_PRESETS["Email Valid"][0], "desc": "Email"}}
        rules["if_then_rules"] = [{
            "cond_col": "STATUS", "trigger_mode": "equals", "cond_val": "OPEN",
            "target_col": "NOMINAL", "action_mode": "harus_angka", "target_val": "",
        }]
        rules["enum_rules"] = [{
            "is_multi": False, "col_names": ["KODE"], "col_name": "KODE", "allowed_set": {"CR", "DR"},
        }]

        res = eng.validate_workbook(src, {"Text_Data": rules}, output_mode="txt", output_dir=self.dir)
        self.assertEqual(res["total_rows"], 3)
        self.assertEqual(res["valid_rows"], 1)
        self.assertEqual(res["error_rows"], 2)
        self.assertEqual(len(res["output_files"]), 1)
        self.assertIn("duplikat", res["report_text"])
        self.assertIn("tanggal tidak valid", res["report_text"])
        self.assertIn("tidak terdaftar", res["report_text"])

    def test_convert_and_search(self) -> None:
        src = self._write_text("conv.csv", "ID,NAMA\n1,Budi\n2,Siti\n3,Budi Santoso\n")
        conv = eng.convert_file(src, None, "TXT", self.dir, "out")
        self.assertTrue(conv["output_file"].endswith(".txt"))
        self.assertEqual(conv["total_rows"], 3)

        sr = eng.search_rows(src, None, "budi", target_column="NAMA")
        self.assertEqual(sr["total_matches"], 2)
        self.assertEqual(sr["matches"][0][0], 1)

    def test_fixed_width_split_and_build(self) -> None:
        rules = [
            {"urutan": 1, "kolom": "NO_REK", "length": 10},
            {"urutan": 2, "kolom": "KODE", "length": 3},
            {"urutan": 3, "kolom": "NOM", "length": 15},
        ]
        line = "   1234560CR 000000000750000"
        self.assertEqual(eng.slice_fixed_width_line(line, rules), ["   1234560", "CR ", "000000000750000"])
        self.assertEqual(len(eng.build_fixed_width_line(["123", "CR", "500"], rules, [0, 1, 2])), 28)

        raw = self._write_text("fw.txt", line + "\n")
        sp = eng.split_fixed_width(raw, None, "Kolom_1", "LOG", rules, "CSV_ALL", self.dir, "fw_sp", single_column_raw=True, has_header=False)
        self.assertEqual(sp["preview"][0][0], "   1234560")

        tab = self._write_text("tab.csv", "A,B,C\n001,DR,9900\n")
        bd = eng.build_fixed_width(tab, None, "LOG", rules, [0, 1, 2], "TXT", self.dir, "fw_bd", include_header=False)
        self.assertEqual(bd["line_length"], 28)
        self.assertEqual(len(bd["preview"][0][0]), 28)

    def test_encrypt_decrypt_and_double_guard(self) -> None:
        p = self._write_text("secret.txt", "data rahasia 12345")
        with mock.patch.object(eng, "CRYPTO_AVAILABLE", True), mock.patch.object(eng, "Fernet", DummyFernet):
            eng.encrypt_file(p, "rahasia!")
            with open(p, "rb") as f:
                raw_enc = f.read()
            self.assertTrue(raw_enc.startswith(eng.LOCK_MAGIC_HEADER))
            with self.assertRaises(ValueError):
                eng.encrypt_file(p, "rahasia!")
            with self.assertRaises(ValueError):
                eng.decrypt_file(p, "salah")
            eng.decrypt_file(p, "rahasia!")
            with open(p, "r", encoding="utf-8") as f:
                self.assertEqual(f.read(), "data rahasia 12345")

    def test_decrypt_v1_legacy_without_magic_header(self) -> None:
        p = self._write_text("legacy_enc.bin", "")
        salt = b"0123456789abcdef"
        key = eng.generate_key_from_password("pass", salt)
        with open(p, "wb") as f:
            f.write(salt + DummyFernet(key).encrypt(b"isi lama"))
        with mock.patch.object(eng, "CRYPTO_AVAILABLE", True), mock.patch.object(eng, "Fernet", DummyFernet):
            eng.decrypt_file(p, "pass")
        with open(p, "rb") as f:
            self.assertEqual(f.read(), b"isi lama")

    def test_cancel_event(self) -> None:
        src = self._write_text("c.csv", "A\n1\n2\n")
        ev = threading.Event()
        ev.set()
        with self.assertRaises(eng.OperationCancelled):
            eng.split_file(src, None, 1, "CSV_MIN", self.dir, "x", cancel_event=ev)

    def test_master_config_create_add_edit_delete(self) -> None:
        import json

        class FakeSheet:
            def __init__(self, rows=None):
                self.title = "Sheet"
                self.rows = list(rows or [])

            def append(self, row):
                self.rows.append(list(row))

            def iter_rows(self, min_row=1, values_only=True):
                for r in self.rows[min_row - 1:]:
                    yield tuple(r)

        class FakeWorkbook:
            def __init__(self, rows=None):
                self.active = FakeSheet(rows)
                self.sheetnames = ["Master_Group"]

            def __getitem__(self, _name):
                return self.active

            def save(self, path):
                with open(path, "w", encoding="utf-8") as f:
                    json.dump({"title": self.active.title, "rows": self.active.rows}, f)

            def close(self):
                pass

        class FakeOpenpyxl:
            Workbook = FakeWorkbook

            @staticmethod
            def load_workbook(path, read_only=False, data_only=True):
                with open(path, "r", encoding="utf-8") as f:
                    payload = json.load(f)
                wb = FakeWorkbook(payload["rows"])
                wb.active.title = payload["title"]
                return wb

        cfg_path = os.path.join(self.dir, "config_master.xlsx")
        with mock.patch.object(eng, "OPENPYXL_AVAILABLE", True), mock.patch.object(eng, "openpyxl", FakeOpenpyxl):
            # Auto-create default template
            groups = eng.load_master_config(cfg_path)
            self.assertIn("LOG_TX_01", groups)
            self.assertEqual(len(groups["LOG_TX_01"]["kolom_rules"]), 3)

            # Add new template
            groups["PAYROLL_01"] = {
                "nama_group": "Payroll Harian",
                "keterangan": "Template uji",
                "kolom_rules": [
                    {"urutan": 1, "kolom": "NIK", "length": "16"},
                    {"urutan": 2, "kolom": "GAJI", "length": 12},
                ],
            }
            saved_path = eng.save_master_config(groups, cfg_path)
            self.assertEqual(saved_path, os.path.abspath(cfg_path))

            # Reload and verify persistence
            reloaded = eng.load_master_config(cfg_path)
            self.assertIn("PAYROLL_01", reloaded)
            self.assertEqual(reloaded["PAYROLL_01"]["kolom_rules"][0], {"urutan": 1, "kolom": "NIK", "length": 16})

            # Edit & delete
            reloaded["PAYROLL_01"]["nama_group"] = "Payroll Rev2"
            reloaded.pop("LOG_TX_01")
            eng.save_master_config(reloaded, cfg_path)
            final = eng.load_master_config(cfg_path)
            self.assertNotIn("LOG_TX_01", final)
            self.assertEqual(final["PAYROLL_01"]["nama_group"], "Payroll Rev2")

    def test_validator_templates_roundtrip_and_export_import(self) -> None:
        rules = eng.empty_sheet_rules()
        rules["unique_cols"] = ["ID"]
        rules["composite_unique_rules"] = [["CAB", "REF"]]
        rules["required_cols"] = ["REF"]
        rules["numeric_cols"] = ["NOMINAL"]
        rules["length_rules"] = {"NIK": {"mode": "exact", "val": 16}}
        rules["date_rules"] = {"TGL": "iso"}
        rules["regex_rules"] = {"EMAIL": {"pattern": r"^[\w\.-]+@[\w\.-]+\.\w+$", "desc": "Email"}}
        rules["if_then_rules"] = [{
            "cond_col": "STATUS", "trigger_mode": "equals", "cond_val": "OPEN",
            "target_col": "NOMINAL", "action_mode": "harus_angka", "target_val": "",
        }]
        rules["enum_rules"] = [
            {"is_multi": False, "col_names": ["KODE"], "col_name": "KODE", "allowed_set": {"CR", "DR"}},
            {"is_multi": True, "col_names": ["CAB", "KODE"], "col_name": "Kombinasi [CAB, KODE]", "allowed_set": {("01", "CR"), ("02", "DR")}},
        ]

        store_path = os.path.join(self.dir, "validator_templates.json")
        eng.save_validator_templates({"Audit Harian": {"saved_at": "20261231", "rules": {"Sheet1": rules}}}, store_path)
        loaded = eng.load_validator_templates(store_path)
        self.assertIn("Audit Harian", loaded)
        s1 = loaded["Audit Harian"]["rules"]["Sheet1"]
        self.assertEqual(eng.count_validator_rules({"Sheet1": s1}), 10)
        self.assertEqual(s1["enum_rules"][0]["allowed_set"], {"CR", "DR"})
        self.assertEqual(s1["enum_rules"][1]["allowed_set"], {("01", "CR"), ("02", "DR")})

        # Export & import standalone JSON file
        exp_path = os.path.join(self.dir, "shared_audit.json")
        eng.export_validator_template_file(exp_path, "Template Shared", {"Sheet1": s1})
        imp_name, imp_rules = eng.import_validator_template_file(exp_path)
        self.assertEqual(imp_name, "Template Shared")
        self.assertEqual(imp_rules["Sheet1"]["enum_rules"][1]["allowed_set"], {("01", "CR"), ("02", "DR")})

    def test_enum_multi_column_cross_name_and_case_insensitive_and_warnings(self) -> None:
        # File referensi memiliki nama kolom berbeda (MASTER_CAB, MASTER_KODE)
        ref = self._write_text(
            "master_ref.csv",
            "MASTER_CAB,MASTER_KODE\n01,CR\n02,DR\n",
        )
        src = self._write_text(
            "tx.csv",
            "ID,KODE_CAB,TIPE\n"
            "1,01,cr\n"
            "2,02,DR\n"
            "3,99,XX\n",
        )
        allowed_ci = eng.load_enum_reference_set(ref, None, ["MASTER_CAB", "MASTER_KODE"], case_insensitive=True)
        self.assertIn(("01", "cr"), allowed_ci)

        rules = eng.empty_sheet_rules()
        rules["enum_rules"] = [
            {
                "is_multi": True,
                "col_names": ["KODE_CAB", "TIPE"],
                "col_name": "Kombinasi [KODE_CAB, TIPE]",
                "ref_cols": ["MASTER_CAB", "MASTER_KODE"],
                "case_insensitive": True,
                "allowed_set": allowed_ci,
            },
            {
                "is_multi": False,
                "col_names": ["KOLOM_TIDAK_ADA"],
                "col_name": "KOLOM_TIDAK_ADA",
                "case_insensitive": False,
                "allowed_set": {"A"},
            },
        ]
        res = eng.validate_workbook(src, {"Text_Data": rules}, output_mode="report", output_dir=self.dir)
        self.assertEqual(res["total_rows"], 3)
        self.assertEqual(res["valid_rows"], 2)  # Baris 1 ('01','cr') lolos karena case-insensitive!
        self.assertEqual(res["error_rows"], 1)  # Baris 3 ('99','XX') gagal
        self.assertEqual(len(res["warnings"]), 1)
        self.assertIn("KOLOM_TIDAK_ADA", res["warnings"][0])

    def test_calamine_xlsxwriter_roundtrip_and_json_export(self) -> None:
        if not (eng.CALAMINE_AVAILABLE and eng.XLSXWRITER_AVAILABLE):
            self.skipTest("calamine/xlsxwriter tidak terpasang")
        xlsx_path = os.path.join(self.dir, "roundtrip.xlsx")
        eng._write_xlsx_fast(
            xlsx_path,
            [("DataUtama", ["NO_REK", "NAMA", "NOMINAL"], [["0012345678", "Budi", "50000"], ["0098765432", "Ani", "75000"]])],
        )
        insp = eng.inspect_file_sheets(xlsx_path, has_header=True)
        self.assertEqual(insp["DataUtama"], ["NO_REK", "NAMA", "NOMINAL"])
        loaded = eng.load_sheets_fast(xlsx_path, has_header=True)
        hdr, rows = loaded["DataUtama"]
        self.assertEqual(rows[0][0], "0012345678")
        self.assertEqual(rows[0][2], "50000")

        # JSON export via Module 4 Converter
        conv = eng.convert_file(xlsx_path, "DataUtama", "JSON", self.dir, "out_json")
        self.assertTrue(conv["output_file"].endswith(".json"))
        import json
        with open(conv["output_file"], "r", encoding="utf-8") as f:
            jdata = json.load(f)
        self.assertEqual(len(jdata), 2)
        self.assertEqual(jdata[0]["NO_REK"], "0012345678")

    def test_module11_compare_files_key_based_and_positional(self) -> None:
        fa = self._write_text("old.csv", "ID,NAMA,SALDO\n1,Budi,1000\n2,Ani,2000\n3,Candra,3000\n")
        fb = self._write_text("new.csv", "ID,NAMA,SALDO\n1,Budi,1000\n2,Ani,2500\n4,Dewi,4000\n")

        res = eng.compare_files(fa, None, fb, None, key_cols=["ID"], output_dir=self.dir, export_excel=True)
        self.assertEqual(res["unchanged"], 1)
        self.assertEqual(res["changed"], 1)
        self.assertEqual(res["added"], 1)
        self.assertEqual(res["removed"], 1)
        self.assertTrue(os.path.exists(res["output_file"]))
        self.assertIn("2000", res["changed_preview"][0]["detail"])
        self.assertIn("2500", res["changed_preview"][0]["detail"])

        # Positional mode
        pos = eng.compare_files(fa, None, fb, None, key_cols=[], export_excel=False)
        self.assertEqual(pos["unchanged"], 1)
        self.assertEqual(pos["changed"], 2)

    def test_module12_deduplicate_and_filter(self) -> None:
        src = self._write_text(
            "dirty.csv",
            "ID,STATUS,NOMINAL\n"
            "A1,OPEN,500\n"
            "A1,OPEN,900\n"
            "A2,CLOSED,100\n"
            "A3,OPEN,200\n",
        )
        res = eng.deduplicate_and_filter(
            src, None, self.dir, "clean_out", fmt="CSV_MIN",
            dedupe_enabled=True, dedupe_cols=["ID"], keep_mode="last",
            export_removed_dupes=True, filter_col="STATUS", filter_op="equals", filter_val="OPEN",
        )
        self.assertEqual(res["total_input"], 4)
        self.assertEqual(res["filtered_out"], 1)
        self.assertEqual(res["duplicates_removed"], 1)
        self.assertEqual(res["total_output"], 2)
        self.assertEqual(len(res["output_files"]), 2)
        with open(res["output_files"][0], "r", encoding="utf-8") as f:
            txt = f.read()
        self.assertIn("A1,OPEN,900", txt)
        self.assertNotIn("A1,OPEN,500", txt)


if __name__ == "__main__":
    unittest.main(verbosity=2)
