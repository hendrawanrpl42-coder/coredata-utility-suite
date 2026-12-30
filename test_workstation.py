#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Automated unit test suite for Data Processing Workstation v2.0.
Verifies all bug fixes and core utilities without requiring external packages.
"""

import os
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import data_workstation as dw


class _MockFernet:
    """Lightweight deterministic mock to test File Locker encryption/decryption logic."""

    def __init__(self, key: bytes):
        self.key = key

    def encrypt(self, data: bytes) -> bytes:
        return b"MOCK:" + self.key[:8] + b":" + data[::-1]

    def decrypt(self, token: bytes) -> bytes:
        prefix = b"MOCK:" + self.key[:8] + b":"
        if not token.startswith(prefix):
            raise dw.InvalidToken("Invalid key or token")
        return token[len(prefix):][::-1]


class TestWorkstationV2(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        self.tmp_path = self.tmpdir.name

    def tearDown(self):
        self.tmpdir.cleanup()

    def test_clean_path_powershell_and_quotes(self):
        self.assertEqual(dw.clean_path("& 'C:\\Data\\file.csv'"), "C:\\Data\\file.csv")
        self.assertEqual(dw.clean_path('  "data/test.xlsx"  '), "data/test.xlsx")

    def test_detect_text_delimiter(self):
        self.assertEqual(dw.detect_text_delimiter("a,b,c\n1,2,3\n"), ",")
        self.assertEqual(dw.detect_text_delimiter("a;b;c\n1;2;3\n"), ";")
        self.assertEqual(dw.detect_text_delimiter("a\tb\tc\n1\t2\t3\n"), "\t")
        self.assertEqual(dw.detect_text_delimiter("a|b|c\n1|2|3\n"), "|")
        self.assertIsNone(dw.detect_text_delimiter("0001234567CR 000000000050000\n"))

    def test_xls_legacy_graceful_rejection(self):
        xls_file = os.path.join(self.tmp_path, "legacy.xls")
        with open(xls_file, "wb") as f:
            f.write(b"fake legacy xls")
        res = dw.load_all_sheets_data(xls_file)
        self.assertEqual(res, {})

    def test_raw_loader_and_profiler_detect_whitespace_in_csv(self):
        csv_file = os.path.join(self.tmp_path, "dirty.csv")
        with open(csv_file, "w", encoding="utf-8") as f:
            f.write("ID,Nama,Catatan\n")
            f.write("1,  Budi ,OK\n")
            f.write("2,Siti,   \n")

        sheets = dw.load_all_sheets_raw(csv_file, force_txt_header_choice=True)
        self.assertIn("Text_Data", sheets)
        headers, rows = sheets["Text_Data"]
        self.assertEqual(rows[0][1], "  Budi ")
        self.assertEqual(rows[1][2], "   ")

        metrics = dw.profile_sheet_metrics(headers, rows)
        # Kolom Nama (index 1) memiliki 1 spasi ekstra
        self.assertEqual(metrics[1]["whitespace_count"], 1)
        self.assertEqual(metrics[1]["filled"], 2)
        # Kolom Catatan (index 2) memiliki 1 baris spasi-only (dihitung kosong + spasi ekstra)
        self.assertEqual(metrics[2]["empty"], 1)
        self.assertEqual(metrics[2]["whitespace_count"], 1)

    def test_fixed_width_splitter_preserves_leading_spaces(self):
        fw_file = os.path.join(self.tmp_path, "fixed.txt")
        with open(fw_file, "w", encoding="utf-8") as f:
            # 3 leading spaces in first field (length 5) -> "   AB" + "12345"
            f.write("   AB12345\n")

        sheets = dw.load_all_sheets_raw(fw_file, force_txt_header_choice=False, single_column_raw=True)
        _, rows = sheets["Text_Data"]
        rules = [
            {"urutan": 1, "kolom": "KODE", "length": 5},
            {"urutan": 2, "kolom": "ANGKA", "length": 5},
        ]
        sliced = dw.slice_fixed_width_line(rows[0][0], rules)
        self.assertEqual(sliced, ["   AB", "12345"])

    def test_fixed_width_builder_missing_slot_uses_spaces_not_col0(self):
        rules = [
            {"urutan": 1, "kolom": "REK", "length": 6},
            {"urutan": 2, "kolom": "TX", "length": 3},
            {"urutan": 3, "kolom": "KET", "length": 4},
        ]
        row = ["123456789", "CR"]  # REK truncated to 6, TX padded to 3, KET mapped to None -> 4 spaces
        built = dw.build_fixed_width_line(row, rules, [0, 1, None])
        self.assertEqual(built, "123456CR     ")
        self.assertEqual(len(built), 13)

    def test_validate_date_iso_and_as400(self):
        self.assertTrue(dw.validate_date_value("20240229", "iso"))
        self.assertFalse(dw.validate_date_value("20230229", "iso"))
        self.assertTrue(dw.validate_date_value("1260415", "as400"))   # 2026-04-15
        self.assertTrue(dw.validate_date_value("0991231", "as400"))   # 1999-12-31
        self.assertFalse(dw.validate_date_value("2260101", "as400"))  # flag 2 invalid

    def test_get_cell_and_column_resolution(self):
        self.assertEqual(dw.get_cell(["A"], 3), "")
        headers = ["ID", "ID_CABANG", "Nama"]
        self.assertEqual(dw.resolve_column_index("id", headers), 0)  # Exact match beats partial
        self.assertEqual(dw.resolve_column_index("2", headers), 1)
        indices, invalid = dw.resolve_multi_columns("1, Nama, TIDAK_ADA", headers)
        self.assertEqual(indices, [0, 2])
        self.assertEqual(invalid, ["TIDAK_ADA"])

    def test_export_tabular_formats_txt_and_csv(self):
        base = os.path.join(self.tmp_path, "out_test")
        headers = ["A", "B"]
        rows = [["1", "Halo, Dunia"], ["2", "OK"]]
        p_csv_all = dw.export_tabular_data(base + "_all", "4", headers, rows)
        self.assertIsNotNone(p_csv_all)
        with open(p_csv_all, "r", encoding="utf-8") as f:
            content = f.read()
        self.assertIn('"Halo, Dunia"', content)

        p_raw_txt = dw.export_tabular_data(
            base + "_fw", "2", ["FIXED"], [['AB"CD  123']], include_header=False, raw_single_col_txt=True
        )
        with open(p_raw_txt, "r", encoding="utf-8") as f:
            self.assertEqual(f.read().strip("\r\n"), 'AB"CD  123')

    def test_file_locker_encrypt_double_encrypt_guard_and_legacy_decrypt(self):
        secret_file = os.path.join(self.tmp_path, "rahasia.txt")
        original = b"Data Rahasia Perbankan 2026"
        with open(secret_file, "wb") as f:
            f.write(original)

        with patch.object(dw, "CRYPTO_AVAILABLE", True), patch.object(dw, "Fernet", _MockFernet):
            # 1. Encrypt succeeds & prepends magic header
            self.assertTrue(dw.encrypt_file_module(secret_file, "SandiKuat123"))
            with open(secret_file, "rb") as f:
                enc_bytes = f.read()
            self.assertTrue(enc_bytes.startswith(dw.LOCK_MAGIC_HEADER))
            self.assertNotEqual(enc_bytes, original)

            # 2. Double encryption blocked!
            self.assertFalse(dw.encrypt_file_module(secret_file, "SandiKuat123"))

            # 3. Wrong password rejected & file intact
            self.assertFalse(dw.decrypt_file_module(secret_file, "SandiSalah"))

            # 4. Correct password restores exact original bytes
            self.assertTrue(dw.decrypt_file_module(secret_file, "SandiKuat123"))
            with open(secret_file, "rb") as f:
                self.assertEqual(f.read(), original)

            # 5. Legacy format (without magic header) still decryptable
            salt = os.urandom(16)
            key = dw.generate_key_from_password("OldPass", salt)
            legacy_payload = salt + _MockFernet(key).encrypt(original)
            with open(secret_file, "wb") as f:
                f.write(legacy_payload)
            self.assertTrue(dw.decrypt_file_module(secret_file, "OldPass"))
            with open(secret_file, "rb") as f:
                self.assertEqual(f.read(), original)

    def test_ui_components_smoke(self):
        dw.UI.banner("TEST BANNER", "Subtitle", "Home > Test")
        dw.UI.table(["Col1", "Col2"], [["Val1", "Val2"], ["A" * 40, "B"]])
        dw.UI.progress(5, 10, prefix="Testing")
        dw.UI.progress(10, 10, prefix="Testing")


if __name__ == "__main__":
    unittest.main(verbosity=2)
