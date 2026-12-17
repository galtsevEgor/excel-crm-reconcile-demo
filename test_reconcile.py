import csv
import shutil
import sqlite3
import tempfile
import unittest
from pathlib import Path

from generate_sample_data import generate
from reconcile_excel import apply_ready_rows, reconcile


class ReconcileExcelTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp(prefix="excel_crm_test_"))
        self.xlsx, self.db = generate(self.tmp / "sample_data")
        self.out_dir = self.tmp / "out"

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_csv_dialects_bom_and_non_finite_values(self):
        for delimiter in [",", ";", "\t"]:
            with self.subTest(delimiter=delimiter):
                source = self.tmp / "rows.csv"
                with source.open("w", encoding="utf-8-sig", newline="") as fh:
                    writer = csv.writer(fh, delimiter=delimiter)
                    writer.writerow(["id", "name", "phone", "email", "date", "amount", "service"])
                    for i, amount in enumerate(["15,90", "nan", "inf", "-inf"]):
                        writer.writerow([i, "Fox, Ada", "", "test@example.org", "2026-01-01", amount, "IT"])
                result = reconcile(source, self.db, self.out_dir)
                self.assertEqual((result["ready_to_import"], result["disputed"]), (1, 3))

    def test_malformed_input_never_partially_applies(self):
        source = self.tmp / "bad.csv"
        for line, expected_error in [
            ("short,row", "bad:3"),
            ("", "Duplicate column"),
        ]:
            extra = ",external_id" if not line else ""
            source.write_text(f"id,name,phone,email,date,amount,service{extra}\n"
                              f"abc,A,,test@example.org,2026-01-01,17,IT\n{line}", encoding="utf-8")
            with self.assertRaisesRegex(ValueError, expected_error):
                reconcile(source, self.db, self.out_dir, apply_changes=True)
            with sqlite3.connect(self.db) as conn:
                self.assertEqual(conn.execute("SELECT count(*) FROM crm_records").fetchone()[0], 3)

    def test_constraint_failure_rolls_back_entire_batch(self):
        row = dict(external_id="valid", client_name="Demo", phone_e164="", email="a@example.org",
                   service="IT", amount=10, created_at="2026-01-01")
        with self.assertRaises(sqlite3.IntegrityError):
            apply_ready_rows(self.db, [row, dict(row, external_id="invalid", client_name=None)])
        with sqlite3.connect(self.db) as conn:
            self.assertEqual(conn.execute("SELECT count(*) FROM crm_records").fetchone()[0], 3)

    def test_pass1_counts_normalization_and_disputes(self) -> None:
        summary = reconcile(self.xlsx, self.db, self.out_dir, apply_changes=False)
        self.assertEqual(summary["sheets_processed"], 3)
        self.assertEqual(summary["blank_rows_skipped"], 1)
        self.assertEqual(summary["total_rows"], 20)
        self.assertEqual(summary["ready_to_import"], 11)
        self.assertEqual(summary["already_in_crm"], 3)
        self.assertEqual(summary["disputed"], 6)
        self.assertEqual(summary["applied_to_db"], 0)

        with (self.out_dir / "crm_import_ready.csv").open(encoding="utf-8") as f:
            ready = {r["external_id"]: r for r in csv.DictReader(f)}
        self.assertEqual(len(ready), 11)
        self.assertEqual(ready["EXT-1001"]["phone_e164"], "+12025550104")
        self.assertEqual(ready["EXT-1001"]["created_at"], "2026-01-15")
        self.assertEqual(ready["EXT-1001"]["amount"], "1250.5")
        self.assertEqual(ready["EXT-1012"]["created_at"], "2026-02-22")
        self.assertEqual(ready["EXT-1017"]["created_at"], "2026-03-08")

        with (self.out_dir / "disputed_rows.csv").open(encoding="utf-8") as f:
            disputed = list(csv.DictReader(f))
        self.assertEqual(len(disputed), 6)
        by_coord = {(d["sheet"], d["row_number"]): d["reason"] for d in disputed}
        self.assertIn("отсутствует телефон и email", by_coord[("Заявки_Январь", "4")])
        self.assertIn("некорректная дата", by_coord[("Заявки_Январь", "5")])
        self.assertIn("некорректная сумма", by_coord[("Заявки_Январь", "7")])
        self.assertIn("дубликат external_id", by_coord[("Leads_Feb_Export", "3")])
        self.assertIn("отсутствует обязательный external_id", by_coord[("Leads_Feb_Export", "4")])
        self.assertIn("дубликат external_id", by_coord[("Archive_VIP", "5")])

    def test_apply_and_pass2_idempotency(self) -> None:
        s1 = reconcile(self.xlsx, self.db, self.out_dir, apply_changes=True)
        self.assertEqual(s1["ready_to_import"], 11)
        self.assertEqual(s1["applied_to_db"], 11)

        s2 = reconcile(self.xlsx, self.db, self.out_dir, apply_changes=False)
        self.assertEqual(s2["total_rows"], 20)
        self.assertEqual(s2["ready_to_import"], 0)
        self.assertEqual(s2["already_in_crm"], 14)
        self.assertEqual(s2["disputed"], 6)
        self.assertEqual(s2["applied_to_db"], 0)

        conn = sqlite3.connect(self.db)
        try:
            count = conn.execute("SELECT COUNT(*) FROM crm_records").fetchone()[0]
            self.assertEqual(count, 14)
        finally:
            conn.close()


if __name__ == "__main__":
    unittest.main()
