import csv
import shutil
import sqlite3
import tempfile
import unittest
from pathlib import Path

from generate_sample_data import generate
from reconcile_excel import reconcile


class ReconcileExcelTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp(prefix="excel_crm_test_"))
        self.xlsx, self.db = generate(self.tmp / "sample_data")
        self.out_dir = self.tmp / "out"

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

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
