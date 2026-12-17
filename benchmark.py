"""End-to-end smoke benchmark on generated data. No production DB required."""
import argparse
import csv
import json
import platform
from pathlib import Path
from tempfile import TemporaryDirectory
from time import perf_counter

from generate_sample_data import generate
from reconcile_excel import reconcile


def run(n):
    if n < 1:
        raise ValueError("rows must be positive")
    with TemporaryDirectory() as tmp:
        root = Path(tmp)
        _, db = generate(root / "seed")
        source = root / "leads.csv"
        with source.open("w", encoding="utf-8", newline="") as f:
            out = csv.writer(f)
            out.writerow(["id", "name", "phone", "email", "date", "amount", "service"])
            for i in range(n):
                out.writerow([f"B-{i}", f"Demo {i}", "", f"demo{i}@example.org",
                              "2026-01-01", 0 if i % 10 == 0 else "12.50", "demo"])
        report = {"rows": n, "python": platform.python_version(), "os": platform.system()}
        rejected = (n + 9) // 10
        for name, expected in (("apply", n - rejected), ("replay", 0)):
            start = perf_counter()
            result = reconcile(source, db, root / name, apply_changes=True)
            elapsed = perf_counter() - start
            if (result["total_rows"], result["disputed"], result["ready_to_import"],
                    result["applied_to_db"]) != (n, rejected, expected, expected):
                raise RuntimeError(f"Unexpected {name} totals: {result}")
            report[name] = {"seconds": round(elapsed, 3), "inserted": expected,
                            "disputed": rejected, "existing": result["already_in_crm"]}
        return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--rows", type=int, default=50_000)
    print(json.dumps(run(parser.parse_args().rows), indent=2))
