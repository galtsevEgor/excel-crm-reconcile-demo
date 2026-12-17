#!/usr/bin/env python3
"""Clean Excel or CSV exports, report disputed rows, and reconcile against SQLite CRM."""

import argparse
import csv
import math
from contextlib import closing
import html
import json
import re
import sqlite3
from datetime import date, datetime, timezone
from pathlib import Path
from openpyxl import load_workbook

COLUMN_ALIASES = {
    "external_id": {"внешний id", "external_id", "id клиента", "id"},
    "client_name": {"клиент", "full_name", "фио", "name"},
    "phone": {"телефон", "phone_number", "моб.", "моб", "phone"},
    "email": {"email", "mail", "почта", "e-mail"},
    "created_at": {"дата заявки", "created_at", "дата", "date"},
    "amount": {"сумма", "budget_usd", "бюджет", "amount"},
    "service": {"услуга", "service_name", "направление", "service"},
}

RU_MONTHS = {
    "янв": 1, "января": 1,
    "фев": 2, "февраля": 2,
    "мар": 3, "марта": 3,
    "апр": 4, "апреля": 4,
    "май": 5, "мая": 5,
    "июн": 6, "июня": 6,
    "июл": 7, "июля": 7,
    "авг": 8, "августа": 8,
    "сен": 9, "сентября": 9,
    "окт": 10, "октября": 10,
    "ноя": 11, "ноября": 11,
    "дек": 12, "декабря": 12,
}

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def clean_str(val) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val).strip())


def map_headers(header_row: tuple) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for idx, cell in enumerate(header_row):
        norm = clean_str(cell).lower()
        for target, aliases in COLUMN_ALIASES.items():
            if norm in aliases:
                if target in mapping:
                    raise ValueError(f"Duplicate column for {target}")
                mapping[target] = idx
    required_cols = {"external_id", "client_name", "phone", "email", "created_at", "amount", "service"}
    missing = sorted(required_cols - set(mapping.keys()))
    if missing:
        raise ValueError(f"Missing expected columns: {missing}")
    return mapping


def normalize_phone(raw) -> tuple[str, str | None]:
    txt = clean_str(raw)
    if not txt:
        return "", None
    digits = re.sub(r"\D", "", txt)
    if len(digits) < 10 or len(digits) > 15:
        return "", f"некорректный телефон ({txt})"
    return f"+{digits}", None


def normalize_email(raw) -> tuple[str, str | None]:
    txt = clean_str(raw).lower()
    if not txt:
        return "", None
    if not EMAIL_RE.match(txt):
        return "", f"некорректный email ({txt})"
    return txt, None


def normalize_date(raw) -> tuple[str, str | None]:
    if raw is None or clean_str(raw) == "":
        return "", "отсутствует дата"
    if isinstance(raw, datetime):
        return raw.date().isoformat(), None
    if isinstance(raw, date):
        return raw.isoformat(), None

    txt = clean_str(raw)
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(txt, fmt).date().isoformat(), None
        except ValueError:
            pass

    m_ru = re.match(r"^(\d{1,2})\s+([а-яё]+)\s+(\d{4})$", txt.lower())
    if m_ru:
        day_n = int(m_ru.group(1))
        mon_n = RU_MONTHS.get(m_ru.group(2))
        yr_n = int(m_ru.group(3))
        if mon_n:
            try:
                return date(yr_n, mon_n, day_n).isoformat(), None
            except ValueError:
                pass

    return "", f"некорректная дата ({txt})"


def normalize_amount(raw) -> tuple[float | None, str | None]:
    if raw is None or clean_str(raw) == "":
        return None, "отсутствует сумма"
    if isinstance(raw, (int, float)):
        val = round(float(raw), 2)
    else:
        txt = clean_str(raw).replace(" ", "").replace(",", ".")
        try:
            val = round(float(txt), 2)
        except ValueError:
            return None, f"нечисловая сумма ({clean_str(raw)})"
    if not math.isfinite(val) or val <= 0:
        return None, f"некорректная сумма ({val:g})"
    return val, None


def fetch_existing_crm(db_path: Path) -> dict[str, str]:
    conn = sqlite3.connect(db_path.resolve().as_uri() + "?mode=ro", uri=True)
    try:
        return dict(conn.execute("SELECT external_id, crm_id FROM crm_records"))
    finally:
        conn.close()


def apply_ready_rows(db_path: Path, ready_rows: list[dict]) -> int:
    if not ready_rows:
        return 0
    conn = sqlite3.connect(db_path)
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    try:
        # Serialize allocation of CRM IDs with the insert transaction.
        conn.execute("BEGIN IMMEDIATE")
        existing_nums = [
            int(r[0].split("-")[1])
            for r in conn.execute("SELECT crm_id FROM crm_records WHERE crm_id LIKE 'CRM-%'").fetchall()
            if r[0].split("-")[1].isdigit()
        ]
        next_num = max(existing_nums, default=0) + 1
        inserted = 0
        for row in ready_rows:
            crm_id = f"CRM-{next_num:03d}"
            cur = conn.execute(
                """
                INSERT INTO crm_records (
                    crm_id, external_id, client_name, phone_e164, email, service, amount, created_at, imported_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(external_id) DO NOTHING
                """,
                (
                    crm_id,
                    row["external_id"],
                    row["client_name"],
                    row["phone_e164"],
                    row["email"],
                    row["service"],
                    row["amount"],
                    row["created_at"],
                    now_iso,
                ),
            )
            if cur.rowcount == 1:
                row["applied_crm_id"] = crm_id
                next_num += 1
                inserted += 1
        conn.commit()
        return inserted
    finally:
        conn.close()


def build_html_report(summary: dict, ready: list[dict], existing: list[dict], disputed: list[dict]) -> str:
    # Keep the preview usable for large exports. CSV files contain every row.
    limit = 100
    preview = ("Показаны первые 100 строк каждого раздела. Полные данные доступны в CSV."
               if max(map(len, (ready, existing, disputed))) > limit else "")
    ready, existing, disputed = ready[:limit], existing[:limit], disputed[:limit]
    ready_trs = "\n".join(
        f"<tr>"
        f"<td><code>{html.escape(r['external_id'])}</code></td>"
        f"<td><b>{html.escape(r['client_name'])}</b></td>"
        f"<td><code>{html.escape(r['phone_e164'] or '-')}</code></td>"
        f"<td>{html.escape(r['email'] or '-')}</td>"
        f"<td><code>{html.escape(r['created_at'])}</code></td>"
        f"<td class='num'>{r['amount']:.2f}</td>"
        f"<td>{html.escape(r['service'])}</td>"
        f"<td><span class='badge badge-ready'>{html.escape(r['source_ref'])}</span></td>"
        f"</tr>"
        for r in ready
    ) or "<tr><td colspan='8' class='empty'>Все валидные строки уже присутствуют в CRM (ready_to_import = 0).</td></tr>"

    existing_trs = "\n".join(
        f"<tr>"
        f"<td><span class='badge badge-crm'>{html.escape(r['crm_id'])}</span></td>"
        f"<td><code>{html.escape(r['external_id'])}</code></td>"
        f"<td><b>{html.escape(r['client_name'])}</b></td>"
        f"<td><code>{html.escape(r['phone_e164'] or '-')}</code></td>"
        f"<td><code>{html.escape(r['created_at'])}</code></td>"
        f"<td>{html.escape(r['service'])}</td>"
        f"<td>{html.escape(r['source_ref'])}</td>"
        f"</tr>"
        for r in existing
    )

    disputed_trs = "\n".join(
        f"<tr>"
        f"<td><span class='badge badge-sheet'>{html.escape(r['sheet'])}</span></td>"
        f"<td class='num'><b>{r['row_number']}</b></td>"
        f"<td><code>{html.escape(r['external_id'] or '-')}</code></td>"
        f"<td>{html.escape(r['raw_client'] or '-')}</td>"
        f"<td><span class='badge badge-warn'>{html.escape(r['reason'])}</span></td>"
        f"</tr>"
        for r in disputed
    )

    return f"""<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>Сверка Excel перед импортом в CRM</title>
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    background: #F9F7ED; color: #162521; font-family: "Segoe UI", system-ui, sans-serif;
    padding: 20px 28px 28px; line-height: 1.4;
  }}
  .topbar {{
    display: flex; align-items: center; justify-content: space-between;
    background: #103943; color: #F9F7ED; padding: 14px 20px; border-radius: 12px;
    border-left: 6px solid #71E7C5; margin-bottom: 16px;
  }}
  .topbar h1 {{ font-size: 20px; font-weight: 700; letter-spacing: -0.3px; }}
  .topbar .meta {{ font-size: 12.5px; color: #BCE8E4; font-family: "Consolas", monospace; }}
  .kpis {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 16px; }}
  .kpi {{
    background: #FFFFFF; border: 1px solid #C8D5CF; border-top: 4px solid #194C3F;
    border-radius: 10px; padding: 12px 14px;
  }}
  .kpi.warn {{ border-top-color: #C94D2F; }}
  .kpi.crm {{ border-top-color: #1B82C5; }}
  .kpi-lbl {{ font-size: 12px; font-weight: 700; color: #43544F; text-transform: uppercase; letter-spacing: .04em; }}
  .kpi-val {{ font-size: 28px; font-weight: 700; color: #162521; margin-top: 2px; line-height: 1.1; }}
  .kpi-sub {{ font-size: 12px; color: #546661; margin-top: 4px; }}
  .card {{
    background: #FFFFFF; border: 1px solid #C8D5CF; border-radius: 10px;
    margin-bottom: 16px; overflow: hidden; box-shadow: 0 4px 12px rgba(22, 37, 33, 0.05);
  }}
  .card-hdr {{
    display: flex; align-items: center; justify-content: space-between;
    background: #E7EFE8; border-bottom: 1px solid #C8D5CF; padding: 9px 14px;
  }}
  .card-hdr h2 {{ font-size: 14.5px; font-weight: 700; color: #194C3F; }}
  .card-hdr span {{ font-size: 12px; font-family: "Consolas", monospace; color: #364B45; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; }}
  th {{
    text-align: left; padding: 8px 11px; background: #F5F7F5; color: #364B45;
    border-bottom: 1px solid #DCE7E5; font-size: 11.5px; text-transform: uppercase; letter-spacing: .03em;
  }}
  td {{ padding: 7px 11px; border-bottom: 1px solid #ECF1EE; vertical-align: middle; }}
  tr:last-child td {{ border-bottom: none; }}
  td.num {{ text-align: right; font-family: "Consolas", monospace; }}
  code {{ font-family: "Consolas", monospace; font-size: 12px; color: #102F39; }}
  .badge {{
    display: inline-block; padding: 2px 8px; border-radius: 5px;
    font-size: 11.5px; font-weight: 600; font-family: "Consolas", monospace;
  }}
  .badge-ready {{ background: #E7EFE8; color: #194C3F; border: 1px solid #C8D5CF; }}
  .badge-crm {{ background: #E6F2FA; color: #125E8A; border: 1px solid #BCD9EE; }}
  .badge-sheet {{ background: #F1F6F5; color: #203F48; border: 1px solid #DCE7E5; }}
  .badge-warn {{ background: #FDECE8; color: #A63318; border: 1px solid #F5C6BA; font-family: "Segoe UI", sans-serif; }}
  .idemp-box {{
    background: #E7EFE8; border: 1px solid #C8D5CF; border-left: 5px solid #194C3F;
    border-radius: 8px; padding: 12px 16px; display: flex; justify-content: space-between; align-items: center; gap: 16px;
  }}
  .idemp-box b {{ color: #194C3F; font-size: 13.5px; }}
  .idemp-box p {{ font-size: 12.5px; color: #2D3F3A; margin-top: 2px; }}
  .empty {{ text-align: center; color: #546661; padding: 16px; }}
</style>
</head>
<body>
  <div class="topbar">
    <div>
      <h1>Сверка многолистового Excel перед импортом в CRM</h1>
      <div class="meta">Вход: {html.escape(summary['input_file'])} · БД: {html.escape(summary['db_file'])} · Листов: {summary['sheets_processed']} · Пустых строк пропущено: {summary['blank_rows_skipped']}</div>
    </div>
    <div class="meta">Pass 1 + Pass 2 · SQLite &amp; Python</div>
  </div>

  {preview}
  <div class="kpis">
    <div class="kpi">
      <div class="kpi-lbl">Всего строк данных</div>
      <div class="kpi-val">{summary['total_rows']}</div>
      <div class="kpi-sub">Объединено из {summary['sheets_processed']} листов с разными шапками</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">Готово к импорту</div>
      <div class="kpi-val">{summary['ready_to_import']}</div>
      <div class="kpi-sub">Выгружено в <code>crm_import_ready.csv</code></div>
    </div>
    <div class="kpi crm">
      <div class="kpi-lbl">Уже в CRM</div>
      <div class="kpi-val">{summary['already_in_crm']}</div>
      <div class="kpi-sub">Найдены по <code>external_id</code> (без дублей)</div>
    </div>
    <div class="kpi warn">
      <div class="kpi-lbl">Спорные строки</div>
      <div class="kpi-val">{summary['disputed']}</div>
      <div class="kpi-sub">Вынесены в <code>disputed_rows.csv</code> для клиента</div>
    </div>
  </div>

  <div class="card">
    <div class="card-hdr">
      <h2>Готовые к импорту записи (<code>crm_import_ready.csv</code>)</h2>
      <span>Стандартизированы даты ISO, телефоны и бюджет</span>
    </div>
    <table>
      <thead>
        <tr>
          <th>External ID</th><th>Клиент</th><th>Телефон</th><th>Email</th>
          <th>Дата (ISO)</th><th>Сумма</th><th>Услуга</th><th>Источник</th>
        </tr>
      </thead>
      <tbody>{ready_trs}</tbody>
    </table>
  </div>

  <div class="card">
    <div class="card-hdr">
      <h2>Уже существующие в базе CRM (второй проход сверки)</h2>
      <span>Повторная загрузка защищена ключом <code>UNIQUE(external_id)</code></span>
    </div>
    <table>
      <thead>
        <tr>
          <th>CRM ID</th><th>External ID</th><th>Клиент</th><th>Телефон</th>
          <th>Дата</th><th>Услуга</th><th>Строка в Excel</th>
        </tr>
      </thead>
      <tbody>{existing_trs}</tbody>
    </table>
  </div>

  <div class="card" id="disputed-section">
    <div class="card-hdr">
      <h2>Спорные строки на уточнение клиенту (<code>disputed_rows.csv</code>)</h2>
      <span>Точные координаты: лист, номер строки и причина отклонения</span>
    </div>
    <table>
      <thead>
        <tr><th>Лист Excel</th><th>Строка</th><th>External ID</th><th>Клиент в исходнике</th><th>Причина отклонения</th></tr>
      </thead>
      <tbody>{disputed_trs}</tbody>
    </table>
  </div>

  <div class="idemp-box">
    <div>
      <b>Идемпотентный контроль повторного импорта (--apply + Pass 2)</b>
      <p>При применении импорта новые <code>{summary['ready_to_import']}</code> записей получают идентификаторы в таблице <code>crm_records</code>. Повторный прогон по тому же файлу покажет <code>ready_to_import = 0</code> и не создаст ни одного дубля.</p>
    </div>
    <div class="badge badge-ready">applied_now: {summary['applied_to_db']}</div>
  </div>
</body>
</html>"""


def input_sheets(path: Path):
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as stream:
            header = stream.readline()
            if not header:
                raise ValueError("Empty CSV")
            dialect = csv.Sniffer().sniff(header, delimiters=",;\t")
            stream.seek(0)
            yield path.stem, csv.reader(stream, dialect=dialect, strict=True)
    elif path.suffix.lower() == ".xlsx":
        with closing(load_workbook(path, data_only=True, read_only=True)) as book:
            for sheet in book:
                yield sheet.title, sheet.iter_rows(values_only=True)
    else:
        raise ValueError("Expected a .csv or .xlsx file")


def reconcile(input_xlsx: Path, db_path: Path, out_dir: Path, apply_changes: bool = False) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    sheets_processed = 0
    existing_crm = fetch_existing_crm(db_path)

    seen_external_ids: dict[str, str] = {}
    ready: list[dict] = []
    already: list[dict] = []
    disputed: list[dict] = []
    audit_rows: list[dict] = []
    blank_rows_skipped = 0
    total_rows = 0

    with closing(input_sheets(input_xlsx)) as sheets:
        for sheet_name, rows_iter in sheets:
            sheets_processed += 1
            try:
                header_row = next(rows_iter)
            except StopIteration:
                continue
            col_map = map_headers(header_row)

            for row_num, raw_row in enumerate(rows_iter, start=2):
                if not any(clean_str(cell) != "" for cell in raw_row):
                    blank_rows_skipped += 1
                    continue

                if len(raw_row) != len(header_row):
                    raise ValueError(f"{sheet_name}:{row_num}: expected {len(header_row)} fields, got {len(raw_row)}")
                total_rows += 1
                raw_ext = clean_str(raw_row[col_map["external_id"]])
                raw_name = clean_str(raw_row[col_map["client_name"]])
                raw_phone = raw_row[col_map["phone"]]
                raw_email = raw_row[col_map["email"]]
                raw_date = raw_row[col_map["created_at"]]
                raw_amount = raw_row[col_map["amount"]]
                raw_service = clean_str(raw_row[col_map["service"]])

                reasons: list[str] = []
                if not raw_ext:
                    reasons.append("отсутствует обязательный external_id")
                elif raw_ext in seen_external_ids:
                    first_sheet, first_row = seen_external_ids[raw_ext].split(":", 1)
                    reasons.append(f"дубликат external_id ({raw_ext} уже на листе {first_sheet}, строка {first_row})")
                else:
                    seen_external_ids[raw_ext] = f"{sheet_name}:{row_num}"

                if not raw_name:
                    reasons.append("отсутствует имя клиента")

                phone_e164, phone_err = normalize_phone(raw_phone)
                email_norm, email_err = normalize_email(raw_email)
                if phone_err:
                    reasons.append(phone_err)
                if email_err:
                    reasons.append(email_err)
                if not phone_e164 and not email_norm and not phone_err and not email_err:
                    reasons.append("отсутствует телефон и email")

                date_iso, date_err = normalize_date(raw_date)
                if date_err:
                    reasons.append(date_err)

                amount_val, amount_err = normalize_amount(raw_amount)
                if amount_err:
                    reasons.append(amount_err)

                if not raw_service:
                    reasons.append("отсутствует услуга")

                source_ref = f"{sheet_name}:row {row_num}"
                if reasons:
                    reason_text = "; ".join(reasons)
                    item = {
                        "sheet": sheet_name,
                        "row_number": row_num,
                        "external_id": raw_ext,
                        "raw_client": raw_name,
                        "reason": reason_text,
                    }
                    disputed.append(item)
                    audit_rows.append({
                        "sheet": sheet_name,
                        "row_number": row_num,
                        "external_id": raw_ext,
                        "status": "disputed",
                        "crm_id": "",
                        "reason": reason_text,
                    })
                    continue

                if raw_ext in existing_crm:
                    crm_id = existing_crm[raw_ext]
                    already.append({
                        "crm_id": crm_id,
                        "external_id": raw_ext,
                        "client_name": raw_name,
                        "phone_e164": phone_e164,
                        "email": email_norm,
                        "created_at": date_iso,
                        "amount": amount_val,
                        "service": raw_service,
                        "source_ref": source_ref,
                    })
                    audit_rows.append({
                        "sheet": sheet_name,
                        "row_number": row_num,
                        "external_id": raw_ext,
                        "status": "already_in_crm",
                        "crm_id": crm_id,
                        "reason": "",
                    })
                else:
                    ready.append({
                        "external_id": raw_ext,
                        "client_name": raw_name,
                        "phone_e164": phone_e164,
                        "email": email_norm,
                        "created_at": date_iso,
                        "amount": amount_val,
                        "service": raw_service,
                        "source_ref": source_ref,
                    })
                    audit_rows.append({
                        "sheet": sheet_name,
                        "row_number": row_num,
                        "external_id": raw_ext,
                        "status": "ready_to_import",
                        "crm_id": "",
                        "reason": "",
                    })

    applied_count = apply_ready_rows(db_path, ready) if apply_changes else 0

    summary = {
        "input_file": input_xlsx.name,
        "db_file": db_path.name,
        "sheets_processed": sheets_processed,
        "blank_rows_skipped": blank_rows_skipped,
        "total_rows": total_rows,
        "ready_to_import": len(ready),
        "already_in_crm": len(already),
        "disputed": len(disputed),
        "applied_to_db": applied_count,
    }

    with (out_dir / "crm_import_ready.csv").open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["external_id", "client_name", "phone_e164", "email", "created_at", "amount", "service", "source_ref"],
        )
        writer.writeheader()
        for row in ready:
            writer.writerow({k: row[k] for k in writer.fieldnames})

    with (out_dir / "disputed_rows.csv").open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["sheet", "row_number", "external_id", "raw_client", "reason"])
        writer.writeheader()
        writer.writerows(disputed)

    with (out_dir / "reconciliation_report.csv").open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["sheet", "row_number", "external_id", "status", "crm_id", "reason"])
        writer.writeheader()
        writer.writerows(audit_rows)

    (out_dir / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (out_dir / "reconciliation_report.html").write_text(
        build_html_report(summary, ready, already, disputed), encoding="utf-8"
    )
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Clean Excel or CSV exports and reconcile against CRM SQLite.")
    parser.add_argument("--input", required=True, help="Path to input .xlsx workbook or UTF-8 CSV")
    parser.add_argument("--db", required=True, help="Path to SQLite CRM database")
    parser.add_argument("--out", default="out", help="Output directory")
    parser.add_argument("--apply", action="store_true", help="Insert ready_to_import rows into SQLite idempotently")
    args = parser.parse_args()

    res = reconcile(Path(args.input), Path(args.db), Path(args.out), apply_changes=args.apply)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
