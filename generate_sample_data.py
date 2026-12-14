#!/usr/bin/env python3
"""Deterministically builds a multi-sheet messy Excel export and SQLite CRM snapshot."""

import sqlite3
from datetime import date
from pathlib import Path
from openpyxl import Workbook

BASE_DIR = Path(__file__).resolve().parent
SAMPLE_DIR = BASE_DIR / "sample_data"
XLSX_PATH = SAMPLE_DIR / "client_export_messy.xlsx"
DB_PATH = SAMPLE_DIR / "existing_crm_db.sqlite"


def build_messy_workbook(path: Path) -> None:
    wb = Workbook()

    # Sheet 1: Russian headers, mixed dates & formatted decimals, 8 data rows
    ws1 = wb.active
    ws1.title = "Заявки_Январь"
    ws1.append(["Внешний ID", "Клиент", "Телефон", "Email", "Дата заявки", "Сумма", "Услуга"])
    rows_s1 = [
        ["EXT-1001", "Анна Лескова", "+1 (202) 555-0104", "anna.leskova@demo.example", "15.01.2026", "1 250,50", "Аудит CRM"],
        ["EXT-1002", "Илья Соколов", "1-202-555-01-12", "ilya.sokolov@demo.example", "2026/01/18", 980.00, "Настройка n8n"],
        ["EXT-1003", "Мария Орлова", "", "", date(2026, 1, 20), 1400, "Telegram-бот"],
        ["EXT-1004", "Олег Белов", "+1 202 555 0121", "oleg.belov@demo.example", "32.01.2026", "750,00", "Интеграция форм"],
        ["EXT-1005", "Елена Громова", "1 (202) 555-0133", "elena.gromova@demo.example", date(2026, 1, 22), "2100.00", "RAG-поиск Dify"],
        ["EXT-1006", "Виктор Титов", "+1-202-555-0141", "viktor.titov@demo.example", "24.01.2026", -500, "Доработка сайта"],
        ["EXT-1007", "Дарья Крылова", "1 202 555 0152", "darya.krylova@demo.example", "2026-01-27", "1 890.00", "Импорт базы"],
        ["EXT-1008", "Павел Смирнов", "+1 (202) 555-0160", "pavel.smirnov@demo.example", "29.01.2026", "640,25", "Выгрузка аналитики"],
    ]
    for r in rows_s1:
        ws1.append(r)

    # Sheet 2: English headers, mixed separators & Russian month string, 7 data rows
    ws2 = wb.create_sheet(title="Leads_Feb_Export")
    ws2.append(["external_id", "full_name", "phone_number", "mail", "created_at", "budget_usd", "service_name"])
    rows_s2 = [
        ["EXT-1009", "Vera Pavlova", "+1 (202) 555-0168", "vera.pavlova@demo.example", "14-02-2026", "1100.00", "CRM Routing"],
        ["EXT-1005", "Elena Gromova", "1-202-555-01-33", "elena.gromova@demo.example", "2026-02-15", "2100,00", "Dify Search"],
        ["", "Alexey Voronov", "1-202-555-01-44", "alexey.voronov@demo.example", "17.02.2026", 890, "Webhook Setup"],
        ["EXT-1010", "Sofia Kim", "1-202-555-01-44", "sofia.kim@demo.example", "19.02.2026", "1 320.00", "Telegram Bot"],
        ["EXT-1011", "Nikita Sorokin", "+1 202 555 0175", "", "2026-02-19", 1540.50, "API Integration"],
        ["EXT-1012", "Alina Zhukova", "", "alina.zhukova@demo.example", "22 фев 2026", "920,00", "Excel Export"],
        ["EXT-1013", "Roman Levin", "1 (202) 555-0181", "roman.levin@demo.example", "25-02-2026", 1750, "Portal Sync"],
    ]
    for r in rows_s2:
        ws2.append(r)

    # Sheet 3: Trimmed/alias headers, 1 blank separator row, same-sheet duplicate, 5 data rows
    ws3 = wb.create_sheet(title="Archive_VIP")
    ws3.append(["  ID клиента ", "ФИО", "Моб.", "Почта", "Дата", "Бюджет", "Направление"])
    rows_s3 = [
        ["EXT-1014", "Сергей Морозов", "+1 (202) 555-0185", "sergey.morozov@demo.example", "01.03.2026", "3200.00", "Комплексная CRM"],
        ["EXT-1015", "Ксения Мельник", "1-202-555-01-90", "kseniya.melnik@demo.example", date(2026, 3, 3), "2 450,00", "Мини-приложение"],
        ["", "", "", "", "", "", ""],  # Intentional blank row
        ["EXT-1015", "Ксения Мельник", "1-202-555-01-90", "kseniya.melnik@demo.example", "03.03.2026", "2 450,00", "Мини-приложение"],
        ["EXT-1016", "Максим Фомин", "+1 (202) 555-0194", "maxim.fomin@demo.example", "2026/03/05", 1680.00, "Отчётность"],
        ["EXT-1017", "Полина Зайцева", "1 202 555 0198", "polina.zaitseva@demo.example", "08 мар 2026", "1 190,50", "Проверка базы"],
    ]
    for r in rows_s3:
        ws3.append(r)

    wb.save(path)


def build_sqlite_db(path: Path) -> None:
    if path.exists():
        path.unlink()
    conn = sqlite3.connect(path)
    try:
        conn.execute(
            """
            CREATE TABLE crm_records (
                crm_id TEXT PRIMARY KEY,
                external_id TEXT UNIQUE NOT NULL,
                client_name TEXT NOT NULL,
                phone_e164 TEXT,
                email TEXT,
                service TEXT,
                amount REAL,
                created_at TEXT,
                imported_at TEXT NOT NULL
            )
            """
        )
        seeded = [
            ("CRM-001", "EXT-1002", "Илья Соколов", "+12025550112", "ilya.sokolov@demo.example", "Настройка n8n", 980.00, "2026-01-18", "2026-01-19T10:15:00Z"),
            ("CRM-002", "EXT-1009", "Vera Pavlova", "+12025550168", "vera.pavlova@demo.example", "CRM Routing", 1100.00, "2026-02-14", "2026-02-15T09:30:00Z"),
            ("CRM-003", "EXT-1014", "Сергей Морозов", "+12025550185", "sergey.morozov@demo.example", "Комплексная CRM", 3200.00, "2026-03-01", "2026-03-02T14:20:00Z"),
        ]
        conn.executemany(
            """
            INSERT INTO crm_records (crm_id, external_id, client_name, phone_e164, email, service, amount, created_at, imported_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            seeded,
        )
        conn.commit()
    finally:
        conn.close()


def generate(sample_dir: Path = SAMPLE_DIR) -> tuple[Path, Path]:
    sample_dir.mkdir(parents=True, exist_ok=True)
    xlsx = sample_dir / "client_export_messy.xlsx"
    db = sample_dir / "existing_crm_db.sqlite"
    build_messy_workbook(xlsx)
    build_sqlite_db(db)
    return xlsx, db


if __name__ == "__main__":
    xlsx_path, db_path = generate()
    print(f"Generated {xlsx_path} and {db_path}")
