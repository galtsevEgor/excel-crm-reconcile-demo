<div align="center">

# Очистка Excel/CSV и сверка перед импортом в CRM

**Python-пайплайн на `openpyxl` и `sqlite3`, который объединяет многолистовые выгрузки с разными шапками, нормализует данные, формирует отчёт по спорным строкам и сверяется с базой CRM в два прохода**

[![CI](https://github.com/galtsevEgor/excel-crm-reconcile-demo/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/galtsevEgor/excel-crm-reconcile-demo/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-194C3F?style=flat-square)](LICENSE)
![Python 3](https://img.shields.io/badge/Python-3%20%2B%20unittest-194C3F?style=flat-square&logo=python&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-Multi--Sheet%20Excel-181715?style=flat-square)
![SQLite](https://img.shields.io/badge/SQLite-Idempotent%20Reconcile-181715?style=flat-square&logo=sqlite&logoColor=white)
![CSV & HTML](https://img.shields.io/badge/Output-CSV%20%2B%20HTML%20Report-194C3F?style=flat-square)

</div>

<p align="center">
  <img src="assets/01-reconciliation-report.png" alt="Отчёт сверки Excel перед импортом в CRM: 20 строк, 11 готовы, 3 уже в CRM, 6 спорных" width="100%" />
</p>

> **Демо-данные:** локальная реконструкция для портфолио Егора Гальцева на синтетических данных (3 листа вымышленных заявок, телефоны `+1 (202) 555-01xx`, учебная SQLite-база). Реальных клиентских таблиц, персональных данных или кода заказчика здесь нет.

---

## Проверка на 50 000 строк

Выполните `python benchmark.py --rows 50000`. Скрипт создаёт временную SQLite-базу и CSV с долей некорректных сумм 10%, записывает отчёты и дважды применяет один файл. Исходная учебная база остаётся без изменений. При несовпадении контрольных чисел команда завершается с ошибкой.

| Проход | Добавлено | Уже в базе | На разбор | Время |
| --- | ---: | ---: | ---: | ---: |
| Первый | 45 000 | 0 | 5 000 | 3,822 с |
| Повторный | 0 | 45 000 | 5 000 | 2,545 с |

Один локальный замер на Windows, Python 3.12.6. Время включает чтение CSV, сверку, применение и запись отчётов без генерации данных. Это синтетическая проверка повторного импорта. Скорость на других системах и в XLSX отличается.

- Допускается CSV в UTF-8 с BOM или без него. Разделители — запятая, точка с запятой и табуляция. Выбор колонок такой же, как в XLSX. Неоднозначные заголовки или нарушение структуры CSV останавливают обработку до записи в CRM.
- XLSX открывается в режиме чтения. Индекс ID и строки отчёта хранятся в памяти. HTML показывает до 100 строк на группу, все строки доступны в CSV.
- При применении SQLite блокирует конкурирующую запись до выделения идентификаторов. Конфликты внешнего ID пропускаются, остальные ошибки БД откатывают пакет. Готовность отражает момент чтения, фактические вставки учитываются отдельно.

## Галерея отчёта и архитектуры

<table>
  <tr>
    <td width="100%" valign="top">
      <a href="assets/02-disputed-rows-audit.png">
        <img src="assets/02-disputed-rows-audit.png" alt="Разбор 6 спорных строк с точным указанием листа, строки и причины и статус идемпотентности" width="100%" />
      </a>
      <p align="center"><sub><b>Спорные строки и защита от дублей</b> - таблица <code>disputed_rows.csv</code> с точными координатами ошибок и блок 2-проходной сверки с БД.</sub></p>
    </td>
  </tr>
  <tr>
    <td width="100%" valign="top">
      <a href="assets/03-pipeline-architecture.png">
        <img src="assets/03-pipeline-architecture.png" alt="Схема 4 этапов пайплайна очистки Excel и контрольные итоги 20 -> 11 / 3 / 6" width="100%" />
      </a>
      <p align="center"><sub><b>Пайплайн обработки</b> - нормализация RU/EN колонок, дат и телефонов, проверка дублей и 2-проходная сверка по <code>external_id</code>.</sub></p>
    </td>
  </tr>
</table>

---

## Как работает пайплайн

`Многолистовой .xlsx (3 листа) -> нормализация колонок, дат, телефонов и сумм -> поиск дублей и ошибок -> сверка с CRM (Pass 1 / Pass 2) -> CSV + HTML-отчёт`

1. **Единая схема из разных листов (`COLUMN_ALIASES`):**
   Скрипт объединяет листы `Заявки_Январь`, `Leads_Feb_Export` и `Archive_VIP`, где одни и те же поля названы по-разному (`Внешний ID` / `external_id` / `  ID клиента `, `Телефон` / `phone_number` / `Моб.`, `Дата заявки` / `created_at` / `Дата`), и пропускает полностью пустые строки.
2. **Нормализация форматов:**
   - **Даты** (`15.01.2026`, `2026/01/18`, `14-02-2026`, `22 фев 2026`, нативные даты Excel) приводятся к единому ISO-формату `YYYY-MM-DD`.
   - **Телефоны** очищаются до цифр со знаком `+` (`+12025550104`), проверяется длина; **суммы** с пробелами и запятой (`1 250,50`) переводятся в `1250.50`.
3. **Проверка обязательных полей и дублей ID:**
   Строки с отсутствующим `external_id`, пустыми контактами (нет ни телефона, ни email), несуществующей датой (`32.01.2026`), суммой `<= 0` (`-500`), а также дубликаты `external_id` внутри одного листа и между листами уходят в `disputed_rows.csv` с точным номером листа и строки.
4. **Двухпроходная сверка с базой CRM (`SQLite`):**
   - **Pass 1 (dry-run):** отделяет `11` новых записей (`crm_import_ready.csv`) от `3` записей, уже присутствующих в таблице `crm_records` (`EXT-1002` / `CRM-001`, `EXT-1009` / `CRM-002`, `EXT-1014` / `CRM-003`).
   - **Pass 2 (`--apply`):** вставляет новые записи через `INSERT OR IGNORE` по `UNIQUE(external_id)`. Повторный запуск по тому же файлу возвращает `ready_to_import = 0`, `already_in_crm = 14`, `disputed = 6` без дублей.

---

## Структура проекта

| Файл / папка | Назначение |
| --- | --- |
| `generate_sample_data.py` | Генератор тестовой книги `client_export_messy.xlsx` (3 листа, 20 строк + 1 пустая) и базы `existing_crm_db.sqlite` |
| `reconcile_excel.py` | CLI-скрипт очистки, нормализации, выгрузки CSV и генерации HTML-отчёта (`--input`, `--db`, `--out`, `--apply`) |
| `test_reconcile.py` | Модульные тесты `unittest` для Pass 1, нормализации, координат спорных строк и Pass 2 идемпотентности |
| `sample_data/` | Сгенерированная входная книга Excel и стартовый снимок базы CRM |
| `out/` | Готовые результаты: `crm_import_ready.csv`, `disputed_rows.csv`, `reconciliation_report.csv`, `reconciliation_report.html`, `summary.json` |
| `assets/` | Скриншоты отчёта и схема пайплайна |
| `requirements.txt` | Зависимости (`openpyxl>=3.1.0`) |

---

## Быстрый запуск и проверка

Установите зависимость:

```sh
pip install -r requirements.txt
```

Сгенерируйте тестовый файл и выполните первый проход сверки (dry-run):

```sh
python generate_sample_data.py
python reconcile_excel.py --input sample_data/client_export_messy.xlsx --db sample_data/existing_crm_db.sqlite --out out
```

Применение импорта в БД и проверка повторного прогона без дублей (Pass 2):

```sh
python reconcile_excel.py --input sample_data/client_export_messy.xlsx --db sample_data/existing_crm_db.sqlite --out out --apply
python reconcile_excel.py --input sample_data/client_export_messy.xlsx --db sample_data/existing_crm_db.sqlite --out out
```

Запуск автотестов (`2` теста `unittest`):

```sh
python -m unittest -v test_reconcile.py
```
