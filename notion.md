Теперь у подходящего номера 0 и пустая ячейка в D считаются одинаково. Обе строки попадут в группу «0 листов». На листе «Проверка» исходное значение сохранится для сверки: ноль останется нулём, а пустая ячейка — пустой.

Сохрани полный код как count_sheets.py:
```
import argparse
import re
from math import isfinite
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from pyxlsb import open_workbook


SOURCE_SHEET = "ОСНОВНАЯ"

DOCUMENT_NUMBER = re.compile(
    r"[A-Za-zА-Яа-яЁё]{4}\.([0-9]{6})\.[0-9]{3}(?:-[0-9]{2})?"
)


def is_blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def is_specification(value):
    if not isinstance(value, str):
        return False

    match = DOCUMENT_NUMBER.fullmatch(value.strip())
    return match is not None and not match.group(1).startswith("7")


def sheet_count_group(value):
    if is_blank(value):
        return "0 листов"

    if isinstance(value, str):
        value = value.strip()
        if not re.fullmatch(r"[0-9]+", value):
            return "Некорректное значение в D"
        value = int(value)

    if type(value) not in (int, float) or value < 0:
        return "Некорректное значение в D"

    if isinstance(value, float) and (not isfinite(value) or not value.is_integer()):
        return "Некорректное значение в D"

    if value == 0:
        return "0 листов"
    if value <= 3:
        return "1–3 листа"
    if value <= 10:
        return "4–10 листов"
    if value <= 30:
        return "11–30 листов"
    return "31 лист и более"


def main():
    parser = argparse.ArgumentParser(
        description="Создаёт Excel-отчёт по листу ОСНОВНАЯ из файла .xlsb"
    )
    parser.add_argument("file", type=Path, help="Путь к исходному файлу .xlsb")
    args = parser.parse_args()

    source = args.file
    output = source.with_name(f"{source.stem}_отчет.xlsx")

    if not source.is_file():
        parser.error(f"Исходный файл не найден — {source.resolve()}")
    if output.exists():
        parser.error(f"Отчёт уже существует — {output.resolve()}")

    counts = {
        "0 листов": 0,
        "1–3 листа": 0,
        "4–10 листов": 0,
        "11–30 листов": 0,
        "31 лист и более": 0,
        "Некорректное значение в D": 0,
    }

    result = Workbook()

    details = result.active
    details.title = "Проверка"
    details.append([
        "Децимальный номер",
        "Кол-во листов",
        "Тип",
        "Строка в исходном файле",
    ])

    report = result.create_sheet("Отчёт")
    report.append(["Количество листов", "Спецификаций, шт."])

    output_row = 1

    print(f"Читаю лист «{SOURCE_SHEET}»…", flush=True)

    with open_workbook(str(source)) as workbook:
        if SOURCE_SHEET not in workbook.sheets:
            available = ", ".join(workbook.sheets)
            parser.error(f"Лист «{SOURCE_SHEET}» не найден. Листы в книге — {available}")

        with workbook.get_sheet(SOURCE_SHEET) as sheet:
            for row in sheet.rows(sparse=True):
                if not row:
                    continue

                cells = {cell.c: cell.v for cell in row if cell.c in (2, 3)}
                number = cells.get(2)       # Столбец C
                sheet_count = cells.get(3)  # Столбец D

                if is_blank(number) and is_blank(sheet_count):
                    continue

                specification = is_specification(number)
                output_row += 1
                details.append([
                    number,
                    sheet_count,
                    "Спецификация" if specification else None,
                    row[0].r + 1,
                ])

                # Сохраняем текст из исходной книги, включая строки на "=".
                for column in (1, 2):
                    cell = details.cell(row=output_row, column=column)
                    if isinstance(cell.value, str):
                        cell.data_type = "s"

                if specification:
                    counts[sheet_count_group(sheet_count)] += 1

                processed = output_row - 1
                if processed % 5000 == 0:
                    print(f"Перенесено строк — {processed}", flush=True)

    for label, count in counts.items():
        report.append([label, count])
    report.append(["Всего спецификаций", sum(counts.values())])

    for sheet in (details, report):
        sheet.freeze_panes = "A2"
        for cell in sheet[1]:
            cell.font = Font(bold=True)

    details.auto_filter.ref = f"A1:D{output_row}"
    for column, width in {"A": 28, "B": 17, "C": 22, "D": 29}.items():
        details.column_dimensions[column].width = width
    report.column_dimensions["A"].width = 35
    report.column_dimensions["B"].width = 23

    print("Сохраняю отчёт…", flush=True)

    try:
        with output.open("xb") as output_file:
            result.save(output_file)
    except FileExistsError:
        parser.error(f"Отчёт уже существует — {output.resolve()}")

    print(f"Отчёт сохранён — {output.resolve()}")
    print(f"Перенесено строк — {output_row - 1}")
    print(f"Всего спецификаций — {sum(counts.values())}")


if __name__ == "__main__":
    main()
```
В Windows PowerShell открой папку со скриптом и исходным файлом. Первую команду выполни один раз, если библиотеки ещё не установлены:

`py -m pip install pyxlsb openpyxl`

`py .\count_sheets.py "Документы.xlsb"`

Рядом с исходником появится Документы_отчет.xlsx. Если отчёт с таким именем уже есть, переименуй его перед повторным запуском.
