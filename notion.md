Скрипт создаст обычный Excel-файл Документы_отчет.xlsx рядом с исходным .xlsb. В нём будут два листа:

- Проверка — все строки листа ОСНОВНАЯ, где заполнен столбец C или D. Первые три столбца — Децимальный номер, Кол-во листов и Тип. В третьем столбце появится слово «Спецификация», если номер соответствует формату и его средняя часть начинается с цифры, отличной от 7. Четвёртый столбец содержит номер строки исходного Excel для сверки.
- Отчёт — количество подходящих строк по группам 0, 1–3, 4–10, 11–30 и 31 и более. Пустые и некорректные значения в D считаются отдельно, чтобы было видно, какие данные требуют проверки.

Сохрани код как count_sheets.py:
```
import argparse
import re
from math import isfinite
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from pyxlsb import open_workbook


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
        return "Пусто в D"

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
    parser.add_argument("file", type=Path, help="Исходный файл .xlsb")
    args = parser.parse_args()

    source = args.file
    output = source.with_name(f"{source.stem}_отчет.xlsx")
    counts = {
        "0 листов": 0,
        "1–3 листа": 0,
        "4–10 листов": 0,
        "11–30 листов": 0,
        "31 лист и более": 0,
        "Пусто в D": 0,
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

    with open_workbook(str(source)) as workbook:
        if "ОСНОВНАЯ" not in workbook.sheets:
            parser.exit(
                1,
                f"Лист «ОСНОВНАЯ» не найден. Листы в книге: "
                f"{', '.join(workbook.sheets)}\n",
            )

        with workbook.get_sheet("ОСНОВНАЯ") as sheet:
            for row in sheet.rows(sparse=True):
                cells = {cell.c: cell for cell in row if cell.c in (2, 3)}
                number_cell = cells.get(2)  # Столбец C
                sheets_cell = cells.get(3)  # Столбец D

                number = number_cell.v if number_cell is not None else None
                sheet_count = sheets_cell.v if sheets_cell is not None else None

                if is_blank(number) and is_blank(sheet_count):
                    continue

                specification = is_specification(number)
                details.append([
                    number,
                    sheet_count,
                    "Спецификация" if specification else None,
                    row[0].r + 1,
                ])

                # Сохраняем исходный текст как текст, даже если он начинается с "=".
                for cell in details[details.max_row][:2]:
                    if isinstance(cell.value, str):
                        cell.data_type = "s"

                if specification:
                    counts[sheet_count_group(sheet_count)] += 1

    for label, count in counts.items():
        report.append([label, count])
    report.append(["Всего спецификаций", sum(counts.values())])

    for sheet in (details, report):
        sheet.freeze_panes = "A2"
        for cell in sheet[1]:
            cell.font = Font(bold=True)

    details.auto_filter.ref = details.dimensions
    for column, width in {"A": 28, "B": 17, "C": 22, "D": 29}.items():
        details.column_dimensions[column].width = width
    report.column_dimensions["A"].width = 35
    report.column_dimensions["B"].width = 23

    try:
        with output.open("xb") as output_file:
            result.save(output_file)
    except FileExistsError:
        parser.exit(1, f"Отчёт уже существует: {output.resolve()}\n")

    print(f"Отчёт сохранён: {output.resolve()}")


if __name__ == "__main__":
    main()
```
В Windows PowerShell, в папке со скриптом и исходным файлом, выполни:

py -m pip install pyxlsb openpyxl
py .\count_sheets.py "Документы.xlsb"

Установку библиотек достаточно выполнить один раз. Для повторного запуска с тем же исходным файлом сначала переименуй предыдущий отчёт. На листе Проверка можно отфильтровать столбец Тип по слову «Спецификация» и сверить каждую строку с исходником.
