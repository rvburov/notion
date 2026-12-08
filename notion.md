Для файла .xlsb нужны Python 3 и библиотека pyxlsb. Конвертировать файл в .xlsx не нужно. Документация pyxlsb

Сохрани код как count_sheets.py:
```
import argparse
import re

from pyxlsb import open_workbook


DOCUMENT_NUMBER = re.compile(
    r"[A-Za-zА-Яа-яЁё]{4}\.([0-9]{6})\.[0-9]{3}(?:-[0-9]{2})?"
)


def main():
    parser = argparse.ArgumentParser(
        description="Подсчёт номеров КД по количеству листов"
    )
    parser.add_argument("file", help="Путь к файлу Excel (.xlsb)")
    args = parser.parse_args()

    counts = {"1–3": 0, "4–10": 0, "11–30": 0, "31 и более": 0}
    invalid_rows = []

    with open_workbook(args.file) as workbook:
        with workbook.get_sheet(1) as sheet:
            for row in sheet.rows(sparse=True):
                if len(row) < 3:
                    continue

                document_number = row[2].v  # Столбец C
                if not isinstance(document_number, str):
                    continue

                match = DOCUMENT_NUMBER.fullmatch(document_number.strip())
                if match is None or match.group(1).startswith("7"):
                    continue

                sheet_count = row[3].v if len(row) >= 4 else None  # Столбец D
                if isinstance(sheet_count, str):
                    sheet_count = sheet_count.strip()
                    if re.fullmatch(r"[0-9]+", sheet_count):
                        sheet_count = int(sheet_count)

                if (
                    type(sheet_count) not in (int, float)
                    or sheet_count < 1
                    or sheet_count % 1 != 0
                ):
                    invalid_rows.append(row[2].r + 1)
                    continue

                if sheet_count <= 3:
                    counts["1–3"] += 1
                elif sheet_count <= 10:
                    counts["4–10"] += 1
                elif sheet_count <= 30:
                    counts["11–30"] += 1
                else:
                    counts["31 и более"] += 1

    for group, count in counts.items():
        print(f"{group} листов — {count} шт.")

    print(f"Всего учтено — {sum(counts.values())} шт.")

    if invalid_rows:
        rows_text = ", ".join(map(str, invalid_rows))
        print(f"Проверь количество листов в столбце D в строках {rows_text}.")


if __name__ == "__main__":
    main()
```

В Windows PowerShell открой папку со скриптом и Excel-файлом. Установи библиотеку один раз, затем запусти скрипт с именем своего файла:

`py -m pip install pyxlsb`
`py .\count_sheets.py "Документы.xlsb"`

Если py не найден, попробуй python вместо py. Если обе команды недоступны, сначала установи Python 3.

Скрипт читает первый лист книги. Он учитывает номера из C с исполнением -01, -02 и без исполнения, пропускает номера со средней частью на 7 и считает каждую подходящую строку за 1 шт. в группе по количеству листов из D
