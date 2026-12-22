"""Flatten a 1C 8.3 turnover balance sheet (OSV) saved as .xlsx.

Usage: python clean_osv.py report.xlsx [clean.xlsx]
"""
import re
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

SECTIONS = {"сальдо на начало": "open", "обороты": "turn", "сальдо на конец": "close"}
FIELDS = [("open", "дебет"), ("open", "кредит"), ("turn", "дебет"),
          ("turn", "кредит"), ("close", "дебет"), ("close", "кредит")]
HEAD = ["Код", "Группа / склад", "Наименование",
        "Нач. кол-во", "Нач. сумма", "Приход кол-во", "Приход сумма",
        "Расход кол-во", "Расход сумма", "Кон. кол-во", "Кон. сумма", "Проверка"]
TOLERANCE = 0.01


def text(value):
    return " ".join(str(value).split()) if value is not None else ""


def number(value):
    """1C may store numbers as text: '1 234,50' or '(5,00)' or '-5,00'."""
    if value is None or isinstance(value, bool):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    s = re.sub(r"\s", "", str(value)).replace(",", ".")
    if not s or s == "-":
        return 0.0
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return float(s)
    except ValueError:
        raise ValueError(f"Не число: {value!r}") from None


def find_layout(ws):
    """Return (first data row, name column, indicator column or None, columns)."""
    for row in range(1, min(ws.max_row, 40) + 1):
        cells = {c: text(ws.cell(row, c).value).lower() for c in range(1, ws.max_column + 1)}
        starts = {c: SECTIONS[v.removesuffix(" периода").removesuffix(" за период")]
                  for c, v in cells.items()
                  if v.removesuffix(" периода").removesuffix(" за период") in SECTIONS}
        if len(starts) != 3:
            continue
        columns, section = {}, None
        for c in range(1, ws.max_column + 1):
            section = starts.get(c, section)
            side = text(ws.cell(row + 1, c).value).lower()
            if section and side in ("дебет", "кредит"):
                columns[section, side] = c
        if set(columns) != set(FIELDS):
            raise ValueError("Под шапкой нужны колонки Дебет и Кредит в каждом разделе")
        indicator = next((c for r in (row, row + 1) for c in range(1, ws.max_column + 1)
                          if text(ws.cell(r, c).value).lower() == "показатели"), None)
        return row + 2, 1, indicator, columns
    raise ValueError("Не найдена шапка: Сальдо на начало / Обороты / Сальдо на конец")


def read_report(ws):
    first, name_col, ind_col, columns = find_layout(ws)
    records = []
    for r in range(first, ws.max_row + 1):
        name = text(ws.cell(r, name_col).value)
        ind = text(ws.cell(r, ind_col).value).lower().rstrip(".") if ind_col else "бу"
        values = [number(ws.cell(r, columns[f]).value) for f in FIELDS] if ind or name else None
        if name:
            level = (ws.row_dimensions[r].outlineLevel or 0,
                     ws.cell(r, name_col).alignment.indent or 0)
            records.append({"name": name, "level": level, "sum": None, "qty": None})
        if not records or values is None:
            continue
        if ind in ("кол", "количество"):
            records[-1]["qty"] = values
        elif ind in ("бу", "сумма"):
            records[-1]["sum"] = values
    return [r for r in records if r["sum"] or r["qty"]]


def movement(values):
    """Six 1C columns -> opening, in, out, closing (credit balance is negative)."""
    if values is None:
        return [0.0] * 4
    od, ok, td, tk, cd, ck = values
    return [od - ok, td, tk, cd - ck]


def flatten(records):
    """Keep the deepest rows as items; rows with children become the group path."""
    items, total, path = [], None, []
    for i, rec in enumerate(records):
        if rec["name"].lower().startswith("итого"):
            total = rec
            continue
        while path and path[-1]["level"] >= rec["level"]:
            path.pop()
        following = records[i + 1] if i + 1 < len(records) else None
        if (following and not following["name"].lower().startswith("итого")
                and following["level"] > rec["level"]):
            path.append(rec)
            continue
        qty, amount = movement(rec["qty"]), movement(rec["sum"])
        problems = []
        for label, m in (("кол-во", qty), ("сумма", amount)):
            if abs(m[0] + m[1] - m[2] - m[3]) > TOLERANCE:
                problems.append(f"{label}: не сходится остаток")
            if m[3] < -TOLERANCE:
                problems.append(f"{label}: минус на конец")
        items.append({"group": " / ".join(p["name"] for p in path), "name": rec["name"],
                      "qty": qty, "sum": amount, "problems": problems})
    for n, item in enumerate(items, 1):
        item["code"] = f"{n // 1000:02d}-{n % 1000:03d}"
    return items, total


def compare_total(items, total):
    """Differences between the sum of the items and the report's own total row."""
    if total is None:
        return ["В отчёте нет строки «Итого», сверить общий итог не с чем"]
    result = []
    for key, label in (("sum", "сумма"), ("qty", "кол-во")):
        if total[key] is None:
            continue
        expected = movement(total[key])
        for i, part in enumerate(("начало", "приход", "расход", "конец")):
            ours = sum(item[key][i] for item in items)
            if abs(ours - expected[i]) > TOLERANCE:
                result.append(f"Итого, {label}, {part}: по строкам {ours:.2f}, в 1С {expected[i]:.2f}")
    return result


def write_report(items, totals, path):
    book = Workbook()
    ws, errors = book.active, book.create_sheet("Ошибки")
    ws.title = "Таблица"
    ws.append(HEAD)
    errors.append(["Код", "Наименование", "Что проверить"])
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for item in items:
        pairs = [round(v, 3) for pair in zip(item["qty"], item["sum"]) for v in pair]
        ws.append([item["code"], item["group"], item["name"], *pairs,
                   "; ".join(item["problems"]) or "OK"])
        for col in (2, 3):  # a name starting with "=" must stay text
            ws.cell(ws.max_row, col).data_type = "s"
        if item["problems"]:
            for cell in ws[ws.max_row]:
                cell.fill = yellow
            errors.append([item["code"], item["name"], "; ".join(item["problems"])])
            errors.cell(errors.max_row, 2).data_type = "s"
    for message in totals:
        errors.append(["", "Итого", message])
    for sheet, widths in ((ws, [10, 28, 38] + [15] * 8 + [32]), (errors, [10, 38, 70])):
        for cell, width in zip(sheet[1], widths):
            cell.font = Font(bold=True)
            sheet.column_dimensions[cell.column_letter].width = width
        sheet.freeze_panes = "A2"
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=11):
        for cell in row:
            cell.number_format = "#,##0.00"
    book.save(path)


def main(argv):
    if len(argv) not in (2, 3):
        print(__doc__.strip())
        return 2
    source = argv[1]
    target = argv[2] if len(argv) == 3 else re.sub(r"\.xlsx$", "", source, flags=re.I) + "_clean.xlsx"
    if source == target:
        print("Файл результата должен отличаться от исходного")
        return 2
    try:
        items, total = flatten(read_report(load_workbook(source, data_only=True).active))
    except ValueError as error:
        print(f"Ошибка: {error}")
        return 1
    totals = compare_total(items, total)
    write_report(items, totals, target)
    print(f"Строк: {len(items)}; с замечаниями: {sum(bool(i['problems']) for i in items)}; файл: {target}")
    for message in totals:
        print(message)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
