"""Tests on invented data only. Run: python -m unittest"""
import os
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

import clean_osv as c


def sample(path, total_close=700, use_indent=False):
    ws = (wb := Workbook()).active
    ws.append(["Demo LLC"])
    ws.append(["Оборотно-сальдовая ведомость по счету 2900"])
    ws.append(["Счет", "Показатели", "Сальдо на начало периода", None,
               "Обороты за период", None, "Сальдо на конец периода", None])
    ws.append(["Номенклатура", None] + ["Дебет", "Кредит"] * 3)
    ws.merge_cells("C3:D3")
    rows = [("2900", 0, [500, 0, 600, 400, 700, 0], [50, 0, 60, 40, 70, 0]),
            ("Склад 1", 1, [500, 0, 600, 400, 700, 0], [50, 0, 60, 40, 70, 0]),
            ("Товар А", 2, ["500,00", None, "1 00,00", 200, 400, None], [50, 0, 10, 20, 40, 0]),
            ("Товар Б", 2, [0, 0, 500, 100, 400, 0], [0, 0, 50, 15, 35, 0]),
            ("Товар В", 2, [0, 0, 0, 100, 0, 100], [0, 0, 0, 5, 0, 5]),
            ("Итого", 0, [500, 0, 600, 400, total_close, 0], None)]
    for name, level, amount, qty in rows:
        for label, cells, values in (("БУ", name, amount), ("Кол.", None, qty)):
            if values is None:
                continue
            ws.append([cells, label] + values)
            if use_indent:
                ws.cell(ws.max_row, 1).alignment = ws.cell(1, 1).alignment.copy(indent=level)
            else:
                ws.row_dimensions[ws.max_row].outlineLevel = level
    wb.save(path)


class CleanTest(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.dir.cleanup)
        self.src = os.path.join(self.dir.name, "in.xlsx")
        self.dst = os.path.join(self.dir.name, "out.xlsx")

    def load(self, **kw):
        sample(self.src, **kw)
        return c.flatten(c.read_report(load_workbook(self.src).active))

    def test_items_groups_codes(self):
        for use_indent in (False, True):
            items, _ = self.load(use_indent=use_indent)
            self.assertEqual([i["name"] for i in items], ["Товар А", "Товар Б", "Товар В"])
            self.assertEqual([i["code"] for i in items], ["00-001", "00-002", "00-003"])
            self.assertEqual(items[0]["group"], "2900 / Склад 1")
            self.assertEqual(items[0]["sum"], [500, 100, 200, 400])

    def test_problems(self):
        items, _ = self.load()
        self.assertEqual(items[0]["problems"], [])
        self.assertEqual(items[1]["problems"], [])
        self.assertEqual(items[2]["problems"], ["кол-во: минус на конец", "сумма: минус на конец"])

    def test_imbalance(self):
        item = {"name": "X", "level": (0, 0), "sum": [10, 0, 5, 0, 99, 0], "qty": None}
        self.assertEqual(c.flatten([item])[0][0]["problems"], ["сумма: не сходится остаток"])

    def test_total(self):
        self.assertEqual(c.compare_total(*self.load()), [])
        self.assertEqual(len(c.compare_total(*self.load(total_close=1))), 1)

    def test_numbers(self):
        self.assertEqual(c.number("1 234,50"), 1234.5)
        self.assertEqual(c.number("(5,00)"), -5)
        with self.assertRaises(ValueError):
            c.number("abc")

    def test_output_file(self):
        sample(self.src)
        self.assertEqual(c.main(["x", self.src, self.dst]), 0)
        wb = load_workbook(self.dst)
        self.assertEqual(wb["Таблица"].max_row, 4)
        self.assertEqual(wb["Ошибки"].max_row, 2)

    def test_wrong_file(self):
        Workbook().save(self.src)
        self.assertEqual(c.main(["x", self.src, self.dst]), 1)


if __name__ == "__main__":
    unittest.main()
