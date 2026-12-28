import csv
import tempfile
import unittest
from pathlib import Path
from decimal import Decimal
from openpyxl import load_workbook
from extract import parse, save

FIXTURE = Path(__file__).with_name("catalog.html")

class TestExtract(unittest.TestCase):
    def test_roundtrip(self):
        rows = parse(FIXTURE)
        self.assertEqual(len(rows), 8)
        self.assertEqual(rows[0], ("D001","Настольная лампа","Освещение",Decimal("1490"),"В наличии"))
        self.assertEqual(sum(r[4]=="В наличии" for r in rows), 6)
        self.assertEqual(sum(r[3] for r in rows), Decimal("8670"))
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp)
            save(rows, path)
            values = list(load_workbook(path/"catalog.xlsx").active.values)
            with (path/"catalog.csv").open(encoding="utf-8-sig") as file:
                csv_rows = list(csv.reader(file, delimiter=";"))
            self.assertEqual(len(values), len(csv_rows))
            self.assertEqual(len(values), 9)
            for x, c in zip(values[1:], csv_rows[1:]):
                self.assertEqual(x[:3], tuple(c[:3]))
                self.assertEqual(Decimal(str(x[3])), Decimal(c[3].replace(",", ".")))
                self.assertEqual(x[4],c[4])
    def test_duplicate(self):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)/"duplicates.html"; path.write_text(FIXTURE.read_text().replace('D002','D001'))
            with self.assertRaisesRegex(ValueError,"повторный"): parse(path)
    def test_invalid_price(self):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)/"invalid.html"; path.write_text(FIXTURE.read_text().replace('1 490,00','по запросу'))
            with self.assertRaisesRegex(ValueError,"формат цены"): parse(path)
    def test_missing_cards(self):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)/"invalid.html"; path.write_text("<html><body></body></html>")
            with self.assertRaisesRegex(ValueError,"не найдены"): parse(path)

if __name__ == "__main__": unittest.main()
