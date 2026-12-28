import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from collections import Counter
from decimal import Decimal
from openpyxl import load_workbook, Workbook
from merge_sales import report,process,normalize,COLS

SAMPLES=[Path("orders_kazan.xlsx"),Path("orders_samara.xlsx"),Path("orders_update.xlsx")]

class TestMerge(unittest.TestCase):
    def test_examples(self):
        good,issues,total=process(SAMPLES)
        self.assertEqual((len(good),len(issues),total),(10,6,16))
        self.assertEqual(Counter(i[0] for i in issues),{"Дубликат":2,"Ошибка":2,"Конфликт":2})
        self.assertEqual(sum(r[0][5] for r in good),Decimal("14210"))
        self.assertNotIn("A010",[r[0][0] for r in good])
    def test_report(self):
        with TemporaryDirectory() as d:
            p=Path(d)/"result.xlsx"
            report(SAMPLES,p)
            wb=load_workbook(p)
            self.assertEqual(wb.sheetnames,["Сводка","Чистые данные","Проверить"])
            self.assertEqual(wb["Сводка"]["B8"].value,14210)
            self.assertEqual(wb["Чистые данные"].max_row,11)
            self.assertEqual(wb["Проверить"].max_row,7)
            wb.close()
    def test_formats(self):
        r=normalize((" 001 ","07/12/2026"," Казань ","Кабель",2,"1 234,56"))
        self.assertEqual((r[0],r[2],r[5]),("001","Казань",Decimal("1234.56")))
    def test_invalid_price(self):
        for price in (-1,"не указана","NaN"):
            with self.assertRaises(ValueError): normalize(("A","2026-12-01","Казань","Кабель",1,price))
    def test_conflict_with_error_not_counted(self):
        with TemporaryDirectory() as d:
            p=Path(d)/"data.xlsx"
            wb=Workbook();ws=wb.active;ws.append(COLS)
            ws.append(("A","2026-12-01","Казань","Кабель",1,100))
            ws.append(("A","2026-12-01","Казань","Кабель",1,"ошибка"))
            wb.save(p)
            good,issues,total=process([p])
            self.assertEqual((len(good),len(issues),total),(0,2,2))
    def test_missing_header(self):
        with TemporaryDirectory() as d:
            p=Path(d)/"data.xlsx"
            wb=Workbook();wb.active.append(["Заказ"]);wb.save(p)
            with self.assertRaisesRegex(ValueError,"столбец"):process([p])
if __name__=="__main__": unittest.main()
