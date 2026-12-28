import unittest
from tempfile import TemporaryDirectory
from pathlib import Path
from collections import Counter
from decimal import Decimal
from openpyxl import Workbook, load_workbook
from compare_prices import compare, read_price_list, price, build_report

class TestDemo(unittest.TestCase):
    def test_examples(self):
        old=read_price_list("price_old.xlsx")
        new=read_price_list("price_new.xlsx")
        rows=compare(old,new)
        self.assertEqual(Counter(r[6] for r in rows),{"Подорожал":3,"Подешевел":2,"Без изменений":2,"Удалён":2,"Новый":2})
        self.assertEqual(rows[0][0],"0001")
        self.assertEqual(rows[0][4],Decimal("30"))
        self.assertEqual(sum(r[7] for r in rows),1)
        with TemporaryDirectory() as d:
            out=Path(d)/"out.xlsx"
            build_report(old,new,out)
            wb=load_workbook(out)
            self.assertEqual(wb.sheetnames,["Сводка","Изменения","Старый прайс","Новый прайс"])
            self.assertEqual(wb["Изменения"].max_row,12)
            self.assertEqual(wb["Изменения"]["A2"].value,"0001")
            self.assertEqual(wb["Изменения"]["E2"].value,30)
            self.assertEqual(wb["Сводка"]["B7"].value,2)
            wb.close()
    def test_zero(self):
        self.assertIsNone(compare({"a":("x",Decimal(0))},{"a":("x",Decimal(1))})[0][5])
    def test_price(self):
        self.assertEqual(price("1 234,56","test",1),Decimal("1234.56"))
        for bad in ("-10","x",None,"NaN"):
            with self.assertRaises(ValueError):price(bad,"test",1)
    def test_duplicate(self):
        with TemporaryDirectory() as d:
            f=Path(d)/"bad.xlsx"
            wb=Workbook()
            ws=wb.active
            ws.append(["Артикул","Название","Цена"])
            ws.append(["a","Кабель",1]);ws.append(["a","Кабель",2])
            wb.save(f)
            with self.assertRaisesRegex(ValueError,"повтор артикула"): read_price_list(f)

if __name__=="__main__":
    unittest.main()
