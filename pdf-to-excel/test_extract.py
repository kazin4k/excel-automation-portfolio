from pathlib import Path
from tempfile import TemporaryDirectory
from decimal import Decimal
import unittest
from openpyxl import load_workbook
from extract_pdf import extract, parse_text, save_workbook

HERE=Path(__file__).parent
PDF=HERE/'Счета_Демо.pdf'

class TestExtractor(unittest.TestCase):
 def test_original_pdf(self):
  good,bad=extract(PDF)
  self.assertEqual(len(good),3)
  self.assertEqual(sum(r[1][3] for r in good),Decimal('4630.00'))
  self.assertEqual(sum(len(r[1][-1]) for r in good),7)
  self.assertEqual(bad[0][0],4)
  self.assertIn('999.00',bad[0][2])
 def test_blank(self):
  with self.assertRaisesRegex(ValueError,'OCR'): parse_text('')
 def test_bad_line(self):
  text='Номер: DEMO-1\nДата: 10.12.2026\nПокупатель: Демо\nАртикул Наименование Кол-во Цена Сумма\nP-101 Бумага 2 15.00 20.00\nИтого: 20.00 RUB'
  with self.assertRaisesRegex(ValueError,'Расхождение'): parse_text(text)
 def test_xlsx(self):
  with TemporaryDirectory() as d:
   out=Path(d)/'result.xlsx'
   self.assertEqual(save_workbook(PDF,out),(3,7,1))
   wb=load_workbook(out,data_only=True)
   self.assertEqual(wb.sheetnames,['Сводка','Строки','Проверка'])
   self.assertEqual(sum(r[4] for r in list(wb['Сводка'].values)[1:]),4630)
   self.assertEqual(wb['Строки'].max_row,8)
   self.assertEqual(wb['Проверка']['B5'].value,'Ошибка')

if __name__=='__main__': unittest.main()
