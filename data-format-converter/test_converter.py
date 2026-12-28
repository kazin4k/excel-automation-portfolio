import tempfile
import unittest
from pathlib import Path
from openpyxl import load_workbook
from lxml import etree
import csv
from converter import read_file,save_excel

DIR=Path(__file__).parent
class TestConverter(unittest.TestCase):
    def test_roundtrip(self):
        for name,count,fields in [("inventory.json",5,4),("contacts.xml",4,4),("stock.csv",4,3)]:
            with self.subTest(name=name), tempfile.TemporaryDirectory() as temp:
                keys,rows=read_file(DIR/name)
                self.assertEqual(len(keys),fields); self.assertEqual(len(rows),count)
                output=Path(temp)/"report.xlsx"
                save_excel(keys,rows,output)
                sheet=load_workbook(output).active
                self.assertEqual(list(sheet.values),[tuple(keys),*map(tuple,rows)])
                self.assertEqual(sheet["A2"].value,"00001")
                self.assertEqual(sheet["A2"].data_type,"s")
    def check_rejected(self,name,raw):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)/name
            path.write_text(raw,encoding="utf-8")
            with self.assertRaises((ValueError,etree.XMLSyntaxError,csv.Error)): read_file(path)
    def test_duplicate_headers(self):
        self.check_rejected("duplicate.csv","id;id\n01;02")
        self.check_rejected("dup.json",'[{"x":1,"x":2}]')
        self.check_rejected("dup.xml","<catalog><record><id>1</id><id>2</id></record></catalog>")
    def test_bad_input(self):
        self.check_rejected("bad.csv","id;name\n1;Lamp;unexpected")
        self.check_rejected("bad.json",'[{"id":"00001"}')
        self.check_rejected("bad.xml","<catalog><record><id>01</record></catalog>")
    def test_nested_or_inconsistent(self):
        self.check_rejected("bad.json",'[{"id":{"code":"00001"}}]')
        self.check_rejected("bad.json",'[{"id":"00001"},{"name":"Lamp"}]')
        self.check_rejected("nested.xml","<catalog><record><item><id>1</id></item></record></catalog>")
    def test_dtd(self):
        self.check_rejected("entity.xml",'<!DOCTYPE r [<!ENTITY x SYSTEM "file:///etc/passwd">]><r><record><id>&x;</id></record></r>')
        self.check_rejected("entity.xml",'<!DOCTYPE r [<!ENTITY x "123">]><r><record><id>&x;</id></record></r>')
    def test_formula_literal(self):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)/"formula.csv"; output=Path(temp)/"formula.xlsx"
            path.write_text("id;=2+2\n00001;=SUM(1,2)",encoding="utf-8")
            keys,rows=read_file(path); save_excel(keys,rows,output)
            sheet=load_workbook(output).active
            self.assertEqual(sheet["A2"].value,"00001")
            self.assertEqual(sheet["B2"].value,"=SUM(1,2)")
            self.assertEqual(sheet["B2"].data_type,"s")
            self.assertEqual(sheet["B1"].data_type,"s")
    def test_limits(self):
        self.check_rejected("11.csv",";".join(f"a{i}" for i in range(11))+"\n"+";".join("0" for _ in range(11)))
        self.check_rejected("5001.csv","id\n"+"\n".join(str(i) for i in range(5001)))

if __name__=="__main__": unittest.main()
