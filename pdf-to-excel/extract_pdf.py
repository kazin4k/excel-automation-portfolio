"""Extraction for the specific, documented text template in this demo (not generic OCR)."""
import argparse
import re
from collections import Counter
from decimal import Decimal, InvalidOperation
from datetime import datetime
from pathlib import Path
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

MONEY=r'\d+\.\d{2}'
ROW=re.compile(rf'^(P-\d+)\s+(.+?)\s+(\d+)\s+({MONEY})\s+({MONEY})$')
def one(pattern, text, label):
 match=re.findall(pattern,text,re.M)
 if len(match)!=1: raise ValueError(f'Некорректное поле: {label}')
 return match[0]
def parse_text(text):
 if not text.strip(): raise ValueError('Нет текстового слоя; требуется OCR')
 ident=one(r'^Номер:\s+(DEMO-\d+)\s*$',text,'Номер')
 date=one(r'^Дата:\s+(\d{2}\.\d{2}\.\d{4})\s*$',text,'Дата')
 datetime.strptime(date,'%d.%m.%Y')
 buyer=one(r'^Покупатель:\s+([^\n]+)$',text,'Покупатель').strip()
 amount=Decimal(one(rf'^Итого:\s+({MONEY})\s+RUB\s*$',text,'Итого'))
 lines=text.splitlines()
 begin=[i for i,line in enumerate(lines) if line.startswith('Артикул Наименование')]
 end=[i for i,line in enumerate(lines) if line.startswith('Итого:')]
 if len(begin)!=1 or len(end)!=1 or end[0]<=begin[0]+1:
  raise ValueError('Таблица не соответствует шаблону')
 items=[]
 for line in lines[begin[0]+1:end[0]]:
  match=ROW.fullmatch(line.strip())
  if not match: raise ValueError('Не распознана строка таблицы')
  sku,name,qty,price,line_amount=match.groups()
  qty=int(qty); price=Decimal(price); line_amount=Decimal(line_amount)
  if qty<=0 or price<0 or qty*price!=line_amount:
   raise ValueError('Расхождение количества, цены и суммы')
  items.append((sku,name,qty,price,line_amount))
 calc=sum((i[-1] for i in items),Decimal(0))
 if calc!=amount: raise ValueError(f'Итого в документе {amount:.2f}, по строкам {calc:.2f}')
 return ident,date,buyer,amount,items

def extract(source):
 parsed=[]; errors=[]
 with pdfplumber.open(source) as pdf:
  if len(pdf.pages)>10: raise ValueError('Демо ограничено 10 страницами')
  for number,page in enumerate(pdf.pages,1):
   try: parsed.append((number,parse_text(page.extract_text() or '')))
   except (ValueError,InvalidOperation) as e: errors.append((number,'Ошибка',str(e)))
 counts=Counter(p[1][0] for p in parsed)
 valid=[]
 for page,row in parsed:
  if counts[row[0]]>1: errors.append((page,'Ошибка',f'Дублируется номер {row[0]}'))
  else: valid.append((page,row))
 return valid, sorted(errors)
def save_workbook(source,target):
 valid,errors=extract(source); wb=Workbook()
 summary=wb.active; summary.title='Сводка'
 summary.append(['Документ','Дата','Покупатель','Позиций','Сумма, ₽','Страница PDF'])
 detail=wb.create_sheet('Строки')
 detail.append(['Документ','Артикул','Наименование','Кол-во','Цена, ₽','Сумма, ₽','Страница PDF'])
 audit=wb.create_sheet('Проверка')
 audit.append(['Страница PDF','Статус','Комментарий'])
 for p,(ident,date,buyer,total,items) in valid:
  summary.append([ident,date,buyer,len(items),float(total),p])
  audit.append([p,'Принято','Сумма и строки совпадают'])
  for sku,name,qty,price,line in items: detail.append([ident,sku,name,qty,float(price),float(line),p])
 for err in errors: audit.append(err)
 for ws,widths,monetary in [
  (summary,[17,16,24,14,18,18],{5}),
  (detail,[17,16,26,12,16,16,18],{5,6}),
  (audit,[18,16,65],set())]:
  ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
  for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
  for cell in ws[1]:
   cell.fill=PatternFill('solid',fgColor='0D766D'); cell.font=Font(name='Calibri',size=11,color='FFFFFF',bold=True)
  ws.row_dimensions[1].height=25
  for row in ws.iter_rows(min_row=2):
   for cell in row:
    cell.fill=PatternFill('solid',fgColor='F0F7F7' if cell.row%2==0 else 'FFFFFF')
    cell.alignment=Alignment(vertical='center')
    if cell.column in monetary: cell.number_format='#,##0.00'
    if ws.title=='Проверка' and row[1].value=='Ошибка': cell.fill=PatternFill('solid',fgColor='FDE8E7')
   ws.row_dimensions[row[0].row].height=22
 wb.save(target)
 return len(valid),sum(len(row[-1]) for _,row in valid),len(errors)

if __name__=='__main__':
 p=argparse.ArgumentParser(description=__doc__); p.add_argument('source',type=Path); p.add_argument('target',type=Path)
 args=p.parse_args()
 n,lines,errors=save_workbook(args.source,args.target)
 print(f'Принято страниц: {n}; строк: {lines}; отклонено: {errors}.')
