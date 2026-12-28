from pathlib import Path
from decimal import Decimal
from reportlab.pdfgen import canvas
from reportlab.lib.colors import HexColor
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

HERE=Path(__file__).parent
FONT='/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'
BOLD='/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
pdfmetrics.registerFont(TTFont('DejaVu',FONT))
pdfmetrics.registerFont(TTFont('DejaVu-Bold',BOLD))
INVOICES=[
 ('DEMO-101','15.12.2026','Север', [('P-101','Бумага A4',3,'420.00'),('P-102','Папка',2,'160.00')],None),
 ('DEMO-102','16.12.2026','Вектор', [('P-103','Скрепки',5,'80.00'),('P-104','Ручка',10,'45.00')],None),
 ('DEMO-103','17.12.2026','Рассвет', [('P-101','Бумага A4',2,'420.00'),('P-105','Блокнот',4,'220.00'),('P-102','Папка',3,'160.00')],None),
 ('DEMO-104','17.12.2026','Пример ошибки', [('P-105','Блокнот',2,'220.00')],Decimal('999.00')),
]
def money(v): return f'{Decimal(v):.2f}'
def generate(path):
 c=canvas.Canvas(str(path),pagesize=(595,842))
 for i,(ident,date,buyer,items,override) in enumerate(INVOICES):
  def t(x,y,txt,size=12,bold=False,color='#25364A'):
   c.setFillColor(HexColor(color)); c.setFont('DejaVu-Bold' if bold else 'DejaVu',size); c.drawString(x,y,txt)
  c.setFillColor(HexColor('#0D2939')); c.rect(0,747,595,95,fill=1,stroke=0)
  t(40,795,'СЧЕТ — ДЕМО',22,True,'#F1F7F9'); t(40,769,'Учебные данные • не платежный документ',10,False,'#8EE8DA')
  t(40,705,f'Номер: {ident}',14,True); t(40,677,f'Дата: {date}'); t(40,650,f'Покупатель: {buyer}')
  c.setFillColor(HexColor('#0E766D')); c.roundRect(40,580,515,32,5,fill=1,stroke=0)
  for x,h in [(49,'Артикул'),(150,'Наименование'),(350,'Кол-во'),(419,'Цена'),(493,'Сумма')]: t(x,592,h,10,True,'#FFFFFF')
  total=Decimal(0)
  for j,(sku,name,qty,price) in enumerate(items):
   y=556-34*j; line=Decimal(price)*qty; total+=line
   if j%2==0:
    c.setFillColor(HexColor('#EFF6F7')); c.rect(40,y-9,515,27,fill=1,stroke=0)
   for x,val in [(49,sku),(150,name),(350,str(qty)),(419,money(price)),(493,money(line))]: t(x,y,val,10)
  t(40,556-34*len(items)-22,f'Итого: {money(total if override is None else override)} RUB',15,True,'#0E766D')
  t(40,48,f'Синтетический пример   |   Страница {i+1}',10,False,'#687B87')
  c.showPage()
 c.save()

if __name__=='__main__': generate(HERE/'Счета_Демо.pdf')
