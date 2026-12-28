from openpyxl import Workbook
from compare_prices import header, widths, MONEY, HEADERS, excel_text
old=[("0001","Кабель USB-C",390),("0002","Зарядное устройство",890),("0003","Мышь беспроводная",1200),("0004","Клавиатура",1590),("0005","Подставка для ноутбука",1150),("0006","Коврик для мыши",450),("0007","USB-хаб",990),("0008","Чехол для ноутбука",750),("0009","Наушники",1990)]
new=[("0001","Кабель USB-C",420),("0002","Зарядное устройство",850),("0003","Мышь беспроводная",1200),("0004","Клавиатура компактная",1490),("0005","Подставка для ноутбука",1250),("0007","USB-хаб",1090),("0009","Наушники",1990),("0010","Веб-камера",1790),("0011","Сетевой фильтр",690)]
for filename, data in (("price_old.xlsx",old),("price_new.xlsx",new)):
    wb=Workbook()
    ws=wb.active
    ws.title="Прайс"
    ws.append(list(HEADERS))
    for sku,name,p in data:
        ws.append([None,None,p])
        excel_text(ws.cell(ws.max_row,1),sku)
        excel_text(ws.cell(ws.max_row,2),name)
        ws.cell(ws.max_row,3).number_format=MONEY
    header(ws,1,3)
    widths(ws,{"A":15,"B":32,"C":18})
    ws.auto_filter.ref=ws.dimensions
    ws.freeze_panes="A2"
    wb.save(filename)
