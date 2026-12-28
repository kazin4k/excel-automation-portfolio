from docx import Document
from docx.shared import Pt, RGBColor, Cm
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import date
w=Workbook();s=w.active;s.title="Акты"
rows=[("Номер","Дата","Заказчик","Услуга","Сумма"),("001",date(2026,12,10),"Демо Альфа","Подготовка отчёта","4 500 ₽"),("002",date(2026,12,11),"Демо Бета","Обработка данных","6 200 ₽"),("003",date(2026,12,12),"Демо Гамма","Сверка таблиц","3 900 ₽")]
for row in rows:s.append(row)
for cell in s[1]:
    cell.fill=PatternFill("solid",fgColor="12304A");cell.font=Font(name="Arial",color="FFFFFF",bold=True);cell.alignment=Alignment(vertical="center")
s.row_dimensions[1].height=28
for c,width in zip("ABCDE",[12,15,24,30,17]):s.column_dimensions[c].width=width
for row in s.iter_rows(min_row=2):
    row[1].number_format="dd.mm.yyyy"
s.freeze_panes="A2";w.save("input.xlsx")
d=Document()
sec=d.sections[0];sec.top_margin=Cm(2.5);sec.bottom_margin=Cm(2.5)
normal=d.styles["Normal"];normal.font.name="Arial";normal.font.size=Pt(12)
title=d.add_heading("АКТ ВЫПОЛНЕННЫХ РАБОТ",0)
title.runs[0].font.color.rgb=RGBColor.from_string("12304A")
d.add_paragraph("ДЕМОНСТРАЦИОННЫЙ ПРИМЕР • условные данные")
p=d.add_paragraph();p.add_run("Номер: ").bold=True;p.add_run("{{Номер}}");p.add_run("       Дата: ").bold=True;p.add_run("{{Дата}}")
p=d.add_paragraph();p.add_run("Заказчик: ").bold=True;p.add_run("{{Заказчик}}")
t=d.add_table(rows=2,cols=2);t.style="Light Shading Accent 1"
t.cell(0,0).text="Описание услуги";t.cell(0,1).text="Стоимость"
t.cell(1,0).text="{{Услуга}}";t.cell(1,1).text="{{Сумма}}"
d.add_paragraph("Сведения представлены в учебных целях. Документ не является реальным актом.")
d.add_paragraph("Подпись заказчика: __________________")
d.save("template.docx")
