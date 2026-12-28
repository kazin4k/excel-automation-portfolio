"""Сверка прайс-листов по артикулу; Python 3.10+ и openpyxl."""
from pathlib import Path
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import argparse
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

CENT = Decimal("0.01")
NAVY = "16324B"
TEAL = "007C83"
MONEY = '#,##0.00 "₽"'
HEADERS = ("Артикул", "Название", "Цена")

def price(value, source, row):
    try:
        p = Decimal(str(value).replace(" ", "").replace("\u00a0", "").replace(",", "."))
        if not p.is_finite() or p < 0: raise ValueError()
        return p.quantize(CENT, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError):
        raise ValueError(f"{source}, строка {row}: некорректная цена {value!r}") from None

def read_price_list(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = wb.active.iter_rows(values_only=True)
        headers = next(rows, ())
        lookup = {str(v).strip().lower(): i for i,v in enumerate(headers) if v is not None}
        if not all(h.lower() in lookup for h in HEADERS):
            raise ValueError(f"{path}: нужны заголовки {', '.join(HEADERS)}")
        idx = [lookup[h.lower()] for h in HEADERS]
        result = {}
        for n, row in enumerate(rows, start=2):
            if all(v is None or v == "" for v in row): continue
            sku, name, value = [row[i] if i < len(row) else None for i in idx]
            if sku is None or not str(sku).strip() or name is None or not str(name).strip():
                raise ValueError(f"{path}, строка {n}: отсутствуют артикул или название")
            sku = str(sku).strip()
            if sku in result: raise ValueError(f"{path}, строка {n}: повтор артикула {sku}")
            result[sku] = (str(name).strip(), price(value, path, n))
        return result
    finally:
        wb.close()

def compare(old, new):
    report = []
    for sku in sorted(old.keys() | new.keys()):
        previous, current = old.get(sku), new.get(sku)
        p0, p1 = previous[1] if previous else None, current[1] if current else None
        delta = p1 - p0 if previous and current else None
        status = ("Новый" if previous is None else "Удалён" if current is None else
                  "Подорожал" if delta > 0 else "Подешевел" if delta < 0 else "Без изменений")
        report.append((sku, (current or previous)[0], p0, p1, delta,
                       delta/p0 if delta is not None and p0 != 0 else None,
                       status, bool(previous and current and previous[0] != current[0])))
    return report

def header(ws, row, last):
    for c in ws[row][:last]:
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.font = Font(name="Calibri", color="FFFFFF", bold=True)
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30

def widths(ws, mapping):
    for col, w in mapping.items(): ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False

def excel_text(cell, value):
    cell.value = str(value)
    cell.data_type = "s"  # данные не превращаются в формулы

def build_report(old, new, out):
    rows = compare(old, new)
    wb = Workbook()
    summary = wb.active
    summary.title = "Сводка"
    summary.merge_cells("A1:D1")
    summary["A1"] = "СВЕРКА ПРАЙС-ЛИСТОВ"
    summary["A1"].font = Font(name="Calibri", color="FFFFFF", size=22, bold=True)
    summary["A1"].fill = PatternFill("solid", fgColor=NAVY)
    summary["A1"].alignment = Alignment(vertical="center")
    summary.row_dimensions[1].height = 42
    summary.merge_cells("A2:D2")
    summary["A2"] = "Сравнение по артикулу • рубли"
    summary["A2"].font = Font(color=TEAL, italic=True, size=12)
    summary.row_dimensions[2].height = 24
    summary.append([])
    summary.append(["Показатель", "Позиций", "Что означает", ""])
    header(summary, 4, 4)
    metrics = [
        ("Старый прайс", len(old), "Количество позиций до обновления"),
        ("Новый прайс", len(new), "Количество позиций после обновления"),
        ("Новые", sum(r[6]=="Новый" for r in rows), "Появились в новом файле"),
        ("Удалённые", sum(r[6]=="Удалён" for r in rows), "Отсутствуют в новом файле"),
        ("Подорожали", sum(r[6]=="Подорожал" for r in rows), "Цена увеличилась"),
        ("Подешевели", sum(r[6]=="Подешевел" for r in rows), "Цена снизилась"),
        ("Без изменений", sum(r[6]=="Без изменений" for r in rows), "Цена не изменилась"),
        ("Переименованы", sum(r[7] for r in rows), "Название изменилось; сопоставление по артикулу"),
    ]
    for item in metrics:
        summary.append(item)
        row = summary.max_row
        summary.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
        summary.row_dimensions[row].height = 28
        for c in summary[row]:
            c.fill = PatternFill("solid", fgColor="EAF3F4" if row%2 else "F5F7FA")
            c.alignment = Alignment(vertical="center", wrap_text=True)
        summary.cell(row,2).font = Font(color=TEAL, bold=True, size=15)
    summary.merge_cells("A14:D14")
    summary["A14"] = "Открой лист «Изменения»: фильтры по статусу и цены по каждому артикулу."
    summary["A14"].alignment = Alignment(wrap_text=True, vertical="center")
    summary.row_dimensions[14].height = 36
    widths(summary, {"A":24,"B":14,"C":36,"D":28})
    ws = wb.create_sheet("Изменения")
    ws.append(["Артикул","Название","Старая цена","Новая цена","Изменение, ₽","Изменение, %","Статус","Название изменено"])
    colors = {"Новый":"D9EDE1", "Удалён":"FFE0D9", "Подорожал":"FFE6C7", "Подешевел":"D9EDE1", "Без изменений":"E9EDF3"}
    for record in rows:
        sku, name, p0, p1, delta, change, status, rename = record
        ws.append([None,None,*[float(v) if v is not None else None for v in (p0,p1,delta,change)],status,"Да" if rename else "Нет"])
        r=ws.max_row
        excel_text(ws.cell(r,1),sku)
        excel_text(ws.cell(r,2),name)
        for c in ws[r][2:5]: c.number_format=MONEY
        ws.cell(r,6).number_format='0.00%'
        ws.cell(r,7).fill=PatternFill("solid", fgColor=colors[status])
        ws.cell(r,7).font=Font(bold=True,color=NAVY)
        ws.row_dimensions[r].height=22
    header(ws,1,8)
    ws.freeze_panes="C2"
    ws.auto_filter.ref=ws.dimensions
    widths(ws, {"A":15,"B":30,"C":18,"D":18,"E":18,"F":19,"G":20,"H":22})
    for title, data in [("Старый прайс", old), ("Новый прайс", new)]:
        sheet = wb.create_sheet(title)
        sheet.append(list(HEADERS))
        for sku, (name,p) in sorted(data.items()):
            sheet.append([None,None,float(p)])
            excel_text(sheet.cell(sheet.max_row,1),sku)
            excel_text(sheet.cell(sheet.max_row,2),name)
            sheet.cell(sheet.max_row,3).number_format=MONEY
        header(sheet,1,3)
        sheet.freeze_panes="A2"
        sheet.auto_filter.ref=sheet.dimensions
        widths(sheet,{"A":18,"B":35,"C":20})
    wb.save(out)
    return rows

def main():
    parser = argparse.ArgumentParser(description="Сравнить два Excel-прайса по артикулу.")
    parser.add_argument("old", type=Path)
    parser.add_argument("new", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if args.output.resolve() in (args.old.resolve(),args.new.resolve()):
        parser.error("Укажи новый файл для результата, чтобы сохранить оригиналы.")
    if args.output.suffix.lower() != ".xlsx": parser.error("Результат должен иметь расширение .xlsx")
    if args.output.exists(): parser.error("Итоговый файл уже существует. Выбери другое имя.")
    try:
        rows = build_report(read_price_list(args.old), read_price_list(args.new), args.output)
        print(f"Готово: {args.output}. Сравнено артикулов: {len(rows)}")
    except (ValueError, OSError) as exc: parser.exit(1, f"Ошибка: {exc}\n")

if __name__ == "__main__":
    main()
