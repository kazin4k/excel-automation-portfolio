"""Объединение Excel-выгрузок заказов. Ошибки и конфликты не теряются."""
from pathlib import Path
from collections import defaultdict, Counter
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from datetime import date, datetime
import argparse
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference

COLS = ("Заказ", "Дата", "Филиал", "Товар", "Количество", "Сумма")
NAVY="16394B"
TEAL="007C83"
MONEY='#,##0.00 "₽"'
def clean(v):
    return " ".join(str(v).split()) if v is not None else ""
def numeric(v):
    try:
        n=Decimal(clean(v).replace(" ","").replace(",","."))
        if not n.is_finite(): raise ValueError()
        return n
    except (InvalidOperation, ValueError):
        raise ValueError(f"нечисловое значение: {v!r}") from None
def parse_date(v):
    if isinstance(v, datetime): return v.date()
    if isinstance(v,date): return v
    for fmt in ("%d.%m.%Y","%Y-%m-%d","%d/%m/%Y"):
        try: return datetime.strptime(clean(v),fmt).date()
        except ValueError: pass
    raise ValueError("неверная дата")
def normalize(raw):
    order, dt, branch, product, count, amount = raw
    order, branch, product = clean(order),clean(branch),clean(product)
    if not order: raise ValueError("нет номера заказа")
    if not branch or not product: raise ValueError("нет филиала или товара")
    n=numeric(count); money=numeric(amount)
    if n<=0 or n!=n.to_integral_value(): raise ValueError("количество должно быть целым положительным")
    if money<0: raise ValueError("сумма не может быть отрицательной")
    return (order,parse_date(dt),branch,product,int(n),money.quantize(Decimal("0.01"),rounding=ROUND_HALF_UP))
def process(paths):
    groups=defaultdict(list); issues=[]; rows_in=0
    for path in paths:
        wb=load_workbook(path,read_only=True,data_only=True)
        try:
            rows=wb.active.iter_rows(values_only=True)
            heads=next(rows,())
            lookup={clean(v).lower():i for i,v in enumerate(heads) if clean(v)}
            if not all(c.lower() in lookup for c in COLS):
                raise ValueError(f"{path.name}: отсутствует необходимый столбец")
            idx=[lookup[c.lower()] for c in COLS]
            for i,row in enumerate(rows,2):
                if not any(v is not None and v!="" for v in row): continue
                rows_in+=1
                raw=tuple(row[j] if j<len(row) else None for j in idx)
                try: rec=normalize(raw)
                except ValueError as exc:
                    issues.append(("Ошибка",path.name,i,clean(raw[0]),str(exc),raw)); continue
                groups[rec[0]].append((rec,path.name,i,raw))
        finally: wb.close()
    good=[]
    invalid_orders={i[3] for i in issues if i[3]}
    for order, group in sorted(groups.items()):
        records={r[0] for r in group}
        if len(records)>1 or order in invalid_orders:
            reason="разные сведения для одного номера заказа" if len(records)>1 else "другая строка этого заказа не прошла проверку"
            for _,src,n,raw in group:
                issues.append(("Конфликт",src,n,order,reason,raw))
        else:
            rec,src,n,raw=group[0]
            good.append((rec,src,n))
            for _,s,j,r in group[1:]:
                issues.append(("Дубликат",s,j,order,f"совпадает с {src}, строка {n}",r))
    assert rows_in==len(good)+len(issues)
    return good, issues, rows_in

def style(ws,widths):
    ws.sheet_view.showGridLines=False
    for c in ws[1]:
        c.font=Font(name="Calibri",bold=True,color="FFFFFF")
        c.fill=PatternFill("solid",fgColor=NAVY)
        c.alignment=Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[1].height=30
    ws.freeze_panes="A2"
    ws.auto_filter.ref=ws.dimensions
    for k,v in widths.items(): ws.column_dimensions[k].width=v
def set_text(c,v):
    c.value=clean(v)
    c.data_type="s"
def put(ws,row,text_cols=()):
    ws.append(list(row))
    for j in text_cols: set_text(ws.cell(ws.max_row,j),row[j-1])
def report(paths,out):
    good,issues,total=process(paths)
    wb=Workbook()
    summary=wb.active; summary.title="Сводка"
    summary.append(["Показатель","Значение"])
    counts=Counter(i[0] for i in issues)
    sum_rev=sum((r[0][5] for r in good),Decimal("0"))
    for name,value in [("Файлов",len(paths)),("Входных строк",total),("Корректных уникальных заказов",len(good)),("Дубликатов исключено",counts["Дубликат"]),("Ошибочных строк",counts["Ошибка"]),("Конфликтных строк",counts["Конфликт"]),("Сумма продаж, ₽",float(sum_rev))]:
        summary.append([name,value])
        summary.cell(summary.max_row,2).font=Font(color=TEAL,bold=True,size=14)
        summary.row_dimensions[summary.max_row].height=28
    summary["B8"].number_format=MONEY
    style(summary,{"A":38,"B":24})
    summary.auto_filter.ref=None
    summary["A10"]="ИТОГИ ПО ФИЛИАЛАМ"
    summary["A10"].font=Font(bold=True,color=NAVY,size=15)
    summary.append(["Филиал","Продажи, ₽","Заказов"])
    for c in summary[11]:
        c.fill=PatternFill("solid",fgColor=NAVY); c.font=Font(bold=True,color="FFFFFF")
    agg=defaultdict(lambda:[Decimal("0"),0])
    for row,_,_ in good:
        agg[row[2]][0]+=row[5];agg[row[2]][1]+=1
    for branch,(s,n) in sorted(agg.items()):
        put(summary,(branch,float(s),n),(1,))
        summary.cell(summary.max_row,2).number_format=MONEY
    summary.column_dimensions["C"].width=18
    if agg:
        chart=BarChart();chart.type="col";chart.style=10;chart.title="Продажи по филиалам"
        chart.y_axis.title="руб."
        chart.add_data(Reference(summary,min_col=2,min_row=11,max_row=summary.max_row),titles_from_data=True)
        chart.set_categories(Reference(summary,min_col=1,min_row=12,max_row=summary.max_row))
        chart.legend=None;chart.width=19;chart.height=10
        summary.add_chart(chart,"E2")
    ws=wb.create_sheet("Чистые данные");ws.append([*COLS,"Источник","Строка"])
    for r,src,n in good:
        put(ws,(*r[:5],float(r[5]),src,n),(1,3,4,7))
        ws.cell(ws.max_row,2).number_format="dd.mm.yyyy";ws.cell(ws.max_row,6).number_format=MONEY
    style(ws,{"A":14,"B":15,"C":17,"D":32,"E":17,"F":20,"G":22,"H":12})
    err=wb.create_sheet("Проверить");err.append(["Причина","Файл","Строка","Заказ","Комментарий",*["Вход: "+c for c in COLS]])
    for kind,src,n,order,detail,raw in issues:
        put(err,(kind,src,n,order,detail,*raw),tuple(i for i in range(1,12) if i!=3))
        err.cell(err.max_row,1).fill=PatternFill("solid",fgColor="FFE6C7" if kind=="Дубликат" else "FCE1DA")
    style(err,{"A":17,"B":23,"C":12,"D":16,"E":55,"F":17,"G":18,"H":20,"I":30,"J":16,"K":18})
    wb.save(out)
    return good,issues,total,sum_rev

def main():
    parser=argparse.ArgumentParser(description="Собрать отчёт из нескольких XLSX.")
    parser.add_argument("--out",required=True,type=Path)
    parser.add_argument("inputs",nargs="+",type=Path)
    args=parser.parse_args()
    if args.out.suffix.lower()!=".xlsx" or args.out.exists():
        parser.error("Укажи новый выходной файл .xlsx, чтобы не перезаписывать данные.")
    if len(set(p.resolve() for p in args.inputs))!=len(args.inputs):
        parser.error("Один входной файл указан дважды.")
    try:
        good,issues,total,s=report(args.inputs,args.out)
        print(f"Готово: {total} строк, {len(good)} уникальных заказов, {len(issues)} строк на проверку, сумма {s} ₽.")
    except (ValueError,OSError) as exc: parser.exit(1,f"Ошибка: {exc}\n")
if __name__=="__main__": main()
