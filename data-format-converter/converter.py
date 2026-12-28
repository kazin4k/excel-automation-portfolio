"""Convert one UTF-8 flat JSON/XML/CSV file to an Excel table; all values are text."""
import argparse
import csv
import io
import json
import re
from decimal import Decimal
from pathlib import Path
from lxml import etree
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

MAX_BYTES=20*1024*1024
MAX_ROWS=5000
MAX_COLS=10

def validate_text(value):
    if len(value)>32767 or ILLEGAL_CHARACTERS_RE.search(value):
        raise ValueError("Недопустимая длина или символы в ячейке")
    return value

def unique_object(pairs):
    obj={}
    for key,value in pairs:
        if key in obj:
            raise ValueError(f"Повторный ключ JSON: {key}")
        obj[key]=value
    return obj

def bad_constant(value):
    raise ValueError(f"Недопустимое число JSON: {value}")

def json_text(value):
    if value is None: return ""
    if isinstance(value,bool): return str(value).lower()
    if isinstance(value,(str,Decimal)): return validate_text(str(value))
    raise ValueError("Вложенные объекты и массивы требуют отдельного согласования")

def read_json(raw):
    obj=json.loads(raw,object_pairs_hook=unique_object,parse_float=Decimal,parse_int=Decimal,parse_constant=bad_constant)
    if not isinstance(obj,list) or not obj or any(not isinstance(row,dict) for row in obj):
        raise ValueError("Ожидается непустой JSON-массив объектов")
    keys=list(obj[0])
    rows=[]
    for i,row in enumerate(obj,1):
        if set(row)!=set(keys): raise ValueError(f"Строка {i}: схема отличается")
        rows.append([json_text(row[k]) for k in keys])
    return keys,rows

def read_xml(raw):
    # UTF-8 decoded before parsing: disallow DOCTYPE anywhere, including before root.
    if re.search(r"<!\s*(?:DOCTYPE|ENTITY)\b",raw,re.I):
        raise ValueError("DTD и объявления сущностей XML запрещены")
    # XML encoding declarations must agree with UTF-8 (all input is UTF-8).
    if re.search(r'<\?xml[^?]*encoding\s*=\s*["\'](?!utf-8["\'])',raw,re.I):
        raise ValueError("Поддерживается только XML в UTF-8")
    parser=etree.XMLParser(resolve_entities=False,load_dtd=False,no_network=True,
                           huge_tree=False,recover=False,remove_comments=True,remove_pis=True)
    root=etree.fromstring(raw.encode("utf-8"),parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError("DTD запрещён")
    if root.attrib or root.nsmap or (root.text or "").strip():
        raise ValueError("Поддерживается простой XML без атрибутов и пространств имён")
    items=list(root)
    if not items: raise ValueError("В XML нет записей")
    kind=items[0].tag
    keys=[]; rows=[]
    for i,item in enumerate(items,1):
        if item.tag!=kind or item.attrib or (item.text or "").strip() or (item.tail or "").strip():
            raise ValueError(f"Строка {i}: ожидались одинаковые теги записей")
        fields={}
        for field in item:
            if field.tag in fields: raise ValueError(f"Повторный тег в строке {i}: {field.tag}")
            if len(field) or field.attrib or field.nsmap or (field.tail or "").strip():
                raise ValueError("Сложные вложенные поля XML не поддерживаются")
            fields[field.tag]=validate_text(field.text or "")
        if i==1: keys=list(fields)
        if set(fields)!=set(keys): raise ValueError(f"Строка {i}: схема отличается")
        rows.append([fields[k] for k in keys])
    return keys,rows

def read_csv(raw,delimiter):
    stream=io.StringIO(raw,newline="")
    reader=csv.reader(stream,delimiter=delimiter,strict=True)
    try: keys=next(reader)
    except StopIteration: raise ValueError("CSV пуст") from None
    rows=[]
    for i,row in enumerate(reader,2):
        if len(row)!=len(keys): raise ValueError(f"Строка CSV {i}: неверное количество полей")
        rows.append([validate_text(v) for v in row])
    return keys,rows

def read_file(source,delimiter=";"):
    if source.stat().st_size>MAX_BYTES: raise ValueError("Файл больше 20 МБ")
    raw=source.read_text(encoding="utf-8-sig")
    suffix=source.suffix.lower()
    if suffix==".json": keys,rows=read_json(raw)
    elif suffix==".xml": keys,rows=read_xml(raw)
    elif suffix==".csv": keys,rows=read_csv(raw,delimiter)
    else: raise ValueError("Поддерживаются только .json, .xml и .csv")
    if not (1<=len(keys)<=MAX_COLS): raise ValueError("Требуется от 1 до 10 полей")
    if any(not k.strip() for k in keys) or len({k.strip() for k in keys})!=len(keys):
        raise ValueError("Пустые или повторные заголовки запрещены")
    if not 1<=len(rows)<=MAX_ROWS: raise ValueError("Требуется от 1 до 5000 записей")
    return [validate_text(k) for k in keys],rows

def save_excel(keys,rows,output):
    output.parent.mkdir(parents=True,exist_ok=True)
    if output.suffix.lower()!=".xlsx": raise ValueError("Выход должен иметь расширение .xlsx")
    wb=Workbook()
    ws=wb.active; ws.title="Данные"
    for r,values in enumerate([keys,*rows],1):
        for c,value in enumerate(values,1):
            cell=ws.cell(r,c,value)
            # Explicitly store as a literal string, never an Excel formula.
            cell.data_type="s"; cell.number_format="@"
            cell.alignment=Alignment(vertical="center")
            if r==1:
                cell.fill=PatternFill("solid",fgColor="0C6373")
                cell.font=Font(color="FFFFFF",bold=True)
            elif r%2==0:
                cell.fill=PatternFill("solid",fgColor="E5F3F4")
    for c,key in enumerate(keys,1):
        width=max(len(key), *(len(row[c-1]) for row in rows))
        ws.column_dimensions[get_column_letter(c)].width=min(60,max(13,width+4))
    ws.freeze_panes="A2"
    ws.auto_filter.ref=ws.dimensions
    wb.save(output)

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source",type=Path)
    parser.add_argument("output",type=Path)
    parser.add_argument("--delimiter",choices=[";",",","\t"],default=";")
    args=parser.parse_args()
    try:
        keys, rows=read_file(args.source,args.delimiter)
        save_excel(keys,rows,args.output)
    except (ValueError,OSError,UnicodeError,csv.Error,etree.XMLSyntaxError) as e:
        parser.exit(2,f"Ошибка: {e}\n")
    print(f"Готово: {len(rows)} записей × {len(keys)} полей → {args.output}")

if __name__=="__main__": main()
