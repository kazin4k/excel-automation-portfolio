"""Populate a DOCX template ({{column}} tokens in a single run) from XLSX rows."""
from pathlib import Path
import argparse, re
from datetime import datetime, date
from docx import Document
from openpyxl import load_workbook

TOKEN = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
def fmt(value):
    if isinstance(value, (datetime, date)): return value.strftime("%d.%m.%Y")
    if value is None: return ""
    return str(value)

def scan(container):
    yield from container.paragraphs
    for table in container.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from scan(cell)

def paragraphs(doc):
    yield from scan(doc)
    for section in doc.sections:
        yield from scan(section.header)
        yield from scan(section.footer)

def fill(xlsx, template, output):
    book = load_workbook(xlsx, data_only=True, read_only=True)
    try:
        table = list(book.active.iter_rows(values_only=True))
    finally: book.close()
    if not table: raise ValueError("Нет заголовков.")
    headers = [fmt(v).strip() for v in table[0]]
    if any(not v for v in headers) or len(headers) != len(set(headers)):
        raise ValueError("Заголовки должны быть непустыми и уникальными.")
    rows = [r for r in table[1:] if any(v is not None for v in r)]
    if not 1 <= len(rows) <= 50: raise ValueError("Требуется от 1 до 50 непустых строк.")
    probe = Document(template)
    tokens = set()
    for p in paragraphs(probe):
        whole = set(TOKEN.findall(p.text))
        individual = set(t for run in p.runs for t in TOKEN.findall(run.text))
        if whole != individual: raise ValueError("Каждый маркер должен быть одним фрагментом текста без разделения форматированием.")
        tokens |= whole
    if not tokens: raise ValueError("Нет маркеров {{поле}} в шаблоне.")
    missing = tokens - set(headers)
    if missing: raise ValueError("Отсутствуют колонки: " + ", ".join(sorted(missing)))
    values = [dict(zip(headers, map(fmt,row))) for row in rows]
    for i, record in enumerate(values,1):
        if any(not record[t].strip() for t in tokens): raise ValueError(f"Пустое обязательное значение: строка данных {i}")
        if any(TOKEN.search(record[t]) for t in tokens): raise ValueError(f"Недопустимый маркер в данных: строка {i}")
    output = Path(output)
    if output.exists() and any(output.iterdir()): raise ValueError("Выходная папка должна быть пустой.")
    output.mkdir(parents=True, exist_ok=True)
    files=[]
    for i, record in enumerate(values,1):
        doc=Document(template)
        for p in paragraphs(doc):
            for run in p.runs:
                if TOKEN.search(run.text):
                    run.text=TOKEN.sub(lambda m:record[m.group(1)],run.text)
        dest=output/f"document_{i:03d}.docx"
        doc.save(dest); files.append(dest)
    return files

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("xlsx");p.add_argument("template");p.add_argument("output")
    a=p.parse_args()
    print(f"Готово: {len(fill(a.xlsx,a.template,a.output))} документов")
