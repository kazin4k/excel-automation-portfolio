from openpyxl import load_workbook
from docx import Document
from fill_docs import paragraphs,fmt,TOKEN,fill
from pathlib import Path
from tempfile import TemporaryDirectory
rows=list(load_workbook('input.xlsx',data_only=True).active.values)[1:]
files=sorted(Path('output').glob('*.docx'))
assert len(files)==3
for f,row in zip(files,rows):
    actual="\n".join(p.text for p in paragraphs(Document(f)))
    for value in row: assert fmt(value) in actual, (value,actual)
    assert not TOKEN.search(actual)
print('PASS: 3 DOCX, 15/15 values, no unresolved placeholders')
with TemporaryDirectory() as tmp:
    try:fill('input.xlsx','template.docx','output')
    except ValueError as ex:assert 'пустой' in str(ex)
    else:raise AssertionError('must refuse existing output')
print('PASS: no overwrite')
