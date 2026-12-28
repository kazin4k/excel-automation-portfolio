"""Parse a known, permitted HTML catalogue structure into XLSX and CSV."""
import argparse
import csv
import re
from decimal import Decimal
from pathlib import Path
from lxml import html
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEADERS = ("Артикул", "Название", "Категория", "Цена, ₽", "Наличие")

def parse(source):
    tree = html.fromstring(source.read_text(encoding="utf-8"))
    cards = tree.xpath('//main[@id="catalog"]/article')
    if not cards:
        raise ValueError("Карточки товаров не найдены: проверьте структуру HTML.")
    rows = []
    seen = set()
    for i, card in enumerate(cards, start=1):
        try:
            sku = card.get("data-sku", "").strip()
            def field(query):
                matches = card.xpath(query)
                if len(matches) != 1:
                    raise ValueError("не найдено единственное поле: " + query)
                value = " ".join(matches[0].text_content().split())
                if not value:
                    raise ValueError("пустое поле: " + query)
                return value
            name = field("./h2")
            category = field('./p[@class="category"]')
            raw_price = re.sub(r"\s+", "", field('./p[@class="price"]')).removesuffix("₽")
            if not re.fullmatch(r"[0-9]+(?:,[0-9]{2})?", raw_price):
                raise ValueError("неверный формат цены")
            price = Decimal(raw_price.replace(",", "."))
            stock = field('./p[@class="stock"]')
            if stock not in ("В наличии", "Нет в наличии"):
                raise ValueError("неизвестный статус наличия")
            if not sku or sku in seen:
                raise ValueError("пустой или повторный артикул")
            if any(value.startswith(("=", "+", "-", "@")) for value in (sku, name, category, stock)):
                raise ValueError("опасное начало текстового поля")
            seen.add(sku)
            rows.append((sku, name, category, price, stock))
        except ValueError as exc:
            raise ValueError(f"Карточка {i}: {exc}") from exc
    return rows

def save(rows, folder):
    folder.mkdir(parents=True, exist_ok=True)
    with (folder / "catalog.csv").open("w", encoding="utf-8-sig", newline="") as out:
        writer = csv.writer(out, delimiter=";")
        writer.writerow(HEADERS)
        writer.writerows((*row[:3], f"{row[3]:.2f}".replace(".", ","), row[4]) for row in rows)
    wb = Workbook()
    ws = wb.active
    ws.title = "Каталог"
    ws.append(HEADERS)
    for row in rows:
        ws.append((*row[:3], float(row[3]), row[4]))
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="0B5262")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="center")
            if cell.row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="E8F4F4")
        row[3].number_format = '#,##0.00'
    for i, width in enumerate((16, 32, 24, 18, 22), start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(folder / "catalog.xlsx")

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("html", type=Path)
    parser.add_argument("--out", type=Path, default=Path("output"))
    args = parser.parse_args()
    rows = parse(args.html)
    save(rows, args.out)
    print(f"Выгружено {len(rows)} товаров в Excel и CSV")

if __name__ == "__main__":
    main()
