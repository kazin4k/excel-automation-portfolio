# Excel Automation Portfolio

Восемь демонстрационных проектов по автоматизации документов, таблиц и обработки данных на Python и Google Apps Script. Все исходные данные в примерах вымышлены. Это работы для портфолио, а не реальные коммерческие заказы.

## 1. Сверка прайс-листов
[Описание и инструкция](price-compare/README.md) · [Пример отчёта](price-compare/report.xlsx) · [Исходный код](price-compare/compare_prices.py)

Программа сопоставляет товары по артикулу; отмечает повышение и снижение цен, новые и удалённые позиции, рассчитывает разницу в рублях и процентах. В демонстрации — 11 артикулов.

![Демонстрация сверки прайсов](price-compare/portfolio_price_compare.jpg)

## 2. Объединение и очистка Excel-выгрузок
[Описание и инструкция](sales-merge/README.md) · [Пример отчёта](sales-merge/report.xlsx) · [Исходный код](sales-merge/merge_sales.py)

Программа объединяет исходные файлы, приводит даты, пробелы и числовые форматы к общему виду, исключает точные дубликаты и сохраняет ошибки и конфликты отдельно. Сводка и график показывают 10 корректных заказов из 16 входных строк.

![Демонстрация объединения данных](sales-merge/portfolio_merge_sales.jpg)

## 3. Заполнение документов Word из Excel
[Описание и инструкция](word-from-excel/README.md) · [Исходный код](word-from-excel/fill_docs.py) · [Входная таблица](word-from-excel/input.xlsx) · [Шаблон](word-from-excel/template.docx) · [Пример готового документа](word-from-excel/output/document_001.docx)

Из трёх строк синтетической таблицы создаются три DOCX; проверены все 15 значений и отсутствие незаполненных маркеров. Один шаблон с простыми текстовыми полями.

![Демо заполнения документов](word-from-excel/word_demo.jpg)

## 4. Извлечение данных из PDF в Excel
[Описание и инструкция](pdf-to-excel/README.md) · [Исходный код](pdf-to-excel/extract_pdf.py) · [Исходные PDF](pdf-to-excel/Счета_Демо.pdf) · [Пример отчёта](pdf-to-excel/Отчет_Демо.xlsx)

Парсер конкретного текстового шаблона демо-счетов. Из четырёх страниц приняты три, извлечено семь позиций на 4 630 ₽. Намеренная ошибка в четвёртом документе выявлена и вынесена в лист проверки. Не универсальный OCR.

![Демо извлечения данных](pdf-to-excel/portfolio_pdf_excel.jpg)

## 5. Сбор каталога в Excel и CSV
[Описание и инструкция](html-catalog-parser/README.md) · [Исходный код](html-catalog-parser/extract.py) · [Пример HTML-каталога](html-catalog-parser/catalog.html) · [Excel](html-catalog-parser/output/catalog.xlsx) · [CSV](html-catalog-parser/output/catalog.csv)

Пример парсинга локального HTML-каталога (8 вымышленных товаров). Скрипт проверяет данные перед записью. Реальный сайт не проверялся; для внешнего источника нужно согласовать доступность и адаптацию структуры.

![Демо выгрузки каталога](html-catalog-parser/portfolio.jpg)

## 6. Автоматизация Google Таблиц
[Описание и инструкция](google-sheets-apps-script/README.md) · [Исходный код Apps Script](google-sheets-apps-script/Code.gs) · [Входные данные](google-sheets-apps-script/input.csv) · [Пример результата](google-sheets-apps-script/output.csv)

Демо отчёта из 8 строк заказов: 5 оплаченных, общая выручка 10 950 ₽. Шесть проверок прошли локально в Node.js с имитацией SpreadsheetApp. Запуск в реальном аккаунте Google не проверялся.

![Демо автоматического отчёта](google-sheets-apps-script/portfolio_gas_demo.jpg)

## 7. Конвертация JSON, XML и CSV в Excel
[Описание и инструкция](data-format-converter/README.md) · [Исходный код](data-format-converter/converter.py) · [JSON](data-format-converter/inventory.json) · [XML](data-format-converter/contacts.xml) · [CSV](data-format-converter/stock.csv) · [Три выходных XLSX](data-format-converter/output/)

Преобразование трёх отдельных файлов с условными данными в Excel: 5, 4 и 4 записи соответственно. Текстовые идентификаторы сохраняют ведущие нули, значения не превращаются в формулы. Семь автоматических тестов и повторный запуск трёх конвертаций на Python 3.12 в Linux прошли успешно; Windows не проверялась.

![Демо конвертации форматов](data-format-converter/portfolio.jpg)

## 8. Пакетное переименование и сортировка файлов
[Описание и инструкция](file-sorter/README.md) · [Исходный код](file-sorter/sort_files.py) · [Исходные файлы](file-sorter/demo_input/) · [Выходные файлы](file-sorter/demo_output/) · [Предпросмотр](file-sorter/preview.csv) · [Результат](file-sorter/result.csv)

Утилита создаёт копии в новой папке: 7 учебных файлов распределены по четырём категориям, оригиналы не изменены. Пройдены семь тестов; содержимое каждой копии сверено по SHA-256. Проверялось на Python 3.12 в Linux, запуск в Windows не проверялся.

![Демо сортировки файлов](file-sorter/portfolio_files_demo.jpg)

## Запуск и проверка
Для Python-проектов зависимости и точные команды указаны в README каждой папки. Например, для первых двух проектов, парсеров и конвертера:

```bash
python -m pip install -r requirements.txt
python -m unittest -v
```

Для сортировщика не нужны сторонние зависимости: `python -m unittest -v test_sort_files.py`. Для Word-проекта — `python verify.py`; для Apps Script — `node --test test.js` (локальная имитация Google SpreadsheetApp). Подробности и ограничения смотрите в инструкции.

Проекты разработаны с помощью ИИ и проверены автоматическими тестами. Для коммерческих задач структура входных данных и правила обработки согласуются до работы.
