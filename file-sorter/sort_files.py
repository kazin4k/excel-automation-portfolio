"""Командная утилита: безопасная сортировка и переименование копий."""
import argparse
import csv
import os
import re
import shutil
import stat
import sys
from pathlib import Path

GROUPS = {
    'documents': {'.pdf', '.docx', '.txt', '.rtf'},
    'tables': {'.xlsx', '.xls', '.csv', '.tsv'},
    'images': {'.png', '.jpg', '.jpeg', '.gif', '.webp'},
}

def group_for(ext):
    return next((g for g, types in GROUPS.items() if ext in types), 'other')

def make_plan(source, destination, prefix):
    source, destination = Path(source), Path(destination)
    if not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9_-]{0,39}', prefix):
        raise ValueError('Префикс: 1–40 латинских букв, цифр, дефисов или подчёркиваний; первый символ — буква/цифра.')
    if source.is_symlink() or not source.is_dir():
        raise ValueError('Нужна обычная папка-источник, не ссылка.')
    source = source.resolve(strict=True)
    # Reject existing destination (incl. symlink) and destination nested inside source.
    if destination.exists() or destination.is_symlink():
        raise ValueError('Папка назначения уже существует: возможна коллизия. Выберите новый путь.')
    if not destination.parent.is_dir() or destination.parent.is_symlink():
        raise ValueError('Родитель папки назначения должен существовать и не быть ссылкой.')
    destination = destination.resolve()
    if destination == source or source in destination.parents:
        raise ValueError('Папка назначения должна быть вне папки-источника.')
    files = []
    skipped = []
    for path in source.iterdir():
        if path.is_symlink() or not path.is_file():
            skipped.append(path.name)
        else:
            files.append(path)
    if len(files) > 500:
        raise ValueError('Одна папка: не более 500 обычных файлов за запуск.')
    if not files:
        raise ValueError('Нет обычных файлов для обработки.')
    files.sort(key=lambda p: (p.name.casefold(), p.name))
    plan, seen = [], set()
    for i, path in enumerate(files, 1):
        ext = path.suffix.lower()
        # Не переносим опасные или необычные символы расширения в новое имя.
        if ext and not re.fullmatch(r'\.[a-z0-9]{1,15}', ext):
            raise ValueError('Нестандартное расширение файла: ' + path.name)
        folder = group_for(ext)
        rel = Path(folder) / f'{prefix}_{i:03d}{ext}'
        if str(rel).casefold() in seen:
            raise ValueError('Коллизия новых имён: ' + str(rel))
        seen.add(str(rel).casefold())
        plan.append((path, rel))
    return source, destination, plan, sorted(skipped)

def apply_plan(destination, plan):
    # Exclusive directory creation: existing output folder is never overwritten.
    destination.mkdir(exist_ok=False)
    for source, rel in plan:
        if source.is_symlink() or not source.is_file():
            raise ValueError('Источник изменился после предпросмотра: ' + source.name)
        target = destination / rel
        target.parent.mkdir(exist_ok=True)
        if target.parent.is_symlink() or not target.parent.is_dir():
            raise ValueError('Небезопасная папка назначения.')
        # Exclusive file creation, so no existing file can be silently overwritten.
        fd = os.open(source, os.O_RDONLY | getattr(os, 'O_BINARY', 0) | getattr(os, 'O_NOFOLLOW', 0))
        with os.fdopen(fd, 'rb') as src:
            if not stat.S_ISREG(os.fstat(src.fileno()).st_mode):
                raise ValueError('Источник должен быть обычным файлом.')
            with target.open('xb') as dst:
                shutil.copyfileobj(src, dst)

def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('source', help='Папка-источник')
    p.add_argument('destination', help='Новая папка для копий')
    p.add_argument('--prefix', default='file', help='Префикс новых имён')
    p.add_argument('--apply', action='store_true', help='Создать копии; по умолчанию только предпросмотр')
    args = p.parse_args(argv)
    try:
        _, destination, plan, skipped = make_plan(args.source, args.destination, args.prefix)
        if args.apply:
            apply_plan(destination, plan)
        writer = csv.writer(sys.stdout, lineterminator='\n')
        writer.writerow(['Исходное имя', 'Новое имя'])
        writer.writerows((source.name, rel.as_posix()) for source, rel in plan)
        if skipped:
            print('Пропущено (папки, ссылки, специальные файлы): ' + ', '.join(skipped), file=sys.stderr)
        print(f'{"Скопировано" if args.apply else "Предпросмотр"}: {len(plan)} файлов; оригиналы не изменены.', file=sys.stderr)
        return 0
    except (OSError, ValueError) as exc:
        print(f'Ошибка: {exc}. Оригиналы не изменены. При ошибке копирования в новой папке могут остаться частичные копии.', file=sys.stderr)
        return 1

if __name__ == '__main__':
    raise SystemExit(main())
