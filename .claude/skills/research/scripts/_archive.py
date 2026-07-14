#!/usr/bin/env python3
"""
_archive.py — переносит прежние версии ресёрч-документов в архив перед тем,
как build_tz_form.py / build_final_report.py запишут новые файлы по той же
теме.

Используется двумя способами:
1. Как библиотека — build_tz_form.py и build_final_report.py вызывают
   archive_matches() сами в начале main(), поэтому архивация происходит
   автоматически при обычном прогоне скрипта, ничего отдельно помнить и
   вызывать не нужно.
2. Как отдельный скрипт — для ручной архивации файла(ов) без перегенерации:

    python3 _archive.py <file...> --to <archive_dir>

Почему это нужно: build_final_report.py всегда получает новое имя (метка
времени), но старые версии по той же теме просто остаются лежать рядом в
output_dir — ничего не подсказывает, что они устарели. build_tz_form.py
хуже — xlsx-форма пишется под ФИКСИРОВАННЫМ именем и повторный прогон
молча стирает предыдущую. archive_matches() закрывает оба случая одним
и тем же механизмом: до записи новых файлов забрать всё, что совпадает
по паттерну имени, и переложить в архив.
"""
import shutil
import sys
from datetime import datetime
from pathlib import Path


def archive_matches(patterns, archive_dir):
    """Для каждого glob-паттерна (Path.parent.glob(Path.name)) находит уже
    существующие файлы и перемещает их в archive_dir. При коллизии имени в
    архиве (файл с таким именем там уже есть) добавляет суффикс
    "_архив-ДАТА_ЧЧ-ММ" перед расширением, чтобы не перезаписать более
    раннюю архивную копию. Возвращает список новых путей в архиве."""
    archive_dir = Path(archive_dir)
    moved = []
    seen = set()

    for pattern in patterns:
        pattern = Path(pattern)
        for match in sorted(pattern.parent.glob(pattern.name)):
            if not match.is_file() or match in seen:
                continue
            seen.add(match)

            archive_dir.mkdir(parents=True, exist_ok=True)
            dest = archive_dir / match.name
            if dest.exists():
                stamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
                dest = archive_dir / f"{match.stem}_архив-{stamp}{match.suffix}"

            shutil.move(str(match), str(dest))
            moved.append(dest)

    return moved


def main():
    args = sys.argv[1:]
    if "--to" not in args:
        sys.exit("Использование: python3 _archive.py <file...> --to <archive_dir>")
    i = args.index("--to")
    files, archive_dir = args[:i], args[i + 1]
    if not files or not archive_dir:
        sys.exit("Использование: python3 _archive.py <file...> --to <archive_dir>")

    moved = archive_matches(files, archive_dir)
    for path in moved:
        print(f"[archive] -> {path}")
    if not moved:
        print("[archive] нечего архивировать — совпадений не найдено")


if __name__ == "__main__":
    main()
