"""
backup_db.py — ежедневное резервное копирование базы vitrina.db.

Копия создаётся штатным механизмом SQLite (online backup API), поэтому
базу можно копировать даже во время работы с ней. Хранятся последние
14 копий, более старые удаляются автоматически.

Запуск вручную:   python backup_db.py
Автозапуск каждый день в 19:00 (Планировщик заданий Windows):
  schtasks /Create /SC DAILY /ST 19:00 /TN "Vitrina DB backup" ^
           /TR "python C:\\vitrina_db\\backup_db.py"
"""
import sqlite3
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
DB_PATH = BASE / "vitrina.db"
BACKUP_DIR = BASE / "backup"
KEEP = 14


def main():
    BACKUP_DIR.mkdir(exist_ok=True)
    target = BACKUP_DIR / f"vitrina_{datetime.now():%Y-%m-%d_%H-%M}.db"
    src = sqlite3.connect(DB_PATH)
    dst = sqlite3.connect(target)
    with dst:
        src.backup(dst)
    src.close()
    dst.close()

    copies = sorted(BACKUP_DIR.glob("vitrina_*.db"))
    for old in copies[:-KEEP]:
        old.unlink()
    print(f"Резервная копия: backup/{target.name} (хранится копий: {min(len(copies), KEEP)})")


if __name__ == "__main__":
    main()
