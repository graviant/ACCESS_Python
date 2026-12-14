"""Проверка COM, DAO и экспорта на синтетической базе. Не использует config.DATABASE."""
import struct
import sys
import gc
import json
from pathlib import Path
from tempfile import mkdtemp
from export_access import clean_temp, run


def create_probe(dispatch, path):
    app = dispatch("Access.Application")
    try:
        print(f"Версия Access через COM: {app.Version}")
        app.NewCurrentDatabase(str(path))
        db = app.CurrentDb()
        try:
            db.CreateQueryDef("ProbeQuery", "SELECT 42 AS ProbeValue;")
        finally:
            del db
        app.CloseCurrentDatabase()
    finally:
        app.Quit(2)


def probe(dispatch):
    base = Path(mkdtemp(prefix="AccessManager_"))
    try:
        src = base / "Probe.accdb"
        print("Создание временной тестовой базы...")
        create_probe(dispatch, src)
        gc.collect()
        out = base / "result"
        print("Проверка экспорта запроса ProbeQuery...")
        code = run(src, out, dispatch)
        report = json.loads((out / "manifest.json").read_text(encoding="utf-8"))
        query = out / "Queries" / "obj_ProbeQuery"
        if not query.with_suffix(".txt").is_file() or not query.with_suffix(".sql").is_file():
            raise RuntimeError("Не найдены оба файла запроса (.txt и .sql). См. сообщения выше.")
        if "42" not in query.with_suffix(".sql").read_text(encoding="utf-8"):
            raise RuntimeError("Неожиданное содержимое SQL.")
        print("Запрос выгружен: проверены .txt и .sql.")
        if code:
            raise RuntimeError("Ошибки на этапах: " + ", ".join(e["section"] for e in report["errors"]))
    finally:
        warning = clean_temp(base)
    if warning or report["warnings"]:
        print("OK: экспорт работает. Есть предупреждение об очистке временных файлов.")
    else:
        print("OK: Access, DAO, SaveAsText и SQL. Временные файлы удалены.")


def main():
    print(f"Python {sys.version.split()[0]}, {8 * struct.calcsize('P')} бит")
    print(f"Интерпретатор: {sys.executable}")
    if sys.platform != "win32":
        print("Выберите локальный интерпретатор Windows, не WSL.")
        return 1
    try:
        from win32com.client import DispatchEx
    except ImportError as exc:
        print(exc)
        print(f'Установите пакет в окружении проекта: "{sys.executable}" -m pip install pywin32==311')
        return 1
    try:
        probe(DispatchEx)
    except Exception as exc:
        print(f"Проверка не пройдена: {exc}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
