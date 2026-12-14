r"""Выгрузка исходников Access для анализа, не резервная копия базы.

Windows, настольный Microsoft Access, Python 3.9+.
    py -m pip install pywin32
    py export_access.py "C:\Projects\Test.accdb"

Используйте только доверенную тестовую базу без связей с рабочими данными.
При открытии в Access возможен автозапуск кода. Перед отправкой проверьте
выгрузку на наличие паролей, строк подключения и личных данных.

API:
https://pypi.org/project/pywin32/
https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/application-save-as-text
https://learn.microsoft.com/en-us/office/vba/api/access.acobjecttype
https://learn.microsoft.com/en-us/office/vba/api/access.currentproject
https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/tabledef-object-dao
https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/relation-object-dao
"""
import argparse
import gc
import json
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path
from tempfile import mkdtemp
from time import sleep


def save_json(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")


def filename(name):
    # Префикс исключает зарезервированные имена Windows, например CON.
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).rstrip(". ")
    return "obj_" + safe


def export(app, root, report):
    def error(section, name, exc):
        report["errors"].append({"section": section, "name": name, "error": str(exc)})
        print(f"Ошибка: {section} / {name}: {exc}", file=sys.stderr)

    def objects(section, collection):
        try:
            items = collection()
            for i in range(items.Count):
                try:
                    obj = items.Item(i)
                    yield obj.Name, obj
                except Exception as exc:
                    error(section, f"#{i}", exc)
        except Exception as exc:
            error(section, "collection", exc)

    db = app.CurrentDb()
    groups = [
        ("Modules", 5, lambda: app.CurrentProject.AllModules),
        ("Forms", 2, lambda: app.CurrentProject.AllForms),
        ("Reports", 3, lambda: app.CurrentProject.AllReports),
        ("Macros", 4, lambda: app.CurrentProject.AllMacros),
        ("Queries", 1, lambda: app.CurrentData.AllQueries),
    ]
    for folder, kind, collection in groups:
        directory = root / folder
        directory.mkdir()
        used = set()
        for name, obj in objects(folder, collection):
            if kind == 1 and name.startswith("~"):
                report["skipped_queries"].append(name)
                continue
            stem = filename(name)
            base, n = stem, 1
            while stem.casefold() in used:
                n += 1
                stem = f"{base}_{n}"
            used.add(stem.casefold())
            entry = {"type": folder, "name": name, "files": []}
            report["objects"].append(entry)
            path = directory / (stem + ".txt")
            try:
                app.SaveAsText(kind, name, str(path))
                if not path.is_file() or not path.stat().st_size:
                    raise RuntimeError("Access не создал непустой файл")
                entry["files"].append(path.relative_to(root).as_posix())
            except Exception as exc:
                error(folder, name, exc)
            if kind == 1:
                try:
                    sql = directory / (stem + ".sql")
                    sql.write_text(db.QueryDefs.Item(name).SQL, encoding="utf-8")
                    entry["files"].append(sql.relative_to(root).as_posix())
                except Exception as exc:
                    error("SQL", name, exc)

    schema = {"tables": [], "relations": []}
    for name, table in objects("Tables", lambda: db.TableDefs):
        if name.lower().startswith(("msys", "~")):
            continue
        item = {"name": name, "fields": [], "indexes": []}
        schema["tables"].append(item)
        try:
            item["linked"] = bool(table.Attributes & 0x60000000)
            if item["linked"]:
                # Не запрашиваем метаданные у внешнего источника.
                continue
            for field in table.Fields:
                item["fields"].append({"name": field.Name, "dao_type": field.Type,
                                       "size": field.Size, "required": bool(field.Required)})
            for idx in table.Indexes:
                item["indexes"].append({"name": idx.Name, "primary": bool(idx.Primary),
                                        "unique": bool(idx.Unique),
                                        "fields": [f.Name for f in idx.Fields]})
        except Exception as exc:
            error("Tables", name, exc)
    for name, rel in objects("Relations", lambda: db.Relations):
        try:
            if any(t.lower().startswith(("msys", "~")) for t in (rel.Table, rel.ForeignTable)):
                continue
            schema["relations"].append({
                "name": name, "table": rel.Table, "foreign_table": rel.ForeignTable,
                "fields": [[f.Name, f.ForeignName] for f in rel.Fields],
                "attributes": rel.Attributes,
            })
        except Exception as exc:
            error("Relations", name, exc)
    save_json(root / "schema.json", schema)


def clean_temp(folder):
    """Только для собственных каталогов mkdtemp. Access может закрываться не сразу."""
    gc.collect()
    for delay in (0, 0.1, 0.25, 0.5, 1, 1.5, 2):
        if delay:
            sleep(delay)
        try:
            shutil.rmtree(folder)
            return None
        except OSError as exc:
            if isinstance(exc, FileNotFoundError) and not folder.exists():
                return None
            last_error = str(exc)
    msg = f"Остались временные файлы в {folder}. После закрытия Access проверьте папку. {last_error}"
    print(f"Предупреждение: {msg}", flush=True)
    return msg


def run(source, root, dispatch):
    root.mkdir(parents=True, exist_ok=False)
    report = {"objects": [], "skipped_queries": [], "errors": [], "warnings": [], "finished": False}
    temp = None
    app = None
    opened = False
    stage = "Копирование"
    try:
        temp = Path(mkdtemp(prefix="access_export_"))
        copy = temp / source.name
        shutil.copyfile(source, copy)
        stage = "Запуск Access"
        app = dispatch("Access.Application")
        app.Visible = True
        stage = "Открытие временной копии"
        app.OpenCurrentDatabase(str(copy))
        opened = True
        stage = "Экспорт объектов"
        export(app, root, report)
        report["finished"] = True
    except Exception as exc:
        report["errors"].append({"section": stage, "error": str(exc)})
        print(f"Ошибка ({stage}): {exc}", flush=True)
    finally:
        if app is not None:
            gc.collect()
            if opened:
                try:
                    app.CloseCurrentDatabase()
                except Exception as exc:
                    report["errors"].append({"section": "CloseCurrentDatabase", "error": str(exc)})
                    print(f"Ошибка закрытия базы: {exc}", flush=True)
            try:
                app.Quit(2)  # acQuitSaveNone
            except Exception as exc:
                report["errors"].append({"section": "Quit", "error": str(exc)})
                print(f"Ошибка завершения Access: {exc}", flush=True)
            app = None
        if temp is not None:
            warning = clean_temp(temp)
            if warning:
                report["warnings"].append(warning)
        save_json(root / "manifest.json", report)
    print(f"Папка: {root}\nОбъектов: {len(report['objects'])}. Ошибок: {len(report['errors'])}. "
          f"Предупреждений: {len(report['warnings'])}.")
    return int(bool(report["errors"]))


def main():
    parser = argparse.ArgumentParser(description="Экспорт исходников доверенной тестовой базы Access")
    parser.add_argument("database", type=Path, help="Путь к закрытому файлу .accdb")
    parser.add_argument("--out", type=Path, help="Новая папка экспорта (не должна существовать)")
    args = parser.parse_args()
    source = args.database.resolve()
    if not source.is_file() or source.suffix.lower() != ".accdb":
        parser.error("Нужен существующий файл .accdb")
    if source.with_suffix(".laccdb").exists():
        parser.error("Обнаружен файл блокировки. Закройте базу и повторите попытку.")
    root = (args.out or source.parent / datetime.now().strftime("Access_export_%Y%m%d_%H%M%S")).resolve()
    if root.exists():
        parser.error("Папка уже существует. Укажите новую папку через --out.")
    try:
        from win32com.client import DispatchEx
    except ImportError:
        parser.error("Нужны Windows и pywin32: py -m pip install pywin32")
    print("Access может запустить код при открытии, даже в копии базы.\n"
          "Используйте только доверенную тестовую базу без доступа к рабочим данным.")
    if input("Продолжить? [да/нет] ").strip().lower() not in ("да", "yes"):
        return 1
    return run(source, root, DispatchEx)


if __name__ == "__main__":
    sys.exit(main())
