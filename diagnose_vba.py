"""Отдельная проверка AccessManager 1.2. Запустить в PyCharm рядом с main.py.

Не импортирует файлы проекта. Проверяет только database/Base_GSO.accdb.
В Access открывается только одноразовая копия в test_copies, не оригинал.
Справка:
https://learn.microsoft.com/en-us/office/vba/api/access.application.iscompiled
https://learn.microsoft.com/en-us/office/vba/api/access.currentproject.istrusted
https://learn.microsoft.com/en-us/office/vba/api/access.reference.isbroken
https://learn.microsoft.com/en-us/office/vba/api/access.accommand
https://learn.microsoft.com/en-us/office/vba/api/access.acquitoption
"""
from datetime import datetime
import gc
from hashlib import sha256
import json
from pathlib import Path
import shutil
import sys
from tempfile import TemporaryDirectory
import time


ROOT = Path(__file__).resolve().parent
EXPECTED = {
    "main.py": "c54e503276d4684215d72c6d923f0e1e1bd426f7e3629a2fdc0215a3c16146e5",
    "build_test_copy.py": "f795edee379ee80383e303280caa03db902f47f4fdebab1fe03972e9642100cd",
}


def checksum(path):
    h = sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def versions(root):
    results = {}
    for name, expected in EXPECTED.items():
        try:
            data = (root / name).read_bytes().removeprefix(b"\xef\xbb\xbf")
            data = data.replace(b"\r\n", b"\n")
            results[name] = "ok" if sha256(data).hexdigest() == expected else "different"
        except OSError:
            results[name] = "unreadable"
        msg = {"ok": "совпадает с 1.2", "different": "отличается, это не обязательно ошибка",
               "unreadable": "не найден или не читается"}[results[name]]
        print(f"{name}: {msg}")
    return results


def boolean(value):
    if type(value) not in (bool, int) or value not in (-1, 0, 1):
        raise ValueError("Вместо логического значения Access вернул неизвестное состояние.")
    return bool(value)


def measure(app, info, key, label):
    info[key] = boolean(app.IsCompiled)
    print(f"{label}: IsCompiled = {info[key]}", flush=True)
    return info[key]


def optional_checks(app, info):
    # Только признаки: не сохраняем имена библиотек, пути, код или строки данных.
    try:
        info["trusted"] = boolean(app.CurrentProject.IsTrusted)
    except Exception as exc:
        info["trust_error"] = type(exc).__name__
    try:
        refs = app.References
        total = int(refs.Count)
        flags = [boolean(ref.IsBroken) for ref in refs]
        if len(flags) != total:
            raise ValueError("Неполный список ссылок")
        info.update(reference_count=total, broken_references=sum(flags))
    except Exception as exc:
        info["reference_error"] = type(exc).__name__
    print("IsTrusted:", info.get("trusted", "нет данных"),
          "| Недействительных ссылок:", info.get("broken_references", "нет данных"))


def session(path, dispatch, info, writer):
    app = dispatch("Access.Application")
    try:
        app.Visible = True
        info["step"] = "open"
        app.OpenCurrentDatabase(str(path), True)
        if not path.samefile(app.CurrentProject.FullName):
            raise RuntimeError("Открыта другая база. Остановка.")
        info["step"] = "initial_state"
        initial = measure(app, info, "opened", "Первое открытие" if writer else "Повторное открытие")
        if writer:
            info["compile_requested"] = False
            if not initial:
                info["step"] = "open_module"
                modules = app.CurrentProject.AllModules
                if modules.Count:
                    app.DoCmd.OpenModule(modules.Item(0).Name)
                del modules
                info["step"] = "compile"
                info["compile_requested"] = True
                print("Компиляция VBA без правки кода. Если Access покажет ошибку, "
                      "запишите её и закройте сообщение.", flush=True)
                app.DoCmd.RunCommand(126)
                if not measure(app, info, "after_command", "После команды"):
                    optional_checks(app, info)
                    raise RuntimeError("Access не подтвердил компиляцию контрольной копии.")
            else:
                print("Проект уже скомпилирован. Повторная команда не требуется.")
            info["step"] = "before_save"
            if not measure(app, info, "before_quit", "Перед выходом"):
                raise RuntimeError("До сохранения подтверждение компиляции потеряно.")
            if not path.samefile(app.CurrentProject.FullName):
                raise RuntimeError("База перед сохранением не совпадает с контрольной.")
        else:
            info["step"] = "read_only_checks"
            if not initial:
                time.sleep(1.0)
                measure(app, info, "after_wait", "Через 1 секунду")
            optional_checks(app, info)
            modules = app.CurrentProject.AllModules
            if modules.Count:
                app.DoCmd.OpenModule(modules.Item(0).Name)
                info["module_opened"] = True
            del modules
            measure(app, info, "after_checks", "После проверок без перекомпиляции")
        info["step"] = "quit"
        app.Quit(1 if writer else 2)
        info["step"] = "finished"
    except BaseException:
        try:
            app.Quit(2)
        except Exception:
            pass
        raise


def control(source, folder, dispatch, report):
    if not source.is_file():
        raise FileNotFoundError(source)
    lock = source.with_suffix(".laccdb")
    if lock.exists():
        raise RuntimeError("Закройте исходную базу. Найден файл блокировки.")
    before = checksum(source)
    try:
        folder.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(prefix="diagnostic_", dir=folder) as temp:
            copy = Path(temp) / "UNVERIFIED.accdb"
            shutil.copyfile(source, copy)
            if checksum(copy) != before or checksum(source) != before or lock.exists():
                raise RuntimeError("База занята или изменилась при копировании.")
            for key in ("first", "reopen"):
                report[key] = {}
                session(copy, dispatch, report[key], key == "first")
                gc.collect()
                for delay in (0.1, 0.25, 0.5, 1, 2):
                    if not copy.with_suffix(".laccdb").exists():
                        break
                    time.sleep(delay)
                if copy.with_suffix(".laccdb").exists():
                    raise RuntimeError("Access не освободил контрольную копию.")
    finally:
        report["source_unchanged"] = checksum(source) == before
        print("SHA-256 оригинала совпал:", report["source_unchanged"])
    if not report["source_unchanged"]:
        raise RuntimeError("Исходный файл изменился во время проверки.")
    state = report["reopen"]
    if not state["opened"]:
        print("При открытии контрольной копии тоже False. Для этого не нужны правки из T.")
    elif not state["after_checks"]:
        print("При открытии было True, а после чтения проекта стало False.")
    else:
        print("На контрольной копии без правок состояние сохранилось. Это не проверка пакета T.")


def main():
    print("AccessManager | Контроль без пакетного обновления")
    report = {"files": versions(ROOT)}
    source = ROOT / "database" / "Base_GSO.accdb"
    print("Источник для копирования:", source)
    print("Скрипт не меняет код или SQL. Access дважды откроет временную копию.\n"
          "При открытии возможен автозапуск VBA и доступ к связанным данным.\n"
          "Продолжайте только для доверенной изолированной базы. Не редактируйте окна Access.")
    if input("Введите ТЕСТ для проверки или Enter для выхода: ").strip() != "ТЕСТ":
        print("Остановка до запуска Access.")
        return 0
    logs = ROOT / "logs"
    logs.mkdir(exist_ok=True)
    path = logs / datetime.now().strftime("vba_control_%Y%m%d_%H%M%S_%f.json")
    try:
        from win32com.client import DispatchEx
        control(source, ROOT / "test_copies", DispatchEx, report)
    except (Exception, KeyboardInterrupt) as exc:
        report["error_type"] = type(exc).__name__
        print("Контроль не завершён:", exc)
        return 1
    finally:
        path.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
        print("Отчёт:", path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
