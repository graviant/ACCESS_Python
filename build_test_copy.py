"""AccessManager: пакет изменений VBA и сохранённых SQL, только в новой тестовой копии."""
from datetime import datetime
from difflib import SequenceMatcher
from hashlib import sha256
from pathlib import Path
import gc
import json
import re
import shutil
import sys
import time

from compare_sources import BASE, SNAPSHOT, Change, compare

DATABASE = BASE / "database" / "Base_GSO.accdb"
OUTPUT = BASE / "test_copies"
AC_COMPILE_AND_SAVE_ALL_MODULES = 126
AC_QUIT_SAVE_ALL = 1
AC_QUIT_SAVE_NONE = 2
BUILD_VERSION = "VBA 1.3"


class CompilationError(RuntimeError):
    """Нет подтверждения компиляции. Это не всегда ошибка в коде VBA."""


def digest(path):
    h = sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(block)
    return h.digest()


def normalize(text):
    return "\n".join(line.rstrip(" \t") for line in
                     text.replace("\r\n", "\n").replace("\r", "\n").split("\n")).rstrip("\n")


def read_module(module):
    count = int(module.CountOfLines)
    if not count:
        return ""
    getter = getattr(module, "Lines", None)
    if not callable(getter):
        getter = module.GetLines
    return normalize(getter(1, count))


def patch_module(module, change):
    if not change.can_test:
        raise ValueError("Разрешены только непустые правки существующего VBA.")
    old, new = normalize(change.old), normalize(change.new)
    if read_module(module) != old:
        raise ValueError("Код в копии не совпадает с эталоном. Сделайте свежий экспорт.")
    if not new or new == old or "\x00" in new or re.search(r"(?im)^\s*Attribute\s+", new):
        raise ValueError("Нет содержательной правки либо найдены служебные атрибуты.")
    a, b = old.split("\n"), new.split("\n")
    # С конца, чтобы номера строк в предыдущих участках не смещались.
    for op, i, j, k, l in reversed(SequenceMatcher(None, a, b, autojunk=False).get_opcodes()):
        if op == "equal":
            continue
        if op == "replace" and j-i == l-k == 1 and b[k]:
            module.ReplaceLine(i+1, b[k])
        else:
            if j > i:
                module.DeleteLines(i+1, j-i)
            if l > k:
                module.InsertLines(i+1, "\r\n".join(b[k:l]))
    if read_module(module) != new:
        raise ValueError("Текст после правки отличается. Копия не подтверждена.")


# Все номера в интерфейсе относятся к списку ДО сортировки по этапам.
TAGS = {"Forms": "ФОРМА", "Modules": "VBA", "Queries": "SQL"}
ORDER = {"Queries": 0, "Modules": 1, "Forms": 2}
PHASES = {"before": "Эталон", "write": "Запись", "verify": "Сверка"}


def reason(c):
    if c.kind not in TAGS:
        return "тип не поддерживается"
    if c.old is None or not c.name:
        return "новый файл или переименование"
    if c.new is None or not c.new.strip():
        return "удаление или пустой файл"
    if "\x00" in c.new or not c.old.strip():
        return "проверьте кодировку или пустой эталон"
    if c.kind == "Queries":
        if not sql_key(c.new):
            return "пустой SQL"
        # Изменения форматирования допустимы вместе с другими изменениями.
    else:
        if re.search(r"(?im)^\s*Attribute\s+", c.new):
            return "служебные атрибуты VBA не импортируются"
        if normalize(c.old) == normalize(c.new):
            return "только концевые пробелы VBA"
    return ""


def parse_selection(answer, count):
    answer = answer.strip()
    if not answer:
        return []
    if answer.upper() in ("ALL", "ВСЕ", "ВСЁ"):
        return list(range(count))
    ids = []
    for token in answer.split(","):
        token = token.strip()
        if not re.fullmatch(r"[0-9]{1,8}", token) or not 1 <= int(token) <= count:
            raise ValueError(f"Нужны номера от 1 до {count} через запятую либо ALL.")
        i = int(token) - 1
        if i not in ids:
            ids.append(i)
    return ids


def checked(changes):
    items = [changes] if isinstance(changes, Change) else list(changes)
    if not items:
        raise ValueError("Пустой пакет.")
    seen = set()
    for c in items:
        invalid = reason(c)
        if invalid:
            raise ValueError(f"{c.relative}: {invalid}")
        key = c.kind, c.name.casefold()
        if key in seen:
            raise ValueError(f"Повтор объекта: {c.relative}")
        seen.add(key)
    # Сохраняем заданный порядок внутри типа (важно для зависимых запросов).
    return sorted(items, key=lambda c: ORDER[c.kind])


def select_changes(changes):
    available = []
    for c in changes:
        why = reason(c)
        if why:
            print(f"Не включается в ALL: {c.relative} ({why})")
        else:
            available.append(c)
    if not available:
        print("Нет изменений для пакетного переноса. Access не запускался.")
        return []
    print("\nИзменённые объекты, доступные для тестовой копии:")
    for i, c in enumerate(available, 1):
        print(f"  {i:>2}. [{TAGS[c.kind]}] {c.relative}")
    while True:
        answer = input("Один номер, несколько через запятую или ALL (Enter = отмена): ")
        try:
            ids = parse_selection(answer, len(available))
            return checked([available[i] for i in ids]) if ids else None
        except ValueError as exc:
            print(exc)


def approve(source, output, changes):
    print(f"\nПакет: {len(changes)}. Порядок записи: запросы, модули, формы.")
    for i, c in enumerate(changes, 1):
        print(f"\n{i}/{len(changes)}  [{TAGS[c.kind]}] {c.name}")
        c.show()
    print(f"\nИсточник: {source}\nОдна новая копия в {output}")
    print("После записи: компиляция проекта VBA и проверка её сохранения при повторном открытии.")
    print("Определения SQL сохраняются без запуска запросов скриптом. "
          "Открытие базы может запустить VBA. Используйте только доверенную "
          "изолированную копию без доступа к рабочим данным.")
    return input("Подтвердите весь пакет словом ТЕСТ (Enter = отмена): ").strip() == "ТЕСТ"


# При записи DAO меняет окончания строк и может дописать точку с запятой.
# Не удаляем пробелы внутри литералов, дат и имён в скобках.
_SQL = re.compile(
    r'''"(?:""|[^"])*"|'(?:''|[^'])*'|\[(?:\]\]|[^\]])*\]|#[^#]*#'''
    r"|[\w$]+|<>|>=|<=|--|/\*|\*/|[^\s]", re.UNICODE
)


def sql_key(sql):
    parts = _SQL.findall(sql.replace("\r\n", "\n").replace("\r", "\n"))
    if parts and parts[-1] == ";":
        parts.pop()
    return tuple(parts)


def check_text(actual, expected, sql=False):
    key = sql_key if sql else normalize
    if key(actual) != key(expected):
        raise ValueError("Текст отличается от ожидаемого. Проверьте выгрузку и версию базы.")


def handle_query(app, c, phase):
    # Не использовать Execute, OpenQuery, OpenRecordset или пересоздание QueryDef.
    db = app.CurrentDb()
    q = db.QueryDefs.Item(c.name)
    if q.Name.casefold() != c.name.casefold():
        raise ValueError("DAO вернул другой запрос.")
    if q.Connect or int(q.Type) == 112:
        raise ValueError("Внешние pass-through запросы не поддерживаются.")
    if phase != "verify":
        check_text(q.SQL, c.old, sql=True)
    if phase == "write":
        q.SQL = c.new.replace("\r\n", "\n").replace("\n", "\r\n")
    if phase != "before":
        check_text(q.SQL, c.new, sql=True)


def handle_vba(app, change, phase):
    form = change.kind == "Forms"
    obj_type, name = (2 if form else 5), change.name
    if form:
        app.DoCmd.OpenForm(name, 1)  # acDesign
    else:
        app.DoCmd.OpenModule(name)
    save = False
    try:
        if form:
            obj = app.Forms.Item(name)
            if not obj.HasModule:
                raise ValueError("У формы нет модуля VBA.")
            module = obj.Module
        else:
            module = app.Modules.Item(name)
        if phase == "write":
            patch_module(module, change)
            save = True
        else:
            check_text(read_module(module), change.old if phase == "before" else change.new)
    finally:
        # В сессии сверки ничего не записываем. Не посылаем acSaveNo
        # отдельным объектам: завершаем весь проверочный экземпляр без записи.
        if phase != "verify":
            app.DoCmd.Close(obj_type, name, 1 if save else 2)


def run_phase(app, changes, phase, report):
    report["phase"] = phase
    errors = []
    for i, (change, status) in enumerate(zip(changes, report["objects"]), 1):
        title = f"{PHASES[phase]} {i}/{len(changes)}: {change.relative}"
        print(title, flush=True)
        try:
            if change.kind == "Queries":
                handle_query(app, change, phase)
            else:
                handle_vba(app, change, phase)
        except Exception as exc:
            status[phase] = "error"
            status["error_type"] = type(exc).__name__
            if phase == "verify":
                errors.append(f"{title}. {exc}")
                continue
            raise RuntimeError(f"{title}. {exc}") from exc
        status[phase] = "ok"
    if phase == "verify":
        n = len(changes) - len(errors)
        print(f"Сверка текстов: {n} из {len(changes)}.", flush=True)
        if errors:
            raise RuntimeError("\n".join(errors))


def compiled_state(app):
    # COM VARIANT_BOOL обычно преобразуется pywin32 в bool. Не принимать
    # None, строку "False" или произвольный COM-объект за подтверждение.
    value = app.IsCompiled
    if type(value) not in (bool, int) or value not in (-1, 0, 1):
        raise ValueError("Access не вернул логическое значение Application.IsCompiled.")
    return bool(value)


def run_compiler(app, info):
    # Команде Access нужен контекст открытого модуля. Это не запуск процедуры.
    modules = app.CurrentProject.AllModules
    name = modules.Item(0).Name if modules.Count else None
    if name:
        info["step"] = "open_module"
        app.DoCmd.OpenModule(name)
    # При отказе завершаем свой экземпляр Access без сохранения.
    info["step"] = "run_command"
    info["command_requested"] = True
    print("VBA: компиляция и сохранение всех модулей...\n"
          "Если Access покажет окно ошибки, запишите сообщение и нажмите ОК. "
          "Не правьте копию вручную.", flush=True)
    app.DoCmd.RunCommand(AC_COMPILE_AND_SAVE_ALL_MODULES)
    info["step"] = "after_command"
    info["after_command"] = compiled_state(app)
    print(f"VBA: сразу после команды IsCompiled = {info['after_command']}.", flush=True)
    if not info["after_command"]:
        raise ValueError("После команды компиляции Application.IsCompiled = False.")
    # Не закрываем модуль отдельно через acSaveNo. RunCommand(126) уже
    # запрашивает сохранение. Закрытие файла и проверка при новом открытии
    # выполняются в access_session без повторного вызова компилятора.


def check_project(app, report, log_path, *, reopened):
    info = report["vba"]
    report["phase"] = "verify_compile" if reopened else "compile"
    info.update(status="in_progress", step="reopen_state" if reopened else "initial_state")
    write_report(log_path, report)
    try:
        if reopened:
            info["after_reopen"] = compiled_state(app)
            print(f"VBA: после повторного открытия IsCompiled = {info['after_reopen']}.", flush=True)
            if not info["after_reopen"]:
                info.update(status="failed", step="reopen_state")
                print("VBA не подтверждено. Выполняю только диагностику текстов, "
                      "без перекомпиляции и выпуска копии.", flush=True)
            else:
                info.update(status="awaiting_text_check", step="reopened")
        else:
            info["before"] = compiled_state(app)
            if not info["before"]:
                run_compiler(app, info)
            else:
                print("VBA: проект уже скомпилирован. Повторная команда не нужна.")
            info["step"] = "saved_state"
            info["before_close"] = compiled_state(app)
            if not info["before_close"]:
                raise ValueError("Перед закрытием Application.IsCompiled = False.")
            info["status"] = "awaiting_reopen"
            print("VBA: перед закрытием IsCompiled = True.", flush=True)
    except (Exception, KeyboardInterrupt) as exc:
        info.update(status="interrupted" if isinstance(exc, KeyboardInterrupt) else "failed",
                    error_type=type(exc).__name__)
        # В журнал не копируем текст VBA, SQL или потенциально чувствительные
        # сообщения COM. Подробности доступны в консоли и окне Access.
        if isinstance(getattr(exc, "hresult", None), int):
            info["hresult"] = f"0x{exc.hresult & 0xffffffff:08X}"
        if isinstance(exc, KeyboardInterrupt):
            raise
        raise CompilationError(
            f"Компиляция VBA не подтверждена ({info['step']}): {exc}\n"
            "Готовая копия не создана. Сохраните сообщение Access и раздел vba отчёта."
        ) from exc
    write_report(log_path, report)


def check_after_readback(app, report, log_path):
    """Проверка текстов не должна сбросить состояние VBA."""
    report["phase"] = "post_verify_compile"
    info = report["vba"]
    info.update(step="after_verify", status="in_progress")
    try:
        info["after_verify"] = compiled_state(app)
        print(f"VBA: после сверки текстов IsCompiled = {info['after_verify']}.", flush=True)
        if info["after_reopen"] is not True:
            report["phase"] = "verify_compile"
            info["step"] = "reopen_state"
            raise ValueError("В новом экземпляре Access сразу после открытия "
                             "IsCompiled = False. Сверка текстов выполнена отдельно.")
        if not info["after_verify"]:
            raise ValueError("После сверки текстов Application.IsCompiled = False.")
    except Exception as exc:
        info.update(status="failed", error_type=type(exc).__name__)
        raise CompilationError(f"Компиляция VBA не подтверждена ({info['step']}): {exc}") from exc
    info.update(status="ok", step="verified")
    write_report(log_path, report)


def one_session(path, changes, dispatch, report, log_path, *, reopened):
    """Отдельный DispatchEx. SaveAll разрешён только на проверенной копии после записи."""
    report["phase"] = "reopen" if reopened else "open"
    write_report(log_path, report)
    app = dispatch("Access.Application")
    try:
        app.Visible = True
        app.OpenCurrentDatabase(str(path), True)
        if not Path(app.CurrentProject.FullName).samefile(path):
            raise RuntimeError("Открылась другая база. Остановка.")
        if reopened:
            check_project(app, report, log_path, reopened=True)
            run_phase(app, changes, "verify", report)
            check_after_readback(app, report, log_path)
            report["phase"] = "quit_verifier"
        else:
            run_phase(app, changes, "before", report)
            run_phase(app, changes, "write", report)
            check_project(app, report, log_path, reopened=False)
            if not Path(app.CurrentProject.FullName).samefile(path):
                raise RuntimeError("Перед сохранением изменилась открытая база.")
            report["phase"] = "quit_save_all"
            print("VBA: завершение первого экземпляра Access с сохранением...", flush=True)
        write_report(log_path, report)
        # Не вызывать CloseCurrentDatabase перед Quit: к моменту SaveAll
        # база должна быть открыта. Сверяющий экземпляр не сохраняет объекты.
        app.Quit(AC_QUIT_SAVE_NONE if reopened else AC_QUIT_SAVE_ALL)
    except BaseException:
        try:
            app.Quit(AC_QUIT_SAVE_NONE)
            if reopened:
                report["sessions"]["verify_closed"] = True
        except Exception as cleanup:
            report["quit_cleanup_error"] = type(cleanup).__name__
        raise
    report["sessions"]["verify_closed" if reopened else "save_all_completed"] = True


def wait_for_release(path):
    lock = path.with_suffix(".laccdb")
    for delay in (0.1, 0.2, 0.4, 0.8, 1.5, 2):
        if not lock.exists():
            return
        time.sleep(delay)
    if lock.exists():
        raise RuntimeError("Тестовая копия всё ещё занята Access. Не удаляйте файл блокировки.")


def access_session(path, changes, dispatch, report, log_path):
    for reopened in (False, True):
        if reopened:
            print("Открываю копию в новом экземпляре Access без повторной компиляции...", flush=True)
        one_session(path, changes, dispatch, report, log_path, reopened=reopened)
        gc.collect()
        report["phase"] = "release_verifier" if reopened else "release_writer"
        write_report(log_path, report)
        wait_for_release(path)


def write_report(path, data):
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def change_hash(change):
    value = sql_key(change.new) if change.kind == "Queries" else normalize(change.new)
    return sha256(json.dumps(value, ensure_ascii=False).encode("utf-8")).hexdigest()


def build(source, output, change, dispatch, *, snapshot=None, demo=False, expected_sha=None):
    """Принимает как один Change старой версии, так и набор Change."""
    changes = checked(change)
    if not source.is_file() or source.suffix.lower() != ".accdb":
        raise ValueError(f"Не найдена база: {source}")
    lock = source.with_suffix(".laccdb")
    if lock.exists():
        raise ValueError("Есть файл блокировки исходной базы. Закройте Access.")
    initial = digest(source)
    if expected_sha is not None and initial.hex() != expected_sha:
        raise ValueError("Контрольная сумма основы изменилась. Сборка отменена.")
    dest = output / datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    dest.mkdir(parents=True, exist_ok=False)
    staged = dest / "UNVERIFIED.accdb"
    final = dest / (source.stem + "_TEST.accdb")
    path = dest / "batch_report.json"
    report = {
        "build_version": BUILD_VERSION, "snapshot": snapshot, "source": source.name,
        "mode": "demo" if demo else "batch",
        "sha256_before": initial.hex(),
        "phase": "copy", "status": "in_progress",
        "sessions": {"save_all_completed": False, "verify_closed": False},
        "vba": {"status": "pending", "step": "pending", "command_requested": False,
                "before": None, "after_command": None, "before_close": None,
                "after_reopen": None, "after_verify": None},
        "objects": [{"file": c.relative, "name": c.name, "type": c.kind,
                     "new_sha256": change_hash(c),
                     "before": "pending", "write": "pending", "verify": "pending"}
                    for c in changes],
    }
    print(f"Папка теста: {dest}\nAccessManager | {BUILD_VERSION}")
    write_report(path, report)
    try:
        with source.open("rb") as src, staged.open("xb") as out:
            shutil.copyfileobj(src, out)
        if lock.exists() or digest(staged) != initial or digest(source) != initial:
            raise RuntimeError("Источник занят или изменился при копировании.")
        access_session(staged, changes, dispatch, report, path)
        gc.collect()
        report["phase"] = "source_check"
        report["sha256_after"] = digest(source).hex()
        if report["sha256_after"] != initial.hex() or lock.exists():
            raise RuntimeError("Источник занят или изменился за время теста.")
        if not all(report["sessions"].values()):
            raise RuntimeError("Не подтверждено завершение двух сеансов Access.")
        if (report["vba"]["status"] != "ok" or not all(
                report["vba"][k] is True for k in ("before_close", "after_reopen", "after_verify"))):
            raise CompilationError("Нет подтверждения сохранённой компиляции VBA.")
        if not all(o[p] == "ok" for o in report["objects"] for p in PHASES):
            raise RuntimeError("Не пройдены все проверки.")
        report["phase"] = "publish"
        report["result_sha256"] = digest(staged).hex()
        write_report(path, report)
        for delay in (0, .1, .25, .5, 1, 2):
            time.sleep(delay)
            try:
                if final.exists():
                    raise ValueError("Файл результата уже существует.")
                staged.rename(final)
                break
            except PermissionError:
                continue
        else:
            raise RuntimeError("Тестовая копия занята, сохранение не завершено.")
    except (Exception, KeyboardInterrupt) as exc:
        report.update(status="failed", error_type=type(exc).__name__)
        try:
            report["sha256_after"] = digest(source).hex()
            if report["sha256_after"] == initial.hex():
                print("Исходный SHA-256 совпал.")
            else:
                print("Внимание: контрольная сумма исходной базы изменилась.")
        except OSError:
            print("Не удалось проверить SHA-256 источника после остановки.")
        try:
            write_report(path, report)
        except OSError as err:
            print(f"Не удалось записать отчёт: {err}")
        print(f"Пакет не выпущен. Не используйте UNVERIFIED.accdb.\nОтчёт: {path}")
        raise
    report.update(status="ok", phase="finished", result=final.name)
    try:
        write_report(path, report)
    except OSError as exc:
        print(f"Проверка пройдена, но финальный статус журнала не записан: {exc}")
    print(f"Подтверждено: {len(changes)} из {len(changes)}. Исходный SHA-256 совпал.")
    print(f"Копия: {final}\nОтчёт: {path}")
    print("Компиляция VBA подтверждена. Работу форм и результаты запросов проверьте в копии.")
    return final


def main():
    snapshot = sys.argv[1] if len(sys.argv) > 1 else SNAPSHOT
    chosen = select_changes(compare(snapshot))
    if not chosen or not approve(DATABASE, OUTPUT, chosen):
        print("Копия не создавалась.")
        return
    if sys.platform != "win32":
        raise RuntimeError("Нужен локальный Python для Windows.")
    from win32com.client import DispatchEx
    build(DATABASE, OUTPUT, chosen, DispatchEx, snapshot=snapshot)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        sys.exit(f"Тест не завершён: {exc}")
