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
        app.DoCmd.Close(obj_type, name, 1 if save else 2)


def run_phase(app, changes, phase, report):
    report["phase"] = phase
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
            raise RuntimeError(f"{title}. {exc}") from exc
        status[phase] = "ok"


def access_session(path, changes, dispatch, report):
    app = dispatch("Access.Application")
    try:
        app.Visible = True
        for phases in (("before", "write"), ("verify",)):
            report["phase"] = "open" if len(phases) == 2 else "reopen"
            if len(phases) == 1:
                print("Повторное открытие копии и сверка всех объектов...")
            app.OpenCurrentDatabase(str(path), True)
            try:
                if not Path(app.CurrentProject.FullName).samefile(path):
                    raise RuntimeError("Открылась другая база. Остановка.")
                for phase in phases:
                    run_phase(app, changes, phase, report)
                report["phase"] = "close"
            finally:
                app.CloseCurrentDatabase()
    finally:
        app.Quit(2)


def write_report(path, data):
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def build(source, output, change, dispatch, *, snapshot=None):
    """Принимает как один Change старой версии, так и набор Change."""
    changes = checked(change)
    if not source.is_file() or source.suffix.lower() != ".accdb":
        raise ValueError(f"Не найдена база: {source}")
    lock = source.with_suffix(".laccdb")
    if lock.exists():
        raise ValueError("Есть файл блокировки исходной базы. Закройте Access.")
    initial = digest(source)
    dest = output / datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    dest.mkdir(parents=True, exist_ok=False)
    staged = dest / "UNVERIFIED.accdb"
    final = dest / (source.stem + "_TEST.accdb")
    path = dest / "batch_report.json"
    report = {
        "snapshot": snapshot, "source": source.name, "sha256_before": initial.hex(),
        "phase": "copy", "status": "in_progress",
        "objects": [{"file": c.relative, "name": c.name, "type": c.kind,
                     "before": "pending", "write": "pending", "verify": "pending"}
                    for c in changes],
    }
    print(f"Папка теста: {dest}")
    write_report(path, report)
    try:
        with source.open("rb") as src, staged.open("xb") as out:
            shutil.copyfileobj(src, out)
        if lock.exists() or digest(staged) != initial or digest(source) != initial:
            raise RuntimeError("Источник занят или изменился при копировании.")
        access_session(staged, changes, dispatch, report)
        gc.collect()
        report["phase"] = "source_check"
        report["sha256_after"] = digest(source).hex()
        if report["sha256_after"] != initial.hex() or lock.exists():
            raise RuntimeError("Источник занят или изменился за время теста.")
        if not all(o[p] == "ok" for o in report["objects"] for p in PHASES):
            raise RuntimeError("Не пройдены все проверки.")
        report["phase"] = "publish"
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
            write_report(path, report)
        except OSError as err:
            print(f"Не удалось записать отчёт: {err}")
        print("Пакет не выпущен. Не используйте UNVERIFIED.accdb.")
        raise
    report.update(status="ok", phase="finished", result=final.name)
    try:
        write_report(path, report)
    except OSError as exc:
        print(f"Проверка пройдена, но финальный статус журнала не записан: {exc}")
    print(f"Подтверждено: {len(changes)} из {len(changes)}. Исходный SHA-256 совпал.")
    print(f"Копия: {final}\nОтчёт: {path}")
    print("Текст проверен. Компиляцию VBA и работу запросов проверьте в тестовой копии.")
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
