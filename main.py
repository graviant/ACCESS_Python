"""AccessManager для ACCESS_Python. Запуск: Run main.py, без аргументов.

Положите рядом с config.py, export_access.py, check_access.py,
prepare_sources.py, compare_sources.py и build_test_copy.py.
Существующие выгрузки, исходники и базу программа не перезаписывает.
"""
from collections import Counter, deque
from datetime import datetime
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from contextlib import redirect_stdout
from io import StringIO
import json
import re
import shutil
import sys

import config

BASE = Path(config.BASE).resolve()


def folder(setting, default):
    path = Path(getattr(config, setting, None) or default)
    return (BASE / path).resolve()


EXPORTS = folder("EXPORTS", "exports")
SOURCE = BASE / "source"
BACKUPS = folder("BACKUPS", "backups")
LOGS = folder("LOGS", "logs")
TESTS = folder("TEST_COPIES", "test_copies")
JOURNAL = LOGS / "access_manager.jsonl"
STAMP = "%Y%m%d_%H%M%S_%f"
MENU = {
    "1": "Проверить подключение к Access",
    "2": "Создать резервную копию рабочей базы",
    "3": "Экспортировать объекты рабочей базы (не релиза)",
    "4": "Подготовить исходники VBA и SQL",
    "5": "Сравнить исходники с выгрузкой",
    "6": "Пакетное обновление + компиляция VBA в тестовой копии",
    "7": "Показать структуру базы по выгрузке",
    "8": "Просмотреть историю операций и изменений",
    "9": "Выбрать другую выгрузку",
    "10": "Принять проверенную версию для разработки",
    "T": "Пробный пакет Base_GSO: модуль + форма + SQL + компиляция VBA",
    "0": "Выход",
}


def project():
    from release_manager import Project
    return Project(BASE / "releases", EXPORTS, SOURCE, TESTS, BACKUPS)


def initial_snapshot():
    active = project().active()
    if active:
        return active["snapshot"]
    choices = snapshots()
    return choices[0] if choices else None


def load(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def choose_database(folder, explicit=None):
    if explicit is None:
        files = [f for f in folder.iterdir()
                 if f.is_file() and f.suffix.lower() == ".accdb"]
        if len(files) != 1:
            raise ValueError(f"В {folder} найдено баз: {len(files)}. Укажите DATABASE в config.py.")
        explicit = files[0]
    path = (BASE / Path(explicit)).resolve()
    if not path.is_file() or path.suffix.lower() != ".accdb":
        raise ValueError(f"Не найдена база .accdb: {path}")
    return path


def database(closed=True):
    path = choose_database(BASE / "database", getattr(config, "DATABASE", None))
    if closed and path.with_suffix(".laccdb").exists():
        raise ValueError("Найден файл блокировки .laccdb. Закройте базу и повторите попытку.")
    return path


def checksum(path):
    h = sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def backup():
    src = database()
    print(f"Источник: {src}\nРезервные копии: {BACKUPS}")
    target = BACKUPS / datetime.now().strftime(STAMP)
    target.mkdir(parents=True, exist_ok=False)
    stage = target / (src.name + ".part")
    final = target / src.name
    before = checksum(src)
    with src.open("rb") as inp, stage.open("xb") as out:
        shutil.copyfileobj(inp, out)
    if (src.with_suffix(".laccdb").exists() or before != checksum(stage)
            or before != checksum(src)):
        raise RuntimeError(f"База занята или изменилась. Не используйте файл {stage}.")
    if final.exists():
        raise FileExistsError(final)
    stage.rename(final)
    print(f"Копия проверена: {final}\nSHA-256: {before}")
    return f"{final} | SHA-256 {before}"


def snapshots():
    result = []
    for path in EXPORTS.glob("*/manifest.json"):
        if not re.fullmatch(r"[0-9]{8}_[0-9]{6}_[0-9]{6}", path.parent.name):
            continue
        try:
            data = load(path)
            if (isinstance(data, dict) and data.get("finished") is True
                    and not data.get("errors") and isinstance(data.get("objects"), list)):
                result.append(path.parent.name)
        except (ValueError, OSError):
            continue
    return sorted(result, reverse=True)


def pick(options, prompt):
    for n, label in enumerate(options, 1):
        print(f"  {n}. {label}")
    while True:
        s = input(prompt + " (Enter = отмена): ").strip()
        if not s:
            return None
        if s.isdecimal() and len(s) < 9 and 1 <= int(s) <= len(options):
            return int(s) - 1
        print("Введите номер из списка.")


def select_snapshot():
    items = snapshots()
    if not items:
        raise ValueError("Нет успешных выгрузок. Выполните пункт 3.")
    labels = []
    for s in items:
        version = load(EXPORTS / s / "manifest.json").get("release")
        kind = "релиз " + version if version else "рабочая база"
        labels.append(f"{s}   [{kind}]" + (" [есть source]" if (SOURCE / s).is_dir() else " [только экспорт]"))
    i = pick(labels, "Номер выгрузки")
    return items[i] if i is not None else None


def dispatch():
    if sys.platform != "win32":
        raise RuntimeError("Для работы с Access нужен локальный Python в Windows.")
    from win32com.client import DispatchEx
    return DispatchEx


def export_db():
    from export_access import run
    src = database()
    print(f"Для экспорта будет открыта временная копия: {src}")
    print("При открытии возможен автозапуск VBA и обращение к связанным данным.")
    if input("База доверенная и изолирована? [да/нет]: ").strip().lower() not in ("да", "yes"):
        return None
    path = EXPORTS / datetime.now().strftime(STAMP)
    if run(src, path, dispatch()) or path.name not in snapshots():
        raise RuntimeError(f"Экспорт не подтверждён. Проверьте {path / 'manifest.json'}")
    print("Новая выгрузка выбрана. Для получения файлов VBA и SQL выполните пункт 4.")
    return path.name


def prepare_files(snap):
    from prepare_sources import prepare
    dest = SOURCE / snap
    if dest.exists():
        print(f"Уже подготовлено: {dest}. Ничего не перезаписано. Для сравнения выберите 5.")
        return "Папка source уже есть, без перезаписи"
    SOURCE.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".prepare_", dir=SOURCE) as tmp:
        stage = Path(tmp) / "source"
        with redirect_stdout(StringIO()) as log:
            prepare(EXPORTS / snap, stage)
        if dest.exists():
            raise FileExistsError(dest)
        stage.rename(dest)
        print(log.getvalue().replace(str(stage), str(dest)).strip())
    return str(dest)


def differences(snap):
    from compare_sources import compare
    if not (SOURCE / snap).is_dir():
        raise ValueError("Для выбранной выгрузки нет исходников. Выберите 4 или смените выгрузку через 9.")
    if EXPORTS == (BASE / "exports").resolve():
        return compare(snap, BASE)
    # Для нестандартного config.EXPORTS сохраняем те же правила сравнения.
    from compare_sources import Change, inventory, text_of, TYPES
    from prepare_sources import prepare
    names = {}
    for obj in load(EXPORTS / snap / "manifest.json")["objects"]:
        kind = obj["type"]
        if kind in TYPES:
            suffix = ".sql" if kind == "Queries" else ".txt"
            f = next(f for f in obj["files"] if f.endswith(suffix))
            names[kind + "/" + Path(f).stem.removeprefix("obj_") + TYPES[kind]] = obj["name"]
    with TemporaryDirectory() as tmp:
        path = Path(tmp) / "baseline"
        with redirect_stdout(StringIO()):
            prepare(EXPORTS / snap, path)
        a, b = inventory(path), inventory(SOURCE / snap)
        if not a:
            raise ValueError("Эталонная выгрузка пуста.")
        print(f"Файлов в эталоне: {len(a)}. В source: {len(b)}.")
        changes = []
        for key in sorted(a.keys() | b.keys()):
            old, new = text_of(a.get(key)), text_of(b.get(key))
            if old != new:
                changes.append(Change(key, names.get(key, ""), old, new))
        return changes


def compare_files(snap):
    changes = differences(snap)
    if not changes:
        print("OK: исходники совпадают с выгрузкой.")
        return "Различий нет"
    for change in changes:
        change.show()
    return "; ".join(("добавлен " if c.old is None else "отсутствует " if c.new is None
                      else "изменён ") + c.relative for c in changes)


def demo_changes(snap):
    """Три демонстрационные правки в памяти, независимо от source."""
    from compare_sources import Change, text_of
    from prepare_sources import prepare
    from build_test_copy import checked
    print("Демо из исходной выгрузки. Ваша папка source не читается и не изменяется.")
    with TemporaryDirectory(prefix="access_demo_") as tmp:
        base = Path(tmp) / "baseline"
        with redirect_stdout(StringIO()):
            prepare(EXPORTS / snap, base)
        result = []
        def add(rel, anchor, replacement):
            path = base / rel
            body = text_of(path)
            if body.count(anchor) != 1 or "GSO_BATCH" in body:
                raise ValueError(f"Демо не подходит для версии {rel}. Используйте пункт 6.")
            result.append(Change(rel, path.stem, body, body.replace(anchor, replacement, 1)))

        add("Modules/modPartiesOps.bas", "Option Explicit",
            "Option Explicit\n' GSO_BATCH")
        add("Forms/F3_Write_off.cls", "    Me!txtDate = Date\nEnd Sub",
            '    Me!txtDate = Date\n    Me!cmdOK.Enabled = False\n'
            '    Me!Auto_Header0.Caption = "ТЕСТ ПАКЕТ"\nEnd Sub')
        add("Queries/F0_1_GSO_Char.sql", "ORDER BY [Аттестованная характеристика];",
            "ORDER BY [Аттестованная характеристика] DESC;")
        return checked(result)


def test_copy(snap, demo=False):
    import build_test_copy as batch
    if getattr(batch, "BUILD_VERSION", None) != "VBA 1.3":
        raise RuntimeError("Обновите build_test_copy.py вместе с main.py и перезапустите меню.")
    chosen = demo_changes(snap) if demo else batch.select_changes(differences(snap))
    if chosen is None:
        return None
    if not chosen:
        return "Нет подходящих изменений"
    src, source_hash = project().origin(snap, database)
    if not batch.approve(src, TESTS, chosen):
        return None
    if project().origin(snap, database) != (src, source_hash):
        raise ValueError("Изменилась основа сборки. Проверьте выгрузку.")
    result = batch.build(src, TESTS, chosen, dispatch(), snapshot=snap, demo=demo,
                         expected_sha=source_hash)
    listing = ", ".join(c.relative for c in chosen)
    return f"VBA: компиляция подтверждена | {len(chosen)}: {listing} -> {result}"


def schema(snap):
    data = load(EXPORTS / snap / "schema.json")
    report = load(EXPORTS / snap / "manifest.json")
    tables, links = data["tables"], data["relations"]
    counts = Counter(obj["type"] for obj in report["objects"])
    summary = (f"Таблиц: {len(tables)}. Связей: {len(links)}. "
               f"Полей: {sum(len(t['fields']) for t in tables)}. "
               f"Индексов: {sum(len(t['indexes']) for t in tables)}.")
    print(f"Структура на момент выгрузки {snap}, не текущие записи базы.\n{summary}")
    print(f"Форм: {counts['Forms']}. Модулей: {counts['Modules']}. Запросов: {counts['Queries']}. "
          f"Отчётов: {counts['Reports']}. Макросов: {counts['Macros']}.")
    for t in tables:
        keys = [f for index in t["indexes"] if index.get("primary") for f in index["fields"]]
        note = "связанная" if t.get("linked") else "ключ: " + (", ".join(keys) or "нет")
        print(f"  {t['name']} ({note})")
        print("    " + ", ".join(f["name"] for f in t["fields"]))
    if links:
        print("Связи:")
        for r in links:
            pairs = ", ".join(f"{a} -> {b}" for a, b in r["fields"])
            print(f"  {r['table']} -> {r['foreign_table']}: {pairs}")
    return summary


def record(action, snap, status, detail):
    # Только метаданные, без текста VBA, SQL и содержимого таблиц.
    try:
        LOGS.mkdir(parents=True, exist_ok=True)
        event = dict(time=datetime.now().isoformat(timespec="seconds"), action=MENU[action],
                     snapshot=snap, status=status, detail=detail)
        with JOURNAL.open("a", encoding="utf-8") as file:
            file.write(json.dumps(event, ensure_ascii=False) + "\n")
    except OSError as exc:
        print(f"Не удалось дополнить журнал: {exc}")


def history():
    print(f"Журнал меню: {JOURNAL}")
    if not JOURNAL.exists():
        print("Пока нет записей. Запуски старых скриптов в журнал не попадали.")
        return
    with JOURNAL.open(encoding="utf-8") as file:
        recent = deque(file, maxlen=20)
    for line in recent:
        try:
            e = json.loads(line)
            print(f"{e['time']} | {e['status']} | {e['action']} | {e['snapshot'] or '-'}")
            print("  " + e["detail"])
        except (ValueError, KeyError, TypeError):
            print("  Пропущена повреждённая строка журнала.")


def main():
    try:
        snap = initial_snapshot()
    except Exception as exc:
        print(f"Не удалось выбрать основу разработки: {exc}")
        print("Проверьте файлы обновления 1.3, releases и exports. Автоподмена базы запрещена.")
        return 1
    previous = False
    while True:
        if previous:
            key = input("\nEnter = вернуться в меню, 0 = выйти: ").strip()
            if key == "0":
                print("Работа завершена.")
                return 0
        previous = False
        print("\n" + "=" * 56 + "\n  AccessManager VBA 1.3  |  ACCESS_Python\n" + "=" * 56)
        try:
            print("Рабочая база (2, 3):", database(closed=False))
        except (OSError, ValueError) as exc:
            print(f"База недоступна: {exc}")
        print("Выгрузка:", snap or "не выбрана")
        if snap:
            try:
                version = load(EXPORTS / snap / "manifest.json").get("release")
                print("Основа для 6 и T:", f"релиз {version}" if version else "рабочая база")
            except (OSError, ValueError):
                print("Снимок недоступен.")
            print("Исходники:", SOURCE / snap if (SOURCE / snap).is_dir() else "ещё не подготовлены")
        print()
        for code, title in MENU.items():
            print(f"  {code}. {title}")
        action = input("\nВведите номер или T и нажмите Enter: ").strip().upper()
        if action in ("Т", "Е"):
            action = "T"  # русская Т или клавиша T в русской раскладке
        if action == "0":
            print("Работа завершена.")
            return 0
        if not action:
            continue
        if action not in MENU:
            print("Выберите пункт от 0 до 10 или T.")
            continue
        previous = True
        print(f"\n{MENU[action]}")
        try:
            if action == "8":
                history()
                continue
            if action in ("4", "5", "6", "7", "10", "T") and (not snap or snap not in snapshots()):
                raise ValueError("Выберите завершённую выгрузку через 9 или создайте её через 3.")
            if action == "1":
                import check_access
                if check_access.main():
                    raise RuntimeError("Проверка не пройдена. См. подробности выше.")
                detail = "Проверка подключения пройдена"
            elif action == "2":
                detail = backup()
            elif action in ("3", "9"):
                detail = export_db() if action == "3" else select_snapshot()
                if detail:
                    snap = detail
            elif action == "10":
                from release_manager import accept
                result = accept(project(), snap, database, differences, pick, dispatch)
                detail = None
                if result:
                    snap, detail = result
            elif action == "T":
                detail = test_copy(snap, demo=True)
            else:
                detail = {"4": prepare_files, "5": compare_files,
                          "6": test_copy, "7": schema}[action](snap)
            if detail is None:
                print("Отменено.")
            record(action, snap if action not in ("1", "2") else None,
                   "Отмена" if detail is None else "OK", detail or "Отмена пользователем")
        except Exception as exc:
            print(f"Операция не завершена: {exc}")
            if action in ("6", "T"):
                print("Не используйте незавершённые копии UNVERIFIED.accdb.")
            record(action, snap, "Ошибка", type(exc).__name__)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (EOFError, KeyboardInterrupt):
        print("\nРабота остановлена.")
