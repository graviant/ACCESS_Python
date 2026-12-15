"""Пункт 10, исправление 1.3.1 для AccessManager 1.3. Рабочая база не заменяется."""
from contextlib import redirect_stdout
from dataclasses import dataclass
from datetime import datetime
from difflib import SequenceMatcher
from hashlib import sha256
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
import gc
import json
import re
import shutil

import build_test_copy as batch
from compare_sources import inventory, text_of
from prepare_sources import prepare
from export_access import export, save_json

STAMP = "%Y%m%d_%H%M%S_%f"
PATTERN = r"[0-9]{8}_[0-9]{6}_[0-9]{6}"
VERSION = r"(?:0|[1-9][0-9]{0,3})(?:\.(?:0|[1-9][0-9]{0,3})){1,2}"
DB = "Base_GSO.accdb"
TEST = "Base_GSO_TEST.accdb"


def require(condition, message):
    if not condition:
        raise ValueError(message)


def read(path):
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    require(isinstance(data, dict), f"Неверный формат: {path}")
    return data


def closed_hash(path):
    require(path.is_file() and path.resolve() == path and path.stat().st_size,
            f"Нет обычного непустого файла: {path}")
    require(not path.with_suffix(".laccdb").exists(), f"Закройте Access: {path}")
    return batch.digest(path).hex()


def tree_hash(root):
    items = []
    for path in sorted(root.rglob("*")):
        if path.is_file():
            require(path.resolve() == path, f"Недопустимая ссылка: {path}")
            items.append((path.relative_to(root).as_posix(), batch.digest(path).hex()))
    return sha256(json.dumps(items, ensure_ascii=False).encode("utf-8")).hexdigest()


def version_key(value):
    require(isinstance(value, str) and re.fullmatch(VERSION, value),
            "Укажите версию цифрами, например 1.1 или 1.1.1, без буквы v.")
    return tuple(map(int, value.split("."))) + (0,) * (2 - value.count("."))


@dataclass(frozen=True)
class Project:
    releases: Path
    exports: Path
    source: Path
    tests: Path
    backups: Path

    def folder(self, version):
        version_key(version)
        return self.releases / ("Base_GSO_v" + version)

    def active(self):
        pointer = self.releases / "active.json"
        if not pointer.exists():
            require(not any(self.releases.glob("Base_GSO_v*/release.json")),
                    "Есть релизы, но нет active.json. Восстановите указатель из копии проекта.")
            return None
        info = read(pointer)
        snap = info["snapshot"]
        require(re.fullmatch(PATTERN, snap), "Некорректный снимок active.json.")
        folder = self.folder(info["version"])
        require(batch.digest(folder / "release.json").hex() == info["metadata_sha256"],
                "Не совпадает контрольная сумма release.json.")
        meta = read(folder / "release.json")
        require(meta["snapshot"] == snap and meta["version"] == info["version"]
                and read(self.exports / snap / "manifest.json").get("release") == info["version"],
                "Повреждена привязка принятой версии. Не переключаюсь на рабочую базу.")
        return info

    def origin(self, snap, database):
        """Источник для 6, T и 10 определяется снимком, не текущим именем базы."""
        require(re.fullmatch(PATTERN, snap), "Недопустимое имя снимка.")
        manifest = read(self.exports / snap / "manifest.json")
        active = self.active()
        if "release" not in manifest:
            for file in self.releases.glob("Base_GSO_v*/release.json"):
                require(read(file)["snapshot"] != snap, "У снимка потеряна ссылка на релиз.")
            path = database()
            digest = closed_hash(path)
        else:
            version = manifest["release"]
            folder = self.folder(version)
            meta = read(folder / "release.json")
            require(active and meta["snapshot"] == snap and meta["version"] == version
                    and meta["export_sha256"] == tree_hash(self.exports / snap),
                    "Не совпадает выгрузка релиза. Восстановите эталон из копии проекта.")
            path = folder / DB
            digest = closed_hash(path)
            require(digest == meta["database_sha256"],
                    "База релиза изменилась. Не открывайте сам релиз в Access. Восстановите его копию.")
        require(path.name.casefold() == DB.casefold(), "Поддерживается только Base_GSO.accdb.")
        return path, digest


def eligible(report, snap, changes):
    """Проверка обеих версий отчёта. 1.2 не сохраняла SHA-256 результата и признак T."""
    require("build_version" in report, "Старый отчёт без версии сборщика.")
    old = report["build_version"] == "VBA 1.2"
    require(old or report["build_version"] == "VBA 1.3", "Неизвестная версия отчёта.")
    require(report.get("mode", "batch" if old else "") == "batch", "Пробный пакет T.")
    require(report["snapshot"] == snap and report["status"] == "ok"
            and report["phase"] == "finished" and report["result"] == TEST
            and report["source"] == DB, "Нет готового результата для этого снимка.")
    require(report["sha256_before"] == report["sha256_after"]
            and re.fullmatch("[0-9a-f]{64}", report["sha256_before"]),
            "Не подтверждён SHA-256 основы.")
    require(all(report["sessions"][k] is True for k in ("save_all_completed", "verify_closed")),
            "Не завершены оба сеанса.")
    vba = report["vba"]
    require(vba["status"] == "ok" and vba["step"] == "verified"
            and all(vba[k] is True for k in ("before_close", "after_reopen", "after_verify"))
            and ((vba["command_requested"] is True and vba["after_command"] is True)
                 or (vba["command_requested"] is False and vba["before"] is True)),
            "Нет подтверждения компиляции VBA.")
    expected = {c.relative: c for c in changes}
    require(len(report["objects"]) == len(expected) > 0, "Не совпадает число изменённых объектов.")
    for obj in report["objects"]:
        c = expected.pop(obj["file"], None)
        require(c and (c.kind, c.name) == (obj["type"], obj["name"])
                and all(obj[p] == "ok" for p in batch.PHASES),
                "Пакет отличается от source или не прошёл проверку.")
        if not old:
            require(obj["new_sha256"] == batch.change_hash(c), "Текст source изменился после сборки.")
    if not old:
        require(re.fullmatch("[0-9a-f]{64}", report["result_sha256"]), "Нет SHA-256 результата.")


@dataclass(frozen=True)
class Candidate:
    path: Path
    checksum: str
    report_hash: str
    report: dict


def candidates(project, snap, changes, parent_hash):
    result = []
    for file in sorted(project.tests.glob("*/batch_report.json"), reverse=True):
        folder = file.parent
        if not re.fullmatch(PATTERN, folder.name):
            continue
        try:
            report_hash = batch.digest(file).hex()
            report = read(file)
            if report.get("snapshot") != snap or report.get("status") != "ok":
                continue
            eligible(report, snap, changes)
            require(file.resolve() == file and not (folder / "UNVERIFIED.accdb").exists(),
                    "Есть незавершённая копия или ссылка.")
            require(parent_hash == report["sha256_before"],
                    "Основа изменилась после сборки. Нужен новый тест через 6.")
            path = folder / TEST
            result.append(Candidate(path, closed_hash(path), report_hash, report))
        except (ValueError, KeyError, OSError, TypeError, AttributeError) as exc:
            print(f"Пропуск {folder.name}: {exc}")
    return result


def schema_key(schema):
    require(schema["tables"] and all(t["linked"] is False for t in schema["tables"]),
            "Нужна изолированная база без связанных таблиц.")
    tables = [dict(t, indexes=sorted(t["indexes"], key=lambda i: i["name"]))
              for t in schema["tables"]]
    return (sorted(tables, key=lambda t: t["name"]),
            sorted(schema["relations"], key=lambda r: r["name"]))


def table_hashes(db, schema):
    """Сравнивать мультимножества строк, в том числе дубликаты. Данные не журналировать."""
    result = {}
    for table in schema_key(schema)[0]:
        name = table["name"]
        require("]" not in name and all(f["dao_type"] in (1, 2, 3, 4, 5, 6, 7, 8, 10, 12)
                                        for f in table["fields"]),
                f"Неподдерживаемое поле или имя таблицы: {name}")
        rows = []
        rs = db.OpenRecordset("SELECT * FROM [" + name + "]", 4)  # dbOpenSnapshot
        try:
            fields = [rs.Fields.Item(i) for i in range(rs.Fields.Count)]
            require([f.Name for f in fields] == [f["name"] for f in table["fields"]],
                    f"Изменён состав полей: {name}")
            while not rs.EOF:
                values = [f.Value for f in fields]
                payload = json.dumps(values, default=str, ensure_ascii=False, allow_nan=False)
                rows.append(sha256(payload.encode("utf-8")).digest())
                rs.MoveNext()
        finally:
            rs.Close()
        result[name] = (len(rows), sha256(b"".join(sorted(rows))).digest())
    return result


def inspect_copy(path, raw, dispatch, *, compiled):
    """Путь только к временной копии в test_copies, не к файлу релиза."""
    raw.mkdir()
    info = dict(objects=[], skipped_queries=[], errors=[], warnings=[], finished=False)
    app = dispatch("Access.Application")
    try:
        app.Visible = True
        app.OpenCurrentDatabase(str(path), True)
        require(Path(app.CurrentProject.FullName).samefile(path), "Access открыл другой файл.")
        if compiled:
            require(batch.compiled_state(app), "В копии не подтверждено IsCompiled. Повторите 6.")
        export(app, raw, info)
        require(not info["errors"] and info["objects"], "Не удалось выгрузить все объекты.")
        rows = table_hashes(app.CurrentDb(), read(raw / "schema.json"))
        if compiled:
            require(batch.compiled_state(app), "После экспорта IsCompiled не подтверждено.")
    finally:
        app.Quit(2)
        app = None
        gc.collect()
    batch.wait_for_release(path)
    info["finished"] = True
    save_json(raw / "manifest.json", info)
    return rows


def same_az_join(key, actual, expected):
    """Только два известных сравнения полей одного LEFT JOIN, без общего упрощения SQL."""
    if key != "Queries/F1_2_AH_AZ.sql":
        return False
    marker = batch.sql_key("LEFT JOIN [6_Аттестованные значения] AS v ON")
    order = batch.sql_key("ORDER BY b.ИзмПоказатель, b.cID")

    def parts(sql):
        tokens = batch.sql_key(sql)
        positions = [i + len(marker) for i in range(len(tokens))
                     if tokens[i:i+len(marker)] == marker]
        if len(positions) != 1 or tokens[-len(order):] != order:
            return None
        start = positions[0]
        return tokens[:start], tokens[start:-len(order)]

    a, b = parts(actual), parts(expected)
    if a is None or b is None or a[0] != b[0]:
        return False
    allowed = set()
    for field in ("[id_аттест_хар]", "id_аттест_хар"):
        char = f"b.cID = v.{field}"
        party = "b.pID = v.[id_партии СО]"
        for first, second in ((char, party), (party, char)):
            for clause in (f"({first}) AND ({second})", f"{first} AND {second}"):
                allowed.add(batch.sql_key(clause))
                allowed.add(batch.sql_key(f"({clause})"))
    return a[1] in allowed and b[1] in allowed


def sql_diagnostic(expected, actual):
    """Печатать только короткие фрагменты в консоли, без литералов и сохранения SQL в журнале."""
    def context(seq, start, end):
        def show(token):
            if token.startswith(("'", '"', "#")) or token[:1].isdigit():
                return "<значение>"
            return token[:64].replace("\n", " ")
        return " ".join(show(t) for t in seq[max(0, start-5):min(end, start+10)+5])[:260]

    left, right = batch.sql_key(expected), batch.sql_key(actual)
    print(f"  Элементов SQL: ожидалось {len(left)}, получено {len(right)}.")
    count = 0
    for op, i, j, k, end in SequenceMatcher(None, left, right, autojunk=False).get_opcodes():
        if op == "equal":
            continue
        print(f"  Ожидалось (позиция {i+1}): {context(left, i, j)}")
        print(f"  Из Access (позиция {k+1}): {context(right, k, end)}")
        count += 1
        if count == 3:
            break


def verify_export(raw, old, expected, dest, *, stage="основа", changed=(), equivalent=None):
    def objects(path):
        info = read(path / "manifest.json")
        require(info["finished"] is True and not info["errors"], "Неполный экспорт.")
        return sorted((o["type"], o["name"]) for o in info["objects"])
    require(objects(raw) == objects(old), "Отличается состав объектов Access.")
    require(schema_key(read(raw / "schema.json")) == schema_key(read(old / "schema.json")),
            "Изменилась структура таблиц или связей.")
    with redirect_stdout(StringIO()):
        prepare(raw, dest)
    a, b = inventory(dest), inventory(expected)
    require(a and a.keys() == b.keys(), "Состав VBA и SQL отличается от ожидаемого.")
    failures = []
    for key in sorted(a):
        actual, wanted = text_of(a[key]), text_of(b[key])
        try:
            batch.check_text(actual, wanted, sql=key.endswith(".sql"))
        except ValueError:
            if key not in changed and same_az_join(key, actual, wanted):
                print(f"Подтверждено: {key} ({stage}). Отличается только запись двух условий LEFT JOIN.")
                if equivalent is not None:
                    equivalent.append(dict(stage=stage, file=key, rule="AZ_LEFT_JOIN_two_equalities"))
                continue
            failures.append(key)
            print(f"Расхождение: {key} ({stage}, {'в пакете' if key in changed else 'вне пакета'}).")
            if key.endswith(".sql"):
                sql_diagnostic(wanted, actual)
    if failures:
        raise ValueError("Не совпадает " + ", ".join(failures)
                         + ". Релиз не принят. Сохраните строки расхождений из консоли.")
    return len(a)


def copy_checked(src, target, expected):
    with src.open("rb") as inp, target.open("xb") as out:
        shutil.copyfileobj(inp, out)
    require(batch.digest(target).hex() == expected, f"Не совпадает SHA-256: {target}")


def publish(project, version, snap, staged, pointer, initial):
    """До смены active.json откатить только собственные новые каталоги."""
    targets = [project.backups / snap, project.source / snap,
               project.exports / snap, project.folder(version)]
    moved = []
    try:
        for src, dst in zip(staged, targets):
            require(not dst.exists(), f"Уже существует: {dst}")
            src.rename(dst)
            moved.append((src, dst))
        active_file = project.releases / "active.json"
        require((read(active_file) if active_file.exists() else None) == initial,
                "Другая операция сменила активную версию.")
        pointer.replace(active_file)
    except BaseException:
        if not pointer.exists():
            raise
        for src, dst in reversed(moved):
            try:
                dst.rename(src)
            except OSError:
                print(f"Не удалось убрать незавершённый каталог: {dst}. Проверьте вручную.")
        raise


def accept(project, snap, database, differences, pick, get_dispatch):
    print("Проверка релиза 1.3.1")
    require(batch.BUILD_VERSION == "VBA 1.3", "Обновите build_test_copy.py до 1.3.")
    active = project.active()
    require(not active or active["snapshot"] == snap,
            "Для принятия нужен активный снимок. Перезапустите меню.")
    parent, parent_hash = project.origin(snap, database)
    old, work = project.exports / snap, project.source / snap
    original = tree_hash(old), tree_hash(work)
    changes = differences(snap)
    require(changes, "Исходники уже совпадают с эталоном. Принимать нечего.")
    changes = batch.checked(changes)
    changed = {c.relative for c in changes}
    equivalent = []
    require(not any("GSO_BATCH" in c.new or "ТЕСТ ПАКЕТ" in c.new for c in changes),
            "Изменения демонстрационного пакета T принимать нельзя.")
    schema_key(read(old / "schema.json"))
    options = candidates(project, snap, changes, parent_hash)
    require(options, "Нет подходящей сборки. Проверьте снимок, закройте Access и при необходимости "
                     "соберите через 6 все изменения source вместе, затем проверьте формы.")
    print("Основа:", parent)
    print("Пакет:", ", ".join(c.relative for c in changes))
    idx = pick([f"{x.path.parent.name} | {x.report['build_version']} | объектов: {len(changes)}"
                for x in options], "Номер проверенной сборки")
    if idx is None:
        return None
    chosen = options[idx]
    print("Выбрано:", chosen.path)
    if "result_sha256" not in chosen.report:
        print("В отчёте 1.2 нет SHA-256 результата. Проверю файл заново.")
    elif chosen.report["result_sha256"] != chosen.checksum:
        print("Внимание: SHA-256 файла после сборки изменился. Проверьте, что выбрана нужная копия.")
        print("Если файл редактировали вручную или причина неизвестна, отмените и повторите 6.")
        if input("Файл только открывали для проверки? Введите ДА (Enter = отмена): ").strip().upper() != "ДА":
            return None
    if active:
        print("Принятая версия:", active["version"])
    version = input("Новая версия, например 1.1 (Enter = отмена): ").strip()
    if not version:
        return None
    final = project.folder(version)
    require(not active or version_key(version) > version_key(active["version"]),
            "Укажите версию выше принятой.")
    require(not final.exists(), f"Каталог уже существует: {final}. Перезапись запрещена.")
    note = input("Описание доработки (Enter = отмена): ").strip()
    if not note:
        return None
    print(f"Версия {version}: {note}\nНазначение: {final}")
    print("Будут созданы резервная копия, релиз и новая пара exports/source.")
    print("Файл в database не заменяется. Access откроет только временные копии в test_copies.")
    print("Открытие может запустить VBA. Подтверждайте только для изолированной базы,")
    print("если лично проверили формы и не меняли данные или макеты вручную.")
    if input("Введите ПРИНЯТЬ (Enter = отмена): ").strip().upper() != "ПРИНЯТЬ":
        return None
    dispatch = get_dispatch()
    stamp = datetime.now().strftime(STAMP)
    report = chosen.path.parent / "batch_report.json"

    def stable():
        require(project.active() == active and project.origin(snap, database) == (parent, parent_hash)
                and closed_hash(chosen.path) == chosen.checksum
                and batch.digest(report).hex() == chosen.report_hash
                and (tree_hash(old), tree_hash(work)) == original,
                "При проверке изменился источник, отчёт, сборка или исходники. Принятие остановлено.")

    for folder in (project.releases, project.backups, project.source, project.exports):
        folder.mkdir(parents=True, exist_ok=True)
    lock = project.releases / ".accept.lock"
    require(not lock.exists(), f"Уже запущено принятие либо осталась блокировка: {lock}")
    lock.mkdir()
    try:
        stable()
        with (TemporaryDirectory(dir=project.tests, prefix="_am_") as scratch,
              TemporaryDirectory(dir=project.releases, prefix="_am_") as rel,
              TemporaryDirectory(dir=project.backups, prefix="_am_") as prev,
              TemporaryDirectory(dir=project.exports, prefix="_am_") as raw,
              TemporaryDirectory(dir=project.source, prefix="_am_") as src):
            temp = Path(scratch)
            release, backup = Path(rel) / "release", Path(prev) / "backup"
            new, dest = Path(raw) / "export", Path(src) / "source"
            release.mkdir()
            backup.mkdir()
            copy_checked(parent, backup / DB, parent_hash)
            copy_checked(chosen.path, release / DB, chosen.checksum)
            copy_checked(report, release / report.name, chosen.report_hash)
            print("Проверяю структуру и локальные данные основы на отдельной копии...")
            copy_checked(backup / DB, temp / "A.accdb", parent_hash)
            before = inspect_copy(temp / "A.accdb", temp / "before", dispatch, compiled=False)
            with redirect_stdout(StringIO()):
                prepare(old, temp / "expected")
            verify_export(temp / "before", old, temp / "expected", temp / "base",
                          changed=changed, equivalent=equivalent)
            print("Проверяю компиляцию, таблицы и все исходники выбранной версии...")
            copy_checked(release / DB, temp / "B.accdb", chosen.checksum)
            after = inspect_copy(temp / "B.accdb", new, dispatch, compiled=True)
            require(before == after, "Записи таблиц отличаются от основы. Не принимаю тестовые данные. "
                    "Соберите чистую копию через 6 и проверьте без изменения данных.")
            print(f"Компиляция подтверждена. Данные совпали, таблиц: {len(after)}.")
            count = verify_export(new, old, work, dest, stage="тестовая копия",
                                  changed=changed, equivalent=equivalent)
            info = read(new / "manifest.json")
            info["release"] = version
            save_json(new / "manifest.json", info)
            with redirect_stdout(StringIO()):
                prepare(new, temp / "check")
            require(tree_hash(dest) == tree_hash(temp / "check"),
                    "Повторная подготовка исходников не совпала.")
            print(f"Таблиц сверено: {len(after)}. Файлов VBA/SQL: {count}. Новый эталон: 0 различий.")
            meta = dict(version=version, description=note, snapshot=stamp, parent_snapshot=snap,
                        validator="1.3.1", equivalent_sql=equivalent,
                        parent_version=active["version"] if active else None,
                        accepted_at=datetime.now().isoformat(timespec="seconds"),
                        batch=chosen.path.parent.name, database_sha256=chosen.checksum,
                        built_sha256=chosen.report.get("result_sha256"),
                        parent_sha256=parent_hash, report_sha256=chosen.report_hash,
                        export_sha256=tree_hash(new), source_sha256=tree_hash(dest),
                        tables_checked=len(after), files_checked=count, confirmed_by_user=True)
            save_json(release / "release.json", meta)
            pointer = Path(rel) / "active.json"
            save_json(pointer, dict(version=version, snapshot=stamp,
                                    metadata_sha256=batch.digest(release / "release.json").hex()))
            stable()
            require(closed_hash(backup / DB) == parent_hash and closed_hash(release / DB) == chosen.checksum,
                    "Изменились подготовленные файлы.")
            publish(project, version, stamp, [backup, dest, new, release], pointer, active)
    finally:
        lock.rmdir()
    print(f"Принята версия {version}. Релиз: {final}\nРезервная копия: {project.backups / stamp / DB}")
    print(f"Активный снимок: {stamp}\nРедактируйте: {project.source / stamp}")
    print("Рабочая база не заменялась. Проверьте пункт 5. Для следующей сборки используйте 6.")
    return stamp, f"Версия {version} | {chosen.path.parent.name} -> {final}"
