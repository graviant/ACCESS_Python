"""Установщик Base_GSO 1.3 для AccessManager 1.3 с проверкой релиза 1.3.1."""
from datetime import datetime
from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile
import os
import sys

HERE = Path(__file__).resolve().parent
REL = "Forms/F2_GSO_Browser.cls"
BEFORE = "02000a8146fd790ebbf6b5884eb07c78874845943af9e6e582bfdff9398e80ff"
TRIAL = "c0c56b11cb14210dd7b75f4974b862b5377d840dc2aef1dc1e50b95ad0e3d956"
AFTER = "2a4ef4c13faaac5bade8fddf2c36e0cfbc81687b00c57eba0fe47b080ae7f603"


def require(ok, error):
    if not ok:
        raise ValueError(error)


def manager():
    root = next((p for p in (HERE.parent, HERE.parent.parent)
                 if (p / "main.py").is_file() and (p / "release_manager.py").is_file()), None)
    require(root, "Распакуйте папку GSO_13 рядом с main.py и release_manager.py.")
    sys.path.insert(0, str(root))
    import main
    import build_test_copy as batch
    import release_manager as rm
    require(main.BASE == root and batch.BUILD_VERSION == "VBA 1.3" and hasattr(rm, "same_az_join"),
            "Нужен AccessManager 1.3 с исправлением release_manager.py 1.3.1.")
    return main, batch, rm


def foundation(main):
    project = main.project()
    require(not (project.releases / ".accept.lock").exists(), "Дождитесь окончания принятия версии.")
    active = project.active()
    require(active and active["version"] == "1.2", "Ожидается активный релиз Base_GSO 1.2.")
    snap = active["snapshot"]
    def no_working_database():
        raise ValueError("Снимок не привязан к релизу. Рабочая база не используется.")
    path, digest = project.origin(snap, no_working_database)
    require(path == project.folder("1.2") / "Base_GSO.accdb", "Неверная основа разработки.")
    return snap, digest


def signature(batch, data):
    return sha256(batch.normalize(data.decode("utf-8-sig")).encode("utf-8")).hexdigest()


def swap(target, data):
    with NamedTemporaryFile(dir=target.parent, delete=False, suffix=".tmp") as f:
        temp = Path(f.name)
    try:
        temp.write_bytes(data)
        require(temp.read_bytes() == data, "Ошибка записи временного файла.")
        os.replace(temp, target)
    finally:
        temp.unlink(missing_ok=True)


def check_change(changes, batch, expected=AFTER):
    require(len(changes) == 1 and changes[0].relative == REL and changes[0].name == "F2_GSO_Browser"
            and changes[0].old and changes[0].new
            and signature(batch, changes[0].old.encode()) == BEFORE
            and signature(batch, changes[0].new.encode()) == expected,
            "Ожидалась только известная правка F2. Другие изменения не заменяю. Проверьте пункт 5.")
    return batch.checked(changes)


def install(main, batch):
    print("Base_GSO 1.3 | F2: сроки и «Любые показатели» (редакция 2)")
    snap, digest = foundation(main)
    dest = main.SOURCE / snap / REL
    print(f"Основа: релиз 1.2. Снимок: {snap}\nФайл: {dest}")
    require(dest.is_file() and dest.resolve() == dest, "Не найден обычный файл F2 в source.")
    data = (HERE / "patch" / REL).read_bytes()
    require(signature(batch, data) == AFTER, "Пакет изменён. Распакуйте исходный архив ещё раз.")
    previous = dest.read_bytes()
    changes = main.differences(snap)
    prior_hash = signature(batch, previous)
    if prior_hash == AFTER:
        check_change(changes, batch)
        print("Уже установлено. Ничего не перезаписано. Далее main.py: 5, 6.")
        return
    if prior_hash == TRIAL:
        check_change(changes, batch, TRIAL)
        print("Обнаружена первая пробная F2 версии 1.3. Обновляю поверх неё.")
    else:
        require(prior_hash == BEFORE and not changes,
                "В source есть свои изменения. Сохраните их отдельно. Проверьте 5.")
    if input("Обновить только текст F2 в source? Введите ДА (Enter = отмена): ").strip().upper() != "ДА":
        print("Отменено. Изменений нет.")
        return
    require(foundation(main) == (snap, digest) and main.differences(snap) == changes
            and dest.read_bytes() == previous,
            "За время подтверждения изменилась основа или исходники.")
    backup = main.BASE / "source_backups" / datetime.now().strftime("F2_%Y%m%d_%H%M%S_%f") / snap / REL
    backup.parent.mkdir(parents=True, exist_ok=False)
    with backup.open("xb") as out:
        out.write(previous)
    require(backup.read_bytes() == previous, "Резервная копия не подтверждена.")
    print("Исходник до обновления:", backup)
    require(dest.read_bytes() == previous, "Исходник изменён извне, установка отменена.")
    try:
        swap(dest, data)
        require(dest.read_bytes() == data, "Не совпала запись F2.")
        check_change(main.differences(snap), batch)
        require(foundation(main) == (snap, digest), "Изменилась основа разработки.")
    except BaseException:
        if dest.exists() and dest.read_bytes() == data:
            swap(dest, previous)
            print("Восстановлен исходный F2.")
        else:
            print("Проверьте файл вручную. Копия:", backup)
        raise
    print("Готово. В main.py проверьте основу 1.2 и выполните 5, затем 6: ALL, ТЕСТ.")
    print("До открытия результата запустите GSO_13/make_check.py. Проверяйте только в CHECK.")


if __name__ == "__main__":
    try:
        main, batch, _ = manager()
        install(main, batch)
    except (Exception, KeyboardInterrupt) as exc:
        sys.exit(f"Остановка: {exc or type(exc).__name__}")
