"""Установщик Base_GSO 1.2 для AccessManager 1.3 с проверкой релиза 1.3.1."""
from datetime import datetime
from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile
import os
import sys

HERE = Path(__file__).resolve().parent
REL = "Forms/F3_Write_off.cls"
BEFORE = "c15eb9b67812561b39e3dd3dfadb15c9d039174978f4e667e0dd0ef24dffe4ea"
AFTER = "a185cb06ab0c540b8ee171466c5e7d692f8169f1edcadc97abf6b448ad4e1c29"


def require(ok, error):
    if not ok:
        raise ValueError(error)


def manager():
    root = next((p for p in (HERE.parent, HERE.parent.parent)
                 if (p / "main.py").is_file() and (p / "release_manager.py").is_file()), None)
    require(root, "Распакуйте папку GSO_12 рядом с main.py и release_manager.py.")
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
    require(active and active["version"] == "1.1", "Ожидается активный релиз Base_GSO 1.1.")
    snap = active["snapshot"]
    def no_working_database():
        raise ValueError("Снимок не привязан к релизу. Рабочая база не используется.")
    path, digest = project.origin(snap, no_working_database)
    require(path == project.folder("1.1") / "Base_GSO.accdb", "Неверная основа разработки.")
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


def check_change(changes, batch):
    require(len(changes) == 1 and changes[0].relative == REL and changes[0].name == "F3_Write_off"
            and changes[0].old and changes[0].new
            and signature(batch, changes[0].old.encode()) == BEFORE
            and signature(batch, changes[0].new.encode()) == AFTER,
            "Должно быть ровно одно изменение: F3_Write_off версии 1.2. Проверьте пункт 5.")
    return batch.checked(changes)


def install(main, batch):
    print("Base_GSO 1.2 | Безопасное списание целых упаковок")
    snap, digest = foundation(main)
    dest = main.SOURCE / snap / REL
    print(f"Основа: релиз 1.1. Снимок: {snap}\nФайл: {dest}")
    require(dest.is_file() and dest.resolve() == dest, "Не найден обычный файл F3 в source.")
    data = (HERE / "patch" / REL).read_bytes()
    require(signature(batch, data) == AFTER, "Пакет изменён. Распакуйте исходный архив ещё раз.")
    previous = dest.read_bytes()
    changes = main.differences(snap)
    if signature(batch, previous) == AFTER:
        check_change(changes, batch)
        print("Уже установлено. Ничего не перезаписано. Далее main.py: 5, 6.")
        return
    require(not changes, "В source есть свои изменения. Сохраните их отдельно. Проверьте 5.")
    require(signature(batch, previous) == BEFORE, "Неизвестная версия F3. Автозамена отменена.")
    if input("Обновить только текст F3 в source? Введите ДА (Enter = отмена): ").strip().upper() != "ДА":
        print("Отменено. Изменений нет.")
        return
    require(foundation(main) == (snap, digest) and not main.differences(snap),
            "За время подтверждения изменилась основа или исходники.")
    backup = main.BASE / "source_backups" / datetime.now().strftime("F3_%Y%m%d_%H%M%S_%f") / snap / REL
    backup.parent.mkdir(parents=True, exist_ok=False)
    with backup.open("xb") as out:
        out.write(previous)
    require(backup.read_bytes() == previous, "Резервная копия не подтверждена.")
    print("Исходник до обновления:", backup)
    require(dest.read_bytes() == previous, "Исходник изменён извне, установка отменена.")
    try:
        swap(dest, data)
        require(dest.read_bytes() == data, "Не совпала запись F3.")
        check_change(main.differences(snap), batch)
        require(foundation(main) == (snap, digest), "Изменилась основа разработки.")
    except BaseException:
        if dest.exists() and dest.read_bytes() == data:
            swap(dest, previous)
            print("Восстановлен исходный F3.")
        else:
            print("Проверьте файл вручную. Копия:", backup)
        raise
    print("Готово. В main.py проверьте основу 1.1 и выполните 5, затем 6: ALL, ТЕСТ.")
    print("До открытия результата запустите GSO_12/make_check.py. Списывайте только в CHECK.")


if __name__ == "__main__":
    try:
        main, batch, _ = manager()
        install(main, batch)
    except (Exception, KeyboardInterrupt) as exc:
        sys.exit(f"Остановка: {exc or type(exc).__name__}")
