"""Base_GSO: установка трёх текстовых изменений. Не открывает Access и .accdb."""
from datetime import datetime
from hashlib import sha256
from pathlib import Path
import os
import sys
from tempfile import NamedTemporaryFile

SNAPSHOT = "20261213_194634_097577"
HERE = Path(__file__).resolve().parent
FILES = {
    "Forms/F1_Приход.cls": (
        "0ab43d53ecfbad32bf528757ae2a519c9837764143b0fe4f5728c7236236af8c",
        "e1f3c8221dfbea252727be768b4083305615c9b74c5943708dad27331613230e"),
    "Forms/F4_GSO_Arrivals.cls": (
        "15eba695fc79ecac189ab1ec2ff17a41f55efa98191a499d9e20e0658f330db3",
        "08c2c43565acd703752ad49e3c6032b768c61cd18c469d0e5771a229f59c1dd5"),
    "Queries/F4_GSO_Arrivals_List.sql": (
        "57646c96721ce3c3554376cc4999849bd322e2ee8f288efa89b5d840b7c21cde",
        "88f555ba39cdd7ced753553b5cbdc4909a5bf2af90121e4ae23159e6071ec4d3")
}


def signature(raw):
    data = raw.removeprefix(b"\xef\xbb\xbf").replace(b"\r\n", b"\n")
    return sha256(data).hexdigest()


def replace(path, data):
    with NamedTemporaryFile(dir=path.parent, delete=False, suffix=".tmp") as f:
        temp = Path(f.name)
    try:
        temp.write_bytes(data)
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def install(root):
    src = root / "source" / SNAPSHOT
    if src.resolve() != src:
        raise ValueError("Каталог исходников не должен быть ссылкой.")
    print("Переход F4 -> F1 | Выбранная строка прихода")
    print("Исходники:", src)
    old, new = {}, {}
    for rel, (before, after) in FILES.items():
        dest = src / rel
        if dest.resolve() != dest or not dest.is_file():
            raise ValueError(f"Не найден обычный файл: {dest}")
        old[rel] = dest.read_bytes()
        new[rel] = (HERE / "patch" / rel).read_bytes()
        if signature(new[rel]) != after:
            raise ValueError(f"Пакет изменён или повреждён: {rel}")
        state = signature(old[rel])
        if state not in (before, after):
            raise ValueError(f"В {rel} другая версия или ваши изменения. Автозамена отменена.")
        print("  " + rel + (": исходный" if state == before else ": уже обновлён"))
    selected = [rel for rel in FILES if signature(old[rel]) != FILES[rel][1]]
    if not selected:
        print("Все три правки уже установлены. Проверьте пункт 5 в main.py.")
        return
    prompt = "Для обновления только файлов source введите ДА (Enter = отмена): "
    if input(prompt).strip().upper() != "ДА":
        print("Отменено. Файлы не изменены.")
        return
    if any((src / rel).read_bytes() != old[rel] for rel in FILES):
        raise ValueError("Исходники изменились после проверки. Установка отменена.")
    backup = root / "source_backups" / datetime.now().strftime("F4_%Y%m%d_%H%M%S_%f") / SNAPSHOT
    backup.mkdir(parents=True, exist_ok=False)
    for rel in FILES:
        target = backup / rel
        target.parent.mkdir(exist_ok=True)
        target.write_bytes(old[rel])
        if target.read_bytes() != old[rel]:
            raise OSError("Ошибка проверки резервной копии. Замена не начата.")
    print("Копия исходников:", backup)
    done = []
    try:
        for rel in selected:
            if (src / rel).read_bytes() != old[rel]:
                raise RuntimeError(f"Файл изменён во время установки: {rel}")
            replace(src / rel, new[rel])
            done.append(rel)
        if any(signature((src / rel).read_bytes()) != FILES[rel][1] for rel in FILES):
            raise RuntimeError("Не подтверждено содержимое трёх исходников.")
    except BaseException:
        for rel in reversed(done):
            try:
                if (src / rel).read_bytes() == new[rel]:
                    replace(src / rel, old[rel])
                else:
                    print("Файл изменён извне, проверьте вручную:", rel)
            except OSError:
                print("Восстановите файл из резервной копии:", rel)
        raise
    print("Готово. Запустите main.py: пункт 5, затем пункт 6. Не используйте T.")
    print("Включите в один пакет обе формы и SQL. Если есть другие изменения, не выбирайте ALL.")


if __name__ == "__main__":
    try:
        project = next((d for d in (HERE, HERE.parent, HERE.parent.parent)
                        if (d / "main.py").is_file() and (d / "source" / SNAPSHOT).is_dir()), None)
        if project is None:
            raise ValueError("Распакуйте архив в ACCESS_Python рядом с main.py. Нужна выгрузка " + SNAPSHOT)
        install(project)
    except (OSError, ValueError, RuntimeError, EOFError) as exc:
        sys.exit(f"Остановка: {exc}")
