"""Только один существующий модуль VBA или код формы, только в новой копии."""
from datetime import datetime
from difflib import SequenceMatcher
from hashlib import sha256
from pathlib import Path
import gc
import re
import shutil
import sys
import time

from compare_sources import BASE, SNAPSHOT, compare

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


def handle_object(app, change, write):
    form = change.kind == "Forms"
    obj_type = 2 if form else 5
    name = change.name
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
        if write:
            patch_module(module, change)
            save = True
        elif read_module(module) != normalize(change.new):
            raise ValueError("Повторное чтение из копии не подтвердило сохранение.")
    finally:
        app.DoCmd.Close(obj_type, name, 1 if save else 2)


def access_session(path, change, dispatch):
    app = dispatch("Access.Application")
    try:
        app.Visible = True
        for write in (True, False):
            print("Проверка и запись в копию..." if write else "Повторное открытие и сверка VBA...")
            app.OpenCurrentDatabase(str(path), True)
            try:
                if not Path(app.CurrentProject.FullName).samefile(path):
                    raise RuntimeError("Открылась другая база. Остановка.")
                handle_object(app, change, write)
            finally:
                app.CloseCurrentDatabase()
    finally:
        app.Quit(2)


def build(source, output, change, dispatch):
    if not change.can_test:
        raise ValueError("Изменение не подходит для переноса.")
    if not source.is_file() or source.suffix.lower() != ".accdb":
        raise ValueError(f"Не найдена база: {source}")
    lock = source.with_suffix(".laccdb")
    if lock.exists():
        raise ValueError("Есть файл блокировки исходной базы. Закройте Access.")
    initial = digest(source)
    dest = output / datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    dest.mkdir(parents=True, exist_ok=False)
    staged = dest / "UNVERIFIED.accdb"
    final = dest / "Base_GSO_TEST.accdb"
    print(f"Папка теста: {dest}")
    with source.open("rb") as src, staged.open("xb") as out:
        shutil.copyfileobj(src, out)
    if lock.exists() or digest(staged) != initial or digest(source) != initial:
        raise RuntimeError("Файл изменился при копировании. Тест остановлен.")
    access_session(staged, change, dispatch)
    gc.collect()
    if digest(source) != initial:
        raise RuntimeError("За время теста исходный файл изменился. Проверьте его отдельно.")
    for delay in (0, .1, .25, .5, 1, 2):
        time.sleep(delay)
        try:
            if final.exists():
                raise ValueError("Файл результата уже существует.")
            staged.rename(final)
            return final
        except PermissionError:
            continue
    raise RuntimeError("Временный файл занят. Копия не опубликована как результат теста.")


def main():
    changes = compare(sys.argv[1] if len(sys.argv) > 1 else SNAPSHOT)
    candidates = [c for c in changes if c.can_test]
    if not candidates:
        print("Нет изменений VBA для теста. Access не запускался.")
        return
    print("За один запуск переносится ровно один файл. Остальные изменения не попадут в копию.")
    for n, change in enumerate(candidates, 1):
        print(f"{n}: {change.relative}")
    selected = input("Номер файла (Enter = отмена): ").strip()
    if selected not in {str(n) for n in range(1, len(candidates)+1)}:
        print("Отменено.")
        return
    change = candidates[int(selected)-1]
    change.show()
    print(f"Источник: {DATABASE}\nТолько новая копия в {OUTPUT}")
    print("Используйте доверенную изолированную базу и проверенный код. При открытии "
          "возможен автозапуск VBA, в том числе обращения к внешним данным.")
    if input("Для запуска введите ТЕСТ, иначе Enter: ").strip() != "ТЕСТ":
        print("Отменено.")
        return
    if sys.platform != "win32":
        raise RuntimeError("Нужен локальный Python для Windows.")
    from win32com.client import DispatchEx
    result = build(DATABASE, OUTPUT, change, DispatchEx)
    print(f"Код сохранён и повторно прочитан: {result}")
    print("Это не проверка компиляции. Скомпилируйте VBA и проверьте форму в тестовой копии.")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        sys.exit(f"Тест не завершён: {exc}\nНе используйте файлы UNVERIFIED.accdb.")
