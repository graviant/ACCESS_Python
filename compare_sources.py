"""Сравнение исходников с одноимённой выгрузкой. Не запускает Access."""
from contextlib import redirect_stdout
from dataclasses import dataclass
from difflib import unified_diff
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
import json
import re
import sys

from prepare_sources import prepare

BASE = Path(__file__).resolve().parent
# Для следующего экспорта измените это имя или передайте имя папки аргументом.
SNAPSHOT = "20261213_194634_097577"
TYPES = {"Modules": ".bas", "Forms": ".cls", "Reports": ".cls", "Queries": ".sql"}


@dataclass(frozen=True)
class Change:
    relative: str
    name: str
    old: str | None
    new: str | None

    @property
    def kind(self):
        return self.relative.split("/")[0]

    @property
    def can_test(self):
        return (self.kind in ("Forms", "Modules") and bool(self.name)
                and bool(self.old) and bool(self.new and self.new.strip()))

    def show(self):
        print(f"\n{self.relative}")
        print("\n".join(unified_diff(
            (self.old or "").splitlines(), (self.new or "").splitlines(),
            fromfile="exports/" + self.relative, tofile="source/" + self.relative,
            n=2, lineterm="")))


def text_of(path):
    return path.read_text(encoding="utf-8-sig").rstrip("\n") if path else None


def inventory(root):
    return {p.relative_to(root).as_posix(): p for folder, ext in TYPES.items()
            for p in (root / folder).glob("*") if p.is_file() and p.suffix.lower() == ext}


def compare(snapshot=SNAPSHOT, base=BASE):
    if not re.fullmatch(r"\d{8}_\d{6}_\d{6}", snapshot):
        raise ValueError("Укажите имя папки в формате ГГГГММДД_ЧЧММСС_микросекунды.")
    raw, work = base / "exports" / snapshot, base / "source" / snapshot
    print(f"Снимок: {snapshot}")
    if not (raw / "manifest.json").is_file() or not work.is_dir():
        raise ValueError(f"Нужны две папки одной выгрузки:\n{raw}\n{work}")
    manifest = json.loads((raw / "manifest.json").read_text(encoding="utf-8-sig"))
    names = {}
    for obj in manifest["objects"]:
        kind = obj["type"]
        if kind not in TYPES:
            continue
        suffix = ".sql" if kind == "Queries" else ".txt"
        file = next((f for f in obj["files"] if f.endswith(suffix)), None)
        if not file:
            raise ValueError(f"В manifest.json нет файла объекта {obj['name']}.")
        name = Path(file).stem.removeprefix("obj_")
        names[f"{kind}/{name}{TYPES[kind]}"] = obj["name"]
    # Эталон не берём из редактируемой папки: строим его заново вне проекта.
    changes = []
    with TemporaryDirectory(prefix="gso_diff_") as tmp:
        original = Path(tmp) / "baseline"
        with redirect_stdout(StringIO()):
            prepare(raw, original)
        left, right = inventory(original), inventory(work)
        if not left:
            raise ValueError("В исходной выгрузке нет объектов для сравнения.")
        for rel in sorted(left.keys() | right.keys()):
            old, new = text_of(left.get(rel)), text_of(right.get(rel))
            if old != new:
                changes.append(Change(rel, names.get(rel, ""), old, new))
        print(f"Файлов в эталоне: {len(left)}. В source: {len(right)}.")
    print(f"Изменено: {sum(c.old is not None and c.new is not None for c in changes)}. "
          f"Добавлено: {sum(c.old is None for c in changes)}. "
          f"Отсутствует: {sum(c.new is None for c in changes)}.")
    return changes


if __name__ == "__main__":
    try:
        differences = compare(sys.argv[1] if len(sys.argv) > 1 else SNAPSHOT)
        for item in differences:
            item.show()
        if not differences:
            print("OK: исходники совпадают с выгрузкой.")
        print("Access не запускался. База и исходники не изменены.")
    except Exception as exc:
        sys.exit(f"Сравнение не выполнено: {exc}")
