"""PyCharm: поместите рядом с main.py и выполните Run после успешного экспорта.
Создаёт только копии для чтения и правки. Не открывает базу и не импортирует код.
"""
from pathlib import Path
from collections import Counter
import json
import re
import sys

BASE = Path(__file__).resolve().parent
EXPORTS = BASE / "exports"
PROC = re.compile(r"(?im)^[ \t]*(?:(?:Public|Private|Friend|Static)\s+)?(Sub|Function|Property [A-Za-z]+)\s+([\w]+)")


def decode(path):
    raw = path.read_bytes()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        content = raw.decode("utf-16")
    else:
        try:
            content = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            content = raw.decode("cp1251")
    return re.sub(r"\r+\n?", "\n", content)


def prepare(src, out):
    src = src.resolve()
    manifest = json.loads((src / "manifest.json").read_text(encoding="utf-8-sig"))
    if not manifest.get("finished") or manifest.get("errors"):
        raise ValueError("Экспорт не завершён или содержит ошибки. См. manifest.json.")
    result = {}
    counts = Counter()
    toc = ["# Навигатор по исходникам", "", "Это текстовые копии, не объекты для импорта. Номера строк относятся к файлам из этой папки.", ""]
    for obj in manifest["objects"]:
        kind = obj["type"]
        ext = {"Modules": ".bas", "Forms": ".cls", "Reports": ".cls", "Queries": ".sql"}.get(kind)
        if not ext:
            continue
        relative = next(x for x in obj["files"] if x.endswith(".sql" if kind == "Queries" else ".txt"))
        path = (src / relative).resolve()
        if not path.is_relative_to(src):
            raise ValueError("Недопустимый путь в manifest.json")
        body = decode(path)
        if kind in ("Forms", "Reports"):
            split = re.split(r"(?m)^CodeBehind(?:Form|Report)[ \t]*\n", body, maxsplit=1)
            if len(split) != 2:
                toc.append(f"- {obj['name']}: блок кода не найден.")
                continue
            body = re.sub(r"(?m)^Attribute VB_\w+ = .*\n", "", split[1])
        dest = Path(kind) / (path.stem.removeprefix("obj_") + ext)
        if dest in result:
            raise ValueError(f"Повтор пути: {dest}")
        result[dest] = body.rstrip("\n") + "\n"
        counts[kind] += 1
        toc += [f"## {dest.as_posix()}", ""]
        for m in PROC.finditer(body):
            line = body.count("\n", 0, m.start()) + 1
            toc.append(f"- {line}: {m.group(1)} {m.group(2)}")
            counts[m.group(1)] += 1
        if kind == "Queries":
            toc.append("SQL, отдельный файл.")
        toc.append("")
    result[Path("INDEX.md")] = "\n".join(toc)
    out.mkdir(parents=True, exist_ok=False)
    for rel, body in result.items():
        (out / rel).parent.mkdir(exist_ok=True)
        (out / rel).write_text(body, encoding="utf-8", newline="\n")
    print(out, dict(counts))


if __name__ == "__main__":
    try:
        if len(sys.argv) > 1:
            source = Path(sys.argv[1]).resolve()
        else:
            source = max((p.parent for p in EXPORTS.glob("*/manifest.json")),
                         key=lambda d: (d / "manifest.json").stat().st_mtime, default=None)
            if source is None:
                raise ValueError("Нет выгрузки в exports. Сначала запустите main.py.")
        target = Path(sys.argv[2]) if len(sys.argv) > 2 else BASE / "source" / source.name
        if target.exists():
            raise ValueError(f"Папка уже существует: {target}. Файлы не перезаписаны.")
        prepare(source, target)
    except (OSError, ValueError, KeyError, StopIteration) as exc:
        sys.exit(f"Не удалось подготовить исходники: {exc!s}")
