"""Дополнительная копия для проверки без открытия файла-кандидата."""
from datetime import datetime
import sys
from install_13 import manager, foundation, check_change, require


def make(main, batch, rm):
    snap, digest = foundation(main)
    project = main.project()
    changes = check_change(main.differences(snap), batch)
    options = [x for x in rm.candidates(project, snap, changes, digest)
               if x.report.get("result_sha256") == x.checksum and x.report.get("mode") == "batch"]
    require(options, "Закройте Access. Нужна неизменённая сборка F2 из пункта 6.")
    idx = main.pick([str(x.path) for x in options], "Номер сборки из пункта 6")
    if idx is None:
        print("Отменено.")
        return
    selected = options[idx]
    require(foundation(main) == (snap, digest), "Изменилась основа.")
    folder = project.tests / datetime.now().strftime("CHECK_F2_%Y%m%d_%H%M%S_%f")
    folder.mkdir(exist_ok=False)
    target = folder / "Base_GSO_CHECK.accdb"
    temp = folder / "CHECK.part"
    rm.copy_checked(selected.path, temp, selected.checksum)
    require(rm.closed_hash(selected.path) == selected.checksum, "Изменилась сборка.")
    temp.rename(target)
    print("Только для испытаний:", target)
    print("Чистая сборка остаётся закрытой:", selected.path.parent.name)


if __name__ == "__main__":
    try:
        make(*manager())
    except (Exception, KeyboardInterrupt) as exc:
        sys.exit(f"Проверка остановлена: {exc or 'отмена'}")
