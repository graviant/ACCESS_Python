"""Изолированные испытания. Файлы создаются вне списка кандидатов пункта 10."""
from datetime import datetime
import sys
from install_12 import manager, foundation, check_change, require, REL


def make(main, batch, rm):
    print("Base_GSO 1.2 | Копии для испытаний F3")
    snap, digest = foundation(main)
    changes = check_change(main.differences(snap), batch)
    project = main.project()
    options = [x for x in rm.candidates(project, snap, changes, digest)
               if x.report.get("result_sha256") == x.checksum and x.report.get("mode") == "batch"]
    require(options, "Нужна закрытая чистая сборка из пункта 6. Если её уже открывали, повторите 6.")
    idx = main.pick([str(c.path) for c in options], "Номер новой сборки из пункта 6")
    if idx is None:
        print("Отменено.")
        return
    selected = options[idx]
    print("1. CHECK: обычное списание. Только копирование, без открытия Access.")
    print("2. CHECK и ROLLBACK: дополнительно собрать копию с искусственной ошибкой перед записью строки.")
    print("Во втором режиме Access откроет отдельную копию. Возможен автозапуск VBA.")
    mode = input("Режим 1 или 2 (Enter = отмена): ").strip()
    if not mode:
        print("Отменено.")
        return
    require(mode in ("1", "2"), "Нужен номер 1 или 2.")
    require(foundation(main) == (snap, digest) and rm.closed_hash(selected.path) == selected.checksum,
            "Изменился источник. Повторите проверку.")
    out = project.tests / datetime.now().strftime("CHECK_F3_%Y%m%d_%H%M%S_%f")
    out.mkdir(parents=True, exist_ok=False)
    temp = out / "CHECK.part"
    check = out / "Base_GSO_CHECK.accdb"
    rm.copy_checked(selected.path, temp, selected.checksum)
    require(rm.closed_hash(selected.path) == selected.checksum, "Сборка изменилась при копировании.")
    temp.rename(check)
    print("Обычная проверка (разрешены пробные записи):", check)
    if mode == "2":
        from compare_sources import Change
        body = changes[0].new
        anchor = "    rsLine.Update"
        require(body.count(anchor) == 1, "Не найдено место для контрольного отказа.")
        injected = body.replace(anchor, '    Err.Raise vbObjectError + 599, , "Контрольный отказ F3 перед записью строки."\n' + anchor)
        injected = injected.replace('Me!Label12.Caption = "Упаковок, шт. *"',
                                    'Me!Label12.Caption = "ТЕСТ ОТКАТА"')
        fault = Change(REL, "F3_Write_off", body, injected)
        print("Служебная сборка для теста отката. Не открывайте промежуточные результаты.")
        generated = batch.build(check, out / "service", [fault], main.dispatch(),
                                snapshot="CHECK_ONLY", demo=True, expected_sha=selected.checksum)
        test = out / "Base_GSO_ROLLBACK.accdb"
        generated.rename(test)
        print("Искусственный отказ (только проверка отката):", test)
        print("Ожидается «Транзакция отменена» и тот же остаток после повторного открытия.")
    require(rm.closed_hash(selected.path) == selected.checksum and foundation(main) == (snap, digest),
            "Изменился файл сборки или основа. Не принимайте релиз.")
    print("Проверено: SHA-256 чистой сборки и основы не изменился.")
    print("Для пункта 10 оставьте закрытой оригинальную сборку:", selected.path.parent.name)
    print("Открывайте только файлы в", out)


if __name__ == "__main__":
    try:
        make(*manager())
    except (Exception, KeyboardInterrupt) as exc:
        sys.exit(f"Проверка остановлена: {exc or type(exc).__name__}")
