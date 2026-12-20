"""Base_GSO 1.8: только тестовая сборка истории партии из принятой 1.7."""
import sys
from contextlib import redirect_stdout
from datetime import datetime
from io import StringIO
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
F2, F6 = "F2_GSO_Browser", "F6_Party_History"
DB, CHECK = "Base_GSO.accdb", "Base_GSO_CHECK.accdb"
EVENT = "[Event Procedure]"
PICK = "SELECT TOP 1 [id_партии],[id_gso] FROM [F2_2_GSO_List] ORDER BY [id_партии],[id_gso];"


def code(name):
    return (HERE / name).read_text(encoding="utf-8-sig").strip()


def form_spec():
    return [
        ("txtTitle18", 109, (310, 250, 13780, 660), dict(FontSize=16, FontBold=True, ScrollBars=2)),
        ("txtNumber18", 109, (310, 1020, 9000, 325), {}),
        ("txtLot18", 109, (310, 1410, 13780, 460), {}),
        ("txtExpiry18", 109, (310, 1900, 13780, 345), {}),
        ("txtBalance18", 109, (9680, 1020, 4410, 350), dict(FontBold=True)),
        ("cmdAll18", 104, (310, 2410, 1920, 435), dict(Caption="Все движения", OnClick=EVENT)),
        ("cmdArrive18", 104, (2370, 2410, 1750, 435), dict(Caption="Приходы", OnClick=EVENT)),
        ("cmdSpent18", 104, (4260, 2410, 1750, 435), dict(Caption="Списания", OnClick=EVENT)),
        ("lblFilter18", 100, (6300, 2440, 7790, 370), dict(Caption="Все движения", FontBold=True)),
        ("lstHistory18", 110, (310, 2980, 13780, 3270),
         dict(RowSourceType="Table/Query", ColumnCount=6, BoundColumn=1, ColumnHeads=True,
              ColumnWidths="0;1460;1760;2500;1780;5700", AfterUpdate=EVENT)),
        ("lblNote18", 100, (310, 6380, 13780, 300), dict(Caption="Комментарий к выбранному движению")),
        ("txtNote18", 109, (310, 6720, 13780, 870), dict(ScrollBars=2)),
        ("cmdClose18", 104, (11570, 7720, 2520, 435), dict(Caption="Закрыть", OnClick=EVENT)),
    ]


def parent(p, shared):
    active = p.active()
    shared.require(active and active["version"] == "1.7",
                   "Сначала прими Base_GSO 1.7 в GSO_17/main_17.py. Для истории нужна активная 1.7.")
    snap = active["snapshot"]
    path, checksum = p.origin(snap, shared.no_live)
    src = p.source / snap
    shared.require(path == p.folder("1.7") / DB and p.tests == ROOT / "test_copies"
                   and p.tests.resolve() == p.tests and not shared.main.differences(snap),
                   "Не подтверждены эталон, папка test_copies или исходники (пункт 5).")
    old = shared.batch.normalize((src / "Forms" / (F2 + ".cls")).read_text(encoding="utf-8-sig"))
    shared.require(not (src / "Forms" / (F6 + ".cls")).exists() and "cmdPartyHistory18" not in old
                   and "me.sfmlist.form" in old.casefold(), "Не подтверждена структура исходной F2.")
    return active, path, checksum, old, shared.rm.tree_hash(src)


def edit(app, old, new, shared):
    from layout import detail_section, optional, put, rgb

    def set_style(ctl, kind):
        optional(ctl, "FontName", "Calibri")
        optional(ctl, "FontSize", 11)
        if kind in (100, 104):
            optional(ctl, "ForeColor", rgb("15456F"))
        if kind == 104:
            optional(ctl, "UseTheme", False)
            optional(ctl, "BackColor", rgb("D8E9FA"))

    print("Конструктор F2: добавляю кнопку в шапку...", flush=True)
    app.DoCmd.OpenForm(F2, 1)
    f = app.Forms.Item(F2)
    shared.require(f.Controls.Item("sfmList").Name == "sfmList" and int(f.Width) >= 16470,
                   "У исходной F2 не подтверждены ширина или подформа.")
    module = f.Module
    shared.match_code(shared.batch.read_module(module), old, "Основа F2")
    ctl = app.CreateControl(F2, 104, 1, "", "", 13620, 190, 2850, 445)
    for key, value in dict(Name="cmdPartyHistory18", Caption="История партии", OnClick=EVENT,
                           ControlTipText="Открыть историю выбранной строки. Для нулевых остатков очистите «Количество от».").items():
        put(ctl, key, value)
    set_style(ctl, 104)
    module.InsertLines(len(old.splitlines()) + 1, "\r\n" + code("f2_history.vba").replace("\n", "\r\n"))
    shared.match_code(shared.batch.read_module(module), new[F2], "VBA кнопки F2")
    del module, ctl, f
    app.DoCmd.Close(2, F2, 1)

    print("Конструктор F6: создаю форму только для просмотра...", flush=True)
    f = app.CreateForm()
    auto_name = f.Name
    for key, value in dict(RecordSource="", Caption="История партии", DefaultView=0, Width=14400,
                           HasModule=True, AllowEdits=True, AllowAdditions=False, AllowDeletions=False,
                           NavigationButtons=False, RecordSelectors=False, DividingLines=False,
                           AutoCenter=True, ScrollBars=2, OnOpen=EVENT, OnLoad=EVENT).items():
        put(f, key, value)
    optional(f, "AllowDatasheetView", False)
    detail = detail_section(f)
    put(detail, "Height", 8400)
    optional(detail, "BackColor", rgb("EAF3FC"))
    del detail
    for name, kind, box, props in form_spec():
        ctl = app.CreateControl(auto_name, kind, 0, "", "", *box)
        set_style(ctl, kind)
        put(ctl, "Name", name)
        if kind in (109, 110):
            put(ctl, "ControlSource", "")
        if kind == 109:
            put(ctl, "Locked", True)
            put(ctl, "TabStop", False)
        for key, value in props.items():
            put(ctl, key, value)
        del ctl
    module = f.Module
    if int(module.CountOfLines):
        module.DeleteLines(1, int(module.CountOfLines))
    module.InsertLines(1, new[F6].replace("\n", "\r\n"))
    shared.match_code(shared.batch.read_module(module), new[F6], "VBA F6")
    del module, f
    app.DoCmd.Save(2, auto_name)
    app.DoCmd.Close(2, auto_name, 1)
    app.DoCmd.Rename(F6, 2, auto_name)
    if not shared.batch.compiled_state(app):
        shared.batch.run_compiler(app, {})
    shared.require(shared.batch.compiled_state(app), "Не подтверждена компиляция VBA.")


def smoke(app, shared):
    db = app.CurrentDb()
    rows = db.OpenRecordset(PICK, 4)
    try:
        key = None if rows.EOF else f"{int(rows.Fields.Item(0).Value)}:{int(rows.Fields.Item(1).Value)}"
    finally:
        rows.Close()
    del rows, db
    if key is not None:
        print("Проверяю открытие F6 по реальной партии без записи...", flush=True)
        # Не задаём acFormReadOnly: он блокирует выбор строки в несвязанном списке.
        app.DoCmd.OpenForm(F6, 0, "", "", -1, 0, key)
        f = app.Forms.Item(F6)
        ctr = f.Controls
        shared.require(not f.RecordSource and not f.Dirty and not f.AllowAdditions and not f.AllowDeletions
                       and all(not ctr.Item(name).ControlSource for name, kind, _, _ in form_spec() if kind in (109, 110))
                       and all(ctr.Item(name).Locked for name, kind, _, _ in form_spec() if kind == 109)
                       and not ctr.Item("lstHistory18").Locked
                       and bool(ctr.Item("txtBalance18").Value)
                       and bool(ctr.Item("txtNote18").Locked)
                       and str(ctr.Item("lblFilter18").Caption).startswith("Все движения")
                       and bool(ctr.Item("lstHistory18").RowSource),
                       "Не подтверждены открытие F6, режим просмотра или загрузка истории.")
        del ctr, f
        app.DoCmd.Close(2, F6, 2)
    else:
        print("В справочнике нет партий для автоматического открытия F6.", flush=True)
    shared.require(shared.batch.compiled_state(app), "После открытия не подтверждена компиляция.")
    return key is not None


def verify(raw, template, src, dest, changes, shared):
    rm, batch = shared.rm, shared.batch

    def objects(root):
        manifest = rm.read(root / "manifest.json")
        shared.require(manifest["finished"] is True and not manifest["errors"], "Экспорт неполон.")
        return {(o["type"], o["name"]) for o in manifest["objects"]}

    added = {("Forms", F6)} if F6 in changes else set()
    shared.require(objects(raw) == objects(template) | added, "Изменился состав объектов Access.")
    shared.require(rm.schema_key(rm.read(raw / "schema.json")) == rm.schema_key(rm.read(template / "schema.json")),
                   "Изменилась структура таблиц или связей.")
    with redirect_stdout(StringIO()):
        shared.prepare(raw, dest)
    before, after = rm.inventory(src), rm.inventory(dest)
    changed = {"Forms/" + name + ".cls": body for name, body in changes.items()}
    shared.require(after.keys() == before.keys() | changed.keys(), "Изменился набор файлов VBA/SQL.")
    for key in sorted(after):
        actual = rm.text_of(after[key])
        expected = changed[key] if key in changed else rm.text_of(before[key])
        if key.endswith(".sql"):
            try:
                batch.check_text(actual, expected, sql=True)
            except ValueError:
                if not rm.same_az_join(key, actual, expected):
                    raise ValueError(f"{key}: SQL отличается от эталона.")
        else:
            shared.match_code(actual, expected, key)
    return len(after)


def build(p, info, shared, dispatch):
    active, original, checksum, old, tree = info
    rm, batch = shared.rm, shared.batch
    snap = active["snapshot"]
    new = {F2: batch.normalize(old + "\n\n" + code("f2_history.vba")),
           F6: batch.normalize(code("history.vba"))}
    trial = p.tests / datetime.now().strftime("GSO18_" + rm.STAMP)
    trial.mkdir(parents=True, exist_ok=False)
    print("Тестовая папка:", trial, flush=True)
    with shared.scratch(trial, "_build_") as temp:
        stage, check, before, after = [temp / name for name in ("stage.accdb","verify.accdb","before.accdb","after.accdb")]
        rm.copy_checked(original, stage, checksum)
        shared.session(stage, dispatch, lambda app: edit(app, old, new, shared), save=True)
        digest = rm.closed_hash(stage)
        rm.copy_checked(stage, check, digest)
        smoke_opened = shared.session(check, dispatch, lambda app: smoke(app, shared))
        rm.copy_checked(original, before, checksum)
        rm.copy_checked(stage, after, digest)
        raw0, raw1 = temp / "base_raw", temp / "check_raw"
        print("Сверяю структуру, данные всех таблиц и исходники...", flush=True)
        a = rm.inspect_copy(before, raw0, dispatch, compiled=True)
        b = rm.inspect_copy(after, raw1, dispatch, compiled=True)
        shared.require(a == b and len(b) == 11, "Изменились данные таблиц.")
        template, src = p.exports / snap, p.source / snap
        n0 = verify(raw0, template, src, temp / "base_source", {}, shared)
        n1 = verify(raw1, template, src, temp / "check_source", new, shared)
        shared.require((n0, n1) == (21, 22) and parent(p, shared) == info, "Не подтверждён набор исходников или эталон.")
        rm.copy_checked(stage, trial / CHECK, digest)
        rm.save_json(trial / "history_report.json", dict(status="check_only", snapshot=snap, parent="1.7",
                     check_sha256=digest, source_sha256=tree, tables_checked=len(b), files_checked=n1,
                     changed_forms=[F2], added_forms=[F6], smoke_opened=smoke_opened))
    print("Сверка: 11 таблиц без изменений, 22 файла VBA/SQL. Релиз не создан.")
    print("Откройте для ручной проверки только:", trial / CHECK)
    return trial


def run():
    sys.path.insert(0, str(ROOT / "GSO_14"))
    import main_14 as shared
    p = shared.load_manager()
    info = parent(p, shared)
    print("Base_GSO 1.8 | История партии | Сборщик 1 | Основа 1.7")
    print("Активный снимок:", info[0]["snapshot"])
    print("6. Собрать отдельную тестовую копию F2 и F6")
    if input("Команда (Enter = выход): ").strip() == "6":
        print("Закройте Access. Рабочая база и релизы не изменяются.")
        if input("Введите ТЕСТ (Enter = отмена): ").strip().upper() == "ТЕСТ":
            build(p, info, shared, shared.main.dispatch())


if __name__ == "__main__":
    try:
        run()
    except (Exception, KeyboardInterrupt) as exc:
        sys.exit(f"Остановка: {exc or 'отмена'}. Не открывайте промежуточные файлы.")
