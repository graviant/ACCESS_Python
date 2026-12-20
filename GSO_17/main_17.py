"""Base_GSO 1.7: изолированная сборка и отдельное принятие."""
import shutil
import sys
from contextlib import redirect_stdout
from datetime import datetime
from hashlib import sha256
from io import StringIO
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
F0, F1 = "F0_GSO_Add_New", "F1_Приход"
DB, CHECK = "Base_GSO.accdb", "Base_GSO_CHECK.accdb"
EVENT = "[Event Procedure]"
RELEASE = "1.7"
VBA_HASHES = {
    "card.vba": "b53791e6fc092fca8f168dabaa7f7d2c54b030d8745cef93992b83ed37a7db80",
    "receipt.vba": "70e01e7707415c64ecaab3f29227f9ce6022a90a6379b9dec991f4a669ee1c67",
    "search.vba": "da73a36d5f47e62e363186335be93a32678a154df9b298723810d5947d058117",
}
TABLE = "[4_Номера и наименования СО]"
ROWS = (f"SELECT [ID], IIf(Len(Trim(Nz([Номер ГСО],'')))=0,'(без номера)',[Номер ГСО]) AS [Номер], "
        f"[Обозначение СО], [Наименование СО] FROM {TABLE} "
        "ORDER BY [Номер ГСО], [Обозначение СО], [Наименование СО], [ID];")
SUPPLIERS = "SELECT [ID],[Поставщик] FROM [9_Поставщики] ORDER BY [Поставщик],[ID];"


def code(name):
    value = (HERE / name).read_text(encoding="utf-8-sig").strip()
    if sha256(value.encode("utf-8")).hexdigest() != VBA_HASHES[name]:
        raise ValueError(f"{name} отличается от проверенного VBA. Восстановите файл из архива.")
    return value


def receipt_code(old):
    """Keep the original reader, F4 navigation, and header correction intact."""
    header = "Option Explicit"
    first = '    If Nz(Me.OpenArgs, "") = "GSO_NEW" Then\n        On Error GoTo NewFailed'
    last = "    'Чтобы форма всегда начиналась в заблокированном состоянии"
    old = old.replace("\r\n", "\n")
    if old.count(header) != 1 or old.count(first) != 1 or old.count(last) != 1:
        raise ValueError("Не подтверждена исходная структура F1 из версий 1.4/1.6.")
    prefix, remainder = old.split(first)
    if remainder.count("\nPrivate Sub Form_BeforeUpdate(Cancel As Integer)") != 1:
        raise ValueError("Не найден старый режим создания прихода F1.")
    legacy = last + remainder.split(last, 1)[1].split("\nPrivate Sub Form_BeforeUpdate(Cancel As Integer)")[0]
    guard = "    ' Прямое открытие без параметров оставляет штатный режим F1."
    if legacy.count(guard) != 1:
        raise ValueError("Не найден режим просмотра F1.")
    legacy = legacy.replace(guard, '''    Me.AllowAdditions = False
    Me.AllowDeletions = False
    Me.Controls("F1_MovementLines_Edit подчиненная форма").Form.AllowAdditions = False
    Me.Controls("F1_2_AH_AZ").Form.AllowEdits = False
    Me.Controls("F1_2_AH_AZ").Form.AllowAdditions = False
    Me.Controls("F1_2_AH_AZ").Form.Controls("Edit_AZ").Visible = False

''' + guard)
    prefix = prefix.replace(header, header + """

Private mFiltering17 As Boolean
Private mSaving17 As Boolean
Private mGso17 As Long
Private mHead17 As Long
Private mValues17 As Object
Private mNames17 As Object
""")
    return (prefix + '''    If Nz(Me.OpenArgs, "") = "GSO_NEW" Then
        On Error GoTo NewFailed
        InitReceipt17
        Exit Sub
    End If

''' + legacy.rstrip() + "\n\n" + code("receipt.vba") + "\n\n" + code("search.vba"))


def card_code():
    return code("card.vba") + "\n\n" + code("search.vba")


def phase(message):
    print(message + "...", flush=True)


def controls(name):
    rows = []

    def item(key, kind, x, y, w, h, **opts):
        rows.append((key + "17", kind, (x, y, w, h), opts))

    def label(key, title, x, y, w, h=300):
        item(key, 100, x, y, w, h, Caption=title)

    def text(key, x, y, w, h=330, **opts):
        item("txt" + key, 109, x, y, w, h, **opts)

    def button(key, title, x, y, w):
        item("cmd" + key, 104, x, y, w, 410, Caption=title, OnClick=EVENT)

    def combo(key, x, y, w, row, cols, widths, **opts):
        item("cbo" + key, 111, x, y, w, 350, RowSourceType="Table/Query", RowSource=row,
             ColumnCount=cols, BoundColumn=1, ColumnWidths=widths, LimitToList=True,
             AutoExpand=False, ListRows=12, **opts)

    label("lblFind", "ГСО: поиск по номеру, обозначению или наименованию", 260, 100, 10300)
    combo("Find", 260, 430, 10300, ROWS, 4, "0;1800;2750;5750", ListWidth=10300,
          ColumnHeads=True, OnEnter=EVENT, OnChange=EVENT, OnExit=EVENT,
          OnNotInList=EVENT, AfterUpdate=EVENT)
    if name == F0:
        button("NewNo", "Добавить с новым номером", 260, 960, 3300)
        button("NewEmpty", "Добавить без номера", 3700, 960, 2700)
        button("Edit", "Редактировать карточку", 6540, 960, 4020)
        label("lblMode", "Поиск и просмотр карточки", 260, 1510, 10300)
        label("lblNo", "Номер ГСО", 260, 1930, 2900)
        label("lblMark", "Обозначение СО *", 3390, 1930, 7100)
        text("CardNo", 260, 2260, 2900)
        text("CardMark", 3390, 2260, 7170)
        label("lblName", "Наименование СО *", 260, 2690, 10300)
        text("CardName", 260, 3000, 10300)
        label("lblChar", "Характеристики карточки", 260, 3480, 10300)
        combo("Char", 260, 3790, 10300,
              "SELECT [ID],[Аттестованная характеристика] FROM [2_Аттестованные характеристики СО];",
              2, "0;10000")
        button("AddChar", "Добавить характеристику", 260, 4250, 4450)
        button("RemoveChar", "Убрать из новой карточки", 4840, 4250, 4250)
        item("lstChars", 110, 260, 4790, 10300, 1270, ColumnCount=2, BoundColumn=1, ColumnWidths="0;10000")
        button("Save", "Сохранить ГСО", 5000, 6260, 3020)
        button("Close", "Закрыть", 8160, 6260, 2400)
    else:
        label("lblDate", "Дата прихода", 260, 890, 2000)
        label("lblSupplier", "Поставщик", 2420, 890, 4400)
        label("lblDoc", "Документ *", 7000, 890, 3500)
        text("Date", 260, 1210, 2020, Format="Short Date")
        combo("Supplier", 2420, 1210, 4420, SUPPLIERS, 2, "0;4300")
        text("Doc", 7000, 1210, 3560)
        label("lblNote", "Комментарий", 260, 1630, 10300)
        text("Note", 260, 1940, 10300)
        for key, title, x, w, opts in (
            ("Lot", "Номер партии", 260, 3450, {}),
            ("Produced", "Дата выпуска", 3830, 2250, {"Format": "Short Date"}),
            ("Shelf", "Срок, мес.", 6200, 1910, {}),
            ("Qty", "Упаковок", 8230, 2330, {}),
        ):
            label("lbl" + key, title, x, 2390, w)
            text(key, x, 2700, w, **opts)
        label("lblValues", "Характеристика и значение из паспорта новой партии", 260, 3200, 10300)
        item("lstValues", 110, 260, 3530, 10300, 1500, RowSourceType="Value List",
             ColumnCount=3, BoundColumn=1, ColumnWidths="0;8000;2100", AfterUpdate=EVENT)
        label("lblValue", "Значение выбранной характеристики", 260, 5130, 5080)
        text("Value", 260, 5450, 5080, AfterUpdate=EVENT, BeforeUpdate=EVENT)
        button("Copy", "Скопировать из предыдущей партии", 5500, 5400, 5060)
        button("Clear", "Очистить черновик значений", 5500, 5890, 5060)
        label("lblReceipt", "Проверьте значения по новому паспорту перед сохранением.", 260, 6400, 10300, 520)
        button("ReceiptSave", "Сохранить позицию", 4660, 6990, 3360)
        button("ReceiptClose", "Закрыть", 8160, 6990, 2400)
    return rows


def parent(p, shared):
    active = p.active()
    shared.require(active and active["version"] in ("1.4", "1.6"), "Нужна активная принятая 1.6 или 1.4.")
    snap = active["snapshot"]
    path, checksum = p.origin(snap, shared.no_live)
    src = p.source / snap
    shared.require(path == p.folder(active["version"]) / DB and p.tests == ROOT / "test_copies"
                   and p.tests.resolve() == p.tests and not shared.main.differences(snap),
                   "Не подтверждены эталон, папка test_copies или исходники (пункт 5).")
    contents = {form: shared.batch.normalize((src / "Forms" / (form + ".cls")).read_text(encoding="utf-8-sig"))
                for form in (F0, F1)}
    return active, path, checksum, contents, shared.rm.tree_hash(src)


def edit(app, old, target, shared):
    from layout import detail_section, optional, put, rgb

    for form in (F0, F1):
        phase("Конструктор " + form)
        app.DoCmd.OpenForm(form, 1)
        f = app.Forms.Item(form)
        shared.match_code(shared.batch.read_module(f.Module), old[form], "Исходный " + form)
        if form == F0:
            for idx in range(int(f.Controls.Count)):
                ctl = f.Controls.Item(idx)
                put(ctl, "Visible", False)
            del ctl
            for key, value in dict(RecordSource="", OnCurrent="", BeforeUpdate="", AfterUpdate="", OnError="",
                                   OrderBy="", Filter="", FilterOn=False, OrderByOn=False,
                                   RecordSelectors=False, NavigationButtons=False, Caption="Карточки ГСО",
                                   ScrollBars=2).items():
                put(f, key, value)
        put(f, "OnLoad", EVENT)
        put(f, "OnTimer", EVENT)
        put(f, "OnUnload", EVENT)
        put(f, "TimerInterval", 0)
        put(f, "Width", max(11000, int(f.Width)))
        detail = detail_section(f)
        if form == F0:
            put(detail, "Height", max(6900, int(detail.Height)))
            optional(detail, "BackColor", rgb("EAF3FC"))
        else:
            put(detail, "Height", max(7550, int(detail.Height)))
        del detail
        for key, kind, box, props in controls(form):
            ctl = app.CreateControl(form, kind, 0, "", "", *box)
            for prop, value in dict(Name=key, Visible=(form == F0), **props).items():
                put(ctl, prop, value)
            optional(ctl, "FontName", "Calibri")
            optional(ctl, "FontSize", 11)
            if kind in (100, 104):
                optional(ctl, "ForeColor", rgb("15456F"))
            if kind == 104:
                optional(ctl, "BackColor", rgb("D8E9FA"))
            if key == "cboFind17":
                put(ctl, "TabIndex", 0)
            del ctl
        module = f.Module
        module.DeleteLines(1, int(module.CountOfLines))
        module.InsertLines(1, target[form].replace("\n", "\r\n"))
        shared.match_code(shared.batch.read_module(module), target[form], "VBA " + form)
        del module, f
        app.DoCmd.Close(2, form, 1)
    if not shared.batch.compiled_state(app):
        shared.batch.run_compiler(app, {})
    shared.require(shared.batch.compiled_state(app), "Не подтверждена компиляция VBA.")


def audit(app):
    db = app.CurrentDb()
    result = {}
    num = "Trim(Nz([Номер ГСО],''))"
    mark = "Trim(Nz([Обозначение СО],''))"
    for name, expr, where in (
        ("duplicate_number_groups", num, f"Len({num})>0"),
        ("duplicate_no_number_mark_groups", mark, f"Len({num})=0 AND Len({mark})>0"),
    ):
        rs = db.OpenRecordset(f"SELECT {expr} AS [AuditKey], Count(*) AS [Rows] FROM {TABLE} "
                              f"WHERE {where} GROUP BY {expr} HAVING Count(*)>1;", 4)
        count = 0
        try:
            while not rs.EOF:
                count += 1
                rs.MoveNext()
        finally:
            rs.Close()
        result[name] = count
    return result


def smoke(app, shared):
    counts = audit(app)
    phase("Открываю F0 и новый F1 без записи")
    for name in (F0, F1):
        if name == F0:
            app.DoCmd.OpenForm(name)
        else:
            app.DoCmd.OpenForm(name, 0, "", "", 0, 0, "GSO_NEW")
        f = app.Forms.Item(name)
        ctl = f.Controls.Item("cboFind17")
        shared.require(not f.RecordSource and not f.Dirty and ctl.Visible and int(ctl.ColumnCount) == 4
                       and ctl.LimitToList and ctl.OnNotInList == EVENT and int(ctl.ListCount) >= 0,
                       "Не подтверждена работа чистого черновика и списка " + name)
        if name == F0:
            shared.require(f.Controls.Item("txtCardNo17").Locked and not f.Controls.Item("cmdSave17").Enabled,
                           "Карточка открылась в режиме редактирования.")
            # Проверка доступа к таблице с открытым читающим курсором поиска.
            # Проверочная копия отдельная; здесь ничего не добавляем и не редактируем.
            db = app.CurrentDb()
            reader = db.OpenRecordset(ROWS, 4)
            try:
                writer = db.OpenRecordset("SELECT * FROM " + TABLE, 2)
                try:
                    shared.require(bool(writer.Updatable),
                                   "Таблица ГСО недоступна на запись при открытом поиске.")
                finally:
                    writer.Close()
            finally:
                reader.Close()
            del reader, writer, db
        del ctl, f
        app.DoCmd.Close(2, name, 2)
    shared.require(shared.batch.compiled_state(app), "После открытия не подтверждена компиляция.")
    return counts


def verify(raw, template, src, dest, changes, shared):
    rm = shared.rm
    expected, observed = dest / "expected", dest / "observed"
    shutil.copytree(src, expected)
    with redirect_stdout(StringIO()):
        shared.prepare(raw, observed)
    for name, body in changes.items():
        (expected / "Forms" / (name + ".cls")).write_text(body + "\n", encoding="utf-8")
    wanted, actual = rm.inventory(expected), rm.inventory(observed)
    shared.require(wanted.keys() == actual.keys(), "Изменился набор файлов VBA/SQL.")
    for key in wanted:
        if key.endswith(".sql"):
            continue
        shared.match_code(rm.text_of(actual[key]), rm.text_of(wanted[key]), key)
        shutil.copyfile(actual[key], wanted[key])
    return rm.verify_export(raw, template, expected, dest / "verified", stage="Base_GSO 1.7 CHECK",
                            changed=["Forms/" + name + ".cls" for name in changes])


def build_clean(p, info, shared, dispatch, temp):
    active, original, digest, old, tree = info
    snap = active["snapshot"]
    rm, batch = shared.rm, shared.batch
    target = {F0: batch.normalize(card_code()), F1: batch.normalize(receipt_code(old[F1]))}
    stage, check, before, after = [temp / name for name in ("stage.accdb", "verify.accdb", "before.accdb", "after.accdb")]
    rm.copy_checked(original, stage, digest)
    shared.session(stage, dispatch, lambda app: edit(app, old, target, shared), save=True)
    new_hash = rm.closed_hash(stage)
    rm.copy_checked(stage, check, new_hash)
    counts = shared.session(check, dispatch, lambda app: smoke(app, shared))
    rm.copy_checked(original, before, digest)
    rm.copy_checked(stage, after, new_hash)
    base_raw, new_raw = temp / "base_raw", temp / "check_raw"
    phase("Сверяю структуру, данные всех таблиц и исходники")
    original_rows = rm.inspect_copy(before, base_raw, dispatch, compiled=True)
    new_rows = rm.inspect_copy(after, new_raw, dispatch, compiled=True)
    shared.require(original_rows == new_rows and len(new_rows) == 11, "Изменились данные таблиц.")
    template, src = p.exports / snap, p.source / snap
    prev = verify(base_raw, template, src, temp / "previous", {}, shared)
    count = verify(new_raw, template, src, temp / "current", target, shared)
    shared.require(prev == count == 21 and parent(p, shared) == info, "Не подтверждён набор исходников или эталон.")
    report = dict(parent=active["version"], snapshot=snap, tables_checked=len(new_rows), files_checked=count,
                  changed_forms=list(target), database_sha256=new_hash, source_sha256=tree,
                  audit=counts, vba_sha256=VBA_HASHES)
    return stage, new_raw, temp / "current" / "verified", report


def build(p, info, shared, dispatch):
    rm = shared.rm
    trial = p.tests / datetime.now().strftime("GSO17_" + rm.STAMP)
    trial.mkdir(parents=True, exist_ok=False)
    print("Тестовая папка:", trial, flush=True)
    with shared.scratch(trial, "_build_") as temp:
        stage, _, _, report = build_clean(p, info, shared, dispatch, temp)
        digest = report["database_sha256"]
        rm.copy_checked(stage, trial / CHECK, digest)
        rm.save_json(trial / "report_17.json", dict(report, status="check_only", check_sha256=digest))
    counts = report["audit"]
    print("Групп повторяющихся номеров:", counts["duplicate_number_groups"])
    print("Групп повторяющихся обозначений у карточек без номера:", counts["duplicate_no_number_mark_groups"])
    print("Сверка: 11 таблиц без изменений, 21 файл VBA/SQL. Релиз не создан.")
    print("Откройте для ручной проверки только:", trial / CHECK)


def accept(p, info, shared, dispatch):
    initial, base, digest, old, _ = info
    rm, batch = shared.rm, shared.batch
    shared.require(not p.folder(RELEASE).exists(), "Релиз 1.7 уже существует. Перезапись запрещена.")
    lock = p.releases / ".accept.lock"
    lock.mkdir()
    try:
        shared.require(parent(p, shared) == info, "Основа изменилась после подтверждения.")
        stamp = datetime.now().strftime(rm.STAMP)
        with shared.scratch(p.tests, "_release17_") as temp:
            print(f"Пересобираю чистый релиз из {initial['version']}. Файлы CHECK не используются.", flush=True)
            stage, raw, source, report = build_clean(p, info, shared, dispatch, temp)
            new_hash = report["database_sha256"]
            backup, release = temp / "backup", temp / "release"
            backup.mkdir()
            release.mkdir()
            rm.copy_checked(base, backup / DB, digest)
            rm.copy_checked(stage, release / DB, new_hash)
            manifest = rm.read(raw / "manifest.json")
            manifest["release"] = RELEASE
            rm.save_json(raw / "manifest.json", manifest)
            with redirect_stdout(StringIO()):
                shared.prepare(raw, temp / "repeat")
            shared.require(rm.tree_hash(source) == rm.tree_hash(temp / "repeat"), "Новый эталон не подтверждён.")
            rm.save_json(release / "batch_report.json", dict(report, status="verified_clean", verifier="GSO_17"))
            meta = dict(version=RELEASE, snapshot=stamp, parent_snapshot=initial["snapshot"],
                        parent_version=initial["version"], description="Карточки ГСО и приход партий",
                        validator="GSO_17", accepted_at=datetime.now().isoformat(timespec="seconds"),
                        batch="REBUILT_" + initial["version"], confirmed_by_user=True,
                        database_sha256=new_hash, built_sha256=new_hash, parent_sha256=digest,
                        export_sha256=rm.tree_hash(raw), source_sha256=rm.tree_hash(source),
                        report_sha256=batch.digest(release / "batch_report.json").hex(),
                        tables_checked=report["tables_checked"], files_checked=report["files_checked"])
            rm.save_json(release / "release.json", meta)
            pointer = temp / "active.json"
            rm.save_json(pointer, dict(version=RELEASE, snapshot=stamp,
                                      metadata_sha256=batch.digest(release / "release.json").hex()))
            # Повторно проверяем точные VBA-файлы и неизменность источника перед переключением.
            card_code()
            receipt_code(old[F1])
            shared.require(parent(p, shared) == info and rm.closed_hash(release / DB) == new_hash
                           and rm.closed_hash(backup / DB) == digest, "Основа или копии изменились до принятия.")
            rm.publish(p, RELEASE, stamp, [backup, source, raw, release], pointer, initial)
    finally:
        lock.rmdir()
    try:
        shared.require(p.active()["snapshot"] == stamp and shared.main.initial_snapshot() == stamp
                       and p.origin(stamp, shared.no_live) == (p.folder(RELEASE) / DB, new_hash)
                       and not shared.main.differences(stamp), "Не совпали снимок, база или исходники.")
    except Exception as exc:
        raise RuntimeError(f"Релиз опубликован, но контроль не пройден. Не повторяйте принятие: {exc}") from exc
    print("Принята Base_GSO 1.7. Снимок:", stamp)
    print("Обычный main.py → 5: 21 файл, ноль различий. Рабочая база не заменена.")
    return stamp


def run():
    sys.path.insert(0, str(ROOT / "GSO_14"))
    import main_14 as shared
    p = shared.load_manager()
    info = parent(p, shared)
    print(f"Base_GSO 1.7 | Карточки и приход | Сборщик 4 | Основа {info[0]['version']}")
    print("Активный снимок:", info[0]["snapshot"])
    print("6. Собрать отдельную тестовую копию F0 и F1")
    print("10. Принять 1.7 из заново собранной чистой копии")
    choice = input("Команда (Enter = выход): ").strip()
    if choice == "6":
        print("Закройте Access. Рабочая база и релизы не изменяются.")
        if input("Введите ТЕСТ (Enter = отмена): ").strip().upper() == "ТЕСТ":
            build(p, info, shared, shared.main.dispatch())
    elif choice == "10":
        print("Закройте Access. Будут созданы резервная копия основы и чистый релиз 1.7.")
        print("Подтверждайте только если проверили сборщик 3 (или 4) на указанной активной основе.")
        if input("Введите ПРИНЯТЬ 1.7 (Enter = отмена): ").strip().upper() == "ПРИНЯТЬ 1.7":
            accept(p, info, shared, shared.main.dispatch())


if __name__ == "__main__":
    try:
        run()
    except (Exception, KeyboardInterrupt) as exc:
        sys.exit(f"Остановка: {exc or 'отмена'}. Не открывайте промежуточные файлы.")
