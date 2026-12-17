"""Макет F5. Размеры в пикселях при 96 dpi, для Access переводятся в твипы."""
from pathlib import Path
from contextlib import contextmanager

HERE = Path(__file__).resolve().parent
MENU = "F5_Main_Menu"
WIDTH, HEIGHT = 840, 472
NAVY, BLUE, GREY = "113F69", "155B96", "405F7D"
BG, WHITE = "EAF3FC", "FFFFFF"
EVENT = "[Event Procedure]"


def controls():
    rows = []

    def add(name, text, x, y, w, h, pts, fg=NAVY, bg=BG, bold=False, align=1, icon="", tip=""):
        rows.append(dict(name=name, text=text, box=(x,y,w,h), size=pts, fg=fg, bg=bg,
                         bold=bold, align=align, icon=icon, tip=tip))

    add("lblTitle", "Учёт ГСО", 22, 8, 220, 42, 21, bold=True)
    add("lblDate", "Сегодня", 580, 17, 238, 28, 12, BLUE, align=3)
    for i, (key, title, fg, bg) in enumerate([
        ("Lots", "Партий с остатком", NAVY, WHITE),
        ("Units", "Упаковок всего", NAVY, WHITE),
        ("Soon", "Осталось 0–30 дней", "8A4A05", "FFF4D9"),
        ("Past", "Срок истёк", "A32A31", "FFECEE"),
    ]):
        x = 22 + 202*i
        add("lbl"+key, title, x, 55, 190, 23, 10, fg, bg, True, 2)
        add("cmd"+key, "?", x, 78, 190, 47, 19, fg, bg, True, 2, tip="Открыть список партий")
    add("lblInfo", "Расчёт остатков...", 22, 134, 605, 26, 10, BLUE,
        tip="Показать партии с неполными данными о сроке")
    add("cmdRefresh", "Обновить", 686, 132, 132, 29, 10, BLUE, "D8E9FA", True, 2)
    actions = [
        ("Find", "Найти ГСО", "Остатки и аттестованные значения"),
        ("Dates", "Проверить сроки", "Партии, у которых осталось до 30 дней"),
        ("Receipt", "Оформить приход", "Новый документ поставщика"),
        ("Write", "Списать ГСО", "Сначала выберите партию"),
        ("Journal", "Журнал приходов", "Ранее оформленные документы"),
        ("Add", "Добавить новый ГСО", "Карточка образца в справочнике"),
    ]
    for i, (key, name, tip) in enumerate(actions):
        x, y = 22 + (i % 2)*404, 177 + (i//2)*82
        add("cmd"+key, name, x, y, 392, 53, 13, NAVY, WHITE, True, 2, key, tip)
        add("lbl"+key, tip, x, y+55, 392, 23, 10, GREY, align=2)
    add("lblFoot", "Base_GSO   /   Главное меню", 22, 435, 445, 28, 10, GREY)
    add("cmdExit", "Выход", 665, 426, 153, 36, 11, NAVY, "D4E6FA", True, 2)
    return rows


def rgb(h):
    return int.from_bytes(bytes.fromhex(h), "little")


def put(obj, key, value):
    try:
        setattr(obj, key, value)
    except Exception as exc:
        try:
            obj.Properties.Item(key).Value = value
        except Exception:
            raise RuntimeError(f"Свойство {key}: {exc}") from exc


def optional(obj, key, value):
    try:
        put(obj, key, value)
    except RuntimeError:
        pass  # только декоративные свойства


@contextmanager
def phase(title):
    print(f"  F5: {title}...", flush=True)
    try:
        yield
    except Exception as exc:
        raise RuntimeError(f"F5, {title}: {exc}") from exc


def detail_section(form):
    """Section(Index) — индексируемое свойство Access, а не обычный метод."""
    failures = []
    try:
        ole = form._oleobj_
        import pythoncom
        from win32com.client import Dispatch
        dispid = ole.GetIDsOfNames(0, "Section")
        flags = pythoncom.DISPATCH_PROPERTYGET | pythoncom.DISPATCH_METHOD
        return Dispatch(ole.Invoke(dispid, 0, flags, True, 0))
    except Exception as exc:
        failures.append(f"IDispatch: {exc}")
    for key in ("Detail", "Detail0", "ОбластьДанных", "GetSection", "Section"):
        try:
            member = getattr(form,key)
            section = member(0) if key in ("GetSection","Section") else member
            int(section.Height)  # не вернуть одноимённый метод или элемент другого типа
            return section
        except Exception as exc:
            failures.append(f"{key}: {exc}")
    raise RuntimeError("Не получена область данных (Detail / Section(0)): " + "; ".join(failures))


def create_menu(app, body, batch):
    with phase("CreateForm и имя объекта"):
        form = app.CreateForm()
        name = form.Name
    with phase("свойства формы"):
        for field, value in dict(Caption="Учёт ГСО | Главное меню", DefaultView=0,
                             RecordSelectors=False, NavigationButtons=False,
                             DividingLines=False, AutoCenter=True, Width=WIDTH*15,
                             ScrollBars=3, HasModule=True).items():
            put(form, field, value)
        optional(form, "AutoResize", True)
        optional(form, "AllowDatasheetView", False)
    with phase("область данных (Detail)"):
        section = detail_section(form)
        put(section, "Height", HEIGHT*15)
        put(section, "BackColor", rgb(BG))
    print("  F5: создание элементов и загрузка пиктограмм...", flush=True)
    for item in controls():
        key = item["name"]
        is_button = key.startswith("cmd")
        try:
            ctl = app.CreateControl(name, 104 if is_button else 100, 0, "", "",
                                    *(v*15 for v in item["box"]))
            put(ctl,"Name",key)
            if is_button:
                optional(ctl,"UseTheme",False)
                optional(ctl,"HoverColor",rgb("CAE4FC"))
                optional(ctl,"PressedColor",rgb("B5D6F7"))
                optional(ctl,"BorderStyle",1)
                optional(ctl,"BorderColor",rgb("B4CEE6"))
                optional(ctl,"Shape",1)
            else:
                put(ctl,"BackStyle",1)
                put(ctl,"TextAlign",item["align"])
                optional(ctl,"BorderStyle",0)
            for field, value in dict(Caption=item["text"], FontName="Segoe UI", FontSize=item["size"],
                                     FontBold=item["bold"], BackColor=rgb(item["bg"]),
                                     ForeColor=rgb(item["fg"])).items():
                put(ctl,field,value)
            if item["icon"]:
                put(ctl,"PictureType",0)
                put(ctl,"Picture",str(HERE/"icons"/(item["icon"]+".bmp")))
                put(ctl,"PictureCaptionArrangement",5)
            if item["tip"]:
                put(ctl,"ControlTipText",item["tip"])
            if is_button or key=="lblInfo":
                put(ctl,"OnClick",EVENT)
            if key=="lblInfo":
                put(ctl,"FontUnderline",True)
        except Exception as exc:
            raise RuntimeError(f"Элемент F5 {key}: {exc}") from exc
    with phase("события загрузки и таймера"):
        put(form,"OnLoad",EVENT)
        put(form,"OnTimer",EVENT)
        put(form,"TimerInterval",60000)
    with phase("вставка и сверка модуля VBA"):
        module = form.Module
        count = int(module.CountOfLines)
        if count:
            module.DeleteLines(1,count)
        module.InsertLines(1,batch.normalize(body).replace("\n","\r\n"))
        batch.check_text(batch.read_module(module),body)
        del module, section, ctl, form
    with phase(f"сохранение {name}"):
        app.DoCmd.Save(2,name)
        app.DoCmd.Close(2,name,1)
    if name != MENU:
        with phase(f"переименование в {MENU}"):
            app.DoCmd.Rename(MENU,2,name)
    with phase("назначение стартовой формы (StartupForm)"):
        db=app.CurrentDb()
        props=db.Properties
        for i in range(props.Count):
            if props.Item(i).Name.lower()=="startupform":
                props.Item(i).Value=MENU
                break
        else:
            props.Append(db.CreateProperty("StartupForm",10,MENU))
        if db.Properties.Item("StartupForm").Value != MENU:
            raise RuntimeError("Access не сохранил стартовую форму.")
