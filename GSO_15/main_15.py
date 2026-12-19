"""Пробная F0 для принятой 1.4. Работает только с копиями; принятия нет."""
import sys
import shutil
from contextlib import contextmanager, redirect_stdout
from datetime import datetime
from hashlib import sha256
from io import StringIO
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0,str(ROOT/"GSO_14"))
from main_14 import load_manager, match_code, no_live, require, scratch, session
from layout import EVENT, put

F0 = "F0_GSO_Add_New"
FIELD = "txtGsoNo"
LABEL = "Номер ГСО_Label"
REL = Path("Forms")/(F0+".cls")
DB = "Base_GSO.accdb"
CHECK = "Base_GSO_CHECK.accdb"
BASELINE = "fb0e3a07a1a837e119af9b194a6a7e453ab47fb1d38d9c5e8b95dcaccd283323"
ROWS = ("SELECT DISTINCT [Номер ГСО] FROM [4_Номера и наименования СО] "
        "WHERE [Номер ГСО] Is Not Null AND Len(Trim([Номер ГСО])) > 0 ORDER BY [Номер ГСО];")


@contextmanager
def phase(title):
    print(title+"...",flush=True)
    try:
        yield
    except Exception as exc:
        raise RuntimeError(f"{title}: {exc}") from exc


def parent(p):
    active=p.active()
    require(active and active["version"]=="1.4","Нужна активная принятая Base_GSO 1.4.")
    snap=active["snapshot"]
    path,digest=p.origin(snap,no_live)
    require(path==p.folder("1.4")/DB and p.tests==ROOT/"test_copies" and p.tests.resolve()==p.tests,
            "Не подтверждены каталоги проекта.")
    require(not main.differences(snap),"В source уже есть изменения. Сначала проверьте пункт 5.")
    code=(p.source/snap/REL).read_text(encoding="utf-8-sig")
    require(sha256((batch.normalize(code)+"\n").encode()).hexdigest()==BASELINE,
            "Код F0 отличается от проверенной основы. Сборка остановлена.")
    return active, path, digest, code, rm.tree_hash(p.source/snap)


def new_body(old):
    marker="Option Explicit"
    require(old.count(marker)==1,"Не найден заголовок модуля F0.")
    head=old.replace(marker,marker+"\n\nPrivate mUpdatingNumbers As Boolean\n"
                     "Private mSuggestionWarned As Boolean",1)
    return batch.normalize(head)+"\n\n"+batch.normalize((HERE/"validation.vba").read_text(encoding="utf-8-sig"))


def area(obj):
    return [int(getattr(obj, key)) for key in ("Left","Top","Width","Height")]


def edit(app, old, new):
    with phase("F0: конструктор и сверка исходного VBA"):
        app.DoCmd.OpenForm(F0,1)
        f=app.Forms.Item(F0)
        require(f.HasModule,"У F0 нет модуля.")
        match_code(batch.read_module(f.Module),old,"Основа F0")
    with phase("F0: замена поля номера редактируемым списком"):
        number=f.Controls.Item(FIELD)
        label=f.Controls.Item(LABEL)
        require(str(number.ControlSource)=="Номер ГСО" and int(number.ControlType)==109,
                "Не подтверждён исходный тип поля номера.")
        box, label_box=area(number),area(label)
        section, tab=int(number.Section),int(number.TabIndex)
        font, size=str(number.FontName),int(number.FontSize)
        del number, label
        app.DeleteControl(F0,LABEL)
        app.DeleteControl(F0,FIELD)
        ctl=app.CreateControl(F0,111,section,"","",*box)
        for key,value in dict(Name=FIELD, ControlSource="Номер ГСО", RowSourceType="Table/Query",
                              RowSource=ROWS, ColumnCount=1, BoundColumn=1, ListRows=12,
                              LimitToList=False, AutoExpand=False,
                              FontName=font, FontSize=size, TabIndex=tab, Locked=True,
                              OnChange=EVENT, OnEnter=EVENT).items():
            put(ctl,key,value)
        label=app.CreateControl(F0,100,section,FIELD,"",*label_box)
        for key,value in dict(Name=LABEL, Caption="Номер ГСО *",FontName=font,FontSize=size).items():
            put(label,key,value)
        for name,title in (("Наименование СО_Label","Наименование СО *"),("Обозначение СО_Label","Обозначение СО *")):
            put(f.Controls.Item(name),"Caption",title)
        del ctl,label
    with phase("F0: события и запись VBA"):
        for key,val in dict(BeforeUpdate=EVENT,OnError=EVENT,OnTimer=EVENT,TimerInterval=0).items():
            put(f,key,val)
        module=f.Module
        count=int(module.CountOfLines)
        require(count>0,"Не прочитался модуль F0.")
        module.DeleteLines(1,count)
        module.InsertLines(1,new.replace("\n","\r\n"))
        match_code(batch.read_module(module),new,"F0 после записи")
        del module,f
        app.DoCmd.Close(2,F0,1)
    if not batch.compiled_state(app):
        batch.run_compiler(app,{})
    require(batch.compiled_state(app),"Не подтверждена компиляция.")


def smoke(app):
    # Только открыть, проверить связку и закрыть. Пробные записи не создаются.
    require(batch.compiled_state(app),"После открытия IsCompiled=False.")
    app.DoCmd.OpenForm(F0,0)
    f=app.Forms.Item(F0)
    ctl=f.Controls.Item(FIELD)
    require(f.NewRecord and not f.Dirty,"Форма не открылась на чистой новой карточке.")
    require(int(ctl.ControlType)==111 and not ctl.LimitToList and not ctl.AutoExpand
            and ctl.ControlSource=="Номер ГСО" and ctl.OnChange==EVENT and f.BeforeUpdate==EVENT
            and f.OnError==EVENT and f.OnTimer==EVENT,"Не подтверждена привязка поля или событий F0.")
    print(f"F0 открылась на новой карточке. Номеров в списке: {ctl.ListCount}",flush=True)
    del ctl,f
    app.DoCmd.Close(2,F0,2)


def verify_readback(raw, template, baseline, temp, stage, *, new=None):
    """Сверка VBA без учёта регистра имён; остальная проверка штатная."""
    extracted,expected=temp/"extracted",temp/"expected"
    temp.mkdir()
    with redirect_stdout(StringIO()):
        prepare(raw,extracted)
    shutil.copytree(baseline,expected)
    if new is not None:
        (expected/REL).write_text(new+"\n",encoding="utf-8",newline="\n")
    current=rm.inventory(extracted)
    target=rm.inventory(expected)
    require(current and current.keys()==target.keys(),f"{stage}: состав VBA и SQL отличается.")
    case_only=[]
    for key in sorted(target):
        if not key.startswith(("Forms/","Modules/","Reports/")):
            continue
        actual,wanted=rm.text_of(current[key]),rm.text_of(target[key])
        if batch.normalize(actual)==batch.normalize(wanted):
            continue
        match_code(actual,wanted,f"{stage}, {key}")
        case_only.append(key)
        print(f"  {stage}, {key}: отличается только регистр VBA.",flush=True)
        shutil.copyfile(current[key],target[key])
    count=rm.verify_export(raw,template,expected,temp/"source",stage=stage,
                           changed=[REL.as_posix()] if new is not None else [])
    return count,case_only


def build(p, info, dispatch):
    active,base,digest,old,src_hash=info
    snap=active["snapshot"]
    template=p.exports/snap
    trial=p.tests/datetime.now().strftime("CARD15_"+rm.STAMP)
    trial.mkdir(parents=True,exist_ok=False)
    print("Каталог теста:",trial,flush=True)
    new=new_body(old)
    with scratch(trial,"_build_") as temp:
        stage=temp/"stage.accdb"
        rm.copy_checked(base,stage,digest)
        session(stage,dispatch,lambda a:edit(a,old,new),save=True)
        new_hash=rm.closed_hash(stage)
        check=temp/"verify.accdb"
        rm.copy_checked(stage,check,new_hash)
        session(check,dispatch,smoke)
        before,after=temp/"before.accdb",temp/"after.accdb"
        rm.copy_checked(base,before,digest)
        rm.copy_checked(stage,after,new_hash)
        ref,out=temp/"base_export",temp/"new_export"
        print("Сверяю состав объектов и содержимое таблиц...",flush=True)
        a=rm.inspect_copy(before,ref,dispatch,compiled=True)
        b=rm.inspect_copy(after,out,dispatch,compiled=True)
        require(a==b and len(a)==11,"Изменились данные таблиц.")
        prev,case_base=verify_readback(ref,template,p.source/snap,temp/"prev","Основа 1.4")
        count,case_card=verify_readback(out,template,p.source/snap,temp/"card","Тест F0",new=new)
        require(prev==count==21 and parent(p)==info,"Не подтверждён снимок 1.4 или состав исходников.")
        rm.copy_checked(stage,trial/CHECK,new_hash)
        rm.save_json(trial/"card_report.json",dict(status="check_only",snapshot=snap,tables_checked=len(a),
                     files_checked=count,changed_form=F0,check_sha256=new_hash,source_hash=src_hash,
                     case_only=dict(parent=case_base,check=case_card)))
    print("Сборка проверена: 11 таблиц без изменений, 21 файл VBA/SQL. Релиз не создан.")
    print("Для ручного теста откройте только:",trial/CHECK)
    return trial


def run():
    global main,batch,rm,prepare
    import main_14 as shared
    p=load_manager()
    main,batch,rm,prepare=shared.main,shared.batch,shared.rm,shared.prepare
    info=parent(p)
    print("Base_GSO 1.5 | Проверка полей и дублей F0 | только CHECK | Сборщик 2")
    print("Активная основа:",info[0]["snapshot"])
    print("6. Собрать отдельную тестовую копию F0")
    if input("Команда (Enter = выход): ").strip()=="6":
        print("Закройте Access. Рабочая база не будет открыта.")
        if input("Введите ТЕСТ (Enter = отмена): ").strip().upper()=="ТЕСТ":
            build(p,info,main.dispatch())


if __name__=="__main__":
    try:
        run()
    except (Exception,KeyboardInterrupt) as exc:
        sys.exit(f"Остановка: {exc or 'отмена'}. Не открывайте промежуточные файлы.")
