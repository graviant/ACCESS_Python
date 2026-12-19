"""F0 с черновиком. Проверка и принятие чистой копии версии 1.6."""
import sys
from datetime import datetime
from hashlib import sha256
from pathlib import Path

HERE=Path(__file__).resolve().parent
ROOT=HERE.parent
sys.path.insert(0,str(ROOT/"GSO_15"))
import main_15 as previous
from main_15 import (F0, FIELD, LABEL, DB, CHECK, REL, ROWS, EVENT, area,
                     load_manager, match_code, parent, phase, put, require, scratch,
                     session)

RELEASE="1.6"
VBA_SHA256="ca32cfdb449f0118a0376a987812580aa128a38ac319a040cce1568dd2659f84"


def edit(app, old, body):
    with phase("F0: конструктор и сверка основы"):
        app.DoCmd.OpenForm(F0,1)
        f=app.Forms.Item(F0)
        match_code(batch.read_module(f.Module),old,"Основа F0")
    with phase("F0: отвязка полей, черновик"):
        for key,value in dict(RecordSource="",OnCurrent="",OnLoad=EVENT,OnTimer=EVENT,TimerInterval=0,
                              NavigationButtons=False,RecordSelectors=False,
                              Caption="Новый ГСО",OrderBy="",Filter="").items():
            put(f,key,value)
        put(f.Controls.Item("Label8"),"Caption","Новый ГСО")
        for field,label,caption in (
                ("txtGsoName","Наименование СО_Label","Наименование СО *"),
                ("txtGsoMark","Обозначение СО_Label","Обозначение СО *")):
            ctl=f.Controls.Item(field)
            for key,value in dict(ControlSource="",Locked=True,DefaultValue="").items():
                put(ctl,key,value)
            put(f.Controls.Item(label),"Caption",caption)
        hidden=f.Controls.Item("ID")
        put(hidden,"ControlSource","")
        put(hidden,"Visible",False)
        put(hidden,"TabStop",False)
        del hidden,ctl
    with phase("F0: редактируемый список номеров"):
        ctl=f.Controls.Item(FIELD)
        label=f.Controls.Item(LABEL)
        require(int(ctl.ControlType)==109,"Не подтверждён исходный тип поля номера.")
        box,label_box=area(ctl),area(label)
        section,font,size=int(ctl.Section),str(ctl.FontName),int(ctl.FontSize)
        del ctl,label
        app.DeleteControl(F0,LABEL)
        app.DeleteControl(F0,FIELD)
        ctl=app.CreateControl(F0,111,section,"","",*box)
        for key,value in dict(Name=FIELD,RowSourceType="Table/Query",RowSource=ROWS,
                              ColumnCount=1,BoundColumn=1,ListRows=12,LimitToList=False,
                              AutoExpand=False,Locked=False,FontName=font,FontSize=size,TabIndex=0,
                              OnChange=EVENT,OnEnter=EVENT,AfterUpdate=EVENT).items():
            put(ctl,key,value)
        label=app.CreateControl(F0,100,section,FIELD,"",*label_box)
        for key,value in dict(Name=LABEL,Caption="Номер ГСО *",FontName=font,FontSize=size).items():
            put(label,key,value)
        del ctl,label
    with phase("F0: предварительный список и кнопки"):
        for idx,key in enumerate((FIELD,"txtGsoMark","txtGsoName","cmbChar","cmdAddChar","lstChars")):
            put(f.Controls.Item(key),"TabIndex",idx)
        for name,value in dict(RowSource="",OnClick="",OnKeyDown="",MultiSelect=0,Enabled=False).items():
            put(f.Controls.Item("lstChars"),name,value)
        put(f.Controls.Item("Label12"),"Caption","Выбранные характеристики (черновик)")
        put(f.Controls.Item("cmbChar"),"Enabled",False)
        for key,value in dict(Caption="Добавить",OnClick=EVENT,Enabled=False).items():
            put(f.Controls.Item("cmdAddChar"),key,value)
        for name,title,x,w in (("cmdRemoveChar","Убрать из списка",225,2100),
                               ("cmdSaveCard","Сохранить ГСО",3480,1850),
                               ("cmdCancelCard","Отмена",5440,1540)):
            ctl=app.CreateControl(F0,104,section,"","",x,5030,w,530)
            for key,value in dict(Name=name,Caption=title,OnClick=EVENT,FontName=font,FontSize=size,
                                  Enabled=(name=="cmdCancelCard")).items():
                put(ctl,key,value)
        del ctl
    with phase("F0: запись VBA"):
        module=f.Module
        module.DeleteLines(1,int(module.CountOfLines))
        module.InsertLines(1,body.replace("\n","\r\n"))
        match_code(batch.read_module(module),body,"F0 после записи")
        del module,f
        app.DoCmd.Close(2,F0,1)
    if not batch.compiled_state(app):
        batch.run_compiler(app,{})
    require(batch.compiled_state(app),"Не подтверждена компиляция.")


def smoke(app):
    require(batch.compiled_state(app),"После открытия IsCompiled=False.")
    app.DoCmd.OpenForm(F0,0)
    f=app.Forms.Item(F0)
    c=f.Controls
    require(not f.RecordSource and not f.Dirty and c.Item("lstChars").ListCount==0,
            "Не подтверждён пустой несвязанный черновик.")
    for key in (FIELD,"txtGsoName","txtGsoMark"):
        require(not c.Item(key).ControlSource and bool(c.Item(key).Locked)==(key!=FIELD),
                f"Некорректная блокировка поля: {key}")
    for key in ("cmbChar","lstChars","cmdAddChar","cmdRemoveChar","cmdSaveCard","cmdCancelCard"):
        require(bool(c.Item(key).Enabled)==(key=="cmdCancelCard"),f"Некорректная блокировка: {key}")
    n=c.Item(FIELD)
    require(n.AfterUpdate==EVENT and n.OnChange==EVENT and not n.LimitToList and not n.AutoExpand
            and f.OnTimer==EVENT and f.OnLoad==EVENT,"Не подтверждены события F0.")
    for key in ("cmdAddChar","cmdRemoveChar","cmdSaveCard","cmdCancelCard"):
        require(c.Item(key).OnClick==EVENT,f"Не назначено событие: {key}")
    print(f"Открыт пустой черновик. Номеров в списке: {n.ListCount}",flush=True)
    del n,c,f
    app.DoCmd.Close(2,F0,2)


def card_code():
    vba=(HERE/"card.vba").read_text(encoding="utf-8-sig")
    require(sha256(vba.encode()).hexdigest()==VBA_SHA256,
            "card.vba отличается от проверенного пакета. Восстановите файл из архива.")
    return batch.normalize(vba)


def build_clean(p, info, dispatch, temp, body):
    active,base,digest,old,_=info
    snap=active["snapshot"]
    template=p.exports/snap
    stage,check=temp/"stage.accdb",temp/"verify.accdb"
    rm.copy_checked(base,stage,digest)
    session(stage,dispatch,lambda a:edit(a,old,body),save=True)
    new_hash=rm.closed_hash(stage)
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
    prev,_=previous.verify_readback(ref,template,p.source/snap,temp/"prev","Основа 1.4")
    count,case_diff=previous.verify_readback(out,template,p.source/snap,temp/"card","Тест F0",new=body)
    require(prev==count==21 and parent(p)==info and card_code()==body
            and rm.closed_hash(stage)==new_hash,"Не подтверждён снимок 1.4, пакет или состав исходников.")
    report=dict(snapshot=snap,tables_checked=len(a),files_checked=count,changed_form=F0,
                database_sha256=new_hash,vba_sha256=VBA_SHA256,case_only=case_diff)
    return stage,out,temp/"card"/"source",report


def build(p, info, dispatch):
    trial=p.tests/datetime.now().strftime("DRAFT16_"+rm.STAMP)
    trial.mkdir(parents=True,exist_ok=False)
    print("Каталог теста:",trial,flush=True)
    body=card_code()
    try:
        with scratch(trial,"_build_") as temp:
            stage,_,_,report=build_clean(p,info,dispatch,temp,body)
            new_hash=report["database_sha256"]
            rm.copy_checked(stage,trial/CHECK,new_hash)
            rm.save_json(trial/"draft_report.json",dict(report,status="check_only",check_sha256=new_hash))
    finally:
        # Общий сборщик создаёт диагностику; помечаем её именем текущего пакета.
        report=trial/"menu_error.txt"
        if report.is_file():
            try:
                report.rename(trial/"draft_error.txt")
                print("Диагностика F0:",trial/"draft_error.txt",flush=True)
            except OSError:
                pass
    print("Сборка проверена: 11 таблиц без изменений, 21 файл VBA/SQL. Релиз не создан.")
    print("Для ручного теста откройте только:",trial/CHECK)
    return trial


def accept(p,info,dispatch):
    initial,base,digest,_,_=info
    require(not p.folder(RELEASE).exists(),"Релиз 1.6 уже существует. Перезапись запрещена.")
    lock=p.releases/".accept.lock"
    lock.mkdir()
    stamp=datetime.now().strftime(rm.STAMP)
    try:
        require(parent(p)==info,"Основа изменилась после подтверждения.")
        body=card_code()
        with scratch(p.tests,"_release16_") as temp:
            print("Пересобираю чистый релиз из 1.4. Файлы CHECK не используются.",flush=True)
            stage,raw,source,report=build_clean(p,info,dispatch,temp,body)
            new_hash=report["database_sha256"]
            backup,release=temp/"backup",temp/"release"
            backup.mkdir()
            release.mkdir()
            rm.copy_checked(base,backup/DB,digest)
            rm.copy_checked(stage,release/DB,new_hash)
            manifest=rm.read(raw/"manifest.json")
            manifest["release"]=RELEASE
            rm.save_json(raw/"manifest.json",manifest)
            previous.prepare(raw,temp/"repeat")
            require(rm.tree_hash(source)==rm.tree_hash(temp/"repeat"),"Новый эталон не подтверждён.")
            rm.save_json(release/"batch_report.json",dict(report,status="verified_clean",verifier="GSO_16"))
            meta=dict(version=RELEASE,snapshot=stamp,parent_snapshot=initial["snapshot"],parent_version="1.4",
                      description="F0: черновик, проверка дублей, подстановка характеристик, единое сохранение",
                      validator="GSO_16",accepted_at=datetime.now().isoformat(timespec="seconds"),
                      batch="REBUILT_1.4",confirmed_by_user=True,database_sha256=new_hash,built_sha256=new_hash,
                      parent_sha256=digest,export_sha256=rm.tree_hash(raw),source_sha256=rm.tree_hash(source),
                      report_sha256=batch.digest(release/"batch_report.json").hex(),
                      tables_checked=report["tables_checked"],files_checked=report["files_checked"])
            rm.save_json(release/"release.json",meta)
            pointer=temp/"active.json"
            rm.save_json(pointer,dict(version=RELEASE,snapshot=stamp,
                                      metadata_sha256=batch.digest(release/"release.json").hex()))
            require(parent(p)==info and card_code()==body and
                    rm.closed_hash(release/DB)==new_hash and rm.closed_hash(backup/DB)==digest,
                    "Основа, пакет или файлы изменились перед принятием.")
            rm.publish(p,RELEASE,stamp,[backup,source,raw,release],pointer,initial)
    finally:
        lock.rmdir()
    require(p.active()["snapshot"]==stamp and previous.main.initial_snapshot()==stamp and
            p.origin(stamp,previous.no_live)==(p.folder(RELEASE)/DB,new_hash) and
            not previous.main.differences(stamp),
            "Релиз опубликован, но контроль нового снимка не пройден. Не повторяйте принятие.")
    print("Принята Base_GSO 1.6. Снимок:",stamp)
    print("Обычный main.py → 5: 21 файл, ноль различий. Рабочая база не заменена.")
    return stamp


def run():
    global batch,rm
    import main_14 as shared
    p=load_manager()
    previous.main,previous.batch,previous.rm,previous.prepare=shared.main,shared.batch,shared.rm,shared.prepare
    batch,rm=shared.batch,shared.rm
    require(hasattr(previous,"verify_readback"),"Нужен GSO_15/main_15.py, сборщик 2.")
    info=parent(p)
    print("Base_GSO 1.6 | Черновик карточки F0 | Сборщик 3")
    print("Активная основа:",info[0]["snapshot"])
    print("6. Собрать отдельную тестовую копию F0")
    print("10. Принять 1.6 из заново собранной чистой копии")
    choice=input("Команда (Enter = выход): ").strip()
    if choice=="6":
        print("Закройте Access. Рабочая база не будет открыта.")
        if input("Введите ТЕСТ (Enter = отмена): ").strip().upper()=="ТЕСТ":
            build(p,info,shared.main.dispatch())
    elif choice=="10":
        print("Закройте Access. Будут созданы резервная копия 1.4 и релиз 1.6. CHECK и рабочая база не открываются.")
        if input("Проверили F0? Введите ПРИНЯТЬ 1.6 (Enter = отмена): ").strip().upper()=="ПРИНЯТЬ 1.6":
            accept(p,info,shared.main.dispatch())


if __name__=="__main__":
    try:
        run()
    except (Exception,KeyboardInterrupt) as exc:
        sys.exit(f"Остановка: {exc or 'отмена'}. Не открывайте промежуточные файлы.")
