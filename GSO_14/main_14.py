"""Base_GSO 1.4. Изолированная сборка меню и отдельное подтверждение.
Запуск: Run main_14.py из папки GSO_14 рядом с main.py.
"""
import gc
import re
import sys
import shutil
import time
import traceback
from contextlib import contextmanager, redirect_stdout
from datetime import datetime
from difflib import SequenceMatcher
from hashlib import sha256
from io import StringIO
from pathlib import Path
from tempfile import mkdtemp
from types import SimpleNamespace

from layout import HERE, MENU, EVENT, controls, create_menu

ROOT = HERE.parent
sys.path.insert(0, str(ROOT))
F1, F2 = "F1_Приход", "F2_GSO_Browser"
PARENT, RELEASE = "1.3", "1.4"
EXPECTED = {
    F1: "7edce318620c9c94330f63147162b27d3384eabb14db9437f5e7ee40cbb60a94",
    F2: "2a4ef4c13faaac5bade8fddf2c36e0cfbc81687b00c57eba0fe47b080ae7f603",
}
CHECK = "Base_GSO_CHECK.accdb"
NAME = "Base_GSO.accdb"
TEST = "Base_GSO_TEST.accdb"
LOG = "menu_report.json"
BUILDER = 4


def require(condition, message):
    if not condition:
        raise ValueError(message)


def load_manager():
    global main, batch, rm, Change, prepare
    require((ROOT/"main.py").is_file() and (ROOT/"release_manager.py").is_file(),
            "Распакуйте GSO_14 рядом с main.py и release_manager.py.")
    import main
    import build_test_copy as batch
    import release_manager as rm
    from compare_sources import Change
    from prepare_sources import prepare
    require(main.BASE == ROOT and hasattr(rm, "same_az_join") and batch.BUILD_VERSION == "VBA 1.3",
            "Нужен AccessManager VBA 1.3 с release_manager.py версии 1.3.1.")
    return main.project()


def no_live():
    raise ValueError("Рабочая база не используется.")


def texts():
    return {k: batch.normalize((HERE/"Forms"/(k+".cls")).read_text(encoding="utf-8-sig"))
            for k in (F1,F2,MENU)}


def package_hash():
    paths = [HERE/"main_14.py", HERE/"layout.py"]
    paths.extend(HERE/"Forms"/(k+".cls") for k in (F1,F2,MENU))
    paths.extend(HERE/"icons"/(c["icon"]+".bmp") for c in controls() if c["icon"])
    return sha256(b"".join(batch.digest(path) for path in paths)).hexdigest()


def basis(p):
    info = p.active()
    require(info and info["version"] == PARENT,
            "Сначала завершите принятие 1.3 (редакция 2) в обычном main.py. Нужен активный релиз 1.3.")
    snap=info["snapshot"]
    base, checksum=p.origin(snap,no_live)
    require(base==p.folder(PARENT)/NAME and not p.folder(RELEASE).exists(),
            "Проверьте основу 1.3. Перезапись релизов запрещена.")
    raw=p.exports/snap
    schema=rm.read(raw/"schema.json")
    require(len(rm.schema_key(schema)[0])==11, "Ожидалось 11 локальных таблиц.")
    require(not any(o["name"] in (MENU,"AutoExec") for o in rm.read(raw/"manifest.json")["objects"]),
            "Уже есть F5 или автозапуск. Проверьте конфигурацию.")
    require(not main.differences(snap), "Обнаружены правки source. Сохраните их отдельно, проверьте пункт 5.")
    source=p.source/snap
    for key, expected in EXPECTED.items():
        body=(source/"Forms"/(key+".cls")).read_text(encoding="utf-8-sig")
        require(sha256(batch.normalize(body).encode()).hexdigest()==expected,
                f"Другая редакция {key}. Нужна проверенная 1.3 с «Любые показатели».")
    require(p.tests==ROOT/"test_copies" and p.tests.resolve()==p.tests, "Нужна штатная папка test_copies.")
    return dict(active=info, parent=checksum, package=package_hash(), source=rm.tree_hash(source))


def changes(p, info):
    src=p.source/info["active"]["snapshot"]
    bodies=texts()
    return [Change("Forms/"+n+".cls",n,(src/"Forms"/(n+".cls")).read_text(encoding="utf-8-sig"),
                   bodies[n]) for n in (F1,F2)]


def release_frames(exc):
    # Не удерживать COM-ссылки в локальных переменных завершённых вызовов.
    seen=set()
    while exc is not None and id(exc) not in seen:
        seen.add(id(exc))
        if exc.__traceback__ is not None:
            traceback.clear_frames(exc.__traceback__)
        exc=exc.__cause__ or exc.__context__


def cleanup(temp):
    """Только что созданный каталог. Не удалять файл блокировки Access."""
    for delay in (0, .15, .35, .7, 1.3, 2.0):
        if delay:
            time.sleep(delay)
        try:
            if any(temp.rglob("*.laccdb")):
                reason="ещё есть файл блокировки Access"
                continue
            shutil.rmtree(temp)
            return
        except OSError as exc:
            if not temp.exists():
                return
            reason=str(exc)
    print(f"Предупреждение: временный каталог оставлен: {temp} ({reason}). "
          "Не открывайте его содержимое и не удаляйте файлы блокировки.", flush=True)


@contextmanager
def scratch(parent, prefix):
    # В Python 3.10 TemporaryDirectory при отказе unlink может повторно
    # вызвать rmtree для файла и замаскировать исходную ошибку WinError 267.
    temp=Path(mkdtemp(dir=parent, prefix=prefix))
    try:
        yield temp
    except BaseException as exc:
        print(f"Первичная ошибка: {type(exc).__name__}: {exc}", flush=True)
        release_frames(exc)
        if prefix=="_build_":
            report=parent/"menu_error.txt"
            try:
                with report.open("x",encoding="utf-8-sig") as out:
                    out.write(f"GSO 1.4, сборщик {BUILDER}\n")
                    traceback.print_exception(type(exc),exc,exc.__traceback__,file=out)
                print("Диагностика:",report,flush=True)
            except Exception as diagnostic:
                print("Не удалось записать диагностику:",diagnostic)
        raise
    finally:
        try:
            gc.collect()
            cleanup(temp)
        except Exception as secondary:
            print(f"Предупреждение при очистке {temp}: {secondary}",flush=True)


def session(path, dispatch, action, save=False):
    require(path.resolve().is_relative_to(ROOT/"test_copies") and path.name in ("stage.accdb","verify.accdb"),
            "Запрещено открывать исходный файл.")
    app=dispatch("Access.Application")
    try:
        app.Visible=True
        app.OpenCurrentDatabase(str(path),True)
        require(Path(app.CurrentProject.FullName).samefile(path), "Открыта другая база.")
        require(app.CurrentProject.IsTrusted, "Нужна доверенная изолированная подпапка test_copies.")
        result=action(app)
        require(Path(app.CurrentProject.FullName).samefile(path), "Изменился открытый файл.")
        app.Quit(1 if save else 2)
    except BaseException as exc:
        release_frames(exc)
        try:
            app.Quit(2)
        except Exception as secondary:
            print("Дополнительно: Access не подтвердил закрытие:",secondary,flush=True)
        raise
    finally:
        del app
        gc.collect()
    batch.wait_for_release(path)
    return result


VBA_TOKEN = re.compile(
    r'"(?:[^"\r\n]|"")*(?:"|$)|\[[^\]\r\n]*(?:\]|$)|\#[^#\r\n]*#|\x27.*$'
    r'|(?<!\w)(?i:Rem)(?=[ \t]|$).*$|(?P<ident>(?<!\w)[^\W\d]\w*)'
)


def vba_lines(text):
    """Сравниваем регистр только у идентификаторов и ключевых слов VBA."""
    return [VBA_TOKEN.sub(lambda t: t["ident"].lower() if t["ident"] is not None
                          else t[0], line) for line in batch.normalize(text).split("\n")]


def match_code(actual, expected, title):
    keys_a,keys_b=vba_lines(actual),vba_lines(expected)
    if keys_a==keys_b:
        return
    left=batch.normalize(actual).split("\n")
    right=batch.normalize(expected).split("\n")
    i=next((n for n,(a,b) in enumerate(zip(keys_a,keys_b)) if a!=b),min(len(left),len(right)))
    def excerpt(lines):
        return repr(lines[i][:160]) if i<len(lines) else "<конец модуля>"
    raise ValueError(f"{title}: различие в строке {i+1}. "
                     f"Ожидалось {excerpt(right)}, в Access {excerpt(left)}. "
                     f"Строк: ожидалось {len(right)}, получено {len(left)}.")


def f1_insertions(old,new):
    # Только три вставки ПЕРЕД имеющимися строками. Последнюю строку
    # старой формы используем как End Sub последней новой процедуры.
    a=batch.normalize(old).split("\n")
    b=batch.normalize(new).split("\n")
    current="Private Sub Form_Current()"
    load="Private Sub Form_Load()"
    anchor="    'Чтобы форма всегда начиналась в заблокированном состоянии"
    end="    Exit Sub"
    require(a[-1]==b[-1]=="End Sub" and a.count(current)==a.count(load)==1,
            "Не подтверждены границы процедур F1.")
    start=a.index(current)+1
    loading=a.index(load)+1
    marker=b.index(anchor,b.index(load)+1)
    tail=b.index("NewFailed:")-1
    require(b[tail]==end and b[marker-1]=="","Не подтверждены вставки F1.")
    blocks=[(len(a),b[tail:-1]), (loading+1,b[b.index(load)+1:marker-1]),
            (start+1,[b[b.index(current)+1]])]
    check=a.copy()
    for line,lines in blocks:
        require(1<=line<=len(a) and lines and lines[0].strip(),"Некорректный блок F1.")
        check[line-1:line-1]=lines
    require(check==b,"План записи F1 не соответствует пакету. Код не изменён.")
    return blocks


def write_f2(module, change):
    a,b=vba_lines(change.old),vba_lines(change.new)
    new=batch.normalize(change.new).split("\n")
    for op,i,j,k,l in reversed(SequenceMatcher(None,a,b,autojunk=False).get_opcodes()):
        if op=="equal":
            continue
        if op=="replace" and j-i==l-k==1 and new[k]:
            module.ReplaceLine(i+1,new[k])
            continue
        if j>i:
            module.DeleteLines(i+1,j-i)
        if l>k:
            module.InsertLines(i+1,"\r\n".join(new[k:l]))


def write_existing(app, change):
    name=change.name
    step="открытие в конструкторе"
    obj=module=None
    try:
        app.DoCmd.OpenForm(name,1)
        step="чтение модуля"
        obj=app.Forms.Item(name)
        require(obj.HasModule,"У формы нет модуля.")
        module=obj.Module
        match_code(batch.read_module(module),change.old,"Эталон")
        print(f"  {name}: исходный код совпадает, запись...",flush=True)
        step="запись VBA"
        if name==F1:
            for line,lines in f1_insertions(change.old,change.new):
                step=f"InsertLines перед строкой {line} ({len(lines)} строк)"
                print("   ",step,flush=True)
                module.InsertLines(line,"\r\n".join(lines))
        else:
            require(name==F2,"Неожиданная форма в пакете.")
            write_f2(module,change)
        step="контроль записанного VBA"
        match_code(batch.read_module(module),change.new,"После записи")
        obj=module=None
        step="сохранение и закрытие формы"
        app.DoCmd.Close(2,name,1)
        print(f"  {name}: сохранено.",flush=True)
    except Exception as exc:
        # При ошибке session завершит именно свой Access без сохранения.
        raise RuntimeError(f"{name}, {step}: {exc}") from exc
    finally:
        obj=module=None


def write_form_copy(path, edits, dispatch):
    def write(app):
        for change in edits:
            print("Сверка и запись:",change.name,flush=True)
            write_existing(app,change)
        print("Создаю F5, встраиваю шесть пиктограмм и назначаю стартовую форму...",flush=True)
        reader=SimpleNamespace(normalize=batch.normalize,read_module=batch.read_module,
                               check_text=lambda a,b: match_code(a,b,"F5 после вставки"))
        create_menu(app,texts()[MENU],reader)
        if not batch.compiled_state(app):
            batch.run_compiler(app,{})
        require(batch.compiled_state(app), "Нет подтверждения компиляции.")
    session(path,dispatch,write,save=True)


def check_start(app):
    require(batch.compiled_state(app),"После повторного открытия IsCompiled=False.")
    db=app.CurrentDb()
    require(db.Properties.Item("StartupForm").Value==MENU, "Не сохранилась стартовая форма.")
    require(app.CurrentProject.AllForms.Item(MENU).IsLoaded, "F5 не открылась при запуске.")
    f=app.Forms.Item(MENU)
    require(f.Visible and f.OnLoad==EVENT and f.OnTimer==EVENT,"Проверьте видимость или события меню.")
    for spec in controls():
        key=spec["name"]
        ctl=f.Controls.Item(key)
        if key.startswith("cmd") or key=="lblInfo":
            require(ctl.OnClick==EVENT,"Не назначено событие: "+key)
        if spec["icon"]:
            require(int(ctl.PictureType)==0 and int(ctl.PictureCaptionArrangement)==5,
                    "Не подтверждена пиктограмма "+key)
    counts=[str(f.Controls.Item(key).Caption) for key in ("cmdLots","cmdUnits","cmdSoon","cmdPast")]
    require(all(v.isdecimal() for v in counts),"Не рассчитаны показатели F5. Проверьте F2_2_GSO_List.")
    print("F5 открылась. Партии / упаковки / 0–30 дней / истёк:", " / ".join(counts))
    return counts


def verify(p, state, candidate, scratch, dispatch):
    """Проверяем ВСЕ объекты с единственным разрешённым добавлением и 11 таблиц."""
    snap=state["active"]["snapshot"]
    old=p.exports/snap
    ref=scratch/"reference"
    probe=scratch/"verify.accdb"
    exported=scratch/"export"
    expected=scratch/"expected"
    source=scratch/"source"
    base_copy=scratch/"before.accdb"
    digest=rm.closed_hash(candidate)
    rm.copy_checked(p.folder(PARENT)/NAME,base_copy,state["parent"])
    before=rm.inspect_copy(base_copy,ref,dispatch,compiled=False)
    rm.verify_export(ref,old,p.source/snap,scratch/"before_source")
    rm.copy_checked(candidate,probe,digest)
    totals=session(probe,dispatch,check_start)
    print("Контрольная выгрузка и сверка всех таблиц, связей, VBA и SQL...",flush=True)
    # На второй проверке работаем с исходным байтовым содержимым кандидата.
    probe2=scratch/"after.accdb"
    rm.copy_checked(candidate,probe2,digest)
    after=rm.inspect_copy(probe2,exported,dispatch,compiled=True)
    require(before==after and len(after)==11,"Данные отличаются от основы. Копия не прошла проверку.")
    # Единственная разница в перечне объектов: новая форма F5.
    model=scratch/"allowed"
    model.mkdir()
    info=rm.read(old/"manifest.json")
    info["objects"].append(dict(type="Forms",name=MENU,files=["Forms/obj_"+MENU+".txt"]))
    rm.save_json(model/"manifest.json",info)
    shutil.copyfile(old/"schema.json",model/"schema.json")
    reread=scratch/"from_access"
    with redirect_stdout(StringIO()):
        prepare(old,expected)
        prepare(exported,reread)
    vba_case=[]
    wanted=texts()
    for name,content in wanted.items():
        relative="Forms/"+name+".cls"
        actual=(reread/relative).read_text(encoding="utf-8-sig")
        match_code(actual,content,f"Выгрузка {name}")
        if batch.normalize(actual)!=batch.normalize(content):
            vba_case.append(relative)
            print(f"{name}: при выгрузке Access изменил только регистр VBA.",flush=True)
        # Эталон хранит проверенную выгрузку, включая регистр, который выбрал Access.
        shutil.copyfile(reread/relative,expected/relative)
    equiv=[]
    count=rm.verify_export(exported,model,expected,source,stage="меню 1.4",
                           changed=["Forms/"+n+".cls" for n in wanted],equivalent=equiv)
    require(count==21 and rm.closed_hash(candidate)==digest,"Неверный состав исходников или изменилась копия.")
    require(basis(p)==state,"Изменились пакет или основа 1.3.")
    print("Подтверждено: 11 таблиц без изменений, 21 файл VBA/SQL, автозапуск и компиляция.")
    return dict(counts=totals, equivalent=equiv, vba_case=vba_case, checksum=digest)


def build(p,state,dispatch):
    folder=p.tests/datetime.now().strftime("MENU14_"+rm.STAMP)
    folder.mkdir(parents=True,exist_ok=False)
    print("Каталог теста:",folder)
    with scratch(folder,"_build_") as temp:
        stage=temp/"stage.accdb"
        rm.copy_checked(p.folder(PARENT)/NAME,stage,state["parent"])
        write_form_copy(stage,changes(p,state),dispatch)
        result=verify(p,state,stage,temp,dispatch)
        rm.copy_checked(stage,folder/TEST,result["checksum"])
        rm.copy_checked(stage,folder/CHECK,result["checksum"])
        rm.save_json(folder/LOG,dict(state=state,result=result,build=folder.name,version=RELEASE))
    print("Откройте только:",folder/CHECK)
    print("Чистый кандидат оставьте закрытым:",folder/TEST)
    return folder


def candidates(p,state):
    result=[]
    for file in sorted(p.tests.glob("MENU14_*/"+LOG), reverse=True):
        try:
            folder=file.parent
            if not re.fullmatch("MENU14_"+rm.PATTERN,folder.name) or folder.resolve()!=folder:
                continue
            data=rm.read(file)
            if (data["state"]==state and data["build"]==folder.name and data["version"]==RELEASE
                    and rm.closed_hash(folder/TEST)==data["result"]["checksum"]):
                result.append(folder)
        except (ValueError, KeyError, OSError, TypeError):
            continue
    return result


def accept(p,state,folder,dispatch):
    require(folder in candidates(p,state),"Нет неизменённого кандидата. Повторите сборку.")
    selected=folder/TEST
    checksum=rm.closed_hash(selected)
    report_hash=batch.digest(folder/LOG).hex()
    stamp=datetime.now().strftime(rm.STAMP)
    initial=state["active"]
    lock=p.releases/".accept.lock"
    lock.mkdir()
    try:
        # Релиз и снимок создаются только при явном подтверждении, как в п. 10.
        with scratch(p.tests,"_menu14_") as temp:
            result=verify(p,state,selected,temp,dispatch)
            require(result["checksum"]==checksum, "Изменился выбранный файл.")
            backup,release=temp/"backup",temp/"release"
            backup.mkdir()
            release.mkdir()
            rm.copy_checked(p.folder(PARENT)/NAME,backup/NAME,state["parent"])
            rm.copy_checked(selected,release/NAME,checksum)
            rm.copy_checked(folder/LOG,release/"batch_report.json",report_hash)
            raw,source=temp/"export",temp/"source"
            info=rm.read(raw/"manifest.json")
            info["release"]=RELEASE
            rm.save_json(raw/"manifest.json",info)
            with redirect_stdout(StringIO()):
                prepare(raw,temp/"repeat")
            require(rm.tree_hash(source)==rm.tree_hash(temp/"repeat"),"Новый эталон не подтверждён.")
            meta=dict(version=RELEASE,description="F5: главное меню, показатели, автозапуск и навигация",
                      snapshot=stamp,parent_snapshot=initial["snapshot"],parent_version=PARENT,
                      validator="GSO_14 + 1.3.1",equivalent_sql=result["equivalent"],
                      vba_case=result["vba_case"],
                      accepted_at=datetime.now().isoformat(timespec="seconds"),batch=folder.name,
                      database_sha256=checksum,built_sha256=checksum,parent_sha256=state["parent"],
                      report_sha256=report_hash,export_sha256=rm.tree_hash(raw),source_sha256=rm.tree_hash(source),
                      tables_checked=11,files_checked=21,confirmed_by_user=True)
            rm.save_json(release/"release.json",meta)
            pointer=temp/"active.json"
            rm.save_json(pointer,dict(version=RELEASE,snapshot=stamp,
                                      metadata_sha256=batch.digest(release/"release.json").hex()))
            require(basis(p)==state and rm.closed_hash(selected)==checksum and
                    rm.closed_hash(release/NAME)==checksum and rm.closed_hash(backup/NAME)==state["parent"]
                    and batch.digest(folder/LOG).hex()==report_hash,"Файлы изменились перед принятием.")
            require(not main.differences(initial["snapshot"]), "Изменились исходники 1.3.")
            rm.publish(p,RELEASE,stamp,[backup,source,raw,release],pointer,initial)
    finally:
        lock.rmdir()
    require(p.active()["snapshot"]==stamp and main.initial_snapshot()==stamp
            and p.origin(stamp,no_live)==(p.folder(RELEASE)/NAME,checksum)
            and not main.differences(stamp),
            "Публикация завершена, но контроль нового снимка не пройден. Не повторяйте принятие.")
    print("Принята Base_GSO 1.4. Снимок:",stamp)
    print("Обычный main.py → 5: ожидается 21 файл и ноль различий. Рабочая база не заменена.")


def run():
    p=load_manager()
    require(not (p.releases/".accept.lock").exists(),"Дождитесь окончания принятия релиза.")
    print(f"Base_GSO 1.4 | Главное меню сотрудника | Сборщик {BUILDER}")
    state=basis(p)
    print("Основа 1.3:",state["active"]["snapshot"])
    print("6. Собрать новую копию с F5 и отдельный CHECK\n10. Принять 1.4 только ПОСЛЕ ручных испытаний")
    choice=input("Команда (Enter = выход): ").strip()
    if choice=="6":
        print("Открываются только отдельные доверенные копии в test_copies. Закройте Access.")
        if input("Введите ТЕСТ (Enter = отмена): ").strip().upper()=="ТЕСТ":
            build(p,state,main.dispatch())
    elif choice=="10":
        options=candidates(p,state)
        require(options,"Нет проверенных чистых сборок 1.4.")
        idx=main.pick([str(x/TEST) for x in options],"Номер проверенной сборки")
        if idx is None:
            return
        print("Будут созданы резервная копия 1.3, релиз 1.4 и новый активный снимок.")
        print("Основа:",options[idx]/TEST)
        if input("Проверили CHECK? Введите ПРИНЯТЬ 1.4 (Enter = отмена): ").strip().upper()=="ПРИНЯТЬ 1.4":
            accept(p,state,options[idx],main.dispatch())


if __name__=="__main__":
    try:
        run()
    except (Exception,KeyboardInterrupt) as exc:
        sys.exit(f"Остановка: {exc or 'отмена'}. Не открывайте промежуточные файлы.")
