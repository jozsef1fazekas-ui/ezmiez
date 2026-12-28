"""Ezmiez 1.0 desktop launcher. Python 3.10+, tkinter, openpyxl, lxml, pandas.
Run beside the project scripts. Optional Windows build: python ezmiez_gui.py --build
"""
from __future__ import annotations
import contextlib
from datetime import datetime
import math
import multiprocessing as mp
import os
from pathlib import Path
import runpy
import secrets
import shutil
import subprocess
import sys
import tempfile
import traceback
from types import SimpleNamespace
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from tkinter.scrolledtext import ScrolledText

HOME = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve().parent
WIDE = 'dcl_gen_from_wide(hvch_type).py'
BASIS = {'MSA4 · tűrés %':'tolerance', 'MSA4 · study %':'study', 'Régi · tűrés %':'legacy'}
SOURCES = ['Tracey Excel', 'Wide Excel (HVCH)', 'DCL-fájlok', 'DCL-mappa', 'Csoportosított DCL']
TIMES = {'Automatikus':'auto','Fájlnév':'filename','DCL fejléc':'header','Módosítás ideje':'mtime'}
MODES = ['Csak ellenőrzés', 'Közös céltartomány', 'Jellemzők kiválasztása']
NAVY, TEAL, PAPER, INK = '#122d45', '#00766c', '#f1f5f8', '#19364a'


class Stopped(BaseException):
    """User cancellation must pass through the generators’ per-folder Exception handlers."""
    pass


def number(text, percent=False):
    raw = str(text).strip().replace(',', '.')
    if percent:
        raw = raw.removesuffix('%')
    try:
        value = float(raw)
        if math.isfinite(value) and value > 0:
            return value
    except ValueError:
        pass
    raise ValueError('Adj meg pozitív számot. Például 5 vagy 1,70.')


def interval(lo, hi, rr, basis):
    a, b = number(lo, rr), number(hi, rr)
    if a >= b:
        raise ValueError('A felső határ legyen nagyobb az alsónál.')
    if rr and basis == 'study' and b >= 100:
        raise ValueError('A study felső határa legyen 100% alatt.')
    return a, b


def check_job(j):
    if not j.paths:
        raise ValueError('Adj hozzá legalább egy forrást.')
    if not j.output.strip():
        raise ValueError('Válassz célmappát.')
    if j.audit:
        if j.rr and number(j.limit, True) > 100:
            raise ValueError('Az R&R határa legfeljebb 100%.')
        if not j.rr and j.limit:
            number(j.limit)
        if j.mode:
            interval(j.low, j.high, j.rr, j.basis)
            if j.seed:
                int(j.seed)
    else:
        if not j.product or not j.tool or (j.rr and not j.product_id):
            raise ValueError('Töltsd ki a termék és a mérőeszköz adatait.')
        if any(s.startswith('=') or any(ord(c)<32 for c in s)
               for s in (j.product, j.tool, j.product_id)):
            raise ValueError('A fejléc mezőiben ne használj képletet vagy vezérlőjelet.')
        if not Path(j.template).is_file() or not Path(j.template).name.lower().endswith('.xlsx'):
            raise ValueError('Válassz egy létező XLSX-sablont.')
        if j.source == 2 and len({p.parent for p in j.paths}) != 1:
            raise ValueError('Egy vizsgálathoz egy mappából válassz DCL-eket.')
        if j.source >= 3 and any(Path(j.output).resolve().is_relative_to(p.resolve())
                                 for p in j.paths):
            raise ValueError('A célmappa a bemeneti mappán kívül legyen.')


def audit_report(j, src, dest, ask):
    import cpk_measurement_audit as ca
    import rr_measurement_audit as ra
    if not hasattr(ca, 'planned_trials') or not hasattr(ra, 'planned_trials'):
        raise RuntimeError('Másold a program mellé mindkét GUI-kompatibilis auditfájlt.')
    if src.name.startswith('~$') or src.suffix.lower() != '.xlsx' or not src.is_file():
        raise ValueError('Válassz mentett XLSX-riportot.')
    opts = SimpleNamespace(input=src, output_dir=dest, batch=bool(j.mode),
        audit_only=not j.mode, seed=int(j.seed) if j.mode and j.seed else secrets.randbits(64),
        band=interval(j.low, j.high, j.rr, j.basis) if j.mode else None,
        choose_ranges=None, review_actions=None, non_interactive=True, basis=j.basis,
        min_dr=None, min_sicc=None, min_ndc=5, sheet=None, default_target=None,
        threshold=None if j.rr or not j.limit else number(j.limit),
        max_rr=number(j.limit, True) if j.rr else 10)
    if j.mode==2:
        opts.choose_ranges=lambda rows,band: ask('ranges',(src.name,rows,band))
    if j.rr:
        if j.review:
            opts.review_actions=lambda rows: ask('actions',(src.name,rows))
        ra.audit(src,opts)
    else:
        target = ca.output_path(src,opts,src) if j.mode else dest/(src.stem+'_AUDITED.xlsx')
        ca.process_report(opts,src,target)
    result = next(dest.glob('*.xlsx'))
    return result


def dcls(folder):
    return sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower()=='.dcl')


def stage_files(files, target):
    target.mkdir(parents=True,exist_ok=False)
    for p in files:
        if p.suffix.lower()!='.dcl' or p.is_symlink() or (target/p.name).exists():
            raise ValueError(f'Hibás vagy ismételt fájl: {p}')
        shutil.copy2(p,target/p.name)


def generate(j, items, dest, ask):
    """Call the original converters and generators only in private output folders."""
    import cpkmain
    import rrmain
    import dcl_groupper_for_randr as group
    import dcl_from_traceymain as tracey
    src = items[0]
    root = dest/'DCL'
    base = src if src.is_dir() else src.parent
    if j.source==0:
        tracey.main(['--root',str(base),'--input',str(src),'--output',str(root),'--quiet','--no-pause'])
    elif j.source==1:
        convert=runpy.run_path(str(Path(__file__).with_name(WIDE)))['convert']
        convert(src,root,j.sheet or None)
    elif j.source in (2,3):
        stage_files(items if j.source==2 else dcls(src),root)
    else:
        rounds={name for n in range(1,11) for name in (str(n), f'{n:02}')}
        folders=sorted(p for p in src.iterdir() if p.is_dir() and not p.is_symlink()
                       and (p.name in rounds if j.rr else bool(dcls(p))))
        if not folders:
            raise ValueError('Válaszd az almappákat tartalmazó szülőmappát.')
        for part in folders:
            stage_files(dcls(part),root/part.name)
            if not j.rr and (part/'tolerance_config.json').is_file():
                shutil.copy2(part/'tolerance_config.json',root/part.name)
    if (base/'tolerance_config.json').is_file():
        shutil.copy2(base/'tolerance_config.json',root)
    if j.rr and j.source!=4:
        raw = [p for p in [root,*root.iterdir()] if p.is_dir() and dcls(p)]
        if len(raw)!=1:
            raise ValueError('R&R-hez egyetlen mérési sorozat kell. Válassz egy létrehozott DCL-mappát.')
        rounds=dest/'rr_rounds'
        group.input=lambda prompt: ask('prompt',prompt)
        group.rr_main(['--root',str(raw[0]),'--output',str(rounds),'--time-source',j.time,
                       '--rr-layout','--resolve','--no-pause'])
        if not rounds.exists():
            raise Stopped()
        if (root/'tolerance_config.json').is_file():
            shutil.copy2(root/'tolerance_config.json',rounds)
        root=rounds
    if j.rr and j.source==4:
        layout='\n'.join(f'{p.name}  ·  '+', '.join(f.name for f in dcls(p))
                          for p in sorted((p for p in root.iterdir() if p.is_dir()),key=lambda p:int(p.name)))
        if not ask('mapping',layout):
            raise Stopped()
    module=rrmain if j.rr else cpkmain
    headers={'Product designation:':j.product,'Product name:':j.product,
             'Product ID:':j.product_id,'Measurement tool name:':j.tool,
             'Measurement equipment ID:':j.tool}
    def answer(prompt):
        if prompt.strip() in headers:
            return headers[prompt.strip()]
        reply=ask('prompt',prompt)
        if reply is None:
            raise Stopped()
        return reply
    module.input=answer
    flags=['--root',str(root),'--template',j.template,'--no-pause','--quiet']
    if j.gravir:
        flags.append('--ignore-gravir-identifier')
    if j.strict:
        flags.append('--strict-limits')
    if j.policy:
        flags.extend(['--tolerance-config',j.policy])
    elif not (root/'tolerance_config.json').exists() and not (HOME/'tolerance_config.json').is_file():
        raise ValueError('Hiányzik a közös tolerance_config.json. Válaszd ki a beállításoknál.')
    module.main(flags)
    results=sorted(root.rglob('*.xlsx'))
    if not results:
        raise ValueError('Nem készült riport. Ellenőrizd a forrásokat és a naplót.')
    return results


def trial_rows(path):
    from openpyxl import load_workbook
    book=load_workbook(path,read_only=True,data_only=True)
    labels={'SYNTHETIC_VALIDATED':'Sikeres próba','NOT_EVALUABLE':'Nem értékelhető',
            'PASS':'Megfelelő','NO_VALID_SAMPLE':'Nincs megfelelő minta','SKIPPED':'Kihagyva'}
    def fmt(x):
        return f'{x:.7g}' if isinstance(x,(int,float)) else '—'
    try:
        sheet=book.worksheets[-1]
        if not sheet.title.startswith(('RR SYNTHETIC TEST','SYNTHETIC TEST AUDIT')):
            raise ValueError('A próbalap nem található.')
        rows=[]
        for r in sheet.iter_rows(min_row=5,values_only=True):
            if not r or r[0] is None:
                break
            rows.append((r[1],r[0],fmt(r[3]),fmt(r[4]),fmt(r[5]),labels.get(r[6],r[6])))
        return rows
    finally:
        book.close()


def report_summary(path, rr, batch):
    from openpyxl import load_workbook
    from collections import Counter
    wb=load_workbook(path,read_only=True,data_only=True)
    try:
        sheets=wb.worksheets
        descriptions=[]
        if rr:
            audit=sheets[-2 if batch else -1]
            row=next(audit.iter_rows(min_row=2,max_row=2,values_only=True))
            descriptions.append(f'{row[5]} jelzés')
        if batch or not rr:
            counts=Counter()
            scores=[]
            for row in sheets[-1].iter_rows(min_row=5,values_only=True):
                if not row or row[0] is None:
                    break
                counts[row[6]]+=1
                if row[6]=='SYNTHETIC_VALIDATED':
                    scores.append(row[5])
            labels={'PASS':'megfelelő','FLAG':'eltérés','SKIPPED':'kihagyva',
                    'NOT_EVALUABLE':'nem értékelhető','NO_VALID_SAMPLE':'sikertelen próba',
                    'SYNTHETIC_VALIDATED':'sikeres próba'}
            descriptions += [f'{n} {labels.get(k,k)}' for k,n in counts.items()]
            if scores:
                descriptions.append(f'{min(scores):.4g}–{max(scores):.4g}'+('%' if rr else ''))
        return '  ·  '.join(descriptions)
    finally:
        wb.close()


def run_jobs(j, notify, ask):
    check_job(j)
    out=Path(j.output).expanduser().resolve()
    out.mkdir(parents=True,exist_ok=True)
    run=Path(tempfile.mkdtemp(prefix=datetime.now().strftime('Ezmiez_%Y%m%d_%H%M%S_'),dir=out))
    notify('folder',run)
    jobs=[j.paths] if not j.audit and j.source==2 else [[p] for p in j.paths]
    failed=0
    for i,items in enumerate(jobs,1):
        src=items[0]
        dest=run/f'{i:03}'
        dest.mkdir()
        notify('step',(i,len(jobs),src.name))
        with (dest/'naplo.txt').open('w',encoding='utf-8') as log:
            def prompt(kind,data):
                log.flush()
                if kind=='prompt':
                    return ask(kind,(data,(dest/'naplo.txt').read_text(encoding='utf-8')[-24000:]))
                return ask(kind,data)
            with contextlib.redirect_stdout(log),contextlib.redirect_stderr(log):
                try:
                    if j.audit:
                        result=audit_report(j,src,dest,prompt)
                        notify('result',(result,report_summary(result,j.rr,j.mode)))
                    else:
                        for result in generate(j,items,dest,prompt):
                            notify('result',(result,'Új riport • Excelben számoltasd újra.'))
                except Stopped:
                    raise
                except (Exception,SystemExit) as exc:
                    traceback.print_exc()
                    failed+=1
                    log.flush()
                    detail=str(exc)
                    if isinstance(exc,SystemExit):
                        detail=(dest/'naplo.txt').read_text(encoding='utf-8').split('Traceback')[0][-350:]
                    notify('error',(dest,f'{src.name} — {detail}'))
    return failed


def worker(j,conn):
    def send(kind,payload):
        conn.send((kind,payload))
    def ask(kind,payload):
        send(kind,payload)
        answer=conn.recv()
        if answer is None:
            raise Stopped()
        return answer
    try:
        errors=run_jobs(j,send,ask)
        send('done',f'Befejezve. Hibás bemenetek száma: {errors}.' if errors else 'Elkészült az összes fájl.')
    except Stopped:
        send('done','Megszakítva. A már elkészült másolatok megmaradtak.')
    except (Exception,SystemExit) as exc:
        send('done',f'Hiba: {exc}')
    finally:
        conn.close()


def open_local(path):
    if not path or not path.exists():
        return
    if sys.platform=='win32':
        os.startfile(str(path))
    else:
        subprocess.Popen(['open' if sys.platform=='darwin' else 'xdg-open',str(path)])


def table(parent,cols,height=10):
    frame=ttk.Frame(parent)
    frame.pack(fill='both',expand=True,pady=6)
    view=ttk.Treeview(frame,columns=list(range(len(cols))),show='headings',
                      selectmode='extended',height=height)
    for i,(name,width) in enumerate(cols):
        view.heading(i,text=name,anchor='w')
        view.column(i,width=width,minwidth=min(width,65),stretch=width>=130)
    for orient in ('vertical','horizontal'):
        vertical=orient=='vertical'
        bar=ttk.Scrollbar(frame,orient=orient,command=view.yview if vertical else view.xview)
        bar.grid(row=0 if vertical else 1,column=1 if vertical else 0,sticky='ns' if vertical else 'ew')
        view.configure(**{('yscrollcommand' if vertical else 'xscrollcommand'):bar.set})
    view.grid(row=0,column=0,sticky='nsew')
    frame.columnconfigure(0,weight=1)
    frame.rowconfigure(0,weight=1)
    view.tag_configure('alt',background='#f0f7fa')
    view.tag_configure('off',foreground='#73818a')
    view.tag_configure('ok',foreground=TEAL)
    view.tag_configure('error',foreground='#b33829')
    return view


def btn(parent,label,command,primary=False,side='left'):
    b=ttk.Button(parent,text=label,command=command,style='Main.TButton' if primary else 'TButton')
    b.pack(side=side,padx=3,pady=3)
    return b


def line(parent,pad=3):
    f=ttk.Frame(parent)
    f.pack(fill='x',pady=pad)
    return f


def modal(root,title,width,height):
    w=tk.Toplevel(root)
    w.title(title)
    w.configure(background='white')
    width=min(root.winfo_screenwidth()-36,width)
    height=min(root.winfo_screenheight()-90,height)
    w.geometry(f'{width}x{height}+{(root.winfo_screenwidth()-width)//2}+{(root.winfo_screenheight()-height)//2}')
    w.transient(root)
    w.grab_set()
    return w


def review_table(root,j,kind,data):
    action=kind=='actions'
    name, rows=data[:2]
    win=modal(root, name, 1110, 695)
    body=ttk.Frame(win,padding=16)
    body.pack(fill='both',expand=True)
    title='R&R  /  Intézkedési terv' if action else 'Próbaadatok  /  Jellemzők kiválasztása'
    ttk.Label(body,text=title,style='Title.TLabel').pack(anchor='w')
    unit='%' if j.rr else 'Cpk'
    tip=('Minden sor külön jelzés. Jelöld ki a sorokat, majd válassz teendőt.' if action else
         f'Csak az eltérő, vizsgálható sorok láthatók. Induláskor mindegyikre a közös tartomány érvényes ({unit}).')
    ttk.Label(body,text=tip).pack(anchor='w',pady=4)
    search=tk.StringVar()
    bar=line(body)
    ttk.Label(bar,text='Keresés').pack(side='left')
    ttk.Entry(bar,textvariable=search,width=27).pack(side='left',padx=8)
    counter=ttk.Label(bar)
    counter.pack(side='right')
    buttons=ttk.Frame(body)
    buttons.pack(side='bottom',fill='x')
    edits=ttk.Frame(body)
    edits.pack(side='bottom',fill='x',pady=6)
    info=tk.Text(body,height=4,wrap='word',font=('Segoe UI',10),relief='flat',
                 bg=PAPER,fg=INK,padx=10,pady=6)
    info.pack(side='bottom',fill='x')
    cols=([('Hely',70),('Jellemző',190),('Mutató',220),('Érték',103),('Jelzés',100),
           ('Döntés',135),('Javaslat',240)] if action else
          [('Hely',80),('Jellemző',300),('Mért eredmény',150),('Alsó cél',105),
           ('Felső cél',105),('Próba',100)])
    view=table(body,cols)
    choices={} if action else {r[0]:data[2] for r in rows}
    states={'PLANNED':'Tervben','DEFERRED':'Halasztva','UNREVIEWED':'Nyitott'}
    result=None

    def values(i):
        r=rows[i]
        if action:
            state=choices.get(i,('UNREVIEWED',''))[0]
            x=r['value']
            return (r['cell'],r['characteristic'],r['metric'],f'{x:.6g}' if isinstance(x,(int,float)) else str(x or '—'),
                    r['status'],states[state],r['recommended_action'])
        band=choices.get(r[0])
        return (r[0],r[1],f'{r[2]:.6g}',*(band if band else ('—','—')),'Igen' if band else 'Kimarad')

    def describe(event=None):
        items=view.selection()
        counter.configure(text=f'{len(items)} kijelölve   /   {len(view.get_children())} látható   /   {len(rows)} összesen')
        text='Ctrl vagy Shift segítségével több sort is kijelölhetsz. A keresés csak a listát szűri.'
        if items:
            i=int(items[0])
            r=rows[i]
            if action:
                text=f"{r['criterion']}   •   {r['detail']}\nJavaslat: {r['recommended_action']}\nTerv: {choices.get(i, ('',''))[1]}"
            else:
                text=f'{r[1]}   •   {r[0]}   •   {r[2]:.6g} {unit}\nA kijelölt sorok célját együtt is átírhatod. Az eredeti mérések megmaradnak.'
        info.config(state='normal')
        info.delete('1.0','end')
        info.insert('end',text)
        info.config(state='disabled')

    def update_row(i):
        v=values(i)
        tag='off' if not action and v[-1]=='Kimarad' else ('alt' if i%2 else '')
        return dict(values=v,tags=(tag,))

    def refresh(*args):
        key=search.get().casefold().strip()
        view.delete(*view.get_children())
        for i,r in enumerate(rows):
            if not key or key in ' '.join(map(str,values(i))).casefold():
                view.insert('','end',iid=str(i),**update_row(i))
        describe()

    def apply(mode):
        selected=view.selection()
        if not selected:
            messagebox.showinfo('Kijelölés','Először jelölj ki legalább egy sort.',parent=win)
            return
        if mode=='range':
            try:
                band=interval(low.get(),high.get(),j.rr,j.basis)
            except ValueError as exc:
                messagebox.showerror('Tartomány',str(exc),parent=win)
                return
        if mode=='custom':
            text=simpledialog.askstring('Saját teendő','Mit kell tenni a kijelölt soroknál?',parent=win)
            if not text or not text.strip():
                return
            text=text.strip()
            if text[0] in '=+-@':
                text="'"+text
        for item in selected:
            i=int(item)
            r=rows[i]
            if action:
                if mode=='reset':
                    choices.pop(i,None)
                elif mode=='later':
                    choices[i]=('DEFERRED','')
                else:
                    choices[i]=('PLANNED',text if mode=='custom' else r['recommended_action'])
            elif mode=='skip':
                choices.pop(r[0],None)
            else:
                choices[r[0]]=band
            view.item(item,**update_row(i))
        describe()

    def only_selected():
        selected=view.selection()
        if not selected:
            messagebox.showinfo('Kijelölés','Jelölj ki legalább egy sort.',parent=win)
            return
        keys={rows[int(item)][0] for item in selected}
        saved={key:choices.get(key,data[2]) for key in keys}
        choices.clear()
        choices.update(saved)
        refresh()

    def finish():
        nonlocal result
        if not action and not messagebox.askokcancel('Próbaadatok',
                f'{len(choices)} jellemzőhöz készül próba, {len(rows)-len(choices)} kimarad. Folytatod?',parent=win):
            return
        result=choices
        win.destroy()

    btn(bar,'Minden látható sor',lambda:view.selection_set(view.get_children()))
    if action:
        for label,key in [('Javaslat elfogadása','accept'),('Saját teendő','custom'),('Halasztás','later'),('Visszavonás','reset')]:
            btn(edits,label,lambda k=key:apply(k))
    else:
        low,high=tk.StringVar(value=str(data[2][0])),tk.StringVar(value=str(data[2][1]))
        for label,v in [('Alsó cél',low),('Felső cél',high)]:
            ttk.Label(edits,text=label).pack(side='left',padx=4)
            ttk.Entry(edits,width=9,textvariable=v).pack(side='left',padx=4)
        btn(edits,'Beállítás a kijelöltekre',lambda:apply('range'),True)
        btn(edits,'Kihagyás',lambda:apply('skip'))
        btn(edits,'Csak a kijelöltek',only_selected)
    btn(buttons,'Teljes futás megszakítása',win.destroy)
    btn(buttons,'Terv mentése és tovább' if action else 'Próba indítása',finish,True,'right')
    view.bind('<<TreeviewSelect>>',describe)
    search.trace_add('write',refresh)
    refresh()
    root.wait_window(win)
    return result


def confirm_dialog(root,kind,data):
    prompt,log=data if kind=='prompt' else ('Ellenőrizted, hogy minden körben azonos a darabok sorrendje?',data)
    mismatch='Continue?' in prompt
    if mismatch:
        prompt='Eltérő előírás vagy hibás határ. Mi legyen ezzel a jellemzővel?'
    win=modal(root,'Ellenőrzés',930,570)
    ttk.Label(win,text=prompt,wraplength=790,style='Head.TLabel').pack(anchor='w',padx=18,pady=12)
    buttons=ttk.Frame(win)
    buttons.pack(side='bottom',fill='x',padx=12,pady=12)
    box=ScrolledText(win,wrap='word',font=('Consolas',10),relief='flat',bg=PAPER,fg=INK)
    box.pack(fill='both',expand=True,padx=14)
    box.insert('end',log)
    if kind=='prompt':
        box.see('end')
    box.config(state='disabled')
    reply=None
    def answer(value):
        nonlocal reply
        reply=value
        win.destroy()
    btn(buttons,'Megszakítás',win.destroy)
    if mismatch:
        btn(buttons,'Csak nyers adat',lambda:answer('i'))
        btn(buttons,'Jellemző kihagyása',lambda:answer('s'))
    elif kind=='mapping' or 'Igazolt' in prompt:
        btn(buttons,'Ellenőriztem, folytatás',lambda:answer('i'),True,'right')
    else:
        value=ttk.Entry(buttons)
        value.pack(side='left',padx=12)
        btn(buttons,'Tovább',lambda:answer(value.get()),True,'right')
    root.wait_window(win)
    return reply


def setup_style(root):
    root.configure(background=PAPER)
    style=ttk.Style(root)
    style.theme_use('clam')
    style.configure('.',font=('Segoe UI',10),foreground=INK,background='white')
    style.configure('TButton',padding=(10,6),background='#e8f0f5',borderwidth=0)
    style.map('TButton',background=[('active','#d5e5ee')])
    style.configure('Main.TButton',font=('Segoe UI',10,'bold'),background=TEAL,foreground='white')
    style.map('Main.TButton',background=[('active','#00574f')])
    style.configure('Head.TLabel',font=('Segoe UI',12,'bold'),foreground=NAVY)
    style.configure('Title.TLabel',font=('Segoe UI',16,'bold'),foreground=NAVY)
    style.configure('Note.TLabel',foreground='#485f70',font=('Segoe UI',10))
    style.configure('TEntry',padding=5)
    style.configure('TCombobox',padding=5)
    style.configure('Treeview',rowheight=28,background='white',fieldbackground='white')
    style.configure('Treeview.Heading',padding=6,background=PAPER,font=('Segoe UI',9,'bold'))
    style.map('Treeview',background=[('selected',TEAL)],foreground=[('selected','white')])
    style.configure('Horizontal.TProgressbar',background=TEAL,troughcolor=PAPER)


class Desktop:
    def __init__(self,root):
        self.root=root
        setup_style(root)
        root.title('Ezmiez 1.0   •   Cpk és R&R')
        root.geometry(f'{min(1120,root.winfo_screenwidth()-20)}x{min(800,root.winfo_screenheight()-70)}')
        root.minsize(890,610)
        root.protocol('WM_DELETE_WINDOW',self.close)
        self.proc=None
        self.folder=None
        self.queues={}
        self.files={}
        self.audit=tk.BooleanVar(value=True)
        self.rr=tk.BooleanVar(value=True)
        self.source=tk.StringVar(value=SOURCES[0])
        self.mode=tk.StringVar(value=MODES[0])
        self.output=tk.StringVar(value=str(Path.home()/'Ezmiez'))
        self.basis=tk.StringVar(value=next(iter(BASIS)))
        self.limit={True:tk.StringVar(value='10'),False:tk.StringVar()}
        self.low={True:tk.StringVar(value='5'),False:tk.StringVar(value='1,70')}
        self.high={True:tk.StringVar(value='9'),False:tk.StringVar(value='2,00')}
        self.seed=tk.StringVar()
        self.review=tk.BooleanVar(value=True)
        self.strict=tk.BooleanVar()
        self.gravir=tk.BooleanVar()
        self.template={True:tk.StringVar(),False:tk.StringVar()}
        self.policy=tk.StringVar()
        self.time=tk.StringVar(value=next(iter(TIMES)))
        self.sheet=tk.StringVar()
        self.product=tk.StringVar()
        self.product_id=tk.StringVar()
        self.tool=tk.StringVar()
        top=tk.Frame(root,bg=NAVY)
        top.pack(fill='x')
        tk.Label(top,text='Ezmiez',font=('Segoe UI',18,'bold'),fg='white',bg=NAVY).pack(side='left',padx=(20,6),pady=10)
        tk.Label(top,text='1.0',fg='#85d7ce',bg=NAVY,font=('Segoe UI',11,'bold')).pack(side='left')
        tk.Label(top,text='Cpk   /   Gage R&R',fg='#d6e5ec',bg=NAVY,font=('Segoe UI',11)).pack(side='right',padx=20)
        self.work=ttk.Frame(root,padding=14)
        self.results=ttk.Frame(root,padding=14)
        self.work.pack(fill='both',expand=True,padx=12,pady=12)
        nav=line(self.work)
        for label,variable,value in [('Excel ellenőrzése',self.audit,True),('Új riport',self.audit,False),
                                     ('R&R',self.rr,True),('Cpk',self.rr,False)]:
            if label=='R&R':
                ttk.Separator(nav,orient='vertical').pack(side='left',fill='y',padx=16)
            ttk.Radiobutton(nav,text=label,variable=variable,value=value,command=self.render).pack(side='left',padx=8)
        footer=ttk.Frame(self.work)
        footer.pack(side='bottom',fill='x')
        ttk.Separator(footer).pack(fill='x',pady=7)
        dest=line(footer)
        ttk.Label(dest,text='Mentés ide').pack(side='left',padx=(0,8))
        ttk.Entry(dest,textvariable=self.output).pack(side='left',expand=True,fill='x')
        btn(dest,'Tallózás',self.pick_output)
        btn(dest,'Indítás',self.start,True)
        self.left=ttk.Frame(self.work,padding=(0,8,12,0))
        self.left.pack(side='left',fill='both',expand=True)
        panel=ttk.Frame(self.work)
        panel.pack(side='right',fill='y',before=self.left)
        self.canvas=tk.Canvas(panel,background='white',highlightthickness=0,width=426)
        scroll=ttk.Scrollbar(panel,orient='vertical',command=self.canvas.yview)
        scroll.pack(side='right',fill='y')
        self.canvas.configure(yscrollcommand=scroll.set)
        self.canvas.pack(side='left',fill='both',expand=True)
        self.right=ttk.Frame(self.canvas,padding=(12,8,2,0))
        slot=self.canvas.create_window(0,0,window=self.right,anchor='nw')
        self.right.bind('<Configure>',lambda e:self.canvas.configure(scrollregion=self.canvas.bbox('all')))
        self.canvas.bind('<Configure>',lambda e:self.canvas.itemconfigure(slot,width=e.width))
        self.render()

    def pick_output(self):
        path=filedialog.askdirectory(title='Ide kerül minden futás külön mappába')
        if path:
            self.output.set(path)

    def field(self,label,var,values=None,browse=None):
        bar=line(self.right,2)
        ttk.Label(bar,text=label,width=17).pack(side='left')
        if browse:
            btn(bar,'…',lambda:self.pick_file(var,browse),side='right')
        if values:
            widget=ttk.Combobox(bar,textvariable=var,values=values,state='readonly',width=24)
        else:
            widget=ttk.Entry(bar,textvariable=var,width=24)
        widget.pack(side='left',fill='x',expand=True)
        return widget

    def pick_file(self,var,ext):
        path=filedialog.askopenfilename(filetypes=[(ext.upper(),'*.'+ext)])
        if path:
            var.set(path)

    def tip(self,parent,text):
        ttk.Label(parent,text=text,wraplength=365,style='Note.TLabel',justify='left').pack(anchor='w',pady=5)

    def render(self,*_):
        self.canvas.yview_moveto(0)
        for frame in [self.left,self.right]:
            for child in frame.winfo_children():
                child.destroy()
        audit,rr=self.audit.get(),self.rr.get()
        source=SOURCES.index(self.source.get())
        self.queue=self.queues.setdefault((audit,rr,-1 if audit else source),[])
        ttk.Label(self.left,text='1   Riportok' if audit else '1   Miből dolgozzunk?',style='Head.TLabel').pack(anchor='w')
        if not audit:
            select=ttk.Combobox(self.left,textvariable=self.source,values=SOURCES,state='readonly')
            select.pack(fill='x',pady=6)
            select.bind('<<ComboboxSelected>>',self.render)
        bar=line(self.left)
        label='Excel hozzáadása' if audit or source<2 else 'DCL-ek hozzáadása' if source==2 else 'Mappa hozzáadása'
        btn(bar,label,self.add,True)
        btn(bar,'Kivétel',self.remove)
        btn(bar,'Ürítés',self.clear)
        self.count=ttk.Label(self.left)
        self.count.pack(anchor='w')
        tip=('Több riportot is kijelölhetsz. Korábban ellenőrzött másolatot is megnyithatsz.' if audit else
             ['Munkalaponként külön DCL-mappa készül. R&R-hez egyetlen mérési sorozatot adj meg.',
              'Egy sor egy mérés. A B oszlop az azonosító, az E az időpont.',
              'Egy mappából válassz egy vizsgálathoz tartozó fájlokat.',
              'A program a kiválasztott mappa közvetlen DCL-fájljait használja.',
              'A tíz kör közös szülőmappáját válaszd.' if rr else
              'Minden közvetlen DCL-almappa külön riportot kap. Csak független gyártási mintákat adj meg.'][source])
        self.tip(self.left,tip)
        self.list=table(self.left,[('Név',170),('Hely',210)],height=4)
        self.refresh()
        ttk.Label(self.right,text='2   Ellenőrzés és próbaadatok' if audit else '2   Riport beállításai',style='Head.TLabel').pack(anchor='w',pady=(0,5))
        if audit:
            self.field('Művelet',self.mode,MODES).bind('<<ComboboxSelected>>',self.render)
            self.field('R&R határ (%)' if rr else 'Cpk minimum',self.limit[rr])
            self.tip(self.right,'A határt elérő vagy túllépő értékeket vizsgáljuk.' if rr else
                     'Üresen a riport célja érvényes. Fix sablonnál ez 1,67.')
            if self.mode.get()!=MODES[0]:
                if rr:
                    self.field('Próba alapja',self.basis,list(BASIS))
                self.field('Alsó cél (%)' if rr else 'Alsó cél (Cpk)',self.low[rr])
                self.field('Felső cél (%)' if rr else 'Felső cél (Cpk)',self.high[rr])
                self.field('Mag (opcionális)',self.seed)
                self.tip(self.right,'A célok a sávon belül változnak. A megfelelő sorok kimaradnak. A próbaadatok külön lapra kerülnek.'+
                         (' Indítás után több sort is kijelölhetsz.' if self.mode.get()==MODES[2] else ' A sáv minden kiválasztott riportra érvényes.'))
            else:
                self.tip(self.right,'Az eredeti fájlok megmaradnak. Minden másolat új összesítőt kap. Próbaadat nem készül.')
            if rr:
                ttk.Checkbutton(self.right,text='Intézkedési terv áttekintése',variable=self.review).pack(anchor='w',pady=3)
                self.tip(self.right,'Egyszerre több jelzésre válaszolhatsz. A pipa nélkül a program kérdésenkénti megállás nélkül fut végig.')
        else:
            self.field('Termék neve',self.product)
            if rr:
                self.field('Termékazonosító',self.product_id)
            self.field('Mérőeszköz',self.tool)
            self.field('Excel-sablon',self.template[rr],browse='xlsx')
            self.field('Tűrés JSON',self.policy,browse='json')
            if source==1:
                self.field('Wide lap neve',self.sheet)
            if rr and source!=4:
                self.field('Idősorrend',self.time,list(TIMES))
            ttk.Checkbutton(self.right,text='GRAVIR azonosítók külön kezelése',variable=self.gravir).pack(anchor='w',pady=3)
            ttk.Checkbutton(self.right,text='Megállás tisztázandó határnál',variable=self.strict).pack(anchor='w')
            self.tip(self.right,'Üres JSON-mezőnél a forrás, majd a program mappájának közös beállítása érvényes. Több forráshoz ugyanazt a fejlécet használjuk.')

    def add(self):
        source=SOURCES.index(self.source.get())
        if self.audit.get() or source<2:
            paths=filedialog.askopenfilenames(filetypes=[('Excel','*.xlsx')])
        elif source==2:
            paths=filedialog.askopenfilenames(filetypes=[('DCL','*.dcl')])
        else:
            folder=filedialog.askdirectory()
            paths=[folder] if folder else []
        for value in paths:
            p=Path(value).resolve()
            if p not in self.queue:
                self.queue.append(p)
        self.refresh()

    def refresh(self):
        self.list.delete(*self.list.get_children())
        for i,p in enumerate(self.queue):
            self.list.insert('','end',iid=str(i),values=(p.name,str(p.parent)),tags=('alt' if i%2 else '',))
        self.count.configure(text=f'{len(self.queue)} forrás a listán')

    def remove(self):
        for i in sorted(map(int,self.list.selection()),reverse=True):
            self.queue.pop(i)
        self.refresh()

    def clear(self):
        self.queue.clear()
        self.refresh()

    def snapshot(self):
        rr=self.rr.get()
        fields={k:getattr(self,k).get().strip() for k in ('product','product_id','tool','sheet','policy','output','seed')}
        return SimpleNamespace(**fields,paths=list(self.queue),rr=rr,audit=self.audit.get(),
              source=SOURCES.index(self.source.get()),mode=MODES.index(self.mode.get()),
              template=self.template[rr].get().strip(),time=TIMES[self.time.get()],
              gravir=self.gravir.get(),strict=self.strict.get(),basis=BASIS[self.basis.get()],
              limit=self.limit[rr].get().strip(),low=self.low[rr].get(),high=self.high[rr].get(),
              review=self.review.get())

    def start(self):
        try:
            self.job=self.snapshot()
            check_job(self.job)
            ctx=mp.get_context('spawn')
            self.conn,client=ctx.Pipe()
            self.proc=ctx.Process(target=worker,args=(self.job,client))
            self.proc.start()
            client.close()
        except Exception as exc:
            self.proc=None
            messagebox.showerror('Indítás',str(exc))
            return
        self.work.pack_forget()
        for child in self.results.winfo_children():
            child.destroy()
        self.results.pack(fill='both',expand=True,padx=12,pady=12)
        self.folder=None
        self.files={}
        self.status=ttk.Label(self.results,text='Indítás…',style='Head.TLabel',wraplength=810)
        self.status.pack(anchor='w',pady=6)
        self.progress=ttk.Progressbar(self.results,mode='indeterminate')
        self.progress.pack(fill='x',pady=6)
        self.progress.start(18)
        bar=ttk.Frame(self.results)
        bar.pack(side='bottom',fill='x')
        self.back=btn(bar,'Vissza',self.go_back)
        self.back.state(['disabled'])
        btn(bar,'Célmappa',lambda:open_local(self.folder))
        btn(bar,'Kijelölt megnyitása',self.open_selected,True,'right')
        if self.job.audit and self.job.mode:
            btn(bar,'Próbaeredmények',self.show_trials)
        if not self.job.audit:
            btn(bar,'Tovább az auditba',self.to_audit,side='right')
        self.items=table(self.results,[('Riport / napló',320),('Eredmény',610)])
        self.items.bind('<Double-1>',self.open_selected)
        self.detail=tk.StringVar(value='A részletekhez kattints a sorra. A napló az adott futás mappájában található.')
        ttk.Label(self.results,textvariable=self.detail,wraplength=815).pack(anchor='w',pady=8)
        self.items.bind('<<TreeviewSelect>>',self.show_detail)
        self.root.after(70,self.poll)

    def show_detail(self,*_):
        for item in self.items.selection():
            self.detail.set(str(self.files[item])+'  •  '+self.items.item(item,'values')[1])
            break

    def poll(self):
        try:
            for _ in range(25):
                if not self.conn.poll():
                    if not self.proc.is_alive() and not self.conn.poll():
                        raise EOFError
                    break
                kind,x=self.conn.recv()
                if kind=='folder':
                    self.folder=x
                elif kind=='step':
                    self.status.configure(text=f'{x[0]} / {x[1]}    {x[2]}')
                elif kind in ('result','error'):
                    p,msg=x
                    if kind=='error':
                        p=p/'naplo.txt'
                    item=self.items.insert('','end',values=(p.name,msg),tags=('error' if kind=='error' else 'ok',))
                    self.files[item]=p
                    self.items.see(item)
                elif kind=='done':
                    self.finish(x)
                    return
                else:
                    try:
                        reply=(review_table(self.root,self.job,kind,x) if kind in ('actions','ranges')
                               else confirm_dialog(self.root,kind,x))
                    except Exception as exc:
                        messagebox.showerror('Hiba',str(exc))
                        reply=None
                    self.conn.send(reply)
        except (EOFError,BrokenPipeError,OSError):
            self.finish('A feldolgozás váratlanul leállt. Nézd meg a naplót.')
            return
        self.root.after(80,self.poll)

    def finish(self,text):
        self.status.configure(text=text)
        self.progress.stop()
        self.progress.configure(mode='determinate',value=100)
        self.conn.close()
        self.proc.join(timeout=.5)
        self.proc=None
        self.back.state(['!disabled'])

    def show_trials(self):
        selected=self.items.selection()
        if not selected or self.files[selected[0]].suffix.lower()!='.xlsx':
            messagebox.showinfo('Próbaadatok','Válassz ki egy elkészült Excel-fájlt.')
            return
        path=self.files[selected[0]]
        try:
            rows=trial_rows(path)
        except Exception as exc:
            messagebox.showerror('Próbaadatok',str(exc))
            return
        win=modal(self.root,'Próbaadatok  /  '+path.name,980,590)
        body=ttk.Frame(win,padding=14)
        body.pack(fill='both',expand=True)
        suffix='%' if self.job.rr else 'Cpk'
        ttk.Label(body,text='Eredeti mérés és külön próba  ·  '+suffix,style='Head.TLabel').pack(anchor='w')
        bar=line(body)
        query=tk.StringVar()
        ttk.Label(bar,text='Keresés').pack(side='left')
        ttk.Entry(bar,textvariable=query).pack(side='left',padx=8)
        btn(bar,'Bezárás',win.destroy,side='right')
        view=table(body,[('Hely',70),('Jellemző',250),('Eredeti',120),('Cél',115),
                         ('Próba',120),('Állapot',190)])
        def refresh(*args):
            view.delete(*view.get_children())
            for i,row in enumerate(rows):
                if query.get().casefold() in ' '.join(map(str,row)).casefold():
                    view.insert('','end',values=row,tags=('alt' if i%2 else '',))
        query.trace_add('write',refresh)
        refresh()
        self.root.wait_window(win)

    def open_selected(self,*_):
        for item in self.items.selection()[:1]:
            open_local(self.files[item])

    def to_audit(self):
        if self.proc:
            messagebox.showinfo('Feldolgozás','Várd meg a futás végét.')
            return
        paths=[self.files[k] for k in (self.items.selection() or self.files) if self.files[k].suffix=='.xlsx']
        if not paths:
            messagebox.showinfo('Audit','Válassz ki egy elkészült riportot.')
            return
        if messagebox.askokcancel('Ellenőrzés',f'{len(paths)} riport kerül az auditlistára. Előtte számoltasd újra és mentsd el őket Excelben.'):
            self.audit.set(True)
            self.mode.set(MODES[0])
            self.queues[True,self.job.rr,-1]=paths
            self.render()
            self.go_back()

    def go_back(self):
        self.results.pack_forget()
        self.work.pack(fill='both',expand=True,padx=12,pady=12)

    def close(self):
        if self.proc and self.proc.is_alive():
            if not messagebox.askyesno('Megszakítás','Fut a feldolgozás. A legutolsó másolat félkész maradhat. Kilépsz?'):
                return
            self.proc.terminate()
            self.proc.join(timeout=2)
        self.root.destroy()


def build():
    """Run PyInstaller on the target OS. Excel templates and policy stay external."""
    subprocess.run([sys.executable,'-m','PyInstaller','--clean','--onefile','--windowed',
                    '--name','Ezmiez','--add-data',str(HOME/WIDE)+os.pathsep+'.',
                    str(Path(__file__).resolve())],cwd=HOME,check=True)
    target=HOME/'dist'/'tolerance_config.json'
    if not target.exists():
        shutil.copy2(HOME/'tolerance_config.json',target)


if __name__=='__main__':
    mp.freeze_support()
    if sys.argv[1:] in (['-h'],['--help']):
        print(__doc__)
    elif sys.argv[1:]==['--build'] and not getattr(sys,'frozen',False):
        build()
    else:
        root=tk.Tk()
        Desktop(root)
        root.mainloop()
