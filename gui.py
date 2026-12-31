"""Ezmiez rev1.1 desktop launcher. Python 3.10+, tkinter, openpyxl, lxml, pandas.
Run beside the project scripts. Optional Windows build: python gui.py --build
"""
from __future__ import annotations
import contextlib
import csv
import json
import inspect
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
TITLE = 'cpk+rr ( és más bullshit)'
MODES = ['Csak ellenőrzés', 'Csak az eltérők', 'Kézi kiválasztás', 'Minden értékelhető sor']
NAVY, TEAL, PAPER, INK = '#232622', '#ac390e', '#eae6d9', '#242620'
AMBER = '#ffb52e'


ROUNDS = ('A1','A2','A3','B1','B2','B3','C1','C2','C3','EXTRA')
LIMIT_MODES = {'Normál':'normal','Régi – elfogadás':'accept','Szigorú – megállás':'strict'}
MISMATCH = {'Mindig kérdezzen':'ask','Csak nyers adat':'include','Jellemző kihagyása':'skip'}
INDIVIDUAL = 'Cpk-cél soronként'
PREFS = Path(os.getenv('APPDATA') or Path.home())/'cpk_rr'/'gui.json'


def grid_records(files, time_source, grouped=False):
    """Propose a part-major layout. The operator must confirm the actual run order."""
    import dcl_groupper_for_randr as group
    if len(files)!=100 or len({p.resolve() for p in files})!=100:
        raise ValueError('100 különböző DCL-fájl kell.')
    ids=[group.header_id(p) for p in files]
    bases=[group.filename_parts(p)[0] for p in files]
    if not grouped:
        for path,base,part in zip(files,bases,ids):
            if part and base.casefold()!=part.casefold() and group.filename_parts(path)[3]:
                raise ValueError(f'Eltérő fájlnév/fejléc ID: {path.name} ({part})')
    # A full set of repeated filename IDs can also identify the parts.
    from collections import Counter
    counts=Counter(b.casefold() for b in bases)
    if not grouped and len(counts)==10 and set(counts.values())=={10}:
        for i,base in enumerate(bases):
            if ids[i] and ids[i].casefold()!=base.casefold():
                raise ValueError(f'Eltérő fájlnév/fejléc ID: {files[i].name} ({ids[i]})')
            ids[i]=base
    counts=Counter(x.casefold() for x in ids if x)
    if len(counts)>10 or any(n>10 for n in counts.values()):
        raise ValueError('Az azonosítók alapján nincs 10 × 10 mérés. Ellenőrizd a darabszámokat.\n'+
                         ', '.join(f'{k}: {v}' for k,v in counts.items()))
    if time_source=='auto':
        time_source='filename' if all(group.TRACE_STEM.fullmatch(p.stem) for p in files) else 'header'
    key=group.time_keys()[time_source]
    stamps=[]
    for p in files:
        try:
            stamps.append(str(key(p)))
        except ValueError:
            stamps.append('')
    rows=list(zip(files,ids,stamps))
    if grouped:
        rows=[rows[r*10+i] for i in range(10) for r in range(10)]
        note='A számozott körmappák sorrendjét látod.'
    else:
        rows.sort(key=lambda t:(group.natural_key(t[1] or ''),t[2],group.filename_key(t[0])))
        note='Javasolt sorrend azonosító és idő szerint.'
        if not all(ids) or not all(stamps) or len({(str(x).casefold(),t) for x,t in zip(ids,stamps)})<100:
            note='Kézi beosztás kell. Hiányos vagy azonos időpontok, illetve hiányzó azonosítók.'
    return rows,note


def verify_grid(records, order):
    if (len(records)!=100 or not isinstance(order,(list,tuple)) or len(order)!=100
            or any(type(i) is not int for i in order) or sorted(order)!=list(range(100))):
        raise ValueError('Minden fájlt pontosan egyszer kell beosztani.')
    seen=set()
    for row in range(10):
        ids={records[i][1].casefold() for i in order[row*10:row*10+10] if records[i][1]}
        if len(ids)>1 or ids & seen:
            raise ValueError(f'{row+1}. darab – több azonosító egy sorban vagy egy azonosító több sorban.')
        seen.update(ids)


def swap_grid(order, start, end):
    """Row/column headers use -1 for the other coordinate."""
    r,c=start
    y,x=end
    if (r<0,c<0)!=(y<0,x<0) or start==end:
        return order
    result=order.copy()
    for a in (range(10) if r<0 else [r]):
        for b in (range(10) if c<0 else [c]):
            i=a*10+b
            j=(a if y<0 else y)*10+(b if x<0 else x)
            result[i],result[j]=result[j],result[i]
    return result


def arrange_grid(files, dest, job, ask, grouped=False):
    import hashlib
    signatures={p:hashlib.sha256(p.read_bytes()).digest() for p in files}
    records,note=grid_records(files,job.time,grouped)
    order=ask('grid',(records,note))
    if order is None:
        raise Stopped()
    verify_grid(records,order)
    root=dest/'rr_rounds'
    root.mkdir()
    with (root/'rr_grouping_manifest.csv').open('x',encoding='utf-8-sig',newline='') as stream:
        writer=csv.writer(stream)
        writer.writerow(['folder','part_slot','part_id','original_file','output_file','operator_round','status','source_folder','time_key'])
        for col,label in enumerate(ROUNDS):
            folder=root/str(col+1)
            folder.mkdir()
            for row in range(10):
                src,part,stamp=records[order[row*10+col]]
                target=folder/f'{row+1:02}.dcl'
                shutil.copy2(src,target)
                if hashlib.sha256(target.read_bytes()).digest()!=signatures[src]:
                    raise ValueError(f'A beosztás közben megváltozott a fájl. Kezdd újra. {src}')
                writer.writerow([col+1,row+1,part or '',src.name,target.relative_to(root).as_posix(),label,
                                 'INCLUDED',str(src.parent),stamp])
    with (root/'rr_exclusions.csv').open('x',encoding='utf-8-sig',newline='') as stream:
        csv.writer(stream).writerow(['part_id','original_file','reason','part_slot','output_file'])
    print('10 × 10 jóváhagyva. A kiosztás az rr_grouping_manifest.csv fájlban van.')
    return root


def grid_dialog(root,data):
    records,note=data
    win=modal(root,'R&R  /  10 darab × 10 mérés',1310,790)
    win.minsize(720,460)
    ttk.Label(win,text=note,style='Head.TLabel',wraplength=700).pack(anchor='w',padx=12,pady=4)
    ttk.Label(win,text='Húzd egymásra a két fájlt a cseréhez. A bal szélen egész sort, fent egész kört cserélhetsz.').pack(anchor='w',padx=12)
    buttons=ttk.Frame(win)
    buttons.pack(side='bottom',fill='x',padx=8,pady=6)
    confirmed=tk.BooleanVar(win,False)
    ttk.Checkbutton(win,text='Ellenőriztem a darabokat, a mérőket és a körök sorrendjét.',variable=confirmed).pack(side='bottom',anchor='w',padx=12)
    detail=tk.StringVar(win,'Mutass egy mezőre a teljes fájlnévhez és az időponthoz.')
    tk.Label(win,textvariable=detail,anchor='w',justify='left',bg=PAPER,fg=INK,height=2).pack(side='bottom',fill='x')
    canvas=tk.Canvas(win,bg='white',highlightthickness=0,cursor='hand2')
    canvas.pack(fill='both',expand=True,padx=8,pady=6)
    order=list(range(100))
    history=[]
    start=None
    answer=None
    def cell(e):
        x=e.x*11//max(1,canvas.winfo_width())-1
        y=e.y*11//max(1,canvas.winfo_height())-1
        return (y,x) if -1<=x<10 and -1<=y<10 and (x,y)!=(-1,-1) else None
    def draw(event=None,hover=None):
        canvas.delete('all')
        w,h=canvas.winfo_width()/11,canvas.winfo_height()/11
        for r in range(-1,10):
            for c in range(-1,10):
                x,y=(c+1)*w,(r+1)*h
                color=NAVY if min(r,c)<0 else ('#e1f1ea','#e6edf9','#f4e5cf','#eae6d9')[c//3]
                if (r,c)==start or (r,c)==hover:
                    color=TEAL
                if r<0:
                    text='Darab' if c<0 else ROUNDS[c]
                elif c<0:
                    text=f'{r+1:02}'
                else:
                    p,part,stamp=records[order[r*10+c]]
                    n=max(5,int(w/8)-1)
                    ident=part or p.stem
                    label=ident if len(ident)<=n else '…'+ident[-n+1:]
                    short=stamp[11:19] if len(stamp)>=19 and stamp[4]=='-' else stamp[-8:] or p.stem[-n:]
                    text=label+('\n'+short if h>32 else '')
                canvas.create_rectangle(x,y,x+w,y+h,fill=color,outline='white',width=2)
                canvas.create_text(x+w/2,y+h/2,text=text,justify='center',font=('Consolas',9),
                                   fill='white' if color in (TEAL,NAVY) else INK)
    def motion(e):
        pos=cell(e)
        if pos and min(pos)>=0:
            r,c=pos
            p,part,stamp=records[order[r*10+c]]
            detail.set(f'{r+1:02}  /  {ROUNDS[c]}   •   {part or "ID ?"}   •   {stamp or "idő ?"}   •   {p.name}\n{p.parent}')
        if start is not None:
            draw(hover=pos)
    def press(e):
        nonlocal start
        start=cell(e)
        motion(e)
    def change(new):
        if new!=order:
            history.append(order.copy())
            order[:]=new
            confirmed.set(False)
        draw()
    def release(e):
        nonlocal start
        a,b=start,cell(e)
        start=None
        change(swap_grid(order,a,b) if a and b else order)
        motion(e)
    def undo():
        if history:
            order[:]=history.pop()
            confirmed.set(False)
            draw()
    def accept():
        nonlocal answer
        try:
            verify_grid(records,order)
            if not confirmed.get():
                raise ValueError('Előbb ellenőrizd a kiosztást, majd pipáld be az igazolást.')
        except ValueError as exc:
            messagebox.showwarning('Beosztás',str(exc),parent=win)
            return
        answer=order.copy()
        win.destroy()
    canvas.bind('<Configure>',draw)
    canvas.bind('<ButtonPress-1>',press)
    canvas.bind('<B1-Motion>',motion)
    canvas.bind('<Motion>',motion)
    canvas.bind('<ButtonRelease-1>',release)
    win.bind('<Control-z>',lambda e:undo())
    btn(buttons,'Mégse',win.destroy)
    btn(buttons,'Visszavonás',undo)
    btn(buttons,'Alaphelyzet',lambda:change(list(range(100))))
    btn(buttons,'Kiosztás jóváhagyása',accept,True,'right')
    root.wait_window(win)
    return answer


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


CSV_KIND=5


def csv_band(lo,hi,rr,basis):
    a,b=number(lo,rr),number(hi,rr)
    if a>b or (rr and basis=='study' and b>=100):
        raise ValueError('Ellenőrizd a célsávot. A study % maradjon 100 alatt.')
    return a,b


def input_groups(j):
    """Keep distinct exports and folders independent. Loose DCLs share a run per directory."""
    if j.audit:
        return [(None,[path]) for path in j.paths]
    if getattr(j,'csv_mode',False):
        return [(CSV_KIND,[path]) for path in j.paths]
    kinds=getattr(j,'source_types',None)
    if kinds is None:
        kinds=[j.source]*len(j.paths)
    if len(kinds)!=len(j.paths):
        raise ValueError('Hiányzik a forrás típusa.')
    groups={}
    single_grid=j.rr and kinds.count(2)==100
    for kind,path in zip(kinds,j.paths):
        if kind not in range(len(SOURCES)):
            raise ValueError('Ismeretlen forrástípus.')
        key=(kind,(None if single_grid else path.parent) if kind==2 else path)
        groups.setdefault(key,[]).append(path)
    return [(kind,items) for (kind,_),items in groups.items()]


def header_fields(rr):
    if rr:
        return [('Product name:', 'Termék neve'), ('Product ID:', 'Termékazonosító'),
                ('Measurement tool name:', 'Mérőeszköz neve')]
    return [('Product designation:', 'Termék megnevezése'),
            ('Measurement equipment ID:', 'Mérőeszköz azonosítója')]


def checked_header(rr,values):
    fields=header_fields(rr)
    if len(fields)!=len(values):
        raise ValueError('Hiányos riportfejléc.')
    clean=[]
    for (_,label),value in zip(fields,values):
        value=value.strip()
        if not value:
            raise ValueError(f'{label} – ezt még töltsd ki.')
        if value.startswith('=') or any(ord(c)<32 for c in value) or len(value)>32767:
            raise ValueError(f'{label} – rövid, egysoros szöveget adj meg képlet nélkül.')
        clean.append(value)
    return clean


def check_job(j):
    if not j.paths:
        raise ValueError('Adj hozzá legalább egy forrást.')
    if not j.output.strip():
        raise ValueError('Válassz célmappát.')
    if getattr(j,'csv_mode',False):
        if j.audit or any(p.suffix.lower()!='.csv' or not p.is_file() for p in j.paths):
            raise ValueError('CSV-próbához létező CSV-fájlt adj meg.')
        if not j.template or not Path(j.template).is_file() or Path(j.template).suffix.lower()!='.xlsx':
            raise ValueError('Válaszd ki az Excel-bázist.')
        if j.rr and j.basis not in BASIS.values():
            raise ValueError('Ismeretlen R&R-számítás.')
        j.band=csv_band(j.low,j.high,j.rr,j.basis)
        if not j.rr and not str(j.samples).strip().isdecimal():
            raise ValueError('A darabszám 2 és 200 közötti egész szám legyen.')
        if j.rr and j.ndc not in (None,'') and not str(j.ndc).strip().isdecimal():
            raise ValueError('Az NDC pozitív egész szám legyen.')
        j.samples=100 if j.rr else int(j.samples)
        if not 2<=j.samples<=200:
            raise ValueError('Cpk-hoz 2–200 darabot adj meg.')
        j.seed=int(j.seed) if str(j.seed).strip() else secrets.randbits(64)
        j.cp=None if j.rr or j.cp in ('',None) else number(j.cp)
        j.ndc=None if not j.rr or j.ndc in ('',None) else int(j.ndc)
        j.av_share=None if not j.rr or j.av_share in ('',None) else float(str(j.av_share).replace(',','.').removesuffix('%'))
        if j.ndc is not None and j.ndc<1 or j.av_share is not None and not 0<=j.av_share<100:
            raise ValueError('NDC legalább 1, AV/GRR legalább 0 és 100% alatt legyen.')
        if j.policy and not Path(j.policy).is_file():
            raise ValueError('A kiválasztott tűrésbeállítás nem található.')
        return
    if j.audit:
        if j.rr and j.basis not in BASIS.values():
            raise ValueError('Ismeretlen R&R-számítás.')
        if j.mode not in range(len(MODES)+(0 if j.rr else 1)):
            raise ValueError('Ismeretlen auditmód.')
        if j.rr and j.limit and number(j.limit, True) > 100:
            raise ValueError('Az R&R határa legfeljebb 100%.')
        if not j.rr and j.limit:
            number(j.limit)
        if j.mode==4:
            if j.default_target:
                number(j.default_target)
            if j.seed:
                int(j.seed)
        elif j.mode:
            interval(j.low, j.high, j.rr, j.basis)
            if j.seed:
                int(j.seed)
    else:
        if j.policy and not Path(j.policy).is_file():
            raise ValueError('A kiválasztott tűrésbeállítás nem található.')
        checking=getattr(j,'check_only',False)
        if not j.rr and any(k in (0,1) for k,_ in input_groups(j)):
            if not str(getattr(j,'trace_target',50)).isdecimal() or int(getattr(j,'trace_target',50))<1:
                raise ValueError('A várt darabszám pozitív egész szám legyen.')
        if not checking and not getattr(j,'prompt_headers',False):
            checked_header(j.rr,[j.product,j.product_id,j.tool] if j.rr else [j.product,j.tool])
        if not checking and (not Path(j.template).is_file() or not Path(j.template).name.lower().endswith('.xlsx')):
            raise ValueError('Válassz egy létező XLSX-sablont.')
        for kind,items in input_groups(j):
            if kind>=3 and not items[0].is_dir():
                raise ValueError(f'Hiányzó mappa: {items[0]}')
            if kind>=3 and Path(j.output).expanduser().resolve().is_relative_to(items[0].resolve()):
                raise ValueError('A célmappa a bemeneti mappán kívül legyen.')


def audit_report(j, src, dest, ask):
    import cpk_measurement_audit as ca
    import rr_measurement_audit as ra
    if not hasattr(ca, 'peer_warnings') or not hasattr(ra, 'regression_reason'):
        raise RuntimeError('Másold a program mellé mindkét GUI-kompatibilis auditfájlt.')
    if src.name.startswith('~$') or src.suffix.lower() != '.xlsx' or not src.is_file():
        raise ValueError('Válassz mentett XLSX-riportot.')
    limits=getattr(j,"limits",{})
    opts = SimpleNamespace(input=src, output_dir=dest, batch=j.mode in (1,2,3),
        audit_only=not j.mode, seed=int(j.seed) if j.mode and j.seed else secrets.randbits(64),
        band=interval(j.low, j.high, j.rr, j.basis) if j.mode in (1,2,3) else None,
        choose_ranges=None, review_actions=None, non_interactive=True, basis=j.basis,
        min_dr=limits.get('DR'), min_sicc=limits.get('SICC'), min_ndc=limits.get('NDC',5),
        separate=getattr(j,'separate',False),extra_limits=limits, sheet=getattr(j,'audit_sheet','') or None,
        default_target=number(j.default_target) if j.mode==4 and j.default_target else None,
        threshold=None if j.rr or not j.limit else number(j.limit),
        max_rr=number(j.limit, True) if j.rr and j.limit else 10)
    if j.mode==4:
        def choose(*values):
            value=ask('target',(src.name,*values))
            if value is None:
                raise Stopped()
            return None if value=='skip' else number(value)
        opts.choose_target=choose
        opts.confirm_overshoot=lambda *values:ask('overshoot',(src.name,*values))
    if opts.batch and getattr(j,'allow_loss',False):
        if not hasattr(ra,'regression_changes') or 'allow_loss' not in inspect.signature(ca.batch_sample).parameters:
            raise ValueError('Frissítsd mindkét auditprogramot a romló mutatók áttekintéséhez.')
        opts.confirm_loss=lambda key,name,losses: ask('loss',(src.name,key,name,losses))
    if j.mode in (2,3):
        opts.confirm_conforming=lambda rows: ask('conforming',(src.name,rows,opts.pass_rule))
    if j.mode==2:
        opts.choose_ranges=lambda rows,band: ask('ranges',(src.name,rows,band,opts.conforming_keys,opts.pass_rule))
    if j.rr:
        if j.review:
            opts.review_actions=lambda rows: ask('actions',(src.name,rows))
        ra.audit(src,opts)
    else:
        target = ca.output_path(src,opts,src) if j.mode else dest/(src.stem+'_AUDITED.xlsx')
        ca.process_report(opts,src,target)
    j.peer_alerts=[dict(w,file=dest.name+' / '+src.name) for w in opts.peer_alerts]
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


def excel_reports(job,src,dest,ask,notify):
    import source_review as review
    rows=review.scan(job,src,dest,Path(__file__).with_name(WIDE))
    checking=getattr(job,'check_only',False)
    policy=Path(job.policy) if job.policy else src.parent/'tolerance_config.json'
    if not job.policy and not policy.exists():
        policy=HOME/'tolerance_config.json'
    if not policy.is_file():
        raise ValueError('Hiányzik a közös tűrésbeállítás.')
    for row in rows:
        row['status']='READY' if row['ready'] else 'BLOCKED'
    review.log_overview(dest,rows)
    eligible=[i for i,r in enumerate(rows) if r['ready']]
    if checking:
        selected=eligible
    else:
        selected=ask('sheets',(src.name,job.rr,rows))
        if selected is None:
            raise Stopped()
        if not set(selected)<=set(eligible):
            raise ValueError('Nem feldolgozható munkalap.')
    def choose(title,detail,options):
        reply=ask('source_choice',(title,detail,options))
        if reply is None:
            raise Stopped()
        return reply
    failures=0
    for i,row in enumerate(rows):
        label=f"{row['sheet']}  •  {row['parser']}"
        if i not in selected:
            if row['ready']:
                row['status']='SKIPPED'
            notify('result',(dest/'sheets.csv',f"{label} • Kihagyva. "+' • '.join(row['issues'])))
            continue
        try:
            files,raw=review.prepare(job,row,policy,choose)
            sub=SimpleNamespace(**vars(job))
            sub.paths=files
            sub.source=2
            sub.policy=str(policy)
            sub.caption=f"{src.name}  /  {row['sheet']}"
            if raw or checking:
                sub.mismatch='include'
            row['status']='CHECKED' if checking else 'GENERATED'
            results=generate(sub,files,row['folder'],ask)
            for report in results:
                notify('result',(report,f'{label} • {len(files)} mérés. {getattr(sub,"chroma_note","")} Excelben számoltasd újra.'))
        except review.SkipSheet:
            row['status']='REVIEW' if checking else 'SKIPPED'
            notify('result',(row['folder']/'differences.csv',label+' • A jellemzőlistát ellenőrizd.'))
        except (Exception,SystemExit) as exc:
            failures+=1
            traceback.print_exc()
            row['status']='ERROR'
            row['issues'].append(str(exc))
            notify('error',(dest,f'{label} • {exc}'))
        finally:
            review.log_overview(dest,rows)
    review.log_overview(dest,rows)
    summary=f"{src.name} • {len(rows)} lap, {sum(r['status']=='GENERATED' for r in rows)} riport. "
    summary+=f"{sum(r['status'] in ('BLOCKED','SKIPPED','REVIEW','ERROR') for r in rows)} kimaradt."
    notify('result',(dest/'sheets.csv',summary))
    return failures+sum(r['status']=='BLOCKED' for r in rows)


def sheet_dialog(root,data):
    name,rr,rows=data
    win=modal(root,'Munkalapok  /  '+('R&R' if rr else 'Cpk'),1110,630)
    ttk.Label(win,text=name,style='Head.TLabel',wraplength=790).pack(anchor='w',padx=14,pady=8)
    ttk.Label(win,text='Minden kijelölt lap külön riportot kap. A darabszám a különböző gyári számokat jelenti.\n'
              'Ctrl vagy Shift segítségével több lapot is kijelölhetsz. A piros sorok kimaradnak.',wraplength=790).pack(anchor='w',padx=14)
    bar=ttk.Frame(win)
    bar.pack(side='bottom',fill='x',padx=10,pady=8)
    info=tk.StringVar(value='Kattints egy sorra a részletekért.')
    ttk.Label(win,textvariable=info,wraplength=780).pack(side='bottom',anchor='w',padx=12,pady=6)
    view=table(win,[('Munkalap',160),('Forrás',90),('Mérés',70),('Darab',70),('Jellemző',88),('Megjegyzés',520)])
    valid=[]
    for i,r in enumerate(rows):
        if r['ready']:
            valid.append(str(i))
        view.insert('','end',iid=str(i),values=(r['sheet'],r['parser'],r['runs'],r['ids'],r['chars'],
                    ' • '.join(r['issues']) or 'Rendben'),tags=('error' if not r['ready'] else 'alt' if i%2 else '',))
    if valid:
        view.selection_set(*valid)
    def details(event):
        if view.focus():
            r=rows[int(view.focus())]
            info.set(r['sheet']+'  •  '+(' • '.join(r['issues']) or 'Rendben'))
    view.bind('<<TreeviewSelect>>',details)
    answer=None
    def accept():
        nonlocal answer
        chosen=[int(i) for i in view.selection() if i in valid]
        if valid and not chosen:
            messagebox.showwarning('Munkalapok','Válassz legalább egy feldolgozható lapot.',parent=win)
            return
        answer=chosen
        win.destroy()
    btn(bar,'Mégse',win.destroy)
    if valid:
        btn(bar,'Mind kijelölése',lambda:view.selection_set(*valid))
    btn(bar,'Kijelöltek feldolgozása' if valid else 'Csak az összesítőt kérem',accept,True,'right')
    root.wait_window(win)
    return answer


def source_choice(root,data):
    title,details,options=data
    win=modal(root,title,880,540)
    ttk.Label(win,text=title,style='Head.TLabel').pack(anchor='w',padx=12,pady=8)
    bar=ttk.Frame(win)
    bar.pack(side='bottom',fill='x',padx=10,pady=8)
    box=ScrolledText(win,wrap='word',height=7,font=('Consolas',10))
    box.pack(fill='x',padx=10)
    box.insert('end',details)
    box.configure(state='disabled')
    view=table(win,[('Válassz egy lehetőséget',800)],height=6)
    view.configure(selectmode='browse')
    for i,(_,label) in enumerate(options):
        view.insert('','end',iid=str(i),values=(label,))
    answer=None
    def accept():
        nonlocal answer
        if not view.selection():
            messagebox.showinfo(title,'Jelöld ki, melyik lehetőséget kéred.',parent=win)
            return
        answer=options[int(view.selection()[0])][0]
        win.destroy()
    btn(bar,'Futás megszakítása',win.destroy)
    btn(bar,'Tovább',accept,True,'right')
    root.wait_window(win)
    return answer


def generate(j, items, dest, ask):
    """Call the original converters and generators only in private output folders."""
    import dcl_groupper_for_randr as group
    src = items[0]
    root = dest/'DCL'
    base = src if src.is_dir() else src.parent
    if j.source==CSV_KIND:
        import csv_study
        if not getattr(j,'csv_mode',False):
            raise ValueError('A CSV-próba csak a külön szimulációs nézetben indítható.')
        if not j.policy:
            local=base/'tolerance_config.json'
            j.policy=str(local if local.is_file() else HOME/'tolerance_config.json')
        def build_trial(root,cfg):
            trial=SimpleNamespace(**vars(j))
            trial.synthetic_mark=csv_study.MARK
            trial.policy=str(cfg)
            trial.gravir=trial.strict=False
            return build_reports(trial,root,ask)
        return csv_study.generate(j,src,dest,ask,build_trial)
    if j.source in (0,1):
        raise ValueError('Excelhez a munkalapok ellenőrzésével indítsd a feldolgozást.')
    if j.source in (2,3):
        files=items if j.source==2 else dcls(src)
        if not files:
            raise ValueError('A mappában nincs .dcl. Ha almappákban vannak, válaszd a Csoportosított DCL gombot.')
        if not hasattr(j,'caption') and not getattr(j,'check_only',False):
            from collections import Counter
            if all(group.TRACE_STEM.fullmatch(f.stem) for f in files):
                counts=Counter(group.filename_parts(p)[0] for p in files)
                if not j.rr and len(counts)==10 and set(counts.values())<={9,10}:
                    raise ValueError('Ugyanaz a tíz darab 9–10 alkalommal. Ellenőrizd az R&R módot.')
                if j.rr and len(counts)==len(files):
                    raise ValueError('Minden gyári szám csak egyszer szerepel. Ellenőrizd a Cpk módot.')
        if j.rr and len(files)==100:
            if any(f.is_symlink() or not f.is_file() or f.suffix.lower()!='.dcl' for f in files):
                raise ValueError('Hiányzó vagy hibás DCL-fájl.')
            configs={f.parent/'tolerance_config.json' for f in files}
            if not j.policy and len({c.read_bytes() if c.exists() else None for c in configs})>1:
                raise ValueError('Eltérnek a mappák tűrésbeállításai. Válassz közös JSON-t.')
            root=arrange_grid(files,dest,j,ask)
        else:
            stage_files(files,root)
    else:
        if not j.rr and (src/'rr_grouping_manifest.csv').is_file():
            raise ValueError('Ez egy R&R-kiosztás. Válaszd az R&R módot.')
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
    if j.rr and j.source==4:
        import rrmain
        slots=rrmain.discover(root,getattr(j,'incomplete',False))
        if all(slots):
            root=arrange_grid(slots,dest,j,ask,True)
            if (base/'tolerance_config.json').is_file():
                shutil.copy2(base/'tolerance_config.json',root)
        else:
            layout='\n'.join(f'{ROUNDS[i//10]}  ·  {i%10+1:02}  ·  {p.name if p else "HIÁNYZIK"}'
                              for i,p in enumerate(slots))
            if not ask('mapping',layout):
                raise Stopped()
    elif j.rr and root!=dest/'rr_rounds':
        raw = [p for p in [root,*root.iterdir()] if p.is_dir() and dcls(p)]
        if len(raw)!=1:
            raise ValueError('R&R-hez egyetlen mérési sorozat kell. Válassz egy létrehozott DCL-mappát.')
        rounds=dest/'rr_rounds'
        if len(dcls(raw[0]))==100:
            rounds=arrange_grid(dcls(raw[0]),dest,j,ask)
            if (root/'tolerance_config.json').is_file():
                shutil.copy2(root/'tolerance_config.json',rounds)
            return build_reports(j,rounds,ask)
        previous=getattr(group,'input',None)
        def group_answer(prompt):
            if 'hiányzik?' in prompt and not getattr(j,'incomplete',False):
                raise ValueError('Hiányzik egy mérés. Ellenőrizd a fájlokat vagy engedélyezd a hiányos R&R-t.')
            reply=ask('prompt',prompt)
            if reply is None:
                raise Stopped()
            return reply
        group.input=group_answer
        try:
            group.rr_main(['--root',str(raw[0]),'--output',str(rounds),'--time-source',j.time,
                           '--rr-layout','--resolve','--no-pause'])
        finally:
            if previous is None:
                del group.input
            else:
                group.input=previous
        if not rounds.exists():
            raise Stopped()
        if (root/'tolerance_config.json').is_file():
            shutil.copy2(root/'tolerance_config.json',rounds)
        root=rounds
    return build_reports(j,root,ask)


def chroma_review(job, root, ask):
    """Inspect only staged study files. Keep the approved DCL layout intact."""
    import dcl_checker_chromamain as checker
    import tolerance_policy
    from collections import defaultdict
    if job.rr:
        import rrmain
        groups={root:[p for p in rrmain.discover(root,getattr(job,'incomplete',False)) if p]}
    else:
        groups=defaultdict(list)
        for path in checker.discover(root)[1]:
            groups[path.parent].append(path)
    if 'split_names' not in inspect.signature(checker.inspect_file).parameters:
        raise ValueError('A Chroma ellenőrzéshez frissítsd a dcl_checker_chromamain.py fájlt is.')
    checking=getattr(job,'check_only',False)
    pending={}
    audit=[]
    summaries=[]
    total=0
    alerts=0
    for folder,files in groups.items():
        by_name=defaultdict(dict)
        problems=[]
        inspections={}
        config=next((p for p in (folder/'tolerance_config.json',root/'tolerance_config.json',
                                 HOME/'tolerance_config.json') if p.is_file()),None)
        policy=tolerance_policy.load_policy(job.policy or config)
        last_override=max(policy.index_overrides,default=0)
        unsafe=False
        invalid=set()
        blocked={}
        for path in files:
            rel=str(path.relative_to(root))
            try:
                result=checker.inspect_file(path)
            except (UnicodeError,ValueError) as exc:
                result=checker.Inspection(path.read_bytes())
                result.note(0,'','','ERROR',str(exc))
            inspections[path]=result
            for line,name,value,x,y,action,reason,*specs in result.audit:
                if action=='SPLIT':
                    by_name[name].setdefault(path,[]).append((line,x,y))
                if action in ('ERROR','WARNING'):
                    problems.append(f'{rel}  /  {line}. sor  /  {name}  ·  {reason}')
                    if action=='ERROR':
                        invalid.add(name.casefold())
                        if not name:
                            unsafe=True
        options=[]
        for name,occurrences in by_name.items():
            first=next(iter(occurrences.values()))
            line,x,y=first[0]
            if (unsafe or name.casefold() in invalid or len(occurrences)!=len(files)
                    or any(len(v)!=len(first) for v in occurrences.values())):
                blocked[name]='Nem bontható biztonságosan minden fájlban.'
                problems.append(f'{name} – {blocked[name]}')
                continue
            if last_override:
                # A split changes the indices of every subsequent characteristic.
                source=inspections[files[0]].original.decode('utf-8-sig')
                index=sum(bool(v.strip()) for v in source.splitlines()[1:line])
                if index<=last_override:
                    blocked[name]='A bontás sorszámhoz kötött tűrést érintene. Ellenőrizd az index_overrides beállítást.'
                    problems.append(f'{name} – {blocked[name]}')
                    continue
            options.append((name,x,y,len(first)*len(files)))
        allowed={row[0] for row in options}
        selected=set()
        label=getattr(job,'caption',str(job.paths[0].parent if job.source==2 else job.paths[0]))
        if folder!=root:
            label+=f'  /  {folder.relative_to(root)}'
        if not checking and (options or problems):
            reply=ask('chroma',(label,len(files),options,problems))
            if reply is None:
                raise Stopped()
            selected=set(reply)
            if not selected<=allowed:
                raise ValueError('A kijelölt jellemző nem bontható minden mérésben.')
        alerts+=len(problems)
        for problem in problems:
            print('Chroma:',problem)
        for path,result in inspections.items():
            rel=str(path.relative_to(root))
            split=0
            for line,name,value,x,y,action,reason,*specs in result.audit:
                if action=='SPLIT':
                    if name in selected:
                        split+=1
                    elif name not in allowed:
                        action,reason='BLOCKED',blocked[name]
                    else:
                        action='AVAILABLE' if checking else 'KEPT'
                elif action=='NORMALIZE':
                    action,reason='KEPT','Existing axes preserved'
                audit.append((rel,line,name,value,x,y,action,reason,*specs))
            if split:
                revised=checker.inspect_file(path,split_names=selected)
                if revised.original!=result.original or revised.pairs!=split:
                    raise ValueError(f'Közben megváltozott a mérés. {rel}')
                pending[path]=(result.original,revised.proposed)
            summaries.append((rel,result.records,result.pairs,result.axes,result.unknown,
                              result.warnings,result.errors,result.records+split,
                              'CHECK' if checking else 'SPLIT' if split else 'KEPT',0))
            total+=split
    output=root
    if pending:
        output=root.parent/'chroma_xy'
        shutil.copytree(root,output)
        for path,(original,proposed) in pending.items():
            target=output/path.relative_to(root)
            if target.read_bytes()!=original:
                raise ValueError(f'Időközben megváltozott a forrás. {path.name}')
            checker.replace_file(target,proposed)
    checker.write_csv(root.parent/'dcl_audit.csv',checker.AUDIT_HEADER,audit)
    checker.write_csv(root.parent/'dcl_chroma_summary.csv',checker.SUMMARY_HEADER,summaries)
    found=sum(row[2] for row in summaries)
    job.chroma_note=f'Chroma: {found} pár, {total} bontás, {alerts} jelzés.'
    print(job.chroma_note)
    return output


def chroma_dialog(root,data):
    label,count,options,problems=data
    win=modal(root,'Chroma  /  X és Y szétválasztása',940,610)
    ttk.Label(win,text=f'{count} DCL  •  {len(options)} bontható jellemző  •  {len(problems)} jelzés',
              style='Head.TLabel').pack(anchor='w',padx=14,pady=8)
    ttk.Label(win,text=label,wraplength=730).pack(anchor='w',padx=14)
    ttk.Label(win,text='Jelölj ki egy vagy több sort Ctrl vagy Shift segítségével. A választás az összes mérésre érvényes.\n'
              'Az azonos nevű sorok együtt változnak. Az eredeti fájlok megmaradnak.',wraplength=740).pack(anchor='w',padx=14,pady=6)
    bar=ttk.Frame(win)
    bar.pack(side='bottom',fill='x',padx=8,pady=8)
    answer=None
    def finish(names):
        nonlocal answer
        answer=names
        win.destroy()
    btn(bar,'Mégse',win.destroy)
    btn(bar,'Maradjon egyben',lambda:finish([]))
    if problems:
        box=ScrolledText(win,height=5,wrap='word',font=('Consolas',9))
        box.pack(side='bottom',fill='x',padx=12)
        box.insert('end','\n'.join(problems))
        box.configure(state='disabled')
    if options:
        view=table(win,[('Jellemző',330),('Első X',115),('Első Y',115),('Párok száma',105)])
        for i,row in enumerate(options):
            view.insert('','end',iid=str(i),values=row,tags=('alt' if i%2 else '',))
        def apply_selected():
            names=[options[int(i)][0] for i in view.selection()]
            if names:
                finish(names)
            else:
                messagebox.showinfo('Chroma','Előbb jelölj ki legalább egy sort.',parent=win)
        btn(bar,'Mind kijelölése',lambda:view.selection_set(*view.get_children()))
        btn(bar,'Kijelöltek bontása',apply_selected,True,'right')
    else:
        ttk.Label(win,text='Nincs biztonságosan bontható pár. Nézd meg a jelzéseket.',wraplength=690).pack(pady=12)
    root.wait_window(win)
    return answer


def build_reports(j,root,ask):
    import cpkmain
    import rrmain
    module=rrmain if j.rr else cpkmain
    fields=header_fields(j.rr)
    headers={}
    mark=getattr(j,'synthetic_mark','')
    if not mark and getattr(j,'chroma',False):
        root=chroma_review(j,root,ask)
    # Match the CLI's root-first, case-insensitive directory order for the prompt caption.
    folders=[]
    if not j.rr and not mark and getattr(j,'prompt_headers',False):
        for directory,children,files in os.walk(root):
            children.sort(key=lambda name:(name.casefold(),name))
            if any(name.lower().endswith('.dcl') and (Path(directory)/name).is_file() for name in files):
                folders.append(Path(directory).relative_to(root))
    number=0
    def answer(prompt):
        nonlocal number
        key=prompt.strip()
        if key==fields[0][0]:
            number+=1
            if getattr(j,'prompt_headers',False):
                source=j.paths[0]
                caption=getattr(j,'caption',str(source.parent if j.source==2 else source))
                if number<=len(folders) and folders[number-1]!=Path('.'):
                    caption+=f'  /  {folders[number-1]}'
                values=ask('header',(caption,bool(mark)))
                if values is None:
                    raise Stopped()
            elif mark:
                values=[mark]*len(fields)
            else:
                values=[j.product,j.product_id,j.tool] if j.rr else [j.product,j.tool]
            values=checked_header(j.rr,values)
            if mark and values[0]!=mark:
                values[0]=f'{mark} - {values[0]}'
                checked_header(j.rr,values)
            headers.update((field[0],value) for field,value in zip(fields,values))
        if key in headers:
            return headers[key]
        reply=ask('prompt',prompt)
        if reply is None:
            raise Stopped()
        return reply
    previous=getattr(module,'input',None)
    flags=['--root',str(root),'--template',j.template,'--no-pause','--quiet']
    if j.gravir:
        flags.append('--ignore-gravir-identifier')
    if j.strict:
        flags.append('--strict-limits')
    if not mark:
        if getattr(j,'accept',False):
            flags.append('--accept-inferred')
        flags.extend(['--characteristic-mismatch',getattr(j,'mismatch','ask')])
        if j.rr and getattr(j,'incomplete',False):
            flags.append('--allow-incomplete')
        if getattr(j,'check_only',False):
            flags.append('--check')
    if j.policy:
        flags.extend(['--tolerance-config',j.policy])
    elif not (root/'tolerance_config.json').exists() and not (HOME/'tolerance_config.json').is_file():
        raise ValueError('Hiányzik a közös tolerance_config.json. Válaszd ki a beállításoknál.')
    module.input=answer
    try:
        module.main(flags)
    finally:
        if previous is None:
            del module.input
        else:
            module.input=previous
    if getattr(j,'check_only',False):
        return []
    results=sorted(root.rglob('*.xlsx'))
    if not results:
        raise ValueError('Nem készült riport. Ellenőrizd a forrásokat és a naplót.')
    return results


def audit_status(value: object) -> str:
    """Keep unknown status codes readable and use only text as lookup keys."""
    if value is None:
        return 'Ismeretlen állapot'
    return str(value).strip() or 'Ismeretlen állapot'


def trial_rows(path):
    from openpyxl import load_workbook
    book=load_workbook(path,read_only=True,data_only=True)
    labels={'SYNTHETIC_VALIDATED':'Sikeres próba','SYNTHETIC_DEGRADED':'Jóváhagyott romlás','NOT_EVALUABLE':'Nem értékelhető',
            'PASS':'Megfelelő','NO_VALID_SAMPLE':'Nincs megfelelő minta','SKIPPED':'Kihagyva',
            'REVIEW':'Ellenőrizendő','FLAG':'Eltérés'}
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
            status=audit_status(r[6])
            rows.append((r[1],r[0],fmt(r[3]),fmt(r[4]),fmt(r[5]),labels.get(status,status)))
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
            counts: Counter[str]=Counter()
            scores=[]
            for row in sheets[-1].iter_rows(min_row=5,values_only=True):
                if not row or row[0] is None:
                    break
                status=audit_status(row[6])
                counts[status]+=1
                if status=='SYNTHETIC_VALIDATED' and isinstance(row[5],(int,float)):
                    scores.append(row[5])
            labels={'PASS':'megfelelő','REVIEW':'ellenőrizendő','FLAG':'eltérés','SKIPPED':'kihagyva',
                    'NOT_EVALUABLE':'nem értékelhető','NO_VALID_SAMPLE':'sikertelen próba',
                    'SYNTHETIC_VALIDATED':'sikeres próba','SYNTHETIC_DEGRADED':'jóváhagyott romlás'}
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
    jobs=input_groups(j)
    failed=0
    shared_header=None
    for i,(kind,items) in enumerate(jobs,1):
        src=items[0]
        dest=run/f'{i:03}'
        dest.mkdir()
        if j.audit:
            label=src.name
        elif kind in (0,1):
            label=f'Excel  •  {src.name}  •  Munkalapok ellenőrzése…'
        elif kind==CSV_KIND:
            label='CSV PRÓBA · '+src.name
        else:
            label=f'{SOURCES[kind]}  ·  {src.parent.name if kind==2 else src.name}'
        notify('step',(i,len(jobs),label))
        with (dest/'naplo.txt').open('w',encoding='utf-8') as log:
            def prompt(kind,data):
                nonlocal shared_header
                log.flush()
                if kind=='header':
                    if shared_header is not None:
                        return shared_header
                    reply=ask(kind,data)
                    if reply is None:
                        raise Stopped()
                    values,reuse=reply
                    values=checked_header(j.rr,values)
                    if reuse is True:
                        shared_header=values
                    return values
                if kind=='prompt':
                    return ask(kind,(data,(dest/'naplo.txt').read_text(encoding='utf-8')[-24000:]))
                return ask(kind,data)
            with contextlib.redirect_stdout(log),contextlib.redirect_stderr(log):
                try:
                    if j.audit:
                        result=audit_report(j,src,dest,prompt)
                        summary=report_summary(result,j.rr,j.mode)
                        if j.peer_alerts:
                            notify('peers',j.peer_alerts)
                            summary+=f'  ·  {len(j.peer_alerts)} kiugró érték'
                        notify('result',(result,summary))
                    else:
                        study=SimpleNamespace(**{**vars(j),'source':kind,'paths':items})
                        if kind in (0,1):
                            failed+=excel_reports(study,src,dest,prompt,notify)
                            continue
                        for result in generate(study,items,dest,prompt):
                            notice='Hiányos vizsgálat is engedélyezve. ' if getattr(j,'incomplete',False) else ''
                            note=getattr(study,'chroma_note','')
                            notify('result',(result,f'{label} • {notice}{note} Excelben számoltasd újra.'))
                        if getattr(j,'check_only',False):
                            log.flush()
                            note=getattr(study,'chroma_note','')
                            notify('result',(dest/'naplo.txt',f'{label} • {note} Ellenőrizve. A figyelmeztetéseket nézd meg a naplóban.'))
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
        send('done',f'Befejezve. Hibás vagy nem feldolgozható bemenetek száma: {errors}.' if errors else
             ('Bemenet ellenőrizve. Riport nem készült.' if getattr(j,'check_only',False) else 'Befejezve. Nézd meg az eredménylistát.'))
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
    view.tag_configure('alt',background='#f6f4eb')
    view.tag_configure('off',foreground='#60645b')
    view.tag_configure('ok',foreground='#246340')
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


def confirm_passing(root,data):
    name, rows, rule=data
    win=modal(root,'Már megfelelő jellemzők',825,515)
    body=ttk.Frame(win,padding=16)
    body.pack(fill='both',expand=True)
    tk.Label(body,text=f'!   {len(rows)} jellemző már megfelel   /   {rule}',bg=AMBER,fg=INK,
             font=('Consolas',13,'bold'),anchor='w',padx=10,pady=8).pack(fill='x')
    ttk.Label(body,text=name,wraplength=730).pack(anchor='w',pady=6)
    ttk.Label(body,text='Ezekhez is kérsz külön próbaadatokat? Az eredeti mérések megmaradnak. '
              'Más mutatóknál még lehet eltérés.',wraplength=730).pack(anchor='w')
    buttons=line(body)
    buttons.pack_configure(side='bottom')
    answer=None
    def decide(value):
        nonlocal answer
        answer=value
        win.destroy()
    btn(buttons,'Megszakítás',win.destroy)
    btn(buttons,'Ezekhez is kérek próbát',lambda:decide(True),side='right')
    btn(buttons,'Megfelelők kihagyása',lambda:decide(False),True,'right')
    view=table(body,[('Hely',75),('Jellemző',310),('Mért érték',145),('Kért tartomány',170)])
    for i,(key,label,value,low,high) in enumerate(rows):
        view.insert('','end',values=(key,label,f'{value:.8g}',f'{low:g} – {high:g}'),
                    tags=('alt',) if i%2 else ())
    win.bind('<Escape>',lambda e:win.destroy())
    win.bind('<Return>',lambda e:decide(False))
    root.wait_window(win)
    return answer


def review_exception(root,kind,data):
    if kind=='loss':
        src,key,name,changes=data
        title='Figyelem! Romló mutatók'
        question=f'{src}  /  {key}  /  {name}\nCsak külön próbalapra kerülhet. A mért adatok megmaradnak.'
        lines=changes
        approve='Romlással is kérem a próbát'
        decline='Kihagyás'
    else:
        src,rows=data
        title='Ezek alsó és felső határok?'
        question=f'{src}  /  A névleges érték a két szám közé esik. Ellenőrizd az adatlapot! '
        lines=[f'{name}    {low} … {high}' for name,low,high in rows]
        approve='Igen, abszolút határok'
        decline='Ezek kimaradnak'
    win=modal(root,title,820,510)
    ttk.Label(win,text=title,style='Title.TLabel').pack(anchor='w',padx=14,pady=8)
    ttk.Label(win,text=question,wraplength=740).pack(anchor='w',padx=14)
    bar=ttk.Frame(win)
    bar.pack(side='bottom',fill='x',padx=10,pady=10)
    detail=ScrolledText(win,wrap='word',font=('Consolas',10))
    detail.pack(fill='both',expand=True,padx=12,pady=8)
    detail.insert('end','\n'.join(lines))
    detail.configure(state='disabled')
    reply=None
    def answer(value):
        nonlocal reply
        reply=value
        win.destroy()
    btn(bar,'Megszakítás',win.destroy)
    btn(bar,approve,lambda:answer(True),side='right')
    btn(bar,decline,lambda:answer(False),True,'right')
    win.bind('<Escape>',lambda e:win.destroy())
    root.wait_window(win)
    return reply


def review_table(root,j,kind,data):
    csv_mode=kind=='csv_ranges'
    if csv_mode:
        filename,source_rows,band,skipped=data
        details={r['index']:r for r in source_rows}
        data=(filename,[(r['index'],r['name'],r['measured']) for r in source_rows],band)
    if kind=='conforming':
        return confirm_passing(root,data)
    passing=data[3] if len(data)>3 else set()
    rule=data[4] if len(data)>4 else ''
    action=kind=='actions'
    name, rows=data[:2]
    win=modal(root, name, 1110, 695)
    body=ttk.Frame(win,padding=16)
    body.pack(fill='both',expand=True)
    title='R&R  /  Intézkedési terv' if action else 'Próbaadatok  /  Jellemzők kiválasztása'
    ttk.Label(body,text=title,style='Title.TLabel').pack(anchor='w')
    unit='%' if j.rr else 'Cpk'
    tip=('Minden sor külön jelzés. Jelöld ki a sorokat, majd válassz teendőt.' if action else
         f'Megfelelés: {rule}. Kezdetben minden sor kimarad. Jelölj ki sorokat, majd kattints a Beállítás a kijelöltekre gombra.')
    if csv_mode:
        tip=f'CSV-próba  /  {len(rows)} használható sor, {len(skipped)} kimarad. Ellenőrizd a határokat! A célok egysége: {unit}.'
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
          [('Hely',80),('Jellemző',265),('Mért eredmény',145),('Állapot',118),('Alsó cél',105),
           ('Felső cél',105),('Próba',100)])
    if csv_mode:
        cols[3]=('LSL … USL',180)
        cols[1]=('Jellemző',205)
        cols[2]=('CSV-érték',120)
    view=table(body,cols)
    choices={k:data[2] for k in details} if csv_mode else {}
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
        if csv_mode:
            record=details[r[0]]
            spec=record['spec']
            return (r[0],r[1],record['value'],f'{spec.lsl} … {spec.usl}',*(band or ('—','—')),'Igen' if band else 'Kimarad')
        return (r[0],r[1],f'{r[2]:.8g}','Megfelelő' if r[0] in passing else 'Eltérő',*(band if band else ('—','—')),'Igen' if band else 'Kimarad')

    def describe(event=None):
        items=view.selection()
        counter.configure(text=f'{len(items)} kijelölve   /   {len(view.get_children())} látható   /   {len(rows)} összesen')
        text='Ctrl vagy Shift segítségével több sort is kijelölhetsz. A keresés csak a listát szűri.'
        if items:
            i=int(items[0])
            r=rows[i]
            if action:
                text=f"{r['criterion']}   •   {r['detail']}\nJavaslat: {r['recommended_action']}\nTerv: {choices.get(i, ('',''))[1]}"
            elif csv_mode:
                item=details[r[0]]
                text=(f"{item['measure']}   ID1={item['id1']}   ID2={item['id2']}\n"
                      f"CSV: {item['lowlimit']} / {item['highlimit']}   →   {item['spec'].mode}   "
                      f"({item['spec'].reason})   |   Szimuláció, nem mérési eredmény.")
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
                band=(csv_band if csv_mode else interval)(low.get(),high.get(),j.rr,j.basis)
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
        if csv_mode and not choices:
            messagebox.showerror('CSV','Legalább egy jellemző kell.',parent=win)
            return
        if not action and not (choices.keys() & passing) and not messagebox.askokcancel('Próbaadatok',
                f'{len(choices)} jellemzőhöz készül próba, {len(rows)-len(choices)} kimarad. Folytatod?',parent=win):
            return
        result=choices
        win.destroy()

    btn(bar,'Minden látható sor',lambda:view.selection_set(view.get_children()))
    if csv_mode and skipped:
        btn(bar,'Kimaradók',lambda:messagebox.showinfo('Kihagyott sorok','\n'.join(
            f'{i}  {name} – {why}' for i,name,why in skipped[:30])+('\n…' if len(skipped)>30 else ''),parent=win))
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


def target_dialog(root,data):
    filename,name,row,original,default,threshold,retry=data
    prompt=f'{filename}  /  {row}. sor  /  {name}\nCpk = {original:.6g}  •  határ = {threshold:g}\n'
    if retry:
        prompt+='Ezzel a céllal nem sikerült a próba. Adj másikat vagy hagyd ki.\n'
    while True:
        raw=simpledialog.askstring('Cpk-próba',prompt+'Minimum Cpk (üresen kihagyás)',initialvalue=f'{default:g}',parent=root)
        if raw is None:
            return None
        if not raw.strip():
            return 'skip'
        try:
            target=number(raw)
        except ValueError as exc:
            messagebox.showwarning('Cpk',str(exc),parent=root)
            continue
        if target>=max(1.33,threshold) or messagebox.askyesno('Cpk','A cél az audithatár vagy 1,33 alatt van. Kéred így is a próbát?',parent=root):
            return target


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
    style.configure('TButton',padding=(10,6),background='#eae6d9',borderwidth=0)
    style.map('TButton',background=[('active','#f7d180')])
    style.configure('Main.TButton',font=('Segoe UI',10,'bold'),background=TEAL,foreground='white')
    style.map('Main.TButton',background=[('active','#812a09')])
    style.configure('Head.TLabel',font=('Consolas',13,'bold'),foreground=NAVY)
    style.configure('Title.TLabel',font=('Segoe UI',16,'bold'),foreground=NAVY)
    style.configure('Note.TLabel',foreground='#55584f',font=('Segoe UI',10))
    style.configure('TEntry',padding=5)
    style.configure('TCombobox',padding=5)
    style.configure('Treeview',rowheight=28,background='white',fieldbackground='white')
    style.configure('Treeview.Heading',padding=6,background=NAVY,foreground='white',font=('Consolas',10,'bold'))
    style.map('Treeview.Heading',background=[('active','#44463f')])
    style.map('Treeview',background=[('selected',NAVY)],foreground=[('selected','white')])
    style.configure('Horizontal.TProgressbar',background=TEAL,troughcolor=PAPER)


GUIDE = """cpk+rr 101  •  Van száz .dcl-em, most akkor mi van?

Én első körben megkérdezném azt, aki mérte, hogy hány panelt adtak a kezébe. Ha tízet, akkor attól, hogy tízszer végigzongorázta őket a teszteren, még mindig tíz paneled van. Ennyire egyszerű volna a gyártás, már rég hazamentünk volna.

1. Cpk vagy R&R?

Sorban jöttek le a különböző darabok a gyártásból, és arra vagy kíváncsi, mennyire férsz bele a tűrésbe? Cpk.

A, B és C ugyanazt a tíz darabot mérte meg fejenként háromszor? R&R. Ez 90 mérés. A maradék tíz nálunk az EXTRA kör. Ha B második körében csak kilenc .dcl van, derítsd ki, melyik hiányzik. Az EXTRA-ból találomra áthúzol egyet, és a darabszám már stimmel is. A mérésed meg mehet a levesbe.

2. Hova kattintsak?

Ha a teszterből most szedted ki az adatot, fent válaszd a RIPORT KÉSZÍTÉSE gombot, mellette Cpk vagy R&R, aztán Mért adatok. A pluszjeles gombokkal adhatsz hozzá forrást. Van Tracey Excel, Wide Excel (HVCH), külön .dcl, mappa meg Csoportosított DCL. A Wide-nál egy sorban van egy komplett mérés. R&R-nél, ha már szétpakoltad a tíz kört, azt a mappát add meg, amiben mind a tíz benne van.

Ha van egy Tracey meg egy Wide Exceled, mind a kettőt hozzáadhatod. Külön futnak. Az egy mappából kijelölt .dcl-ek viszont együtt mennek. Tallózd be a bázis Excelt, válassz célmappát, aztán lent kattints a Cpk-riport készítése vagy az R&R-riport készítése gombra.

Excelhez az automatikus felismerést válaszd. A program minden lapnál kiírja, hány mérés készült és hány külön darabról. Egy lap egy vizsgálat. Ha az ötven méréshez csak huszonkilenc gyári szám van, akkor nincs ötven külön darabod. Cpk-nál eldöntheted, az első vagy az utolsó mérést kéred darabonként. Ha nem tudod, melyik érvényes, hagyd ki a lapot.

Ha ugyanahhoz a jellemzőhöz két előírás tartozik, nézd meg a rajzot. Csak az igazolt határt válaszd. Ha nincs ilyen, hagyd meg a nyers adatot. A sheets.csv megmutatja, mi lett a lapokkal, a decisions.csv pedig azt, milyen döntés alapján készült a riport.

Indítás után felugrik a fejléc. Cpk-nál a termék megnevezését és a mérőeszköz azonosítóját írd be. R&R-nél a termék neve, azonosítója és a mérőeszköz neve kell. Ha mindegyikhez ugyanaz megy, pipáld be, és ebben a futásban többet nem kérdez. A CSV-próbánál is kéri ezeket, a próba jelölése megmarad.

Ha kész a riport, nyisd meg Excelben, Ctrl+Alt+F9, mentés, bezárás. Aztán AUDIT → Cpk vagy R&R → Excel hozzáadása. Ctrl-lal többet is kijelölhetsz. Korábban auditált példány is jó, ha benne vannak a mérések. Elsőre hagyd a Csak ellenőrzésen.

Véletlenül hozzáadtad a tegnapit is? Jelöld ki a listában, aztán Kivétel. Ctrl-lal többet is kijelölhetsz. Ha az egész listát újrakezdenéd, Ürítés. Csak az éppen látható lista ürül ki. A gépeden minden fájl és mappa a helyén marad.

Ha száz .dcl-t jelölsz ki R&R-hez, egy táblát kapsz, akkor is, ha több mappából szedted össze őket. Egy vizsgálat fájljait add hozzá. Egy sor egy darab. A1 az első mérő első köre, B2 a második mérő második köre. Jobbra az EXTRA van. A program az azonosító és az idő alapján próbálja sorba rakni őket. Hogy tényleg B mért-e, azt a gép az órából nem tudja. Nézd meg a mérési sorrendet. A számozott mappáknál a meglévő kiosztásból indulunk.

Két mérés felcserélődött? Fogd meg az egyiket és húzd a másikra. Ha egy egész kör ment félre, fent a fejlécet húzd át. Balra a sorszámot megfogva két darabot cserélhetsz. Visszavonás egy lépést megy vissza, Alaphelyzet az egész táblát visszateszi. A pipa után hagyd jóvá. Az rr_grouping_manifest.csv-ben visszakeresheted, melyik fájl hova került.

A További beállítások alatt a Csak a bemenet ellenőrzése végignézi a méréseket. A célmappában napló, másolatok és ellenőrző fájlok lesznek, riport nem. Ha hiányzik egy kör, csak akkor engedd a hiányos R&R-t, ha tudod, melyik hely marad üresen. Hiányos alapmérésből ne adj ki eredményt.

Azonos alsó és felső határnál a Normál megtartja a mérést. A Régi – elfogadás most ugyanezt csinálja. A Szigorú megáll. Ha egy jellemzőnél eltér az előírás, kérdezhet a program, megtarthatod csak a nyers adatot vagy kihagyhatod a jellemzőt. Ez a döntés az egész futásra szól. A várt darabszámot munkalaponként nézzük. A hiányzó méréseket nem pótoljuk.

Auditnál a Fájllista megmutatja, mi kerül sorra. Cpk-nál megadhatod a mérési lap pontos nevét. A Cpk-cél soronként az eltérőkhöz egyenként kér minimumot. Ha üresen hagyod az alapcélt, a határhoz 0,02-t adunk. Amikor már egy konkrét sorról kérdez, töröld ki a számot és nyomj Entert, ha kihagynád. Ha a próba több mint 0,03-mal a minimum fölé megy, még mentés előtt eldöntheted, megtartod-e.

Egy sorban van a két színkoordináta? A Mért adatok alatt hagyd bent a Chroma pipát. Például a 4D1_CIEX sorban 0.3494_0.3645 áll. Jelöld ki és kattints a Kijelöltek bontása gombra. A 4D1_CIEX_X értéke 0.3494 lesz, a 4D1_CIEX_Y pedig 0.3645. A Mind kijelölése után is külön rá kell kattintani a bontásra.

Ha egyben kell, válaszd a Maradjon egyben gombot. Az eredeti DCL-hez nem nyúlunk. A bontott másolatok a chroma_xy mappába mennek. A Csak a bemenet ellenőrzése alatt a dcl_audit.csv-ben látod, mi bontható. Ilyenkor minden egyben marad.

3. Minden PASS, a Cpk meg 0,67. Ezt így hogy?

Van egy 5,2 ohmos, ±1%-os ellenállásod. Az 1% itt 0,052 ohm, vagyis 5,148 és 5,252 között vagy jó. Ha az átlagod 5,24, felfelé maradt 0,012 ohmod. A szórás legyen 0,006. Oszd el a maradékot a szórás háromszorosával, és bumm, megvan a 0,67.

A Cp azt nézi, mekkora a szórásod a teljes tűrésmezőhöz képest. A Cpl alulról, a Cpu felülről számol. A kettő közül a kisebbik a Cpk. A matek többi részét az Excel elintézi. Azt viszont nézd meg, hogy a két határ tényleg az-e, ami az adatlapon virít.

4. Mi a rák az az NDC?

Nagyjából hány csoportba tudod szétválogatni a darabokat a mérés alapján. Ha tíz panelre 2 jön ki, nézd meg, mennyire különböznek egyáltalán. Aztán fogd be ugyanazt a panelt háromszor. Ha nálad is összevissza mér, nézd meg az EV-t, az érintkezést meg a befogást. Ha nálad stabil, a kollégánál is stabil, csak nála mindig több, nézzetek rá az AV-ra és egymás kezére is. Ki hogy rakja be?

A DR és a SICC is abban segít, hogy lásd, a darabok közti különbségből mennyit látsz a mérési zaj mellett.

5. Mit írjak be indításkor?

Ha az előírás szerint az NDC minimum 5, írj be 5-öt. A mért 2 ettől 2 marad, csak kapsz rá egy jelzést. Amire nincs külön előírásod, hagyd üresen. Ha egyikre sincs, Határok kihagyása. A szokásos ellenőrzések ettől még lefutnak.

Ugyanitt döntsd el, hogy a riport másolatába kérsz egy új fület, vagy az egész összesítőt külön Excelbe. Ez az egész listára érvényes. Az eredeti fájlod megmarad.

6. R1, R2, R3, R4 Cpk-ja 2 körül van. R5-é 9. Örülünk?

Majd ha megnéztük, hogy mind az ötöt ohmban mérjük-e, ugyanazok-e a határok és hány tizedest mentett a teszter. A Kiugró értékeknél a hasonló ellenállásokat, LED-fényáramokat és kapacitásokat külön hasonlítjuk össze. R&R-nél is nézd meg, melyik százalékot olvasod. A tűréshez képest 8% és a darabok szóródásához képest 8% két külön dolog.

7. Most tényleg egyesével kell végigkattogtatnom az egészet?

Dehogy. Ha csak az eltérőkhöz kérsz próbát, válaszd a Csak az eltérők módot. R&R-nél mondjuk 5 és 9%-ot adj meg, Cpk-nál 1,70-et és 2,00-t. A program a sávon belül többféle célt választ.

Csak a LED-ek érdekelnek? Kézi kiválasztás → keress rá a LED-re → Minden látható sor → Beállítás a kijelöltekre. Induláskor mindegyik kimarad. A keresés csak elrejti a többit. Ha a korábban beállított sorokat is ki akarod venni, használd a Csak a kijelöltek gombot.

Ha mindenre kíváncsi vagy, Minden értékelhető sor. A 8%-os R&R a 10%-os határnál már jó. A program riportonként rákérdez, hogy ehhez is kérsz-e próbát. A Megfelelők kihagyása után a többivel megy tovább.

NO_VALID_SAMPLE? Nézd meg a próbalapon a Notes oszlopot. Alapból eldobjuk a mintát, ha romlana egy védett mutató. A külön próbalap arra jó, hogy kipróbáld, mi lenne, ha. Terméket az eredeti mérés alapján minősítünk.

8. Van egyetlen CSV-m. Ebből mennyi a Cpk?

Egy darabból ezt senki nem mondja meg. Ha kipróbálnád, mi lenne mondjuk 30 darabbal, RIPORT KÉSZÍTÉSE → Cpk → CSV-próba. Add hozzá a fájlt, válassz bázist, írd be a darabszámot és a célokat. A Cp két határhoz értelmezhető. R&R-nél 90 + 10 mérést szimulálunk. Az NDC és az AV/GRR arány külön megadható. A study % és az NDC összefügg, ha nem férnek össze, hagyd üresen az NDC-t vagy válassz másik célt.

Nézd meg a határokat! A 10 nF mellé írt 20 és 20 százalékban 8–12 nF. A 632 mellé írt 626 és 638 lehet két kész határ. Csak akkor hagyd jóvá, ha ellenőrizted. A SYNTHETIC CSV fülön látod a kihagyott sorokat is. Az egész riport próbaadat.

9. Mi van, ha direkt rosszabb eredményt szeretnék?

AUDIT → Kézi kiválasztás. Pipáld be, hogy a romló mutatókat is mutassa meg. Ha nincs megfelelő próba romlás nélkül, külön ablakban megnézheted, mi mennyiről mennyire változna. Külön jóváhagyás kell hozzá. Az eredeti mérést ilyenkor is békén hagyjuk.

Grat, ha idáig eljutottál. Most nézz bele az első .dcl-be is."""


def show_guide(root):
    win=modal(root,'cpk+rr 101',780,670)
    btn(win,'Bezárás',win.destroy,True,'bottom')
    box=ScrolledText(win,wrap='word',font=('Segoe UI',11),fg=INK,bg='white',
                     padx=20,pady=14,relief='flat',spacing3=4)
    box.pack(fill='both',expand=True)
    box.tag_configure('heading',font=('Segoe UI',13,'bold'),foreground=TEAL)
    for paragraph in GUIDE.splitlines():
        box.insert('end',paragraph+'\n','heading' if paragraph[:1].isdigit() or paragraph.startswith('cpk+rr') else 'body')
    box.configure(state='disabled')
    win.bind('<Escape>',lambda e:win.destroy())
    root.wait_window(win)


def optional_limits(raw, rr):
    limits={}
    for key, text in raw.items():
        text=text.strip().replace(',','.')
        if not text:
            continue
        if key in ('EV','AV'):
            text=text.removesuffix('%')
        try:
            v=float(text)
        except ValueError:
            raise ValueError(f'{key} – adj meg számot vagy hagyd üresen.') from None
        if not math.isfinite(v):
            raise ValueError(f'{key} – véges szám kell.')
        if key=='NDC':
            if not v.is_integer() or v<1:
                raise ValueError('Az NDC legalább 1 legyen, egész számmal.')
            v=int(v)
        elif key=='DR':
            if v<0:
                raise ValueError('A DR nem lehet negatív.')
        elif key=='SICC':
            if v>1:
                raise ValueError('A SICC legfeljebb 1. Például 0,9.')
        elif v<=0 or (rr and v>100):
            raise ValueError(f'{key} – ellenőrizd a határt.')
        limits[key]=v
    return limits


def report_header(root,job,data):
    caption,synthetic=data
    study='R&R' if job.rr else 'Cpk'
    win=modal(root,study+'  /  Riport fejléce',660,430)
    body=ttk.Frame(win,padding=18)
    body.pack(fill='both',expand=True)
    ttk.Label(body,text=study+'  /  Mit írjunk a fejlécbe?',style='Title.TLabel').pack(anchor='w')
    ttk.Label(body,text=caption,wraplength=595,style='Note.TLabel').pack(anchor='w',pady=6)
    if synthetic:
        ttk.Label(body,text='CSV-próba • A termék neve elé bekerül a SYNTHETIC_TEST_ONLY jelölés.',
                  wraplength=590,foreground=TEAL).pack(anchor='w',pady=4)
    entries=[]
    for _,label in header_fields(job.rr):
        row=line(body,5)
        ttk.Label(row,text=label,width=25).pack(side='left')
        entry=ttk.Entry(row)
        entry.pack(side='left',fill='x',expand=True)
        entries.append(entry)
    reuse=tk.BooleanVar(value=False)
    ttk.Checkbutton(body,variable=reuse,text='Ugyanez a fejléc kell a futás összes további riportjához').pack(anchor='w',pady=10)
    result=None
    def accept(event=None):
        nonlocal result
        try:
            values=checked_header(job.rr,[entry.get() for entry in entries])
        except ValueError as exc:
            messagebox.showerror('Riport fejléce',str(exc),parent=win)
            return
        result=(values,reuse.get())
        win.destroy()
    bar=line(body)
    btn(bar,'Futás megszakítása',win.destroy)
    btn(bar,'Riport készítése',accept,True,'right')
    win.bind('<Escape>',lambda e:win.destroy())
    entries[0].focus_set()
    root.wait_window(win)
    return result


def audit_settings(root,job):
    win=modal(root,'Ellenőrzés  •  '+('R&R' if job.rr else 'Cpk'),670,600)
    body=ttk.Frame(win,padding=16)
    body.pack(fill='both',expand=True)
    ttk.Label(body,text='Van külön előírás a mutatókra?',style='Title.TLabel').pack(anchor='w')
    ttk.Label(body,text='Ha nincs, hagyd üresen. A megadott határok erre a futásra érvényesek.\nA mért értékek és a sablon beállításai megmaradnak.',
              style='Note.TLabel').pack(anchor='w',pady=8)
    defaults=([('NDC','minimum','alapból 5'),('DR','minimum','külön határ nélkül'),
               ('SICC','minimum','például 0,90'),('EV','felső határ (%)','study és tűrés'),
               ('AV','felső határ (%)','study és tűrés')] if job.rr else
              [('Cp','minimum','kétoldali tűrés'),('Cpl','minimum','alsó határ'),
               ('Cpu','minimum','felső határ')])
    fields={}
    for key,label,hint in defaults:
        bar=line(body)
        ttk.Label(bar,text=key+'  ·  '+label,width=25).pack(side='left')
        fields[key]=tk.StringVar()
        ttk.Entry(bar,width=11,textvariable=fields[key]).pack(side='left',padx=6)
        ttk.Label(bar,text=hint,style='Note.TLabel').pack(side='left')
    ttk.Separator(body).pack(fill='x',pady=10)
    ttk.Label(body,text='Hova kerüljön az összesítő?',style='Head.TLabel').pack(anchor='w')
    separate=tk.BooleanVar(value=False)
    for value,label in [(False,'Új munkalap a riport másolatában'),(True,'Külön Excel-fájl, a mérési lapok nélkül')]:
        ttk.Radiobutton(body,variable=separate,text=label,value=value).pack(anchor='w',pady=5)
    accepted=False
    def accept(skip=False):
        nonlocal accepted
        try:
            job.limits={} if skip else optional_limits({k:v.get() for k,v in fields.items()},job.rr)
        except ValueError as exc:
            messagebox.showerror('Határok',str(exc),parent=win)
            return
        job.separate=separate.get()
        accepted=True
        win.destroy()
    bar=line(body,9)
    btn(bar,'Mégse',win.destroy)
    btn(bar,'Határok kihagyása',lambda:accept(True))
    btn(bar,'Indítás',accept,True,'right')
    root.wait_window(win)
    return accepted


def show_alerts(root,alerts):
    win=modal(root,'Kiugró eredmények',1100,545)
    body=ttk.Frame(win,padding=14)
    body.pack(fill='both',expand=True)
    ttk.Label(body,text=f'{len(alerts)} szokatlanul magas mért eredmény',style='Head.TLabel').pack(anchor='w')
    ttk.Label(body,text='Nézd meg az egységet, a határokat, a felbontást és a forrásadatokat. A jelzés önmagában nem hiba.',
              wraplength=810).pack(anchor='w',pady=6)
    bar=line(body)
    query=tk.StringVar()
    ttk.Label(bar,text='Keresés').pack(side='left')
    ttk.Entry(bar,textvariable=query).pack(side='left',padx=8)
    btn(bar,'Bezárás',win.destroy,side='right')
    view=table(body,[('Riport',180),('Hely',60),('Jellemző',160),('Csoport',120),('Mutató',180),
                     ('Mért',85),('Medián',85),('Társak',65),('Jelzési határ',105)])
    def refresh(*args):
        view.delete(*view.get_children())
        for i,r in enumerate(alerts):
            values=(r['file'],r['key'],r['name'],r['family'],r['metric'],f"{r['value']:.6g}",
                    f"{r['median']:.6g}",r['count'],f"{r['ceiling']:.6g}")
            if query.get().casefold() in ' '.join(map(str,values)).casefold():
                view.insert('','end',values=values,tags=('alt' if i%2 else '',))
    query.trace_add('write',refresh)
    refresh()
    root.wait_window(win)


class Desktop:
    def __init__(self,root):
        self.root=root
        setup_style(root)
        root.title(TITLE)
        root.geometry(f'{min(1120,root.winfo_screenwidth()-20)}x{min(800,root.winfo_screenheight()-70)}')
        root.minsize(890,610)
        root.protocol('WM_DELETE_WINDOW',self.close)
        self.proc=None
        self.folder=None
        self.queues={}
        self.files={}
        self.csv_mode=tk.BooleanVar(value=False)
        self.allow_loss=tk.BooleanVar(value=False)
        self.samples=tk.StringVar(value='30')
        self.cp=tk.StringVar()
        self.ndc=tk.StringVar()
        self.av_share=tk.StringVar()
        self.csv_low={True:tk.StringVar(value='5'),False:tk.StringVar(value='1,70')}
        self.csv_high={True:tk.StringVar(value='9'),False:tk.StringVar(value='2,00')}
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
        self.more=tk.BooleanVar()
        self.limits_mode=tk.StringVar(value=next(iter(LIMIT_MODES)))
        self.mismatch=tk.StringVar(value=next(iter(MISMATCH)))
        self.incomplete=tk.BooleanVar()
        self.trace_target=tk.StringVar(value='50')
        self.audit_sheet=tk.StringVar()
        self.default_target=tk.StringVar()
        self.gravir=tk.BooleanVar()
        self.chroma=tk.BooleanVar(value=True)
        self.template={True:tk.StringVar(),False:tk.StringVar()}
        self.policy=tk.StringVar()
        self.time=tk.StringVar(value=next(iter(TIMES)))
        self.sheet=tk.StringVar()
        self.preferences={'limits_mode':LIMIT_MODES,'mismatch':MISMATCH,'time':TIMES,
                          'trace_target':None,'audit_sheet':None,'default_target':None}
        try:
            prefs=json.loads(PREFS.read_text(encoding='utf-8'))
            for field,choices in self.preferences.items():
                v=prefs.get(field) if isinstance(prefs,dict) else None
                if isinstance(v,str) and (choices is None or v in choices):
                    getattr(self,field).set(v)
        except (OSError,ValueError):
            pass
        top=tk.Frame(root,bg=NAVY)
        top.pack(fill='x')
        btn(top,'101  •  Súgó',lambda:show_guide(root),True,'right')
        root.bind('<F1>',lambda e:show_guide(root) if root.grab_current() is None else None)
        tk.Label(top,text=TITLE,font=('Consolas',18,'bold'),fg=AMBER,bg=NAVY).pack(side='left',padx=18,pady=9)
        tk.Label(top,text='rev1.1',fg='white',bg=NAVY,font=('Consolas',11)).pack(side='right',padx=16)
        scale=tk.Canvas(top,bg=NAVY,height=32,highlightthickness=0,width=50)
        scale.pack(side='left',fill='x',expand=True)
        def ruler(event):
            scale.delete('all')
            for i,x in enumerate(range(3,event.width,8)):
                major=i%10==0
                scale.create_line(x,30,x,9 if major else 17 if i%5==0 else 23,
                                  fill=AMBER if major else '#aaa996',width=2 if major else 1)
        scale.bind('<Configure>',ruler)
        self.work=ttk.Frame(root,padding=14)
        self.results=ttk.Frame(root,padding=14)
        self.work.pack(fill='both',expand=True,padx=12,pady=12)
        nav=line(self.work)
        self.nav_buttons=[]
        for label,variable,value in [('RIPORT KÉSZÍTÉSE',self.audit,False),('AUDIT',self.audit,True),
                                     ('Cpk',self.rr,False),('R&R',self.rr,True)]:
            if label=='Cpk':
                ttk.Separator(nav,orient='vertical').pack(side='left',fill='y',padx=14)
            b=tk.Radiobutton(nav,text=label,variable=variable,value=value,command=self.render,
                             indicatoron=False,selectcolor=AMBER,background=PAPER,foreground=INK,
                             activebackground='#f6d48e',font=('Segoe UI',10,'bold'),relief='flat',
                             offrelief='flat',bd=0,padx=14,pady=6)
            b.pack(side='left',padx=1)
            self.nav_buttons.append((b,label,variable,value))
        self.banner=tk.Label(self.work,anchor='w',padx=12,pady=5,font=('Consolas',12,'bold'))
        self.banner.pack(fill='x',pady=(4,0))
        footer=ttk.Frame(self.work)
        footer.pack(side='bottom',fill='x')
        ttk.Separator(footer).pack(fill='x',pady=7)
        dest=line(footer)
        ttk.Label(dest,text='Mentés ide').pack(side='left',padx=(0,8))
        ttk.Entry(dest,textvariable=self.output).pack(side='left',expand=True,fill='x')
        btn(dest,'Tallózás',self.pick_output)
        self.start_button=btn(dest,'Indítás',self.start,True)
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
        study='R&R' if rr else 'Cpk'
        csv_mode=not audit and self.csv_mode.get()
        for button,label,var,value in self.nav_buttons:
            button.configure(text=('✓  ' if var.get()==value else '    ')+label)
        active='AUDIT  /  Meglévő Excel ellenőrzése' if audit else ('CSV  /  SZIMULÁCIÓ  •  Nem mérési adat' if csv_mode else 'RIPORTKÉSZÍTÉS  /  Mérési adatokból')
        self.banner.configure(text=f'{study}   |   {active}',fg='white',bg=TEAL if csv_mode else '#234e46' if audit else NAVY)
        self.start_button.configure(text=f'{study}-audit indítása' if audit else f'{study}-próba készítése' if csv_mode else f'{study}-riport készítése')
        self.queue=self.queues.setdefault((audit,rr,CSV_KIND if csv_mode else -1),[])
        title='01  /  RIPORTOK' if audit else f'01  /  {study}  ·  FORRÁS HOZZÁADÁSA'
        ttk.Label(self.left,text=title,style='Head.TLabel').pack(anchor='w')
        if not audit:
            mode=line(self.left,1)
            for label,value in [('Mért adatok',False),('CSV-próba',True)]:
                ttk.Radiobutton(mode,text=label,variable=self.csv_mode,value=value,command=self.render).pack(side='left',padx=6)
            if csv_mode:
                btn(line(self.left),'+ CSV hozzáadása',lambda:self.add(CSV_KIND),True)
            else:
                btn(line(self.left,1),'+ Excel • automatikus felismerés',lambda:self.add(0),True)
                row=line(self.left,1)
                for kind in (2,3,4):
                    btn(row,'+ '+SOURCES[kind],lambda k=kind:self.add(k))
        bar=line(self.left)
        if audit:
            btn(bar,'Excel hozzáadása',self.add,True)
        btn(bar,'Kivétel',self.remove)
        btn(bar,'Ürítés',self.clear)
        self.tip(self.left,'Kivétel – leveszi a kijelölt sorokat a listáról.\n'
                           'Ürítés – kiüríti az aktuális listát.\n'
                           'Egyik sem töröl fájlt vagy mappát.')
        self.count=ttk.Label(self.left)
        self.count.pack(anchor='w')
        if audit:
            self.tip(self.left,'Több riportot is kijelölhetsz. Korábban ellenőrzött másolatot is megnyithatsz.')
            cols=[('Név',170),('Hely',210)]
        else:
            if csv_mode:
                self.tip(self.left,'Egy CSV egy mérési esemény. Indításkor átnézheted a tűréseket és soronként átírhatod a célokat.')
            else:
                self.tip(self.left,('Pontosan 100 kijelölt fájl együtt fut, több mappából is. ' if rr else 'Egy mappából kijelölt DCL-ek együtt futnak. ')+'Csoportosított DCL-hez '+
                         ('a tíz kör közös mappáját add meg.' if rr else 'a vizsgálatok közös mappáját add meg.'))
            cols=[('Forrás',142),('Név',160),('Hely',170)]
        self.list=table(self.left,cols,height=4)
        self.refresh()
        ttk.Label(self.right,text='02  /  ELLENŐRZÉS ÉS PRÓBA' if audit else '02  /  RIPORT BEÁLLÍTÁSAI',style='Head.TLabel').pack(anchor='w',pady=(0,5))
        if not audit:
            self.tip(self.right,'A fejlécet indítás után kérjük. '+('Terméknév, termékazonosító, mérőeszköz neve.' if rr else 'Termék megnevezése, mérőeszköz azonosítója.'))
        if csv_mode:
            self.field('Excel-sablon',self.template[rr],browse='xlsx')
            self.field('Tűrés JSON',self.policy,browse='json')
            if rr:
                self.field('Próba alapja',self.basis,list(BASIS))
                self.tip(self.right,'10 darab × 3 mérő × 3 ismétlés + 10 EXTRA.')
                self.field('NDC (opció)',self.ndc)
                self.field('AV/GRR %',self.av_share)
            else:
                self.field('Darabszám',self.samples)
                self.field('Cp (kétoldali)',self.cp)
            self.field('Alsó cél (%)' if rr else 'Alsó cél (Cpk)',self.csv_low[rr])
            self.field('Felső cél (%)' if rr else 'Felső cél (Cpk)',self.csv_high[rr])
            self.field('Mag (opció)',self.seed)
            self.tip(self.right,'Pontos célhoz írd mindkét mezőbe ugyanazt. A külön mutatók üresen hagyhatók. A számított eredményeket a SYNTHETIC CSV lapon találod.')
        elif audit:
            if rr and self.mode.get()==INDIVIDUAL:
                self.mode.set(MODES[0])
            self.field('Művelet',self.mode,MODES if rr else MODES+[INDIVIDUAL]).bind('<<ComboboxSelected>>',self.render)
            self.field('R&R határ (%)' if rr else 'Cpk minimum',self.limit[rr])
            self.tip(self.right,'Üresen a 10%-os határ érvényes. A további mutatókat indításkor adhatod meg.' if rr else
                     'Üresen a riport célja érvényes. Fix sablonnál ez 1,67.')
            if self.mode.get()==INDIVIDUAL:
                self.field('Alapcél (Cpk)',self.default_target)
                self.field('Mag (opció)',self.seed)
                self.tip(self.right,'Csak az eltérőkhöz kér minimumot. Üres alapcélnál a határ + 0,02.')
            elif self.mode.get()!=MODES[0]:
                if rr:
                    self.field('Próba alapja',self.basis,list(BASIS))
                self.field('Alsó cél (%)' if rr else 'Alsó cél (Cpk)',self.low[rr])
                self.field('Felső cél (%)' if rr else 'Felső cél (Cpk)',self.high[rr])
                self.field('Mag (opcionális)',self.seed)
                ttk.Checkbutton(self.right,text='Romló mutatókat is mutasson jóváhagyásra',
                                variable=self.allow_loss).pack(anchor='w',pady=4)
                scope={MODES[1]:'A már megfelelő sorok kimaradnak.',
                       MODES[2]:'Indítás után jelöld ki a sorokat. A már megfelelőkhöz külön jóváhagyást kérünk.',
                       MODES[3]:'A közös sáv minden riporthoz érvényes. A már megfelelő sorokról külön dönthetsz.'}
                self.tip(self.right,scope[self.mode.get()]+' A próbaadatok külön lapra kerülnek.')
            else:
                self.tip(self.right,'Az eredeti fájlok megmaradnak. Minden másolat új összesítőt kap. Próbaadat nem készül.')
            if rr:
                ttk.Checkbutton(self.right,text='Intézkedési terv áttekintése',variable=self.review).pack(anchor='w',pady=3)
                self.tip(self.right,'Egyszerre több jelzésre válaszolhatsz. A pipa nélkül a program kérdésenkénti megállás nélkül fut végig.')
        else:
            self.field('Excel-sablon',self.template[rr],browse='xlsx')
            self.field('Tűrés JSON',self.policy,browse='json')
            self.field('Wide lap (opció)',self.sheet)
            self.tip(self.right,'A Tracey és Wide lapokat felismerjük. Üresen minden mérési lapot külön vizsgálunk.')
            if rr:
                self.field('Idősorrend',self.time,list(TIMES))
            ttk.Checkbutton(self.right,text='Chroma ellenőrzése és X/Y bontás felajánlása',
                            variable=self.chroma).pack(anchor='w',pady=3)
            self.tip(self.right,'Ha van koordinátapár, indításkor kiválaszthatod, melyiket bontsuk két sorra.')
            ttk.Checkbutton(self.right,text='GRAVIR azonosítók külön kezelése',variable=self.gravir).pack(anchor='w',pady=3)
            self.tip(self.right,'Üres JSON-mezőnél a forrás, majd a program mappájának közös beállítása érvényes.')

        if not csv_mode:
            ttk.Separator(self.right).pack(fill='x',pady=6)
            ttk.Checkbutton(self.right,text='További beállítások',variable=self.more,command=self.render).pack(anchor='w')
            if audit:
                if not rr and (self.more.get() or self.audit_sheet.get()):
                    self.field('Mérési lap',self.audit_sheet)
                    self.tip(self.right,'Pontos lapnév. Üresen a program keresi meg.')
                if self.more.get():
                    btn(line(self.right),'Fájllista • audit nélkül',self.list_reports)
            else:
                if rr:
                    self.tip(self.right,'100 kijelölt DCL egy táblán. Húzd egymásra a fájlokat, ha cserélni kell.')
                if self.more.get():
                    self.field('Határok',self.limits_mode,list(LIMIT_MODES))
                    self.field('Eltérésnél',self.mismatch,list(MISMATCH))
                    if not rr:
                        self.field('Várt darab (Cpk)',self.trace_target)
                        self.tip(self.right,'Várt darabszám Excel-laponként. A program nem egészíti ki a mintát.')
                    if rr:
                        ttk.Checkbutton(self.right,text='Hiányos R&R engedélyezése előnézethez',variable=self.incomplete).pack(anchor='w')
                    btn(line(self.right),'Csak a bemenet ellenőrzése',lambda:self.start(True))
                    self.tip(self.right,'Sablon nélkül is fut. A célmappába napló és ellenőrző fájlok kerülnek.')
                else:
                    self.tip(self.right,f'{self.limits_mode.get()}  •  {self.mismatch.get()}'+('' if rr else f'  •  Cpk {self.trace_target.get()} db')+
                             ('  •  Hiányos R&R engedélyezve' if rr and self.incomplete.get() else ''))

    def list_reports(self):
        if not self.queue:
            messagebox.showinfo('Fájllista','Adj hozzá Excel-riportot.')
            return
        win=modal(self.root,f'Fájllista  /  {len(self.queue)} riport',820,460)
        btn(line(win),'Bezárás',win.destroy)
        box=ScrolledText(win,wrap='word')
        box.pack(fill='both',expand=True)
        for i,p in enumerate(self.queue,1):
            flag='' if p.is_file() and p.suffix.lower()=='.xlsx' and not p.name.startswith('~$') else '  [HIÁNYZIK VAGY HIBÁS]'
            box.insert('end',f'{i}. {p}{flag}\n')
        box.configure(state='disabled')
        self.root.wait_window(win)

    def save_preferences(self):
        try:
            PREFS.parent.mkdir(parents=True,exist_ok=True)
            PREFS.write_text(json.dumps({k:getattr(self,k).get() for k in self.preferences},ensure_ascii=False),encoding='utf-8')
        except OSError as exc:
            messagebox.showwarning('Beállítások',f'A beállításokat nem sikerült menteni. {exc}')

    def add(self,source=None):
        if source==CSV_KIND:
            paths=filedialog.askopenfilenames(title='CSV-próba',filetypes=[('CSV','*.csv')])
            for value in paths:
                entry=(CSV_KIND,Path(value).resolve())
                if entry not in self.queue:
                    self.queue.append(entry)
            self.refresh()
            return
        if source is None:
            source=SOURCES.index(self.source.get())
        else:
            self.source.set(SOURCES[source])
        title='Riport hozzáadása' if self.audit.get() else 'Excel hozzáadása' if source<2 else SOURCES[source]+' hozzáadása'
        if self.audit.get() or source<2:
            paths=filedialog.askopenfilenames(title=title,filetypes=[('Excel','*.xlsx')])
        elif source==2:
            paths=filedialog.askopenfilenames(title=title,filetypes=[('DCL','*.dcl')])
        else:
            folder=filedialog.askdirectory(title=title)
            paths=[folder] if folder else []
        for value in paths:
            p=Path(value).resolve()
            entry=p if self.audit.get() else (source,p)
            if entry not in self.queue:
                self.queue.append(entry)
        self.refresh()

    def refresh(self):
        self.list.delete(*self.list.get_children())
        audit=self.audit.get()
        for i,entry in enumerate(self.queue):
            if audit:
                values=(entry.name,str(entry.parent))
            else:
                kind,p=entry
                values=('CSV-próba' if kind==CSV_KIND else 'Excel • automatikus' if kind<2 else SOURCES[kind],p.name,str(p.parent))
            self.list.insert('','end',iid=str(i),values=values,tags=('alt' if i%2 else '',))
        count=f'{len(self.queue)} forrás a listán'
        if not audit:
            count+=f'  ·  {len(input_groups(self.snapshot()))} külön futás'
        self.count.configure(text=count)

    def remove(self):
        for i in sorted(map(int,self.list.selection()),reverse=True):
            self.queue.pop(i)
        self.refresh()

    def clear(self):
        self.queue.clear()
        self.refresh()

    def snapshot(self):
        rr=self.rr.get()
        fields={k:getattr(self,k).get().strip() for k in ('sheet','policy','output','seed')}
        audit=self.audit.get()
        paths=list(self.queue) if audit else [p for _,p in self.queue]
        kinds=None if audit else [kind for kind,_ in self.queue]
        simulation=not audit and self.csv_mode.get()
        return SimpleNamespace(**fields,paths=paths,source_types=kinds,rr=rr,audit=audit,prompt_headers=not audit,
              source=SOURCES.index(self.source.get()),mode=(MODES+[INDIVIDUAL]).index(self.mode.get()),
              template=self.template[rr].get().strip(),time=TIMES[self.time.get()],
              chroma=not audit and not simulation and self.chroma.get(),
              gravir=self.gravir.get(),strict=LIMIT_MODES[self.limits_mode.get()]=='strict',
              accept=LIMIT_MODES[self.limits_mode.get()]=='accept',mismatch=MISMATCH[self.mismatch.get()],
              incomplete=rr and not audit and not simulation and self.incomplete.get(),
              trace_target=self.trace_target.get().strip(),audit_sheet=self.audit_sheet.get().strip() if not rr else '',
              default_target=self.default_target.get().strip(),basis=BASIS[self.basis.get()],
              limit=self.limit[rr].get().strip(),low=(self.csv_low if simulation else self.low)[rr].get(),
              high=(self.csv_high if simulation else self.high)[rr].get(),csv_mode=simulation,
              samples=self.samples.get(),cp=self.cp.get(),ndc=self.ndc.get(),av_share=self.av_share.get(),
              allow_loss=self.allow_loss.get(),
              review=self.review.get())

    def start(self,check_only=False):
        try:
            self.job=self.snapshot()
            self.job.check_only=check_only
            if self.job.incomplete and not messagebox.askokcancel('Hiányos R&R','A hiányzó helyek üresen maradnak. Hiányos alapmérés csak előnézethez használható. Folytatod?'):
                return
            if not self.job.audit and not self.job.csv_mode and self.job.mismatch!='ask':
                if not messagebox.askokcancel('Eltérő jellemzők',self.mismatch.get()+' az egész futásra. Folytatod?'):
                    return
            check_job(self.job)
            if self.job.audit and not audit_settings(self.root,self.job):
                return
            self.save_preferences()
            self.alerts=[]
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
        if self.job.audit:
            self.peer_button=btn(bar,'Kiugró értékek',lambda:show_alerts(self.root,self.alerts))
            self.peer_button.state(['disabled'])
        btn(bar,'Kijelölt megnyitása',self.open_selected,True,'right')
        if self.job.audit and self.job.mode:
            btn(bar,'Próbaeredmények',self.show_trials)
        if not check_only and not self.job.audit and not getattr(self.job,'csv_mode',False):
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
                elif kind=='peers':
                    self.alerts.extend(x)
                    self.peer_button.state(['!disabled'])
                elif kind=='step':
                    self.status.configure(text=f'{x[0]} / {x[1]}    {x[2]}')
                elif kind in ('result','error'):
                    p,msg=x
                    if kind=='error':
                        p=p/'naplo.txt'
                    item=self.items.insert('','end',values=(p.name,msg),tags=('error' if kind=='error' or 'jóváhagyott romlás' in msg else 'ok',))
                    self.files[item]=p
                    self.items.see(item)
                elif kind=='done':
                    self.finish(x)
                    return
                else:
                    try:
                        if kind=='sheets':
                            reply=sheet_dialog(self.root,x)
                        elif kind=='source_choice':
                            reply=source_choice(self.root,x)
                        elif kind=='chroma':
                            reply=chroma_dialog(self.root,x)
                        elif kind=='grid':
                            reply=grid_dialog(self.root,x)
                        elif kind=='overshoot':
                            filename,name,row,target,achieved=x
                            reply=messagebox.askyesno('Cpk-próba',f'{filename}  /  {row}. sor  /  {name}\n'
                                f'Minimum {target:.6g}, a próba eredménye {achieved:.6g}.\n'
                                'A különbség több mint 0,03. Megtartod a próbasort?',default='no',parent=self.root)
                        elif kind=='target':
                            reply=target_dialog(self.root,x)
                        elif kind=='header':
                            reply=report_header(self.root,self.job,x)
                        elif kind in ('actions','ranges','conforming','csv_ranges'):
                            reply=review_table(self.root,self.job,kind,x)
                        elif kind in ('loss','absolute'):
                            reply=review_exception(self.root,kind,x)
                        elif kind in ('mapping','prompt'):
                            reply=confirm_dialog(self.root,kind,x)
                        else:
                            raise ValueError(f'Ismeretlen kérés: {kind}')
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
        if self.alerts:
            self.status.configure(text=f'{text}   •   {len(self.alerts)} kiugró érték')
            show_alerts(self.root,self.alerts)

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
        self.save_preferences()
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
