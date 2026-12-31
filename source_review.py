"""Read-only Excel inspection and per-sheet decisions for gui.py."""
from collections import Counter, defaultdict
from pathlib import Path
import csv
import shutil
import runpy
import openpyxl
import dcl_from_traceymain as trace
from dcl_groupper_for_randr import filename_parts, filename_time
from tolerance_policy import calculate_spec, load_policy
from cpkmain import read_dcl


def write_rows(path, rows):
    with path.open('w',encoding='utf-8-sig',newline='') as stream:
        csv.writer(stream).writerows(rows)


def trace_sheet(ws, rows, folder, target):
    import pandas as pd
    data=[]
    for n,cells in enumerate(rows,2):
        fields=[]
        for cell in cells[:8]:
            if cell.data_type in ('e','f'):
                raise ValueError(f'{cell.coordinate} – képlet vagy Excel-hiba a nyers adatokban.')
            fields.append('' if cell.value is None else str(cell.value))
        fields+=['']*(8-len(fields))
        if fields[0] and fields[0]!=trace.safe_filename(fields[0]):
            raise ValueError(f'A{n} – az azonosító fájlnévként megváltozna.')
        data.append(fields)
    df=pd.DataFrame(data,columns=trace.COLUMNS)
    # A serial + timestamp + process identifies one run in the Tracey converter.
    # Do not silently join two stations under that same key.
    stations=defaultdict(set)
    for serial,stamp,process,station,*_ in data:
        if serial:
            stations[serial,stamp,process].add(station)
    if any(len(values)>1 for values in stations.values()):
        raise ValueError('Azonos gyári számhoz, időponthoz és folyamathoz több állomás tartozik.')
    files,_=trace.prepare_sheet(pd,df,ws.title,folder,target)
    if not files:
        raise ValueError('Nincs mérési sor.')
    for item in files:
        trace.atomic_write(item.path,item.content)
    return sorted({row[3] for row in data if row[0]})


def layout(files):
    records={p:read_dcl(p) for p in files}
    counts=Counter(filename_parts(p)[0] for p in files)
    return records,counts


def differences(records):
    sizes={len(rows) for rows in records.values()}
    names=[]
    limits=[]
    if len(sizes)==1:
        for i,col in enumerate(zip(*records.values())):
            labels=Counter(row[1] for row in col)
            if len(labels)>1:
                names.append((i,labels))
            elif len({row[3:] for row in col})>1:
                limits.append((i,col[0][1],Counter(row[3:] for row in col)))
    return sizes,names,limits


def scan(job,src,dest,wide_path):
    """Stage each tab independently. No workbook or original DCL is edited."""
    if trace.synthetic_name(src) or src.name.startswith('~$'):
        raise ValueError('Próbariport vagy ideiglenes Excel-fájl.')
    workbook=openpyxl.load_workbook(src,read_only=True,data_only=False)
    overview=[]
    target=100 if job.rr else int(getattr(job,'trace_target',50) or 50)
    trace.DEBUG=False
    try:
        if any(s.upper().startswith(('SYNTHETIC TEST AUDIT','RR SYNTHETIC TEST','SYNTHETIC CSV')) for s in workbook.sheetnames):
            raise ValueError('Próbariportból nem készítünk mérési riportot.')
        for no,ws in enumerate(workbook.worksheets,1):
            folder=dest/f'{no:03}'
            row=dict(sheet=ws.title,parser='—',runs=0,ids=0,chars='',issues=[],ready=False,folder=folder)
            overview.append(row)
            issues=row['issues']
            try:
                folder=dest/f'{no:03}_{trace.safe_filename(ws.title)}'
                row['folder']=folder
                raw=folder/'original'
                if ws.sheet_state!='visible':
                    raise ValueError('Rejtett munkalap, kihagyva.')
                rows=iter(ws.iter_rows())
                header=[str(c.value or '').strip() for c in next(rows,())]
                stations=[]
                if tuple(s.upper() for s in header[:8])==trace.COLUMNS:
                    row['parser']='Tracey'
                    stations=trace_sheet(ws,rows,raw,target)
                elif len(header)>=5 and header[1]=='Azonosito' and header[4]=='TestTime':
                    row['parser']='Wide'
                    if job.sheet and job.sheet!=ws.title:
                        raise ValueError('A Wide lapnév alapján kihagyva.')
                    runpy.run_path(str(wide_path))['convert'](src,raw,ws.title)
                else:
                    raise ValueError('Üres vagy ismeretlen fejléc. Kész riporthoz válaszd az AUDIT gombot.')
                files=sorted(raw.glob('*.dcl'))
                records,counts=layout(files)
                sizes,names,limits=differences(records)
                n=len(files)
                ids=len(counts)
                row.update(runs=n,ids=ids,chars='/'.join(map(str,sorted(sizes))))
                if len(stations)>1:
                    issues.append('Több állomás: '+', '.join(stations))
                if n>ids:
                    issues.append(f'{n-ids} ismétlés')
                if any(not rec[2] for data in records.values() for rec in data):
                    issues.append('Hiányzó mérési érték')
                if len(sizes)>1:
                    issues.append('Eltérő sorhossz')
                if names:
                    issues.append(f'{len(names)} eltérő név vagy sorrend')
                if limits:
                    issues.append(f'{len(limits)} eltérő előírás')
                details=[['position','characteristic','nominal','lower','upper','runs','type']]
                for i,labels in names:
                    details.extend([i+1,key,'','','',v,'NAME'] for key,v in labels.items())
                for i,name,variants in limits:
                    details.extend([i+1,name,*spec,num,'SPEC'] for spec,num in variants.items())
                write_rows(folder/'differences.csv',details)
                write_rows(folder/'serial_counts.csv',[['id','runs'],*sorted(counts.items())])
                if job.rr:
                    if (ids<10 or (n<100 and not getattr(job,'incomplete',False))
                            or max(counts.values())==1 or (n==100 and (ids!=10 or set(counts.values())!={10}))):
                        raise ValueError('Nincs teljes R&R. Ellenőrizd a Cpk módot és a mérési tervet.')
                    if ids!=10 or set(counts.values())!={10}:
                        issues.append('Eltér a 10 × 10-es tervtől')
                    if len(sizes)>1 or names:
                        raise ValueError('R&R-hez egyező sorrend és név kell.')
                else:
                    if ids==10 and set(counts.values())<={9,10}:
                        raise ValueError('10 darab, 9–10 ismétlés. Ellenőrizd az R&R módot.')
                    if ids<2 or ids>200 or min(sizes)>1000:
                        raise ValueError('Cpk-hoz 2–200 külön darab és legfeljebb 1000 jellemző kell.')
                    if ids<target:
                        issues.append(f'A várt {target} darabnál kevesebb')
                    if ids<30:
                        issues.append('30 alatt bizonytalan becslés')
                row['ready']=True
            except Exception as exc:
                issues.append(str(exc))
                print(ws.title,exc)
    finally:
        workbook.close()
    return overview


def log_overview(dest,rows):
    cols=('sheet','parser','runs','ids','chars','used_runs','status')
    write_rows(dest/'sheets.csv',[(*cols,'notes')]+[
        [*(r.get(k,'') for k in cols),' | '.join(r['issues'])] for r in rows])


def prepare(job,row,policy_path,choose):
    """Preserve all original runs; materialize only the selected study separately."""
    folder=row['folder']
    raw=folder/'original'
    files=sorted(raw.glob('*.dcl'))
    policy=load_policy(policy_path)
    records,counts=layout(files)
    choices=[['decision','position','characteristic','value']]
    def decide(title,text,options):
        key=choose(title,row['sheet']+'\n'+text,options+[('omit','Lap kihagyása')])
        if key=='omit':
            raise SkipSheet()
        if key not in dict(options):
            raise ValueError('Érvénytelen választás.')
        choices.append([title,'','',key])
        return key
    check=getattr(job,'check_only',False)
    if not job.rr and len(files)>len(counts) and not check:
        decision=decide('Ismételt mérések',f'{len(files)} mérés, de csak {len(counts)} külön gyári szám. '
                        'Egy darabot egyszer számolj. A többi mérés megmarad az original mappában.',
                        [('first','Darabonként a legelső mérés'),('last','Darabonként az utolsó mérés')])
        groups=defaultdict(list)
        for p in files:
            groups[filename_parts(p)[0]].append(p)
        pick=min if decision=='first' else max
        chosen=[pick(group,key=filename_time) for group in groups.values()]
        records={p:records[p] for p in chosen}
    sizes,names,limits=differences(records)
    extra=[]
    if len(sizes)>1 or names:
        patterns=defaultdict(list)
        for p,data in records.items():
            patterns[tuple(r[1] for r in data)].append(p)
        desc='\n'.join(f'{i+1}. sor: '+', '.join(f'{k} ({v} db)' for k,v in labels.items()) for i,labels in names)
        options=[]
        # Never combine reordered tests. Only isolated, unique alternatives can
        # occupy their own sparse rows without guessing which test is which.
        seen=Counter(k for _,labels in names for k in labels)
        stable={r[1] for i,r in enumerate(next(iter(records.values()))) if i not in {j for j,_ in names}}
        if (len(sizes)==1 and names and not job.rr and max(seen.values())==1 and not stable.intersection(seen)
                and max(policy.index_overrides,default=0)<=names[0][0]
                and next(iter(sizes))+sum(len(v)-1 for _,v in names)<=1000):
            options.append(('separate','Eltérő nevek külön sorba, hiányzó helyek üresen'))
        for num,(pattern,group) in enumerate(patterns.items(),1):
            if 2<=len(group)<=200 and len(pattern)<=1000:
                options.append((str(num),f'{num}. változat • {len(group)} mérés • {len(pattern)} sor • '+', '.join(pattern[i] for i,_ in names)[:95]))
        if check:
            row['issues'].append('A különböző névsorokhoz döntés kell.')
            raise SkipSheet()
        if not options:
            raise ValueError('Nincs összevethető jellemzőlista.')
        decision=decide('Eltérő jellemzőlista',desc+'\nEgy változat kiválasztásakor csak annak a mérései kerülnek a riportba.',options)
        if decision=='separate':
            for i,labels in reversed(names):
                templates={rows[i][1]:rows[i] for rows in records.values()}
                for data in records.values():
                    current=data[i]
                    data[i:i+1]=[current if name==current[1] else ('',name,'',*templates[name][3:]) for name in labels]
        else:
            group=list(patterns.values())[int(decision)-1]
            records={p:records[p] for p in group}
        sizes,names,limits=differences(records)
        if names or len(sizes)!=1:
            raise ValueError('Továbbra is eltér a jellemzőlista.')
    if not job.rr and not check:
        n=len(records)
        if not 2<=n<=200:
            raise ValueError('A kiválasztás után 2–200 mérés kell.')
        goal=int(getattr(job,'trace_target',50) or 50)
        if n<goal or n<30 or any('állomás' in issue for issue in row['issues']):
            decide('Folytatod a Cpk-t?',f'{n} mérés maradt. Várt darabszám: {goal}.\n'+' • '.join(row['issues'])+
                   '\nHiányzó mérést nem pótolunk.',[('continue','Ezekkel a mérésekkel folytatom')])
    mode=getattr(job,'mismatch','ask')
    for i,name,variants in limits:
        options=[('raw','Maradjon nyers adat, számítás nélkül')]
        descriptions=[]
        specs=list(variants)
        for num,spec in enumerate(specs):
            label=f'{variants[spec]} db  •  névleges {spec[0]}  •  {spec[1]} / {spec[2]}'
            try:
                calc=calculate_spec(i+1,name,*spec,policy)
                label+=f'  →  {calc.lsl} … {calc.usl}'
                if len({s[0] for s in specs})==1 and calc.mode!='none' and not calc.review:
                    options.append((str(num),label))
            except ValueError as exc:
                label+=f'  •  {exc}'
            descriptions.append(label)
        if check or mode!='ask':
            continue
        if len(options)==1:
            options[0]=('raw','Csak nyers adat – a névleges érték is eltér vagy a határ nem használható')
        choice=decide('Eltérő tűrések',f'{i+1}. sor  •  {name}\n'+'\n'.join(descriptions)+
                      '\nCsak jóváhagyott előírást válassz. A választott határ a lap összes mérésére érvényes.',options)
        if choice=='raw':
            extra.append(i+1)
            choices.append(['RAW',i+1,name,''])
            continue
        spec=specs[int(choice)]
        choices.append(['APPROVED_SPEC',i+1,name,repr(spec)])
        for data in records.values():
            data[i]=(*data[i][:3],*spec)
    row['used_runs']=len(records)
    selected=folder/'selected'
    selected.mkdir()
    for path in files:
        choices.append(['USED' if path in records else 'EXCLUDED','','',path.name])
    for path,data in records.items():
        target=selected/path.name
        if data==read_dcl(path):
            shutil.copy2(path,target)
        else:
            header=path.read_text(encoding='utf-8-sig').splitlines()[0]
            target.write_text(header+'\n'+'\n'.join(', '.join(rec) for rec in data)+'\n',encoding='utf-8')
    write_rows(folder/'decisions.csv',choices)
    return sorted(selected.glob('*.dcl')),extra


class SkipSheet(Exception):
    pass
