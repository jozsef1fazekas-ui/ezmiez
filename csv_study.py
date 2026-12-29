"""Simulate labelled studies from test-event CSV specifications. Never import trials as evidence."""
from pathlib import Path
import csv
import hashlib
import io
import json
import math
import re
import statistics as st
from tempfile import TemporaryDirectory
from openpyxl import load_workbook
import cpk_measurement_audit as ca
import rr_measurement_audit as ra
import tolerance_policy as tp

MARK = 'SYNTHETIC_TEST_ONLY'
HEADER = {'id1','id2','measure','value','lowlimit','highlimit'}


def parse(raw):
    text = raw.decode('utf-8-sig')
    results, seen = [], set()
    reader = csv.reader(io.StringIO(text, newline=''), delimiter=';', strict=True)
    fields = None
    for row in reader:
        if not any(x.strip() for x in row):
            continue
        keys = [re.sub(r'[\s_-]', '', x).casefold() for x in row]
        if 'id1' in keys and 'id2' in keys:
            fields = None
            if {'measure','value','lowlimit','highlimit'}.intersection(keys):
                if not HEADER.issubset(keys) or any(keys.count(k)!=1 for k in HEADER):
                    raise ValueError(f'{reader.line_num}. sor – hibás vagy hiányos eredményfejléc.')
                fields = {k:keys.index(k) for k in HEADER | ({'errcode'} & set(keys))}
            continue
        if fields is None:
            continue
        if len(row)==1 and (row[0].strip().startswith('***') or row[0].strip().casefold().startswith('test ')):
            fields = None
            continue
        if len(row)<=max(fields.values()):
            raise ValueError(f'{reader.line_num}. sor – hiányos eredmény.')
        item = {k:row[i].strip() for k,i in fields.items()}
        if not all(item[k] for k in ('id1','id2','measure')) or (item['id2'],item['id1']) in seen:
            raise ValueError(f'{reader.line_num}. sor – hiányzó név vagy hibás, ismételt azonosító.')
        seen.add((item['id2'],item['id1']))
        m = re.fullmatch(r'(.+?)\s*\(([^()]*)\)',item['measure'])
        item['name'] = m[1].strip() if m else item['measure']
        item['nominal'] = m[2].strip().replace(',','.') if m else 'nom_nom'
        item['index'] = len(results)+1
        results.append(item)
    if not results:
        raise ValueError('Nincs ID1, ID2, Measure, Value, Low_limit, High_limit fejlécű eredmény.')
    if len({r['id2'] for r in results})!=1:
        raise ValueError('Több mérési esemény (ID2) van a fájlban. Eseményenként külön CSV kell.')
    return results


def classify(rows, policy, rr, absolute=False):
    for r in rows:
        i,name = r['index'],r['name']
        r.update(reason='',spec=None,override=False)
        try:
            val,unit = tp.scalar(r['value'].replace(',','.'))
            nom,nu = tp.scalar(r['nominal'])
            if val is None:
                raise ValueError('Szöveg vagy koordinátapár')
            if nu and unit and nu!=unit:
                raise ValueError('Eltérő mértékegység')
            if r.get('errcode','0') not in ('','0'):
                raise ValueError('Hibakód a mérésnél')
            if not name or name[0] in '=+-@' or any(ord(c)<32 for c in name):
                raise ValueError('Hibás név')
            r['unit']=unit or nu
            low,high=[r[k].replace(',','.') for k in ('lowlimit','highlimit')]
            a,ap=tp.parse_limit(low)
            b,bp=tp.parse_limit(high)
            config=tp.configured_mode(i,name,policy)[0]
            suspect=(not config and not ap and not bp and nom is not None and
                     a is not None and b is not None and 0<a<nom<b and
                     policy.default_numeric_mode!='absolute')
            if suspect and not absolute:
                r['override']=True
                raise ValueError('Tisztázandó határ')
            use=policy
            if suspect:
                from dataclasses import replace
                use=replace(policy,index_overrides={**policy.index_overrides,i:'absolute'})
            spec=tp.calculate_spec(i,name,r['nominal'],low,high,use)
            if spec.review or (spec.lsl is None and spec.usl is None):
                raise ValueError('Hiányzó vagy nulla tűrésmező')
            if rr and (spec.lsl is None or spec.usl is None):
                raise ValueError('Egyoldali határ, nincs tűrésszélesség')
            r.update(spec=spec,measured=val,override=suspect)
        except ValueError as exc:
            r['reason']=str(exc)


def constants(template):
    wb=load_workbook(template,read_only=True,data_only=True)
    try:
        rows=list(wb[ra.SHEET].iter_rows(min_row=233,max_row=286,min_col=4,max_col=4,values_only=True))
        k={i:rows[i-233][0] for i in (233,234,235,239,240,243,244,245,286)}
        if (k[243],k[244],k[245])!=(10,3,3) or any(not isinstance(x,(int,float)) or x<=0 for x in k.values()):
            raise ValueError('Az R&R-bázis állandói vagy a mérési terv hibásak.')
        return k
    finally:
        wb.close()


def make_cpk(row,n,aim,rng,cp):
    lo,hi=row['spec'].lsl,row['spec'].usl
    if lo is None or hi is None:
        cp=None  # Cp only applies with two specification limits.
        bound=lo if hi is None else hi
        gap=abs(row['measured']-bound)
        if not gap:
            raise ValueError('Egyoldali határnál nincs távolság a mért értéktől.')
        mean=bound+gap if hi is None else bound-gap
        sd=gap/(3*aim)
    else:
        cp=aim if cp is None else cp
        if cp<aim:
            raise ValueError('A Cp nem lehet kisebb a Cpk-nál.')
        sd=(hi-lo)/(6*cp)
        mean=lo+3*sd*aim if rng.random()<.5 else hi-3*sd*aim
    z=[rng.gauss(0,1) for _ in range(n)]
    avg,scale=st.mean(z),st.stdev(z)
    values=[float(f'{mean+(x-avg)*sd/scale:.14g}') for x in z]
    stats=ca.cpk_stats(values,lo,hi)
    if not stats or not math.isclose(stats['Cpk'],aim,rel_tol=1e-6) or (
            cp is not None and not math.isclose(stats['Cp'],cp,rel_tol=1e-6)):
        raise ValueError('A Cpk-cél nem állítható elő ezzel a pontossággal.')
    return values,stats['Cpk'],{**{k:v for k,v in stats.items() if k in ('Cp','Cpl','Cpu')},'mean':st.mean(values),'SD':st.stdev(values)}


def make_rr(row,k,basis,aim,rng,ndc,av_share):
    lo,hi=row['spec'].lsl,row['spec'].usl
    width=hi-lo
    # Build nine rounds of ten. Each within-part triplet is centred and has a known range.
    parts=sorted(rng.uniform(-1,1) for _ in range(10))
    parts=[(x-parts[0])/(parts[-1]-parts[0])-.5 for x in parts]
    rng.shuffle(parts)
    av=(av_share/100 if av_share is not None else rng.uniform(.05,.35))
    ev=math.sqrt(1-av**2)
    op_gap=math.sqrt(av**2+ev**2/30)/k[234]
    operators=[-op_gap/2,0,op_gap/2]
    rng.shuffle(operators)
    noise=[0.0]*90
    ranges=[rng.uniform(.45,1.55) for _ in range(30)]
    mult=ev/(k[233]*st.mean(ranges))
    for i,span in enumerate(ranges):
        triple=[0,rng.random(),1]
        rng.shuffle(triple)
        avg=st.mean(triple)
        for t,x in enumerate(triple):
            noise[30*(i//10)+10*t+i%10]=operators[i//10]+(x-avg)*span*mult
    if basis=='study':
        spread=width*.6
        sigma=spread*k[235]*aim/math.sqrt(10000-aim**2)
    else:
        sigma=aim/ra.rr_score(noise,k,basis,width)
        spread=(ndc+.5)*sigma/(k[235]*k[286]) if ndc else width*rng.uniform(.35,.75)
    data=[float(f'{(lo+hi)/2+spread*parts[i%10]+sigma*x:.14g}') for i,x in enumerate(noise)]
    score=ra.rr_score(data,k,basis,width)
    if score is None or not math.isclose(score,aim,rel_tol=1e-6):
        raise ValueError('Nem érhető el az R&R-cél.')
    grr=ra.rr_score(data,k,'tolerance',width)*width/(100*k[239])
    means=[st.mean(data[p::10]) for p in range(10)]
    pv=(max(means)-min(means))*k[235]
    count=max(1,math.floor(k[286]*pv/grr))
    if ndc and count!=ndc:
        raise ValueError(f'A study % mellett az NDC {count}, a kért {ndc} nem teljesül.')
    groups=[data[30*o+p:30*o+p+30:10] for o in range(3) for p in range(10)]
    rb=st.mean(max(g)-min(g) for g in groups)
    ret=(rb/k[240])**2
    obs=st.variance(means)+8*ret/9
    stats={'NDC':count,'EV':rb*k[233],'AV':math.sqrt(max(0,grr**2-(rb*k[233])**2)),
           'DR':math.sqrt(max(0,2*obs/ret-1)),'SICC':1-ret/obs}
    data.extend(float(f'{m+sigma*rng.gauss(0,ev):.14g}') for m in means)
    return data,score,stats


def verify(report,rows,rr,k,basis):
    """Check actual stored names, limits, sample order and scores before publication."""
    book=load_workbook(report,read_only=True,data_only=True)
    try:
        if rr:
            data=list(book[ra.SHEET].iter_rows(min_row=1,max_row=104,min_col=6,max_col=5+len(rows),values_only=True))
            series=list(zip(*data))
        else:
            sheet=book.worksheets[0]
            series=list(sheet.iter_rows(min_row=5,max_row=4+len(rows),min_col=13,
                                       max_col=16+len(rows[0]['values']),values_only=True))
        if len(series)!=len(rows):
            raise ValueError('A mentett riportból hiányzik egy jellemző.')
        for r,line in zip(rows,series):
            name,lo,hi=line[:3]
            vals=line[4:]
            expected=[r['spec'].lsl,r['spec'].usl,*r['values']]
            actual=[lo,hi,*vals]
            if name!=r['name'] or len(expected)!=len(actual) or any(
                    a!=b and (a is None or b is None or not math.isclose(a,b,rel_tol=1e-12))
                    for a,b in zip(expected,actual)):
                raise ValueError(f"{r['name']} – a mentett mérések vagy határok eltérnek.")
            score=ra.rr_score(vals[:90],k,basis,hi-lo) if rr else ca.capability(vals,lo,hi)
            if score is None or not math.isclose(score,r['score'],rel_tol=1e-6):
                raise ValueError(f'{name} – eltérő visszaszámolt eredmény.')
    finally:
        book.close()


def generate(job,src,dest,ask,run):
    raw=src.read_bytes()
    rows=parse(raw)
    policy=tp.load_policy(Path(job.policy))
    classify(rows,policy,job.rr)
    uncertain=[(r['name'],r['lowlimit'],r['highlimit']) for r in rows if r['override']]
    if uncertain and ask('absolute',(src.name,uncertain)) is True:
        classify(rows,policy,job.rr,True)
    viable=[r for r in rows if r['spec']]
    skipped=[(r['index'],r['name'],r['reason']) for r in rows if not r['spec']]
    if not viable:
        raise ValueError('Nincs szimulálható sor. '+str(skipped[:4]))
    bands=ask('csv_ranges',(src.name,viable,job.band,skipped))
    if not bands:
        raise ValueError('Nincs kiválasztott jellemző.')
    selected=[r for r in viable if r['index'] in bands]
    if not 1<=len(selected)<=1000 or len(selected)!=len(bands):
        raise ValueError('1–1000 értékelhető jellemzőt válassz.')
    n=100 if job.rr else job.samples
    if not 2<=n<=200:
        raise ValueError('Cpk-hoz 2–200 darab kell.')
    if job.rr:
        if job.ndc is not None and (not isinstance(job.ndc,int) or job.ndc<1):
            raise ValueError('Az NDC legalább 1 legyen.')
        if job.av_share is not None and not 0<=job.av_share<100:
            raise ValueError('Az AV/GRR arány 0 és 100% között legyen, 100% nélkül.')
    elif not isinstance(n,int) or (job.cp is not None and not 0<job.cp<math.inf):
        raise ValueError('Ellenőrizd a darabszámot és a Cp-t.')
    rng=ca.batch_rng(job.seed,hashlib.sha256(raw).hexdigest())
    k=constants(job.template) if job.rr else None
    summary=[]
    for r in rows:
        i=r['index']
        label=f"{r['name']} [{r.get('unit','')}]" if r.get('unit') else r['name']
        if i not in bands:
            summary.append([label,r['id1'],r['id2'],r['value'],r['reason'] or 'Kihagyva',None,None,''])
            continue
        a,b=bands[i]
        if not 0<a<=b or not math.isfinite(b) or (job.rr and job.basis=='study' and b>=100):
            raise ValueError(f'{label} – hibás céltartomány.')
        if not job.rr and job.cp is not None and r['spec'].lsl is not None and r['spec'].usl is not None:
            b=min(b,job.cp)
            if a>b:
                raise ValueError(f'{label} – a Cp kisebb a kért Cpk-nál.')
        if job.rr and job.basis=='study' and job.ndc:
            # ndc=floor(K*PV/GRR), study%=100*GRR/hypot(GRR,PV).
            lower=100/math.hypot(1,(job.ndc+1)/k[286])
            upper=100/math.hypot(1,job.ndc/k[286]) if job.ndc>1 else 100
            a,b=max(a,lower+1e-8),min(b,upper-1e-8)
            if a>b:
                raise ValueError(f'{label} – a study % és az NDC nem fér össze.')
        aim=rng.uniform(a,b)
        try:
            if job.rr:
                vals,score,stats=make_rr(r,k,job.basis,aim,rng,job.ndc,job.av_share)
            else:
                vals,score,stats=make_cpk(r,n,aim,rng,job.cp)
        except (ValueError,ArithmeticError) as exc:
            raise ValueError(f'{label} – {exc}') from exc
        spec=r['spec']
        r['values']=vals
        r['score']=score
        outside=sum((spec.lsl is not None and v<spec.lsl) or (spec.usl is not None and v>spec.usl) for v in vals)
        details=' | '.join(f'{key}={value:.8g}' for key,value in stats.items())
        summary.append([label,r['id1'],r['id2'],r['value'],f'{spec.mode} {spec.lsl} … {spec.usl}',aim,score,
                        f'{details} | Outside: {outside}/{n}'])
    digest=hashlib.sha256(raw).hexdigest()
    with TemporaryDirectory(dir=dest,prefix=MARK) as tmp:
        root=Path(tmp)
        for t in range(n):
            folder=root/str(1+t//10) if job.rr else root
            folder.mkdir(exist_ok=True)
            with (folder/f'{1+(t%10 if job.rr else t):03}.dcl').open('w',encoding='utf-8',newline='') as f:
                out=csv.writer(f)
                out.writerow([MARK,'','','',f'SIM{t+1:03}'])
                for r in selected:
                    out.writerow(['0',r['name'],str(r['values'][t])+r['unit'],r['nominal'],
                                  r['lowlimit'].replace(',','.'),r['highlimit'].replace(',','.')])
        # Preserve resolved modes when skipping rows changes the original 1-based indices.
        cfg=root/'tolerance_config.json'
        cfg.write_text(json.dumps({'index_overrides':{i:r['spec'].mode for i,r in enumerate(selected,1)}}))
        reports=run(root,cfg)
        if len(reports)!=1:
            raise ValueError('Egy szimulációhoz egy riport szükséges.')
        report=reports[0]
        verify(report,selected,job.rr,k,job.basis)
        destfile=dest/(MARK+'_'+('RR' if job.rr else 'Cpk')+'.xlsx')
        metric=ra.BASIS[job.basis] if job.rr else 'Cpk'
        xml=ca.audit_xml(summary,['Characteristic','ID1','ID2','Source value','Limits / skipped','Target',metric,'Calculated statistics'],
                         job.seed,[],digest,f'{MARK} | {src.name} | n={n} | {metric} | Simulated data only')
        xml=xml.replace(b'Original report sheets are unchanged. Only this worksheet contains audit and simulated values.',
                        b'ALL STUDY READINGS ARE SIMULATED. Original CSV values appear only in the Source value column.')
        ca.append_summary(report,destfile,hashlib.sha256(report.read_bytes()).hexdigest(),'SYNTHETIC CSV',xml)
    return [destfile]
