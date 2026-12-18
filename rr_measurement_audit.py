#!/usr/bin/env python3
"""Read-only full metric audit for four MSA4/EMP RR templates. Python 3.10+.
Install openpyxl. Outputs metric-level CSV and optional reviewed action plan.
Does not alter measurements, formulas, limits or source workbook.
"""
import argparse, csv, math, statistics as st
from collections import Counter, defaultdict
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

SHEET='FICHIER DE MESU'

def num(x):
    return float(x) if isinstance(x,(int,float)) and not isinstance(x,bool) and math.isfinite(x) else None

def pct(a,b): return 100*a/b if b is not None and b>0 else None

def divide(a,b): return a/b if b is not None and b>0 else None

def nearest(mean,lo,hi):
    return min([d for d in (mean-lo if lo is not None else None,hi-mean if hi is not None else None) if d is not None],default=None) if mean is not None else None

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('input',nargs='?',type=Path,default=Path.cwd(),help='Original report or folder (default: current folder)')
    p.add_argument('--output-dir',type=Path)
    p.add_argument('--list-only',action='store_true',help='List matching reports without writing audit files')
    p.add_argument('--max-rr',type=float,default=10,help='Percent, strict upper limit for R&R')
    p.add_argument('--min-ndc',type=int,default=5)
    p.add_argument('--min-dr',type=float,default=None,help='Optional independently approved DR review threshold')
    p.add_argument('--min-sicc',type=float,default=None,help='Optional independently approved SICC review threshold')
    p.add_argument('--non-interactive',action='store_true')
    a=p.parse_args()
    if not math.isfinite(a.max_rr) or not 0<a.max_rr<=100 or a.min_ndc<1: p.error('Invalid R&R/NDC limits')
    if a.min_dr is not None and (not math.isfinite(a.min_dr) or a.min_dr<0): p.error('Invalid DR threshold')
    if a.min_sicc is not None and (not math.isfinite(a.min_sicc) or a.min_sicc>1): p.error('Invalid SICC threshold')
    if a.input.is_dir():
        sources=sorted(f for f in a.input.rglob('*.xlsx') if not f.name.casefold().startswith(('~$','base_','rr_stage_')) and not f.is_symlink() and not any(t in f.name.casefold() for t in ('synthetic_test','synthetic test','synthetic-test')) and any(t in f.stem.casefold() for t in ('rr','randr','r&r')))
    else: sources=[a.input]
    if not sources: p.error('No original R&R reports found')
    if a.list_only:
        for source in sources: print(source)
        return 0
    failed=False
    for source in sources:
        try: audit(source,a)
        except (ValueError, KeyError, OSError) as exc: print(f'ERROR {source}: {exc}');failed=True
    return int(failed)

def audit(source,a):
    wb=load_workbook(source,read_only=True,data_only=True)
    try:
        if 'SYNTHETIC TEST AUDIT' in wb.sheetnames: raise ValueError('Use the original report, not a synthetic workbook')
        if SHEET not in wb.sheetnames: raise ValueError('Measurement sheet missing')
        ws=wb[SHEET]; rows=list(ws.iter_rows(min_row=1,max_row=328,values_only=True))
        def get(r,c): return rows[r-1][c-1] if c<=len(rows[r-1]) else None
        def d(r): return num(get(r,4))
        if tuple(get(r,5) for r in (1,2,3)) not in [('Parameter','LSL','USL'),('Paraméter','LSL','USL')]: raise ValueError('Unexpected measurement sheet layout')
        if tuple(d(r) for r in (243,244,245))!=(10,3,3): raise ValueError('Expected 10 parts × 3 trials × 3 operators')
        k={r:d(r) for r in (233,234,235,239,240,241,282,283,284,285,286,323)}
        if any(v is None or v<=0 for v in k.values()) or k[285]>1: raise ValueError('Invalid or uncached template constants')
        method=get(281,4)
        if method not in ('ABERLINK','A2/D3/D4','3 sigma'): raise ValueError(f'Unknown control-chart method: {method}')
        factor_mode=method!='3 sigma'; target=None
        print(f'{source.name}: Xbar/R method = {"A2/D3/D4" if factor_mode else "3 sigma"}')
        # Only the configurable templates have the Cpk target block.
        if get(264,5):
            target=num(wb['GRAPHIQUES MSA']['B2'].value)
        cols=[i for i in range(6,len(rows[0])+1) if get(1,i) is not None and str(get(1,i)).strip()]
        if not cols: raise ValueError('No characteristics found')
        # Formula-valued observations are not original literal measurement evidence.
        # Inspect formula stream independently rather than trusting cached values.
        fw=load_workbook(source,read_only=True,data_only=False)
        try:
            bad_formula=defaultdict(list)
            for r,row in enumerate(fw[SHEET].iter_rows(min_row=5,max_row=104,max_col=max(cols)),5):
                for c in cols:
                    if row[c-1].data_type=='f': bad_formula[c].append(r)
        finally: fw.close()
        records=[]; grouped=defaultdict(list); cache_checks=Counter()
        for c in cols:
            letter=get_column_letter(c); name=str(get(1,c)); lo,hi=num(get(2,c)),num(get(3,c))
            override=num(get(288,c)); resolution=num(get(320,c)); independent=num(get(324,c))
            width=override if override is not None and override>0 else hi-lo if lo is not None and hi is not None and hi>lo else None
            v=[num(get(r,c)) if r not in bad_formula[c] else None for r in range(5,105)]
            raw=[x for x in v if x is not None];core=v[:90]; n=sum(x is not None for x in core)
            def emit(row,metric,value,status='INFO',criterion='',action='',detail='',compare=True):
                label=get(row,5) if isinstance(row,int) else None
                cache=get(row,c) if isinstance(row,int) else None
                rec=dict(characteristic=name,column=letter,cell=f'{letter}{row}' if isinstance(row,int) else row,metric=metric,template_label=label or '',value=value,status=status,criterion=criterion,recommended_action=action,detail=detail,cached_value=cache if compare else '',cache_status='NOT_CHECKED')
                records.append(rec)
                if status in ('FLAG','REVIEW','UNDEFINED'): grouped[c].append(rec)
                # Compare numerical recalculation against stored formula cache. Percent rows use Excel fractions.
                if compare and isinstance(row,int) and num(value) is not None:
                    cached=num(cache); scale=100 if row in range(132,144) or row==151 else 1
                    if cached is None:
                        rec['cache_status']='MISSING_OR_NONNUMERIC';cache_checks['unavailable']+=1
                    elif math.isclose(value,cached*scale,rel_tol=1e-8,abs_tol=1e-9):
                        rec['cache_status']='MATCH';cache_checks['matched']+=1
                    else:
                        rec['cache_status']='MISMATCH';cache_checks['mismatch']+=1
                        mismatch=dict(rec,metric=metric+' cache comparison',status='REVIEW',criterion='Recalculated value equals saved result',recommended_action='Open in Excel, recalculate and verify formulas/source mapping before relying on report.',detail=f'Recalculated={value}; cached={cached*scale}')
                        records.append(mismatch);grouped[c].append(mismatch)
            def high(row,label,value,limit,action,na=False):
                status='N/A' if value is None and na else 'UNDEFINED' if value is None else 'FLAG' if value>=limit else 'PASS'
                emit(row,label,value,status,f'< {limit:g}',action)
            def low(row,label,value,limit,action): emit(row,label,value,'UNDEFINED' if value is None else 'FLAG' if value<limit else 'PASS',f'>= {limit:g}',action)
            def zero(row,label,value,action,detail='',na=False): emit(row,label,value,'N/A' if value is None and na else 'UNDEFINED' if value is None else 'FLAG' if value else 'PASS','= 0',action,detail)
            def info(row,label,value): emit(row,label,value,'INFO' if value is not None else 'N/A')
            if '_NA' in name.upper(): emit('name','Applicability marker',name,'REVIEW','Confirm applicability','Verify component applicability and instrument sentinel definitions; document exclusion only if authorized.',compare=False)
            if lo is not None and hi is not None and hi<=lo: emit('spec','Specification order',f'{lo}, {hi}','FLAG','USL > LSL','Verify against approved drawing / specification.',compare=False)
            for row,label,x in [(288,'Tolerance width override',override),(320,'Instrument resolution',resolution),(324,'Independent product SD',independent)]:
                entered=get(row,c)
                emit(row,label,x,'N/A' if entered in (None,'') else 'FLAG' if x is None or x<=0 else 'INFO','Optional positive numeric input','Verify approved value and units; do not infer from desired result.',compare=False)
            emit(112,'Core count',n,'PASS' if n==90 else 'FLAG','= 90','Recover missing original readings or repeat the study.',', '.join(f'{letter}{i+5}' for i,x in enumerate(core) if x is None))
            emit(113,'Completeness','COMPLETE' if n==90 else 'INCOMPLETE','PASS' if n==90 else 'FLAG','90 literal finite readings','Verify original study records.',compare=False)
            info(114,'LSL',lo);info(115,'USL',hi);info(116,'Tolerance width',width)
            info(252,'Total readings',len(raw));info(253,'Extra readings',len(raw)-n)
            if bad_formula[c]: emit('input','Formula-valued input',len(bad_formula[c]),'FLAG','Literal observations only','Recover verified original measurements.',str(bad_formula[c]),False)
            rawmean=st.mean(raw) if raw else None; rawsd=st.stdev(raw) if len(raw)>1 else None
            info(256,'Pooled mean',rawmean);info(257,'Pooled sample SD',rawsd)
            distance=nearest(rawmean,lo,hi); cap=distance/(3*rawsd) if distance is not None and rawsd is not None and rawsd>0 else None
            rawmax=distance/(3*target) if target and target>0 and distance is not None and distance>0 else None
            if get(264,5):
                info(265,'Raw maximum allowed sigma',rawmax);info(266,'Pooled capability ratio',cap)
                emit(267,'Pooled target assessment',cap,'N/A' if target is None or target<=0 or (lo is None and hi is None) else 'UNDEFINED' if cap is None else 'FLAG' if cap<target else 'PASS',f'>= {target} (descriptive only)','Verify target, measurement process and representative independent production data; do not treat R&R readings as production Cpk.',compare=False)
            chart_sd=rawmax if get(264,5) else rawsd
            u=rawmean+3*chart_sd if rawmean is not None and chart_sd is not None else None;l=rawmean-3*chart_sd if u is not None else None
            info(258,'Raw chart UCL',u);info(259,'Raw chart LCL',l)
            rawout=sum(x>u or x<l for x in raw) if u is not None else None
            zero(268 if get(264,5) else 'raw','Raw chart points outside limits',rawout,'Investigate recorded values and chart basis; verify process conditions.',','.join(f'{letter}{i+5}' for i,x in enumerate(v) if x is not None and u is not None and (x>u or x<l)),True)
            if get(264,5):
                info(274,'Raw statistical UCL',rawmean+3*rawsd if rawsd is not None else None);info(275,'Raw statistical LCL',rawmean-3*rawsd if rawsd is not None else None)
            if n!=90:
                for row in list(range(117,159))+list(range(290,313))+[321,322,325,326]:
                    emit(row,'Study result unavailable',None,'N/A','Complete 90-reading study first',compare=False)
                continue
            groups=[[core[o*30+t*10+p] for t in range(3)] for o in range(3) for p in range(10)]
            means=[st.mean(g) for g in groups]; ranges=[max(g)-min(g) for g in groups]
            ops=[st.mean(means[o*10:o*10+10]) for o in range(3)];opr=[st.mean(ranges[o*10:o*10+10]) for o in range(3)]
            parts=[st.mean(means[o*10+p] for o in range(3)) for p in range(10)]
            mean=st.mean(core);rbar=st.mean(ranges);xd=max(ops)-min(ops);rp=max(parts)-min(parts)
            ev=rbar*k[233];av=math.sqrt(max(0,(xd*k[234])**2-ev**2/30));grr=math.hypot(ev,av);pv=rp*k[235];tv=math.hypot(grr,pv)
            for row,label,value in zip(range(117,132),['Grand mean','Average range','Operator A mean','Operator B mean','Operator C mean','Operator A average range','Operator B average range','Operator C average range','Operator mean difference','Part mean range','EV sigma','AV sigma','GRR sigma','PV sigma','TV sigma'],[mean,rbar,*ops,*opr,xd,rp,ev,av,grr,pv,tv]): info(row,label,value)
            repeat='Investigate repeatability: instrument resolution, fixture, contact, environment and repeat procedure; remeasure after correction.'
            repro='Investigate operator technique, setup and training; repeat study after standardization.'
            general=repeat if ev>=av else repro
            discrimination='Verify part identity and representative part spread; improve measurement repeatability/reproducibility and rerun.'
            for row,metric,sigma,act in [(132,'EV study %',ev,repeat),(133,'AV study %',av,repro),(134,'GRR study %',grr,discrimination)]: high(row,metric,pct(sigma,tv),a.max_rr,act)
            info(135,'PV study %',pct(pv,tv))
            for row,metric,sigma,act in [(136,'EV tolerance %',ev,repeat),(137,'AV tolerance %',av,repro),(138,'GRR tolerance %',grr,general)]: high(row,metric,pct(k[239]*sigma,width),a.max_rr,act,width is None)
            info(139,'PV tolerance %',pct(k[239]*pv,width))
            for row,label,sigma in [(140,'EV contribution %',ev),(141,'AV contribution %',av),(142,'GRR contribution %',grr),(143,'PV contribution %',pv)]:
                x=100*(sigma/tv)**2 if tv else None
                if row==143: info(row,label,x)
                else: high(row,label,x,a.max_rr**2/100,general if row==142 else repeat if row==140 else repro)
            rawndc=k[286]*pv/grr if grr>0 else None;ndc=max(1,math.floor(rawndc)) if rawndc is not None else None
            low(144,'NDC',ndc,a.min_ndc,discrimination)
            for row,label,x in [(145,'Tolerance R&R status',pct(k[239]*grr,width)),(158,'Study R&R status',pct(grr,tv))]:
                status='NO VARIATION' if tv==0 else 'N/A' if x is None else 'CAPABLE' if x<10 else 'REVIEW REQUIRED' if x<30 else 'NOT CAPABLE'
                emit(row,label,status,'UNDEFINED' if tv==0 else 'N/A' if x is None else 'PASS' if x<10 else 'REVIEW' if x<30 else 'FLAG','Template: <10% capable; <30% review; >=30% not capable',general,compare=False)
            xhalf=k[283]*rbar if factor_mode else 3*ev/math.sqrt(3);ucl=k[284]*rbar if factor_mode else rbar+3*k[241]*ev;lcl=0 if factor_mode else max(0,rbar-3*k[241]*ev)
            for row,label,value in [(146,'Subgroup mean UCL',mean+xhalf),(147,'Subgroup mean LCL',mean-xhalf),(148,'Range UCL',ucl),(149,'Range LCL',lcl)]:info(row,label,value)
            outs=[i for i,x in enumerate(means) if x>mean+xhalf or x<mean-xhalf];bad=[i for i,x in enumerate(ranges) if x>ucl];below=[i for i,x in enumerate(ranges) if x<lcl]
            refs=lambda ix:'; '.join(f'{"ABC"[i//10]}/part {i%10+1}: '+','.join(f'{letter}{5+(i//10)*30+t*10+i%10}' for t in range(3)) for i in ix)
            info(150,'Means outside Xbar limits',len(outs));low(151,'Means outside Xbar limits %',100*len(outs)/30,100*k[285],discrimination)
            zero(152,'Ranges above UCL',len(bad),repeat,refs(bad));zero('range LCL','Ranges below LCL',len(below),repeat,refs(below))
            oo=[i for i,x in enumerate(core) if (lo is not None and x<lo) or (hi is not None and x>hi)]
            zero(153,'Core readings outside specification',len(oo) if lo is not None or hi is not None else None,'Verify drawing, units and original readings; investigate nonconforming product; retain evidence.',','.join(f'{letter}{i+5}' for i in oo),True)
            ret=rbar/k[240];vr=ret**2;hm=k[282]*ret/math.sqrt(30);hr=k[282]*k[241]*ret/math.sqrt(10)
            for row,label,value in [(154,'Operator mean UCL',mean+hm),(155,'Operator mean LCL',mean-hm),(156,'Operator range UCL',max(0,rbar+hr)),(157,'Operator range LCL',max(0,rbar-hr))]:info(row,label,value)
            for i,x in enumerate(means):info(160+i,f'Subgroup mean {"ABC"[i//10]}/{i%10+1}',x)
            for i,x in enumerate(ranges):emit(191+i,f'Subgroup range {"ABC"[i//10]}/{i%10+1}',x,'FLAG' if i in bad or i in below else 'PASS',f'{lcl:g} <= range <= {ucl:g}',repeat,refs([i]))
            for i,x in enumerate(parts):info(222+i,f'Part {i+1} mean',x)
            if get(264,5):
                dist=nearest(mean,lo,hi);sm=dist/(3*target) if target and target>0 and dist is not None and dist>0 else None
                for row,label,value in [(269,'Study max allowed sigma',sm),(270,'Subgroup target UCL',mean+3*sm/math.sqrt(3) if sm is not None else None),(271,'Subgroup target LCL',mean-3*sm/math.sqrt(3) if sm is not None else None),(272,'Operator target UCL',mean+3*sm/math.sqrt(30) if sm is not None else None),(273,'Operator target LCL',mean-3*sm/math.sqrt(30) if sm is not None else None)]:info(row,label,value)
                if sm is not None:
                    zero('target Xbar','Subgroup means outside capability target band',sum(abs(x-mean)>3*sm/math.sqrt(3) for x in means),discrimination)
                    zero('target operator','Operator means outside capability target band',sum(abs(x-mean)>3*sm/math.sqrt(30) for x in ops),repro)
            sm=st.stdev(parts);obs=sm**2+8/9*vr;used=independent**2 if independent is not None and independent>0 else obs;true=max(0,used-vr)
            dr=math.sqrt(max(0,2*used/vr-1)) if vr>0 else None;sicc=1-vr/used if used>0 else None
            for row,label,x in [(290,'EMP retest sigma',ret),(291,'EMP retest variance',vr),(292,'EMP operator mean error',ret/math.sqrt(30)),(293,'EMP range SD',k[241]*ret),(294,'EMP average range SD',k[241]*ret/math.sqrt(10)),(295,'Part mean SD',sm),(296,'Part mean variance',sm**2),(297,'Variance correction',8/9),(298,'Observed product variance',obs),(299,'Estimated true product variance',true)]:info(row,label,x)
            for row,label,x,limit in [(300,'DR',dr,a.min_dr),(301,'SICC',sicc,a.min_sicc)]:
                if limit is not None: low(row,label,x,limit,discrimination)
                else: emit(row,label,x,'UNDEFINED' if x is None else 'REVIEW' if (row==301 and x<0) or (row==300 and 2*used/vr-1<0) else 'INFO','Descriptive; no automatic approval cutoff',discrimination)
            bias=[i for i,x in enumerate(ops) if x>mean+hm or x<mean-hm];rop=[i for i,x in enumerate(opr) if x>rbar+hr or x<max(0,rbar-hr)]
            zero(302,'EMP operator mean signals',len(bias),repro,','.join('ABC'[i] for i in bias));zero(303,'EMP operator range signals',len(rop),repeat,','.join('ABC'[i] for i in rop))
            for row,label,value,flag,act in [(304,'Relative operator bias assessment','BIAS SIGNAL' if bias else 'NO SIGNAL',bool(bias),repro),(305,'Operator repeatability assessment','UNSTABLE' if len(rop)>1 else 'RETRAIN' if rop else 'NO SIGNAL',bool(rop),repeat),(306,'Part discrimination assessment','LOW DISCRIMINATION' if len(outs)/30<k[285] else 'DISCRIMINATES',len(outs)/30<k[285],discrimination)]:emit(row,label,value,'FLAG' if flag else 'PASS','Template assessment',act,compare=False)
            info(307,'Unrounded NDC',rawndc)
            for i,x in enumerate(ops):info(308+i,f'Operator {"ABC"[i]} deviation',x-mean)
            info(311,'Outside specification count',len(oo) if lo is not None or hi is not None else None);info(312,'Readings per part',9)
            info(321,'EMP possible error',k[323]*ret);info(322,'Effective decision increment',max(resolution,k[323]*ret) if resolution is not None and resolution>0 else None);info(325,'EMP variance used',used);info(326,'Variance source','INDEPENDENT SAMPLE' if independent is not None and independent>0 else 'STUDY PART MEANS')
            lev=rbar*3.05;lav=math.sqrt(max(0,(xd*2.7)**2-lev**2/30));lg=math.hypot(lev,lav);lp=rp*1.62;lt=math.hypot(lg,lp)
            lw=hi-lo if lo is not None and hi is not None and hi>lo else None
            # CAPA QS9000 suppresses tolerance ratios for constant studies.
            base=20*(c-6)
            for label,x,offset in [('EV',lev,4),('AV',lav,6),('GRR',lg,8),('PV',lp,10),('TV',lt,12)]:
                info(f'CAPA QS9000!E{base+offset}',f'Legacy {label} (5.15 sigma method)',x)
                if label!='TV':
                    ref=f'CAPA QS9000!I{base+offset-1}'
                    ratio=pct(x,lw) if max(core)>min(core) else None
                    if label=='PV':info(ref,'Legacy PV tolerance %',ratio)
                    else:high(ref,f'Legacy {label} tolerance %',ratio,a.max_rr,repeat if label=='EV' else repro if label=='AV' else general,lw is None)
            info('QS9000','Derived legacy study % (not template acceptance metric)',pct(lg,lt))
        # Write every metric, not just failures, before prompting.
        out=a.output_dir or source.parent;out.mkdir(parents=True,exist_ok=True)
        stem=source.stem; report=out/f'{stem}_FULL_AUDIT.csv'; plan=out/f'{stem}_ACTION_PLAN.csv'
        if report.exists() or plan.exists():
            import time
            suffix=str(time.time_ns());report=out/f'{stem}_{suffix}_FULL_AUDIT.csv';plan=out/f'{stem}_{suffix}_ACTION_PLAN.csv'
        with report.open('w',encoding='utf-8-sig',newline='') as f:
            writer=csv.DictWriter(f,fieldnames=list(records[0]));writer.writeheader();writer.writerows(records)
        flagged=report.with_name(report.name.replace('_FULL_AUDIT.csv','_FLAGS.csv'))
        with flagged.open('w',encoding='utf-8-sig',newline='') as f:
            writer=csv.DictWriter(f,fieldnames=list(records[0]));writer.writeheader()
            writer.writerows(r for rs in grouped.values() for r in rs)
        print(f'Flagged metrics: {flagged}')
        print(f'{source.name}: {len(cols)} characteristics; {len(grouped)} with flags/review/undefined; {dict(Counter(r["status"] for r in records))}\nMetrics: {report}')
        print('Numeric cache comparisons:',dict(cache_checks))
        if cache_checks['unavailable']:
            print('WARNING: Missing/non-numeric Excel caches are not verified; open and recalculate in Excel to compare saved results.')
        if a.non_interactive:return
        print('Choose corrective actions for real measurements. No data will be altered. Enter = accept proposed action; s = skip; c = custom action; q = stop prompts and save plan.')
        with plan.open('w',encoding='utf-8-sig',newline='') as f:
            fields=['characteristic','column','cell','metric','value','status','criterion','recommended_action','detail','decision','user_action']
            writer=csv.DictWriter(f,fieldnames=fields,extrasaction='ignore');writer.writeheader();stop=False
            for i,(c,rs) in enumerate(grouped.items(),1):
                print(f'\n[{i}/{len(grouped)}] {rs[0]["characteristic"]} ({rs[0]["column"]}) — {len(rs)} signals')
                for r in rs:print(f'  {r["cell"]} {r["metric"]}: {r["value"]} [{r["status"]}] {r["criterion"]}\n    Proposed: {r["recommended_action"]}\n    Detail: {r["detail"]}')
                while True:
                    try: mode=input('Review [a=accept all proposed actions / s=defer all / Enter=individual / q=stop]: ').strip().lower()
                    except (EOFError,KeyboardInterrupt):mode='q'
                    if mode in ('a','s','','q'):break
                if mode=='q':break
                if mode in ('a','s'):
                    for r in rs:writer.writerow(dict(r,decision='PLANNED' if mode=='a' else 'DEFERRED',user_action=r['recommended_action'] if mode=='a' else ''))
                    f.flush();continue
                for r in rs:
                    print(f'\n{r["metric"]}: {r["recommended_action"]}\n{r["detail"]}')
                    while True:
                        try: choice=input('Action [Enter/s/c/q]: ').strip().lower()
                        except (EOFError,KeyboardInterrupt):choice='q'
                        if choice in ('','s','c','q'):break
                    if choice=='q':stop=True;break
                    action=r['recommended_action'] if not choice else ''
                    if choice=='c':
                        try:action=input('Document corrective action: ').strip()
                        except (EOFError,KeyboardInterrupt):stop=True;break
                    writer.writerow(dict(r,decision='DEFERRED' if choice=='s' else 'PLANNED',user_action=action));f.flush()
                if stop:break
        print(f'Action plan: {plan}. Original workbook unchanged.')
    finally: wb.close()

if __name__=='__main__': raise SystemExit(main())
