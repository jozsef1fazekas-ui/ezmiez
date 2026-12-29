#!/usr/bin/env python3
"""Source-preserving metric audit for four MSA4/EMP RR templates. Python 3.10+.
Install openpyxl and lxml. Keep cpk_measurement_audit.py alongside this script.
Outputs metric CSV files, a workbook copy with a new summary and an optional action plan.
Does not alter measurements, formulas, limits or source workbook.
"""
import argparse, csv, math, statistics as st
from collections import Counter, defaultdict
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import hashlib
from io import BytesIO
from zipfile import ZipFile, BadZipFile
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
import secrets
from tempfile import TemporaryDirectory
from cpk_measurement_audit import (
    append_summary, audit_xml, batch_options, batch_rng, planned_trials,
    separate_summary, peer_warnings, peer_note,
    read_band, resolution as decimal_places, stored_round,
)

SHEET='FICHIER DE MESU'

def num(x):
    return float(x) if isinstance(x,(int,float)) and not isinstance(x,bool) and math.isfinite(x) else None

def pct(a,b): return 100*a/b if b is not None and b>0 else None

def divide(a,b): return a/b if b is not None and b>0 else None

def nearest(mean,lo,hi):
    return min([d for d in (mean-lo if lo is not None else None,hi-mean if hi is not None else None) if d is not None],default=None) if mean is not None else None

BASIS = {"tolerance": "GRR tolerance %", "study": "GRR study %",
         "legacy": "Legacy GRR tolerance %"}


def rr_score(values, k, basis, width):
    """Recalculate the selected metric from all 90 rounded test observations."""
    groups = [values[o*30+p:o*30+p+30:10] for o in range(3) for p in range(10)]
    means = [st.mean(g) for g in groups]
    operators = [st.mean(means[o:o+10]) for o in (0,10,20)]
    rbar = st.mean(max(g)-min(g) for g in groups)
    legacy = basis == "legacy"
    ev = rbar * (3.05 if legacy else k[233])
    av = math.sqrt(max(0, ((max(operators)-min(operators)) *
                           (2.7 if legacy else k[234]))**2 - ev**2/30))
    grr = math.hypot(ev, av)
    if basis == "study":
        parts = [st.mean(means[p::10]) for p in range(10)]
        pv = (max(parts)-min(parts))*k[235]
        return pct(grr, math.hypot(grr, pv))
    return pct(grr if legacy else k[239]*grr, width)


def regression_reason(before, after):
    return next((name for name,_,_ in regression_changes(before, after)), None)


def regression_changes(before, after):
    """Compare two runs of the same audit, ignoring formula cache and peer annotations."""
    higher = {'NDC', 'Unrounded NDC', 'DR', 'SICC', 'Means outside Xbar limits %',
              'Pooled capability ratio', 'PV study %', 'PV contribution %'}
    lower = {'EV sigma','AV sigma','GRR sigma','Average range','Operator mean difference',
             'EMP retest sigma','EMP possible error','Effective decision increment',
             'Pooled sample SD','Legacy EV (5.15 sigma method)','Legacy AV (5.15 sigma method)',
             'Legacy GRR (5.15 sigma method)','Derived legacy study % (not template acceptance metric)'}
    ranking = {'PASS':0,'INFO':0,'REVIEW':1,'FLAG':2,'UNDEFINED':3}
    index = {(r['metric'],r['cell']): r for r in after}
    for old in before:
        name = old['metric']
        if name.endswith(' cache comparison') or old['status']=='N/A':
            continue
        new = index.get((name,old['cell']))
        if not new or new['status']=='N/A' or ranking[new['status']] > ranking[old['status']]:
            yield name, old, new
            continue
        a, b = num(old['value']), num(new['value'])
        if a is None:
            continue
        if b is None or not math.isfinite(b):
            yield name, old, new
            continue
        if math.isclose(a,b,rel_tol=1e-12):
            continue
        if name in higher and b<a:
            yield name, old, new
            continue
        if (name in lower or old['criterion']=='= 0' or
                name.startswith(('EV ', 'AV ', 'GRR ', 'Legacy EV ', 'Legacy AV ', 'Legacy GRR '))) and b>a:
            yield name, old, new
            continue
        if name.endswith(' deviation') and abs(b)>abs(a):
            yield name, old, new
            continue


def rr_sample(core, original, k, basis, width, band, aim, rng, increment, guard, *, allow_loss=False):
    """Scale deviations within each part. Keep the 10 part identities and trial order."""
    centers = [st.mean(core[p::10]) for p in range(10)]
    digits = decimal_places(core)
    low, high = band
    best = None
    if basis == "study" and (original >= 100 or min(centers) == max(centers)):
        return None  # Cannot create discrimination from zero part spread.
    if original <= 0 or (not allow_loss and low > original):
        return None
    for attempt in range(36):
        target = aim if not attempt else rng.uniform(low, high)
        scale = target / original
        if basis == "study":
            scale *= math.sqrt((100-original)*(100+original)/((100-target)*(100+target)))
        values = []
        for i, x in enumerate(core):
            center = centers[i%10]
            v = center + (x-center)*scale
            if increment:
                v = x + round((v-x)/increment)*increment
            values.append(stored_round(v, digits))
        if min(values) == max(values) or values == core:
            continue
        if increment and any(not math.isclose((v-x)/increment, round((v-x)/increment),
                                              abs_tol=1e-6, rel_tol=0)
                             for v,x in zip(values,core)):
            continue
        score = rr_score(values, k, basis, width)
        if score is None or not low <= score <= high:
            continue
        if (not allow_loss and score > original) or not guard(values):
            continue
        if best is None or abs(score-aim) < abs(best[0]-aim):
            best = score, values
        if abs(score-aim) <= (high-low)*.01:
            break
    return best


def simulate(a, k, cols, get, records, suppressed, bad_formula, digest, evaluate):
    metric = BASIS[a.basis]
    a.pass_rule = f"{metric} < {a.max_rr:g}%"
    allow_pass = callable(getattr(a,"confirm_conforming",None))
    baseline = defaultdict(list)
    for record in records:
        if not record['metric'].startswith("Peer review"):
            baseline[record['column']].append(record)
    scores = {r["column"]: r["value"] for r in records if r["metric"] == metric}
    rng = batch_rng(a.seed, digest)
    summary, jobs, trace = [], [], []
    for c in cols:
        letter = get_column_letter(c)
        name, original = str(get(1,c)), scores.get(letter)
        row = [name, letter, f"{letter}5:{letter}94", original, None, None, "NOT_EVALUABLE", metric]
        summary.append(row)
        core = [num(get(r,c)) for r in range(5,95)]
        if c in suppressed or None in core or any(r<=94 for r in bad_formula[c]):
            row[7] += " | Suppressed, missing or formula-valued inputs"
            continue
        if "_NA" in name.upper() or min(core)==max(core):
            row[7] += " | Review applicability or constant readings"
            continue
        if original is None:
            row[7] += " | Metric unavailable"
            continue
        if original < a.max_rr:
            row[6] = "PASS"
            if not allow_pass or original <= 0:
                continue
        lo, hi = num(get(2,c)), num(get(3,c))
        width = hi-lo if lo is not None and hi is not None and hi>lo else None
        override, increment = num(get(288,c)), num(get(320,c))
        if a.basis == "tolerance" and override and override>0:
            width = override
        if a.basis != "study" and not width:
            row[7] += " | No approved tolerance width"
            continue
        if get(320,c) not in (None,"") and (increment is None or increment<=0):
            row[7] += " | Verify resolution"
            continue
        jobs.append((row, core, width, increment, c))
    for (row, core, width, increment, c), band, aim in planned_trials(
            a, jobs, rng, study=a.basis == "study"):
        low, high = band
        row[4] = aim
        rejected = Counter()
        def guard(values):
            trial = []
            evaluate(c, trial, values)
            reason = regression_reason(baseline[row[1]], trial)
            if reason:
                rejected[reason] += 1
            return not reason
        result = rr_sample(core, row[3], k, a.basis, width, band, aim, rng, increment, guard)
        degraded = False
        confirm_loss = getattr(a, "confirm_loss", None)
        if result is None and callable(confirm_loss):
            candidate = rr_sample(core, row[3], k, a.basis, width, band, aim, rng, increment,
                                  lambda values: True, allow_loss=True)
            if candidate:
                trial = []
                evaluate(c, trial, candidate[1])
                changes = list(regression_changes(baseline[row[1]], trial))
                losses = []
                for name, old, new in changes:
                    if not new or new['status'] in ('N/A','UNDEFINED') or (
                            num(old['value']) is not None and num(new['value']) is None):
                        rejected[name] += 1
                        break
                    losses.append(f"{name}: {old['value']} ({old['status']}) → {new['value']} ({new['status']})")
                else:
                    if not losses or confirm_loss(row[1],row[0],losses) is True:
                        result = candidate
                        if losses:
                            degraded = True
                            row[7] += " | CONFIRMED SYNTHETIC DEGRADATION: " + "; ".join(losses)
                    else:
                        row[7] += " | Degradation declined"
                        row[6] = "SKIPPED"
                        continue
        if result is None:
            row[6] = "NO_VALID_SAMPLE"
            if rejected:
                row[7] += " | Protected statistics: " + ", ".join(rejected)
            elif low > row[3]:
                row[7] += " | Requested band would increase GRR"
            else:
                row[7] += " | Check precision, part spread and requested interval"
            continue
        achieved, values = result
        row[5:7] = achieved, ("SYNTHETIC_DEGRADED" if degraded else "SYNTHETIC_VALIDATED")
        for r,(old,new) in enumerate(zip(core, values),5):
            trace.append([SHEET, f"{row[1]}{r}", old, new,
                          f"SYNTHETIC TEST ONLY | {row[0]} | {metric} [{low}, {high}]"])
    print("Synthetic test results:", dict(Counter(r[6] for r in summary)), "seed:", a.seed)
    headers = ["Characteristic","Column","Core range","Original GRR %","Random aim %","Synthetic GRR %","Status","Notes"]
    label = ("Test ranges (%) in Notes." if getattr(a, "choose_ranges", None)
             else f"Synthetic range [{a.band[0]}, {a.band[1]}] %.")
    scope = (f"{a.pass_rule} requires confirmation." if allow_pass else
             f"{metric} >= {a.max_rr:g} only.")
    description = (f"{scope} {label} "
                   "Trial also checked for worsening audit metrics. Supplementary readings unchanged.")
    return audit_xml(summary, headers, a.seed, trace, digest, description)


def summary_copy(source, digest, destination, records, grouped, checks, method, target, actions, simulation=None, separate=False):
    """Write only a new worksheet, leaving the complete source package intact."""
    book = Workbook(write_only=True)
    sheet = book.create_sheet("RR AUDIT")
    sheet.freeze_panes = "C7"
    for col, width in zip("ABCDEFGHIJ", [32, 22, 42, 18, 19, 34, 65, 18, 65, 50]):
        sheet.column_dimensions[col].width = width

    def add(values):
        row = []
        for value in values:
            if isinstance(value, str):
                cell = WriteOnlyCell(sheet, value=ILLEGAL_CHARACTERS_RE.sub(" ", value))
                cell.data_type = "s"
                value = cell
            row.append(value)
        sheet.append(row)

    totals = Counter(r["status"] for r in records)
    add(["Gage R&R audit", source.name, "SHA-256", digest])
    add(["Method", method, "Capability target", target, "Signals", sum(map(len, grouped.values()))])
    add([f"{key}  {totals[key]}" for key in ("PASS", "FLAG", "REVIEW", "UNDEFINED", "INFO", "N/A")])
    add(["Excel cache checks", *[f"{k}  {checks[k]}" for k in ("matched", "mismatch", "unavailable")]])
    add(["Full metric export", destination.with_name(destination.stem.removesuffix("_AUDITED") + "_FULL_AUDIT.csv").name])
    add(["Characteristic", "Source", "Metric", "Status", "Value", "Criterion", "Recommended action",
         "Decision", "Selected action", "Details"])
    last = 6
    for findings in grouped.values():
        for r in findings:
            decision, action = actions.get(id(r), ("UNREVIEWED", ""))
            add([r[k] for k in ("characteristic", "cell", "metric", "status", "value", "criterion",
                                 "recommended_action")] + [decision, action, r["detail"]])
            last += 1
    sheet.auto_filter.ref = f"A6:J{last}"
    stream = BytesIO()
    book.save(stream)
    with ZipFile(stream) as package:
        xml = package.read("xl/worksheets/sheet1.xml")
    if separate:
        sheets = [("RR AUDIT",xml)]
        if simulation is not None:
            sheets.append(("RR SYNTHETIC TEST",simulation))
        title = separate_summary(source,destination,digest,sheets)
    elif simulation is None:
        title = append_summary(source, destination, digest, "RR AUDIT", xml)
    else:
        with TemporaryDirectory(dir=destination.parent) as tmp:
            stage = Path(tmp)/"rr_stage_audit.xlsx"
            title = append_summary(source, stage, digest, "RR AUDIT", xml)
            extra = append_summary(stage, destination, hashlib.sha256(stage.read_bytes()).hexdigest(),
                                   "RR SYNTHETIC TEST", simulation)
            title += " + " + extra
    print(f"Audit copy: {destination} | {title}")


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
    batch_options(p)
    p.add_argument('--basis',choices=tuple(BASIS),default='tolerance',
                   help='Batch selection and target basis: MSA4 tolerance (default), MSA4 study or legacy tolerance.')
    p.add_argument('--seed',type=int,help='Reproduce batch targets for the same source and settings.')
    a=p.parse_args()
    read_band(p,a,percent=True)
    if a.band and a.basis == 'study' and a.band[1]>=100:
        p.error('Study GRR requires an upper bound below 100%.')
    if a.batch and a.seed is None:
        a.seed=secrets.randbits(64)
    if not math.isfinite(a.max_rr) or not 0<a.max_rr<=100 or a.min_ndc<1: p.error('Invalid R&R/NDC limits')
    if a.min_dr is not None and (not math.isfinite(a.min_dr) or a.min_dr<0): p.error('Invalid DR threshold')
    if a.min_sicc is not None and (not math.isfinite(a.min_sicc) or a.min_sicc>1): p.error('Invalid SICC threshold')
    if a.input.is_dir():
        sources=sorted(f for f in a.input.rglob('*.xlsx') if not f.name.casefold().startswith(('~$','base_','rr_stage_')) and '_audited' not in f.stem.casefold() and not f.is_symlink() and not any(t in f.name.casefold() for t in ('synthetic_test','synthetic test','synthetic-test')) and any(t in f.stem.casefold() for t in ('rr','randr','r&r')))
    else: sources=[a.input]
    if not sources: p.error('No original R&R reports found')
    if a.list_only:
        for source in sources: print(source)
        return 0
    failed=False
    for source in sources:
        try: audit(source,a)
        except (ValueError, KeyError, OSError, BadZipFile, RuntimeError) as exc: print(f'ERROR {source}: {exc}');failed=True
    return int(failed)

def audit(source,a):
    digest=hashlib.sha256(source.read_bytes()).hexdigest()
    wb=load_workbook(source,read_only=True,data_only=True)
    try:
        # Prior audit tabs are never read as measurement evidence.
        if SHEET not in wb.sheetnames: raise ValueError('Measurement sheet missing')
        ws=wb[SHEET]; rows=list(ws.iter_rows(min_row=1,max_row=328,values_only=True))
        def get(r,c): return rows[r-1][c-1] if c<=len(rows[r-1]) else None
        def d(r): return num(get(r,4))
        if tuple(get(r,5) for r in (1,2,3)) not in [('Parameter','LSL','USL'),('Paraméter','LSL','USL')]: raise ValueError('Unexpected measurement sheet layout')
        if tuple(d(r) for r in (243,244,245))!=(10,3,3): raise ValueError('Expected 10 parts × 3 trials × 3 operators')
        k={r:d(r) for r in (233,234,235,239,240,241,282,283,284,285,286,323)}
        if any(v is None or v<=0 for v in k.values()) or k[285]>1: raise ValueError('Invalid or uncached template constants')
        method=get(281,4)
        if method not in ('MSA4','ABERLINK','A2/D3/D4','3 sigma'): raise ValueError(f'Unknown control-chart method: {method}')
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
            calculation_row = next(fw[SHEET].iter_rows(min_row=112,max_row=112,max_col=max(cols)))
            suppressed = {c for c in cols if calculation_row[c-1].data_type != 'f'}
            for r,row in enumerate(fw[SHEET].iter_rows(min_row=5,max_row=104,max_col=max(cols)),5):
                for c in cols:
                    if row[c-1].data_type=='f': bad_formula[c].append(r)
        finally: fw.close()
        records=[]; grouped=defaultdict(list); cache_checks=Counter()
        def evaluate(c, records, trial=None):
            letter=get_column_letter(c); name=str(get(1,c)); lo,hi=num(get(2,c)),num(get(3,c))
            override=num(get(288,c)); resolution=num(get(320,c)); independent=num(get(324,c))
            width=override if override is not None and override>0 else hi-lo if lo is not None and hi is not None and hi>lo else None
            v=[num(get(r,c)) if r not in bad_formula[c] else None for r in range(5,105)]
            if trial is not None:
                v[:90] = trial
            raw=[x for x in v if x is not None];core=v[:90]; n=sum(x is not None for x in core)
            def emit(row,metric,value,status='INFO',criterion='',action='',detail='',compare=True):
                label=get(row,5) if isinstance(row,int) else None
                cache=get(row,c) if isinstance(row,int) else None
                rec=dict(characteristic=name,column=letter,cell=f'{letter}{row}' if isinstance(row,int) else row,metric=metric,template_label=label or '',value=value,status=status,criterion=criterion,recommended_action=action,detail=detail,cached_value=cache if compare else '',cache_status='NOT_CHECKED')
                records.append(rec)
                if trial is not None:
                    return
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
                if label.startswith(("EV ", "AV ", "Legacy EV ", "Legacy AV ")) and not label.endswith("contribution %"):
                    limit = getattr(a, "extra_limits", {}).get(label.removeprefix("Legacy ")[:2], limit)
                status='N/A' if value is None and na else 'UNDEFINED' if value is None else 'FLAG' if value>=limit else 'PASS'
                emit(row,label,value,status,f'< {limit:g}',action)
            def low(row,label,value,limit,action): emit(row,label,value,'UNDEFINED' if value is None else 'FLAG' if value<limit else 'PASS',f'>= {limit:g}',action)
            def zero(row,label,value,action,detail='',na=False): emit(row,label,value,'N/A' if value is None and na else 'UNDEFINED' if value is None else 'FLAG' if value else 'PASS','= 0',action,detail)
            def info(row,label,value): emit(row,label,value,'INFO' if value is not None else 'N/A')
            if c in suppressed:
                emit('layout','Study calculations suppressed',None,'REVIEW','Confirm applicability',
                     'Verify exclusion, metadata and the original report before calculating a study.',compare=False)
                if bad_formula[c]:
                    emit('input','Formula-valued input',len(bad_formula[c]),'FLAG','Literal observations only',
                         'Recover verified original measurements.',str(bad_formula[c]),False)
                return
            if get(264,5) and (target is None or target<=0):
                emit('GRAPHIQUES MSA!B2','Capability target',target,'REVIEW','Positive approved target',
                     'Verify the configured capability target and recalculate in Excel.',compare=False)
            for row, bound in [(2,lo),(3,hi)]:
                if bound is None and get(row,c) not in (None,''):
                    emit(row,'Invalid specification limit',get(row,c),'FLAG','Numeric or blank',
                         'Verify the approved engineering limits and units.',compare=False)
            if '_NA' in name.upper(): emit('name','Applicability marker',name,'REVIEW','Confirm applicability','Verify component applicability and instrument sentinel definitions; document exclusion only if authorized.',compare=False)
            if lo is not None and hi is not None and hi<=lo: emit('spec','Specification order',f'{lo}, {hi}','FLAG','USL > LSL','Verify against approved drawing / specification.',compare=False)
            if lo is not None and hi is not None and hi<=lo:
                lo=hi=None  # No valid engineering interval. Keep independent study results.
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
            # Partial evidence can show excursions even when no study statistic is valid.
            for start, stop, label in ((0,90,'Available core'), (90,100,'Supplementary')):
                if start == 0 and n == 90:
                    continue
                present = [i for i in range(start,stop) if v[i] is not None]
                if not present or (lo is None and hi is None):
                    continue
                outside = [i for i in present if (lo is not None and v[i]<lo) or
                           (hi is not None and v[i]>hi)]
                zero(f'{letter}{start+5}:{letter}{stop+4}',label+' readings outside specification',
                     len(outside),'Check the drawing, units and source readings. Investigate excursions without changing evidence.',
                     ', '.join(f'{letter}{i+5}' for i in outside))
            if n!=90:
                for row in list(range(117,159))+list(range(290,313))+[321,322,325,326]:
                    emit(row,get(row,5) or 'Study result unavailable',None,'N/A','Complete 90-reading study first',compare=False)
                return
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
        peers = []
        by_letter = {}
        for c in cols:
            start = len(records)
            evaluate(c,records)
            letter = get_column_letter(c)
            by_letter[letter] = c
            context = (str(get(4,c) or "").strip(), num(get(2,c)), num(get(3,c)), num(get(288,c)))
            for rec in records[start:]:
                if rec['metric'] in BASIS.values() and num(rec['value']) is not None:
                    peers.append((letter,rec['characteristic'],rec['metric'],rec['value'],context))
        a.peer_alerts = list(peer_warnings(peers))
        for warning in a.peer_alerts:
            letter = warning['key']
            finding = dict(characteristic=warning['name'],column=letter,cell=letter,
                metric="Peer review / "+warning['metric'],template_label="",value=warning['value'],
                status="REVIEW",criterion=f"Peer alert above {warning['ceiling']:.6g}",
                recommended_action="Check units, limits, resolution and operator setup against comparable parts.",
                detail=peer_note(warning),cached_value="",cache_status="NOT_CHECKED")
            records.append(finding)
            grouped[by_letter[letter]].append(finding)
        # Write every metric, not just failures, before prompting.
        out=a.output_dir or source.parent
        if a.batch and a.output_dir and a.input.is_dir():
            out=out/source.parent.relative_to(a.input)
        out.mkdir(parents=True,exist_ok=True)
        stem=source.stem + ("_SYNTHETIC_TEST_ONLY" if a.batch else ""); report=out/f'{stem}_FULL_AUDIT.csv'; plan=out/f'{stem}_ACTION_PLAN.csv'
        if any((out/f'{stem}_{suffix}').exists() for suffix in ('FULL_AUDIT.csv','FLAGS.csv','ACTION_PLAN.csv','AUDITED.xlsx')):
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
        actions={}
        def finish():
            dest=report.with_name(report.name[:-len('_FULL_AUDIT.csv')]+'_AUDITED.xlsx')
            simulation = simulate(a,k,cols,get,records,suppressed,bad_formula,digest,evaluate) if a.batch else None
            summary_copy(source,digest,dest,records,grouped,cache_checks,method,target,actions,simulation,getattr(a,"separate",False))
        review = getattr(a, "review_actions", None)
        if review and grouped:
            # A single table can plan multiple findings without merging their criteria.
            findings = [r for group in grouped.values() for r in group]
            choices = review(findings)
            fields = ["characteristic", "column", "cell", "metric", "value", "status",
                      "criterion", "recommended_action", "detail", "decision", "user_action"]
            with plan.open("w", encoding="utf-8-sig", newline="") as stream:
                writer = csv.DictWriter(stream, fieldnames=fields, extrasaction="ignore")
                writer.writeheader()
                for index, finding in enumerate(findings):
                    decision, action = choices.get(index, ("UNREVIEWED", ""))
                    if decision not in ("PLANNED", "DEFERRED", "UNREVIEWED"):
                        raise ValueError("Invalid corrective action decision")
                    actions[id(finding)] = decision, action
                    writer.writerow(dict(finding, decision=decision, user_action=action))
            finish()
            return
        if a.non_interactive or a.batch:
            finish()
            return
        print('Choose corrective actions for real measurements. No data will be altered. Enter = accept proposed action; s = skip; c = custom action; q = stop prompts and save plan.')
        with plan.open('w',encoding='utf-8-sig',newline='') as f:
            fields=['characteristic','column','cell','metric','value','status','criterion','recommended_action','detail','decision','user_action']
            writer=csv.DictWriter(f,fieldnames=fields,extrasaction='ignore');writer.writeheader();stop=False
            def record(r, decision, action):
                actions[id(r)] = (decision, action)
                writer.writerow(dict(r,decision=decision,user_action=action))
            for i,(c,rs) in enumerate(grouped.items(),1):
                print(f'\n[{i}/{len(grouped)}] {rs[0]["characteristic"]} ({rs[0]["column"]}) — {len(rs)} signals')
                for r in rs:print(f'  {r["cell"]} {r["metric"]}: {r["value"]} [{r["status"]}] {r["criterion"]}\n    Proposed: {r["recommended_action"]}\n    Detail: {r["detail"]}')
                while True:
                    try: mode=input('Review [a=accept all proposed actions / s=defer all / Enter=individual / q=stop]: ').strip().lower()
                    except (EOFError,KeyboardInterrupt):mode='q'
                    if mode in ('a','s','','q'):break
                if mode=='q':break
                if mode in ('a','s'):
                    for r in rs:record(r,'PLANNED' if mode=='a' else 'DEFERRED',r['recommended_action'] if mode=='a' else '')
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
                    record(r,'PLANNED' if action else 'DEFERRED',action);f.flush()
                if stop:break
            for findings in grouped.values():
                for r in findings:
                    if id(r) not in actions:
                        record(r,'UNREVIEWED','')
        finish()
        print(f'Action plan: {plan}. Original workbook unchanged.')
    finally: wb.close()

if __name__=='__main__': raise SystemExit(main())
