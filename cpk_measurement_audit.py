#!/usr/bin/env python3
"""Interactive Cpk audit and explicitly synthetic report-copy testing.
Install: python -m pip install openpyxl lxml
"""
import argparse
import math
import os
import sys
import random
import secrets
import hashlib
import statistics as st
from collections import Counter
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

BANNER = "SYNTHETIC TEST COPY — NOT ACTUAL MEASUREMENTS — NOT FOR PRODUCT RELEASE"

def number(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value) if math.isfinite(value) else None
    return None

def resolution(values):
    """Maximum stored decimal precision across one characteristic.

    General format does not encode trailing zeros; infer the numeric grid
    from the existing numeric values, including scientific notation.
    """
    return max(0, max(-Decimal(str(x)).normalize().as_tuple().exponent
                      for x in values))

def stored_round(value, digits):
    """Quantize before validation, using Excel's numeric serialization."""
    return float(format(round(value, digits), ".16g"))

def precision_note(cells, digits):
    formats = Counter(cell.number_format for cell in cells)
    return (f"{digits} stored decimal places (maximum); original Excel number "
            f"format(s): " + ", ".join(f"{fmt} ({n} cells)" for fmt,n in formats.items()))

def args_for(description):
    p = argparse.ArgumentParser(description=description)
    p.add_argument("input", nargs="?", type=Path,
                   help="Original .xlsx report or root folder (default: current working directory)")
    p.add_argument("--list-only", action="store_true",
                   help="List matching original reports without opening or writing workbooks.")
    p.add_argument("--output-dir", type=Path, help="Output directory (default: source folder; preserve subfolders in batch mode)")
    p.add_argument("--seed", type=int, default=None,
                   help="Reproduce a synthetic run; default is a fresh random seed.")
    return p

def eligible_file(path):
    name = path.name.casefold()
    return (path.suffix.casefold() == ".xlsx"
            and not name.startswith("~$")
            and not any(x in name for x in ("synthetic_test_only", "synthetic test only", "synthetic-test-only"))
            and not path.is_symlink())


def matches_report(path):
    name = path.stem.casefold()
    return "cpk" in name


def discover_reports(root):
    """Scan only filenames; workbook layout is verified during processing."""
    if root.is_file():
        if not eligible_file(root):
            raise ValueError("Expected an original .xlsx report, not a temporary or synthetic copy.")
        return [root]
    if not root.is_dir():
        raise ValueError(f"Not a file or directory: {root}")
    found = []
    def scan_error(exc):
        print(f"WARNING: Could not scan {exc.filename}: {exc.strerror}", file=sys.stderr)
    for folder, dirs, names in os.walk(root, followlinks=False, onerror=scan_error):
        dirs.sort(key=str.casefold)
        for name in sorted(names, key=str.casefold):
            path = Path(folder) / name
            if eligible_file(path) and matches_report(path):
                found.append(path)
    return sorted(found, key=lambda p: (str(p.relative_to(root)).casefold(), str(p)))


def output_path(source, args, root):
    folder = source.parent
    if args.output_dir is not None:
        folder = args.output_dir.expanduser().resolve()
        if root.is_dir():
            folder = folder / source.parent.relative_to(root)
    folder.mkdir(parents=True, exist_ok=True)
    dest = folder / (source.stem + "_SYNTHETIC_TEST_ONLY.xlsx")
    while dest.exists():
        dest = folder / (source.stem + "_SYNTHETIC_TEST_ONLY_" + secrets.token_hex(5) + ".xlsx")
    return dest


def run_batch(args):
    try:
        root = (args.input or Path.cwd()).expanduser().resolve(strict=True)
        sources = discover_reports(root)
    except (OSError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    print(f"Scan root: {root}")
    print(f"Found {len(sources)} matching Cpk .xlsx report(s).")
    for i, source in enumerate(sources, 1):
        label = source.relative_to(root) if root.is_dir() else source.name
        print(f"  [{i}/{len(sources)}] {label}")
    if args.list_only or not sources:
        return 0
    print("SYNTHETIC TEST ONLY. Original reports will not be modified.")
    counts = Counter()
    failures = []
    for i, source in enumerate(sources, 1):
        print(f"\n=== Report {i}/{len(sources)}: {source} ===")
        try:
            if root.is_dir():
                while True:
                    choice = input("Process this report? [Enter/skip/quit]: ").strip().casefold()
                    if choice in ("", "y", "yes", "skip", "quit", "q"):
                        break
                    print("Press Enter, or type skip or quit.")
                if choice in ("quit", "q"):
                    counts["not processed"] += len(sources) - i + 1
                    break
                if choice == "skip":
                    counts["skipped"] += 1
                    continue
            dest = output_path(source, args, root)
            process_report(args, source, dest)
            counts["completed"] += 1
        except (KeyboardInterrupt, EOFError):
            print("\nBatch stopped by user. Previously saved copies are unchanged.")
            counts["not processed"] += len(sources) - i + 1
            break
        except (Exception, SystemExit) as exc:
            counts["failed"] += 1
            failures.append((source, str(exc)))
            print(f"ERROR: {source}: {exc}", file=sys.stderr)
            print("Continuing to the next report.")
    print("\nBatch summary:", dict(counts))
    for source, reason in failures:
        print(f"  Failed: {source} — {reason}")
    return 1 if failures else 0


def ask_target(label, default, low, high, warning):
    while True:
        raw = input(f"{label} [{default:g}] or skip: ").strip().lower()
        if raw == "skip":
            return None
        try:
            target = default if not raw else float(raw.rstrip("%").replace(",", "."))
        except ValueError:
            print("Enter a numeric target or skip.")
            continue
        if not math.isfinite(target) or not low < target < high:
            print(f"Enter a value between {low:g} and {high:g} (exclusive).")
            continue
        text = warning(target)
        if text:
            print("WARNING:", text)
            if input("Use this target for simulation anyway? [y/N]: ").strip().lower() not in ("y","yes"):
                continue
        return target


# Write an OOXML package copy, rather than round-tripping the report through
# openpyxl's writer. Original styles, drawing/image parts, print settings,
# shared strings, conditional formatting and original notes remain intact.
import posixpath
import zipfile
from lxml import etree as ET

_X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_P = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_V = "urn:schemas-microsoft-com:vml"
_O = "urn:schemas-microsoft-com:office:office"
_E = "urn:schemas-microsoft-com:office:excel"

def q(ns, name):
    return "{%s}%s" % (ns, name)

def xml_bytes(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)

def child(parent, ns, name, attrs=None, **kw):
    return ET.SubElement(parent, q(ns,name), attrib=attrs or {}, **kw)

def rel_path(part):
    d,b=posixpath.split(part)
    return posixpath.join(d,"_rels",b+".rels")

def resolve_part(part, target):
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(
        posixpath.join(posixpath.dirname(part),target))

def add_rel(rels, typ, source, target):
    ids={r.get("Id") for r in rels}
    i=1
    while f"rId{i}" in ids:
        i+=1
    rid=f"rId{i}"
    child(rels,_P,"Relationship",{"Id":rid,"Type":_R+"/"+typ,
        "Target":posixpath.relpath(target,posixpath.dirname(source))})
    return rid

def add_override(ct,part,content):
    if not any(n.get("PartName")=="/"+part for n in ct):
        child(ct,_CT,"Override",{"PartName":"/"+part,"ContentType":content})

def audit_xml(records, headers, seed, lineage, source_digest):
    sheet=ET.Element(q(_X,"worksheet"),nsmap={None:_X})
    rows=[[BANNER],
          ["Generated inputs are simulations, not measured evidence. Original workbook is unchanged.",
           f"Random seed: {seed} | Source SHA-256: {source_digest}"],
          ["Open in Excel for formula recalculation. CLI results are limited to audited metrics; not an approval. Original / simulated cell values are recorded below."],
          headers,*records]
    summary_end=len(rows)
    rows += [[], ["CELL-LEVEL TRACEABILITY — SYNTHETIC TEST ONLY"],
             ["Worksheet", "Cell", "Original value", "Synthetic value", "Note"], *lineage]
    child(sheet,_X,"dimension",{"ref":f"A1:{get_column_letter(len(headers))}{len(rows)}"})
    views=child(sheet,_X,"sheetViews")
    view=child(views,_X,"sheetView",{"workbookViewId":"0","tabSelected":"1"})
    child(view,_X,"pane",{"xSplit":"2","ySplit":"4","topLeftCell":"C5","activePane":"bottomRight","state":"frozen"})
    child(view,_X,"selection",{"pane":"bottomRight","activeCell":"C5","sqref":"C5"})
    child(sheet,_X,"sheetFormatPr",{"defaultRowHeight":"15"})
    cols=child(sheet,_X,"cols")
    for i,h in enumerate(headers,1):
        child(cols,_X,"col",{"min":str(i),"max":str(i),"width":str(40 if i==1 else min(60,max(17,len(h)+3))),"customWidth":"1"})
    data=child(sheet,_X,"sheetData")
    for i,rec in enumerate(rows,1):
        row=child(data,_X,"row",{"r":str(i)})
        for j,val in enumerate(rec,1):
            if val is None: continue
            c=child(row,_X,"c",{"r":f"{get_column_letter(j)}{i}"})
            if isinstance(val,(float,int)) and math.isfinite(val):
                child(c,_X,"v").text=str(val)
            else:
                c.set("t","inlineStr")
                t=child(child(c,_X,"is"),_X,"t")
                t.set("{http://www.w3.org/XML/1998/namespace}space","preserve")
                t.text=str(val)
    child(sheet,_X,"autoFilter",{"ref":f"A4:{get_column_letter(len(headers))}{summary_end}"})
    merges=child(sheet,_X,"mergeCells",{"count":"1"})
    child(merges,_X,"mergeCell",{"ref":f"A1:{get_column_letter(len(headers))}1"})
    child(sheet,_X,"pageMargins",{"left":"0.3","right":"0.3","top":"0.4","bottom":"0.4","header":"0.2","footer":"0.2"})
    child(sheet,_X,"pageSetup",{"paperSize":"9","orientation":"landscape"})
    synthetic_print_footer(sheet)
    return xml_bytes(sheet)

def note_parts(z, parts, ct, sheet, sheetpart, notes):
    """Add hidden synthetic cell notes without replacing existing note drawings."""
    if not notes:
        return
    rp=rel_path(sheetpart)
    rels=ET.fromstring(z.read(rp)) if rp in z.namelist() else ET.Element(q(_P,"Relationships"),nsmap={None:_P})
    existing={r.get("Type").rsplit("/",1)[-1]:r for r in rels}
    def unique(base,ext):
        i=1
        while f"{base}{i}{ext}" in z.namelist() or f"{base}{i}{ext}" in parts:
            i+=1
        return f"{base}{i}{ext}"
    if "comments" in existing:
        cp=resolve_part(sheetpart,existing["comments"].get("Target"))
        comments=ET.fromstring(z.read(cp))
    else:
        cp=unique("xl/comments/synthetic",".xml")
        comments=ET.Element(q(_X,"comments"),nsmap={None:_X})
        child(comments,_X,"authors")
        child(comments,_X,"commentList")
        add_rel(rels,"comments",sheetpart,cp)
        add_override(ct,cp,"application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml")
    authors=comments.find(q(_X,"authors"))
    author_ids=[a.text for a in authors]
    if "Simulation CLI" not in author_ids:
        child(authors,_X,"author").text="Simulation CLI"
        author_ids.append("Simulation CLI")
    aid=author_ids.index("Simulation CLI")
    cl=comments.find(q(_X,"commentList"))
    existing_notes={n.get("ref"):n for n in cl}
    legacy=sheet.find(q(_X,"legacyDrawing"))
    if legacy is not None:
        rid=legacy.get(q(_R,"id"))
        rel=next((r for r in rels if r.get("Id")==rid),None)
        if rel is None: raise ValueError("Missing original VML drawing relationship.")
        vp=resolve_part(sheetpart,rel.get("Target"))
        vml=ET.fromstring(z.read(vp))
    else:
        vp=unique("xl/drawings/syntheticNotes",".vml")
        vml=ET.Element("xml",nsmap={"v":_V,"o":_O,"x":_E})
        layout=child(vml,_O,"shapelayout",{q(_V,"ext"):"edit"})
        child(layout,_O,"idmap",{q(_V,"ext"):"edit","data":"1"})
        rid=add_rel(rels,"vmlDrawing",sheetpart,vp)
        legacy=ET.Element(q(_X,"legacyDrawing"),{q(_R,"id"):rid})
        # Insert before optional trailing elements in worksheet schema order.
        trailing={"legacyDrawingHF","picture","oleObjects","controls","webPublishItems","tableParts","extLst"}
        idx=next((i for i,e in enumerate(sheet) if ET.QName(e).localname in trailing),len(sheet))
        sheet.insert(idx,legacy)
        if not any(e.get("Extension")=="vml" for e in ct):
            ct.insert(0,ET.Element(q(_CT,"Default"),{"Extension":"vml","ContentType":"application/vnd.openxmlformats-officedocument.vmlDrawing"}))
    if not any(e.get("id")=="_x0000_t202" for e in vml.iter(q(_V,"shapetype"))):
        typ=child(vml,_V,"shapetype",{"id":"_x0000_t202","coordsize":"21600,21600",q(_O,"spt"):"202","path":"m,l,21600r21600,l21600,xe"})
        child(typ,_V,"stroke",{"joinstyle":"miter"})
        child(typ,_V,"path",{"gradientshapeok":"t",q(_O,"connecttype"):"rect"})
    used=[int(e.get("id").split("s")[-1]) for e in vml.iter(q(_V,"shape"))
          if e.get("id","").startswith("_x0000_s") and e.get("id").split("s")[-1].isdigit()]
    sid=max([1024,*used])+1
    from openpyxl.utils.cell import coordinate_to_tuple
    for ref, message in notes.items():
        note=existing_notes.get(ref)
        if note is not None:
            text=note.find(q(_X,"text"))
            # Rich-text notes preserve their original runs and author.
            plain=text.find(q(_X,"t"))
            if plain is not None:
                plain.text=(plain.text or "")+"\n\n"+message
                plain.set("{http://www.w3.org/XML/1998/namespace}space","preserve")
            else:
                t=child(child(text,_X,"r"),_X,"t")
                t.text="\n\n"+message
                t.set("{http://www.w3.org/XML/1998/namespace}space","preserve")
            continue
        note=child(cl,_X,"comment",{"ref":ref,"authorId":str(aid),"shapeId":"0"})
        child(child(note,_X,"text"),_X,"t").text=message
        row,col=coordinate_to_tuple(ref)
        shape=child(vml,_V,"shape",{"id":f"_x0000_s{sid}","type":"#_x0000_t202",
              "style":"position:absolute;margin-left:80pt;margin-top:5pt;width:240pt;height:75pt;z-index:1;visibility:hidden",
              "fillcolor":"#ffffe1",q(_O,"insetmode"):"auto"})
        sid+=1
        child(shape,_V,"fill",{"color2":"#ffffe1"})
        child(shape,_V,"shadow",{"color":"black","obscured":"t"})
        child(shape,_V,"path",{q(_O,"connecttype"):"none"})
        box=child(shape,_V,"textbox",{"style":"mso-direction-alt:auto"})
        ET.SubElement(box,"div",{"style":"text-align:left"})
        cd=child(shape,_E,"ClientData",{"ObjectType":"Note"})
        child(cd,_E,"MoveWithCells")
        child(cd,_E,"SizeWithCells")
        child(cd,_E,"AutoFill").text="False"
        child(cd,_E,"Row").text=str(row-1)
        child(cd,_E,"Column").text=str(col-1)
    # Excel's VML drawing ID map uses one 1024-ID block per shape-ID group.
    # Preserve the existing map and add any blocks needed by new notes.
    idmap=next(vml.iter(q(_O,"idmap")),None)
    if idmap is not None:
        old_blocks=[x.strip() for x in idmap.get("data","").split(",") if x.strip()]
        required=sorted({int(e.get("id").split("s")[-1])//1024
                         for e in vml.iter(q(_V,"shape"))
                         if e.get("id","").startswith("_x0000_s")
                         and e.get("id").split("s")[-1].isdigit()})
        for block in required:
            if str(block) not in old_blocks:
                old_blocks.append(str(block))
        idmap.set("data",",".join(old_blocks))
    parts[cp]=xml_bytes(comments)
    parts[vp]=ET.tostring(vml,encoding="UTF-8")
    parts[rp]=xml_bytes(rels)

def synthetic_print_footer(sheet):
    """Keep page geometry and existing page numbering; mark every printed page."""
    hf=sheet.find(q(_X,"headerFooter"))
    if hf is None:
        hf=ET.Element(q(_X,"headerFooter"))
        trailing={"rowBreaks","colBreaks","customProperties","cellWatches","ignoredErrors","smartTags","drawing","legacyDrawing","legacyDrawingHF","picture","oleObjects","controls","webPublishItems","tableParts","extLst"}
        pos=next((i for i,e in enumerate(sheet) if ET.QName(e).localname in trailing),len(sheet))
        sheet.insert(pos,hf)
    for tag in ("oddFooter","evenFooter","firstFooter"):
        footer=hf.find(q(_X,tag))
        if tag=="evenFooter" and hf.get("differentOddEven") not in ("1","true") and footer is None:
            continue
        if tag=="firstFooter" and hf.get("differentFirst") not in ("1","true") and footer is None:
            continue
        if footer is None:
            footer=ET.Element(q(_X,tag))
            order=["oddHeader","oddFooter","evenHeader","evenFooter","firstHeader","firstFooter"]
            pos=next((i for i,e in enumerate(hf) if ET.QName(e).localname in order and order.index(ET.QName(e).localname)>order.index(tag)),len(hf))
            hf.insert(pos,footer)
        old=footer.text or ""
        # Put a short warning in the center section, preserving existing sections.
        warning='&8&K9C0006SYNTHETIC TEST ONLY / SZINTETIKUS TESZT'
        import re
        center=re.search(r"(?<!&)&C",old)
        if center:
            end=re.search(r"(?<!&)&[LR]",old[center.end():])
            i=center.end()+end.start() if end else len(old)
            footer.text=old[:i]+"  |  "+warning+old[i:]
        else:
            footer.text=old+"&C"+warning


def clear_reference_caches(original, parts):
    ns="http://schemas.openxmlformats.org/drawingml/2006/chart"
    for name in original.namelist():
        if not (name.startswith("xl/charts/") and name.endswith(".xml")):
            continue
        tree=ET.fromstring(original.read(name)); changed=False
        for tag,cache in (("numRef","numCache"),("strRef","strCache"),("multiLvlStrRef","multiLvlStrCache")):
            for ref in tree.iter(q(ns,tag)):
                c=ref.find(q(ns,cache))
                if ref.find(q(ns,"f")) is not None and c is not None:
                    ref.remove(c); changed=True
        if changed: parts[name]=xml_bytes(tree)


def marked_copy(wb, measurement_sheet, records, headers, dest, seed, source):
    title="SYNTHETIC TEST AUDIT"
    if title in wb.sheetnames:
        raise ValueError("Input already appears to be a synthetic test workbook.")
    updates=getattr(measurement_sheet,"_synthetic_updates",{})
    notes=getattr(measurement_sheet,"_synthetic_notes",{})
    lineage=[]
    source_digest=hashlib.sha256(source.read_bytes()).hexdigest()
    if source_digest != getattr(wb, "_audit_source_digest", source_digest):
        raise RuntimeError("Source workbook changed while being audited; no copy generated.")
    with zipfile.ZipFile(source) as original:
        names=set(original.namelist())
        if any(n.startswith("_xmlsignatures/") for n in names):
            raise ValueError("Digitally signed workbooks are not supported; signature would be invalidated.")
        wpart="xl/workbook.xml"
        wrp=rel_path(wpart)
        book=ET.fromstring(original.read(wpart))
        rels=ET.fromstring(original.read(wrp))
        ct=ET.fromstring(original.read("[Content_Types].xml"))
        sheets=book.find(q(_X,"sheets"))
        relmap={r.get("Id"):r.get("Target") for r in rels}
        parts={}
        # Keep every original sheet part, changing only numeric values, formula
        # caches (when inputs changed), synthetic notes and selected-tab state.
        for sh in sheets:
            part=resolve_part(wpart,relmap[sh.get(q(_R,"id"))])
            if part not in names or not part.startswith("xl/worksheets/"):
                continue
            sheet=ET.fromstring(original.read(part))
            changed=True
            synthetic_print_footer(sheet)
            for view in sheet.findall(f"{q(_X,'sheetViews')}/{q(_X,'sheetView')}"):
                if view.get("tabSelected")=="1":
                    view.set("tabSelected","0"); changed=True
            if sh.get("name")==measurement_sheet.title and updates:
                cells={c.get("r"):c for c in sheet.iter(q(_X,"c"))}
                for ref,value in updates.items():
                    c=cells.get(ref)
                    if c is None or c.find(q(_X,"f")) is not None or c.get("t","n")!="n":
                        raise ValueError(f"Refusing to overwrite non-numeric or formula cell {ref}")
                    v=c.find(q(_X,"v"))
                    if v is None:
                        raise ValueError(f"Missing original numeric value in {ref}")
                    lineage.append([measurement_sheet.title,ref,float(v.text),value,notes.get(ref, "")])
                    v.text=format(value,".16g")
                note_parts(original,parts,ct,sheet,part,notes)
                changed=True
            if updates:
                # Do not expose stale cached statistics before Excel recalculates.
                for c in sheet.iter(q(_X,"c")):
                    if c.find(q(_X,"f")) is not None:
                        v=c.find(q(_X,"v"))
                        if v is not None:
                            c.remove(v); changed=True
            if changed:
                parts[part]=xml_bytes(sheet)
        if updates:
            clear_reference_caches(original,parts)
        idx=1
        while f"xl/worksheets/syntheticAudit{idx}.xml" in names:
            idx+=1
        auditpart=f"xl/worksheets/syntheticAudit{idx}.xml"
        rid=add_rel(rels,"worksheet",wpart,auditpart)
        sheetid=max(int(sh.get("sheetId")) for sh in sheets)+1
        child(sheets,_X,"sheet",{"name":title,"sheetId":str(sheetid),q(_R,"id"):rid})
        views=book.find(q(_X,"bookViews"))
        if views is None:
            views=ET.Element(q(_X,"bookViews"))
            book.insert(book.index(sheets),views)
        if not views.findall(q(_X,"workbookView")):
            child(views,_X,"workbookView")
        for v in views.findall(q(_X,"workbookView")):
            v.set("activeTab",str(len(sheets)-1))
        calc=book.find(q(_X,"calcPr"))
        if calc is None:
            calc=ET.Element(q(_X,"calcPr"))
            # calcPr follows definedNames / externalReferences in workbook schema.
            trailing={"oleSize","customWorkbookViews","pivotCaches","smartTagPr","smartTagTypes","webPublishing","fileRecoveryPr","webPublishObjects","extLst"}
            pos=next((i for i,e in enumerate(book) if ET.QName(e).localname in trailing),len(book))
            book.insert(pos,calc)
        calc.set("calcMode","auto");calc.set("fullCalcOnLoad","1");calc.set("forceFullCalc","1")
        add_override(ct,auditpart,"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
        parts[auditpart]=audit_xml(records,headers,seed,lineage,source_digest)
        parts[wpart]=xml_bytes(book)
        parts[wrp]=xml_bytes(rels)
        parts["[Content_Types].xml"]=xml_bytes(ct)
        # Keep metadata visibly synthetic, without rewriting report styles.
        if "docProps/core.xml" in names:
            core=ET.fromstring(original.read("docProps/core.xml"))
            dc="http://purl.org/dc/elements/1.1/"
            for tag,text in (("title","SYNTHETIC TEST COPY - NOT ACTUAL MEASUREMENTS"),("description",BANNER+f". Simulation seed: {seed}")):
                e=core.find(q(dc,tag))
                if e is None: e=child(core,dc,tag)
                e.text=text
            parts["docProps/core.xml"]=xml_bytes(core)
        # Exclusive creation; never overwrite the original or another simulation.
        with dest.open("xb") as f:
            try:
                with zipfile.ZipFile(f,"w",compression=zipfile.ZIP_DEFLATED) as out:
                    for info in original.infolist():
                        out.writestr(info,parts.pop(info.filename) if info.filename in parts else original.read(info.filename))
                    for name,data in parts.items():
                        out.writestr(name,data)
            except Exception:
                f.close()
                dest.unlink(missing_ok=True)
                raise

def mark(cell, value, note):
    ws=cell.parent
    if not hasattr(ws,"_synthetic_updates"):
        ws._synthetic_updates={}
        ws._synthetic_notes={}
    ws._synthetic_updates[cell.coordinate]=value
    ws._synthetic_notes[cell.coordinate]="SYNTHETIC TEST ONLY. "+note
    cell.value=value

def mark_name(cell):
    cell.parent._synthetic_notes[cell.coordinate]="SYNTHETIC TEST ONLY. This characteristic contains generated test measurements, not actual readings."


def done(records, dest, status_idx):
    print("\nResult:", dict(Counter(r[status_idx] for r in records)))
    print("Synthetic copy:", dest)
    print("Original report unchanged. Open the copy in Excel to recalculate formulas.")

import re
from openpyxl.utils import column_index_from_string

def capability(values, lo, hi):
    if len(values)<2 or (lo is None and hi is None) or (lo is not None and hi is not None and hi<=lo):
        return None
    sd=st.stdev(values)
    if sd<=0:
        return None
    mean=st.mean(values)
    limits=[]
    if lo is not None:
        limits.append((mean-lo)/(3*sd))
    if hi is not None:
        limits.append((hi-mean)/(3*sd))
    return max(0.0,min(limits))

def sample(values, lo, hi, digits, target, rng):
    n=len(values)
    if n<2 or (lo is None and hi is None) or (lo is not None and hi is not None and hi<=lo):
        return None
    # Randomly select an internal goal within the preferred passing band.
    # This avoids pinning every synthetic statistic to the same value.
    band = 0.03
    aim = target + rng.uniform(0.002, 0.027)
    if lo is not None and hi is not None:
        mid=(lo+hi)/2
        half=(hi-lo)/2
        center=mid+rng.uniform(-0.15,0.15)*half
        margin=min(center-lo,hi-center)
    else:
        bound=lo if lo is not None else hi
        margin=max(abs(st.mean(values)-bound),st.stdev(values),10.0**(-digits)*10)
        margin*=rng.uniform(0.85,1.15)
        center=bound+margin if lo is not None else bound-margin
    scale=margin/(3*aim)
    best=None
    def consider(v):
        nonlocal best
        if resolution(v)>digits:
            return
        if (lo is not None and min(v)<lo) or (hi is not None and max(v)>hi):
            return
        c=capability(v,lo,hi)
        if c is not None and c>=target:
            # Prefer the requested band; otherwise keep the closest passing result.
            key=lambda score:(score>target+band,abs(score-aim))
            if best is None or key(c)<key(best[0]):
                best=(c,v)
    for attempt in range(160):
        z=[rng.gauss(0,1) for _ in range(n)]
        zm,zs=st.mean(z),st.stdev(z)
        if not zs:
            continue
        for factor in (1.0,0.999,1.001,0.995,1.005,0.99,1.01,0.98,0.95,0.90,0.8,0.65,0.5,0.3,0.1):
            v=[stored_round(center+(x-zm)/zs*scale*factor,digits) for x in z]
            consider(v)
            if best and best[0]<=target+band and abs(best[0]-aim)<=0.0015:
                return best
        # Coarse quantization may prevent a closer match; use a valid in-band result.
        if attempt>=15 and best and best[0]<=target+band:
            return best
    # Coarse resolution fallback: two adjacent quantization levels.
    step=10.0**(-digits)
    a=stored_round(center,digits)
    for b in (stored_round(a-step,digits),stored_round(a+step,digits)):
        for count in range(1,n):
            v=[a]*(n-count)+[b]*count
            rng.shuffle(v)
            consider(v)
    return best

def bounds_from_formula(formula,row):
    match=re.search(r"STDEV(?:\.S)?\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)",str(formula),re.I)
    if not match or int(match[2])!=row or int(match[4])!=row or match[1].upper()!="Q":
        raise ValueError(f"Unrecognized STDEV input range in G{row}: {formula}")
    return column_index_from_string(match[1]),column_index_from_string(match[3])

def main():
    parser=args_for(__doc__)
    parser.add_argument("--threshold",type=float,default=None,help="Override workbook Cpk target; otherwise use B8 or 1.67")
    parser.add_argument("--default-target",type=float,default=None)
    parser.add_argument("--sheet")
    args=parser.parse_args()
    if not all(x is None or (math.isfinite(x) and x>0) for x in (args.threshold,args.default_target)):
        parser.error("Threshold and default target must be positive finite values.")
    return run_batch(args)


def process_report(args, source, dest):
    seed=args.seed if args.seed is not None else secrets.randbits(64)
    rng=random.Random(seed)
    print(f"Synthetic simulation seed: {seed}")
    source_digest=hashlib.sha256(source.read_bytes()).hexdigest()
    wb=load_workbook(source)
    wb._audit_source_digest=source_digest
    if "SYNTHETIC TEST AUDIT" in wb.sheetnames:
        wb.close()
        raise ValueError("Input is already a synthetic test workbook.")
    raw=load_workbook(source,read_only=True,data_only=True)
    candidates=[s for s in wb if "CpkSource" in s.tables and s.tables["CpkSource"].ref=="M1:N2" and [s.cell(4,c).value for c in (13,14,15)] in (["Parameter","LSL","USL"],["Jellemző","LSL","USL"])]
    if args.sheet:
        candidates=[s for s in candidates if s.title==args.sheet]
    if len(candidates)!=1:
        raise SystemExit("Could not uniquely identify Cpk worksheet. Use --sheet.")
    ws=candidates[0]
    graph=wb["Characteristic chart"] if "Characteristic chart" in wb.sheetnames else None
    configurable=graph is not None and graph["D8"].data_type=="f" and graph["B8"].value is not None
    workbook_target=number(graph["B8"].value) if configurable else 1.67
    if workbook_target is None or workbook_target<=0:
        raise ValueError("Invalid workbook target at Characteristic chart!B8")
    threshold=args.threshold if args.threshold is not None else workbook_target
    default_target=args.default_target if args.default_target is not None else threshold+0.02
    records=[]; jobs=[]
    print(f"\n{source.name} | Cpk non-conformity: < {threshold:g}")
    print("SYNTHETIC TEST ONLY. Targets are minimum Cpk values; skip preserves original data.")
    for row,cells in enumerate(raw[ws.title].iter_rows(min_row=5,max_col=max(15,raw[ws.title].max_column or ws.max_column),values_only=True),5):
        name=cells[12]
        if name is None or str(name).strip()=="":
            continue
        lo,hi=number(cells[13]),number(cells[14])
        try:
            start,end=bounds_from_formula(ws.cell(row,7).value,row)
        except ValueError as exc:
            records.append([str(name),row,"",None,None,None,"NOT_EVALUABLE",str(exc)])
            continue
        indices=[c for c in range(start,min(end,len(cells))+1) if number(cells[c-1]) is not None]
        vals=[number(cells[c-1]) for c in indices]
        if (end>ws.max_column or len(indices)!=end-start+1 or
                ws.cell(row,2).data_type!="f" or
                any(ws.cell(row,c).data_type=="f" for c in indices)):
            records.append([str(name),row,f"{get_column_letter(start)}{row}:{get_column_letter(end)}{row}",None,None,None,"NOT_EVALUABLE","Incomplete, nonnumeric, formula input or capability suppressed by builder."])
            continue
        original=capability(vals,lo,hi)
        span=f"{get_column_letter(start)}{row}:{get_column_letter(end)}{row}"
        rec=[str(name),row,span,original,None,None,
             "NOT_EVALUABLE" if original is None else "PASS" if original>=threshold else "PENDING",f"Audit threshold={threshold:g}; workbook target={workbook_target:g}"]
        records.append(rec)
        if rec[6]=="PENDING":
            jobs.append((rec,indices,vals,lo,hi))
    raw.close()
    print(f"Found {len(jobs)} deviating characteristics of {len(records)}.")
    for i,(rec,indices,vals,lo,hi) in enumerate(jobs,1):
        name,row,span,original=rec[:4]
        digits=resolution(vals)
        print(f"\n[{i}/{len(jobs)}] {name} | row {row} | {span} | Cpk={original:.6g} | n={len(vals)} | decimals={digits}")
        while True:
            target=ask_target("Minimum Cpk target",default_target,0,float("inf"),
                              lambda x: "Cpk target is below 1.33." if x<1.33 else
                              f"Target is below the audit limit {threshold:g}." if x<threshold else "")
            if target is None:
                rec[6]="SKIPPED"
                break
            result=sample(vals,lo,hi,digits,target,rng)
            if result is None:
                print("No validated sample at this precision. Choose another target or skip.")
                continue
            achieved,generated=result
            # Preserve the numeric slots, including any gaps; do not write outside
            # the report's actual STDEV range.
            for c,value in zip(indices,generated):
                mark(ws.cell(row,c),value,f"Target Cpk >= {target:g}; original numeric slot.")
            mark_name(ws.cell(row,13))
            rec[4:]=[target,achieved,"SYNTHETIC_VALIDATED",precision_note([ws.cell(row,c) for c in indices],digits)+f"; minimum target met; audit threshold={threshold:g}; workbook target={workbook_target:g}"]
            if achieved>target+0.03:
                print("Note: rounded sample exceeds the preferred target band; minimum still met.")
            print(f"Validated synthetic Cpk: {achieved:.6g} | target margin: +{achieved-target:.6g}")
            break
    if not records:
        raise SystemExit("No characteristics found.")
    marked_copy(wb,ws,records,["Characteristic","Row","Formula range","Original Cpk","Target minimum","Synthetic Cpk","Status","Notes"],dest,seed,source)
    wb.close()
    done(records,dest,6)

if __name__=="__main__":
    sys.exit(main())
