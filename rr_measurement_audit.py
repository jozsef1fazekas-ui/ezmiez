#!/usr/bin/env python3
"""Interactive R&R audit and explicitly synthetic report-copy testing.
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
    return any(token in name for token in ("randr", "rr", "r&r"))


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
    print(f"Found {len(sources)} matching R&R .xlsx report(s).")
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

def ask_ndc(default=5):
    """Minimum acceptable simulated NDC, including zero; skip the characteristic."""
    while True:
        raw = input(f"Minimum NDC target [{default}] or skip: ").strip().casefold()
        if raw == "skip":
            return None
        try:
            target = default if not raw else int(raw)
        except ValueError:
            print("Enter a non-negative whole number (0, 1, 2, ...) or skip.")
            continue
        if target < 0:
            print("NDC cannot be negative.")
            continue
        if target < 5:
            print("WARNING: NDC target is below 5 (synthetic testing only).")
        if target == 0:
            print("NDC = 0 means no minimum NDC requirement; NDC must still be calculable.")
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

METRICS = ("grr_study_pct","grr_tolerance_pct","legacy_rr_pct")

def calculate(v,lo,hi,k):
    if len(v)!=90 or any(x is None for x in v):
        return None
    groups=[[v[o*30+t*10+p] for t in range(3)] for o in range(3) for p in range(10)]
    ranges=[max(g)-min(g) for g in groups]
    means=[sum(g)/3 for g in groups]
    op=[sum(means[o*10:o*10+10])/10 for o in range(3)]
    parts=[sum(means[o*10+p] for o in range(3))/3 for p in range(10)]
    rbar=sum(ranges)/30
    xd=max(op)-min(op)
    rp=max(parts)-min(parts)
    ev=rbar*k[233]
    av=math.sqrt(max(0,(xd*k[234])**2-ev**2/(k[243]*k[244])))
    grr=math.hypot(ev,av)
    pv=rp*k[235]
    tv=math.hypot(grr,pv)
    width=k.get("width_override") or (hi-lo if lo is not None and hi is not None and hi>lo else None)
    # CAPA QS9000 I7 = E8/I12; I12 is legacy tolerance width, not TV.
    # Direct Excel links treat a missing limit as zero in the legacy sheets.
    legacy_width=(hi if hi is not None else 0)-(lo if lo is not None else 0)
    legacy_ev=rbar*3.05
    legacy_av=math.sqrt(max(0,(xd*2.7)**2-legacy_ev**2/30))
    legacy_grr=math.hypot(legacy_ev,legacy_av)
    legacy_tv=math.hypot(legacy_grr,rp*1.62)
    ucl=k[284]*rbar if k.get("method")=="ABERLINK" else rbar+3*k[241]*ev
    emp_diagnostics={}
    if k.get("emp"):
        mean=st.mean(v)
        retest=rbar/k[240]
        vret=retest**2
        observed=(k["independent_sd"]**2 if k.get("independent_sd") else st.variance(parts)+8/9*vret)
        h=k[282]; half_mean=h*retest/math.sqrt(30)
        half_range=h*k[241]*retest/math.sqrt(10)
        op_ranges=[st.mean(ranges[o*10:o*10+10]) for o in range(3)]
        xhalf=k[283]*rbar if k["method"]=="ABERLINK" else 3*ev/math.sqrt(3)
        frac=sum(x>mean+xhalf or x<mean-xhalf for x in means)/30
        emp_diagnostics=dict(retest=retest,DR=math.sqrt(max(0,2*observed/vret-1)) if vret>0 else None,
            SICC=1-vret/observed if observed>0 else None,
            bias_signals=sum(x>mean+half_mean or x<mean-half_mean for x in op),
            range_signals=sum(x>rbar+half_range or x<max(0,rbar-half_range) for x in op_ranges),
            fraction_means_outside=frac,discriminates=frac>=k[285],
            variance_source="independent SD" if k.get("independent_sd") else "study parts",
            decision_increment=max(k["resolution"],k[323]*retest) if k.get("resolution") else None)
    return dict(grr_study_pct=100*grr/tv if tv else None,
                grr_tolerance_pct=100*k[239]*grr/width if width else None,
                legacy_rr_pct=100*legacy_grr/legacy_width if legacy_width>0 else None,
                legacy_study_pct=100*legacy_grr/legacy_tv if legacy_tv else None,
                emp_diagnostics=emp_diagnostics,
                ndc=max(1,math.floor(k.get(286,1.41)*pv/grr)) if grr>0 and k.get("emp") else math.floor(1.41*pv/grr) if grr>0 else None,
                ranges_above_ucl=sum(r>ucl for r in ranges),
                out_of_spec_count=sum((lo is not None and x<lo) or
                                      (hi is not None and x>hi) for x in v))

def failure_reasons(m,pct,min_ndc,two_sided):
    if m is None:
        return ["Incomplete study"]
    reasons=[]
    for key in METRICS:
        if key in ("grr_tolerance_pct", "legacy_rr_pct") and m[key] is None:
            continue
        value=m[key]
        if value is None:
            reasons.append(key+" undefined")
        elif value>=pct:
            reasons.append(f"{key} >= {pct:g}%")
    if m["ndc"] is None:
        reasons.append("NDC undefined")
    elif m["ndc"]<min_ndc:
        reasons.append(f"NDC < {min_ndc}")
    if m["out_of_spec_count"]:
        reasons.append("Measurements outside specification")
    if m["ranges_above_ucl"]:
        reasons.append("Repeatability ranges above UCL")
    return reasons

def worst(m):
    return max((m[key] for key in METRICS if m[key] is not None),default=float("inf"))

def sample(original,lo,hi,digits,k,target,min_ndc,rng):
    two_sided=lo is not None and hi is not None and hi>lo
    if lo is not None and hi is not None and not two_sided:
        return None
    if two_sided:
        width=hi-lo
        mid=(hi+lo)/2
    else:
        mid=st.mean(original)
        width=max(6*st.stdev(original),10.0**(-digits)*40)
        # One-sided characteristics have no tolerance width. This is only
        # a simulation spread scale, not a fabricated specification limit.
        if lo is not None:
            width=max(width,2*abs(mid-lo))
            mid=max(mid,lo+width/2)
        if hi is not None:
            width=max(width,2*abs(mid-hi))
            mid=min(mid,hi-width/2)
    band=0.10
    aim=target-rng.uniform(0.01,0.09)*min(1.0,target/0.1)
    best=None
    for attempt in range(50):
        # Shared latent part values, operator offsets, and three repeat
        # readings per operator/part. Normalize the part range; adjust noise.
        z=[rng.gauss(0,1) for _ in range(10)]
        center=(max(z)+min(z))/2
        span=max(z)-min(z)
        if not span:
            continue
        spread=width*rng.uniform(0.25,0.65)
        parts=[mid+(x-center)/span*spread for x in z]
        op=[rng.uniform(-0.2,0.2) for _ in range(3)]
        noise=[0.0]*90
        for o in range(3):
            for p in range(10):
                a=rng.uniform(0.65,1.35)
                zt=[-a, rng.uniform(-0.25,0.25)*a, a]
                rng.shuffle(zt)
                for t in range(3):
                    noise[o*30+t*10+p]=zt[t]+op[o]
        lower,upper=0.0,spread*0.75
        for iteration in range(24):
            scale=(lower+upper)/2
            v=[stored_round(parts[i%10]+noise[i]*scale,digits) for i in range(90)]
            m=calculate(v,lo,hi,k)
            if m["ndc"] is None:
                lower=scale
                continue
            score=worst(m)
            valid=(resolution(v)<=digits and not failure_reasons(m,target,min_ndc,two_sided)
                   and not m["out_of_spec_count"])
            key=lambda s:(target-s>band,abs(s-aim))
            if valid and (best is None or key(score)<key(best[0])):
                best=(score,v,m)
                if target-score<=band and abs(score-aim)<=min(0.005,target*0.05):
                    return v,m
            # R&R increases with noise scale, except for rounding effects.
            if score>aim or m["ndc"]<min_ndc or m["out_of_spec_count"]:
                upper=scale
            elif m["ranges_above_ucl"]:
                # Discrete rounding may cause discontinuities; try new shape.
                lower=scale
            else:
                lower=scale
        if attempt>=9 and best and target-best[0]<=band:
            return best[1],best[2]
    return None if best is None else (best[1],best[2])

def main():
    parser=args_for(__doc__)
    parser.add_argument("--max-rr",type=float,default=10.0,help="Audit maximum R&R in percent")
    parser.add_argument("--default-target",type=float,default=9.5,help="Default synthetic maximum in percent")
    parser.add_argument("--min-ndc",type=int,default=5)
    args=parser.parse_args()
    if not (0<args.max_rr<100 and 0<args.default_target<100 and args.min_ndc>=1):
        parser.error("Require percentage values between 0 and 100 and positive minimum NDC.")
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
    ws=wb["FICHIER DE MESU"]
    characteristic_columns = [c.column for c in ws[1][5:]
                              if c.value is not None and str(c.value).strip()]
    if not characteristic_columns:
        raw.close(); wb.close()
        raise ValueError("No characteristics found in measurement sheet.")
    last_col = max(characteristic_columns)
    data=list(raw[ws.title].iter_rows(min_row=1,max_row=328,max_col=last_col,values_only=True))
    raw.close()
    if [data[r][4] for r in range(3)] not in (["Parameter","LSL","USL"],["Paraméter","LSL","USL"]):
        raise SystemExit("Unexpected measurement sheet layout.")
    k={r:number(data[r-1][3]) for r in (233,234,235,239,241,243,244,245)}
    if any(v is None or v<=0 for v in k.values()) or (k[243],k[244],k[245])!=(10,3,3):
        raise SystemExit("Unexpected MSA constants or study design.")
    emp=ws["F290"].data_type=="f"
    k["emp"]=emp
    if emp:
        k["method"]=ws["D281"].value
        for r in (240,282,283,284,285,286,323):
            k[r]=number(ws[f"D{r}"].value)
        if k["method"] not in ("ABERLINK","3 sigma") or any(k[r] is None or k[r]<=0 for r in (240,282,283,284,285,286,323)):
            raise ValueError("Invalid EMP settings")
    else:
        k["method"]="3 sigma"
    def diagnostic_text(m):
        return "; ".join(f"{key}={value:.8g}" if isinstance(value,(int,float)) and not isinstance(value,bool) else f"{key}={value}" for key,value in m.get("emp_diagnostics",{}).items()) if m is not None else ""
    records=[]; jobs=[]
    print(f"\n{source.name} | R&R limit < {args.max_rr:g}% | NDC >= {args.min_ndc}")
    print("SYNTHETIC TEST ONLY. Targets are maximum applicable R&R percentages and minimum NDC; skip preserves original data.")
    for col in characteristic_columns:
        index=col-1; letter=get_column_letter(col); name=data[0][index]
        if name is None or str(name).strip()=="":
            continue
        lo,hi=number(data[1][index]),number(data[2][index])
        two_sided=lo is not None and hi is not None and hi>lo
        vals=[number(data[r-1][index]) for r in range(5,95)]
        ck=dict(k)
        override=number(ws.cell(288,col).value) if emp else None
        ck["width_override"]=override if override is not None and override>0 else None
        for key,row in (("resolution",320),("independent_sd",324)):
            val=number(ws.cell(row,col).value) if emp else None
            ck[key]=val if val is not None and val>0 else None
        # Audit only literal numerical slots. Never overwrite source formulas.
        if any(ws.cell(r,col).data_type=="f" for r in range(5,95)):
            vals=[None]*90
        m=calculate(vals,lo,hi,ck)
        reasons=failure_reasons(m,args.max_rr,args.min_ndc,two_sided)
        notes="; ".join(reasons)
        if not two_sided and not ck["width_override"]:
            notes+=("; " if notes else "")+"Tolerance R&R N/A (no valid two-sided limits)"
        notes += ("; " if notes else "") + "Legacy QS9000 = 5.15σ / legacy width; modern width override=" + str(ck["width_override"]) + "; control limit method=" + ck["method"] + "; rows 95:104 retained (not simulated). EMP DR/SICC, operator signals and Cpk target are not acceptance criteria in this audit."
        if m is not None:
            notes += f"; derived legacy study %={m['legacy_study_pct']}; original ranges above UCL={m['ranges_above_ucl']}"
        evaluable=m is not None and (lo is None or hi is None or hi>lo)
        status="NOT_EVALUABLE" if not evaluable else "PENDING" if reasons else "PASS"
        rec=[str(name),letter,f"{letter}5:{letter}94",
             *(m[key] if m else None for key in METRICS),m["ndc"] if m else None,
             None,None,None,None,None,None,status,notes,diagnostic_text(m),None]
        records.append(rec)
        if status=="PENDING":
            jobs.append((rec,col,vals,lo,hi,m,ck))
    print(f"Found {len(jobs)} deviating characteristics of {len(records)}.")
    for i,(rec,col,vals,lo,hi,m,ck) in enumerate(jobs,1):
        digits=resolution(vals)
        fmt=lambda x:"N/A" if x is None else f"{x:.4g}%"
        print(f"\n[{i}/{len(jobs)}] {rec[0]} | {rec[2]} | study={fmt(m['grr_study_pct'])} | tolerance={fmt(m['grr_tolerance_pct'])} | QS9000={fmt(m['legacy_rr_pct'])} | NDC={m['ndc']} | decimals={digits}")
        print("Reasons:",rec[14])
        while True:
            target=ask_target("Maximum R&R target (%)",args.default_target,0,100,
                              lambda x:"R&R target is above 10%." if x>10 else
                              "10% is the review boundary; acceptance is below 10%." if x==10 else "")
            if target is None:
                rec[13]="SKIPPED"
                break
            min_ndc = args.min_ndc
            if m["ndc"] is None or m["ndc"] < 5 or m["ndc"] < args.min_ndc:
                min_ndc = ask_ndc(args.min_ndc)
                if min_ndc is None:
                    rec[13] = "SKIPPED"
                    break
            result=sample(vals,lo,hi,digits,ck,target,min_ndc,rng)
            if result is None:
                print("No validated sample for both targets at this precision. Choose other targets or skip.")
                continue
            generated,sm=result
            for row,value in enumerate(generated,5):
                mark(ws.cell(row,col),value,f"Target R&R < {target:g}%; minimum NDC {min_ndc}; synthetic study observation.")
            mark_name(ws.cell(1,col))
            rec[7:14]=[target,min_ndc,*(sm[key] for key in METRICS),sm["ndc"],"SYNTHETIC_VALIDATED"]
            rec[14] += ("; " if rec[14] else "") + precision_note([ws.cell(row,col) for row in range(5,95)],digits)+f"; synthetic legacy study %={sm['legacy_study_pct']}; synthetic ranges above UCL={sm['ranges_above_ucl']}"
            rec[16]=diagnostic_text(sm)
            if target-worst(sm)>0.10:
                print("Note: rounded sample is below the preferred target band; maximum and NDC still met.")
            print(f"Validated synthetic: study={fmt(sm['grr_study_pct'])}, tolerance={fmt(sm['grr_tolerance_pct'])}, QS9000={fmt(sm['legacy_rr_pct'])}, NDC={sm['ndc']} (minimum {min_ndc}) | target margin: {target-worst(sm):.4g} pp")
            break
    if not records:
        raise SystemExit("No characteristics found.")
    marked_copy(wb,ws,records,["Characteristic","Column","Formula range","Original study %","Original tolerance %","Original legacy tolerance %","Original NDC","Target max %","Target minimum NDC","Synthetic study %","Synthetic tolerance %","Synthetic legacy tolerance %","Synthetic NDC","Status","Notes","Original EMP diagnostics (not approval)","Synthetic EMP diagnostics (not approval)"],dest,seed,source)
    wb.close()
    done(records,dest,13)

if __name__=="__main__":
    sys.exit(main())
