"""只读 DOCX 体检。按主文档 XML 顺序、再按其他部件名称扫描，段号从 1 起，含表内段落。
不运行宏，不联网，不刷新域。提取原始图片，不执行 OCR。建议用 --json 查看需人工复核的项目。
"""
import argparse
import json
import posixpath as path
import re
from pathlib import Path
import sys
if __name__ == '__main__':
    sys.path.insert(0, str(Path(__file__).resolve().parent))
from urllib.parse import unquote
from zipfile import ZipFile

from lxml import etree as ET

MAIN = "word/document.xml"
LABEL = re.compile(r"(续\s*)?(图|表|Figure|Fig\.?|Table)\s*(\d+(?:[.．\-–—－]\d+)*)", re.I)
STYLE = re.compile("caption|题注|图题|表题|图名|表名|标题图|标题表", re.I)
BODY = re.compile(r"^(?:所|中|的|为|是|可|与|和|及|或|列|给出|显示|说明了|见|表示|反映|如|[、，。；,;]|shows?\b|is\b|and\b)", re.I)
FIELD = re.compile(r'^(\w+)\s*(?:"([^"]+)"|([^\s\\]+))?', re.I)


def tag(e):
    return ET.QName(e).localname if isinstance(e.tag, str) else ""


def attr(e, key):
    return next((v for k, v in e.attrib.items() if ET.QName(k).localname == key), "")


def xml(z, name):
    return ET.fromstring(z.read(name), ET.XMLParser(resolve_entities=False, no_network=True))


def rels(z, out):
    result = {}
    for rel in z.namelist():
        if not rel.endswith(".rels"):
            continue
        part = path.join(path.dirname(path.dirname(rel)), path.basename(rel)[:-5])
        for e in xml(z, rel):
            rid, url = e.get("Id"), e.get("Target", "")
            ext = e.get("TargetMode") == "External" or re.match(r"^(?:\w+:|//)", url)
            if ext:
                out["external"].append(dict(part=part, rid=rid, kind=e.get("Type","").split("/")[-1], target=url))
            target = None if ext else path.normpath(path.join(path.dirname(part), unquote(url))).lstrip("/")
            result[part, rid] = target
    return result


def inspect_story(z, part, out, links, media, styles):
    paras, stack, marks = [], [], {}
    loc = {"part":part, "p":0}
    root = xml(z, part)
    # Prefer the first modern choice over its legacy fallback. Keep alternate branches out of counts.
    for e in list(root.iter()):
        if tag(e) == "AlternateContent":
            choice = next((c for c in e if tag(c) == "Choice"), None)
            for c in list(e):
                if choice is not None and c is not choice:
                    e.remove(c)
        elif tag(e) in ("del", "moveFrom") and e.getparent() is not None:
            e.getparent().remove(e)
    par = None
    parents = []
    for event, e in ET.iterwalk(root, events=("start", "end")):
        k = tag(e)
        if k == "p" and "wordprocessingml" in e.tag:
            if event == "start":
                parents.append(par)
                loc = dict(part=part, p=len(paras)+1)
                par = dict(**loc, style="", text="", fields=[], yellow=[], element=e,
                           in_toc=any(re.match(r"^\s*TOC\b",f["code"],re.I) for f in stack))
                paras.append(par)
            else:
                par = parents.pop()
                if par:
                    loc = dict(part=part, p=par["p"])
        if k == "fldSimple" or (event=="start" and k=="fldChar"):
            state = ("begin" if event=="start" else "end") if k=="fldSimple" else attr(e,"fldCharType")
            if state == "begin":
                f = dict(**loc, code=attr(e,"instr"), cache="", result=k=="fldSimple",
                         dirty=attr(e,"dirty"), locked=attr(e,"fldLock"))
                stack.append(f)
                if par is not None:
                    par["fields"].append(f)
                out["fields"].append(f)
            elif not stack:
                out["warnings"].append(dict(**loc, issue="unmatched_field_"+state))
            elif state=="separate":
                stack[-1]["result"] = True
            elif state=="end":
                stack.pop()
        if event != "start":
            continue
        if k == "pStyle" and par is not None:
            sid = attr(e, "val")
            par["style"] = styles.get(sid, sid)
            par["style_id"] = sid
        elif k == "instrText" and stack:
            stack[-1]["code"] += e.text or ""
        elif k == "bookmarkStart":
            b = dict(**loc, name=attr(e,"name"), text="", closed=False)
            marks[attr(e,"id")] = b
            out["bookmarks"].append(b)
        elif k == "bookmarkEnd":
            b = marks.pop(attr(e,"id"), None)
            if b is not None:
                b["closed"] = True
        elif k in ("t","tab","br") and ("wordprocessingml" in e.tag or "/math" in e.tag):
            if k=="tab" and tag(e.getparent())=="tabs":
                continue
            text = (e.text or "") if k=="t" else ("\t" if k=="tab" else "\n")
            if par is not None:
                par["text"] += text
            for b in marks.values():
                b["text"] += text
            for f in stack:
                if f["result"]:
                    f["cache"] += text
        elif (k=="highlight" and attr(e,"val")=="yellow") or (k=="shd" and attr(e,"fill").upper()=="FFFF00"):
            if par is not None:
                parent=e.getparent().getparent()
                excerpt="".join(t.text or "" for t in parent.iter("{*}t")) if tag(parent)=="r" else ""
                par["yellow"].append((k,excerpt))
            else:
                out["yellow"].append(dict(**loc, kind=k, scope=tag(e.getparent())))
        elif k=="tbl" and "wordprocessingml" in e.tag:
            out["tables"].append(dict(part=part, after_p=len(paras), rows=len(e.findall("{*}tr")),
                                       grid=len(e.findall("{*}tblGrid/{*}gridCol"))))
        elif k=="oMath" or (k=="OLEObject" and "equation" in attr(e,"ProgID").lower()):
            out["equations"].append(dict(**loc, kind=k, text="".join(t.text or "" for t in e.iter("{*}t"))[:100]))
        elif k in ("blip","imagedata","svgBlip","fill"):
            rid = attr(e,"embed") or attr(e,"link") or attr(e,"id") or attr(e,"relid")
            if not rid:
                continue
            target = links.get((part,rid), "")
            item = dict(**loc, index=len(out["images"])+1, rid=rid, kind=k, target=target,
                        field_result=[f["code"].strip() for f in stack if f["result"]])
            if target is None:
                item["status"] = "linked"
            elif target not in z.NameToInfo:
                item["status"] = "missing"
                out["warnings"].append(dict(**loc, issue="missing_image", rid=rid))
            elif media:
                suffix = path.splitext(target)[1].lower()
                if not re.fullmatch(r"\.(?:png|bmp|jpg|jpeg|tiff?|gif|webp|wmf|emf|svg|ico|heic|avif)",suffix):
                    suffix = ".bin"
                file = media / f'{item["index"]:04d}-p{loc["p"]:05d}{suffix}'
                with file.open("xb") as dst:
                    dst.write(z.read(target))
                item["file"] = file.name
            out["images"].append(item)
    for f in stack:
        out["warnings"].append(dict(part=part,p=f["p"],issue="unclosed_field"))
    for item in out["images"]:
        if item["part"]==part and item["p"]:
            n = item["p"]
            item["context"] = [para["text"][:100] for para in paras[max(0,n-2):n+1]]
    for par in paras:
        if par["yellow"]:
            out["yellow"].append(dict(**{k:par[k] for k in ("part","p")}, kinds=sorted({k for k,_ in par["yellow"]}),
                                      marked_text="".join(t for _,t in par["yellow"])[:250],
                                      count=len(par["yellow"]), text=par["text"][:120]))
    out["paragraphs"][part] = len(paras)
    return paras


def check_fields(out):
    names = {}
    for b in out["bookmarks"]:
        key = b["name"].lower()
        if key in names or not b["closed"]:
            out["warnings"].append(dict(issue="duplicate_or_open_bookmark", name=b["name"], part=b["part"],p=b["p"]))
        names[key] = b
    for f in out["fields"]:
        f["code"] = f["code"].strip()
        match = FIELD.match(f["code"])
        f["kind"] = match[1].upper() if match else ""
        name = (match[2] or match[3] or "") if match else ""
        f["name"] = name
        loc = dict(part=f["part"],p=f["p"])
        if f["kind"]=="EQ":
            out["equations"].append(dict(**loc, kind="EQ", text=f["code"][:100]))
        if f["kind"] in ("INCLUDEPICTURE","INCLUDETEXT","LINK","HYPERLINK") and name:
            out["external"].append(dict(**loc,kind=f["kind"],target=name))
        if f["kind"] not in ("REF","PAGEREF","NOTEREF","SEQ"):
            continue
        b = names.get(name.lower())
        if f["kind"]!="SEQ" and (not b or not b["closed"]):
            status = "missing_bookmark"
        elif not f["cache"].strip():
            status = "empty_cache"
        elif re.search("Error!|错误[!！]|未找到引用源|未定义书签", f["cache"], re.I):
            status = "error_cache"
        elif f["kind"]=="SEQ":
            status = "cached"
        elif f["kind"]!="REF" or re.search(r'\\(?!h\b|\*\s+MERGEFORMAT\b)',f["code"],re.I):
            status = "manual"
        elif " ".join(f["cache"].split()) != " ".join(b["text"].split()):
            status = "check_cache"
            f["target_text"] = b["text"][:120]
        else:
            status = "match"
        f["status"] = status
        if status not in ("cached","match","manual"):
            out["warnings"].append(dict(**loc,issue=status,code=f["code"],cache=f["cache"][:100],
                                        target=f.get("target_text","")))


def captions(paras, out):
    for p in paras:
        txt = p["text"].strip()
        if p["in_toc"] or any(f["kind"]=="TOC" for f in p["fields"]) or re.match(r'^(?:toc\b|table of figures|图表目录|目录)',p["style"],re.I):
            continue
        seq = [f for f in p["fields"] if f["kind"]=="SEQ" and not re.search(r"\\c\b", f["code"], re.I)]
        style = bool(STYLE.search(p["style"]))
        first = LABEL.match(txt)
        loc = dict(p=p["p"], style=p["style"], style_id=p.get("style_id",""), text=txt[:150])
        if not first:
            if style or any(f["name"].lower() in ("图","表","fig","figure","table") for f in seq):
                out["review"].append(dict(**loc, reason="caption_style_or_seq"))
            continue
        if not first[1] and not seq and ((not style and BODY.match(txt[first.end():].strip())) or
                any(f["kind"] in ("REF","PAGEREF","SEQ") for f in p["fields"])):
            out["review"].append(dict(**loc, reason="likely_body_reference"))
            continue
        if not seq and not style and not first[1] and not ((not txt[first.end():] or re.match(r"[\s:：.、]",txt[first.end():])) and
                len(txt)<110 and not re.search(r"[，。；;]",txt)):
            out["review"].append(dict(**loc, reason="ambiguous_label"))
            continue
        for i,m in enumerate(LABEL.finditer(txt)):
            if i and i>=len(seq) and not re.search(r"(?:\s{2,}|[\t\n\u3000])$",txt[:m.start()]):
                continue
            kind = "figure" if m[2].lower().startswith(("图","fig")) else "table"
            item = dict(**loc, kind=kind, number=m[3], evidence="SEQ" if seq else ("style" if style else "text"))
            if m[1] or re.match(r"\s*[（(]续[）)]",txt[m.end():]):
                out["continuations"].append(item)
            else:
                if any(re.search(r"\\[sr]\b", f["code"], re.I) for f in seq):
                    item["restart"] = True
                out["captions"].append(item)
    for kind in ('figure','table'):
        entries = [c for c in out['captions'] if c['kind']==kind]
        known, last, passed = {}, {}, set()
        active=None
        compound=any(len(number_parts(c['number']))>1 for c in entries)
        restart=any(c.get('restart') for c in entries)
        if restart or (compound and any(len(number_parts(c['number']))==1 for c in entries)):
            out['warnings'].append(dict(kind=kind,issue='manual_chapter_or_restart_numbering'))
        for c in entries:
            parts=number_parts(c['number'])
            group,n=parts[:-1],parts[-1]
            loc=dict(kind=kind,p=c['p'],number=c['number'])
            if parts in known:
                out['warnings'].append(dict(**loc,issue='duplicate',first_p=known[parts]))
            if group!=active:
                if group in passed or (active and group and group<active):
                    out['warnings'].append(dict(**loc,issue='chapter_out_of_order'))
                passed.add(group)
                active=group
            prev=last.get(group,0)
            if n<prev or n==0:
                out['warnings'].append(dict(**loc,issue='out_of_order',previous=prev))
            if n>prev+1 and parts not in known:
                out['warnings'].append(dict(**loc,issue='jump',previous=prev))
            known.setdefault(parts,c['p'])
            last[group]=n
        for c in out['continuations']:
            if c['kind']==kind and known.get(number_parts(c['number']),c['p'])>=c['p']:
                out['warnings'].append(dict(kind=kind,p=c['p'],number=c['number'],issue='orphan_continuation'))
    literal_references(paras,out)


def number_parts(raw):
    return tuple(map(int,re.split(r'[.．\-–—－]',raw)))


def literal_references(paras,out):
    """Identify likely static references; an external standard may use the same syntax."""
    by_number={}
    for c in out['captions']:
        by_number.setdefault((c['kind'],number_parts(c['number'])),[]).append(c['p'])
    labels={c['p'] for c in out['captions']+out['continuations']}
    for p in paras:
        if p['in_toc'] or p['p'] in labels or re.match(r'^(?:toc|table of figures|图表目录|目录)',p['style'],re.I):
            continue
        for m in LABEL.finditer(p['text']):
            if m[1]:continue
            kind='figure' if m[2].lower().startswith(('图','fig')) else 'table'
            targets=by_number.get((kind,number_parts(m[3])),[])
            context=p['text'][max(0,m.start()-12):m.start()]
            external=bool(re.search('规范|原书|标准|引自|原文|文献',context))
            status='external_candidate' if external else 'missing' if not targets else 'ambiguous' if len(targets)>1 else 'exists'
            item=dict(part=MAIN,p=p['p'],number=m[3],kind=kind,status=status,targets=targets,
                      text=p['text'][max(0,m.start()-25):m.end()+40],
                      has_ref_field=any(f['kind'] in ('REF','PAGEREF') for f in p['fields']))
            out['references'].append(item)
            if status in ('missing','ambiguous') and not item['has_ref_field']:
                out['warnings'].append(dict(**item,issue='literal_reference_'+status))


def nearby_objects(paras,out):
    """Hints for common caption placements only. Do not change a file on these hints."""
    def neighbor(el,step):
        while True:
            el=el.getnext() if step>0 else el.getprevious()
            if el is None or tag(el)=="tbl":return el
            if any(tag(n) in ("drawing","pict","object","tbl") or
                   (tag(n)=="t" and (n.text or "").strip()) for n in el.iter()):return el
    def has_table(el):
        return el is not None and any(tag(x) in ("tbl","drawing","pict","object") for x in el.iter())
    # Infer table-caption direction rather than assuming that every table title is above.
    table_pairs=[]
    figures={}
    for entry in out["captions"]:
        el=paras[entry["p"]-1]["element"]
        if tag(el.getparent())!="body":continue
        if entry["kind"]=="table":
            table_pairs.append((entry,has_table(neighbor(el,-1)),has_table(neighbor(el,1))))
        else:figures.setdefault(entry["p"],[]).append(entry["number"])
    for item,left,right in table_pairs:
        if not left and not right:
            out["warnings"].append(dict(p=item["p"],issue="no_adjacent_table_or_image",text=item["text"]))
    for p,numbers in figures.items():
        el=paras[p-1]["element"]
        alt=[]
        for obj in (el,neighbor(el,-1)):
            if obj is None or tag(obj)!="p":continue
            for n in obj.iter():
                if tag(n) not in ("docPr","shape","imagedata"):continue
                s=attr(n,"descr") or attr(n,"alt") or attr(n,"title")
                m=LABEL.match(s.strip())
                if m and m[2].lower().startswith(("图","fig")) and m[3] not in numbers:alt.append(s[:120])
        if alt:out["warnings"].append(dict(p=p,issue="check_figure_alt_text",numbers=numbers,alt=alt))


def audit(doc, media):
    out = {k:[] for k in "tables equations images yellow external fields bookmarks captions continuations references review warnings".split()}
    out.update(source=str(doc), paragraphs={})
    with ZipFile(doc) as z:
        links = rels(z,out)
        styles = {}
        if "word/styles.xml" in z.NameToInfo:
            for s in xml(z,"word/styles.xml").iter("{*}style"):
                styles[attr(s,"styleId")] = next((attr(n,"val") for n in s.findall("{*}name")), "")
        paras = inspect_story(z, MAIN, out, links, media, styles)
        for part in sorted(z.namelist()):
            if re.fullmatch(r"word/(?:(?:header|footer)\d*|endnotes|footnotes|comments)\.xml",part):
                inspect_story(z,part,out,links,media,styles)
    check_fields(out)
    captions(paras,out)
    nearby_objects(paras,out)
    return out


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("--json", type=Path, help="新建 JSON 报告，不覆盖已有文件")
    parser.add_argument("--media", type=Path, help="新建目录，依 XML 顺序逐次提取内嵌图片")
    a = parser.parse_args()
    from check_update import require_supported
    require_supported()
    for dest in (a.json, a.media):
        if dest and dest.exists():
            parser.error(f"输出路径已存在：{dest}")
    if a.media and a.json and a.media.resolve()==a.json.resolve():
        parser.error("媒体目录和 JSON 文件不能同名")
    if a.media:
        a.media.mkdir(parents=True)
    out = audit(a.docx,a.media)
    if a.json:
        a.json.parent.mkdir(parents=True, exist_ok=True)
        with a.json.open("x",encoding="utf-8") as dst:
            json.dump(out,dst,ensure_ascii=False,indent=2)
    figs = sum(c["kind"]=="figure" for c in out["captions"])
    refs = sum(f["kind"] in ("REF","PAGEREF","NOTEREF") for f in out["fields"])
    print(f'正文段落（含表内）{out["paragraphs"][MAIN]}，图题 {figs}，表题 {len(out["captions"])-figs}，续题 {len(out["continuations"])}')
    print(f'表格 {len(out["tables"])}，公式 {len(out["equations"])}，图片引用 {len(out["images"])}，引用域 {refs}，黄标位置 {len(out["yellow"])}，外链 {len(out["external"])}')
    print(f'正文图表引用候选 {len(out["references"])}，提示 {len(out["warnings"])}，待辨别题注或正文引用 {len(out["review"])}。编号与域缓存仅作静态核对。')
    for w in out["warnings"][:6]:
        print(" ",w)
    for m in out["yellow"][:5]:
        print(" 黄标",m['part'],m['p'],m.get("marked_text") or m.get("scope","段落或非文字"))


if __name__ == "__main__":
    main()
