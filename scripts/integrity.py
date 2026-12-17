"""Read back saved Word stories, preserving table coordinates, notation and object identity."""
from hashlib import sha256
from pathlib import Path
import posixpath
import json
import re
from urllib.parse import unquote
from zipfile import ZipFile
from lxml import etree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
MAIN = 'word/document.xml'
STORY = re.compile(r'word/(?:document|(?:header|footer)[^/]*|footnotes|endnotes|comments|glossary/document)\.xml$')
NUMBERS = re.compile(r'[+\-−±]?\d+(?:[.．,，]\d+)*(?:[eE][+\-−]?\d+)?(?:[%％‰°]|[a-zA-ZμΩ]+)?')


def digest(path):
    sign = sha256()
    with Path(path).open('rb') as stream:
        for block in iter(lambda:stream.read(1024*1024), b''):
            sign.update(block)
    return sign.hexdigest()


def encode(obj):
    return json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(',', ':'))


def fingerprint(obj):
    return sha256(encode(obj).encode('utf-8')).hexdigest()


def read_xml(z, name):
    root = ET.fromstring(z.read(name), ET.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError('DTD not allowed in '+name)
    return root


def local(e):
    return ET.QName(e).localname if isinstance(e.tag, str) else ''


def value(e, default=''):
    return e.get(W+'val', default) if e is not None else default


def subtree(e):
    # Stable against changes to namespace prefixes. Math order and properties matter.
    return [e.tag, sorted(e.attrib.items()), e.text if len(e)==0 else None,
            [subtree(c) for c in e if isinstance(c.tag, str)]]


def relations(z, part):
    folder, file = posixpath.split(part)
    rel = posixpath.join(folder, '_rels', file+'.rels')
    data = {}
    if rel not in z.namelist():
        return data
    for e in read_xml(z,rel):
        target = e.get('Target','')
        if e.get('TargetMode') == 'External':
            data[e.get('Id')] = ['external',target]
            continue
        name = posixpath.normpath(posixpath.join(folder,unquote(target))).lstrip('/')
        data[e.get('Id')] = [name, e.get('Type','').rsplit('/',1)[-1]]
    return data


def paragraph(p, links, boxes, strip=''):
    parts, extras, size = [], [], 0
    def visit(e, hidden=''):
        nonlocal size
        tag = e.tag
        if tag in (W+'pPr', W+'rPr', W+'sdtPr'):
            return
        if tag == W+'txbxContent':
            boxes.append(e)
            extras.append([size,'textbox',len(boxes)])
            return
        if tag in (M+'oMath', M+'oMathPara'):
            extras.append([size,'math',''.join(e.itertext()),fingerprint(subtree(e))])
            return
        if tag == W+'r':
            pr = e.find(W+'rPr')
            if pr is not None:
                hidden = ':'.join([value(pr.find(W+'vertAlign')),
                                   value(pr.find(W+'vanish'),'1') if pr.find(W+'vanish') is not None else '']).strip(':')
        if tag in (W+'t',W+'delText',W+'instrText',W+'delInstrText'):
            s = e.text or ''
            kind = local(e)+hidden
            if parts and parts[-1][0]==kind:
                parts[-1][1]+=s
            elif s:
                parts.append([kind,s])
            size += len(s)
            return
        if tag in (W+'br',W+'cr',W+'tab',W+'ptab',W+'sym',W+'noBreakHyphen',W+'softHyphen',
                   W+'fldChar',W+'fldSimple',W+'bookmarkStart',W+'bookmarkEnd',W+'hyperlink',
                   W+'footnoteReference',W+'endnoteReference',W+'commentReference',
                   W+'commentRangeStart',W+'commentRangeEnd',W+'ins',W+'del',W+'moveFrom',W+'moveTo'):
            attrs = {localname(k):links.get(v,v) if k.startswith(R) else v for k,v in e.attrib.items()}
            extras.append([size,local(e),attrs])
        if local(e) in ('blip','svgBlip','imagedata','OLEObject','chart','diagram','relIds','altChunk','fill','object','drawing','pict'):
            refs = [links.get(v, ['unresolved',v]) for k,v in e.attrib.items() if k.startswith(R)]
            extras.append([size,local(e),refs,e.get('ProgID','')])
        if local(e) in ('docPr','cNvPr','shape'):
            extras.append([size,'alt',e.get('descr',''),e.get('title',''),e.get('alt','')])
        for child in e:
            visit(child,hidden)
        if tag in (W+'hyperlink',W+'fldSimple',W+'ins',W+'del',W+'moveFrom',W+'moveTo'):
            extras.append([size,'end-'+local(e)])
    visit(p)
    if strip:
        if not parts or parts[0][0]!='t' or not parts[0][1].startswith(strip) or extras:
            raise ValueError('Unsafe or changed typed heading prefix: '+strip)
        parts[0][1]=parts[0][1][len(strip):]
        if not parts[0][1]:
            parts.pop(0)
    return {'runs':parts,'objects':extras}


def localname(name):
    return name.rsplit('}',1)[-1]


def cell_text(tc):
    # Include line boundaries and OMML characters. Nested tables have their own grids.
    def own(node):
        return next(node.iterancestors(W+'tc'),None) is tc
    return '\n'.join(''.join((x.text or '') if x.tag in (W+'t',M+'t') else
                              '\t' if x.tag==W+'tab' else '\n'
                              for x in p.iter() if x.tag in (W+'t',M+'t',W+'tab',W+'br',W+'cr')
                              and next(x.iterancestors(W+'p'),None) is p)
                     for p in tc.iter(W+'p') if own(p))


def story(root, part, links, result, grids, prefixes):
    main = root.find(W+'body') if part==MAIN else root
    if main is None:
        raise ValueError('Missing document body')
    indexes = {el:i for i,el in enumerate(main.findall(W+'p'))} if part==MAIN else {}
    def container(parent, base):
        counts, order = {}, []
        for e in parent:
            tag = local(e)
            key = {'p':'P','tbl':'T','footnote':'FN','endnote':'EN','comment':'Comment'}.get(tag,tag)
            if e.tag in (W+'tcPr',W+'sectPr',W+'tblPr',W+'sdtPr',W+'sdtEndPr'):
                continue
            if not key:
                continue
            counts[key]=counts.get(key,0)+1
            path = base+'/'+key+str(counts[key])
            order.append(key)
            if e.tag==W+'p':
                boxes=[]
                result[path] = paragraph(e,links,boxes,prefixes.get(indexes.get(e),''))
                for i,box in enumerate(boxes,1):
                    container(box,path+'/Box'+str(i))
                for i,table in enumerate((n for n in e.iter(W+'tbl') if next(n.iterancestors(W+'txbxContent'),None) is None
                                         and next(n.iterancestors(W+'tbl'),None) is None),1):
                    walk_table(table,path+'/Inline'+str(i))
            elif e.tag==W+'tbl':
                walk_table(e,path)
            elif len(e):
                if e.get(W+'id') is not None:
                    result[path+'#id']=e.get(W+'id')
                container(e,path)
            else:
                result[path]=subtree(e)
        if order and (len(set(order))>1 or 'T' in order):
            result[base+'#order']=order
    def walk_table(table, base):
        rows=[t for t in table.iter(W+'tr') if next(t.iterancestors(W+'tbl')) is table]
        width=len(table.findall(W+'tblGrid/'+W+'gridCol'))
        result[base+'#table']={'rows':len(rows),'columns':width}
        matrix=grids[base]=[]
        for i,tr in enumerate(rows,1):
            rowpath=base+f'/R{i}'
            col=int(value(tr.find(W+'trPr/'+W+'gridBefore'),'0'))
            if not 0<=col<=10000:raise ValueError('Invalid leading table columns')
            row=[None]*col
            for tc in tr.iter(W+'tc'):
                if next(tc.iterancestors(W+'tr')) is not tr:
                    continue
                path=rowpath+f'/C{col+1}'
                pr=tc.find(W+'tcPr')
                span=int(value(tc.find(W+'tcPr/'+W+'gridSpan'),'1'))
                if span<1 or col<0 or span+col>10000:
                    raise ValueError('Invalid table span at '+path)
                shape={'span':span}
                for typ in ('vMerge','hMerge'):
                    e=pr.find(W+typ) if pr is not None else None
                    if e is not None:
                        shape[typ]=value(e,'continue')
                result[path+'#cell']=shape
                txt=cell_text(tc)
                continued='continue' in shape.values()
                row.extend([None if continued and not txt else txt]+[None]*(span-1))
                container(tc,path)
                col+=span
            after=int(value(tr.find(W+'trPr/'+W+'gridAfter'),'0'))
            if not (0<=after<=10000 and 0<=width<=10000):
                raise ValueError('Invalid grid at '+rowpath)
            row.extend([None]*max(after,width-len(row),0))
            matrix.append(row)
    container(main,part)


def xml_content(e):
    """Ignore XML declaration/attribute ordering, not text, tails, values or element order."""
    def keep(t):
        return t if t and t.strip() else ''
    return [e.tag,sorted(e.attrib.items()),e.text if not len(e) else keep(e.text),
            [[xml_content(c),keep(c.tail)] for c in e if isinstance(c.tag,str)]]


def snapshot(path, prefixes=None):
    result, grids = {}, {}
    with ZipFile(path) as z:
        names = z.namelist()
        if MAIN not in names or len(names)!=len(set(names)) or z.testzip():
            raise ValueError('Missing, corrupt or duplicate package entries')
        for name in sorted(names):
            if STORY.fullmatch(name):
                links=relations(z,name)
                story(read_xml(z,name),name,links,result,grids,prefixes or {})
                for rid,link in links.items():
                    if link[-1] in ('header','footer'):
                        result[name+'#'+rid]=link
            elif name.startswith('customXml/') and name.endswith(('.xml','.rels')):
                result[name]=fingerprint(xml_content(read_xml(z,name)))
            elif name.startswith(('word/media/','word/embeddings/','word/charts/','word/diagrams/','word/activeX/','customXml/')) or name.lower().endswith('vbaproject.bin'):
                result[name]=sha256(z.read(name)).hexdigest()
            elif name.endswith('.rels'):
                for e in read_xml(z,name):
                    if e.get('TargetMode')=='External':
                        result[name+'#'+e.get('Id','')]=[e.get('Type'),e.get('Target')]
    return result,grids


def deltas(before, after):
    for key in sorted(before.keys()|after.keys()):
        a,b=before.get(key),after.get(key)
        if a==b:
            continue
        change={'path':key,'before':a,'after':b}
        for label,v in [('old_numbers',a),('new_numbers',b)]:
            if isinstance(v,dict) and 'runs' in v:
                text=''.join(x[1] for x in v['runs'])
                text+=' '+' '.join(x[2] for x in v['objects'] if x[1]=='math')
                change[label]=NUMBERS.findall(text)
        yield change


def compare(source, candidate, prefixes=None):
    old,_=snapshot(source,prefixes)
    new,_=snapshot(candidate)
    return list(deltas(old,new))
