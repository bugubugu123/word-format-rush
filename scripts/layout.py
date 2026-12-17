"""Sample Chinese Word paragraph styles; apply explicit mappings to a fresh DOCX copy."""
import argparse
import sys
import json
import re
from collections import Counter
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile
if __name__=='__main__':sys.path.insert(0,str(Path(__file__).resolve().parent))
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE

ROLES = {'body':'正文','h1':'一级标题','h2':'二级标题','h3':'三级标题',
         'fig':'图题','tab':'表题','note':'表注','part':'分篇标题','item':'分项'}
# Keep order consistent with CT_PPr and CT_RPr. Do not import references, sections or IDs.
PARA = 'keepNext keepLines widowControl kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN snapToGrid spacing ind contextualSpacing jc textAlignment'.split()
FONT = 'rFonts b bCs i iCs color spacing kern sz szCs'.split()
def w(s): return qn('w:'+s)
def local(s): return s.split('}')[-1]
def node(name, **attrs):
    n=OxmlElement('w:'+name)
    for k,v in attrs.items(): n.set(w(k),str(v))
    return n

def document(path, editing=False):
    if path.suffix.lower()!='.docx': raise ValueError('Convert to a DOCX work copy first.')
    with ZipFile(path) as z:
        if editing and any(k.startswith('_xmlsignatures/') or k.lower().endswith('vbaproject.bin') for k in z.namelist()):
            raise ValueError('Signed or macro-enabled package: use the protected document workflow.')
    d=Document(path)
    if editing:
        lock=d.settings.element.find(w('documentProtection'))
        if lock is not None and lock.get(w('enforcement')) in ('1','true','on'):
            raise ValueError('Protected document.')
        if d.settings.element.xpath('./w:trackRevisions[not(@w:val="0" or @w:val="false" or @w:val="off")]') or d._element.xpath('//w:ins|//w:del|//w:moveTo|//w:moveFrom|//w:pPrChange|//w:rPrChange'):
            raise ValueError('Tracked changes detected. Preserve revisions and format manually.')
    return d

def chain(style):
    found=set()
    while style is not None and style.style_id not in found:
        found.add(style.style_id)
        yield style.element
        style=style.base_style

def merge(props, names):
    values={}
    for pr in props:
        if pr is None: continue
        for n in pr:
            key=local(n.tag)
            if key not in names: continue
            attrs={local(k):val for k,val in n.attrib.items() if k.startswith(w(''))}
            if key in ('ind','spacing','rFonts'):
                current=values.setdefault(key,{})
                if key=='ind':
                    for lhs,rhs in [('firstLine','hanging'),('hanging','firstLine')]:
                        if lhs in attrs or lhs+'Chars' in attrs:
                            for k in (rhs,rhs+'Chars'): current.pop(k,None)
                    for k in ('firstLine','hanging','left','right','start','end'):
                        if k in attrs: current.pop(k+'Chars',None)
                if key=='rFonts':
                    for k in ('ascii','hAnsi','eastAsia','cs'):
                        theme=k+('Theme' if k!='cs' else 'theme')
                        if k in attrs: current.pop(theme,None)
                        if theme in attrs: current.pop(k,None)
                current.update(attrs)
            else: values[key]=attrs
    return values

def profile(d,p):
    # Pick a real text run, avoiding equation and symbol runs. Never use the paragraph mark as a font sample.
    runs=[r for r in p.runs if r.text.strip() and not r._r.xpath('./w:rPr/w:vertAlign|./w:instrText|./w:drawing|./w:object')]
    sample=max(runs, key=lambda r:(bool(re.search('[一-鿿]',r.text)),len(r.text)), default=None)
    styles=list(reversed(list(chain(p.style))))
    defaults=d.styles.element.find(w('docDefaults'))
    def collect(key,styles,extra,keys):
        base=defaults.find(w(key+'Default')+'/'+w(key)) if defaults is not None else None
        return merge([base]+[s.find(w(key)) for s in styles]+[extra],keys)
    pp=collect('pPr',styles,p._p.pPr,PARA+['outlineLvl','numPr'])
    charstyles=list(reversed(list(chain(sample.style)))) if sample is not None else []
    rp=collect('rPr',styles+charstyles,sample._r.rPr if sample is not None else None,FONT)
    num=next((n for s in [p._p]+styles[::-1] for n in s.xpath('./w:pPr/w:numPr')),None)
    info={local(n.tag):n.get(w('val')) for n in num} if num is not None else {}
    return pp,rp,info

def numbering(d):
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    try:root=d.part.part_related_by(RT.NUMBERING).element
    except KeyError:return {}
    def read_level(level):
        row={local(n.tag):n.get(w('val')) for n in level if w('val') in n.attrib}
        row.update({local(n.tag):{local(k):v for k,v in n.attrib.items()} for n in level.findall(w('pPr')+'/*') if n.tag==w('ind')})
        return row
    abstract={a.get(w('abstractNumId')):{level.get(w('ilvl')):read_level(level)
              for level in a.findall(w('lvl'))} for a in root.findall(w('abstractNum'))}
    result={}
    for item in root.findall(w('num')):
        ref=item.find(w('abstractNumId'))
        if ref is None:continue
        levels=deepcopy(abstract.get(ref.get(w('val')),{}))
        for change in item.findall(w('lvlOverride')):
            dest=levels.setdefault(change.get(w('ilvl')), {})
            lvl=change.find(w('lvl'));start=change.find(w('startOverride'))
            if lvl is not None:dest.update(read_level(lvl))
            if start is not None:dest['startOverride']=start.get(w('val'))
        result[item.get(w('numId'))]=levels
    return result

def snapshot(d):
    rows=[];formats=[]
    for i,p in enumerate(d.paragraphs):
        pp,rp,num=profile(d,p)
        fmt={'style':p.style.name,'pPr':pp,'rPr':rp,'list':num}
        if fmt not in formats: formats.append(fmt)
        rows.append({'index':i,'format':formats.index(fmt),'text':p.text[:90],
                     'objects':len(p._p.xpath('.//w:drawing|.//w:pict|.//m:oMath|.//w:object'))})
    sections=[{k:{local(a):v for a,v in n.attrib.items()} for k in ('pgSz','pgMar','cols','docGrid')
              for n in s._sectPr.findall(w(k))} for s in d.sections]
    return dict(sections=sections,formats=formats,paragraphs=rows,numbering=numbering(d))

def scan(args):
    view=snapshot(document(args.source))
    if args.json:
        with args.json.open('x',encoding='utf-8') as f: json.dump(view,f,ensure_ascii=False,indent=2)
    print('Sections',len(view['sections']),'paragraphs',len(view['paragraphs']),'formats',len(view['formats']))
    used={fmt['list'].get('numId') for fmt in view['formats']}
    for key,levels in view['numbering'].items():
        if key in used: print('numId',key,[(i,l.get('numFmt'),l.get('lvlText')) for i,l in levels.items()])
    for k,count in Counter(p['format'] for p in view['paragraphs']).most_common(18):
        fmt=view['formats'][k]
        row=next((p for p in view['paragraphs'] if p['format']==k and p['text'].strip()),None)
        if row:
            print(f"#{k} x{count} {fmt['style']} p{row['index']} {row['text'][:30]}",
                  fmt['rPr'].get('rFonts',{}),fmt['rPr'].get('sz',{}).get('val'),fmt['pPr'].get('spacing',{}))

def parse_rule(spec,limit):
    left,ids=spec.split('=',1)
    key,src=left.split(':')
    if key not in ROLES or not src.isdigit(): raise ValueError('Bad role or sample: '+left)
    indexes=[]
    for span in ids.split(','):
        if not re.fullmatch(r'\d+(-\d+)?',span): raise ValueError('Invalid range: '+span)
        nums=list(map(int,span.split('-')))
        if not 0<=nums[0]<=nums[-1]<limit: raise ValueError('Range outside target: '+span)
        indexes.extend(range(nums[0],nums[-1]+1))
    return key,int(src),indexes

def style_props(key,fmt):
    pp,rp=deepcopy(fmt[:2])
    pp={k:v for k,v in pp.items() if k in PARA}
    if key.startswith('h') or key=='tab':pp['keepNext']={}
    if key.startswith('h'):pp['outlineLvl']={'val':str(int(key[1])-1)}
    return pp,rp


def signature(st):
    return (merge([st.element.find(w('pPr'))],PARA+['outlineLvl']),
            merge([st.element.find(w('rPr'))],FONT))


def setstyle(d,key,fmt,reuse=True):
    pp,rp=style_props(key,fmt)
    label='套版·'+ROLES[key]
    used={s.name:s for s in d.styles}
    name=label
    index=1
    while name in used:
        st=used[name]
        if (reuse and st.type==WD_STYLE_TYPE.PARAGRAPH and st.base_style is None
            and signature(st)==(pp,rp)
            and not st.element.xpath('./w:pPr/w:numPr|./w:pPr/w:tabs|./w:pPr/w:pageBreakBefore|./w:rPr/w:vanish')):
            return st
        index+=1
        name=f'{label} ({index})'
    st=d.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
    st.quick_style=True
    ppr=st.element.get_or_add_pPr()
    for k in PARA+['outlineLvl']:
        if k in pp:ppr.append(node(k,**pp[k]))
    rpr=st.element.get_or_add_rPr()
    for k in FONT:
        if k in rp:rpr.append(node(k,**rp[k]))
    return st


def parse_levels(levels):
    if not levels:return []
    parts=levels.split('|')
    if not 1<=len(parts)<=3: raise ValueError('Specify 1 to 3 heading levels.')
    result=[]
    for i,part in enumerate(parts):
        fmt,pattern=part.split('=',1)
        if (fmt not in ('chineseCounting','chineseLegalSimplified','decimal','upperRoman','lowerRoman','upperLetter','lowerLetter')
            or f'%{i+1}' not in pattern or re.search(r'%(?![1-3])',pattern)
            or any(not 1<=int(x)<=i+1 for x in re.findall(r'%(\d+)',pattern))):
            raise ValueError('Check numbering format and placeholders: '+part)
        result.append((fmt,pattern))
    return result


def binding(d,st,i,spec):
    """Resolve the *actual* list and level, including reverse style association."""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    try:root=d.part.part_related_by(RT.NUMBERING).element
    except KeyError:return None
    pr=st.element.find(w('pPr')+'/'+w('numPr'))
    def val(el,k):
        a=el.find(w(k)) if el is not None else None
        return a.get(w('val')) if a is not None else None
    nid=val(pr,'numId')
    if not nid or nid=='0' or val(pr,'ilvl') not in (None,str(i)):return None
    nums=[n for n in root.findall(w('num')) if n.get(w('numId'))==nid]
    if len(nums)!=1 or nums[0].find(w('lvlOverride')) is not None:return None
    abstract=[a for a in root.findall(w('abstractNum')) if a.get(w('abstractNumId'))==val(nums[0],'abstractNumId')]
    if len(abstract)!=1:return None
    lvl=[e for e in abstract[0].findall(w('lvl')) if e.get(w('ilvl'))==str(i)]
    if len(lvl)!=1:return None
    e=lvl[0]
    if ((val(e,'numFmt'),val(e,'lvlText'))!=tuple(spec) or val(e,'pStyle')!=st.style_id
        or val(e,'start')!='1' or val(e,'suff')!='nothing' or val(e,'lvlRestart') is not None
        or val(st.element.find(w('pPr')),'outlineLvl')!=str(i)):
        return None
    return nid


def prepare_styles(d,formats,levels):
    specs=parse_levels(levels)
    hs={k:v for k,v in formats.items() if k.startswith('h')}
    if specs and set(hs)!={'h'+str(i+1) for i in range(len(specs))}:
        raise ValueError('Map exactly one role per requested heading level.')
    styles={k:setstyle(d,k,fmt) for k,fmt in formats.items() if not specs or k not in hs}
    if not specs:return styles,None
    groups={}
    for i,spec in enumerate(specs):
        k='h'+str(i+1)
        for st in d.styles:
            if (st.type!=WD_STYLE_TYPE.PARAGRAPH or not st.name or not st.name.startswith('套版·'+ROLES[k])
                or st.base_style is not None or signature(st)!=style_props(k,formats[k])):continue
            nid=binding(d,st,i,spec)
            if nid:groups.setdefault(nid,{})[k]=st
    for nid,group in groups.items():
        if len(group)==len(hs):
            styles.update(group)
            return styles,nid
    for k in hs:
        styles[k]=setstyle(d,k,formats[k],reuse=False)
    return styles,new_list(d,levels,styles)


def new_list(d,levels,styles):
    # Number only the selected headings, leaving pre-existing list definitions intact.
    from docx.opc.constants import RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
    from docx.opc.part import XmlPart
    from docx.opc.packuri import PackURI
    try: root=d.part.part_related_by(RT.NUMBERING).element
    except KeyError:
        part=XmlPart(PackURI('/word/numbering.xml'),CT.WML_NUMBERING,node('numbering'),d.part.package)
        d.part.relate_to(part,RT.NUMBERING)
        root=part.element
    def unused(tag):
        return 1+max([0]+[int(x.get(w(tag+'Id'))) for x in root.findall(w(tag))])
    a,n=unused('abstractNum'),unused('num')
    abstract=node('abstractNum',abstractNumId=a)
    abstract.append(node('multiLevelType',val='multilevel'))
    for i,(fmt,pattern) in enumerate(parse_levels(levels)):
        st=styles['h'+str(i+1)]
        pr=st.element.get_or_add_pPr().get_or_add_numPr()
        pr.extend([node('ilvl',val=i),node('numId',val=n)])
        level=node('lvl',ilvl=i)
        for k,v in [('start',1),('numFmt',fmt),('pStyle',st.style_id),('suff','nothing'),('lvlText',pattern),('lvlJc','left')]:
            level.append(node(k,val=v))
        level.append(node('pPr'));level[-1].append(node('ind',left=0,hanging=0))
        abstract.append(level)
    first=next((x for x in root if x.tag in (w('num'),w('numIdMacAtCleanup'))),None)
    if first is None: root.append(abstract)
    else:first.addprevious(abstract)
    obj=node('num',numId=n);obj.append(node('abstractNumId',val=a))
    last=root.find(w('numIdMacAtCleanup'))
    if last is None:root.append(obj)
    else:last.addprevious(obj)
    return str(n)

def plain_runs(p):
    depth=0
    for r in p.runs:
        events=r._r.xpath('./w:fldChar/@w:fldCharType')
        if events:
            for event in events:
                depth=max(0,depth+(1 if event=='begin' else -1 if event=='end' else 0))
            continue
        if depth or not r.text or r._r.xpath('./w:rPr/w:rStyle|./w:rPr/w:vertAlign|./w:instrText|./w:object|./w:drawing|./w:pict'):
            continue
        yield r


def transfer(p,st,key,list_id):
    if not p.text.strip(): raise ValueError('Empty or object-only paragraph. Narrow the selected range.')
    pp=p._p.get_or_add_pPr()
    prev=next((n for s in [p._p]+list(chain(p.style)) for n in s.xpath('./w:pPr/w:numPr')),None)
    if list_id and key.startswith('h'):
        if re.match(r'^\s*(?:第[一二三四五六七八九十百〇零0-9]+[章节篇]|[（(]?[一二三四五六七八九十百〇零0-9]+(?:[、.．)）]|\s))',p.text):
            raise ValueError('Possible typed prefix. Review before automatic numbering: '+p.text[:40])
        # The style owns its level. Direct numPr can suppress continuation on later headings.
        for n in pp.findall(w('numPr')):pp.remove(n)
    elif prev is not None and pp.find(w('numPr')) is None:
        pp.get_or_add_numPr().extend(deepcopy(list(prev)))
    for child in list(pp):
        if local(child.tag) in PARA or (key.startswith('h') and child.tag==w('outlineLvl')):pp.remove(child)
    p.style=st
    # Preserve inline emphasis, formulas, superscripts, hyperlinks, fields, objects and character styles.
    for r in plain_runs(p):
        pr=r._r.rPr
        if pr is None:continue
        for child in list(pr):
            if local(child.tag) in ('rFonts','sz','szCs','kern') or (key.startswith('h') and local(child.tag) in ('b','bCs')):pr.remove(child)
    if p._p.xpath('.//m:oMath|.//w:drawing|.//w:pict|.//w:object'):
        spacing=st.element.find(w('pPr')+'/'+w('spacing'))
        if spacing is not None and spacing.get(w('lineRule'))=='exact':
            pp.get_or_add_spacing().set(w('lineRule'),'atLeast')

def drop_prefix(p,prefix):
    # Only a reviewed, literal heading marker at the very beginning of plain text.
    if (not prefix or not p.text.startswith(prefix) or not p.text[len(prefix):].strip()
        or p._p.xpath('./*[not(self::w:pPr or self::w:r)]|./w:r/*[not(self::w:rPr or self::w:t)]')):
        raise ValueError('Cannot remove a heading prefix from a complex paragraph.')
    left=len(prefix)
    for t in p._p.xpath('./w:r/w:t'):
        old=t.text or ''
        cut=min(left,len(old))
        t.text=old[cut:]
        if t.text and t.text[0].isspace():t.set(qn('xml:space'),'preserve')
        left-=cut
        if not left:return
    raise ValueError('Unmatched prefix.')


def render(d,mapped,formats,levels,prefixes=None):
    roles,list_id=prepare_styles(d,formats,levels)
    target=d.paragraphs
    for idx,key in sorted(mapped.items()):
        try:
            p=target[idx]
            if prefixes and idx in prefixes:drop_prefix(p,prefixes[idx])
            transfer(p,roles[key],key,list_id)
        except ValueError as e:raise ValueError(f'p{idx}: {e}') from e
    return roles


def save_checked(d,source,output,mapped,formats,levels,prefixes=None):
    from integrity import compare
    if output.suffix.lower()!='.docx':raise ValueError('Expected a new DOCX path')
    with output.open('xb') as stream:d.save(stream)
    diff=compare(source,output,prefixes)
    if diff:raise ValueError('Content changed. Discard candidate: '+str(diff[0])[:450])
    issues=check_format(Document(output),mapped,formats,levels)
    if issues:raise ValueError('Format readback failed: '+str(issues[:3]))
    print('Changed',dict(Counter(mapped.values())),'to',output)


def check_format(d,mapped,formats,levels):
    specs=parse_levels(levels)
    issues=[]
    ids=set()
    styles={}
    ps=d.paragraphs
    for idx,key in sorted(mapped.items()):
        def flag(reason,**details):
            issues.append(dict(index=idx,role=key,issue=reason,**details))
        if idx>=len(ps):
            flag('missing_paragraph')
            continue
        p=ps[idx]
        st=p.style
        if st is None or not st.name or not re.fullmatch(re.escape('套版·'+ROLES[key])+r'(?: \(\d+\))?',st.name):
            flag('wrong_style')
            continue
        if key not in styles:
            styles[key]=st.style_id
            if signature(st)!=style_props(key,formats[key]) or st.base_style is not None:
                flag('style_mismatch')
            if specs and key.startswith('h'):
                i=int(key[1])-1
                nid=binding(d,st,i,specs[i]) if i<len(specs) else None
                if not nid:flag('broken_number_binding')
                else:ids.add(nid)
        elif st.style_id!=styles[key]:
            flag('split_style')
        pp=p._p.pPr
        for n in pp if pp is not None else []:
            name=local(n.tag)
            if name=='spacing' and n.get(w('lineRule'))=='atLeast' and len(n.attrib)==1 and p._p.xpath('.//m:oMath|.//w:drawing|.//w:pict|.//w:object'):
                continue
            if name in PARA or (key.startswith('h') and (name=='outlineLvl' or specs and name=='numPr')):
                flag('paragraph_override',property=name)
        for j,r in enumerate(plain_runs(p)):
            if r._r.rPr is None:continue
            for n in r._r.rPr:
                name=local(n.tag)
                if name in ('rFonts','sz','szCs','kern') or (key.startswith('h') and name in ('b','bCs')):
                    flag('run_override',run=j,property=name)
    if len(ids)>1:issues.append({'issue':'split_heading_number_series'})
    return issues


def apply(args):
    if args.output.suffix.lower()!='.docx': raise ValueError('Output must be a new .docx file.')
    d=document(args.source,True);ref=document(args.template)
    target,source=d.paragraphs,ref.paragraphs
    roles={};mapped={}
    for spec in args.rule:
        key,i,indexes=parse_rule(spec,len(target))
        if key in roles or i>=len(source) or not source[i].text.strip(): raise ValueError('Duplicate role or invalid sample: '+spec)
        fmt=profile(ref,source[i])
        if any('theme' in a.lower() for vals in fmt[1].values() for a in vals):print('Review theme-dependent formatting:',key)
        roles[key]=fmt
        for idx in indexes:
            if idx in mapped:raise ValueError('Overlapping mappings at '+str(idx))
            mapped[idx]=key
    render(d,mapped,roles,args.levels)
    if args.page:
        if len(d.sections)!=1 or len(ref.sections)!=1: raise ValueError('Map multiple sections separately.')
        for name in ('page_width','page_height','orientation','top_margin','bottom_margin','left_margin','right_margin','gutter','header_distance','footer_distance'):
            value=getattr(ref.sections[0],name)
            if value is not None:setattr(d.sections[0],name,value)
    save_checked(d,args.source,args.output,mapped,roles,args.levels)

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    sub=parser.add_subparsers(required=True)
    s=sub.add_parser('scan');s.add_argument('source',type=Path);s.add_argument('--json',type=Path);s.set_defaults(func=scan)
    s=sub.add_parser('apply')
    for name in ('template','source','output'):s.add_argument(name,type=Path)
    s.add_argument('--rule',action='append',required=True,help='ROLE:TEMPLATE_INDEX=TARGET_IDS, e.g. body:5=6-9,11. Zero-based.')
    s.add_argument('--levels',help='Automatic numbering of clean headings, e.g. chineseCounting=%1、|decimal=%2、')
    s.add_argument('--page',action='store_true',help='Also copy single-section paper size, orientation and margins.')
    s.set_defaults(func=apply)
    args=parser.parse_args()
    from check_update import require_supported
    require_supported()
    try:args.func(args)
    except (ValueError,OSError) as e:parser.error(str(e))
