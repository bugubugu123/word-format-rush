"""Summarize both inputs, derive conservative style rules, then apply a source-bound plan."""
import argparse
from collections import Counter, defaultdict
from copy import deepcopy
import json
from pathlib import Path
import re
import sys
from zipfile import ZipFile
if __name__=='__main__':sys.path.insert(0,str(Path(__file__).resolve().parent))

import layout as L
from integrity import digest, encode, fingerprint, read_xml, W
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

SCHEMA='rush-format-1'
CN='〇零一二三四五六七八九十百千两'
TITLES=('h1','h2','h3')
SKIP=re.compile(r'目录|脚注|尾注|页[眉脚]|封面|副标题|参考文献|批注|图表目录|题注|^(?:toc|index|bibliography|caption|title|subtitle|header|footer|footnote|endnote)',re.I)
PROSE=re.compile(r'^(?:normal|body text(?: \d+)?|正文(?:文本)?\d*|套版·正文(?: \(\d+\))?)$',re.I)
RULES=[
    (rf'第([{CN}]+|\d+)(章|节|篇)([ \u3000]*)',1,'chapter'),
    (rf'([{CN}]+)(、|．)([ \u3000]*)',1,'cn'),
    (rf'([（(])([{CN}]+)([）)])([ \u3000]*)',2,'cn_wrap'),
    (r'([（(])(\d+)([）)])([ \u3000]*)',3,'wrapped'),
    (r'(\d+(?:[.．]\d+){1,2})([、]?[ \u3000]+|、|(?=[一-鿿]))',0,'decimal'),
    (r'(\d+)([、.．][ \u3000]*|[ \u3000]+)(?!\d)',1,'digit')
]
DIM=re.compile(r'^(?:[+-]?\d+(?:[.．]\d+)?\s*(?:g|[kcmμ]?m|[kM]?Pa|kg|s|[%％°度])(?:\b|[，。； ]|[一-鿿])|(?:GB|JGJ|ISO)\s*[\d/T])',re.I)
PROTECTED=re.compile(r'^(?:目\s*录|摘\s*要|abstract|参考文献|附录|致谢|关键词|学号|作者|姓名|班级|专业|指导教师|签名|日期|学校|单位[:：])',re.I)


def marker(text):
    """Parse only anchored markers. A technical numeral is never sufficient evidence of a title."""
    s=text.strip()
    if re.match(r'^(?:[0０]\d*(?:[.．、\s]|$)|\d{4,}(?:[.．、\s]|$)|\d+[.．][0０]\d+(?:\s|$))',s):
        return None
    if not s or DIM.match(s) or len(s)>100 or re.search(r'[。；！？;!?]$',s):
        return None
    for pat,level,kind in RULES:
        m=re.match(pat,s)
        if not m:continue
        rest=s[m.end():]
        if not rest or re.match(r'[.．\d%％°℃/≤≥±=+−-]',rest):return None
        if kind=='chapter' and m[2]=='节':level=2
        if kind=='decimal':level=1+len(re.findall('[.．]',m[1]))
        raw=m[0]
        fmt='chineseCounting' if re.search('['+CN+']',raw) else 'decimal'
        series=re.findall('['+CN+']+|[0-9０-９]+',raw)
        ids=iter(range(level-len(series)+1,level+1))
        pattern=re.sub('['+CN+']+|[0-9０-９]+',lambda z:'%'+str(next(ids)),raw)
        return dict(role='h'+str(level),prefix=text[:len(text)-len(text.lstrip())]+raw,
                    spec=fmt+'='+pattern,syntax=kind,number=series[-1])
    return None


def voted(options):
    grouped=defaultdict(list)
    for i,opt in options:
        grouped[encode(opt)].append(i)
    ranking=sorted(grouped.items(),key=lambda item:-len(item[1]))
    if not ranking:return None,[],False
    best,ids=ranking[0]
    return json.loads(best),[{'value':json.loads(val),'count':len(idx),'examples':idx[:8]} for val,idx in ranking],len(ids)*5>=len(options)*3


def theme_info(path):
    with ZipFile(path) as z:
        name=next((n for n in z.namelist() if re.fullmatch('word/theme/theme[0-9]+.xml',n)),None)
        if not name:return {},None
        root=read_xml(z,name)
        mapping={}
        for family in ('major','minor'):
            base=root.find('.//{*}'+family+'Font')
            if base is None:continue
            for el in base:
                if L.local(el.tag)=='latin':
                    for k in ('Ascii','HAnsi'):mapping[family+k]=el.get('typeface','')
                elif L.local(el.tag)=='ea' and el.get('typeface'):
                    mapping[family+'EastAsia']=el.get('typeface')
        return mapping,fingerprint(z.read(name).hex())


def effective(d,p,theme):
    pp,rp,number=L.profile(d,p)
    pp={k:v for k,v in pp.items() if k in L.PARA}
    # Sample the dominant Chinese and Latin text independently on mixed-font lines.
    fonts=rp.get('rFonts',{})
    for slot,reg in [('eastAsia','[一-鿿]'),('ascii','[A-Za-z0-9]'),('hAnsi','[A-Za-z0-9]')]:
        options=Counter()
        key=slot+'Theme'
        for r in L.plain_runs(p):
            if r._r.rPr is None:continue
            fr=r._r.rPr.find(W+'rFonts')
            if fr is None:continue
            weight=len(re.findall(reg,r.text))
            if weight and fr.get(W+slot) and not fr.get(W+key):
                options[fr.get(W+slot)]+=weight
        if options:
            fonts[slot]=options.most_common(1)[0][0]
            fonts.pop(key,None)
        if theme.get(fonts.get(key)):
            fonts[slot]=theme[fonts.pop(key)]
    if fonts:rp['rFonts']=fonts
    return pp,rp,number


def classify(p,m,outline,num):
    s=p.text.strip()
    name=p.style.name if p.style is not None else ''
    if not s:return None,'empty_or_object'
    if p._p.xpath('.//w:instrText|.//w:fldChar|.//w:fldSimple|.//w:drawing|.//w:pict|.//w:object|.//m:oMath|.//w:sdt'):
        return None,'field_or_object'
    if SKIP.search(name) or PROTECTED.match(s) or re.match(r'^(?:续\s*)?(?:图|表|Table|Fig(?:ure)?\.?)\s*\d',s,re.I):
        return None,'reserved_region'
    style=re.fullmatch(r'(?:heading|标题)\s*([1-3])',name,re.I)
    role='h'+style[1] if style else None
    if not role:
        role=next((k for k in TITLES if name.startswith('套版·'+L.ROLES[k])),None)
    if outline in ('0','1','2'):
        by_outline='h'+str(int(outline)+1)
        if role and by_outline!=role:return None,'level_conflict'
        role=by_outline
    if role:
        if not m and re.match(r'^(?:\d{4,}\b|\d+[.．]\d+)',s):
            return None,'heading_looks_like_prose'
        if len(s)>100 or re.search(r'[。；!?！？]$',s) or DIM.match(s):return None,'heading_looks_like_prose'
        if m and m['role']!=role:
            if m['syntax'] in ('decimal','chapter','cn'):return None,'level_conflict'
        return role,'heading_style'
    if num.get('numId','0')!='0':return None,'other_list'
    if m and m['syntax']=='chapter':return m['role'],'chapter_marker'
    if m:return None,'possible_title_or_list'
    if p.alignment in (WD_ALIGN_PARAGRAPH.CENTER,WD_ALIGN_PARAGRAPH.RIGHT) or p._p.xpath('./w:pPr/w:sectPr'):
        return None,'special_alignment_or_section'
    if not PROSE.fullmatch(name):return None,'other_style'
    if re.match(r'^(?:\[\d+\]|[（(]?\d+[）)]|[•●◆]|[a-zA-Z][.)])',s):return None,'other_list'
    if len(s)<16 and not re.search(r'[，。；,;!?！？]$',s) and not re.match(r'^(?:正文|段落|内容|本段|body\b)',s,re.I):
        return None,'short_unclassified'
    return 'body','prose'


def rows_for(d,theme,overrides):
    nums=L.numbering(d)
    rows=[]
    for i,p in enumerate(d.paragraphs):
        pp,rp,num=effective(d,p,theme)
        m=marker(p.text)
        outline=next((n.get(W+'val') for el in [p._p]+list(L.chain(p.style))
                      for n in el.xpath('./w:pPr/w:outlineLvl')),None)
        role,reason=classify(p,m,outline,num)
        if i in overrides:
            if not p.text.strip():raise ValueError(f'Cannot assign an empty paragraph at {i}')
            role=overrides[i]
            reason='explicit'
        if m and role in TITLES and m['syntax'] in ('digit','cn_wrap','wrapped'):
            # The same punctuation can occur at different levels; use a corroborated style.
            m=dict(m,role=role,spec=re.sub(r'%[1-3]','%'+role[1],m['spec']))
        native=None
        if role in TITLES and num.get('numId','0')!='0':
            index=str(TITLES.index(role))
            lv=nums.get(num['numId'],{}).get(num.get('ilvl',index),{})
            if (lv.get('numFmt') and lv.get('lvlText') and not any(k in lv for k in ('lvlRestart','startOverride','isLgl'))
                and lv.get('start','1')=='1' and lv.get('suff','tab') in ('nothing','space')):
                native=lv['numFmt']+'='+lv['lvlText']+(' ' if lv.get('suff')=='space' else '')
            else:native='unsupported'
        rows.append(dict(index=i,role=role,reason=reason,style=p.style.name if p.style else '',
                         text=p.text[:90],anchor=fingerprint(p.text),mark=m,number=num,native=native,
                         pPr=pp,rPr=rp))
    # Repeated plain chapter markers help distinguish them from enumerated body items.
    counts=Counter(x['mark']['spec'] for x in rows if x['mark'] and x['reason'] in ('possible_title_or_list','heading_style'))
    has_h1=any(x['role']=='h1' for x in rows)
    for r in rows:
        if r['reason']!='possible_title_or_list':continue
        m=r['mark']
        if (counts[m['spec']]>=2 and m['syntax'] in ('cn','decimal') and len(r['text'])<46
            and not re.search('[，,:：]',r['text']) and
            (m['syntax']=='cn' or has_h1)):
            r['role']=m['role']
            r['reason']='repeated_marker'
    return rows


def summarize(rows,role):
    sel=[r for r in rows if r['role']==role]
    result={'count':len(sel),'indexes':[r['index'] for r in sel],'pPr':{},'rPr':{},
            'conflicts':[],'variations':{},'outliers':[]}
    if not sel:return result
    for section in ('pPr','rPr'):
        for key in sorted({key for r in sel for key in r[section]}):
            # Vote by individual property, keeping mutually exclusive font slots and spacing groups intact.
            items=[(r['index'],r[section].get(key)) for r in sel]
            winner,dist,ok=voted(items)
            path=section+'.'+key
            if len(dist)>1:result['variations'][path]=dist
            if not ok:
                result['conflicts'].append(path)
            elif winner is not None:result[section][key]=winner
            if ok:
                for i,val in items:
                    if val!=winner:result['outliers'].append({'index':i,'property':path,'found':val,'expected':winner})
    if role in TITLES:
        options=[(r['index'],r['native'] or (r['mark'] or {}).get('spec')) for r in sel]
        spec,dist,ok=voted(options)
        result['numbering']={'winner':spec,'distribution':dist,'stable':ok}
    return result


def assignments(values,total):
    mapping={}
    for v in values:
        role,seq=v.split('=',1)
        if role not in (*L.ROLES,'skip'):raise ValueError('Unknown role: '+role)
        _,_,ids=L.parse_rule('body:0='+seq,total)
        for idx in ids:
            if idx in mapping:raise ValueError('Overlapping assignment '+str(idx))
            mapping[idx]=None if role=='skip' else role
    return mapping


def summarize_file(path,values):
    d=L.document(path)
    theme,sign=theme_info(path)
    overrides=assignments(values,len(d.paragraphs))
    rows=rows_for(d,theme,overrides)
    return dict(sha256=digest(path),theme=sign,sections=len(d.sections),
                roles={k:summarize(rows,k) for k in L.ROLES if any(r['role']==k for r in rows)},
                rows=rows)


def make_plan(source,template=None,assign=(),sample=(),only=(),levels=None,convert=False,picks=(),keep_numbering=False):
    if keep_numbering and (levels or convert):raise ValueError('Do not combine --keep-numbering with renumbering.')
    target=summarize_file(source,assign)
    ref=summarize_file(template,sample) if template else target
    if sample and not template:raise ValueError('Use --assign for source roles without a template')
    selected=only or list(target['roles'])
    choices={k:[] for k in selected}
    for key,v in assignments(picks,len(ref['rows'])).items():
        if not v or v not in selected:raise ValueError('Choose a valid selected role')
        choices[v].append(key)
    plan=dict(schema=SCHEMA,source=target,template=ref if template else None,
              rules={},mapping={},review=[],skipped=[],levels=None,prefixes={})
    review=plan['review']
    chosen={}
    for role in selected:
        if role not in target['roles']:
            review.append(dict(role=role,issue='no_target',blocking=True))
            continue
        info=ref['roles'].get(role)
        origin='template' if template else 'source'
        if choices[role]:
            picked=[dict(ref['rows'][i],role=role) for i in choices[role]]
            if any(not x['text'].strip() for x in picked):raise ValueError('Empty sample')
            info=summarize(picked,role)
            origin='picked'
        if not info and template and target['roles'][role]['count']>=2:
            info=target['roles'][role]
            origin='source'
            review.append(dict(role=role,issue='missing_template_role_verify_local_consensus'))
        if not info or info['conflicts'] or (origin=='source' and info['count']<2):
            review.append(dict(role=role,issue='unresolved_rule',conflicts=(info or {}).get('conflicts',[]),blocking=True))
            continue
        if info['count']==1 and origin=='template':
            review.append(dict(role=role,issue='single_template_sample',index=info['indexes'][0]))
        if origin!='source' and ref['theme']!=target['theme'] and any('theme' in k.lower() for item in info['rPr'].values() for k in item):
            review.append(dict(role=role,issue='theme_differs_check_in_word'))
        chosen[role]=info
        plan['rules'][role]=dict(origin=origin,indexes=info['indexes'],pPr=info['pPr'],rPr=info['rPr'])
    for row in target['rows']:
        if row['role'] in chosen:
            plan['mapping'][str(row['index'])]=row['role']
        elif row['role'] is None:
            plan['skipped'].append({k:row[k] for k in ('index','reason','text')})
            if row['reason'] in ('level_conflict','heading_looks_like_prose','possible_title_or_list','short_unclassified','special_alignment_or_section','other_style'):
                review.append(dict(index=row['index'],issue=row['reason']))
    hs=[k for k in TITLES if k in chosen]
    if levels and hs!=list(TITLES[:len(L.parse_levels(levels))]):
        raise ValueError('Numbering levels must match the resolved heading roles.')
    if hs and not levels and not keep_numbering:
        rules=[chosen[k]['numbering'] for k in hs]
        if any(any(item['value'] for item in rule['distribution']) for rule in rules):
            valid=(hs==list(TITLES[:len(hs)]) and
                   all(a['stable'] and a['winner'] and a['winner']!='unsupported' for a in rules))
            if valid:
                proposal='|'.join(a['winner'] for a in rules)
                try:
                    L.parse_levels(proposal)
                    levels=proposal
                except ValueError:valid=False
            if not valid:review.append(dict(issue='unresolved_heading_scheme',blocking=True))
        elif any(row['role'] in hs and (row['mark'] or row['native']) for row in target['rows']):
            review.append(dict(issue='source_numbering_preserved_check_template'))
    plan['levels']=levels
    if levels:
        for row in target['rows']:
            if row['role'] not in hs:continue
            i=str(row['index'])
            mark=row['mark']
            if mark:
                if convert and (mark['role']==row['role'] or row['reason']=='explicit'):
                    plan['prefixes'][i]=mark['prefix']
                else:
                    review.append(dict(issue='review_typed_heading_prefix',index=int(i),prefix=mark['prefix'],blocking=True))
            if row['reason']=='repeated_marker':
                review.append(dict(index=int(i),issue='inferred_from_repeated_prefix'))
    if not plan['mapping']:review.append(dict(issue='no_reliable_mapping',blocking=True))
    plan['state']='review' if any(r.get('blocking') for r in review) else 'applicable'
    return plan


def load_plan(file,source):
    plan=json.loads(Path(file).read_text('utf-8-sig'))
    if plan.get('schema')!=SCHEMA or plan['source']['sha256']!=digest(source):
        raise ValueError('Wrong plan or changed source. Regenerate against the saved document.')
    if plan.get('state')!='applicable' or any(r.get('blocking') for r in plan['review']):
        raise ValueError('Resolve conflicts in the summary and regenerate the plan.')
    mapping={int(k):v for k,v in plan['mapping'].items()}
    formats={key:(entry['pPr'],entry['rPr'],{}) for key,entry in plan['rules'].items()}
    if not mapping or set(mapping.values())!=set(formats) or not set(formats)<=set(L.ROLES):
        raise ValueError('Inconsistent plan roles')
    prefixes={int(k):v for k,v in plan['prefixes'].items()}
    rows=plan['source']['rows']
    for i,role in mapping.items():
        if i<0 or i>=len(rows) or rows[i]['role']!=role:raise ValueError('Invalid paragraph role')
    for i,prefix in prefixes.items():
        if not plan['levels'] or mapping.get(i) not in TITLES or prefix!=(rows[i]['mark'] or {}).get('prefix'):
            raise ValueError('Unverified typed prefix')
    return plan,mapping,formats,prefixes


def apply(source,plan_file,output,template=None):
    plan,mapping,formats,prefixes=load_plan(plan_file,source)
    if plan['template'] and (not template or digest(template)!=plan['template']['sha256']):
        raise ValueError('Supply the same saved template used by the plan.')
    d=L.document(source,True)
    ps=d.paragraphs
    for i in mapping:
        if fingerprint(ps[i].text)!=plan['source']['rows'][i]['anchor']:
            raise ValueError('Paragraph anchor changed at '+str(i))
        if i in prefixes and (marker(ps[i].text) or {}).get('prefix')!=prefixes[i]:
            raise ValueError('Typed prefix changed at '+str(i))
    receipt=Path(str(output)+'.format.json')
    if receipt.exists():raise FileExistsError(receipt)
    L.render(d,mapping,formats,plan['levels'],prefixes)
    L.save_checked(d,source,output,mapping,formats,plan['levels'],prefixes)
    with receipt.open('x',encoding='utf8') as file:
        json.dump(dict(plan=str(Path(plan_file).resolve()),plan_sha256=digest(plan_file),
                       source_sha256=plan['source']['sha256']),file,ensure_ascii=False,indent=2)


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    cmds=ap.add_subparsers(dest='cmd',required=True)
    s=cmds.add_parser('summarize')
    a=cmds.add_parser('apply')
    for c in (s,a):
        c.add_argument('source',type=Path)
        c.add_argument('plan',type=Path)
        c.add_argument('--template',type=Path)
    for flag in ('assign','sample','pick'):
        s.add_argument('--'+flag,action='append',default=[],metavar='ROLE=ID[,ID-ID]')
    s.add_argument('--only',action='append',choices=list(L.ROLES))
    s.add_argument('--levels')
    s.add_argument('--convert-prefixes',action='store_true')
    s.add_argument('--keep-numbering',action='store_true',help='Apply font and paragraph styles without converting heading numbers')
    a.add_argument('output',type=Path)
    args=ap.parse_args()
    from check_update import require_supported
    require_supported()
    try:
        if args.cmd=='apply':
            apply(args.source,args.plan,args.output,args.template)
            return
        plan=make_plan(args.source,args.template,args.assign,args.sample,args.only,args.levels,args.convert_prefixes,args.pick,args.keep_numbering)
        with args.plan.open('x',encoding='utf-8') as f:json.dump(plan,f,ensure_ascii=False,indent=2)
        print(plan['state'],len(plan['mapping']),'paragraphs',len(plan['review']),'review items')
        for k,v in plan['rules'].items():
            print(k,v['origin'],len(v['indexes']),v['rPr'].get('rFonts'),v['rPr'].get('sz'),v['pPr'].get('spacing'))
        for x in plan['review'][:10]:print(x)
        if plan['state']!='applicable':sys.exit(3)
    except (ValueError,OSError,KeyError,IndexError) as e:ap.error(str(e))


if __name__=='__main__':main()
