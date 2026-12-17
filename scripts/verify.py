"""Saved-file QA. Pin a decision to both files. No broad text / numerical exceptions."""
import argparse
import re
import json
from pathlib import Path
import sys
from collections import Counter
from zipfile import BadZipFile
if __name__=='__main__':sys.path.insert(0,str(Path(__file__).resolve().parent))
from docx import Document
import audit
import format_plan as planning
import layout
from integrity import digest,snapshot,deltas,encode,fingerprint

SCHEMA='rush-qa-1'


def read(path):
    return json.loads(Path(path).read_text('utf-8-sig'))


def as_docx(path,receipt,evidence):
    if path.suffix.lower()=='.docx':
        if receipt:raise ValueError('Do not use a DOC receipt with a DOCX input')
        return path
    if path.suffix.lower()!='.doc' or not receipt:
        raise ValueError('Use word.ps1 to reopen the actual DOC, export a DOCX and provide its -Receipt')
    record=read(receipt)
    if record.get('schema')!='rush-word-1' or record.get('source_sha256')!=digest(path) or record.get('format') not in (12,16,24):
        raise ValueError('DOC receipt does not match the actual file or conversion format')
    docx=Path(record['output'])
    if docx.suffix.lower()!='.docx' or digest(docx)!=record['output_sha256'] or record.get('refresh') is not False:
        raise ValueError('Use an unchanged Word DOCX roundtrip without field refresh')
    evidence.extend([receipt,docx])
    return docx


def check_grid(grids,expected,errors):
    checked=set()
    if not isinstance(expected,dict):raise ValueError('tables must be a mapping of part/table path to string matrix')
    for table,matrix in expected.items():
        if (not isinstance(matrix,list) or not matrix or
            not all(isinstance(row,list) and len(row)>0 and len(row)==len(matrix[0]) and
                    all(v is None or isinstance(v,str) for v in row) for row in matrix)):
            raise ValueError('Expected a rectangular grid of literal strings and null merge slots: '+table)
        actual=grids.get(table)
        if actual is None:
            errors.append(dict(issue='missing_expected_table',path=table))
            continue
        if [len(row) for row in actual]!=[len(row) for row in matrix]:
            errors.append(dict(issue='table_dimensions',path=table,expected=[len(r) for r in matrix],actual=[len(r) for r in actual]))
        for i,row in enumerate(matrix):
            for j,want in enumerate(row):
                if i<len(actual) and j<len(actual[i]) and actual[i][j]!=want:
                    errors.append(dict(issue='cell_mismatch',path=f'{table}/R{i+1}/C{j+1}',expected=want,actual=actual[i][j]))
        checked.add(table)
    return checked


def human_review(path,source_hash,candidate_hash):
    if not path:return {}
    review=read(path)
    if (review.get('source_sha256')!=source_hash or review.get('candidate_sha256')!=candidate_hash):
        raise ValueError('Review is for a different source or candidate')
    records={}
    for item in review['decisions']:
        key=item['id']
        if key in records or not isinstance(item.get('reason'),str) or not item['reason'].strip():
            raise ValueError('Each reviewed finding needs a unique id and a specific reason')
        records[key]=item
    return records


def run(source,candidate,plan_file=None,expect=None,review=None,source_receipt=None,candidate_receipt=None,
        check_numbers=False,require_ocr=False):
    source,candidate=Path(source).resolve(strict=True),Path(candidate).resolve(strict=True)
    source_hash,candidate_hash=digest(source),digest(candidate)
    receipt=Path(str(candidate)+'.format.json')
    if receipt.is_file():
        meta=read(receipt)
        if meta['source_sha256']==source_hash:
            plan_file=Path(plan_file or meta['plan'])
            if digest(plan_file)!=meta['plan_sha256']:raise ValueError('Format plan changed after application')
    files=[Path(x).resolve(strict=True) for x in (plan_file,expect,review,source_receipt,candidate_receipt) if x]
    if receipt.is_file():files.append(receipt)
    a=as_docx(source,source_receipt,files)
    b=as_docx(candidate,candidate_receipt,files)
    signs={str(x):digest(x) for x in files}
    approved=human_review(review,source_hash,candidate_hash)
    errors=[]
    issues=[]
    def finding(category,item):
        key=fingerprint([category,item])
        entry=dict(id=key,category=category,**item)
        decision=approved.pop(key,None)
        if decision:
            if category=='content' and (item.get('old_numbers') or item.get('new_numbers')):
                if decision.get('expected_numbers')!=item.get('new_numbers',[]):
                    errors.append(dict(issue='independent_numeric_readback_required',path=item['path']))
            entry['reason']=decision['reason']
            if 'expected_numbers' in decision:entry['expected_numbers']=decision['expected_numbers']
        else:
            errors.append({'issue':'unreviewed_'+category,'id':key,'path':item.get('path',item.get('index',item.get('p')))})
        issues.append(entry)
    prefixes={}
    plan=None
    if plan_file:
        plan,mapping,formats,prefixes=planning.load_plan(plan_file,a)
        target=Document(b)
        errors.extend(layout.check_format(target,mapping,formats,plan['levels']))
        for r in plan['review']:
            finding('scope',r)
        # Verify the full text hash of every mapped paragraph before using its planned prefix.
        ps=Document(a).paragraphs
        for i in mapping:
            raw=ps[i].text
            if fingerprint(raw)!=plan['source']['rows'][i]['anchor']:
                raise ValueError('Invalid paragraph anchor')
            if i in prefixes and (planning.marker(raw) or {}).get('prefix')!=prefixes[i]:
                raise ValueError('Invalid heading marker')
    old,old_grids=snapshot(a,prefixes)
    new,new_grids=snapshot(b)
    conversion_notes=[]
    tail_key='word/document.xml#order'
    order=old.get(tail_key,[])
    # Word requires a final paragraph after a last table. No text, fields, or objects may be added.
    if (candidate_receipt and order[-1:]==['T'] and new.get(tail_key)==order+['P']):
        tail='word/document.xml/P'+str(order.count('P')+1)
        if tail not in old and new.get(tail)=={'runs':[],'objects':[]}:
            conversion_notes.append(dict(issue='word_added_empty_paragraph_after_final_table',path=tail))
            old[tail_key]=new[tail_key]
            old[tail]=new[tail]
    verify_input=read(expect) if expect else {}
    expected=verify_input.get('tables',{})
    if expect and verify_input.get('source_sha256')!=source_hash:
        raise ValueError('Expected data must identify this source snapshot')
    checked=check_grid(new_grids,expected,errors)
    # A separately transcribed, exactly matching NEW grid is one scoped decision.
    # Never mask existing cells, drawings, equations, links, or deletions.
    matched={key for key in checked if key not in old_grids and new_grids.get(key)==expected[key]}
    covered=0
    for change in deltas(old,new):
        key=change['path']
        after=change['after']
        grid=next((t for t in matched if key==t+'#table' or
                   re.fullmatch(re.escape(t)+r'/R\d+/C\d+(?:#cell|/P\d+)',key)),None)
        if (grid and change['before'] is None and isinstance(after,dict) and
            (key.endswith(('#table','#cell')) or
             ('runs' in after and not after['objects'] and all(r[0]=='t' for r in after['runs'])))):
            covered+=1
        else:finding('content',change)
    for key in sorted(new_grids.keys()-old_grids.keys()-checked):
        errors.append(dict(issue='new_table_needs_independent_matrix',path=key))
    if require_ocr and not checked:
        errors.append(dict(issue='no_independent_table_transcription'))
    if expect:
        if not verify_input.get('evidence','').strip() or not expected:
            raise ValueError('State the source image/page and provide the independently reviewed grid')
        for name in verify_input.get('image_sha256',[]):
            if name not in old.values() and not any(digest(Path(x))==name for x in verify_input.get('attachments',[])):
                raise ValueError('Referenced image not present in the baseline or supplied attachments')
        for x in verify_input.get('attachments',[]):
            x=Path(x).resolve(strict=True)
            signs[str(x)]=digest(x)
    before=audit.audit(a,None)
    after=audit.audit(b,None)
    inherited=[]
    seen=Counter(encode(w) for w in before['warnings'])
    for item in after['warnings']:
        k=encode(item)
        if seen[k] and not check_numbers:
            inherited.append(item)
            seen[k]-=1
        else:finding('audit',item)
    if check_numbers:
        for item in after['review']:finding('caption_candidate',item)
    if approved:errors.append(dict(issue='unused_review_decisions',ids=sorted(approved)))
    if (digest(source)!=source_hash or digest(candidate)!=candidate_hash or
        any(digest(Path(name))!=sign for name,sign in signs.items())):
        raise ValueError('An input changed while running verification')
    return dict(schema=SCHEMA,status='blocked' if errors else 'passed',source_sha256=source_hash,
                candidate_sha256=candidate_hash,source=str(source),candidate=str(candidate),
                evidence=signs,plan_sha256=signs[str(Path(plan_file).resolve())] if plan_file else None,
                template_sha256=plan['template']['sha256'] if plan and plan['template'] else None,
                checked=dict(source_records=len(old),candidate_records=len(new),
                             mapped_paragraphs=len(plan['mapping']) if plan else 0,
                             tables=len(new_grids),expected_tables=sorted(checked),
                             matrix_covered_records=covered,expected_cells=sum(len(r) for v in expected.values() for r in v),
                             reviewed_prefixes=prefixes,number_audit='all' if check_numbers else 'new_only',
                             doc_roundtrip=bool(source_receipt or candidate_receipt),visual_check='separate'),
                before={k:len(before[k]) for k in ('equations','images','captions','fields','tables')},
                after={k:len(after[k]) for k in ('equations','images','captions','fields','tables')},
                conversion_notes=conversion_notes,inherited_warnings=inherited,findings=issues,errors=errors)


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source',type=Path)
    ap.add_argument('candidate',type=Path)
    ap.add_argument('--report',type=Path,required=True)
    for flag in ('plan','expect','review','source-receipt','candidate-receipt'):
        ap.add_argument('--'+flag,type=Path)
    ap.add_argument('--check-numbers',action='store_true')
    ap.add_argument('--require-ocr',action='store_true',help='Require independent original-image transcription for reconstructed tables')
    a=ap.parse_args()
    from check_update import require_supported
    require_supported()
    try:
        out=run(a.source,a.candidate,a.plan,a.expect,a.review,a.source_receipt,a.candidate_receipt,a.check_numbers,a.require_ocr)
        with a.report.open('x',encoding='utf8') as f:json.dump(out,f,ensure_ascii=False,indent=2)
        print(out['status'],'errors',len(out['errors']),'inherited warnings',len(out['inherited_warnings']),'report',a.report)
        for item in out['errors'][:5]:print(item)
        if out['status']!='passed':sys.exit(3)
    except (ValueError,OSError,KeyError,IndexError,TypeError,BadZipFile) as exc:
        ap.error(str(exc))


if __name__=='__main__':main()
