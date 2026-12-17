"""Create a private task directory. Publish only reviewed files against an unchanged source."""
import argparse
from datetime import datetime
from hashlib import sha256
import json
import os
from pathlib import Path
import sys
if __name__ == '__main__':
    sys.path.insert(0, str(Path(__file__).resolve().parent))
import shutil
import tempfile
from zipfile import ZipFile

def digest(p):
    h=sha256()
    with p.open('rb') as f:
        for buf in iter(lambda:f.read(1024*1024),b''):h.update(buf)
    return h.hexdigest()

def check(p):
    ext=p.suffix.lower()
    if ext not in ('.docx','.doc') or p.name.startswith('~$'): raise ValueError('Expected an actual DOCX or DOC file.')
    with p.open('rb') as f:header=f.read(8)
    if ext=='.doc':
        if header!=bytes.fromhex('D0CF11E0A1B11AE1'):raise ValueError('Not a binary Office file. Verify the file format.')
    elif header.startswith(b'PK\x03\x04'):
        with ZipFile(p) as z:
            if 'word/document.xml' not in z.namelist() or z.testzip():raise ValueError('Incomplete DOCX.')
    else:raise ValueError('DOCX is encrypted or mislabeled.')

def start(a):
    src=a.source.resolve(strict=True)
    paths={'source':src}
    if a.template:
        paths['template']=a.template.resolve(strict=True)
        if paths['template'].samefile(src):raise ValueError('Source and template are the same file.')
    for p in paths.values():check(p)
    root=(a.work or src.parent/'.work').resolve()
    root.mkdir(parents=True,exist_ok=True)
    folder=Path(tempfile.mkdtemp(prefix=datetime.now().strftime('word-%Y%m%d-%H%M%S-'),dir=root))
    data={}
    for k,p in paths.items():
        sign=digest(p)
        name=k+p.suffix.lower()
        shutil.copyfile(p,folder/name)
        if digest(folder/name)!=sign or digest(p)!=sign:raise ValueError('File changed during staging. Start again.')
        data[k]={'original':str(p),'snapshot':name,'sha256':sign}
    (folder/'inputs.json').write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
    print(folder)

def verify(folder):
    data=json.loads((folder/'inputs.json').read_text(encoding='utf-8'))
    for record in data.values():
        for path in (Path(record['original']),folder/record['snapshot']):
            if digest(path)!=record['sha256']:raise ValueError('Input changed. Rebase on the latest saved version: '+str(path))
    return Path(data['source']['original'])

def qa_check(folder,approved,report,sign):
    evidence=report.resolve(strict=True)
    if evidence.parent!=folder:raise ValueError('Keep the QA report in the current run directory.')
    record=json.loads(evidence.read_text(encoding='utf-8-sig'))
    inputs=json.loads((folder/'inputs.json').read_text(encoding='utf-8'))
    if (record.get('schema')!='rush-qa-1' or record.get('status')!='passed' or record.get('errors')!=[]
        or not record.get('checked',{}).get('source_records') or not record['checked'].get('candidate_records')
        or record.get('source_sha256')!=inputs['source']['sha256'] or record.get('candidate_sha256')!=sign
        or Path(record.get('candidate','')).resolve()!=approved):
        raise ValueError('Missing, failed or stale QA. Verify the final candidate against the original snapshot.')
    if record.get('template_sha256') and inputs.get('template') and inputs['template']['original'].lower().endswith('.docx'):
        if record['template_sha256']!=inputs['template']['sha256']:raise ValueError('Wrong template for this run.')
    for path,h in record['evidence'].items():
        if digest(Path(path))!=h:raise ValueError('QA evidence changed. Recheck the candidate.')
    if digest(approved)!=sign:raise ValueError('Candidate changed since verification.')


def deliver(a):
    folder=a.folder.resolve(strict=True)
    src=verify(folder)
    approved=a.candidate.resolve(strict=True)
    if approved.parent!=folder or approved.stem.lower() in ('source','template'):
        raise ValueError('Place the reviewed candidate directly inside this run directory under a fresh name.')
    check(approved)
    target=(a.replace or a.new).absolute()
    if approved.suffix.lower()!=target.suffix.lower():raise ValueError('A rename does not convert file formats.')
    if a.replace:
        if target!=src or target.is_symlink() or target.stat().st_nlink!=1:
            raise ValueError('Replacement requires the exact original path, not a link or template.')
    elif target.exists():raise FileExistsError(target)
    sign=digest(approved)
    qa_check(folder,approved,a.report,sign)
    # Stage on the target volume; new-file publication must never replace another file.
    fd,name=tempfile.mkstemp(dir=target.parent,prefix='.word-',suffix='.tmp')
    stage=Path(name)
    try:
        with os.fdopen(fd,'wb') as out, approved.open('rb') as f:
            shutil.copyfileobj(f,out)
            out.flush()
            os.fsync(out.fileno())
        if digest(stage)!=sign:raise ValueError('Staging hash mismatch.')
        verify(folder)
        qa_check(folder,approved,a.report,sign)
        if a.replace:
            names=[target.name,target.name[1:],target.name[2:]]
            if any(target.with_name('~$'+n).exists() for n in names) or target.with_name('.~lock.'+target.name+'#').exists():
                raise ValueError('Office owner file found. Keep candidate in work directory and check unsaved edits.')
            if not os.access(target,os.W_OK):raise PermissionError(target)
            shutil.copymode(target,stage)
            if os.name=='nt':
                import ctypes
                replace=ctypes.WinDLL('kernel32',use_last_error=True).ReplaceFileW
                replace.argtypes=[ctypes.c_wchar_p]*3+[ctypes.c_uint32,ctypes.c_void_p,ctypes.c_void_p]
                if not replace(str(target),str(stage),None,0,None,None):raise ctypes.WinError(ctypes.get_last_error())
            else:os.replace(stage,target)
        elif os.name=='nt':os.rename(stage,target)
        else:os.link(stage,target)
        if digest(target)!=sign:raise ValueError('Destination changed after publication. Recheck it; snapshot retained.')
        print(target)
    finally:
        stage.unlink(missing_ok=True)

if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__)
    sub=ap.add_subparsers(required=True)
    s=sub.add_parser('start')
    s.add_argument('source',type=Path)
    s.add_argument('--template',type=Path)
    s.add_argument('--work',type=Path,help='Work directory root, default .work beside source')
    s.set_defaults(func=start)
    d=sub.add_parser('deliver')
    d.add_argument('folder',type=Path)
    d.add_argument('candidate',type=Path)
    d.add_argument('--report',required=True,type=Path,help='Passing saved-file report from verify.py in this run folder')
    mode=d.add_mutually_exclusive_group(required=True)
    mode.add_argument('--new',type=Path)
    mode.add_argument('--replace',type=Path,help='Exact source path, only for explicitly requested in-place edits.')
    d.set_defaults(func=deliver)
    args=ap.parse_args()
    from check_update import require_supported
    require_supported()
    try:args.func(args)
    except (ValueError,OSError) as e:ap.error(str(e))
