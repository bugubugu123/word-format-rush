"""Render a Word-exported PDF and flag visual and text differences vs a baseline."""
import argparse
import json
import re
from pathlib import Path
import sys
if __name__ == '__main__':
    sys.path.insert(0, str(Path(__file__).resolve().parent))


def load_renderer():
    global Image, ImageChops, pdf, engine, open_pdf
    try:
        from PIL import Image, ImageChops
    except ImportError as exc:
        raise SystemExit('PDF preview requires Pillow.') from exc
    try:
        import pypdfium2 as pdf
        engine='pypdfium2'
        open_pdf=pdf.PdfDocument
    except ImportError:
        try:
            import pymupdf as pdf
        except ImportError as exc:
            raise SystemExit('PDF preview requires Pillow and either pypdfium2 or PyMuPDF.') from exc
        engine='PyMuPDF'
        open_pdf=pdf.open


def page(doc,i,dpi):
    p=doc[i]
    if engine=='PyMuPDF':
        pix=p.get_pixmap(dpi=dpi,colorspace=pdf.csRGB,alpha=False)
        return Image.frombytes('RGB',(pix.width,pix.height),pix.samples),p.get_text('text')
    txt=p.get_textpage()
    try:
        text=txt.get_text_bounded()
        bitmap=p.render(scale=dpi/72)
        try: image=bitmap.to_pil().convert('RGB')
        finally: bitmap.close()
        return image,text
    finally:
        txt.close()
        p.close()

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('pdf',type=Path)
    ap.add_argument('folder',type=Path,help='Fresh work directory for page PNGs and report')
    ap.add_argument('--before',type=Path,help='Earlier PDF from the same layout engine')
    ap.add_argument('--dpi',type=int,default=110)
    a=ap.parse_args()
    from check_update import require_supported
    require_supported()
    if not 50<=a.dpi<=300:ap.error('DPI must be between 50 and 300.')
    load_renderer()
    doc=open_pdf(a.pdf)
    prev=open_pdf(a.before) if a.before else None
    a.folder.mkdir(parents=True,exist_ok=False)
    report={'renderer':engine,'dpi':a.dpi,'pages':len(doc),'before':len(prev) if prev is not None else None,'items':[]}
    changed=[]; text_change=[]; inspect=[]
    for i in range(len(doc)):
        image,text=page(doc,i,a.dpi)
        n=i+1
        image.save(a.folder/f'page-{n}.png')
        item={'page':n,'size':image.size,'chars':len(text),'review':[]}
        norm=lambda v:re.sub(r'\s+','',v)
        if re.search(r'错误[!！]|未找到引用源|未定义书签|Error!|Reference source not found|Bookmark not defined|�',text,re.I):
            item['review'].append('field_error_or_replacement_character')
        if not norm(text):item['review'].append('image_only_or_empty')
        if prev is not None:
            if i>=len(prev):
                item['review'].append('added_page')
                changed.append(n)
            else:
                old,s=page(prev,i,a.dpi)
                item['same_text_ignoring_space']=norm(s)==norm(text)
                if not item['same_text_ignoring_space']:text_change.append(n)
                if image.size!=old.size:
                    item['review'].append('page_size_changed')
                    changed.append(n)
                else:
                    diff=ImageChops.difference(old,image)
                    box=diff.getbbox()
                    if box:
                        changed.append(n)
                        item['pixel_bounds']=box
                        diff.save(a.folder/f'diff-{n}.png')
        if item['review']:inspect.append(n)
        report['items'].append(item)
    if prev is not None:
        report['missing_pages']=list(range(len(doc)+1,len(prev)+1))
        print('Pages before/after:',len(prev),len(doc),'changed/new:',changed,'missing:',report['missing_pages'])
        print('Text differs on common pages (whitespace ignored):',text_change)
        prev.close()
    print('Rendered pages:',len(doc),'check errors or image-only pages:',inspect)
    doc.close()
    (a.folder/'report.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
if __name__=='__main__':main()
