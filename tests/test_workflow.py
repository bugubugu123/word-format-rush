"""Offline behavioural regressions. Only synthetic Word files, no installed sibling skills."""
import contextlib
from io import BytesIO, StringIO
import json
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch
import zipfile
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
import audit
import format_plan as plan
import handoff
import integrity as guard
import layout
import rebuild
import verify


class Job(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        # Windows can give TEMP a short (8.3) alias. Use the exact path recorded by handoff.start.
        self.root=Path(temp.name).resolve(strict=True)
        self.a=self.root/'原稿.docx'
        self.b=self.root/'候选.docx'
        self.t=self.root/'模板.docx'
        self.p=self.root/'计划.json'

    def write(self,path,data):
        path.write_text(json.dumps(data,ensure_ascii=False),encoding='utf8')
        return path

    def make(self):
        for doc,template in ((self.t,True),(self.a,False)):
            d=Document()
            for i,n in enumerate(('一','二' if template else '六','三')):
                d.add_heading(n+'、'+('模板章' if template else '原稿章'),level=1)
                p=d.add_paragraph('正文仅说明设计值 0.20g。')
                run=p.runs[0]
                run.font.name='Times New Roman'
                run.font.size=Pt(12 if template and i else 14)
                run._r.rPr.rFonts.set(qn('w:eastAsia'),'宋体' if template and i else '黑体')
                p.paragraph_format.line_spacing=1.5 if template else 1.0
            d.save(doc)

    def formatted(self):
        self.make()
        data=plan.make_plan(self.a,self.t,convert=True)
        self.write(self.p,data)
        with contextlib.redirect_stdout(StringIO()):
            plan.apply(self.a,self.p,self.b,self.t)
        return data

    def test_pdf_preview_fallback_after_deferred_import(self):
        # Check the optional renderer without requiring a PDF stack in the base test environment.
        import proof
        pixmap = SimpleNamespace(width=1, height=2, samples=b'abcdef')
        mock_page = SimpleNamespace(get_pixmap=lambda **kw: pixmap, get_text=lambda fmt:'0.20g')
        backend = SimpleNamespace(csRGB='RGB',open=lambda path:[mock_page])
        pil = SimpleNamespace(Image=SimpleNamespace(frombytes=lambda mode,size,data:data),ImageChops=object())
        with patch.dict(sys.modules, {'pypdfium2':None, 'pymupdf':backend, 'PIL':pil}):
            proof.load_renderer()
            self.assertEqual(proof.page(proof.open_pdf('test'),0,100),(b'abcdef','0.20g'))

    def test_consensus_and_real_styles(self):
        data=self.formatted()
        self.assertEqual('宋体',data['rules']['body']['rPr']['rFonts']['eastAsia'])
        self.assertEqual('24',data['rules']['body']['rPr']['sz']['val'])
        self.assertEqual('360',data['rules']['body']['pPr']['spacing']['line'])
        self.assertIn('rPr.sz',data['template']['roles']['body']['variations'])
        out=Document(self.b)
        self.assertEqual(out.paragraphs[0].text,'原稿章')
        self.assertEqual(out.paragraphs[1].text,'正文仅说明设计值 0.20g。')
        self.assertEqual(out.paragraphs[1].style.font.size.pt,12)
        self.assertEqual('passed',verify.run(self.a,self.b,self.p)['status'])

    def test_hand_typed_numbers_need_a_decision(self):
        self.make()
        self.assertEqual(plan.make_plan(self.a,self.t)['state'],'review')
        for text in ('0.20g','0.30 g 数据','2026.12.17 发布','2026 年度计划','0.20 安全系数','GB 50011','3.3.1-2 表格','12.45mm'):
            self.assertIsNone(plan.marker(text),text)

    def test_tie_cannot_modify(self):
        d=Document()
        for n in (11,12):d.add_paragraph('正文同一类型。').runs[0].font.size=Pt(n)
        d.save(self.a)
        x=plan.make_plan(self.a)
        self.assertEqual(x['state'],'review')
        self.write(self.p,x)
        with self.assertRaises(ValueError):plan.apply(self.a,self.p,self.b)
        self.assertFalse(self.b.exists())
        self.assertEqual(plan.make_plan(self.a,picks=['body=0'])['state'],'applicable')

    def test_source_only_outlier(self):
        self.make()
        self.assertEqual(plan.make_plan(self.t,only=['body'])['rules']['body']['rPr']['sz']['val'],'24')

    def test_level_conflict(self):
        d=Document()
        d.add_heading('1.1 小节',1)
        d.add_paragraph('0.20g 只是一个参数。')
        d.save(self.a)
        x=plan.summarize_file(self.a,[])
        self.assertIsNone(x['rows'][0]['role'])
        self.assertNotIn(x['rows'][1]['role'],plan.TITLES)

    def test_moved_source_or_template(self):
        self.formatted()
        for file in (self.t,self.a):
            orig=file.read_bytes()
            d=Document(file)
            d.add_paragraph('新增段落。')
            d.save(file)
            with self.assertRaises(ValueError):plan.apply(self.a,self.p,self.root/'new.docx',self.t)
            file.write_bytes(orig)

    def test_repeat_and_numbering_binding(self):
        self.formatted()
        d=Document(self.b)
        first=d.paragraphs[0].style
        self.assertTrue(layout.binding(d,first,0,('chineseCounting','%1、')))
        d.add_paragraph('新增章',style=first)
        p=self.root/'second.docx'
        d.save(p)
        q=self.root/'again.json'
        self.write(q,plan.make_plan(p,self.t))
        dest=self.root/'second-result.docx'
        with contextlib.redirect_stdout(StringIO()):
            plan.apply(p,q,dest,self.t)
        d2=Document(dest)
        self.assertEqual(d2.paragraphs[0].style.style_id,d2.paragraphs[-1].style.style_id)
        self.assertEqual(len(d.part.numbering_part.element),len(d2.part.numbering_part.element))
        self.assertEqual(len(d.styles),len(d2.styles))

    def test_dangling_heading_list(self):
        self.formatted()
        d=Document(self.b)
        d.paragraphs[0].style.element.xpath('./w:pPr/w:numPr/w:numId')[0].set(qn('w:val'),'8888')
        d.save(self.b)
        self.assertIn('broken_number_binding',[e['issue'] for e in verify.run(self.a,self.b,self.p)['errors']])

    def test_wrong_format_and_late_direct_override(self):
        self.formatted()
        d=Document(self.b)
        d.paragraphs[1].style.font.size=Pt(32)
        d.paragraphs[3].runs[0].font.name='Wrong Font'
        d.paragraphs[5].paragraph_format.line_spacing=1.75
        d.save(self.b)
        self.assertTrue({'style_mismatch','run_override','paragraph_override'}<={e['issue'] for e in verify.run(self.a,self.b,self.p)['errors']})

    def test_exact_slot_and_unit(self):
        d=Document()
        t=d.add_table(rows=1,cols=2)
        t.cell(0,0).text='0.20g'
        d.save(self.a)
        for value in ['0.30g','0.2g','0.20','-0.20g','0.20G','0.20 g']:
            t.cell(0,0).text=value
            d.save(self.b)
            out=verify.run(self.a,self.b)
            self.assertEqual(out['status'],'blocked')
            self.assertEqual(out['findings'][0]['path'],'word/document.xml/T1/R1/C1/P1')
        t.cell(0,0).text=''
        t.cell(0,1).text='0.20g'
        d.save(self.b)
        self.assertEqual(len(guard.compare(self.a,self.b)),2)

    def test_nested_merged_columns(self):
        d=Document()
        t=d.add_table(rows=1,cols=3)
        t.cell(0,0).merge(t.cell(0,1)).text='8 度'
        n=t.cell(0,2).add_table(rows=1,cols=2)
        n.cell(0,1).text='0.20'
        d.save(self.a)
        n.cell(0,1).text='0.30'
        d.save(self.b)
        self.assertEqual(guard.compare(self.a,self.b)[0]['path'],'word/document.xml/T1/R1/C3/T1/R1/C2/P1')

    def test_run_split_vs_field_or_math(self):
        d=Document()
        p=d.add_paragraph('文字内容')
        m=OxmlElement('m:oMath')
        r=OxmlElement('m:r')
        t=OxmlElement('m:t')
        t.text='x≤3'
        r.append(t)
        m.append(r)
        eq=d.add_paragraph()
        eq._p.append(m)
        d.save(self.a)
        p.runs[0].text='文字'
        p.add_run('内容')
        d.save(self.b)
        self.assertFalse(guard.compare(self.a,self.b))
        t.text='x≥3'
        d.save(self.b)
        self.assertTrue(guard.compare(self.a,self.b))
        t.text='x≤3'
        m.append(OxmlElement('m:sSup'))
        d.save(self.b)
        self.assertTrue(guard.compare(self.a,self.b))

    def test_header_footer_and_textbox(self):
        d=Document()
        d.sections[0].header.paragraphs[0].text='0.20g'
        d.sections[0].footer.paragraphs[0].text='单位'
        box=OxmlElement('w:txbxContent')
        p=OxmlElement('w:p')
        r=OxmlElement('w:r')
        t=OxmlElement('w:t')
        t.text='原文'
        r.append(t);p.append(r);box.append(p)
        d.add_paragraph().add_run()._r.append(box)
        d.save(self.a)
        d.sections[0].header.paragraphs[0].text='0.30g'
        d.sections[0].footer.paragraphs[0].text='漏字'
        t.text='新文'
        d.save(self.b)
        keys=[v['path'] for v in guard.compare(self.a,self.b)]
        for key in ['header','footer','Box1']:self.assertTrue(any(key in k for k in keys))

    def test_media_and_note(self):
        d=Document()
        d.add_paragraph('正文。')
        d.save(self.a)
        self.b.write_bytes(self.a.read_bytes())
        for f,v in ((self.a,'0.20'),(self.b,'0.30')):
            with zipfile.ZipFile(f,'a') as z:
                z.writestr('word/media/item.bin',v)
                z.writestr('word/footnotes.xml',f'<w:footnotes xmlns:w="{guard.W[1:-1]}"><w:footnote w:id="1"><w:p><w:r><w:t>{v}</w:t></w:r></w:p></w:footnote></w:footnotes>')
        self.assertEqual(len(guard.compare(self.a,self.b)),2)

    def test_independent_ocr_table(self):
        d=Document();d.add_paragraph('前文。');d.save(self.a)
        t=rebuild.table(d,[['8 度',None],['0.20g','0.30g']],merges=[(0,0,0,1)])
        d.save(self.b)
        self.assertEqual(verify.run(self.a,self.b)['status'],'blocked')
        exp=dict(source_sha256=guard.digest(self.a),evidence='合成测试核对表头',
                 tables={'word/document.xml/T1':[['8 度',None],['0.20g','0.30g']]})
        expected=self.write(self.p,exp)
        out=verify.run(self.a,self.b,expect=expected,require_ocr=True)
        self.assertEqual(out['checked']['expected_cells'],4)
        self.assertEqual([r['path'] for r in out['findings']],['word/document.xml#order'])
        decision=self.write(self.root/'review.json',dict(source_sha256=out['source_sha256'],
            candidate_sha256=out['candidate_sha256'],decisions=[dict(id=out['findings'][0]['id'],reason='已核对新增合并表位置')]))
        self.assertEqual(verify.run(self.a,self.b,expect=expected,review=decision,require_ocr=True)['status'],'passed')
        t.cell(1,0).text='0.30g'
        d.save(self.b)
        with self.assertRaises(ValueError):verify.run(self.a,self.b,expect=expected,review=decision)
        errors=verify.run(self.a,self.b,expect=expected)['errors']
        self.assertTrue(any(e.get('path','').endswith('/R2/C1') and e['issue']=='cell_mismatch' for e in errors))
        exp['tables']['word/document.xml/T1'][1][0]=0.20
        self.write(self.p,exp)
        with self.assertRaises(ValueError):verify.run(self.a,self.b,expect=expected)

    def test_wrong_numbers_cannot_be_acknowledged_without_review(self):
        d=Document()
        p=d.add_paragraph('图7');d.save(self.a)
        p.text='图6';d.save(self.b)
        out=verify.run(self.a,self.b)
        item=next(x for x in out['findings'] if x['category']=='content')
        review=dict(source_sha256=out['source_sha256'],candidate_sha256=out['candidate_sha256'],
                    decisions=[dict(id=item['id'],reason='按要求修改图号',expected_numbers=['8'])])
        self.write(self.p,review)
        other=verify.run(self.a,self.b,review=self.p)
        self.assertIn('independent_numeric_readback_required',[e['issue'] for e in other['errors']])

    def test_number_issues(self):
        d=Document()
        for num in ['1-1','1-3','1-3','1-2','2-1']:d.add_paragraph('图'+num+' 名称',style='Caption')
        d.add_paragraph('续表2',style='Caption')
        d.add_paragraph('如图 2-9 所示。')
        d.add_paragraph('参见规范表 3.3.1-2。')
        d.save(self.a)
        out=audit.audit(self.a,None)
        self.assertTrue({'duplicate','out_of_order','jump','orphan_continuation','literal_reference_missing'}<={w['issue'] for w in out['warnings']})
        self.assertIn('external_candidate',[x['status'] for x in out['references']])
        self.assertEqual(verify.run(self.a,self.a,check_numbers=True)['status'],'blocked')

    def test_legal_continuation(self):
        d=Document()
        for label in ['表1 数据','续表1 数据','表2 数据']:
            d.add_paragraph(label,style='Caption')
            d.add_table(rows=2,cols=1)
        d.save(self.a)
        findings=audit.audit(self.a,None)
        self.assertEqual(len(findings['continuations']),1)
        self.assertFalse(findings['warnings'])

    def test_changed_candidate_or_source_cannot_publish(self):
        self.make()
        stream=StringIO()
        with contextlib.redirect_stdout(stream):
            handoff.start(SimpleNamespace(source=self.a,template=self.t,work=None))
        job=Path(stream.getvalue().strip())
        candidate=job/'稿.docx'
        candidate.write_bytes(self.a.read_bytes())
        report=self.write(job/'ok.json',verify.run(job/'source.docx',candidate))
        args=SimpleNamespace(folder=job,candidate=candidate,report=report,new=self.root/'正式稿.docx',replace=None)
        with contextlib.redirect_stdout(StringIO()):handoff.deliver(args)
        self.assertEqual(guard.digest(args.new),guard.digest(candidate))
        args.new=self.root/'另外一稿.docx'
        x=Document(candidate);x.add_paragraph('变化');x.save(candidate)
        with self.assertRaises(ValueError):handoff.deliver(args)
        candidate.write_bytes(self.a.read_bytes())
        x.save(self.a)
        with self.assertRaises(ValueError):handoff.deliver(args)
        self.assertFalse(args.new.exists())

    def test_original_replacement_and_office_lock(self):
        self.make()
        out=StringIO()
        with contextlib.redirect_stdout(out):
            handoff.start(SimpleNamespace(source=self.a,template=self.t,work=None))
        job=Path(out.getvalue().strip())
        src=job/'source.docx'
        tpl=job/'template.docx'
        p=self.write(job/'plan.json',plan.make_plan(src,tpl,convert=True))
        dest=job/'done.docx'
        with contextlib.redirect_stdout(StringIO()):plan.apply(src,p,dest,tpl)
        report=self.write(job/'qa.json',verify.run(src,dest))
        args=SimpleNamespace(folder=job,candidate=dest,report=report,replace=self.a,new=None)
        lock=self.a.with_name('~$'+self.a.name)
        lock.write_text('busy')
        with self.assertRaisesRegex(ValueError, 'Office owner file found'):handoff.deliver(args)
        self.assertEqual(guard.digest(src),guard.digest(self.a))
        lock.unlink()
        with contextlib.redirect_stdout(StringIO()):handoff.deliver(args)
        self.assertEqual(guard.digest(dest),guard.digest(self.a))
        self.assertNotEqual(guard.digest(src),guard.digest(self.a))

    def test_planned_styles_cannot_be_bypassed_by_omitting_plan(self):
        self.formatted()
        x=Document(self.b)
        x.paragraphs[3].runs[0].font.size=Pt(36)
        x.save(self.b)
        self.assertEqual(verify.run(self.a,self.b)['status'],'blocked')
        self.p.write_text('{}',encoding='utf8')
        with self.assertRaises(ValueError):verify.run(self.a,self.b)

    def test_multi_level_reverse_link_and_scope(self):
        d=Document()
        for n in ('一、','二、'):
            for i,part in enumerate([n,'（一）','1、'],1):
                d.add_heading(part+'章节',level=i)
        d.add_paragraph('封面',style='Title')
        d.save(self.a)
        p=plan.make_plan(self.a,convert=True)
        self.assertEqual(p['levels'],'chineseCounting=%1、|chineseCounting=（%2）|decimal=%3、')
        self.assertNotIn('6',p['mapping'])
        self.write(self.p,p)
        with contextlib.redirect_stdout(StringIO()):plan.apply(self.a,self.p,self.b)
        out=Document(self.b)
        self.assertEqual(out.paragraphs[-1].style.name,'Title')
        ids={layout.binding(out,out.paragraphs[i].style,i,fmt)
             for i,fmt in enumerate(layout.parse_levels(p['levels']))}
        self.assertEqual(len(ids),1)
        self.assertNotIn(None,ids)
        lvl=out.part.numbering_part.element.xpath('./w:abstractNum/w:lvl/w:pStyle')[-1]
        lvl.set(qn('w:val'),'Unrelated')
        out.save(self.b)
        self.assertIn('broken_number_binding',[e['issue'] for e in verify.run(self.a,self.b)['errors']])

    def test_technical_decimals_must_be_strings(self):
        d=Document()
        with self.assertRaises(ValueError):rebuild.table(d,[['8 度'],[0.20]])
        self.assertEqual(len(d.tables),0)
        self.assertEqual(rebuild.table(d,[['0.20']]).cell(0,0).text,'0.20')

    def test_unrelated_change_blocks_even_with_correct_grid(self):
        d=Document()
        p=d.add_paragraph('正文数据为0.30。')
        d.save(self.a)
        p.text='正文数据为0.20。'
        rebuild.table(d,[['0.20g','0.30g']])
        d.save(self.b)
        exp=self.write(self.p,dict(source_sha256=guard.digest(self.a),evidence='已知合成矩阵',
                                  tables={'word/document.xml/T1':[['0.20g','0.30g']]}))
        out=verify.run(self.a,self.b,expect=exp)
        self.assertEqual(out['status'],'blocked')
        self.assertTrue(any(item['path']=='word/document.xml/P1' for item in out['findings']))

    def test_changed_field_and_reference_target(self):
        d=Document()
        p=d.add_paragraph('见图')
        field=OxmlElement('w:fldSimple')
        field.set(qn('w:instr'),' REF Fig1 ')
        r=OxmlElement('w:r');t=OxmlElement('w:t');t.text='1';r.append(t);field.append(r)
        p._p.append(field)
        d.save(self.a)
        field.set(qn('w:instr'),' REF Fig2 ')
        d.save(self.b)
        self.assertTrue(guard.compare(self.a,self.b))
        self.assertIn('missing_bookmark',[e['issue'] for e in audit.audit(self.b,None)['warnings']])

    def test_split_runs_and_nested_damage(self):
        d=Document()
        p=d.add_paragraph('0.20g')
        d.save(self.a)
        p.runs[0].text='0.'
        p.add_run('20g')
        d.save(self.b)
        self.assertFalse(guard.compare(self.a,self.b))
        p.runs[1].text='30g'
        d.save(self.b)
        self.assertEqual(guard.compare(self.a,self.b)[0]['new_numbers'],['0.30g'])

    def test_only_style_preserves_user_numbering(self):
        self.make()
        spec=plan.make_plan(self.a,self.t,only=['h1'],keep_numbering=True)
        self.assertFalse(spec['levels'])
        self.write(self.p,spec)
        with contextlib.redirect_stdout(StringIO()):
            plan.apply(self.a,self.p,self.b,self.t)
        self.assertEqual(Document(self.b).paragraphs[2].text,'六、原稿章')
        self.assertEqual(Document(self.b).paragraphs[1].style.name,'Normal')
        self.assertEqual(verify.run(self.a,self.b)['status'],'passed')

    def test_doc_needs_native_receipt(self):
        self.make()
        with self.assertRaises(ValueError):verify.as_docx(self.root/'old.doc',None,[])


if __name__=='__main__':unittest.main()
