import sys
from pathlib import Path
import tempfile
from unittest import TestCase
import subprocess
from zipfile import ZipFile
from docx import Document
from docx.shared import Pt
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from scripts.audit_thesis import scan, save, outline

ROOT = Path(__file__).resolve().parents[1]


class Tools(TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.source = self.root/'source.docx'
        self.out = self.root/'out.docx'
        doc = Document()
        doc.add_paragraph('第一章 测试')
        p = doc.add_paragraph('正文')
        p.add_run('2').font.superscript = True
        p._p.append(parse_xml('<m:oMath '+nsdecls('m')+'><m:r><m:t>x</m:t></m:r></m:oMath>'))
        doc.add_paragraph('列表',style='List Number')
        doc.save(self.source)

    def fmt(self, *args, ok=True):
        result = subprocess.run([sys.executable, ROOT/'scripts/format_docx.py',
                                 self.source,'--output',self.out,*args],capture_output=True)
        self.assertEqual(result.returncode == 0, ok, result.stderr)

    def test_heading_and_content(self):
        original = self.source.read_bytes()
        self.fmt('--heading','1-1=162','--map','2-2=165')
        p = Document(self.out).paragraphs
        self.assertEqual(outline(p[0]),1)
        self.assertEqual(p[1].runs[0].font.size.pt,12)
        self.assertTrue(p[1].runs[1].font.superscript)
        self.assertEqual(p[1]._p.xpath('.//m:t')[0].text,'x')
        self.assertEqual([x.text for x in p], [x.text for x in Document(self.source).paragraphs])
        self.assertEqual(p[2]._p.xml,Document(self.source).paragraphs[2]._p.xml)
        self.assertEqual(original,self.source.read_bytes())
        with ZipFile(self.source) as a, ZipFile(self.out) as b:
            for n in a.namelist():
                if n != 'word/document.xml':
                    self.assertEqual(a.read(n),b.read(n))

    def test_appearance_only(self):
        self.fmt('--heading','1-1=162','--appearance-only')
        self.assertEqual(outline(Document(self.out).paragraphs[0]),0)

    def test_superscript_donor(self):
        donor=Document()
        p=donor.add_paragraph()
        r=p.add_run('1')
        r.font.superscript=True
        r.font.size=Pt(8)
        p.add_run('主体').font.size=Pt(12)
        donor.save(self.root/'donor.docx')
        self.fmt('--template',self.root/'donor.docx','--map','2-2=1')
        self.assertEqual(Document(self.out).paragraphs[1].runs[0].font.size.pt,12)

    def test_validation(self):
        self.fmt('--map','1-2=165','--heading','2-2=162',ok=False)
        self.assertFalse(self.out.exists())
        self.out.write_bytes(b'keep')
        self.fmt('--map','1-1=165',ok=False)
        self.assertEqual(self.out.read_bytes(),b'keep')

    def test_scan(self):
        d=Document()
        d.add_heading('章',1)
        d.add_heading('节',3)
        d.add_paragraph('参见图1.1及文献[1–3]。')
        d.add_paragraph('图1.1 示例')
        d.add_heading('参考文献',1)
        d.add_paragraph('[1] A 10.1234/abc')
        d.add_paragraph('[3] B 10.1234/ABC')
        issues=scan(d)[2]
        self.assertEqual(len(issues),3,issues)
        for word in ('跳级','DOI','[2]'):
            self.assertTrue(any(word in msg for msg in issues))

    def test_version(self):
        workspace=self.root/'work'
        first=save(self.source,workspace)
        (workspace/'issues.md').write_text('人工笔记')
        d=Document(self.source)
        d.add_paragraph('新增内容')
        d.save(self.source)
        second=save(self.source,workspace)
        self.assertNotEqual(first,second)
        self.assertIn('新增或改写后 1 段',(second/'audit.md').read_text())
        self.assertEqual((workspace/'issues.md').read_text(),'人工笔记')


class Package(TestCase):
    def test_local_links(self):
        import re
        for base in [ROOT/'references',ROOT/'examples',ROOT]:
            for path in (base.rglob('*.md') if base != ROOT else base.glob('*.md')):
                for link in re.findall(r'\]\(([^)]+)\)',path.read_text(encoding='utf8')):
                    if '://' not in link and not link.startswith('#'):
                        self.assertTrue((path.parent/link.split('#')[0]).is_file(),(path,link))

    def test_demo_index(self):
        folder=ROOT/'examples/demo'
        index=(folder/'01_执行顺序与索引.md').read_text(encoding='utf8')
        tasks=sorted(folder.glob('0[2-5]_*.md'))
        self.assertEqual(len(tasks),4)
        for task in tasks:
            self.assertIn(task.name,index)
            self.assertIn('results/'+task.name[:2],task.read_text(encoding='utf8'))
