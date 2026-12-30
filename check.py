"""Run on a clean staged or installed skill. Check saved output, not instruction wording."""
import sys, unittest
from pathlib import Path
from io import BytesIO
from zipfile import ZipFile
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt, Mm

root = Path(sys.argv.pop(1)) if len(sys.argv)>1 else Path(__file__).resolve().parent
sys.path.insert(0, str(root/'scripts'))

class Check(unittest.TestCase):
    def setUp(self):
        self.assertTrue((root/'scripts/layout.py').is_file(), 'New-document helper missing')
        import layout
        d = layout.new_document()
        d.add_heading('年度报告',0)
        d.add_heading('阅读',1)
        d.add_paragraph('读者人数 123')
        t = d.add_table(rows=80,cols=2)
        t.cell(0,0).text='项目'
        t.cell(0,1).text='数量'
        t.cell(1,0).text='活动'
        t.cell(1,1).text='8'
        layout.style_table(t,{1})
        self.stream=BytesIO()
        d.save(self.stream)
        self.d=Document(self.stream)

    def test_page(self):
        s=self.d.sections[0]
        for length,mm in [(s.page_width,210),(s.page_height,297),(s.left_margin,25.4),(s.right_margin,25.4),(s.top_margin,25.4),(s.bottom_margin,25.4)]:
            self.assertAlmostEqual(length.mm,mm,delta=.02)
        self.assertFalse(any(n.startswith(('word/header','word/footer')) for n in ZipFile(self.stream).namelist()))

    def test_styles(self):
        for name,size,face in [('Title',16,'黑体'),('Heading 1',14,'黑体'),('Normal',12,'宋体')]:
            style=self.d.styles[name]
            self.assertEqual(style.font.size,Pt(size))
            self.assertEqual(str(style.font.color.rgb),'000000')
            self.assertEqual(style.font.name,'Times New Roman')
            f=style.element.rPr.rFonts
            self.assertEqual(f.get(qn('w:eastAsia')),face)
            self.assertFalse(any('theme' in k.lower() for k in f.attrib))
            self.assertFalse(style.element.xpath('./w:pPr/w:pBdr/w:bottom[not(@w:val="nil")]'))
        self.assertEqual(self.d.styles['Title'].paragraph_format.alignment,1)
        self.assertEqual(self.d.styles['Heading 1'].paragraph_format.alignment,0)
        p=self.d.styles['Normal'].paragraph_format
        self.assertEqual((p.line_spacing,p.space_after,p.first_line_indent),(1.5,Pt(6),Pt(24)))

    def test_table(self):
        t=self.d.tables[0]
        self.assertTrue(t.rows[0]._tr.xpath('./w:trPr/w:tblHeader'))
        b=t._tbl.xpath('./w:tblPr/w:tblBorders')[0]
        for k in ['top','bottom','insideH']:
            edge=b.find(qn('w:'+k))
            self.assertEqual([edge.get(qn('w:'+p)) for p in ['val','color','sz']],['single','000000','4'])
        for k in ['left','right','insideV']:
            self.assertEqual(b.find(qn('w:'+k)).get(qn('w:val')),'nil')
        self.assertFalse(t._tbl.xpath('.//w:shd'))
        for i,row in enumerate(t.rows[:2]):
            for j,c in enumerate(row.cells):
                p=c.paragraphs[0]
                self.assertEqual(p.alignment,j)
                self.assertEqual(p.paragraph_format.first_line_indent,0)
                self.assertEqual(p.runs[0].font.size,Pt(11))
                self.assertEqual(p.runs[0].bold,i==0)

if __name__=='__main__':
    unittest.main(verbosity=2)
