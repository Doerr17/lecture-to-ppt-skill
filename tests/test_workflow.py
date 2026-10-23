"""Regression tests for concrete content and geometry corruption."""
import copy
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches
from docx import Document

ROOT=Path(__file__).resolve().parents[1]
SCRIPT=ROOT/'skills/lecture-to-ppt/scripts'
EXAMPLE=ROOT/'skills/lecture-to-ppt/assets/example'
sys.path.insert(0,str(SCRIPT))
from build_deck import load_plan,build
from check_deck import check_plan,check_ppt
from intake import extract


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        self.plan,self.units=load_plan(EXAMPLE/'deck_plan.json')
        self.tmp=tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path=Path(self.tmp.name)/'test.pptx'

    def test_complete_roundtrip(self):
        self.assertEqual(check_plan(self.plan,self.units,EXAMPLE),([],[]))
        build(self.plan,self.units,EXAMPLE,self.path)
        self.assertEqual(check_ppt(self.plan,self.units,self.path),[])

    def test_language_selection_preserves_authored_chinese(self):
        self.plan['slide_language']='zh'
        self.plan['slides'][0]['title']='讲稿如何转化为演示文稿'
        self.assertEqual(check_plan(self.plan,self.units,EXAMPLE),([],[]))
        build(self.plan,self.units,EXAMPLE,self.path)
        self.assertEqual(check_ppt(self.plan,self.units,self.path),[])
        title=next(s for s in Presentation(self.path).slides[0].shapes if s.name=='title')
        self.assertEqual(title.text,'讲稿如何转化为演示文稿')
        self.plan['slide_language']='unsupported'
        self.assertTrue(any('slide_language' in e for e in check_plan(self.plan,self.units,EXAMPLE)[0]))

    def test_reference_shape_and_title_alignment(self):
        build(self.plan,self.units,EXAMPLE,self.path)
        p=Presentation(self.path)
        node=next(s for s in p.slides[3].shapes if s.name.startswith('node:'))
        node.adjustments[0]=.25
        title=next(s for s in p.slides[2].shapes if s.name=='title')
        title.top+=Inches(.2)
        p.save(self.path)
        errors=check_ppt(self.plan,self.units,self.path)
        self.assertTrue(any('flow frame format differs' in x for x in errors))
        self.assertTrue(any('title not centered' in x for x in errors))

    def test_missing_and_duplicate_source(self):
        self.plan['slides'][2]['source_ids']=[]
        self.assertTrue(any('Unassigned' in x for x in check_plan(self.plan,self.units,EXAMPLE)[0]))
        self.plan['slides'][2]['source_ids']=['P0001','P0002']
        self.assertTrue(any('Duplicate source assignment' in x for x in check_plan(self.plan,self.units,EXAMPLE)[0]))

    def test_repeated_bullet_and_reference_number(self):
        self.plan['slides'][2]['bullets']*=2
        self.plan['references'][1]['number']=1
        errors=check_plan(self.plan,self.units,EXAMPLE)[0]
        self.assertTrue(any('duplicate bullet' in x for x in errors))
        self.assertTrue(any('globally unique' in x for x in errors))

    def test_missing_figure_provenance(self):
        self.plan['assets'][0]['sha256']='wrong'
        self.plan['slides'][4]['refs']=[]
        errors=check_plan(self.plan,self.units,EXAMPLE)[0]
        self.assertTrue(any('hash mismatch' in x for x in errors))
        self.assertTrue(any('figure reference missing' in x for x in errors))

    def test_broken_edge_attachment(self):
        self.plan['slides'][3]['edges'][0]['points'][1]=[8,6]
        self.assertTrue(any('endpoint misses' in x for x in check_plan(self.plan,self.units,EXAMPLE)[0]))

    def test_stale_page_notes_and_table_data(self):
        build(self.plan,self.units,EXAMPLE,self.path)
        p=Presentation(self.path)
        next(s for s in p.slides[2].shapes if s.name=='page-number').text='99'
        p.slides[2].notes_slide.notes_text_frame.text='altered source'
        next(s for s in p.slides[5].shapes if s.has_table).table.cell(1,1).text='invented comparison'
        p.save(self.path)
        errors=check_ppt(self.plan,self.units,self.path)
        for part in ('stale page number','notes differ','table values differ'):
            self.assertTrue(any(part in x for x in errors),part)

    def test_stale_outline_and_reversed_connector(self):
        build(self.plan,self.units,EXAMPLE,self.path)
        p=Presentation(self.path)
        next(s for s in p.slides[1].shapes if s.name=='outline-pages:planning').text='8–9'
        edge=next(s for s in p.slides[3].shapes if s.name=='edge:e0:0')
        edge.begin_x,edge.end_x=edge.end_x,edge.begin_x
        p.save(self.path)
        errors=check_ppt(self.plan,self.units,self.path)
        self.assertTrue(any('stale outline' in x for x in errors))
        self.assertTrue(any('direction/geometry' in x for x in errors))

    def test_footers_and_fonts(self):
        build(self.plan,self.units,EXAMPLE,self.path)
        p=Presentation(self.path)
        sh=next(s for s in p.slides[2].shapes if s.name=='bullet:0')
        sh.top=Inches(7)
        sh.text_frame.paragraphs[0].runs[0].font.name='Arial'
        p.save(self.path)
        errors=check_ppt(self.plan,self.units,self.path)
        self.assertTrue(any('footer' in x for x in errors))
        self.assertTrue(any('unexpected font' in x for x in errors))

    def test_docx_order_and_ppt_notes(self):
        doc=Document(); doc.add_paragraph('First paragraph')
        table=doc.add_table(rows=1,cols=2);table.cell(0,0).text='A';table.cell(0,1).text='B'
        doc.add_paragraph('Last paragraph'); path=Path(self.tmp.name)/'input.docx';doc.save(path)
        self.assertEqual([s for _,s in extract(path)],['First paragraph','A\tB','Last paragraph'])
        build(self.plan,self.units,EXAMPLE,self.path)
        self.assertEqual(len(extract(self.path)),9)
        self.assertEqual(extract(self.path)[2][1],self.units['P0002']['text'])

    def test_stale_render_report_rejected(self):
        build(self.plan,self.units,EXAMPLE,self.path)
        rr=Path(self.tmp.name)/'render.json'; rr.write_text(json.dumps({'status':'passed','pptx_sha256':'wrong','summary':{'rendered_slides':9}}))
        report=Path(self.tmp.name)/'check.json'
        r=subprocess.run([sys.executable,str(SCRIPT/'check_deck.py'),str(EXAMPLE/'deck_plan.json'),str(self.path),'--report',str(report),'--render-report',str(rr)],capture_output=True)
        self.assertNotEqual(r.returncode,0)
        self.assertEqual(json.loads(report.read_text())['render'],'failed')


if __name__=='__main__': unittest.main()
