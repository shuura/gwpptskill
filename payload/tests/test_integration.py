"""Portable integration tests for the restored checks and developer isolation."""
import json
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'scripts'))
import auto_update
import course_review
import final_review
import render_lesson
from lesson_policy import content_errors


class Integration(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def test_dev_blocks_both_updater_modes(self):
        (self.root/'.dev-source').touch()
        with patch.object(auto_update, 'SKILL_ROOT', self.root), \
                patch.object(auto_update, 'fetch_manifest') as fetch, \
                patch.object(auto_update, 'acquire_lock') as lock, \
                patch.object(sys, 'argv', ['auto_update.py', '--daemon']):
            auto_update.sync_once(override_url='unused')
            auto_update.main()
            lock.assert_not_called()
            fetch.assert_not_called()
            self.assertEqual(len(list(self.root.iterdir())), 1)

    def test_transcript_and_recording_are_independent(self):
        src = self.root/'in.md'
        src.write_text('> 配套说明：略。\n【全文展示页】老师：请看。\n【池中种荷。】\n【环节：通读】', encoding='utf8')
        cat = course_review._catalog_from_text(src, None)
        self.assertEqual(cat, {'paragraphs':['池中种荷。'], 'recording':[{'text':'请看。'}]})
        rec = self.root/'rec.txt'
        rec.write_text('旁白：读一读。', encoding='utf8')
        self.assertEqual(course_review._catalog_from_text(src, rec)['recording'], [{'text':'读一读。'}])
        self.assertFalse(course_review._catalog_from_text(None, rec)['paragraphs'])

    def test_word_cue_and_table(self):
        src = self.root/'in.docx'
        with ZipFile(src,'w') as z:
            z.writestr('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                       '<w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>池中种荷。</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
                       '<w:p><w:r><w:t>【标题页】老师：请看。</w:t></w:r></w:p></w:body></w:document>')
        self.assertEqual(course_review._catalog_from_text(src, None),
                         {'paragraphs':['池中种荷。'], 'recording':[{'text':'请看。'}]})

    def test_text_markers_and_unreadable_recording(self):
        src = self.root/'in.txt'
        src.write_text('【出示「池中种荷。」】请看。', encoding='utf8')
        self.assertEqual(course_review._catalog_from_text(src, None)['paragraphs'], ['池中种荷。'])
        from types import SimpleNamespace
        with self.assertRaisesRegex(ValueError, '找不到录音稿'):
            course_review.audit_entry(SimpleNamespace(source=src, recording=self.root/'missing.md'))

    def test_geometry_error_and_warning_flow_to_report(self):
        path = self.root/'report.json'
        hit = dict(page=1, code='越界', message='检查')
        empty = dict(component_pages=[], executed=[], pending=[], errors=[], pages=1,
                     machine='已检查', acceptance='待核')
        with patch.object(sys,'argv',['course_review.py','audit','sample.pptx','--report',str(path)]), \
                patch.object(final_review,'audit',return_value=empty), patch('builtins.print'), \
                patch('com_geometry_audit.audit_pptx_file',return_value={'errors':[hit],'warnings':[hit]}):
            self.assertEqual(course_review.main(),1)
        data=json.loads(path.read_text(encoding='utf8'))
        self.assertEqual(data['machine'],'不通过')
        self.assertEqual(data['errors'][0]['rule'],'COM几何｜越界')
        self.assertEqual(data['pending'][0]['page'],1)

    def test_partial_render_never_widens_invalid_request(self):
        plan = {'slides':[{'type':'fulltext'}, {'type':'reading'}]}
        deck = self.root/'sample.pptx'
        with ZipFile(deck,'w'):
            pass
        for bad in ('', '0', '3', '1,x'):
            with self.assertRaises(ValueError):
                render_lesson.patch_pages(plan,deck,bad)
        with patch.object(final_review,'ordered',return_value=['a','b']), patch.object(final_review,'noted',return_value=''):
            self.assertEqual(render_lesson.patch_pages(plan,deck,'2'),({2},[1,2]))
            with patch.object(final_review,'noted',return_value='错课'):
                with self.assertRaises(ValueError):
                    render_lesson.patch_pages(plan,deck,'2')

    def test_reading_boards_and_appreciation_frame_changes(self):
        for key in ('board','focus_note','sequence_cards'):
            self.assertIn('底板',str(content_errors({'slides':[{'type':'reading',key:'x'}]})))
        same={'type':'appreciation','paragraphs':['池中种荷。']}
        plan={'slides':[dict(same,type='fulltext'),same,dict(same,reuse_fulltext=True)]}
        self.assertFalse(content_errors(plan))
        plan['slides'][-1]['require_green_frame']=True
        self.assertIn('闪跳',str(content_errors(plan)))

    def test_powerpoint_clone_defaults_preserve_layout(self):
        from xml.etree import ElementTree as ET
        def form(attrs):
            shape = ET.Element(final_review.P+'sp')
            box = ET.SubElement(shape, final_review.P+'txBody')
            ET.SubElement(box, final_review.A+'bodyPr', attrs)
            return final_review.form(shape)
        self.assertEqual(form({}), form({'vert':'horz','rtlCol':'0'}))
        for change in ({'vert':'vert'}, {'rtlCol':'1'}, {'lIns':'12700'}):
            self.assertNotEqual(form({}), form(change))

    def test_missing_authorized_word(self):
        plan={'slides':[{'type':'study_split','definitions':[{'word':'或'}]}]}
        errors=content_errors(plan,'【词义板：或＝有的 梗 gěng＝叶柄】')
        self.assertIn('遗漏原稿【词义板】词条：梗',errors)
        self.assertIn('遗漏原稿【词义板】词条：或',content_errors({'slides':[]},'【词义板：或＝有的】'))
