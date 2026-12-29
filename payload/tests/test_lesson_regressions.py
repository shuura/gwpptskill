"""Local regressions. Run with python tests/test_lesson_regressions.py from the skill root."""
import json
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch
from zipfile import ZipFile

SKILL = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL / 'scripts'))
import auto_update
import harness_gate as gate
import render_lesson as render
import study_group as study


class GateTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def check(self, source, notes='', **fields):
        if isinstance(source, str):
            path = self.root / 'script.md'
            path.write_text(source, encoding='utf8')
        else:
            path = source
        return gate.check_plan({'slides': [dict(notes=notes, **fields)]}, transcript_path=path)

    def docx(self, runs):
        path = self.root / 'script.docx'
        xml = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>'
        for props, text in runs:
            xml += f'<w:r><w:rPr>{props}</w:rPr><w:t>{text}</w:t></w:r>'
        with ZipFile(path, 'w') as z:
            z.writestr('word/document.xml', xml + '</w:p></w:body></w:document>')
        return path

    def test_workspace_l1(self):
        folder = next((base / 'work' / '雨后游六桥记' for base in SKILL.parents
                       if (base / 'work' / '雨后游六桥记' / 'lesson_plan.json').exists()), None)
        if folder is None:
            self.skipTest('workspace lesson not included in portable skill')
        plan = json.loads((folder / 'lesson_plan.json').read_text('utf-8-sig'))
        source = folder / '逐字稿.md'
        baseline_errors = gate.check_plan(plan, transcript_path=source)[0]
        self.assertTrue(all('未授权词义' in error or '不同原文分句' in error or '含英文标点' in error for error in baseline_errors), baseline_errors)
        plan['slides'][0]['notes'] += '大家跟我去参观博物馆吧！'
        self.assertIn('稿外备注', str(gate.check_plan(plan, transcript_path=source)[0]))

    def test_separated_clauses(self):
        self.assertEqual(self.check('先看春雨。\n这是中间的段落。\n再看落花。', '先看春雨，再看落花。')[0], [])

    def test_fragments_only(self):
        self.assertIn('稿外备注', str(self.check('今天一起读。', '东边，西边。')[0]))

    def test_markup_and_stage_directions(self):
        text = ('<title>非口播标题</title>**老师：**先看*春雨*（停顿）(停顿2秒)（轻声）<br/>'
                '师：再看[落花](https://example.org)（读 yì）（读作一）（重读）（注：不读）\n旁白：真美呀。')
        self.assertEqual(gate.norm_cjk(gate.extract_transcript_spoken_text(text)), '先看春雨再看落花真美呀')
        self.assertEqual(self.check(text, '先看春雨再看落花真美呀。')[0], [])
        self.assertIn('稿外备注', str(self.check(text, '非口播标题')[0]))

    def test_page_numbers_and_real_numbers(self):
        for n in ('1', '2', '- 3 -', '第 2 页'):
            self.assertEqual(self.check(f'这有12朵\n{n}\n盛开的花', '这有12朵盛开的花')[0], [])
        self.assertTrue(self.check('这有12朵盛开的花', '这有13朵盛开的花')[0])

    def test_pdf_page_break_and_colour(self):
        import pymupdf as fitz
        path = self.root / 'source.pdf'
        with fitz.open() as doc:
            for i, text in enumerate(('作者来到', '第三座桥'), 1):
                page = doc.new_page()
                page.insert_text((55, 60), text, fontname='china-s', color=(0, 0, 1))
                page.insert_text((55, 780), f'- {i} -')
            doc.save(path)
        errors, warnings = self.check(path, '作者来到第三座桥', label='第三座桥')
        self.assertEqual((errors, warnings), ([], []))

    def test_recording_coverage(self):
        rec = self.root / 'voice.md'
        rec.write_text('老师：先看春雨（停顿2秒）。再看落花。', encoding='utf8')
        for notes, result in [('先看春雨。再看落花。', ''), ('先看春雨。', '无声丢失'),
                              ('先看春雨。再看落花。我们开始做练习。', '稿外备注')]:
            errors = gate.check_plan({'slides': [{'notes': notes}]}, recording_path=rec)[0]
            if result:
                self.assertIn(result, str(errors))
            else:
                self.assertEqual(errors, [])

    def test_fabrication_rewrite_and_leaks(self):
        for text, reason in [('同学们欢迎来到课堂！', '稿外备注'), ('先看春雨，再去登山。', '稿外备注'),
                             ('先看看春雨。', '稿外备注'), ('先看春雨【提示】', '残留'), ('先看春雨】', '残留')]:
            self.assertIn(reason, str(self.check('先看春雨。', text)[0]))

    def test_marker_vocabulary(self):
        for word in ('提示', '重点', '标注', '字效'):
            self.assertEqual(self.check(f'【{word}：珍惜春光】珍惜春光。', '珍惜春光。', label='珍惜春光'), ([], []))
        for word in ('总结', '归纳', '梳理', '出示', '展示', '屏幕', '画面', '批注', '背景', '简介',
                     '作者', '词条', '释义', '解释', '思考', '问题', '名句', '赏析', '字词'):
            self.assertEqual(self.check(f'【{word}】珍惜春光。', '珍惜春光。', board={'text': '珍惜春光'}), ([], []))
        for word in ('整句意思', '白话', '句意'):
            self.assertEqual(self.check(f'【{word}：他来到桥边】他来到桥边。', '他来到桥边。', translation='他来到桥边'), ([], []))

    def test_brackets(self):
        text = '[重点：春雨]〔展示：落花〕【句意：他来到桥边】正文内容。'
        self.assertEqual(self.check(text, '正文内容。', label='春雨', board={'text': '落花'}, translation='他来到桥边'), ([], []))
        self.assertIn('稿外备注', str(self.check(text, '他来到桥边。')[0]))

    def test_plain_square_cue_and_wrapped_fabrications(self):
        text = '[珍惜春光]〔走到桥边〕正文内容。'
        self.assertEqual(self.check(text, '正文内容。', label='珍惜春光', translation='走到桥边'), ([], []))
        errors, _ = self.check(text, '[编造的开场白]', type='prompt', question='〔谁去了海边？〕', answer='[陌生人]')
        for msg in ('残留', '稿外提问', '想一想页严禁同页出答案'):
            self.assertIn(msg, str(errors))

    def test_named_board_continuation(self):
        path = self.root / 'text.md'
        path.write_text('【出人物板】袁宏道爱花惜春，又能自得其乐。', encoding='utf8')
        slides = [{'notes': text, 'board': {'kind': 'person', 'name': '袁宏道', 'text': text}}
                  for text in ('爱花惜春', '自得其乐')]
        self.assertEqual(gate.check_plan({'slides': slides}, transcript_path=path)[0], [])

    def test_docx_marks(self):
        for props in ('<w:highlight w:val="yellow"/>', '<w:shd w:fill="FFFF00"/>', '<w:color w:val="00AACC"/>'):
            path = self.docx([('', '先看这里。'), (props, '珍惜'), (props, '春光')])
            self.assertEqual(self.check(path, '先看这里。', label='珍惜春光', board={'text': '珍惜春光'},
                                        translation='珍惜春光'), ([], []))

    def test_ambiguous_format_is_visual_only(self):
        path = self.docx([('', '先看春雨。')])
        errors, warnings = self.check(path, '另编一句话。【提示】', type='prompt', question='先看春雨，明天去哪里？',
                                     answer='去远方。', label='山水', board={'text': '景色'}, translation='外面下雨了')
        for msg in ('稿外提问', '想一想页严禁同页出答案', '稿外备注', '残留'):
            self.assertIn(msg, str(errors))
        self.assertEqual(sum('来源待核' in w for w in warnings), 3)
        self.assertNotIn('花字', str(errors))

    def test_clear_format_remains_strict(self):
        for field in ({'label': '先看春雨'}, {'board': {'text': '先看春雨'}}, {'translation': '先看春雨'}):
            self.assertTrue(self.check('【高亮】先看春雨。', **field)[0])

    def test_prompt_inside_marker_only(self):
        self.assertEqual(self.check('【思考：雨停了吗？】雨停了吗？', '雨停了吗？', type='prompt', question='雨停了吗？')[0], [])
        errs, _ = self.check('【思考：雨停了吗？】【答案：雨停了。】雨停了吗？雨停了。', '雨停了吗？雨停了。', type='prompt', question='雨停了吗？', answer='雨停了。')
        self.assertTrue(any('想一想页严禁同页出答案' in e for e in errs), errs)
        self.assertTrue(self.check('【思考：雨停了吗？】', '雨停了吗？')[0])

    def test_progressive_board(self):
        path = self.root / 'text.md'
        path.write_text('【出人物板】爱花惜春，自得其乐。另一个主题。', encoding='utf8')
        slides = [{'notes': text, 'board': {'kind': 'person', 'text': text}} for text in ['爱花惜春', '爱花惜春，自得其乐']]
        self.assertEqual(gate.check_plan({'slides': slides}, transcript_path=path)[0], [])
        slides.append({'notes': '另一个主题', 'board': {'kind': 'person', 'text': '另一个主题'}})
        self.assertTrue(gate.check_plan({'slides': slides}, transcript_path=path)[0])

    def test_reading_table_blocked_and_label_counted(self):
        path = self.root / 'qian.md'
        path.write_text(
            '| 情节 | 原文 |\n|---|---|\n| 驴入黔 | 船载以入 |\n| 虎见畏 | 以为神 |\n\n'
            '【标题页】欢迎来到课堂。\n'
            '【环节名称：古文通读】\n'
            '【清板书：驴入黔 → 虎见畏】黔地无驴，虎见而畏之。',
            encoding='utf8',
        )
        self.assertEqual(gate.extract_transcript_tables(path), [])
        bad_plan = {
            'slides': [
                {'type': 'section', 'title': '古文通读', 'notes': ''},
                {'type': 'table', 'section': '古文通读', 'headers': ['情节', '原文'],
                 'rows': [['驴入黔', '船载以入']], 'notes': '黔地无驴，虎见而畏之。'},
            ]
        }
        errs, _ = gate.check_plan(bad_plan, transcript_path=path)
        self.assertTrue(errs and any('古文通读' in e for e in errs))
        good_plan = {
            'slides': [
                {'type': 'section', 'title': '古文通读', 'notes': ''},
                {'type': 'reading', 'label': '驴入黔', 'notes': '黔地无驴，'},
                {'type': 'reading', 'label': '虎见畏', 'notes': '虎见而畏之。'},
            ]
        }
        self.assertEqual(gate.check_plan(good_plan, transcript_path=path), ([], []))
        misrouted_reading = {
            'slides': [
                {'type': 'section', 'title': '古文通读', 'notes': ''},
                {'type': 'appreciation', 'section': '古文通读', 'paragraphs': ['黔地无驴，虎见而畏之。'],
                 'notes': '黔地无驴，虎见而畏之。'},
            ]
        }
        r_errs, _ = gate.check_plan(misrouted_reading, transcript_path=path)
        self.assertTrue(r_errs and any('appreciation' in e and 'reading' in e for e in r_errs))

    def test_authorized_table_passes_and_single_col_ignored(self):
        path = self.root / 'hong.md'
        path.write_text(
            '【标题页】今天读鸿门宴。\n'
            '| 范围：第一段 |\n|---|\n| 原文句一 |\n'
            '故事分成三部分。【逐行出表格】\n'
            '| 阶段 | 概括 |\n|---|---|\n| 宴前 | 化解危机 |\n| 宴中 | 斗智斗勇 |\n',
            encoding='utf8',
        )
        tbls = gate.extract_transcript_tables(path)
        self.assertEqual(len(tbls), 1)
        self.assertEqual(tbls[0]['rows'][0], ['阶段', '概括'])
        plan = {
            'slides': [
                {'type': 'table', 'section': '古文通读', 'headers': ['阶段', '概括'],
                 'rows': [['宴前', '化解危机'], ['宴中', '斗智斗勇']], 'notes': '故事分成三部分。'},
            ]
        }
        self.assertEqual(gate.check_plan(plan, transcript_path=path)[0], [])


class RuntimeTests(unittest.TestCase):
    def test_utf16(self):
        self.assertEqual(study.char_span('甲𠮷乙', 1, 1), (2, 2))
        self.assertEqual(study.char_span('甲𠮷乙', 2, 1), (4, 1))

    def test_sparse_cache_and_top_offset(self):
        render.clear_render_caches()
        glyph = Mock(return_value=SimpleNamespace(BoundTop=50, BoundLeft=25, BoundWidth=20))
        shape = SimpleNamespace(Top=40, Left=10)
        def metrics(sh, txt):
            return txt, sh.Left, sh.Top, 20, 30
        with patch.object(render, '_layout_metrics', metrics), patch.object(render, 'characters', return_value=glyph):
            full = '甲' * 200
            first = render.char_boxes(shape, range(10), full=full)
            shape.Top += 15
            shape.Left += 5
            shifted = render.char_boxes(shape, range(10), full=full)
            self.assertEqual(glyph.call_count, 10)
            self.assertAlmostEqual(shifted[0][1] - first[0][1], 15)
            self.assertAlmostEqual(shifted[0][0] - first[0][0], 5)
            render.char_boxes(shape, full=full)
            self.assertEqual(glyph.call_count, 200)

    def test_citation_and_frame_query_counts(self):
        render.clear_render_caches()
        glyph = Mock(return_value=SimpleNamespace(BoundTop=50, BoundLeft=25, BoundWidth=20))
        text = '——选自《篇名》   '
        with patch.object(render, 'words', return_value=text), \
                patch.object(render, '_layout_metrics', return_value=(text, 0, 0, 20, 30)), \
                patch.object(render, 'native_lines', return_value=[SimpleNamespace(Text=text)]), \
                patch.object(render, 'characters', return_value=glyph):
            for _ in range(2):
                self.assertAlmostEqual(render._visual_ink_right(None), 25 + 20 * .48)
            glyph.assert_called_once_with(len(text.rstrip()), 1)
        glyph.reset_mock()
        full = '古' * 200
        with patch.object(render, '_layout_metrics', return_value=(full, 0, 0, 20, 30)), \
                patch.object(render, 'native_lines', return_value=[SimpleNamespace(Text='古' * 50)] * 4), \
                patch.object(render, 'characters', return_value=glyph):
            render.char_boxes(None, range(10, 20), full=full, line_edges=True)
            self.assertEqual(glyph.call_count, 18)

    def test_zorder_stall(self):
        slide = SimpleNamespace(Shapes=SimpleNamespace(Count=5))
        obj = SimpleNamespace(ZOrderPosition=5, ZOrder=Mock(), Name='brush')
        with self.assertRaises(ValueError):
            study.send_behind(slide, obj, SimpleNamespace(ZOrderPosition=2))
        self.assertEqual(obj.ZOrder.call_count, 1)

    def test_appreciation_fulltext_bamboo_injection(self):
        long_text = '黔无驴，有好事者船载以入。' * 12
        plan = {
            'level': 'L2',
            'slides': [
                {'type': 'fulltext', 'paragraphs': [long_text]},
                {'type': 'appreciation', 'section': '主旨品读', 'paragraphs': [long_text]},
                {'type': 'appreciation', 'section': '主旨品读', 'paragraphs': ['短句摘录。']},
                {'type': 'appreciation', 'section': '主旨品读', 'paragraphs': ['短句摘录。'], 'no_frame': True},
            ],
        }
        inj = render.collect_slide_injections(plan, 'L2')
        self.assertNotIn(('L1', 2, 6), inj.get(2, []))
        self.assertNotIn(('L1', 2, 6), inj.get(3, []))
        self.assertNotIn(('L1', 2, 6), inj.get(4, []))

    def test_partial_update_locked(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            state = {'partial_tracked': ['old.py', 'busy.py'], 'tracked': ['master.pptx']}
            manifest = {'partial': True, 'files': {'busy.py': {'sha256': 'changed'}, 'keep.py': {'sha256': 'same'}}}
            with patch.multiple(auto_update, SKILL_ROOT=root, load_json=Mock(side_effect=[{}, state]),
                                fetch_manifest=Mock(return_value=('local', manifest)), local_sha256=Mock(return_value='same'),
                                download_file=Mock(side_effect=PermissionError), log_line=Mock(),
                                save_json_atomic=Mock(), report_sync_result=Mock()):
                auto_update.sync_once(override_url='local')
            self.assertEqual(state['partial_tracked'], ['busy.py', 'keep.py'])
            self.assertEqual(state['tracked'], ['master.pptx'])


if __name__ == '__main__':
    unittest.main(verbosity=2)
