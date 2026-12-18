import json
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
import com_geometry_audit as geometry
import harness_gate as gate
import lesson_compiler as compiler
from lesson_policy import authorized_headwords, content_errors
import render_lesson as render


TEXT = '池中种荷，夏日开花，或红或白。荷梗直立。荷叶形圆。'


class NotesAndCompilerTests(unittest.TestCase):
    def test_empty_notes_block_every_content_type_without_source(self):
        for kind in ('fulltext', 'reading', 'study_split', 'study_wide', 'appreciation', 'summary', 'prompt', 'board', 'table'):
            with self.subTest(kind=kind):
                errors = gate.check_plan({'slides': [{'type': kind, 'notes': ' \u200b\n'}]})[0]
                self.assertTrue(any('空 notes' in error for error in errors))
        self.assertEqual(gate.check_plan({'slides': [{'type': 'cover'}, {'type': 'section'}]})[0], [])

    def chain(self, notes):
        return {'level': 'L1', 'title': '荷', 'actions': [
            {'type': 'fulltext', 'paragraphs': [TEXT], 'notes': '读荷。'},
            {'type': 'reading_chain', 'nodes': ['池中种荷', '花色'],
             'intro_note': '这则短文仅用三十余字。', 'notes': '不应复用的整段口播。',
             'focus': TEXT, 'marks': [TEXT], 'callout': {'text': '旧花字'}, 'board': {'text': '旧板书'},
             'node_highlights': {'池中种荷': '池中种荷，', '花色': '或红或白。'}, 'node_notes': notes}]}

    def test_chain_dict_notes_and_clean_intro(self):
        plan, trace = compiler.compile_plan('', self.chain({'池中种荷': '先看池中种荷。', '花色': '再看花色。'}))
        self.assertEqual([slide['notes'] for slide in plan['slides']], ['读荷。', '这则短文仅用三十余字。', '先看池中种荷。', '再看花色。'])
        intro = plan['slides'][1]
        self.assertTrue(intro['reading_intro'])
        for field in ('focus', 'marks', 'highlight', 'label', 'callout', 'board'):
            self.assertNotIn(field, intro)
        self.assertEqual(plan['slides'][3]['focus'], '或红或白。')
        self.assertEqual(len(trace['pages']), 4)

    def test_chain_list_notes(self):
        plan, _ = compiler.compile_plan('', self.chain(['先看池中种荷。', '再看花色。']))
        self.assertEqual(plan['slides'][2]['notes'], '先看池中种荷。')

    def test_chain_missing_or_misaligned_notes_blocked(self):
        for notes in (None, [], ['一句话'], {'池中种荷': '一句话'}, ['', '再看花色。']):
            with self.subTest(notes=notes), self.assertRaises(ValueError):
                compiler.compile_plan('', self.chain(notes))

    def test_chain_can_omit_intro_and_parse_nodes(self):
        actions = self.chain(['先看池中种荷。', '再看花色。'])
        action = actions['actions'][1]
        del action['nodes'], action['intro_note']
        plan, _ = compiler.compile_plan('【清板书：池中种荷→花色】', actions)
        self.assertEqual(len(plan['slides']), 3)
        self.assertEqual(plan['slides'][1]['label'], '池中种荷')

    def test_chain_echoing_original_with_dumped_intro_blocked(self):
        actions = self.chain({'池中种荷': '池中种荷，', '花色': '或红或白。'})
        actions['actions'][1]['intro_note'] = '这则短文仅用三十余字，就写出了荷花的花色、茎叶形态以及水下藕的特征，勾勒出荷花的完整形象。'
        with self.assertRaisesRegex(ValueError, '机械回填古文原句'):
            compiler.compile_plan('', actions)

    def test_chain_supports_clean_outro_note(self):
        actions = self.chain({'池中种荷': '先看池中种荷。', '花色': '再看花色。'})
        actions['actions'][1]['outro_note'] = '以极其简练的文字勾勒出荷花的完整形象。'
        plan, _ = compiler.compile_plan('', actions)
        self.assertEqual(len(plan['slides']), 5)
        self.assertTrue(plan['slides'][-1]['reading_intro'])
        self.assertEqual(plan['slides'][-1]['notes'], '以极其简练的文字勾勒出荷花的完整形象。')

    def test_fulltext_appreciation_reuses_short_scroll(self):
        actions = {'title': '荷', 'actions': [{'type': 'fulltext', 'text': TEXT, 'notes': '读荷。'}, {'type': 'appreciation', 'text': TEXT, 'notes': '看全文。'}]}
        plan, _ = compiler.compile_plan('', actions)
        self.assertTrue(plan['slides'][1]['reuse_fulltext'])
        actions['actions'][1]['require_green_frame'] = True
        plan, _ = compiler.compile_plan('', actions)
        self.assertNotIn('reuse_fulltext', plan['slides'][1])


class HighlightAndWordTests(unittest.TestCase):
    def plan(self, kind, **fields):
        return {'level': 'L1', 'slides': [{'type': kind, 'paragraphs': [TEXT], 'notes': '看这一句。', **fields}]}

    def test_full_highlight_rejected_in_all_three_types(self):
        for kind in ('reading', 'appreciation', 'study_wide'):
            for field in ('focus', 'highlight', 'marks') if kind == 'reading' else ('highlight', 'marks'):
                plan = self.plan(kind, **{field: [TEXT] if field == 'marks' else TEXT})
                self.assertIn('全文高亮', str(content_errors(plan)))
                self.assertIn('全文高亮', str(gate.check_plan(plan)[0]))

    def test_exact_manuscript_marker_required(self):
        plan = self.plan('appreciation', marks=[TEXT])
        self.assertEqual(content_errors(plan, f'【高亮「{TEXT}」】'), [])
        for source in ('【高亮】', '全文高亮', '【高亮「夏日开花」】'):
            self.assertIn('全文高亮', str(content_errors(plan, source)))
        plan['slides'][0]['full_highlight_authorized'] = True
        self.assertIn('全文高亮', str(content_errors(plan)))

    def test_threshold_union_and_partial_highlights(self):
        text = '甲乙丙丁戊己庚辛壬癸子丑寅卯辰巳午未申酉'
        plan = {'slides': [{'type': 'appreciation', 'paragraphs': [text], 'marks': [text[:16], text[:16]]}]}
        self.assertEqual(content_errors(plan), [])
        plan['slides'][0]['marks'] = [text[:17]]
        self.assertIn('85.0%', str(content_errors(plan)))

    def test_start_end_and_reading_fulltext_fallback(self):
        plan = {'slides': [{'type': 'fulltext', 'paragraphs': [TEXT]}, {'type': 'reading', 'focus': {'start': TEXT[:4], 'end': TEXT[-5:]}}]}
        self.assertIn('全文高亮', str(content_errors(plan)))
        plan['level'] = 'L3'
        self.assertEqual(content_errors(plan), [])

    def test_compiler_rejects_full_highlight(self):
        with self.assertRaisesRegex(ValueError, '全文高亮'):
            compiler.compile_plan('', {'actions': [{'type': 'appreciation', 'text': TEXT, 'highlight': TEXT}]})

    def test_intro_rejects_even_partial_brush_or_callout(self):
        for fields in ({'focus': '池中种荷'}, {'label': '池中种荷'}, {'callout': {'text': '看'}}):
            self.assertIn('引出页', str(content_errors(self.plan('reading', reading_intro=True, **fields))))

    def test_appreciation_closing_board_keeps_fulltext_clean(self):
        plan = self.plan('appreciation', board={'text': '描写顺序：从上到下'}, marks=['池中种荷'])
        self.assertIn('收束页原文须保持干净', str(content_errors(plan)))
        plan['slides'][0]['marks'] = []
        self.assertEqual(content_errors(plan), [])

    def test_word_board_parsing(self):
        source = '【词义板：或＝有的】【词义板： 梗＝叶柄　形＝形状】【词义板：横＝横卧 曰=叫作】【词义板： 断＝折断　丝＝藕丝】'
        self.assertEqual(authorized_headwords(source), {'或', '梗', '形', '横', '曰', '断', '丝'})
        self.assertEqual(authorized_headwords('【词义板：为（wèi）——替、给】【词义板：「霁（jì）」——雨停】'), {'为', '霁'})

    def test_unauthorized_word_even_when_spoken(self):
        source = '池是池塘，种是种植，茎是地下茎。或是有的。【词义板：或＝有的】'
        for word in ('池', '种', '茎'):
            plan = {'slides': [{'type': 'study_split', 'original': TEXT, 'definitions': [{'text': f'{word}：含义。'}], 'notes': source.split('【')[0]}]}
            self.assertIn('未授权词义', str(content_errors(plan, source)))
            with tempfile.TemporaryDirectory(dir=ROOT) as folder:
                path = Path(folder) / 'source.md'
                path.write_text(source, encoding='utf-8')
                self.assertIn('未授权词义', str(gate.check_plan(plan, transcript_path=path)[0]))

    def test_compiler_rejects_unauthorized_word(self):
        with self.assertRaisesRegex(ValueError, '未授权词义'):
            compiler.compile_plan('【词义板：或＝有的】', {'actions': [{'type': 'study', 'text': TEXT, 'definitions': [{'word': '池', 'meaning': '池塘。'}]}]})

    def test_cross_clause_words_replace_and_same_clause_can_combine(self):
        for text, words, rejected in (('荷梗直立。荷叶形圆。', ['梗', '形'], True), ('茎横泥中，其名曰藕。', ['横', '曰'], True), ('断之有丝。', ['断', '丝'], False)):
            plan = {'slides': [{'type': 'study_split', 'original': text, 'definitions': [{'word': word} for word in words]}]}
            self.assertEqual(bool(content_errors(plan)), rejected)


class GeometryAndBrushTests(unittest.TestCase):
    def test_minor_callout_contact_allowed_and_severe_occlusion_rejected(self):
        line = (100, 100, 400, 130)
        self.assertFalse(geometry.severe_callout_overlap((110, 90, 300, 110), line, 30))
        self.assertFalse(geometry.severe_callout_overlap((100, 100, 110, 116), line, 30))
        self.assertTrue(geometry.severe_callout_overlap((110, 100, 300, 130), line, 30))
        self.assertTrue(geometry.severe_callout_overlap((110, 100, 140, 130), (100, 100, 900, 130), 30))

    def test_brush_scales_and_has_symmetric_horizontal_padding(self):
        for size in (22, 24, 28, 30, 32):
            rect = render.brush_rect((100, 100, 300, 100 + size), size, fixed_offset=True)
            self.assertAlmostEqual(rect[3] / size, render.DEFAULT_BRUSH_HEIGHT_RATIO)
            self.assertAlmostEqual(100 - rect[0], rect[0] + rect[2] - 300)
            self.assertLess(abs(rect[1] + rect[3] / 2 - (100 + size / 2)), 0.15)
        custom = render.brush_rect((100, 100, 300, 130), 30, fixed_offset=True, height_ratio=1.0)
        self.assertAlmostEqual(custom[3], 30.0)

    def test_layout_overrides_validation_and_sample_selection(self):
        cleaned = render.validate_layout_overrides({
            'global': {'brush_height_ratio': 0.96},
            'study_split': {'font_size_delta': 1, 'cite_bottom_pad': 34},
        })
        self.assertEqual(cleaned['global']['brush_height_ratio'], 0.96)
        self.assertEqual(cleaned['study_split']['cite_bottom_pad'], 34.0)
        for bad in (
            {'unknown_family': {'font_size_delta': 1}},
            {'study_split': {'unknown_key': 1}},
            {'study_split': {'font_size_delta': 99}},
            {'global': {'brush_height_ratio': 1.5}},
        ):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                render.validate_layout_overrides(bad)
        slides = [
            {'type': 'cover'},
            {'type': 'fulltext', 'paragraphs': [TEXT]},
            {'type': 'reading', 'reading_intro': True},
            {'type': 'reading', 'focus': '池中种荷，'},
            {'type': 'study_wide', 'original': TEXT, 'highlight': '池中种荷，'},
            {'type': 'study_split', 'original': TEXT, 'highlight': '或红或白。', 'definitions': [{'text': '或：有的。'}]},
            {'type': 'appreciation', 'paragraphs': [TEXT], 'focus_note': '花红白 · 梗直 · 叶圆 · 有节 · 有孔 · 有丝'},
            {'type': 'summary', 'knowledge': ['或：有的。'], 'takeaway': '总结。'},
        ]
        sampled = render.select_sample_slides(slides)
        self.assertEqual([idx for idx, _ in sampled], [2, 4, 5, 6, 7, 8])

    def test_short_appreciation_injects_scroll(self):
        plan = {'slides': [{'type': 'fulltext', 'paragraphs': [TEXT]}, {'type': 'appreciation', 'paragraphs': [TEXT]}]}
        self.assertIn(('L1', 2, 6), render.collect_slide_injections(plan, 'L1')[2])
        plan['slides'][1]['require_green_frame'] = True
        self.assertNotIn(('L1', 2, 6), render.collect_slide_injections(plan, 'L1').get(2, []))


if __name__ == '__main__':
    unittest.main()
