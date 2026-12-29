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


def _write_temp_md(testcase: unittest.TestCase, text: str) -> Path:
    import os
    fd, name = tempfile.mkstemp(suffix='.md')
    os.close(fd)
    path = Path(name)
    testcase.addCleanup(lambda: path.unlink(missing_ok=True))
    path.write_text(text, encoding='utf-8')
    return path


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
        source = '【词义板：或＝有的】【词义板： 梗＝叶柄　形＝形状】【词义板：横＝横卧 曰=叫作】【词类活用板：乐＝使动，使……快乐】'
        self.assertEqual(authorized_headwords(source), {'或', '梗', '形', '横', '曰', '乐'})
        self.assertEqual(authorized_headwords('【词义板：为（wèi）——替、给】【词义板：「霁（jì）」——雨停】'), {'为', '霁'})

    def test_spoken_explanations_allowed_and_unexplained_off_script_words_rejected(self):
        # 1. Spoken explanations in manuscript (like 五柳先生传) are allowed alongside 【词义板】, and phrase '何许人' covers '许'
        wuliu_src = (
            '语段研读\n'
            '【出示「先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。」】\n'
            '「何许人」【圈画】是哪里人的意思；「详」【圈画】是清楚知道。「因」是于是，「以为」是把……当作。'
            '【词义板：以为＝把……当作  许＝处所　详＝清楚知道】'
        )
        plan, _ = compiler.compile_plan(wuliu_src, {
            'level': 'L2',
            'title': '五柳先生传',
            'actions': [{
                'id': 'p1',
                'type': 'study',
                'text': '先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。',
                'board_capacity': 4,
                'steps': [
                    {'highlight': '先生不知何许人也，', 'red': ['何许人'], 'definitions': [{'word': '何许人', 'meaning': '哪里人。'}], 'notes': '「何许人」是哪里人的意思；'},
                    {'highlight': '亦不详其姓字。', 'red': ['详'], 'definitions': [{'word': '详', 'meaning': '清楚知道。'}], 'notes': '「详」是清楚知道。'},
                    {'highlight': '因以为号焉。', 'red': ['因'], 'definitions': [{'word': '因', 'meaning': '于是。'}], 'notes': '「因」是于是，'},
                    {'highlight': '因以为号焉。', 'red': ['以为'], 'definitions': [{'word': '以为', 'meaning': '把……当作。'}], 'notes': '「以为」是把……当作。'},
                ],
            }],
        })
        self.assertEqual(len(plan['slides']), 4)
        self.assertEqual([len(s['definitions']) for s in plan['slides']], [1, 2, 3, 4])
        self.assertEqual(plan['slides'][3]['red'], ['何许人', '详', '因', '以为'])

        # 2. Words merely appearing in original text without spoken explanation or 【词义板】 entry remain blocked
        unexplained_src = '先看开头这一句：池中种荷，夏日开花。“或”是有的。【词义板：或＝有的】'
        for fab_word in ('池', '花'):
            bad_plan = {'slides': [
                {'type': 'study_split', 'original': TEXT, 'red': ['或'], 'definitions': [{'text': '或：有的。'}], 'notes': '“或”是有的。'},
                {'type': 'study_split', 'original': TEXT, 'red': ['或', fab_word], 'definitions': [{'text': '或：有的。'}, {'text': f'{fab_word}：自编释义。'}], 'notes': '先看开头这一句：池中种荷，夏日开花。'},
            ]}
            self.assertIn('未授权词义', str(content_errors(bad_plan, unexplained_src)))

        # 3. Natural unquoted spoken explanations ("形容..." / "的X，...") pass without needing quotation marks
        natural_src = (
            '语段研读\n'
            '【出示「造饮辄尽，期在必醉。环堵萧然，不蔽风日。」】\n'
            '造饮辄尽的辄，就、总是。“期”是期望。环堵萧然形容四壁空空。【词义板：期＝期望】'
        )
        natural_plan = {'slides': [
            {'type': 'study_split', 'original': '造饮辄尽，期在必醉。环堵萧然，不蔽风日。', 'red': ['辄'],
             'definitions': [{'text': '辄：就、总是。'}], 'notes': '造饮辄尽的辄，就、总是。'},
            {'type': 'study_split', 'original': '造饮辄尽，期在必醉。环堵萧然，不蔽风日。', 'red': ['辄', '期'],
             'definitions': [{'text': '辄：就、总是。'}, {'text': '期：期望。'}], 'notes': '“期”是期望。'},
            {'type': 'study_split', 'original': '造饮辄尽，期在必醉。环堵萧然，不蔽风日。', 'red': ['辄', '期', '环堵萧然'],
             'definitions': [{'text': '辄：就、总是。'}, {'text': '期：期望。'}, {'text': '环堵萧然：四壁空空。'}], 'notes': '环堵萧然形容四壁空空。'},
        ]}
        self.assertEqual(content_errors(natural_plan, natural_src), [])

    def test_same_board_stacking_board_flip_and_red_sync(self):
        orig = '性嗜酒，家贫不能常得。亲旧知其如此，或置酒而招之。造饮辄尽，期在必醉；既醉而退。'
        plan, _ = compiler.compile_plan('', {
            'level': 'L2',
            'title': '五柳先生传',
            'actions': [{
                'id': 'drink',
                'type': 'study',
                'text': orig,
                'board_capacity': 4,
                'steps': [
                    {'highlight': '性嗜酒，', 'definitions': [{'word': '嗜', 'meaning': '特别爱好。'}], 'notes': '「嗜」是特别爱好；'},
                    {'highlight': '亲旧知其如此，', 'definitions': [{'word': '亲旧', 'meaning': '亲戚和旧友。'}], 'notes': '「亲旧」是亲戚和旧友；'},
                    {'highlight': '或置酒而招之。', 'definitions': [{'word': '或', 'meaning': '有时。'}], 'notes': '「或」是有时；'},
                    {'highlight': '造饮辄尽，', 'definitions': [{'word': '造', 'meaning': '到。'}], 'notes': '「造」是到；'},
                    {'highlight': '期在必醉；', 'definitions': [{'word': '期', 'meaning': '期望。'}], 'notes': '「期」是期望。'},
                ],
            }],
        })
        # Steps 1..4 accumulate to 4 items; Step 5 flips board back to 1 item and resets red to ['期']!
        self.assertEqual([len(s['definitions']) for s in plan['slides']], [1, 2, 3, 4, 1])
        self.assertEqual(plan['slides'][3]['red'], ['嗜', '亲旧', '或', '造'])
        self.assertEqual(plan['slides'][4]['red'], ['期'])

        # Packing 2 new definitions onto 1 slide without merge_reason is rejected
        packed = {'slides': [{'type': 'study_split', 'original': TEXT, 'red': ['梗', '圆'], 'definitions': [{'word': '梗'}, {'word': '圆'}], 'notes': '讲两个词。'}]}
        self.assertIn('同时新增了 2 条词义', str(content_errors(packed)))
        packed['slides'][0]['merge_reason'] = '同句紧邻并列'
        self.assertEqual(content_errors(packed), [])

        # Left-red / right-definition mismatch (Draft S21 bug: red='甚解' while right only has '好') is rejected
        desync = {'slides': [{'type': 'study_split', 'original': '好读书，不求甚解。', 'red': ['甚解'], 'definitions': [{'text': '好(hào)：喜欢。'}], 'notes': '「甚解」是深究。'}]}
        self.assertIn('不匹配', str(content_errors(desync)))

    def test_explicit_shown_passages_cannot_be_merged_and_long_fulltext_closing_board_blocked(self):
        # 1. Merging two independent 【出示「...」】 blocks is rejected
        src = (
            '语段研读\n'
            '【出示「先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。闲静少言，不慕荣利。」】\n'
            '第一段讲词。\n'
            '【出示「好读书，不求甚解；每有会意，便欣然忘食。」】\n'
            '第二段讲词。\n'
        )
        merged_orig = '先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。闲静少言，不慕荣利。好读书，不求甚解；每有会意，便欣然忘食。'
        self.assertIn('擅自合并', str(content_errors({'slides': [{'type': 'study_wide', 'original': merged_orig, 'notes': '引入。'}]}, src)))

        # 2. Long fulltext (>120 chars) appreciation slide with bottom board is blocked, guiding to standalone board slide
        long_ft = (
            '先生不知何许人也，亦不详其姓字。宅边有五柳树，因以为号焉。闲静少言，不慕荣利。'
            '好读书，不求甚解；每有会意，便欣然忘食。性嗜酒，家贫不能常得。亲旧知其如此，或置酒而招之。'
            '造饮辄尽，期在必醉；既醉而退，曾不吝情去留。环堵萧然，不蔽风日，短褐穿结，箪瓢屡空，晏如也。'
            '常著文章自娱，颇示己志。忘怀得失，以此自终。'
        )
        cramped_plan = {
            'slides': [
                {'type': 'fulltext', 'paragraphs': [long_ft], 'notes': '读全文。'},
                {'type': 'appreciation', 'paragraphs': [long_ft], 'board': {'kind': 'character', 'name': '五柳先生', 'text': '淡泊名利、安贫乐道'}, 'notes': '总结。'},
            ]
        }
        self.assertIn('禁止直接叠放底部收束板', str(content_errors(cramped_plan)))

        # 3. Standalone progressive multi-capsule character board steps compile and pass harness_gate cleanly
        tr_text = '【标题页】好。\n## 【环节名称：人物品读】\n综上所述，五柳先生是一个淡泊名利、安贫乐道、热爱阅读、爱好饮酒的人，体现了个人修养和生活态度统一。'
        clean_plan, _ = compiler.compile_plan(tr_text, {
            'level': 'L2',
            'title': '五柳先生传',
            'actions': [
                {'type': 'section', 'title': '人物品读'},
                {
                    'id': 'close-card',
                    'type': 'board',
                    'section': '人物品读',
                    'show_lesson_title': True,
                    'steps': [
                        {'board': {'kind': 'character', 'name': '五柳先生', 'slots': ['淡泊名利', '安贫乐道', '热爱阅读', '爱好饮酒'], 'visible_count': 1}, 'notes': '综上所述，五柳先生是一个淡泊名利、'},
                        {'board': {'kind': 'character', 'name': '五柳先生', 'slots': ['淡泊名利', '安贫乐道', '热爱阅读', '爱好饮酒'], 'visible_count': 4, 'footer': '个人修养和生活态度统一'}, 'notes': '安贫乐道、热爱阅读、爱好饮酒的人，体现了个人修养和生活态度统一。'},
                    ],
                },
            ],
        })
        self.assertTrue(clean_plan['slides'][1].get('show_lesson_title'))
        self.assertTrue(clean_plan['slides'][2].get('show_lesson_title'))
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            p = Path(folder) / 'tr.md'
            p.write_text(tr_text, encoding='utf-8')
            self.assertEqual(gate.check_plan(clean_plan, transcript_path=p)[0], [])


    def test_grounded_ai_choices_pass_while_off_script_fabrications_block(self):
        # 1. Grounded title_note, focus_note, reading_chain labels, up to 2 short callouts, and 3rd-section table pass without 【板书】/【表格】 tags
        src = (
            '【标题页】今天我们读五柳先生传，这是陶渊明给自己写的小传。\n'
            '## 【环节名称：古文通读】\n'
            '文中作者表明三大志趣：好读书、性嗜酒、爱写文章。\n'
            '## 【环节名称：语段研读】\n'
            '最后这两句直接塑造了超脱世俗、不慕名利的隐士形象。\n'
            '## 【环节名称：道理品读】\n'
            '马走入胡是失马，却带回胡骏马；堕马折髀是受伤，却得以父子相保。'
        )
        tr_path = self._write_temp_transcript(src)
        good_plan = {
            'slides': [
                {'type': 'fulltext', 'paragraphs': [TEXT], 'title_note': '陶渊明给自己写的小传。',
                 'notes': '今天我们读五柳先生传，这是陶渊明给自己写的小传。'},
                {'type': 'section', 'title': '古文通读'},
                {'type': 'reading', 'paragraphs': [TEXT], 'label': '好读书', 'focus': '池中种荷，',
                 'notes': '文中作者表明三大志趣：好读书、'},
                {'type': 'reading', 'paragraphs': [TEXT], 'label': '性嗜酒', 'focus': '夏日开花，',
                 'notes': '性嗜酒、爱写文章。'},
                {'type': 'section', 'title': '语段研读'},
                {'type': 'study_wide', 'original': TEXT, 'focus_note': '超脱世俗、不慕名利的隐士形象。',
                 'callout': '不慕名利',
                 'notes': '最后这两句直接塑造了超脱世俗、不慕名利的隐士形象。'},
                {'type': 'section', 'title': '道理品读'},
                {'type': 'table', 'section': '道理品读', 'headers': ['事件', '转化'],
                 'rows': [['马走入胡', '带回胡骏马'], ['堕马折髀', '父子相保']],
                 'notes': '马走入胡是失马，却带回胡骏马；堕马折髀是受伤，却得以父子相保。'},
            ],
        }
        errors, _ = gate.check_plan(good_plan, transcript_path=tr_path)
        self.assertEqual(errors, [])

        # 2. Long generic blue_dashed prose board in 3rd section emits soft warning (not hard error), while off-script board/table blocks
        long_prose_src = (
            '## 【环节名称：人物品读】\n'
            '他借助权势而骄傲自大，最终因为错误判断而招致灭亡，也说明不能盲目依赖外在势力。'
        )
        prose_plan = {
            'slides': [
                {'type': 'section', 'title': '人物品读'},
                {
                    'type': 'board', 'section': '人物品读',
                    'board': {'kind': 'blue_dashed', 'text': '他借助权势而骄傲自大，最终因为错误判断而招致灭亡，也说明不能盲目依赖外在势力'},
                    'notes': '他借助权势而骄傲自大，最终因为错误判断而招致灭亡，也说明不能盲目依赖外在势力。',
                },
            ],
        }
        errs, warns = gate.check_plan(prose_plan, transcript_path=self._write_temp_transcript(long_prose_src))
        self.assertEqual(errs, [])
        self.assertTrue(any('较长泛用文本框' in w for w in warns))

        fab_table_plan = {
            'slides': [
                {'type': 'section', 'title': '人物品读'},
                {
                    'type': 'table', 'section': '人物品读',
                    'headers': ['朝代', 'GDP统计'], 'rows': [['南宋', '白银八千万两']],
                    'notes': '他借助权势而骄傲自大，最终因为错误判断而招致灭亡，也说明不能盲目依赖外在势力。',
                },
            ],
        }
        fab_errs, _ = gate.check_plan(fab_table_plan, transcript_path=self._write_temp_transcript(long_prose_src))
        self.assertTrue(any('表格内容未在原稿中出现' in e for e in fab_errs))

    def _write_temp_transcript(self, text):
        return _write_temp_md(self, text)


class GeometryAndBrushTests(unittest.TestCase):
    def test_minor_callout_contact_allowed_and_severe_occlusion_rejected(self):
        line = (100, 100, 400, 130)
        self.assertFalse(geometry.severe_callout_overlap((110, 90, 300, 110), line, 30))
        self.assertFalse(geometry.severe_callout_overlap((100, 100, 110, 116), line, 30))
        self.assertTrue(geometry.severe_callout_overlap((110, 100, 300, 130), line, 30))
        self.assertTrue(geometry.severe_callout_overlap((110, 100, 140, 130), (100, 100, 900, 130), 30))

    def test_brush_scales_and_has_symmetric_horizontal_padding(self):
        for size in (16, 18, 20, 22, 24, 28, 30, 32, 36, 40):
            line = (100, 100, 300, 100 + size)
            rect = render.brush_rect(line, size, fixed_offset=True)
            self.assertAlmostEqual(rect[3] / size, render.DEFAULT_BRUSH_HEIGHT_RATIO)
            self.assertGreater(line[1] - rect[1], size * 0.10)
            self.assertGreater(rect[1] + rect[3] - line[3], size * 0.10)
            self.assertAlmostEqual(100 - rect[0], size * 0.10)
            self.assertAlmostEqual(rect[0] + rect[2] - 300, size * 0.10)
            self.assertLess(abs(rect[1] + rect[3] / 2 - (100 + size / 2)), 0.15)
        custom = render.brush_rect((100, 100, 300, 130), 30, fixed_offset=True, height_ratio=1.0)
        self.assertAlmostEqual(custom[3], 30.0)
        tight_join_left = render.brush_rect((100, 100, 120, 120), 20, fixed_offset=True, right_pad=0)
        tight_join_right = render.brush_rect((120, 100, 140, 120), 20, fixed_offset=True, left_pad=0)
        self.assertAlmostEqual(tight_join_left[0] + tight_join_left[2], tight_join_right[0])

    def test_brush_join_overlaps_punctuation_and_preserves_staggered_edges(self):
        left = {'line': (100, 100, 150, 124), 'rect': (97.6, 95, 54.8, 30),
                'start': 0, 'end': 4}
        right = {'line': (162, 100, 210, 124), 'rect': (159.6, 95.01, 52.8, 30),
                 'start': 5, 'end': 9}
        render.join_brush_segments([right, left], '高不倍寻，广不累丈')
        self.assertAlmostEqual(left['rect'][0] + left['rect'][2] - right['rect'][0],
                               render.BRUSH_SEAM_OVERLAP * 2)
        self.assertAlmostEqual(right['rect'][0], 152.5)
        self.assertEqual(left['rect'][1], right['rect'][1])
        self.assertNotIn('flat_right', left)
        self.assertNotIn('flat_left', right)

    def test_brush_join_preserves_unmarked_words_ellipses_and_separate_lines(self):
        for gap in ('未讲', '……', '...', '\r'):
            left = {'line': (100, 100, 150, 124), 'rect': (97.6, 95, 54.8, 30),
                    'start': 0, 'end': 1}
            right = {'line': (162, 100, 210, 124), 'rect': (159.6, 95, 52.8, 30),
                     'start': 1 + len(gap), 'end': 2 + len(gap)}
            render.join_brush_segments([left, right], '甲' + gap + '乙')
            self.assertNotIn('flat_right', left)
            self.assertNotIn('flat_left', right)
        left = {'line': (100, 100, 150, 124), 'rect': (97.6, 95, 54.8, 30),
                'start': 0, 'end': 1}
        right = {'line': (100, 140, 150, 164), 'rect': (97.6, 135, 54.8, 30),
                 'start': 1, 'end': 2}
        render.join_brush_segments([left, right], '甲乙')
        self.assertNotIn('flat_right', left)

    def test_all_native_brush_colors_keep_staggered_two_path_ends(self):
        from zipfile import ZipFile
        from xml.etree import ElementTree as ET
        ns = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
              'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
        with ZipFile(render.MATERIAL) as archive:
            root = ET.fromstring(archive.read('ppt/slides/slide2.xml'))
        controls = {}
        for shape in root.findall('.//p:sp', ns):
            nv = shape.find('p:nvSpPr/p:cNvPr', ns)
            if nv is not None and nv.get('id') in ('34', '37', '40', '62'):
                guides = shape.findall('p:spPr/a:custGeom/a:gdLst/a:gd', ns)
                controls[nv.get('id')] = {
                    node.get('name'): node.get('fmla') for node in guides
                    if node.get('name') in ('dx', 'rx')
                }
        self.assertEqual(set(controls), {'34', '37', '40', '62'})
        self.assertTrue(all(guides == {'dx': 'min wd2 42333', 'rx': '+- w 0 dx'}
                            for guides in controls.values()))

    def test_brush_centers_match_measured_ink_at_different_line_pitches(self):
        # Font size, real COM line pitch, PNG ink center measured from BoundTop.
        # Include native multiples and fixed spacing, plus the last wrapped line.
        samples = ((20, 31.2, 16.1667), (20, 36.0, 19.8333),
                   (26, 40.56, 21.1067), (26, 46.8, 25.8667),
                   (26, 34.0, 16.3333), (32, 49.92, 25.7467),
                   (32, 57.6, 31.4), (32, 42.0, 20.0))
        for size, pitch, center in samples:
            with self.subTest(size=size, pitch=pitch):
                render.clear_render_caches()
                glyph = SimpleNamespace(BoundTop=40.0, BoundLeft=100.0, BoundWidth=size)
                with patch.object(render, '_layout_metrics', return_value=('sample', 0, 0, size, pitch)), \
                        patch.object(render, 'characters', return_value=Mock(return_value=glyph)):
                    line = render.char_boxes(None, full='荷')[0]
                rect = render.brush_rect(line, size, fixed_offset=True)
                self.assertAlmostEqual(rect[1] + rect[3] / 2, 40.0 + center, delta=0.4)
        render.clear_render_caches()

    def test_layout_overrides_validation_and_sample_selection(self):
        cleaned = render.validate_layout_overrides({
            'global': {'brush_height_ratio': 1.1},
            'fulltext': {'body_width_delta': 24, 'line_spacing_delta': 0.12},
            'study_split': {'font_size_delta': 1, 'cite_bottom_pad': 34},
        })
        self.assertEqual(cleaned['global']['brush_height_ratio'], 1.1)
        self.assertEqual(cleaned['fulltext']['body_width_delta'], 24.0)
        self.assertEqual(cleaned['study_split']['cite_bottom_pad'], 34.0)
        self.assertEqual(render.validate_layout_overrides({
            'global': {'brush_height_ratio': render.DEFAULT_BRUSH_HEIGHT_RATIO},
        })['global']['brush_height_ratio'], 1.25)
        for bad in (
            {'unknown_family': {'font_size_delta': 1}},
            {'study_split': {'unknown_key': 1}},
            {'study_split': {'font_size_delta': 99}},
            {'global': {'brush_height_ratio': 0.96}},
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
        self.assertNotIn(('L1', 2, 6), render.collect_slide_injections(plan, 'L1').get(2, []))
        plan['slides'][1]['require_green_frame'] = True
        self.assertNotIn(('L1', 2, 6), render.collect_slide_injections(plan, 'L1').get(2, []))

    def test_merge_adjacent_same_color_brush_spans(self):
        marks = ['第一句', '第二句', {'text': '第三句', 'color': 'blue'}, {'text': '第四句', 'mode': 'frame'}]
        spans = [(0, 10), (10, 12), (22, 5), (0, 27)]
        merged = render.merge_brush_spans(marks, spans)
        self.assertIn(('brush', 'orange', 0, 22), merged)
        self.assertIn(('brush', 'blue', 22, 5), merged)
        self.assertIn(('frame', 'orange', 0, 27), merged)
        self.assertEqual(len(merged), 3)

    def test_merge_brush_spans_includes_punctuation_and_color_aliases(self):
        text = '高不倍寻，广不累丈'
        marks = [{'text': '高不倍寻', 'color': 'orange'},
                 {'text': '广不累丈', 'color': 'item34'}]
        self.assertEqual(render.merge_brush_spans(marks, [(0, 4), (5, 4)], full=text),
                         [('brush', 'orange', 0, 9)])
        for gap in ('……', '未讲'):
            self.assertEqual(len(render.merge_brush_spans(marks, [(0, 4), (4 + len(gap), 4)],
                                                        full='高不倍寻' + gap + '广不累丈')), 2)
        marks.append({'text': '，', 'color': 'blue'})
        merged = render.merge_brush_spans(marks, [(0, 4), (5, 4), (4, 1)], full=text)
        self.assertEqual(len(merged), 3)

    def test_compiler_expands_steps_reusing_text_and_scroll(self):
        actions = {
            'level': 'L1',
            'title': '荷',
            'actions': [
                {'id': 'ft', 'type': 'fulltext', 'text': TEXT, 'notes': '读荷。'},
                {
                    'id': 'app-ev',
                    'type': 'appreciation',
                    'section': '特点品读',
                    'text': TEXT,
                    'steps': [
                        {'highlight': '池中种荷，夏日开花，或红或白。', 'notes': '先看花色；'},
                        {'highlight': '荷梗直立。荷叶形圆。', 'notes': '再看茎叶。'},
                    ],
                },
            ],
        }
        plan, trace = compiler.compile_plan('', actions)
        self.assertEqual(len(plan['slides']), 3)
        self.assertEqual(plan['slides'][1]['id'], 'app-ev-1')
        self.assertEqual(plan['slides'][2]['id'], 'app-ev-2')
        self.assertTrue(plan['slides'][1]['reuse_fulltext'])
        self.assertTrue(plan['slides'][2]['reuse_fulltext'])
        self.assertEqual(plan['slides'][1]['highlight'], '池中种荷，夏日开花，或红或白。')
        self.assertEqual(plan['slides'][2]['highlight'], '荷梗直立。荷叶形圆。')
        self.assertEqual(len(trace['pages']), 3)

    def test_structural_cut_gates_catch_packed_slides_without_false_positives(self):
        # 1. Reading section with explicit cue but no marks on reading slides remains a hard error
        src = '古文通读\n【橘色框框相关内容】第一句。第二句。\n语段研读\n'
        plan_empty_reading = {
            'level': 'L1',
            'slides': [
                {'type': 'fulltext', 'paragraphs': [TEXT], 'notes': '读全文。'},
                {'type': 'reading', 'notes': '第一句。第二句。'},
            ],
        }
        self.assertTrue(any('reading 页均无标注' in e for e in content_errors(plan_empty_reading, src)))
        self.assertEqual(content_errors(plan_empty_reading, ''), [])

        # 2. study_split normal 2-sentence (~40 chars) word explanation passes cleanly; >50 chars multi-sentence gets soft warning (not hard error)
        long_notes = '过了一会儿，伯牙心里又想到了流水，锺子期又赞叹说：“弹得好啊，琴声像流水一样浩荡。”“或”是有的意思。'
        plan_packed_study = {
            'level': 'L1',
            'slides': [{
                'type': 'study_split',
                'original': TEXT,
                'highlight': '夏日开花，或红或白。',
                'red': ['或'],
                'definitions': [{'word': '或', 'meaning': '有的。'}],
                'notes': long_notes,
            }],
        }
        self.assertEqual(content_errors(plan_packed_study), [])
        errs, warns = gate.check_plan(plan_packed_study, transcript_path=_write_temp_md(self, long_notes))
        self.assertEqual(errs, [])
        self.assertTrue(any('study_split' in w for w in warns))

        normal_two_sent = '“或”在古文里很常见。在这里是“有的”的意思。'
        plan_packed_study['slides'][0]['notes'] = normal_two_sent
        errs2, warns2 = gate.check_plan(plan_packed_study, transcript_path=_write_temp_md(self, f'【出示「{TEXT}」】{normal_two_sent}'))
        self.assertEqual((errs2, warns2), ([], []))

        # 3. Multiple same-color echoing brush marks on appreciation pass with 0 errors and 0 warnings; on study_wide emit soft warning only
        app_echo_notes = '看这两处：前一句写开花；后一句写荷梗，前后呼应。'
        plan_app_echo = {
            'level': 'L1',
            'slides': [{
                'type': 'appreciation',
                'paragraphs': [TEXT],
                'marks': ['池中种荷，夏日开花，', '荷梗直立。'],
                'notes': app_echo_notes,
            }],
        }
        self.assertEqual(content_errors(plan_app_echo), [])
        self.assertEqual(gate.check_plan(plan_app_echo, transcript_path=_write_temp_md(self, app_echo_notes)), ([], []))

        plan_wide_packed = {
            'level': 'L1',
            'slides': [{
                'type': 'study_wide',
                'original': TEXT,
                'marks': ['池中种荷，夏日开花，', '荷梗直立。'],
                'notes': app_echo_notes,
            }],
        }
        self.assertEqual(content_errors(plan_wide_packed), [])
        w_errs, w_warns = gate.check_plan(plan_wide_packed, transcript_path=_write_temp_md(self, app_echo_notes))
        self.assertEqual(w_errs, [])
        self.assertTrue(any('多处同色高亮' in w for w in w_warns))

    def test_fulltext_citation_highlight_split(self):
        from harness_gate import visual_fingerprint
        from lesson_compiler import compile_plan
        from render_lesson import _citation_marks_spec

        plan, _ = compile_plan('', {
            'level': 'L1',
            'title': '伯牙鼓琴',
            'book_citation': '——选自《吕氏春秋·本味》',
            'actions': [{
                'id': 'fulltext',
                'type': 'fulltext',
                'title': '伯牙鼓琴',
                'text': TEXT,
                'steps': [
                    {'notes': '今天我们读《伯牙鼓琴》。'},
                    {'highlight_citation': True, 'notes': '本文选自《吕氏春秋·本味》。'},
                ],
            }],
        })
        self.assertEqual(len(plan['slides']), 2)
        self.assertFalse(plan['slides'][0].get('highlight_citation'))
        self.assertTrue(plan['slides'][1].get('highlight_citation'))
        self.assertNotEqual(visual_fingerprint(plan['slides'][0]), visual_fingerprint(plan['slides'][1]))
        self.assertEqual(_citation_marks_spec(plan['slides'][0], '——选自《吕氏春秋·本味》'), [])
        self.assertEqual(_citation_marks_spec(plan['slides'][1], '——选自《吕氏春秋·本味》'), ['——选自《吕氏春秋·本味》'])
        self.assertEqual(_citation_marks_spec({'highlight_citation': '《吕氏春秋·本味》'}, '——选自《吕氏春秋·本味》'), ['《吕氏春秋·本味》'])

    def test_study_base_size_consistency(self):
        from render_lesson import LessonRenderer, compute_study_base_size

        slides = [
            {'type': 'study_wide', 'original': '伯牙鼓琴，锺子期听之。方鼓琴而志在太山。'},
            {'type': 'study_split', 'original': '少选之间而志在流水，锺子期又曰：“善哉乎鼓琴，汤汤乎若流水。”'},
            {'type': 'study_wide', 'original': 'a' * 71},
        ]
        base = compute_study_base_size(slides)
        self.assertEqual(base, 28.0)
        r = LessonRenderer(None, 'L1', {'title': '伯牙鼓琴'}, study_base_size=base)
        self.assertEqual(r._cap_study_cands('study_wide', (32, 30, 29, 28, 26, 25))[0], 28.0)
        self.assertEqual(r._cap_study_cands('study_split', (30, 29, 28, 27, 26, 25, 24))[0], 28.0)
        # Longer recap slide (<=95 chars, starts at 26) should stay at 26 and not be inflated
        self.assertEqual(r._cap_study_cands('study_wide', (26, 25, 24, 22, 20))[0], 26.0)

    def test_style_presets_and_sample_metrics_helpers(self):
        from lesson_compiler import compile_plan
        from render_lesson import (
            STYLE_PRESETS,
            format_sample_metrics_summary,
            resolve_layout_overrides,
            select_sample_slides,
        )

        self.assertEqual(set(STYLE_PRESETS), {'lyric_airy', 'prose_balanced', 'long_compact'})
        airy = resolve_layout_overrides(None, 'lyric_airy')
        compact = resolve_layout_overrides(None, 'long_compact')
        self.assertGreater(airy['fulltext']['line_spacing_delta'], 0)
        self.assertLess(airy['fulltext']['body_width_delta'], 0)
        self.assertLess(compact['fulltext']['line_spacing_delta'], 0)
        # L3 long scroll text must not graze the right wooden roller (阿房宫赋 audit)
        self.assertEqual(compact['fulltext']['body_width_delta'], 0.0)

        # Explicit overrides win per key while keeping other preset keys intact
        merged = resolve_layout_overrides(
            {'fulltext': {'line_spacing_delta': 0.15, 'font_size_delta': 1}},
            style_preset='long_compact',
        )
        self.assertEqual(merged['fulltext']['line_spacing_delta'], 0.15)
        self.assertEqual(merged['fulltext']['font_size_delta'], 1.0)
        self.assertEqual(merged['fulltext']['body_width_delta'], 0.0)

        with self.assertRaisesRegex(ValueError, 'style_preset'):
            resolve_layout_overrides({}, 'unknown_preset')

        # Compiler propagates and validates style_preset
        plan, _ = compile_plan('', {
            'level': 'L2',
            'title': '池荷',
            'style_preset': 'lyric_airy',
            'actions': [{'type': 'fulltext', 'text': TEXT, 'notes': '读全文。'}],
        })
        self.assertEqual(plan['style_preset'], 'lyric_airy')
        with self.assertRaisesRegex(ValueError, 'style_preset'):
            compile_plan('', {
                'level': 'L2',
                'title': '池荷',
                'style_preset': 'bad_preset',
                'actions': [{'type': 'fulltext', 'text': TEXT, 'notes': '读全文。'}],
            })

        # select_sample_slides includes the fullest closing board slide when present
        sampled = select_sample_slides([
            {'type': 'fulltext', 'paragraphs': [TEXT]},
            {'type': 'reading', 'marks': ['夏日开花，']},
            {'type': 'board', 'board': {'kind': 'character', 'name': '甲', 'slots': ['A', 'B'], 'visible_count': 1}},
            {'type': 'board', 'board': {'kind': 'character', 'name': '甲', 'slots': ['A', 'B'], 'visible_count': 2}},
            {'type': 'summary', 'knowledge': ['或：有的。'], 'takeaway': '总结。'},
        ])
        self.assertEqual([idx for idx, _ in sampled], [1, 2, 4, 5])

        summary_txt = format_sample_metrics_summary({
            'style_preset': 'prose_balanced',
            'pages': [{
                'sample_page': 1, 'source_page': 2, 'type': 'fulltext',
                'font_size_pt': 23.0, 'line_spacing_multiple': 1.4, 'line_count': 8,
                'last_line_fill_ratio': 0.72, 'vertical_fill_ratio': 0.74,
                'body_to_cite_gap_pt': 28.0, 'status': '舒展', 'hints': [],
            }],
        })
        self.assertIn('prose_balanced', summary_txt)
        self.assertIn('23.0pt/1.4x', summary_txt)
        self.assertIn('舒展', summary_txt)


if __name__ == '__main__':
    unittest.main()
