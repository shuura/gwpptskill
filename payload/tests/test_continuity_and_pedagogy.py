"""Regression tests for video-keyframe continuity locks, teaching logic gates, and Section 3 differentiation."""
import os
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
import com_geometry_audit as geometry
import harness_gate as gate
import lesson_compiler as compiler
from lesson_policy import content_errors
import render_lesson as render


TEXT = '池中种荷，夏日开花，或红或白。荷梗直立。荷叶形圆。'


def _write_temp_md(testcase: unittest.TestCase, text: str) -> Path:
    fd, name = tempfile.mkstemp(suffix='.md')
    os.close(fd)
    path = Path(name)
    testcase.addCleanup(lambda: path.unlink(missing_ok=True))
    path.write_text(text, encoding='utf-8')
    return path


class _FakeFont:
    def __init__(self, size=20.0):
        self.Size = size


class _FakeTextRange:
    def __init__(self, text='', left=0.0, top=0.0, width=100.0, height=24.0, size=20.0):
        self.Text = text
        self.BoundLeft = left
        self.BoundTop = top
        self.BoundWidth = width
        self.BoundHeight = height
        self.Font = _FakeFont(size)
        self.ParagraphFormat = SimpleNamespace(LeftIndent=0.0)


class _FakeTextFrame:
    def __init__(self, text=''):
        self.HasText = bool(text)
        self.TextRange = SimpleNamespace(Text=text)


class _FakeShape:
    def __init__(self, name, left, top, width, height, text='', *, size=20.0, ink=None, table=None):
        self.Name = name
        self.Left = left
        self.Top = top
        self.Width = width
        self.Height = height
        self.Type = 1
        self.HasTextFrame = bool(text) or name in ('研读｜释义',)
        self.TextFrame = _FakeTextFrame(text)
        il, it, iw, ih = ink if ink is not None else (left, top, width, height)
        self.TextFrame2 = SimpleNamespace(
            MarginLeft=0.0,
            TextRange=_FakeTextRange(text, il, it, iw, ih, size=size),
        )
        if table is not None:
            self.Table = table


class _FakeShapes(list):
    @property
    def Count(self):
        return len(self)

    def Item(self, key):
        if isinstance(key, int):
            return self[key - 1]
        for sh in self:
            if sh.Name == key:
                return sh
        raise KeyError(key)


class _FakeDeck:
    def __init__(self, slides_shapes):
        items = [SimpleNamespace(Shapes=_FakeShapes(shs)) for shs in slides_shapes]
        self.Slides = SimpleNamespace(Count=len(items), Item=lambda i: items[i - 1])


def _fake_table(col_ws, row_hs, header_cells):
    cols = SimpleNamespace(Count=len(col_ws), Item=lambda i: SimpleNamespace(Width=col_ws[i - 1]))
    rows = SimpleNamespace(Count=len(row_hs), Item=lambda i: SimpleNamespace(Height=row_hs[i - 1]))
    cell_fn = lambda r, c: SimpleNamespace(Shape=_FakeShape('cell', 0, 0, 50, 30, header_cells[c - 1] if r == 1 else ''))
    return SimpleNamespace(Columns=cols, Rows=rows, Cell=cell_fn)


class CompilerEnhancementTests(unittest.TestCase):
    def test_board_group_id_splits_on_overflow_and_reset(self):
        actions = {
            'level': 'L2',
            'title': '池荷',
            'actions': [{
                'id': 'p1',
                'type': 'study',
                'text': TEXT,
                'board_capacity': 2,
                'steps': [
                    {'red': ['种'], 'definitions': [{'word': '种', 'meaning': '种植。'}], 'notes': '种是种植。'},
                    {'red': ['或'], 'definitions': [{'word': '或', 'meaning': '有的。'}], 'notes': '或是有的。'},
                    {'red': ['直'], 'definitions': [{'word': '直', 'meaning': '笔直。'}], 'notes': '直是笔直。'},
                    {'reset_board': True, 'red': ['圆'], 'definitions': [{'word': '圆', 'meaning': '圆形。'}], 'notes': '圆是圆形。'},
                ],
            }],
        }
        plan, _ = compiler.compile_plan('', actions)
        gids = [s['board_group_id'] for s in plan['slides']]
        self.assertEqual(gids, ['p1#b1', 'p1#b1', 'p1#b2', 'p1#b3'])

    def test_board_and_table_emit_group_id(self):
        plan, _ = compiler.compile_plan('', {
            'level': 'L2',
            'title': '池荷',
            'actions': [
                {
                    'id': 'char',
                    'type': 'board',
                    'steps': [
                        {'board': {'kind': 'character', 'name': '荷', 'slots': ['直', '圆'], 'visible_count': 1}, 'notes': '直。'},
                        {'board': {'kind': 'character', 'name': '荷', 'slots': ['直', '圆'], 'visible_count': 2}, 'notes': '圆。'},
                    ],
                },
                {
                    'id': 'tbl',
                    'type': 'table',
                    'headers': ['部位', '特点'],
                    'steps': [
                        {'rows': [['梗', '直']], 'notes': '梗直。'},
                        {'rows': [['梗', '直'], ['叶', '圆']], 'notes': '叶圆。'},
                    ],
                },
            ],
        })
        self.assertEqual([s['board_group_id'] for s in plan['slides']], ['char#g1', 'char#g1', 'tbl#g1', 'tbl#g1'])

    def test_appreciation_accumulate_marks_and_default_blue_color(self):
        actions = {
            'level': 'L2',
            'title': '池荷',
            'actions': [
                {'type': 'fulltext', 'text': TEXT, 'notes': '读全文。'},
                {
                    'id': 'app',
                    'type': 'appreciation',
                    'text': TEXT,
                    'accumulate_marks': True,
                    'steps': [
                        {'theme_tag': '花色美', 'marks': ['夏日开花，'], 'notes': '看开花。'},
                        {'marks': ['或红或白。'], 'notes': '看颜色。'},
                        {'theme_tag': '形态佳', 'marks': ['荷梗直立。'], 'notes': '看荷梗。'},
                        {'reset_marks': True, 'marks': ['荷叶形圆。'], 'notes': '重置后看荷叶。'},
                        {'clear_marks': True, 'notes': '清空看全貌。'},
                    ],
                },
                {
                    'id': 'app2',
                    'type': 'appreciation',
                    'text': TEXT,
                    'color': 'green',
                    'marks': ['荷叶形圆。'],
                    'notes': '显式绿色。',
                },
            ],
        }
        plan, _ = compiler.compile_plan('', actions)
        app_slides = plan['slides'][1:6]
        self.assertEqual([s['marks'] for s in app_slides[:4]], [
            ['夏日开花，'],
            ['夏日开花，', '或红或白。'],
            ['荷梗直立。'],
            ['荷叶形圆。'],
        ])
        self.assertFalse(app_slides[4].get('marks'))
        self.assertEqual([s.get('theme_tag') for s in app_slides], ['花色美', '花色美', '形态佳', '形态佳', None])
        self.assertEqual(app_slides[0]['color'], 'blue')
        self.assertEqual(plan['slides'][6]['color'], 'green')

    def test_pedagogy_plan_passthrough(self):
        ped = {'driving_question': '荷花有什么特点？', 'study_loops': 1, 'sec3_archetype': 'viewpoint_dashed'}
        plan, _ = compiler.compile_plan('', {
            'level': 'L2',
            'title': '池荷',
            'pedagogy_plan': ped,
            'actions': [{'type': 'fulltext', 'text': TEXT, 'notes': '读全文。'}],
        })
        self.assertEqual(plan['pedagogy_plan'], ped)


class PolicyAndGateTests(unittest.TestCase):
    def test_empty_study_split_blocked_unless_syntax(self):
        empty_plan = {'level': 'L2', 'slides': [{'type': 'study_split', 'original': TEXT, 'notes': '引入。'}]}
        self.assertTrue(any('右栏词义板为空' in e for e in content_errors(empty_plan)))
        syntax_plan = {'level': 'L2', 'slides': [{'type': 'study_split', 'original': TEXT, 'syntax': {'text': '判断句'}, 'notes': '讲句式。'}]}
        self.assertEqual(content_errors(syntax_plan), [])

    def test_study_loop_thrash_warning(self):
        src = _write_temp_md(self, f'【出示「{TEXT}」】引入。种是种植。过渡。或是有的。')
        plan = {
            'level': 'L2',
            'slides': [
                {'type': 'study_wide', 'original': TEXT, 'notes': '引入。'},
                {'type': 'study_split', 'original': TEXT, 'red': ['种'], 'definitions': [{'word': '种', 'text': '种：种植。'}], 'notes': '种是种植。'},
                {'type': 'study_wide', 'original': TEXT, 'notes': '过渡。'},
                {'type': 'study_split', 'original': TEXT, 'red': ['或'], 'definitions': [{'word': '或', 'text': '或：有的。'}], 'notes': '或是有的。'},
            ],
        }
        errs, warns = gate.check_plan(plan, transcript_path=src)
        self.assertEqual(errs, [])
        self.assertTrue(any('往返切屏' in w for w in warns))

    def test_summary_full_recovery_is_hard_error_and_overrideable(self):
        plan = {
            'level': 'L2',
            'slides': [
                {'type': 'study_split', 'original': TEXT, 'red': ['种'], 'definitions': [{'word': '种', 'text': '种：种植。'}], 'notes': '种是种植。'},
                {'type': 'study_split', 'original': TEXT, 'red': ['或'], 'definitions': [{'word': '或', 'text': '或：有的。'}], 'notes': '或是有的。'},
                {'type': 'summary', 'knowledge': ['种：种植。'], 'takeaway': '写荷之美。', 'notes': '总结。'},
            ],
        }
        errs, _ = gate.check_plan(plan)
        self.assertTrue(any('遗漏了语段研读已讲词条' in e and '或' in e for e in errs))
        plan['slides'][-1]['allow_partial_summary'] = True
        errs2, _ = gate.check_plan(plan)
        self.assertFalse(any('遗漏了语段研读已讲词条' in e for e in errs2))

    def test_sec3_all_orange_no_distinct_visual_warns(self):
        plan = {
            'level': 'L2',
            'slides': [
                {'type': 'appreciation', 'paragraphs': [TEXT], 'marks': ['夏日开花，'], 'color': 'orange', 'notes': '看开花。'},
                {'type': 'appreciation', 'paragraphs': [TEXT], 'marks': ['荷梗直立。'], 'color': 'orange', 'notes': '看荷梗。'},
            ],
        }
        _, warns = gate.check_plan(plan)
        self.assertTrue(any('橙黄刷条' in w for w in warns))
        for s in plan['slides']:
            s['color'] = 'blue'
        _, warns_blue = gate.check_plan(plan)
        self.assertFalse(any('橙黄刷条' in w for w in warns_blue))


class RenderHelperContinuityTests(unittest.TestCase):
    def test_resolve_continuity_groups(self):
        slides = [
            {'type': 'fulltext', 'paragraphs': [TEXT]},
            {'type': 'study_split', 'original': TEXT, 'definitions': [{'text': '种：种植。'}]},
            {'type': 'study_split', 'original': TEXT, 'definitions': [{'text': '种：种植。'}, {'text': '或：有的。'}]},
            {'type': 'appreciation', 'section': '景物品读', 'paragraphs': [TEXT], 'theme_tag': '花色'},
            {'type': 'appreciation', 'section': '景物品读', 'paragraphs': [TEXT], 'theme_tag': '花色美且形态端正'},
            {'type': 'board', 'board': {'kind': 'character', 'name': '荷', 'slots': ['A', 'B', 'C', 'D', 'E', 'F'], 'visible_count': 1}},
            {'type': 'board', 'board': {'kind': 'character', 'name': '荷', 'slots': ['A', 'B', 'C', 'D', 'E', 'F'], 'visible_count': 6, 'group_boxes': [{'row': 1}], 'footer': '总结'}},
            {'type': 'board', 'board': {'kind': 'badges', 'slots': ['一', '二', '三'], 'visible_count': 1}},
            {'type': 'board', 'board': {'kind': 'badges', 'slots': ['一', '二', '三'], 'visible_count': 3, 'title': '要点'}},
            {'type': 'board', 'board': {'kind': 'numbered_list', 'slots': [{'title': '盯得住。', 'text': '“尔先学不瞬”'}, {'title': '看得清。', 'text': '“视小如大”'}], 'visible_count': 1}},
            {'type': 'board', 'board': {'kind': 'numbered_list', 'slots': [{'title': '盯得住。', 'text': '“尔先学不瞬”'}, {'title': '看得清。', 'text': '“视小如大”'}], 'visible_count': 2, 'title': '基本功', 'footer': '打牢基础'}},
            {'type': 'table', 'headers': ['项', '值'], 'rows': [['甲', '1']]},
            {'type': 'table', 'headers': ['项', '值'], 'rows': [['甲', '1'], ['乙', '2222222222']]},
        ]
        groups = render.resolve_continuity_groups(slides)
        self.assertEqual(groups['split_def_group_by_idx'][1], groups['split_def_group_by_idx'][2])
        self.assertEqual(len(groups['split_def_final'][groups['split_def_group_by_idx'][1]]['definitions']), 2)
        self.assertEqual(groups['theme_tag_max_len'][('景物品读', 'viewpoint_dashed')], len('花色美且形态端正'))
        cgid = groups['board_group_by_idx'][5]
        self.assertEqual(cgid, groups['board_group_by_idx'][6])
        self.assertTrue(groups['board_group_state'][cgid]['has_footer'])
        self.assertTrue(groups['board_group_state'][cgid]['has_group_boxes'])
        bgid = groups['board_group_by_idx'][7]
        self.assertEqual(bgid, groups['board_group_by_idx'][8])
        self.assertTrue(groups['board_group_state'][bgid]['has_title'])
        ngid = groups['board_group_by_idx'][9]
        self.assertEqual(ngid, groups['board_group_by_idx'][10])
        self.assertTrue(groups['board_group_state'][ngid]['has_title'])
        self.assertTrue(groups['board_group_state'][ngid]['has_footer'])
        self.assertEqual(len(groups['board_group_state'][ngid]['slots']), 2)
        tgid = groups['table_group_by_idx'][11]
        self.assertEqual(tgid, groups['table_group_by_idx'][12])
        tstate = groups['table_group_state'][tgid]
        self.assertEqual(tstate['col_weights'][1], 11.5)
        self.assertEqual(tstate['hdr_h'], 52.0)
        self.assertEqual(tstate['box'][0], 134.0)
        self.assertEqual(tstate['box'][2], 684.0)

    def test_collect_slide_injections_new_components_and_bamboo(self):
        plan = {
            'level': 'L2',
            'slides': [
                {'type': 'fulltext', 'paragraphs': [TEXT]},
                {'type': 'prompt', 'question': '为什么？'},
                {'type': 'prompt', 'prompt_kind': 'bar', 'question': '为什么？'},
                {'type': 'appreciation', 'section': '人物品读', 'paragraphs': [TEXT], 'theme_tag': '淡泊名利', 'marks': ['夏日开花，']},
                {'type': 'board', 'section': '人物品读', 'board': {'kind': 'badges', 'slots': ['甲', '乙', '丙']}},
                {'type': 'board', 'section': '人物品读', 'board': {'kind': 'numbered_list', 'slots': [{'title': '一。', 'text': '甲'}]}},
                {'type': 'table', 'section': '人物品读', 'headers': ['A', 'B'], 'rows': [['1', '2']]},
            ],
        }
        inj = render.collect_slide_injections(plan, 'L2')
        self.assertIn(('M', 4, 14), inj[2])
        self.assertIn(('M', 4, 15), inj[3])
        self.assertFalse(any(src == 'M' and pg == 9 for src, pg, _ in inj.get(4, [])))
        self.assertIn(('M', 2, 34), inj[4])  # default blue brush injected on appreciation
        self.assertNotIn(('L1', 2, 6), inj.get(4, []))
        self.assertNotIn(('L1', 2, 6), inj.get(5, []))
        self.assertNotIn(('L1', 2, 6), inj.get(6, []))
        self.assertEqual(inj.get(6, []), [])
        self.assertNotIn(('L1', 2, 6), inj.get(7, []))

    def test_align_citation_to_board_locks_to_frame(self):
        cite = _FakeShape('研读｜出处', 100.0, 300.0, 120.0, 24.0, '——选自《荷》')
        body = _FakeShape('研读｜原文', 150.0, 180.0, 160.0, 40.0, '短句')
        with patch.object(render, '_visual_ink_right', side_effect=lambda sh: sh.Left + sh.Width):
            render.align_citation_to_board(cite, 116.5, 391.8, right_pad=36.0, body_sh=body, lock_to_frame=True)
        self.assertAlmostEqual(cite.Left + cite.Width, 116.5 + 391.8 - 36.0, places=2)


class ComContinuityAuditTests(unittest.TestCase):
    def _codes(self, deck):
        return [e['code'] for e in geometry.audit_open_deck(deck)['errors']]

    def test_chrome_and_fulltext_anchor_drift_detected(self):
        bad = _FakeDeck([
            [
                _FakeShape('通读｜卷轴背景', 0, 0, 960, 540),
                _FakeShape('通读｜环节横幅', -0.1, -3.2, 472.5, 86.3),
                _FakeShape('全文｜篇名', 180, 80.0, 600, 32, '池荷'),
            ],
            [
                _FakeShape('研读｜背景', 0, 0, 960, 540),
                _FakeShape('研读｜横幅', -0.1, 0.0, 472.5, 86.3),
                _FakeShape('全文｜篇名', 180, 82.0, 600, 32, '池荷'),
            ],
        ])
        codes = self._codes(bad)
        self.assertIn('横幅或背景跳动', codes)
        self.assertIn('全文锚点跳动', codes)

        good = _FakeDeck([
            [
                _FakeShape('通读｜卷轴背景', 0, 0, 960, 540),
                _FakeShape('通读｜环节横幅', -0.1, 0.0, 472.5, 86.3),
                _FakeShape('全文｜篇名', 180, 86.0, 600, 32, '池荷'),
            ],
            [
                _FakeShape('研读｜背景', 0, 0, 960, 540),
                _FakeShape('研读｜横幅', -0.1, 0.0, 472.5, 86.3),
                _FakeShape('全文｜篇名', 180, 86.0, 600, 32, '池荷'),
            ],
        ])
        self.assertEqual(geometry.audit_open_deck(good)['errors'], [])

    def test_split_frame_empty_board_and_font_shrink_detected(self):
        bad = _FakeDeck([
            [
                _FakeShape('研读｜左板', 116.5, 87.8, 391.8, 364.4),
                _FakeShape('研读｜出处', 200, 380, 200, 24, '——选自《荷》'),
                _FakeShape('研读｜原文', 150, 180, 300, 60, TEXT),
                _FakeShape('研读｜词义板', 520, 120, 340, 300),
                _FakeShape('研读｜释义', 538, 212, 298, 196, '种：种植。', size=24.0),
            ],
            [
                _FakeShape('研读｜左板', 116.5, 87.8, 391.8, 390.0),
                _FakeShape('研读｜出处', 200, 405, 200, 24, '——选自《荷》'),
                _FakeShape('研读｜原文', 150, 180, 300, 60, TEXT),
                _FakeShape('研读｜词义板', 520, 120, 340, 300),
                _FakeShape('研读｜释义', 538, 212, 298, 196, '种：种植。\r或：有的。', size=20.0),
            ],
            [
                _FakeShape('研读｜词义板', 520, 120, 340, 300),
                _FakeShape('研读｜释义', 538, 212, 298, 196, ''),
            ],
        ])
        codes = self._codes(bad)
        self.assertIn('底框跨页跳动', codes)
        self.assertIn('出处跨页跳动', codes)
        self.assertIn('释义同板跳字号', codes)
        self.assertIn('分栏词义板空白', codes)

    def test_progressive_character_badge_and_table_jump_detected(self):
        bad = _FakeDeck([
            [
                _FakeShape('板子｜人物底板', 168, 158, 624, 238),
                _FakeShape('板子｜人物胶囊', 400, 138, 160, 46, '荷'),
                _FakeShape('板子｜特质胶囊｜1', 220, 226.3, 120, 38, '直立'),
            ],
            [
                _FakeShape('板子｜人物底板', 168, 158, 624, 268),
                _FakeShape('板子｜人物胶囊', 400, 138, 160, 46, '荷'),
                _FakeShape('板子｜特质胶囊｜1', 220, 222.7, 120, 38, '直立'),
            ],
            [_FakeShape('板子｜圆徽章｜1', 200, 185, 162, 162, '一')],
            [_FakeShape('板子｜圆徽章｜1', 180, 185, 162, 162, '一')],
            [_FakeShape('课件｜原生表格', 126, 116, 708, 120, table=_fake_table([200, 508], [60, 60], ('项', '值')))],
            [_FakeShape('课件｜原生表格', 126, 116, 708, 180, table=_fake_table([250, 458], [60, 60, 60], ('项', '值')))],
        ])
        codes = self._codes(bad)
        self.assertGreaterEqual(codes.count('组件渐进跳位'), 2)
        self.assertIn('表格渐进跳位', codes)

    def test_non_fulltext_bamboo_rejected(self):
        bad = _FakeDeck([
            [
                _FakeShape('通读｜卷轴背景', 0, 0, 960, 540),
                _FakeShape('通读｜环节横幅', -0.1, 0.0, 472.5, 86.3),
                _FakeShape('全文｜竹叶', 867.8, 445.6, 92.2, 98.7),
            ],
            [
                _FakeShape('品读｜背景', 0, 0, 960, 540),
                _FakeShape('品读｜横幅', -0.1, 0.0, 472.5, 86.3),
                _FakeShape('全文｜竹叶', 867.8, 445.6, 92.2, 98.7),
            ],
        ])
        codes = self._codes(bad)
        self.assertEqual(codes.count('非全文页残留竹叶'), 2)

        good = _FakeDeck([
            [
                _FakeShape('全文｜方框背景', 0, 0, 960, 540),
                _FakeShape('全文｜竹叶', 867.8, 445.6, 92.2, 98.7),
            ],
            [
                _FakeShape('通读｜卷轴背景', 0, 0, 960, 540),
                _FakeShape('通读｜环节横幅', -0.1, 0.0, 472.5, 86.3),
            ],
        ])
        self.assertEqual(geometry.audit_open_deck(good)['errors'], [])


class JichangTrialRegressionTests(unittest.TestCase):
    def test_final_review_kind_prompt_in_reading_section(self):
        import final_review
        from xml.etree import ElementTree as ET

        def _make_sp(nm, txt=''):
            sp = ET.Element(final_review.P + 'sp')
            nv = ET.SubElement(sp, final_review.P + 'nvSpPr')
            ET.SubElement(nv, final_review.P + 'cNvPr', id='1', name=nm)
            if txt:
                tb = ET.SubElement(sp, final_review.P + 'txBody')
                p = ET.SubElement(tb, final_review.A + 'p')
                r = ET.SubElement(p, final_review.A + 'r')
                t = ET.SubElement(r, final_review.A + 't')
                t.text = txt
            return sp

        ss = [
            _make_sp('交互｜背景'),
            _make_sp('交互｜横幅'),
            _make_sp('交互｜标题', '古文通读'),
            _make_sp('交互｜思考板', '想一想：为什么？'),
        ]
        self.assertEqual(final_review.kind(ss, 9), '其他研读')

    def test_mid_word_inline_pinyin_and_fullwidth_parens(self):
        from lesson_policy import authorized_headwords, definition_headword
        from study_group import normalize_pinyin_parens

        self.assertEqual(definition_headword({'text': '彀(gòu)弓：拉开弓。'}), '彀弓')
        self.assertEqual(definition_headword({'text': '彀（gòu）弓：拉开弓。'}), '彀弓')
        self.assertEqual(definition_headword({'text': '偃（yǎn）卧：仰面躺着。'}), '偃卧')
        self.assertEqual(definition_headword({'text': '衣（yì）：穿。'}), '衣')
        self.assertEqual(definition_headword({'text': '或（有的）：……'}), '或')
        self.assertEqual(
            authorized_headwords('【词义板：彀（gòu）弓＝拉开弓 偃(yǎn)卧＝仰面躺着】'),
            {'彀弓', '偃卧'},
        )
        self.assertEqual(normalize_pinyin_parens('衣(yì)：穿。'), '衣（yì）：穿。')
        self.assertEqual(normalize_pinyin_parens('彀(gòu)弓：拉开弓。'), '彀（gòu）弓：拉开弓。')
        self.assertEqual(render._inject_inline_pinyin('衣：穿。', 'yì'), '衣（yì）：穿。')

    def test_summary_recovery_matches_mid_word_inline_pinyin(self):
        plan = {
            'level': 'L1',
            'slides': [
                {
                    'type': 'study_split',
                    'original': '彀弓而兽伏鸟下。',
                    'red': ['彀弓'],
                    'definitions': [{'text': '彀（gòu）弓：拉开弓。'}],
                    'notes': '彀弓是拉开弓。',
                },
                {
                    'type': 'study_split',
                    'original': '偃卧其妻之机下。',
                    'red': ['偃卧'],
                    'definitions': [{'text': '偃（yǎn）卧：仰面躺着。'}],
                    'notes': '偃卧是仰面躺着。',
                },
                {
                    'type': 'summary',
                    'knowledge': ['彀（gòu）弓：拉开弓。', '偃（yǎn）卧：仰面躺着。'],
                    'takeaway': '打牢基础。',
                    'notes': '总结。',
                },
            ],
        }
        errs, _ = gate.check_plan(plan)
        self.assertEqual(errs, [])


class Style01And06Tests(unittest.TestCase):
    def test_numbered_list_dict_items_grounded_and_distinct(self):
        src = _write_temp_md(
            self,
            '【标题页】\n'
            '纪昌学射，飞卫曰尔先学不瞬，而后可言射矣。视小如大，视微如著，而后告我。\n'
            '这说明盯得住、看得清很重要。',
        )
        plan = {
            'level': 'L1',
            'slides': [
                {
                    'type': 'appreciation',
                    'section': '道理品读',
                    'paragraphs': ['尔先学不瞬，而后可言射矣。'],
                    'marks': ['尔先学不瞬'],
                    'color': 'orange',
                    'notes': '飞卫曰尔先学不瞬，而后可言射矣。',
                },
                {
                    'type': 'appreciation',
                    'section': '道理品读',
                    'paragraphs': ['视小如大，视微如著，而后告我。'],
                    'marks': ['视小如大'],
                    'color': 'orange',
                    'notes': '视小如大，视微如著，而后告我。',
                },
                {
                    'type': 'board',
                    'section': '道理品读',
                    'board': {
                        'kind': 'numbered_list',
                        'slots': [
                            {'title': '盯得住。', 'text': '“尔先学不瞬”'},
                            {'title': '看得清。', 'text': '“视小如大，视微如著”'},
                        ],
                        'visible_count': 2,
                    },
                    'notes': '这说明盯得住、看得清很重要。',
                },
            ],
        }
        errs, warns = gate.check_plan(plan, transcript_path=src)
        self.assertEqual(errs, [])
        self.assertFalse(any('橙黄刷条' in w for w in warns))

    def test_parse_numbered_item_variants(self):
        self.assertEqual(
            render._parse_numbered_item({'title': '盯得住。', 'text': '“尔先学不瞬”'}, 1),
            ('1', '盯得住。', '“尔先学不瞬”'),
        )
        self.assertEqual(
            render._parse_numbered_item({'lead': '步骤二', 'desc': '练习眼力', 'num': '二'}, 2),
            ('二', '步骤二', '练习眼力'),
        )
        self.assertEqual(
            render._parse_numbered_item('盯得住。“尔先学不瞬”', 1),
            ('1', '盯得住。', '“尔先学不瞬”'),
        )
        self.assertEqual(
            render._parse_numbered_item('要点：先练不瞬', 3),
            ('3', '要点：', '先练不瞬'),
        )

    def test_com_audit_numlist_and_table_frame_drift(self):
        bad = _FakeDeck([
            [
                _FakeShape('板子｜序号外框', 150.0, 140.0, 652.0, 260.0),
                _FakeShape('板子｜序号圆点｜1', 260.0, 190.0, 34.0, 34.0, '1'),
                _FakeShape('板子｜序号正文｜1', 312.0, 186.0, 500.0, 42.0, '短句'),
            ],
            [
                _FakeShape('板子｜序号外框', 150.0, 146.0, 652.0, 260.0),
                _FakeShape('板子｜序号圆点｜1', 260.0, 196.0, 34.0, 34.0, '1'),
            ],
            [
                _FakeShape('表格｜外框', 120.0, 134.0, 712.0, 224.0),
                _FakeShape('课件｜原生表格', 134.0, 148.0, 684.0, 196.0, table=_fake_table([456, 228], [52, 72, 72], ('原文', '基本功'))),
            ],
            [
                _FakeShape('表格｜外框', 124.0, 134.0, 712.0, 296.0),
                _FakeShape('课件｜原生表格', 134.0, 148.0, 684.0, 268.0, table=_fake_table([456, 228], [52, 72, 72, 72], ('原文', '基本功'))),
            ],
        ])
        codes = [e['code'] for e in geometry.audit_open_deck(bad)['errors']]
        self.assertGreaterEqual(codes.count('组件渐进跳位'), 2)
        self.assertIn('表格渐进跳位', codes)
        self.assertNotIn('横条板右空失衡', codes)

        good = _FakeDeck([
            [
                _FakeShape('板子｜序号外框', 150.0, 140.0, 652.0, 260.0),
                _FakeShape('板子｜序号圆点｜1', 260.0, 190.0, 34.0, 34.0, '1', ink=(270.0, 198.0, 14.0, 18.0)),
                _FakeShape('板子｜序号正文｜1', 312.0, 186.0, 500.0, 42.0, '短句', ink=(312.0, 195.0, 44.0, 24.0)),
            ],
            [
                _FakeShape('板子｜序号外框', 150.0, 140.0, 652.0, 260.0),
                _FakeShape('板子｜序号圆点｜1', 260.0, 190.0, 34.0, 34.0, '1', ink=(270.0, 198.0, 14.0, 18.0)),
                _FakeShape('板子｜序号圆点｜2', 260.0, 252.0, 34.0, 34.0, '2', ink=(270.0, 260.0, 14.0, 18.0)),
            ],
            [
                _FakeShape('表格｜外框', 120.0, 134.0, 712.0, 224.0),
                _FakeShape('课件｜原生表格', 134.0, 148.0, 684.0, 196.0, table=_fake_table([456, 228], [52, 72, 72], ('原文', '基本功'))),
            ],
            [
                _FakeShape('表格｜外框', 120.0, 134.0, 712.0, 296.0),
                _FakeShape('课件｜原生表格', 134.0, 148.0, 684.0, 268.0, table=_fake_table([456, 228], [52, 72, 72, 72], ('原文', '基本功'))),
            ],
        ])
        self.assertEqual(geometry.audit_open_deck(good)['errors'], [])


if __name__ == '__main__':
    unittest.main()
