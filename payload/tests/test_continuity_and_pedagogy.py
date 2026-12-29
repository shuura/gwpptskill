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
import final_review
import harness_gate as gate
import lesson_compiler as compiler
import lesson_policy as policy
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
                {'type': 'study_split', 'original': TEXT, 'highlight': '池中种荷，夏日开花，', 'red': ['种'], 'definitions': [{'word': '种', 'text': '种：种植。'}], 'notes': '种是种植。'},
                {'type': 'study_wide', 'original': TEXT, 'notes': '过渡。'},
                {'type': 'study_split', 'original': TEXT, 'highlight': '或红或白。', 'red': ['或'], 'definitions': [{'word': '或', 'text': '或：有的。'}], 'notes': '或是有的。'},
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
        self.assertEqual(groups['theme_tag_max_len'][('景物品读', 'point_tag')], len('花色美且形态端正'))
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
                    'highlight': '彀弓而兽伏鸟下。',
                    'red': ['彀弓'],
                    'definitions': [{'text': '彀（gòu）弓：拉开弓。'}],
                    'notes': '彀弓是拉开弓。',
                },
                {
                    'type': 'study_split',
                    'original': '偃卧其妻之机下。',
                    'highlight': '偃卧其妻之机下。',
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


class QuoteBrushTests(unittest.TestCase):
    def _expand_text(self, full, target):
        start = full.index(target)
        ns, nc = render.expand_matched_quotes(full, start, len(target))
        return full[ns:ns + nc]

    def test_expand_matched_quotes_full_pairs_and_nested(self):
        line1 = '飞卫曰：“尔先学不瞬，而后可言射矣。”'
        self.assertEqual(self._expand_text(line1, '尔先学不瞬，而后可言射矣。'), '“尔先学不瞬，而后可言射矣。”')
        self.assertEqual(self._expand_text(line1, '尔先学不瞬，而后可言射矣'), '“尔先学不瞬，而后可言射矣。”')
        line2 = '飞卫高蹈拊膺曰：“汝得之矣！”'
        self.assertEqual(self._expand_text(line2, '汝得之矣！'), '“汝得之矣！”')
        line3 = '曰：「不可。’'
        self.assertEqual(self._expand_text(line3, '不可。'), '不可。')
        self.assertEqual(self._expand_text('师曰：「尔先学不瞬。」', '尔先学不瞬'), '「尔先学不瞬。」')
        self.assertEqual(self._expand_text('师曰：‘尔先学不瞬。’', '尔先学不瞬。'), '‘尔先学不瞬。’')
        # Unmatched inner opening/closing quote closed at immediate boundary
        self.assertEqual(self._expand_text(line1, '飞卫曰：“尔先学不瞬，而后可言射矣。'), line1)
        self.assertEqual(self._expand_text(line1, '尔先学不瞬，而后可言射矣。”'), '“尔先学不瞬，而后可言射矣。”')
        # Nested quotes
        nested = '甲曰：“乙云‘善’。”'
        self.assertEqual(self._expand_text(nested, '乙云‘善’。'), '“乙云‘善’。”')

    def test_expand_matched_quotes_keeps_partial_clauses_unchanged(self):
        line = '飞卫曰：“尔先学不瞬，而后可言射矣。”'
        self.assertEqual(self._expand_text(line, '尔先学不瞬'), '尔先学不瞬')
        self.assertEqual(self._expand_text(line, '而后可言射矣。'), '而后可言射矣。')

    def test_expand_merged_quote_spans_prevents_sibling_collision(self):
        line = '飞卫曰：“尔先学不瞬，而后可言射矣。”'
        # Two different colors splitting one quote: neither should grab a half-quote
        s1 = line.index('尔先学不瞬，')
        s2 = line.index('而后可言射矣。')
        merged = [
            ('brush', 'orange', s1, len('尔先学不瞬，')),
            ('brush', 'blue', s2, len('而后可言射矣。')),
        ]
        self.assertEqual(render.expand_merged_quote_spans(merged, line), merged)

        # Speaker mark already claims opening quote; quote mark must not overlap it
        speaker = '飞卫曰：“'
        body = '尔先学不瞬，而后可言射矣。'
        merged2 = [
            ('brush', 'blue', 0, len(speaker)),
            ('brush', 'orange', len(speaker), len(body)),
        ]
        expanded2 = render.expand_merged_quote_spans(merged2, line)
        # First span closes the quote? Wait: no, closing quote is blocked by body; body cannot grab opening quote owned by speaker.
        self.assertEqual(expanded2[1], merged2[1])
        self.assertEqual(expanded2[0], merged2[0])

    def test_char_boxes_keeps_narrow_curly_quotes_full_advance(self):
        def _run(full, width_map):
            size = 24.0
            glyphs = {}
            x = 100.0
            for idx, ch in enumerate(full):
                w = width_map[ch] * size
                glyphs[idx + 1] = SimpleNamespace(BoundLeft=x, BoundTop=200.0, BoundWidth=w)
                x += w
            fake_sh = SimpleNamespace(
                Left=90.0,
                Top=190.0,
                Width=500.0,
                Height=100.0,
                TextFrame2=SimpleNamespace(
                    MarginLeft=0.0,
                    MarginTop=0.0,
                    MarginRight=0.0,
                    MarginBottom=0.0,
                    VerticalAnchor=1,
                    TextRange=SimpleNamespace(
                        Font=SimpleNamespace(Size=size, NameFarEast='霞鹜文楷 GB'),
                        ParagraphFormat=SimpleNamespace(
                            LineRuleWithin=0,
                            SpaceWithin=34.0,
                            SpaceAfter=0.0,
                            FirstLineIndent=0.0,
                            Alignment=1,
                        ),
                    ),
                ),
                TextFrame=SimpleNamespace(
                    TextRange=SimpleNamespace(ParagraphFormat=SimpleNamespace(HangingPunctuation=0))
                ),
            )
            render.clear_render_caches()
            with patch.object(render, 'characters', return_value=lambda start, length: glyphs[start]):
                return render.char_boxes(fake_sh, full=full), glyphs

        # Proportional narrow curly quotes (LXGW WenKai GB ~0.35em) must not be sliced at 0.45w
        boxes_narrow, glyphs_narrow = _run('“尔”', {'“': 0.35, '尔': 1.0, '”': 0.35})
        self.assertAlmostEqual(boxes_narrow[0][0], glyphs_narrow[1].BoundLeft, places=4)
        self.assertAlmostEqual(boxes_narrow[0][2], glyphs_narrow[1].BoundLeft + glyphs_narrow[1].BoundWidth, places=4)
        self.assertAlmostEqual(boxes_narrow[2][0], glyphs_narrow[3].BoundLeft, places=4)
        self.assertAlmostEqual(boxes_narrow[2][2], glyphs_narrow[3].BoundLeft + glyphs_narrow[3].BoundWidth, places=4)

        # Full-width curly quotes (1.0em) and full-width corner quotes 「」 still tighten at 0.45w
        boxes_wide, glyphs_wide = _run('“「尔」”', {'“': 1.0, '「': 1.0, '尔': 1.0, '」': 1.0, '”': 1.0})
        self.assertAlmostEqual(boxes_wide[0][0], glyphs_wide[1].BoundLeft + glyphs_wide[1].BoundWidth * 0.45, places=4)
        self.assertAlmostEqual(boxes_wide[1][0], glyphs_wide[2].BoundLeft + glyphs_wide[2].BoundWidth * 0.45, places=4)
        self.assertAlmostEqual(boxes_wide[3][2], glyphs_wide[4].BoundLeft + glyphs_wide[4].BoundWidth * 0.45, places=4)
        self.assertAlmostEqual(boxes_wide[4][2], glyphs_wide[5].BoundLeft + glyphs_wide[5].BoundWidth * 0.45, places=4)

    def test_closing_quote_right_pad_compensates_brush_recess(self):
        self.assertAlmostEqual(
            render._brush_right_pad('“尔先学不瞬。”', 8, 26.0),
            26.0 * 0.10 + render.BRUSH_SEAM_OVERLAP,
            places=4,
        )
        self.assertAlmostEqual(
            render._brush_right_pad('‘善’', 3, 22.0),
            22.0 * 0.10 + render.BRUSH_SEAM_OVERLAP,
            places=4,
        )
        self.assertIsNone(render._brush_right_pad('尔先学不瞬。', 6, 26.0))
        base = render.brush_rect((100.0, 200.0, 300.0, 226.0), 26.0, fixed_offset=True)
        padded = render.brush_rect(
            (100.0, 200.0, 300.0, 226.0),
            26.0,
            fixed_offset=True,
            right_pad=26.0 * 0.10 + render.BRUSH_SEAM_OVERLAP,
        )
        self.assertAlmostEqual(padded[0], base[0], places=4)
        self.assertAlmostEqual(padded[2] - base[2], render.BRUSH_SEAM_OVERLAP, places=4)


class WideLayoutAndThinkBoardTests(unittest.TestCase):
    def test_wide_base_size_decoupled_from_long_study_split(self):
        # 东坡画扇-style lesson: long split passage (95..112 chars) + shorter wide passage (61 chars)
        slides_short_wide = [
            {'type': 'study_split', 'original': 'a' * 95},
            {'type': 'study_wide', 'original': 'b' * 61},
        ]
        self.assertEqual(render.compute_study_base_size(slides_short_wide), 20.0)
        wide_base_1 = render.compute_study_wide_base_size(slides_short_wide)
        self.assertEqual(wide_base_1, 26.0)
        r1 = render.LessonRenderer(
            None, 'L2', {'title': '东坡画扇'},
            study_base_size=render.compute_study_base_size(slides_short_wide),
            study_wide_base_size=wide_base_1,
        )
        self.assertEqual(r1._cap_study_cands('study_split', (20, 19, 18))[0], 20.0)
        self.assertEqual(r1._cap_study_cands('study_wide', render._study_wide_cands(61))[0], 26.0)
        self.assertEqual(r1._cap_study_cands('appreciation', (26, 25, 24, 22, 20))[0], 26.0)

        slides_long_wide = [
            {'type': 'study_split', 'original': 'a' * 112},
            {'type': 'study_wide', 'original': 'b' * 61},
            {'type': 'study_wide', 'original': 'c' * 112},
        ]
        self.assertEqual(render.compute_study_base_size(slides_long_wide), 18.5)
        wide_base_2 = render.compute_study_wide_base_size(slides_long_wide)
        self.assertEqual(wide_base_2, 24.0)
        r2 = render.LessonRenderer(
            None, 'L2', {'title': '东坡画扇'},
            study_base_size=18.5,
            study_wide_base_size=wide_base_2,
        )
        self.assertEqual(r2._cap_study_cands('study_wide', render._study_wide_cands(61))[0], 24.0)

        # Short L1 lesson keeps wide aligned with split base (28pt)
        slides_l1 = [
            {'type': 'study_split', 'original': 'a' * 29},
            {'type': 'study_wide', 'original': 'b' * 21},
        ]
        self.assertEqual(render.compute_study_base_size(slides_l1), 28.0)
        self.assertEqual(render.compute_study_wide_base_size(slides_l1), 28.0)

    def test_study_wide_line_ratio_floor_above_cramped_128(self):
        self.assertEqual(render._study_wide_line_ratio(26), 1.45)
        self.assertEqual(render._study_wide_line_ratio(24), 1.45)
        self.assertEqual(render._study_wide_line_ratio(22), 1.40)
        self.assertEqual(render._study_wide_line_ratio(20), 1.35)
        self.assertGreater(render._study_wide_line_ratio(18.5), 1.28)

    def test_material_slide4_think_board_uses_explicit_sage_template(self):
        import zipfile
        from xml.etree import ElementTree as ET
        from study_group import MATERIAL

        ns = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
              'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
        with zipfile.ZipFile(MATERIAL, 'r') as z:
            root = ET.fromstring(z.read('ppt/slides/slide4.xml'))
        sp_tree = root.find('.//p:cSld/p:spTree', ns)
        grp = next(
            el for el in sp_tree
            if (el.find('./p:nvGrpSpPr/p:cNvPr', ns) is not None and
                el.find('./p:nvGrpSpPr/p:cNvPr', ns).attrib.get('id') == '14')
        )
        texts = [''.join(t.text or '' for t in sp.findall('.//a:t', ns)) for sp in grp.findall('./p:sp', ns)]
        self.assertIn('想一想：', texts)
        self.assertTrue(any('思考题' in t for t in texts))
        lbl_sp = next(sp for sp in grp.findall('./p:sp', ns) if '想一想' in ''.join(t.text or '' for t in sp.findall('.//a:t', ns)))
        srgb = lbl_sp.find('.//a:rPr/a:solidFill/a:srgbClr', ns)
        self.assertIsNotNone(srgb)
        self.assertEqual(srgb.attrib.get('val'), '548235')
        body_sp = next(sp for sp in grp.findall('./p:sp', ns) if '思考题' in ''.join(t.text or '' for t in sp.findall('.//a:t', ns)))
        body_ppr = body_sp.find('.//a:pPr', ns)
        self.assertEqual(body_ppr.attrib.get('indent'), '720000')
        body_rpr = body_sp.find('.//a:rPr', ns)
        self.assertEqual(body_rpr.attrib.get('sz'), '2800')
        self.assertEqual(body_rpr.find('a:ea', ns).attrib.get('typeface'), '霞鹜文楷 GB')


class ChinesePunctuationGuardTests(unittest.TestCase):
    def test_normalize_chinese_punctuation_converts_and_exempts(self):
        from study_group import find_ascii_punctuation_errors, normalize_chinese_punctuation

        self.assertEqual(
            normalize_chinese_punctuation('云："某家以制扇为业,适父死;非故负之也."'),
            '云：“某家以制扇为业，适父死；非故负之也。”',
        )
        self.assertEqual(
            normalize_chinese_punctuation('衣(yì):穿!为什么?'),
            '衣（yì）：穿！为什么？',
        )
        # Exemptions: pinyin apostrophe, decimals, thousands, times, ellipses, URLs
        self.assertEqual(normalize_chinese_punctuation("西(xī'ān)"), "西（xī'ān）")
        self.assertEqual(normalize_chinese_punctuation('约1.5倍，共1,000字，12:30开讲...'), '约1.5倍，共1,000字，12:30开讲...')
        self.assertEqual(
            normalize_chinese_punctuation('参考 https://example.com/a?b=1 与正文。'),
            '参考 https://example.com/a?b=1 与正文。',
        )
        # Partial quote substrings
        self.assertEqual(normalize_chinese_punctuation('非故负之也。"'), '非故负之也。”')
        self.assertEqual(normalize_chinese_punctuation('云："'), '云：“')
        # Detector matches exemptions
        self.assertEqual(find_ascii_punctuation_errors("西（xī'ān）1.5倍 1,000字 12:30 https://example.com/a?b=1"), [])
        self.assertEqual(find_ascii_punctuation_errors('云："某家",好!'), ['"', ',', '!'])
        self.assertEqual(find_ascii_punctuation_errors('Hello, world!'), [])

    def test_compiler_normalizes_and_policy_blocks_ascii_punctuation(self):
        src = '【高亮「云："某家以制扇为业。"」】某家是制扇的。'
        actions = {
            'level': 'L2',
            'title': '东坡画扇',
            'actions': [
                {
                    'type': 'narration',
                    'text': '公呼至询之，云："某家以制扇为业。"',
                    'marks': ['某家以制扇为业。"'],
                    'notes': '讲这句话。"',
                },
                {
                    'type': 'prompt',
                    'question': '为什么他这么说?',
                    'notes': '提问?',
                },
            ],
        }
        plan, _ = compiler.compile_plan(src, actions)
        self.assertEqual(plan['slides'][0]['original'], '公呼至询之，云：“某家以制扇为业。”')
        self.assertEqual(plan['slides'][0]['marks'], ['某家以制扇为业。”'])
        self.assertEqual(plan['slides'][1]['question'], '为什么他这么说？')
        # Notes kept untouched for recording fidelity
        self.assertEqual(plan['slides'][0]['notes'], '讲这句话。"')
        self.assertEqual(content_errors(plan, src), [])

        bad_plan = {
            'level': 'L2',
            'slides': [
                {'type': 'study_wide', 'original': '云："某家,好!"', 'notes': 'ok'},
                {'type': 'prompt', 'question': '为什么(1)?', 'notes': 'ok'},
            ],
        }
        errs = content_errors(bad_plan)
        self.assertTrue(any('含英文标点' in e and '"' in e for e in errs))
        self.assertTrue(any('含英文标点' in e and '(' in e for e in errs))
        # Notes or pure English strings are not blocked
        clean_notes_plan = {
            'level': 'L2',
            'slides': [{'type': 'prompt', 'question': '为什么这么说？', 'notes': 'Note: "test", ok?'}],
        }
        self.assertEqual(content_errors(clean_notes_plan), [])

    def test_final_review_flags_ascii_punctuation_on_saved_pptx(self):
        import final_review
        import zipfile

        with tempfile.TemporaryDirectory() as td:
            pptx = Path(td) / 'punct_bad.pptx'
            slide_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                '<p:cSld><p:spTree>'
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="研读｜原文"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>云："非故负之也。"</a:t></a:r></a:p>'
                '</p:txBody></p:sp>'
                '</p:spTree></p:cSld></p:sld>'
            )
            pres_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>'
            )
            rels_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
                'Target="slides/slide1.xml"/></Relationships>'
            )
            with zipfile.ZipFile(pptx, 'w') as z:
                z.writestr('ppt/presentation.xml', pres_xml)
                z.writestr('ppt/_rels/presentation.xml.rels', rels_xml)
                z.writestr('ppt/slides/slide1.xml', slide_xml)
            rep = final_review.audit(pptx, scope='group')
            self.assertTrue(any(e['rule'] == '标点' and '含英文标点' in e['message'] for e in rep['errors']))


class JustifiedIndentAndHangingPunctTests(unittest.TestCase):
    def test_final_review_accepts_calibrated_justified_indent_only_for_just(self):
        import final_review
        import zipfile

        def _audit_indent(align, indent_pt, sz_pt=26.0):
            with tempfile.TemporaryDirectory() as td:
                pptx = Path(td) / 'indent.pptx'
                indent_emu = int(round(indent_pt * 12700))
                sz_hundredths = int(round(sz_pt * 100))
                slide_xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                    '<p:cSld><p:spTree>'
                    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="全文｜原文"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                    f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="{align}" indent="{indent_emu}"/>'
                    f'<a:r><a:rPr sz="{sz_hundredths}"/><a:t>甘蝇，古之善射者，彀弓而兽伏鸟下。</a:t></a:r></a:p>'
                    '</p:txBody></p:sp>'
                    '</p:spTree></p:cSld></p:sld>'
                )
                pres_xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                    '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>'
                )
                rels_xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
                    'Target="slides/slide1.xml"/></Relationships>'
                )
                with zipfile.ZipFile(pptx, 'w') as z:
                    z.writestr('ppt/presentation.xml', pres_xml)
                    z.writestr('ppt/_rels/presentation.xml.rels', rels_xml)
                    z.writestr('ppt/slides/slide1.xml', slide_xml)
                rep = final_review.audit(pptx, scope='group')
                return [e for e in rep['errors'] if e['rule'] == '原文左对齐和缩进']

        # Calibrated justified indent (57.05pt at 26pt) passes
        self.assertEqual(_audit_indent('just', 57.05, 26.0), [])
        # Extreme indents rejected for justified
        self.assertTrue(_audit_indent('just', 30.0, 26.0))
        self.assertTrue(_audit_indent('just', 75.0, 26.0))
        # Left-aligned keeps strict 2*sz ± 1pt check
        self.assertTrue(_audit_indent('l', 57.05, 26.0))
        self.assertEqual(_audit_indent('l', 52.0, 26.0), [])

    def test_render_lesson_exposes_hanging_punctuation_and_calibration_helper(self):
        import inspect

        sig = inspect.signature(render.set_text_box)
        self.assertIn('hanging_punctuation', sig.parameters)
        self.assertIsNone(sig.parameters['hanging_punctuation'].default)
        self.assertTrue(callable(render.calibrate_justified_indent))


class EpangFuAuditRegressionTests(unittest.TestCase):
    """Regressions from the 《阿房宫赋》上/下 L3 trial audit."""

    LONG = ('六王毕，四海一，蜀山兀，阿房出。覆压三百余里，隔离天日。骊山北构而西折，直走咸阳。'
            '二川溶溶，流入宫墙。五步一楼，十步一阁；廊腰缦回，檐牙高啄；各抱地势，钩心斗角。'
            '盘盘焉，囷囷焉，蜂房水涡，矗不知其几千万落。')
    SHORT = '六王毕，四海一，蜀山兀，阿房出。覆压三百余里，隔离天日。'

    def _split_plan(self, original, **extra):
        slide = {'type': 'study_split', 'original': original, 'red': ['一'],
                 'definitions': [{'word': '一', 'text': '一：统一。'}], 'notes': '一是统一。'}
        slide.update(extra)
        return {'level': 'L3', 'slides': [slide]}

    def test_policy_blocks_long_study_split_original(self):
        self.assertGreater(len(self.LONG), 100)
        self.assertLessEqual(len(self.SHORT), 90)
        errs = content_errors(self._split_plan(self.LONG))
        self.assertTrue(any('左窄框正文' in e for e in errs), errs)
        merged = content_errors(self._split_plan(self.LONG, merge_reason='整段串讲'))
        self.assertFalse(any('左窄框正文' in e for e in merged), merged)
        short = content_errors(self._split_plan(self.SHORT))
        self.assertFalse(any('左窄框正文' in e for e in short), short)

    @staticmethod
    def _sp(nm, txt=''):
        import final_review
        from xml.etree import ElementTree as ET
        sp = ET.Element(final_review.P + 'sp')
        nv = ET.SubElement(sp, final_review.P + 'nvSpPr')
        ET.SubElement(nv, final_review.P + 'cNvPr', id='1', name=nm)
        if txt:
            tb = ET.SubElement(sp, final_review.P + 'txBody')
            p = ET.SubElement(tb, final_review.A + 'p')
            r = ET.SubElement(p, final_review.A + 'r')
            ET.SubElement(r, final_review.A + 't').text = txt
        return sp

    def test_final_review_section3_transition_and_reuse_kinds(self):
        import final_review
        for title in ('写法赏析', '主题辨析'):
            transition = [self._sp('图片 2'), self._sp('文本框 5', title)]
            self.assertEqual(final_review.kind(transition, 36), '环节', title)
            reuse = [
                self._sp('品读｜背景'),
                self._sp('品读｜标题', title),
                self._sp('全文｜原文', self.LONG),
                self._sp('全文｜篇名', '阿房宫赋（上）'),
            ]
            self.assertEqual(final_review.kind(reuse, 37), '第三环节', title)

    def test_course_review_multiline_fulltext_block_and_shown_quote(self):
        import course_review
        src = _write_temp_md(self, '【全文展示页】老师：请看全文。\n【池中种荷，夏日开花。\n荷梗直立，荷叶形圆。】\n【环节：通读】')
        cat = course_review._catalog_from_text(src, None)
        self.assertEqual(cat['paragraphs'], ['池中种荷，夏日开花。', '荷梗直立，荷叶形圆。'])

        quote = '池中种荷，夏日开花，或红或白。'
        src2 = _write_temp_md(self, f'【出示第一段】\n“{quote}”\n老师：请看荷花的颜色。')
        cat2 = course_review._catalog_from_text(src2, None)
        self.assertEqual(cat2['paragraphs'], [quote])
        spoken = ''.join(item['text'] for item in cat2['recording'])
        self.assertIn('请看荷花的颜色', spoken)
        self.assertNotIn('或红或白', spoken)

    def test_render_citation_never_larger_than_body(self):
        for body in (15.0, 16.5, 17.5, 19.0, 20.0, 22.0, 24.0):
            cite = render._citation_font_size(body)
            self.assertLess(cite, body)
            self.assertLessEqual(cite, 18.0)
        self.assertEqual(render._citation_font_size(15.0), 13.5)
        self.assertEqual(render._citation_font_size(16.5), 15.0)
        self.assertEqual(render._citation_font_size(24.0, max_size=20.0), 20.0)

    def test_render_red_over_green_brush_remapped(self):
        spans = [('brush', 'green', 0, 6), ('brush', 'blue', 8, 4)]
        fixed = render._resolve_red_green_clash(spans, [(2, 4)])
        self.assertEqual([c for _, c, _, _ in fixed], ['orange', 'blue'])
        with_orange = [('brush', 'green', 0, 6), ('brush', 'orange', 8, 4)]
        self.assertEqual(render._resolve_red_green_clash(with_orange, [(2, 4)])[0][1], 'blue')
        # No overlap with red -> untouched
        self.assertEqual(render._resolve_red_green_clash(spans, [(20, 22)]), spans)
        self.assertEqual(render._resolve_red_green_clash(spans, []), spans)

    def test_render_hetero_brush_seam_overlap_is_tiny(self):
        self.assertLessEqual(render.HETERO_BRUSH_SEAM_OVERLAP, 1.0)
        self.assertLess(render.HETERO_BRUSH_SEAM_OVERLAP, render.BRUSH_SEAM_OVERLAP)

        def _segs(lid, rid):
            return [
                {'line': (0.0, 10.0, 40.0), 'rect': (0.0, 10.0, 40.0, 20.0), 'start': 0, 'end': 2, 'brush_id': lid},
                {'line': (50.0, 10.0, 90.0), 'rect': (50.0, 10.0, 40.0, 20.0), 'start': 3, 'end': 5, 'brush_id': rid},
            ]

        hetero = _segs(1, 2)
        render.join_brush_segments(hetero, '甲乙；丙丁')
        overlap = (hetero[0]['rect'][0] + hetero[0]['rect'][2]) - hetero[1]['rect'][0]
        self.assertAlmostEqual(overlap, 2 * render.HETERO_BRUSH_SEAM_OVERLAP, places=3)
        self.assertLess(overlap, 2.0)
        same = _segs(1, 1)
        render.join_brush_segments(same, '甲乙；丙丁')
        self.assertAlmostEqual((same[0]['rect'][0] + same[0]['rect'][2]) - same[1]['rect'][0],
                               2 * render.BRUSH_SEAM_OVERLAP, places=3)

    def test_render_layout_constants(self):
        self.assertEqual(render.STYLE_PRESETS['long_compact']['fulltext']['body_width_delta'], 0.0)
        self.assertEqual(render.CAPSULE_SAFE_BOTTOM_Y, 406.0)

    def test_docs_exclude_rejected_benchmarks(self):
        import re
        docs = [ROOT / 'SKILL.md', *sorted((ROOT / 'references').rglob('*.md'))]
        for path in docs:
            for no, line in enumerate(path.read_text(encoding='utf-8-sig').splitlines(), 1):
                if re.search(r'岳阳楼|齐桓|晋文', line):
                    self.assertRegex(line, r'严禁|不作|排除|禁用', f'{path.name}:{no} 仍把被否决样例当作正面参考')


class Phase1QuickFixRegressionTests(unittest.TestCase):
    """Regressions for prompt.answer ban, per-passage vertical centering, and quote-equiv notes audit."""

    def test_prompt_answer_blocked_by_policy_and_never_rendered(self):
        import harness_gate as gate

        bad_plan = {
            'level': 'L3',
            'slides': [
                {
                    'type': 'prompt',
                    'section': '古文通读',
                    'question': '作者为什么写阿房宫之宏大？',
                    'answer': '为了讽刺秦王朝穷奢极欲。',
                    'notes': '作者为什么写阿房宫之宏大？为了讽刺秦王朝穷奢极欲。',
                }
            ],
        }
        errs = content_errors(bad_plan)
        self.assertTrue(any('想一想页严禁同页出答案' in e and '答案放后续研读/赏析页' in e for e in errs), errs)

        tr = _write_temp_md(self, '【思考】作者为什么写阿房宫之宏大？为了讽刺秦王朝穷奢极欲。')
        gate_errs, _ = gate.check_plan(bad_plan, transcript_path=tr)
        self.assertTrue(any('想一想页严禁同页出答案' in e for e in gate_errs), gate_errs)

        # Injection collector never requests M3-16 (answer box) even if spec contains answer
        inj = render.collect_slide_injections(bad_plan, 'L3')
        self.assertIn(('M', 4, 14), inj[1])
        self.assertNotIn(('M', 3, 16), inj[1])

        # build_prompt strictly renders only the single question card, never 交互｜揭晓板
        created_names = []
        styled_calls = []

        class _MockShape:
            def __init__(self, nm, sid=0):
                self.Name = nm
                self.Id = sid
                self.Type = 1
                self.Left = self.Top = self.Width = self.Height = 0.0

        class _MockShapes(list):
            @property
            def Count(self):
                return len(self)

            def Item(self, key):
                if isinstance(key, str):
                    for s in self:
                        if s.Name == key:
                            return s
                    raise KeyError(key)
                return self[key - 1]

        class _MockSlide:
            def __init__(self):
                self.Shapes = _MockShapes([
                    _MockShape('bg', 4),
                    _MockShape('banner', 5),
                    _MockShape('title', 14),
                ])

        mock_slide = _MockSlide()
        renderer = render.LessonRenderer(None, 'L3', {'level': 'L3', 'title': '阿房宫赋'})

        def _fake_clone(s, src_key, pg, sid, **kw):
            sh = _MockShape(f'{src_key}-{pg}-{sid}', sid)
            s.Shapes.append(sh)
            created_names.append((src_key, pg, sid))
            return sh

        with patch.object(renderer, '_page_from', return_value=mock_slide), \
             patch.object(render, 'keep_ids'), \
             patch.object(render, 'set_group_text'), \
             patch.object(render, '_normalize_chrome'), \
             patch.object(render, 'clone_preinjected', side_effect=_fake_clone), \
             patch.object(render, '_style_think_board', side_effect=lambda q, *a, **kw: (styled_calls.append(kw), (kw['qy'], kw['qh']))[1]):
            renderer.build_prompt(None, None, bad_plan['slides'][0])

        self.assertEqual(created_names, [('M', 4, 14)])
        self.assertFalse(any(sh.Name == '交互｜揭晓板' for sh in mock_slide.Shapes))
        self.assertEqual(styled_calls[0]['qy'], 172.2)
        self.assertEqual(styled_calls[0]['qh'], 195.8)

    def test_study_split_locks_frame_and_centers_short_passage_without_jump(self):
        p71 = '六王毕，四海一，蜀山兀，阿房出。覆压三百余里，隔离天日。骊山北构而西折，直走咸阳。二川溶溶，流入宫墙。五步一楼，十步一阁；廊腰缦回，檐牙高啄。'
        p43 = '明星荧荧，开妆镜也；绿云扰扰，梳晓鬟也；渭流涨腻，弃脂水也；烟斜雾横，焚椒兰也。'
        self.assertGreaterEqual(len(p71), 70)
        self.assertGreaterEqual(len(p43), 40)
        self.assertLessEqual(len(p43), 48)

        slides_spec = [
            {'type': 'study_split', 'original': p71, 'definitions': [{'word': '一', 'text': '一：统一。'}], 'red': ['一']},
            {'type': 'study_split', 'original': p43, 'definitions': [{'word': '荧荧', 'text': '荧荧：明亮的样子。'}], 'red': ['荧荧']},
            {'type': 'study_split', 'original': p43, 'definitions': [{'word': '荧荧', 'text': '荧荧：明亮的样子。'}, {'word': '扰扰', 'text': '扰扰：纷乱的样子。'}], 'red': ['荧荧', '扰扰']},
        ]
        heights = {p71: 242.0, p43: 154.7}

        class _DummyShape:
            def __init__(self, nm, sid=0):
                self.Name = nm
                self.Id = sid
                self.Type = 1
                self.Left = self.Top = self.Width = self.Height = 0.0
                self.deleted = False

            def Delete(self):
                self.deleted = True

        class _DummyShapes(list):
            @property
            def Count(self):
                return len(self)

            def Item(self, key):
                if isinstance(key, str):
                    for s in self:
                        if s.Name == key:
                            return s
                    raise KeyError(key)
                return self[key - 1]

            def AddTextbox(self, *a):
                sh = _DummyShape('tmp_tb')
                self.append(sh)
                return sh

        class _DummySlide:
            def __init__(self):
                self.Shapes = _DummyShapes([
                    _DummyShape('bg', 4),
                    _DummyShape('banner', 5),
                    _DummyShape('left', 6),
                    _DummyShape('title', 14),
                    _DummyShape('right', 15),
                    _DummyShape('orig', 17),
                    _DummyShape('defs', 21),
                    _DummyShape('cite', 22),
                    _DummyShape('hdr', 2),
                ])

        class _DummySlides(list):
            @property
            def Count(self):
                return len(self)

            def Item(self, idx):
                return self[idx - 1]

        class _DummyDeck:
            def __init__(self, n):
                self.Slides = _DummySlides([_DummySlide() for _ in range(n)])

        deck = _DummyDeck(3)
        renderer = render.LessonRenderer(None, 'L3', {'level': 'L3', 'title': '阿房宫赋'})

        def _fake_smart_left(sh, text, **kw):
            return 148.5, 327.8, (22.0 if text == p71 else 26.0), heights[text]

        with patch.object(render, 'smart_left_layout', side_effect=_fake_smart_left), \
             patch.object(render, '_fit_study_split_defs', return_value={'final_bottom_y': 280.0}), \
             patch.object(render, 'keep_ids'), \
             patch.object(render, 'set_group_text'), \
             patch.object(render, '_normalize_chrome'), \
             patch.object(render, 'set_text_box'), \
             patch.object(render, 'place_frame_citation'), \
             patch.object(render, 'apply_marks', return_value=[]), \
             patch.object(render, 'apply_red'):
            renderer._prepare_continuity_locks(deck, slides_spec)
            self.assertIsNotNone(renderer._split_frame_lock)
            self.assertNotIn('orig_top', renderer._split_frame_lock)
            results = []
            for idx, sp in enumerate(slides_spec):
                renderer._pre_slide = deck.Slides.Item(idx + 1)
                renderer._cur_slide_idx = idx
                s = renderer.build_study_split(deck, None, sp)
                left_board = s.Shapes.Item('研读｜左板')
                orig_sh = s.Shapes.Item('研读｜原文')
                cite_sh = s.Shapes.Item('研读｜出处')
                results.append((left_board.Height, cite_sh.Top, orig_sh.Top, heights[sp['original']]))

        fh1, cy1, top1, h1 = results[0]
        fh2, cy2, top2, h2 = results[1]
        fh3, cy3, top3, h3 = results[2]

        # Frame height and citation Y strictly locked across 71-char and 43-char slides
        self.assertAlmostEqual(fh1, fh2, places=3)
        self.assertAlmostEqual(fh2, fh3, places=3)
        self.assertAlmostEqual(cy1, cy2, places=3)
        self.assertAlmostEqual(cy2, cy3, places=3)

        # Short 43-char passage vertically centered (significantly lower than 71-char top)
        self.assertGreater(top2, top1 + 35.0)
        inner_top = 87.8 + 36.0
        avail_bot = cy2 - 14.0
        gap_top_43 = top2 - inner_top
        gap_bot_43 = avail_bot - (top2 + h2)
        self.assertAlmostEqual(gap_top_43, gap_bot_43, places=2)

        # Two consecutive 43-char slides have 0.0pt vertical jump
        self.assertAlmostEqual(top2, top3, places=4)

    def test_final_review_notes_quote_equivalence(self):
        import final_review
        import zipfile

        self.assertEqual(
            final_review.normalize_spoken_for_compare('他说“阿房宫”里的‘美’（měi）真壮观。'),
            final_review.normalize_spoken_for_compare('他说"阿房宫"里的\'美\'真壮观。'),
        )

        def _make_lesson_pptx(path, slide_notes):
            pres_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<p:sldIdLst>'
                + ''.join(f'<p:sldId id="{256+i}" r:id="rId{i+1}"/>' for i in range(len(slide_notes)))
                + '</p:sldIdLst></p:presentation>'
            )
            rels_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + ''.join(
                    f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
                    f'Target="slides/slide{i+1}.xml"/>'
                    for i in range(len(slide_notes))
                )
                + '</Relationships>'
            )
            titles = ['古文精读', '古文通读', '语段研读', '总结与收获', '总结正文']
            with zipfile.ZipFile(path, 'w') as z:
                z.writestr('ppt/presentation.xml', pres_xml)
                z.writestr('ppt/_rels/presentation.xml.rels', rels_xml)
                for i, note_txt in enumerate(slide_notes, 1):
                    nm = '总结｜文言知识' if i == 5 else f'文本框 {i}'
                    t_txt = titles[i - 1]
                    sld_xml = (
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                        f'<p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="{nm}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                        f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{t_txt}</a:t></a:r></a:p></p:txBody></p:sp>'
                        '</p:spTree></p:cSld></p:sld>'
                    )
                    srel_xml = (
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" '
                        f'Target="../notesSlides/notesSlide{i}.xml"/></Relationships>'
                    )
                    note_xml = (
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                        '<p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/>'
                        '<p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>'
                        f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{note_txt}</a:t></a:r></a:p></p:txBody></p:sp>'
                        '</p:spTree></p:cSld></p:notes>'
                    )
                    z.writestr(f'ppt/slides/slide{i}.xml', sld_xml)
                    z.writestr(f'ppt/slides/_rels/slide{i}.xml.rels', srel_xml)
                    z.writestr(f'ppt/notesSlides/notesSlide{i}.xml', note_xml)

        with tempfile.TemporaryDirectory() as td:
            pptx_ok = Path(td) / 'quotes_ok.pptx'
            _make_lesson_pptx(pptx_ok, ['', '先看“阿房宫”三个字。', '这里的‘一’指统一。', '', '今天总结完毕。'])
            cat = {
                'recording': [
                    {'text': '先看"阿房宫"三个字。'},
                    {'text': "这里的'一'指统一。"},
                    {'text': '今天总结完毕。'},
                ]
            }
            rep_ok = final_review.audit(pptx_ok, scope='lesson', catalog=cat)
            note_errs = [e for e in rep_ok['errors'] if e['rule'] == '备注口播']
            self.assertEqual(note_errs, [], note_errs)

            # Real missing character is still caught
            pptx_bad = Path(td) / 'quotes_bad.pptx'
            _make_lesson_pptx(pptx_bad, ['', '先看“阿房宫”三字。', '这里的‘一’指统一。', '', '今天总结完毕。'])
            rep_bad = final_review.audit(pptx_bad, scope='lesson', catalog=cat)
            note_errs_bad = [e for e in rep_bad['errors'] if e['rule'] == '备注口播']
            self.assertTrue(note_errs_bad, '实际漏字仍应被备注口播拦截')


class CitationAndAntiFabricationTests(unittest.TestCase):
    def test_lesson_citation_blocks_book_name_and_defaults_to_canonical_title(self):
        src = (
            '【全文展示页】今天我们读《阿房宫赋》后两段，选自《樊川文集》。\n'
            '【环节：语段研读】\n'
            '【出示「嗟乎！一人之心，千万人之心也。」】\n'
            '“族”是灭族的意思。【词义板】'
        )
        # Omitting lesson_citation strips （下） -> ——选自《阿房宫赋》
        plan_ok, _ = compiler.compile_plan(src, {
            'level': 'L3',
            'title': '阿房宫赋（下）',
            'book_citation': '——选自《樊川文集》',
            'actions': [
                {'id': 's1', 'type': 'narration', 'section': '语段研读',
                 'text': '嗟乎！一人之心，千万人之心也。', 'notes': '今天我们读《阿房宫赋》后两段，'},
            ],
        })
        self.assertEqual(plan_ok['lesson_citation'], '——选自《阿房宫赋》')
        self.assertEqual(render._default_lesson_citation({'title': '阿房宫赋（下）'}), '——选自《阿房宫赋》')

        # Explicitly putting book name into lesson_citation is hard-blocked
        with self.assertRaises(ValueError) as ctx:
            compiler.compile_plan(src, {
                'level': 'L3',
                'title': '阿房宫赋（下）',
                'book_citation': '——选自《樊川文集》',
                'lesson_citation': '——选自《樊川文集》',
                'actions': [
                    {'id': 's1', 'type': 'narration', 'section': '语段研读',
                     'text': '嗟乎！一人之心，千万人之心也。', 'notes': '今天我们读《阿房宫赋》后两段，'},
                ],
            })
        self.assertIn('lesson_citation 误写', str(ctx.exception))

        # Per-slide citation override on study_split / study_wide also blocked
        bad_slide_plan = {
            'level': 'L1',
            'title': '东坡画扇',
            'book_citation': '——选自《春渚纪闻》',
            'lesson_citation': '——选自《东坡画扇》',
            'slides': [{
                'type': 'study_wide',
                'original': '先生临钱塘日，有陈诉负绫绢钱二万不偿者。',
                'citation': '——选自《春渚纪闻》',
                'notes': '测试。',
            }],
        }
        errs = policy.content_errors(bad_slide_plan)
        self.assertTrue(any('语段研读出处误写' in e for e in errs), errs)

        # Part-suffix / excerpt titles like 雨后游六桥记（节选） match ——选自《雨后游六桥记》
        self.assertTrue(policy.citation_matches_title('——选自《雨后游六桥记》', '雨后游六桥记（节选）'))
        self.assertFalse(policy.citation_matches_title('——选自《春渚纪闻》', '东坡画扇'))

    def test_final_review_flags_study_citation_wrongly_set_to_book_name(self):
        import zipfile
        with tempfile.TemporaryDirectory() as td:
            pptx_path = Path(td) / 'bad_cite.pptx'
            with zipfile.ZipFile(pptx_path, 'w') as z:
                z.writestr(
                    'ppt/presentation.xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                    '<p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>'
                    '</p:presentation>',
                )
                z.writestr(
                    'ppt/_rels/presentation.xml.rels',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
                    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>'
                    '</Relationships>',
                )
                s1 = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                    '<p:cSld><p:spTree>'
                    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="全文｜篇名"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>东坡画扇</a:t></a:r></a:p></p:txBody></p:sp>'
                    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="全文｜出处"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>——选自《春渚纪闻》</a:t></a:r></a:p></p:txBody></p:sp>'
                    '</p:spTree></p:cSld></p:sld>'
                )
                s2 = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                    '<p:cSld><p:spTree>'
                    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="研读｜出处"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>——选自《春渚纪闻》</a:t></a:r></a:p></p:txBody></p:sp>'
                    '</p:spTree></p:cSld></p:sld>'
                )
                z.writestr('ppt/slides/slide1.xml', s1)
                z.writestr('ppt/slides/slide2.xml', s2)
            rep = final_review.audit(pptx_path, scope='group')
            cite_errs = [e for e in rep['errors'] if e['rule'] == '研读出处']
            self.assertTrue(cite_errs, rep['errors'])
            self.assertIn('东坡画扇', cite_errs[0]['message'])

    def test_anti_fabrication_blocks_invented_meaning_theme_tag_callouts_board_items_and_takeaway(self):
        src = (
            '【全文展示页】今天我们读《阿房宫赋》，选自《樊川文集》。\n'
            '【环节：语段研读】\n'
            '【出示「六王毕，四海一，蜀山兀，阿房出。」】\n'
            '“一”是统一的意思。“兀”是光秃的意思。【词义板】\n'
            '【环节：写法赏析】\n'
            '这篇赋的特色是“铺排”和“夸张”。前面写得越奢华，后面的反差就越大。\n'
            '【环节：总结与收获】\n'
            '我们学习了阿房宫的宏伟规模和奢华生活。'
        )
        with tempfile.TemporaryDirectory() as td:
            tr_path = Path(td) / 'tr.md'
            tr_path.write_text(src, encoding='utf-8')

            # 1. Fabricated definition meaning is blocked even when headword is authorized
            bad_meaning = {
                'level': 'L3', 'title': '阿房宫赋', 'lesson_citation': '——选自《阿房宫赋》',
                'slides': [{
                    'type': 'study_split', 'original': '六王毕，四海一，蜀山兀，阿房出。',
                    'red': ['一'], 'definitions': [{'word': '一', 'meaning': '孤独寂寞的深宫怨恨。'}],
                    'notes': '“一”是统一的意思。',
                }],
            }
            errs = policy.content_errors(bad_meaning, src)
            self.assertTrue(any('释义' in e and '脱离逐字稿' in e for e in errs), errs)

            # 2. Grounded compound theme_tag passes; fabricated theme_tag is blocked
            ok_tag_plan = {
                'level': 'L3', 'title': '阿房宫赋', 'lesson_citation': '——选自《阿房宫赋》',
                'slides': [
                    {'type': 'section', 'title': '写法赏析'},
                    {'type': 'appreciation', 'section': '写法赏析',
                     'paragraphs': ['六王毕，四海一，蜀山兀，阿房出。'],
                     'theme_tag': {'text': '铺排与夸张', 'style': 'viewpoint_dashed'},
                     'notes': '这篇赋的特色是“铺排”和“夸张”。'},
                ],
            }
            errs_ok, _ = gate.check_plan(ok_tag_plan, transcript_path=tr_path)
            self.assertFalse(any('观点卡' in e for e in errs_ok), errs_ok)

            bad_tag_plan = {
                'level': 'L3', 'title': '阿房宫赋', 'lesson_citation': '——选自《阿房宫赋》',
                'slides': [
                    {'type': 'section', 'title': '写法赏析'},
                    {'type': 'appreciation', 'section': '写法赏析',
                     'paragraphs': ['六王毕，四海一，蜀山兀，阿房出。'],
                     'theme_tag': {'text': '忧国忧民的情怀', 'style': 'viewpoint_dashed'},
                     'notes': '这篇赋的特色是“铺排”和“夸张”。'},
                ],
            }
            errs_tag, _ = gate.check_plan(bad_tag_plan, transcript_path=tr_path)
            self.assertTrue(any('违规观点卡' in e for e in errs_tag), errs_tag)

            # 3. Exceeding 2 unplanned spoken callouts is now a HARD ERROR (not warning)
            bad_co_plan = {
                'level': 'L3', 'title': '阿房宫赋', 'lesson_citation': '——选自《阿房宫赋》',
                'slides': [
                    {'type': 'study_wide', 'original': '六王毕，四海一，蜀山兀，阿房出。',
                     'callout': '铺排', 'notes': '这篇赋的特色是“铺排”和“夸张”。'},
                    {'type': 'study_wide', 'original': '六王毕，四海一，蜀山兀，阿房出。',
                     'callout': '夸张', 'notes': '前面写得越奢华，'},
                    {'type': 'study_wide', 'original': '六王毕，四海一，蜀山兀，阿房出。',
                     'callout': '反差越大', 'notes': '后面的反差就越大。'},
                ],
            }
            errs_co, _ = gate.check_plan(bad_co_plan, transcript_path=tr_path)
            self.assertTrue(any('违规花字' in e for e in errs_co), errs_co)

            # 4. Multi-slot board with one fabricated slot cannot hide behind real slots; 2nd unplanned sec3 board blocked
            bad_board_slot = {
                'level': 'L3', 'title': '阿房宫赋', 'lesson_citation': '——选自《阿房宫赋》',
                'slides': [
                    {'type': 'section', 'title': '写法赏析'},
                    {'type': 'board', 'section': '写法赏析',
                     'board': {'kind': 'badges', 'title': '赋的写法', 'slots': ['铺排', '夸张', '借景抒情'], 'visible_count': 3},
                     'notes': '这篇赋的特色是“铺排”和“夸张”。'},
                ],
            }
            errs_bs, _ = gate.check_plan(bad_board_slot, transcript_path=tr_path)
            self.assertTrue(any('违规板书' in e for e in errs_bs), errs_bs)

            two_sec3_boards = {
                'level': 'L3', 'title': '阿房宫赋', 'lesson_citation': '——选自《阿房宫赋》',
                'slides': [
                    {'type': 'section', 'title': '写法赏析'},
                    {'type': 'board', 'section': '写法赏析',
                     'board': {'kind': 'badges', 'title': '赋的写法', 'slots': ['铺排', '夸张'], 'visible_count': 2},
                     'notes': '这篇赋的特色是“铺排”和“夸张”。'},
                    {'type': 'board', 'section': '写法赏析',
                     'board': {'kind': 'pin_moral', 'label': '结论：', 'text': '前面写得越奢华，后面的反差就越大。'},
                     'notes': '前面写得越奢华，后面的反差就越大。'},
                ],
            }
            errs_2b, _ = gate.check_plan(two_sec3_boards, transcript_path=tr_path)
            self.assertTrue(any('违规板书' in e for e in errs_2b), errs_2b)

            # 5. Fabricated summary takeaway is blocked
            bad_sum = {
                'level': 'L3', 'title': '阿房宫赋', 'lesson_citation': '——选自《阿房宫赋》',
                'slides': [{
                    'type': 'summary', 'section': '总结与收获',
                    'knowledge': ['一：统一。'],
                    'takeaway': '做人应当谦虚谨慎，切不可骄傲自满、好高骛远。',
                    'notes': '我们学习了阿房宫的宏伟规模和奢华生活。',
                }],
            }
            errs_sum, _ = gate.check_plan(bad_sum, transcript_path=tr_path)
            self.assertTrue(any('稿外总结' in e for e in errs_sum), errs_sum)


class VisualRegressionGuardTests(unittest.TestCase):
    def test_frame_polygon_merges_wrapped_lines_without_interior_seam(self):
        # 3-line L-shape: lines 0-1 full width, line 2 ends mid-line -> 1 unified 6-vertex polygon
        all_lines = [
            (110.0, 170.0, 865.0, 192.0),
            (90.0, 198.0, 865.0, 220.0),
            (90.0, 226.0, 865.0, 248.0),
        ]
        sel_l = [
            (110.0, 170.0, 865.0, 192.0),
            (90.0, 198.0, 865.0, 220.0),
            (90.0, 226.0, 668.0, 248.0),
        ]
        polys_l = render._frame_polygons_for_span(all_lines, sel_l, 20.0)
        self.assertEqual(len(polys_l), 1)
        self.assertEqual(len(polys_l[0]['points']), 6)

        # 3-line staircase: line 0 starts mid-line, line 1 full, line 2 ends mid-line -> 1 unified 8-vertex polygon
        sel_stair = [
            (170.0, 170.0, 865.0, 192.0),
            (90.0, 198.0, 865.0, 220.0),
            (90.0, 226.0, 220.0, 248.0),
        ]
        polys_s = render._frame_polygons_for_span(all_lines, sel_stair, 20.0)
        self.assertEqual(len(polys_s), 1)
        self.assertEqual(len(polys_s[0]['points']), 8)

        # Truly disjoint 2-line span (no horizontal overlap) falls back cleanly to 2 boxes
        sel_disjoint = [
            (760.0, 170.0, 865.0, 192.0),
            (90.0, 198.0, 160.0, 220.0),
        ]
        polys_d = render._frame_polygons_for_span(all_lines, sel_disjoint, 20.0)
        self.assertEqual(len(polys_d), 2)

    def test_study_split_missing_highlight_auto_inferred_by_compiler_and_blocked_by_gate(self):
        src = '六王毕，四海一，蜀山兀，阿房出。覆压三百余里，隔离天日。“一”在这里是统一的意思，数词用作动词。'
        actions = {
            'level': 'L3',
            'title': '阿房宫赋（上）',
            'book_citation': '——选自《樊川文集》',
            'actions': [
                {'id': 's1', 'type': 'study', 'section': '语段研读',
                 'text': '六王毕，四海一，蜀山兀，阿房出。覆压三百余里，隔离天日。',
                 'steps': [
                     {'red': ['一'], 'definitions': [{'word': '一', 'meaning': '统一（数词用作动词）。'}],
                      'notes': '“一”在这里是统一的意思，数词用作动词。'},
                 ]},
            ],
        }
        plan, _ = compiler.compile_plan(src, actions)
        sl = plan['slides'][0]
        self.assertEqual(sl['type'], 'study_split')
        self.assertEqual(sl.get('highlight'), '六王毕，四海一，蜀山兀，阿房出。')

        # If a raw plan bypasses compiler without highlight/marks, harness_gate blocks it
        sl_no_hl = dict(sl)
        sl_no_hl.pop('highlight', None)
        errs, _ = gate.check_plan({**plan, 'slides': [sl_no_hl]})
        self.assertTrue(any('缺少左侧原文高亮刷条' in e for e in errs), errs)

    def test_com_audit_catches_citation_size_jitter_and_split_dashed_frames(self):
        bad_deck = _FakeDeck([
            [
                _FakeShape('研读｜宽板', 104.7, 104.9, 754.4, 349.5),
                _FakeShape('研读｜出处', 158.1, 381.8, 660.4, 28.0, '——选自《阿房宫赋》', size=18.0, ink=(640.0, 382.0, 170.0, 22.0)),
            ],
            [
                _FakeShape('研读｜宽板', 104.7, 104.9, 754.4, 349.5),
                _FakeShape('研读｜出处', 157.6, 382.8, 660.4, 28.0, '——选自《阿房宫赋》', size=17.0, ink=(648.0, 383.0, 162.0, 21.0)),
            ],
            [
                _FakeShape('通读｜结构框｜1', 87.4, 168.8, 785.6, 49.6),
                _FakeShape('通读｜结构框｜2', 87.4, 223.8, 583.8, 22.1),
            ],
        ])
        codes = [e['code'] for e in geometry.audit_open_deck(bad_deck)['errors']]
        self.assertIn('出处跨页跳动', codes)
        self.assertIn('出处跨页字号跳变', codes)
        self.assertIn('通读结构框中间断开', codes)

    def test_consecutive_identical_visual_slides_hard_blocked_and_theme_tag_uses_native_item36(self):
        # 1. Consecutive slides with identical visual configuration (only notes differ) MUST be a hard error
        dup_plan = {
            'level': 'L3',
            'title': '阿房宫赋（上）',
            'lesson_citation': '——选自《阿房宫赋》',
            'slides': [
                {'type': 'reading', 'section': '古文通读', 'label': '宏伟规模',
                 'focus': '六王毕，四海一', 'notes': '第一句口播。'},
                {'type': 'reading', 'section': '古文通读', 'label': '宏伟规模',
                 'focus': '六王毕，四海一', 'notes': '第二句口播。'},
            ],
        }
        errs, _ = gate.check_plan(dup_plan)
        self.assertTrue(any('画面配置完全相同' in e for e in errs), errs)

        # 2. point_tag / item36 / note_tag / viewpoint_dashed / bare string on fulltext appreciation all preinject ('M', 5, 10)
        for tt in ('铺排与夸张', {'text': '铺排与夸张', 'style': 'point_tag'}, {'text': '铺排与夸张', 'style': 'note_tag'}, {'text': '铺排与夸张', 'style': 'viewpoint_dashed'}):
            plan_tag = {
                'level': 'L3',
                'title': '阿房宫赋（上）',
                'slides': [
                    {'type': 'fulltext', 'paragraphs': ['六王毕，四海一。'], 'notes': '全文。'},
                    {'type': 'appreciation', 'section': '写法赏析', 'paragraphs': ['六王毕，四海一。'],
                     'theme_tag': tt, 'notes': '讲铺排。'},
                ],
            }
            inj = render.collect_slide_injections(plan_tag, 'L3')
            items = inj.get(2, [])
            self.assertIn(('M', 5, 10), items)
            self.assertNotIn(('M', 5, 15), items)

    def test_l3_long_narration_reading_uses_sentence_brush_with_persistent_label(self):
        # 1. resolve_reading_marks honors brush for highlight/marks on L3, while focus stays dashed frame
        m_brush = render.resolve_reading_marks('L3', {'highlight': '六王毕，四海一，蜀山兀，阿房出。', 'label': '宏伟规模'})
        self.assertEqual(len(m_brush), 1)
        self.assertEqual(m_brush[0]['mode'], 'brush')

        m_frame = render.resolve_reading_marks('L3', {'focus': '六王毕，四海一，蜀山兀，阿房出。', 'label': '宏伟规模'})
        self.assertEqual(len(m_frame), 1)
        self.assertEqual(m_frame[0]['mode'], 'frame')

        # 2. harness_gate allows >=9 L3 sentence-by-sentence brush slides with persistent section label (no dashed-frame cap error)
        brush_slides = [
            {'type': 'reading', 'section': '古文通读', 'label': '宏伟规模',
             'highlight': f'第{i}句。', 'notes': f'这是第{i}句的讲解。'}
            for i in range(1, 11)
        ]
        errs, _ = gate.check_plan({'level': 'L3', 'title': '测试', 'slides': brush_slides})
        self.assertEqual(errs, [])

        # 3. Static dashed focus frame with long multi-sentence narration triggers pacing suggestion to switch to brush
        long_notes = '六国灭亡，天下统一。蜀地的山被砍光了，阿房宫建起来了。它覆盖三百多里地，遮蔽天日。从骊山北边建起，折而向西，一直通到咸阳。五步一座高楼，十步一座亭阁；走廊萦绕曲折，檐牙高耸。楼阁回环曲折，像蜂房，像水涡，矗立着不知有几千万座。'
        tr_path = _write_temp_md(self, f'【古文通读】{long_notes}')
        _, warns = gate.check_plan({
            'level': 'L3', 'title': '测试',
            'slides': [{'type': 'reading', 'section': '古文通读', 'label': '宏伟规模', 'focus': '六王毕', 'notes': long_notes}],
        }, transcript_path=tr_path)
        self.assertTrue(any('逐句刷条高亮' in w for w in warns), warns)

    def test_com_audit_catches_study_wide_body_size_jump_and_theme_icon_overlap(self):
        p1_txt = '甲' * 165
        p2_txt = '乙' * 185
        bad_deck = _FakeDeck([
            [
                _FakeShape('研读｜宽板', 104.7, 104.9, 754.4, 349.5),
                _FakeShape('研读｜原文', 164.7, 150.9, 634.4, 199.5, p1_txt, size=20.0),
                _FakeShape('研读｜出处', 157.6, 382.8, 660.4, 28.0, '——选自《阿房宫赋》', size=17.0),
            ],
            [
                _FakeShape('研读｜宽板', 104.7, 104.9, 754.4, 349.5),
                _FakeShape('研读｜原文', 164.7, 158.1, 634.4, 185.1, p2_txt, size=18.5),
                _FakeShape('研读｜出处', 157.6, 382.8, 660.4, 28.0, '——选自《阿房宫赋》', size=17.0),
            ],
            [
                _FakeShape('全文｜篇名', 180.0, 86.0, 600.0, 34.0, '阿房宫赋（上）', size=24.0, ink=(410.0, 86.0, 160.0, 30.0)),
                _FakeShape('主题标签｜图标｜夸张', 550.0, 84.0, 33.0, 30.0),
            ],
        ])
        codes = [e['code'] for e in geometry.audit_open_deck(bad_deck)['errors']]
        self.assertIn('宽板跨页字号跳变', codes)
        self.assertIn('标签压标题或正文', codes)


if __name__ == '__main__':
    unittest.main()
