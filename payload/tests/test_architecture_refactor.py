"""Offline unit tests for the 3-layer render_lesson refactor, policy single-source wiring, and geometry redlines."""
import ast
import json
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))

import board_components as boards  # noqa: E402
import com_geometry_audit as geometry  # noqa: E402
import com_metrics as metrics  # noqa: E402
import harness_gate as gate  # noqa: E402
import layout_solver as solver  # noqa: E402
import lesson_compiler as compiler  # noqa: E402
import lesson_policy as policy  # noqa: E402
import render_lesson as render  # noqa: E402


SAMPLE_PASSAGE = '愚公移山，年且九十，面山而居。惩山北之塞，出入之迂也，聚室而谋曰。'


class _FakeFont:
    def __init__(self, size=20.0):
        self.Size = size


class _FakeParaFmt:
    def __init__(self, left_indent=0.0, space_after=0.0):
        self.LeftIndent = left_indent
        self.SpaceAfter = space_after


class _FakePara:
    def __init__(self, space_after=0.0):
        self.ParagraphFormat = _FakeParaFmt(space_after=space_after)


class _FakeParas:
    def __init__(self, spaces):
        self._items = [_FakePara(sa) for sa in spaces]

    def Item(self, idx):
        return self._items[idx - 1]


class _FakeTextRange:
    def __init__(self, text='', left=0.0, top=0.0, width=100.0, height=24.0, size=20.0, para_spaces=None):
        self.Text = text
        self.BoundLeft = left
        self.BoundTop = top
        self.BoundWidth = width
        self.BoundHeight = height
        self.Font = _FakeFont(size)
        self.ParagraphFormat = _FakeParaFmt()
        self.Paragraphs = _FakeParas(para_spaces or [0.0])


class _FakeTextFrame:
    def __init__(self, text=''):
        self.HasText = bool(text)
        self.TextRange = SimpleNamespace(Text=text)


class _FakeShape:
    def __init__(self, name, left, top, width, height, text='', *, size=20.0, ink=None):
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
            AutoSize=0,
            WordWrap=0,
            VerticalAnchor=3,
            MarginLeft=0.0,
            MarginRight=0.0,
            MarginTop=0.0,
            MarginBottom=0.0,
            TextRange=_FakeTextRange(text, il, it, iw, ih, size=size),
        )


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


class LayoutSolverContractTests(unittest.TestCase):
    def test_layout_solver_has_no_win32com_dependency(self):
        src = (ROOT / 'scripts' / 'layout_solver.py').read_text(encoding='utf-8')
        tree = ast.parse(src)
        imported = []
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                imported.extend(alias.name for alias in node.names)
            elif isinstance(node, ast.ImportFrom) and node.module:
                imported.append(node.module)
        self.assertFalse(any('win32com' in mod for mod in imported), imported)

    def test_layout_solver_constants_match_policy_json(self):
        pol = policy.load_policy()
        self.assertEqual(solver.DEFAULT_BRUSH_HEIGHT_RATIO, float(pol['highlight_policy']['default_brush_height_ratio']))
        self.assertEqual(solver.CAPSULE_SAFE_BOTTOM_Y, float(pol['continuity_policy']['capsule_safe_bottom_y']))
        self.assertEqual(solver.CAPSULE_BELOW_SPACE_AFTER, float(pol['continuity_policy']['capsule_below_space_after_pt']))
        self.assertEqual(solver.LAYOUT_OVERRIDE_FAMILIES, tuple(pol['layout_policy']['override_families']))
        for key, bounds in solver.LAYOUT_OVERRIDE_BOUNDS.items():
            self.assertIsInstance(bounds, tuple)
            self.assertEqual(bounds, tuple(float(v) for v in pol['layout_policy']['override_bounds'][key]))
        self.assertEqual(set(solver.STYLE_PRESETS), set(pol['layout_policy']['style_presets']))

    def test_rect_and_right_def_board_contract(self):
        r = solver.Rect(10.0, 20.0, 100.0, 50.0)
        self.assertEqual(r.right, 110.0)
        self.assertEqual(r.bottom, 70.0)
        self.assertEqual(r.to_tuple(), (10.0, 20.0, 100.0, 50.0))
        self.assertEqual(r.to_ltrb(), (10.0, 20.0, 110.0, 70.0))

        rc = solver.default_right_def_board_contract()
        self.assertIsInstance(rc, solver.RightDefBoardContract)
        self.assertEqual(rc.safe_rect.right, 843.0)
        self.assertEqual(rc.safe_rect.bottom, 406.0)

    def test_solve_study_split_contract_separates_locked_frame_from_body_centering(self):
        long_c = solver.solve_study_split_contract(
            body_left=148.5,
            body_width=327.8,
            actual_h=242.0,
            locked_frame_h=378.0,
            locked_cite_y=389.8,
        )
        short_c = solver.solve_study_split_contract(
            body_left=148.5,
            body_width=327.8,
            actual_h=154.7,
            locked_frame_h=378.0,
            locked_cite_y=389.8,
        )
        self.assertEqual(long_c.frame_rect, short_c.frame_rect)
        self.assertEqual(long_c.cite_rect, short_c.cite_rect)
        self.assertGreater(short_c.body_rect.top, long_c.body_rect.top + 35.0)
        top_gap = short_c.body_rect.top - short_c.safe_rect.top
        bot_gap = short_c.safe_rect.bottom - (short_c.body_rect.top + 154.7)
        self.assertAlmostEqual(top_gap, bot_gap, places=2)

    def test_solve_study_wide_appreciation_and_fulltext_contracts(self):
        wide_c = solver.solve_study_wide_contract(
            body_left=164.7,
            body_width=634.4,
            actual_h=120.0,
            has_bottom_board=True,
            bottom_board_h=86.0,
            show_citation=False,
        )
        self.assertIsNotNone(wide_c.board_rect)
        self.assertIsNone(wide_c.cite_rect)
        self.assertGreater(wide_c.board_rect.top, wide_c.frame_rect.bottom)

        app_c = solver.solve_framed_appreciation_contract(
            body_left=164.7,
            body_width=634.4,
            actual_h=110.0,
            is_long_body=False,
            has_bottom_board=False,
            show_title=True,
            show_citation=True,
        )
        self.assertIsNotNone(app_c.title_rect)
        self.assertIsNotNone(app_c.cite_rect)
        self.assertGreater(app_c.body_rect.top, app_c.title_rect.top)

        ft_bx, ft_bw = solver.compute_fulltext_box(280, body_width_delta=0.0)
        ft_c = solver.solve_fulltext_contract(
            body_left=ft_bx,
            body_width=ft_bw,
            actual_h=263.0,
            chosen_size=20.0,
            has_author=True,
            has_citation=True,
        )
        self.assertGreaterEqual(ft_c.body_rect.left, 72.0)
        self.assertLessEqual(ft_c.body_rect.right, 888.0)
        self.assertGreaterEqual(ft_c.title_rect.top, 86.0)
        self.assertLessEqual(ft_c.cite_rect.bottom, 482.0)


class PolicyAndGateSingleSourceTests(unittest.TestCase):
    def test_load_policy_bom_and_spoken_char_count(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / 'policy.json'
            raw = json.dumps({'version': 3, 'ok': True}, ensure_ascii=False)
            p.write_bytes(b'\xef\xbb\xbf' + raw.encode('utf-8'))
            loaded = policy.load_policy(p)
            self.assertEqual(loaded['version'], 3)

        cnt = policy.spoken_char_count('【出示】这里的“好（hào）”是指喜欢。')
        self.assertEqual(cnt, len('这里的“好”是指喜欢。'))
        self.assertEqual(gate.spoken_char_count('【出示】这里的“好（hào）”是指喜欢。'), cnt)

    def test_passage_and_density_warnings_excerpt_colors_and_coverage(self):
        orig_95 = '甲' * 95
        orig_102 = '乙' * 102
        multi_sent = (
            '北山愚公者，年且九十，面山而居。惩山北之塞，出入之迂也。'
            '聚室而谋曰，吾与汝毕力平险，指通豫南，达于汉阴，可乎？'
        )
        plan = {
            'level': 'L3',
            'slides': [
                {'type': 'fulltext', 'paragraphs': [multi_sent]},
                {'type': 'study_split', 'original': orig_95, 'definitions': [{'text': '甲：测试。'}], 'notes': '甲。'},
                {'type': 'study_split', 'original': orig_102, 'definitions': [{'text': '乙：测试。'}], 'notes': '乙。'},
                {
                    'type': 'appreciation',
                    'paragraphs': [multi_sent],
                    'marks': [
                        {'text': '北山愚公者，', 'color': 'orange'},
                        {'text': '年且九十，', 'color': 'green'},
                        {'text': '面山而居。', 'color': 'blue'},
                        {'text': '惩山北之塞，', 'color': 'red'},
                    ],
                    'notes': '多色测试。',
                },
                {
                    'type': 'appreciation',
                    'paragraphs': [multi_sent],
                    'marks': [{'text': '北山愚公者，年且九十，面山而居。惩山北之塞，出入之迂也。', 'color': 'blue'}],
                    'notes': '超五成刷色。',
                },
            ],
        }
        warns = policy.passage_and_density_warnings(plan)
        self.assertTrue(any('P02 (study_split)' in w and '95' in w for w in warns), warns)
        self.assertFalse(any('P03 (study_split)' in w for w in warns), warns)
        self.assertTrue(any('P04 (appreciation)' in w and '4 种刷色' in w for w in warns), warns)
        self.assertTrue(any('P05 (appreciation)' in w and '覆盖率达' in w for w in warns), warns)

        # Hard error catches >100 chars on study_split
        errs = policy.content_errors(plan)
        self.assertTrue(any('P03 (study_split)' in e and '102' in e for e in errs), errs)

        # Explicit 【高亮「...」】 waives the 50% soft warning for that authorized span
        auth_warns = policy.passage_and_density_warnings(
            plan,
            explicit_highlights={policy.compact('北山愚公者，年且九十，面山而居。惩山北之塞，出入之迂也。')},
        )
        self.assertFalse(any('P05 (appreciation)' in w for w in auth_warns), auth_warns)

    def test_harness_gate_honors_patched_policy_thresholds(self):
        plan = {
            'level': 'L2',
            'slides': [
                {
                    'type': 'study_wide',
                    'original': SAMPLE_PASSAGE,
                    'notes': '这段话写愚公下定决心要平掉眼前的两座大山，非常不容易。',
                }
            ],
        }
        with tempfile.TemporaryDirectory() as td:
            tr = Path(td) / 'tr.md'
            tr.write_text('这段话写愚公下定决心要平掉眼前的两座大山，非常不容易。', encoding='utf-8')
            _, warns_default = gate.check_plan(plan, transcript_path=tr)
            self.assertFalse(any('study_wide' in w and '单页串讲口播' in w for w in warns_default))

            patched_pacing = {**policy.POLICY['pacing_policy'], 'study_wide_spoken_chars_warn': 20}
            with patch.dict(policy.POLICY, {'pacing_policy': patched_pacing}):
                _, warns_tight = gate.check_plan(plan, transcript_path=tr)
            self.assertTrue(any('study_wide' in w and '单页串讲口播' in w for w in warns_tight), warns_tight)

    def test_lesson_compiler_reads_style_presets_from_policy(self):
        actions = {
            'level': 'L2',
            'title': '愚公移山',
            'style_preset': 'lyric_airy',
            'actions': [{'type': 'fulltext', 'text': SAMPLE_PASSAGE, 'notes': '读全文。'}],
        }
        plan, _ = compiler.compile_plan('', actions)
        self.assertEqual(plan['style_preset'], 'lyric_airy')

        patched_layout = {
            **policy.POLICY['layout_policy'],
            'style_presets': {'custom_only': {}},
        }
        with patch.dict(policy.POLICY, {'layout_policy': patched_layout}):
            with self.assertRaisesRegex(ValueError, 'style_preset'):
                compiler.compile_plan('', actions)


class ComMetricsAndBoardComponentsTests(unittest.TestCase):
    def test_com_metrics_mock_hooks_and_space_after_stripping(self):
        metrics.clear_render_caches()
        glyph = Mock(return_value=SimpleNamespace(BoundTop=100.0, BoundLeft=540.0, BoundWidth=18.0, BoundHeight=54.0))
        fake_tr2 = _FakeTextRange(
            text='第一条。\r第二条。',
            size=17.0,
            para_spaces=[30.0, 0.0],
        )
        fake_sh = SimpleNamespace(
            Left=538.0,
            Top=212.0,
            TextFrame2=SimpleNamespace(TextRange=fake_tr2),
        )
        end_x, mid_y, bot_y = metrics._para_end_metrics(
            fake_sh, '第一条。\r第二条。', ['第一条。', '第二条。'], 0,
            characters_fn=lambda sh: glyph,
        )
        self.assertEqual(end_x, 558.0)
        # raw_h(54) - space_after(30) = 24.0 -> clamped to [1.15*17=19.55, 1.35*17=22.95] => 22.95
        self.assertAlmostEqual(bot_y - 100.0, 17.0 * 1.35, places=2)
        self.assertAlmostEqual(mid_y - 100.0, 17.0 * 1.35 / 2.0, places=2)

        # Hook forwarding through render_lesson.char_boxes
        box_glyph = Mock(return_value=SimpleNamespace(BoundTop=40.0, BoundLeft=60.0, BoundWidth=20.0))
        with patch.object(render, '_layout_metrics', return_value=('k', 0.0, 0.0, 20.0, 30.0)), \
             patch.object(render, 'characters', return_value=box_glyph):
            boxes = render.char_boxes(SimpleNamespace(Top=0.0, Left=0.0), [0], full='愚公')
        self.assertIsNotNone(boxes[0])
        box_glyph.assert_called_once()

    def test_board_components_place_board_dispatch_and_capsule_clamp(self):
        with patch.object(boards, '_place_badges_board') as m_badges, \
             patch.object(boards, '_place_numbered_list_board') as m_num, \
             patch.object(boards, '_place_character_board') as m_char, \
             patch.object(boards, '_place_blue_dashed_board') as m_blue:
            boards.place_board(None, None, {'kind': 'badges', 'slots': ['甲']})
            boards.place_board(None, None, {'kind': 'numbered_list', 'items': ['一：甲']})
            boards.place_board(None, None, {'kind': 'character', 'name': '愚公', 'text': '坚毅'})
            boards.place_board(None, None, {'kind': 'blue_dashed', 'text': '说明'})
            m_badges.assert_called_once()
            m_num.assert_called_once()
            m_char.assert_called_once()
            m_blue.assert_called_once()

        # Verify place_inline_capsule clamps strictly within RightDefBoardContract.safe_rect
        cap_sh = _FakeShape('研读｜分类胶囊｜1', 0.0, 0.0, 90.0, 30.0, '词类活用')
        defs_sh = _FakeShape('研读｜释义', 538.0, 212.0, 298.0, 196.0, '一行很长的解释内容需要落到行下。')
        contract = solver.default_right_def_board_contract()
        with patch.object(boards, '_para_end_metrics', side_effect=[(820.0, 395.0, 402.0), (820.0, 395.0, 402.0)]), \
             patch.object(boards, '_para_first_top', return_value=None):
            boards.place_inline_capsule(None, cap_sh, defs_sh, 0, contract=contract)
        self.assertLessEqual(cap_sh.Top + cap_sh.Height, contract.safe_rect.bottom + 0.01)
        self.assertLessEqual(cap_sh.Left + cap_sh.Width, contract.safe_rect.right + 1.01)


class ComGeometryAuditNewRedlinesTests(unittest.TestCase):
    def _codes(self, deck):
        return [e['code'] for e in geometry.audit_open_deck(deck)['errors']]

    def test_wood_roller_margin_violation_and_safe_pass(self):
        bad = _FakeDeck([[
            _FakeShape('全文｜卷轴背景', 0, 0, 960, 540),
            _FakeShape('全文｜原文', 65.0, 120.0, 830.0, 260.0, SAMPLE_PASSAGE, ink=(65.0, 120.0, 830.0, 260.0)),
        ]])
        self.assertIn('正文触碰木轴', self._codes(bad))

        good = _FakeDeck([[
            _FakeShape('全文｜卷轴背景', 0, 0, 960, 540),
            _FakeShape('全文｜原文', 84.0, 120.0, 792.0, 260.0, SAMPLE_PASSAGE, ink=(84.0, 120.0, 792.0, 260.0)),
        ]])
        self.assertEqual(geometry.audit_open_deck(good)['errors'], [])

    def test_framed_body_vertical_imbalance_detected_and_balanced_passes(self):
        # Pinned to top: inner_top=109.8, avail_bot=368.0 -> top_gap=10.2, bot_gap=98.0 (ratio=9.6 > 2.6)
        bad = _FakeDeck([[
            _FakeShape('研读｜左板', 116.5, 87.8, 391.8, 364.4),
            _FakeShape('研读｜出处', 200.0, 380.0, 200.0, 24.0, '——选自《愚公移山》'),
            _FakeShape('研读｜原文', 148.5, 120.0, 327.8, 150.0, SAMPLE_PASSAGE, ink=(148.5, 120.0, 327.8, 150.0)),
        ]])
        self.assertIn('正文留白失衡', self._codes(bad))

        # Centered: top_gap=54.2, bot_gap=54.0 -> ratio=1.00
        good = _FakeDeck([[
            _FakeShape('研读｜左板', 116.5, 87.8, 391.8, 364.4),
            _FakeShape('研读｜出处', 200.0, 380.0, 200.0, 24.0, '——选自《愚公移山》'),
            _FakeShape('研读｜原文', 148.5, 164.0, 327.8, 150.0, SAMPLE_PASSAGE, ink=(148.5, 164.0, 327.8, 150.0)),
        ]])
        self.assertEqual(geometry.audit_open_deck(good)['errors'], [])

    def test_capsule_overflow_and_definition_overlap_detected(self):
        # 1) Capsule extends below 407.5pt into blue sawtooth border
        bad_overflow = _FakeDeck([[
            _FakeShape('研读｜词义板', 520.0, 120.0, 340.0, 300.0),
            _FakeShape('研读｜释义', 538.0, 212.0, 298.0, 160.0, '塞：阻塞。', ink=(538.0, 212.0, 110.0, 22.0)),
            _FakeShape('研读｜分类胶囊｜1', 538.0, 390.0, 80.0, 24.5, '词类活用'),
        ]])
        self.assertIn('胶囊越界或压字', self._codes(bad_overflow))

        # 2) Capsule overlaps definition ink
        bad_overlap = _FakeDeck([[
            _FakeShape('研读｜词义板', 520.0, 120.0, 340.0, 300.0),
            _FakeShape('研读｜释义', 538.0, 212.0, 298.0, 160.0, '塞：阻塞。', ink=(538.0, 212.0, 160.0, 24.0)),
            _FakeShape('研读｜分类胶囊｜1', 550.0, 218.0, 80.0, 24.5, '古今异义'),
        ]])
        self.assertIn('胶囊越界或压字', self._codes(bad_overlap))

        # 3) Clean capsule inside white board and clear of definition ink passes
        good = _FakeDeck([[
            _FakeShape('研读｜词义板', 520.0, 120.0, 340.0, 300.0),
            _FakeShape('研读｜释义', 538.0, 212.0, 298.0, 160.0, '塞：阻塞。', ink=(538.0, 212.0, 110.0, 22.0)),
            _FakeShape('研读｜分类胶囊｜1', 660.0, 210.0, 80.0, 24.5, '古今异义'),
        ]])
        self.assertEqual(geometry.audit_open_deck(good)['errors'], [])

    def test_capsule_check_strips_space_after_from_definition_line_bounds(self):
        # Simulate PowerPoint COM Lines(idx, 1) returning BoundHeight inflated by SpaceAfter=30.0pt
        fake_lines = [
            SimpleNamespace(
                Text='第一条长释义。\r',
                BoundLeft=538.0,
                BoundTop=212.0,
                BoundWidth=290.0,
                BoundHeight=53.1,
                Font=SimpleNamespace(Size=17.0),
                ParagraphFormat=SimpleNamespace(SpaceAfter=30.0),
            ),
            SimpleNamespace(
                Text='第二条释义。',
                BoundLeft=538.0,
                BoundTop=268.1,
                BoundWidth=180.0,
                BoundHeight=22.0,
                Font=SimpleNamespace(Size=17.0),
                ParagraphFormat=SimpleNamespace(SpaceAfter=0.0),
            ),
        ]

        class _MockLineCollection:
            Count = 2

        class _MockLegacyTR:
            Text = '第一条长释义。\r第二条释义。'

            def _FlagAsMethod(self, name):
                pass

            def Lines(self, idx=None, count=None):
                if idx is None:
                    return _MockLineCollection()
                return fake_lines[idx - 1]

        def _fake_dispatch(obj):
            if isinstance(obj, _MockLegacyTR):
                return obj
            raise TypeError('not legacy tr')

        defs_sh = _FakeShape('研读｜释义', 538.0, 212.0, 298.0, 160.0, '第一条长释义。\r第二条释义。', size=17.0)
        defs_sh.TextFrame.TextRange = _MockLegacyTR()
        cap_safe = _FakeShape('研读｜分类胶囊｜1', 538.0, 239.3, 80.0, 24.5, '词类活用')
        cap_real_hit = _FakeShape('研读｜分类胶囊｜1', 538.0, 220.0, 80.0, 24.5, '词类活用')

        with patch('win32com.client.dynamic.Dispatch', side_effect=_fake_dispatch):
            safe_deck = _FakeDeck([[
                _FakeShape('研读｜词义板', 520.0, 120.0, 340.0, 300.0),
                defs_sh,
                cap_safe,
            ]])
            self.assertEqual(geometry.audit_open_deck(safe_deck)['errors'], [])

            hit_deck = _FakeDeck([[
                _FakeShape('研读｜词义板', 520.0, 120.0, 340.0, 300.0),
                defs_sh,
                cap_real_hit,
            ]])
            self.assertIn('胶囊越界或压字', self._codes(hit_deck))


class AuditRootCauseFixesTests(unittest.TestCase):
    """Regression unit tests for all 8 Skill root-cause fixes from Epanggongfu upper/lower audits."""

    def _codes(self, deck):
        rep = geometry.audit_open_deck(deck)
        return [e['code'] for e in rep['errors']], [w['code'] for w in rep['warnings']]

    def test_1_numbered_list_with_top_title_and_footer_clamps_within_scroll_and_audit_enforces(self):
        # 1a. Renderer clamp: has_top_title (title + author ending at y=150) + 4 items + footer
        created = []

        class _MockTextRange2:
            def __init__(self):
                self.Text = ''
                self.Font = SimpleNamespace(
                    Name='', NameFarEast='', NameAscii='', Size=20.0, Bold=0, Spacing=0,
                    Fill=SimpleNamespace(ForeColor=SimpleNamespace(RGB=0)),
                )
                self.ParagraphFormat = SimpleNamespace(
                    Alignment=1, LeftIndent=0, RightIndent=0, FirstLineIndent=0,
                    LineRuleBefore=0, LineRuleAfter=0, SpaceBefore=0, SpaceAfter=0,
                    LineRuleWithin=0, SpaceWithin=24.0,
                )

        class _MockShape:
            def __init__(self, l, t, w, h, name=''):
                self.Left, self.Top, self.Width, self.Height = float(l), float(t), float(w), float(h)
                self.Name = name
                self.Type = 1
                self.HasTextFrame = True
                self.Fill = SimpleNamespace(Visible=0, Solid=lambda: None, ForeColor=SimpleNamespace(RGB=0))
                self.Line = SimpleNamespace(Visible=0, ForeColor=SimpleNamespace(RGB=0), Weight=1.0, DashStyle=1)
                self.Shadow = SimpleNamespace(Visible=0, Type=0, ForeColor=SimpleNamespace(RGB=0), Transparency=0, Blur=0, OffsetX=0, OffsetY=0)
                self.Adjustments = SimpleNamespace(SetItem=lambda i, v: None)
                self.TextFrame2 = SimpleNamespace(
                    AutoSize=0, WordWrap=-1, VerticalAnchor=3,
                    MarginLeft=0, MarginRight=0, MarginTop=0, MarginBottom=0,
                    TextRange=_MockTextRange2(),
                )
                self.TextFrame = SimpleNamespace(
                    HasText=True,
                    TextRange=SimpleNamespace(
                        Text='',
                        Font=SimpleNamespace(Name='', NameFarEast='', NameAscii='', Size=20.0, Bold=0, Color=SimpleNamespace(RGB=0)),
                        ParagraphFormat=SimpleNamespace(Alignment=1, LineRuleWithin=0, SpaceWithin=24.0, HangingPunctuation=0),
                        Characters=lambda s, c: SimpleNamespace(
                            Font=SimpleNamespace(Name='', NameFarEast='', NameAscii='', Size=20.0, Bold=0, Color=SimpleNamespace(RGB=0))
                        ),
                    ),
                )

        title_sh = _FakeShape('全文｜篇名', 180.0, 89.8, 600.0, 34.0, '阿房宫赋', ink=(380.0, 89.8, 200.0, 32.0))
        author_sh = _FakeShape('全文｜作者', 180.0, 128.8, 600.0, 22.0, '唐·杜牧', ink=(440.0, 128.8, 80.0, 21.2))

        class _MockShapesList(list):
            def Item(self, key):
                for sh in self:
                    if sh.Name == key:
                        return sh
                raise KeyError(key)

            def AddShape(self, kind, l, t, w, h):
                sh = _MockShape(l, t, w, h)
                created.append(sh)
                self.append(sh)
                return sh

            def AddTextbox(self, orient, l, t, w, h):
                sh = _MockShape(l, t, w, h)
                created.append(sh)
                self.append(sh)
                return sh

        shapes = _MockShapesList([title_sh, author_sh])
        slide = SimpleNamespace(Shapes=shapes)
        board_spec = {
            'kind': 'numbered_list',
            'title': '以史为鉴四重递进',
            'slots': [
                {'title': '先写奢华。', 'text': '“六王毕，四海一，蜀山兀，阿房出”'},
                {'title': '再写民怨。', 'text': '“使天下之人，不敢言而敢怒”'},
                {'title': '秦朝速亡。', 'text': '“戍卒叫，函谷举，楚人一炬，可怜焦土”'},
                {'title': '借古讽今。', 'text': '“后人哀之而不鉴之，亦使后人而复哀后人也”'},
            ],
            'visible_count': 4,
            'footer': '爱民则存，失民则亡',
        }
        with patch.object(boards, 'apply_pinyin_fonts'), patch.object(boards, 'tighten_pinyin_paren_spacing'):
            boards._place_numbered_list_board(slide, board_spec, {}, is_bottom=False, bottom_y=None)
        outer = next(sh for sh in created if sh.Name == '板子｜序号外框')
        self.assertGreaterEqual(outer.Top, 166.0)
        self.assertLessEqual(outer.Top + outer.Height, 478.01)

        # 1b. Single-slide 1-item numbered_list without progressive slots stays compact (not 352pt)
        created.clear()
        shapes_small = _MockShapesList([title_sh, author_sh])
        with patch.object(boards, 'apply_pinyin_fonts'), patch.object(boards, 'tighten_pinyin_paren_spacing'):
            boards._place_numbered_list_board(
                SimpleNamespace(Shapes=shapes_small),
                {'kind': 'numbered_list', 'items': ['爱民则存，失民则亡。']},
                {}, is_bottom=False, bottom_y=None,
            )
        outer_small = next(sh for sh in created if sh.Name == '板子｜序号外框')
        self.assertLess(outer_small.Height, 160.0)

        # 1c. com_geometry_audit catches board bottom > max_board_bottom_y (485.0)
        bad_deck = _FakeDeck([[
            _FakeShape('板子｜序号外框', 128.0, 166.0, 696.0, 352.0),  # bottom=518 > 485
        ]])
        errs, _ = self._codes(bad_deck)
        self.assertIn('板卡底边越界', errs)

        good_deck = _FakeDeck([[
            _FakeShape('板子｜序号外框', 128.0, 166.0, 696.0, 312.0),  # bottom=478 <= 485
        ]])
        errs_ok, _ = self._codes(good_deck)
        self.assertNotIn('板卡底边越界', errs_ok)

    def test_2_study_split_defs_orphan_avoidance_breathing_margin_and_audit(self):
        # 2a. _fit_study_split_defs steps down from 22pt -> 20pt to eliminate single-char orphan '侈。'
        defs_texts = [
            '鼎铛玉石：把宝鼎当作铁锅，把美玉当作石头，形容极度奢侈。',
            '逦迤：连续不断的样子。',
        ]
        state = {'size': 24.0}
        fake_sh = _FakeShape('研读｜释义', 538.0, 212.0, 305.0, 194.0, '\r'.join(defs_texts))

        def fake_set_tb(sh, txt, *, size=24, **kw):
            state['size'] = float(size)
            sh.TextFrame.TextRange.Text = txt

        def fake_native_lines(sh):
            sz = state['size']
            if sz >= 22.0:
                return [
                    SimpleNamespace(Text='鼎铛玉石：把宝鼎当作铁锅，把美玉'),
                    SimpleNamespace(Text='当作石头，形容极度奢'),
                    SimpleNamespace(Text='侈。\r'),
                    SimpleNamespace(Text='逦迤：连续不断的样子。'),
                ]
            return [
                SimpleNamespace(Text='鼎铛玉石：把宝鼎当作铁锅，把美玉当作'),
                SimpleNamespace(Text='石头，形容极度奢侈。\r'),
                SimpleNamespace(Text='逦迤：连续不断的样子。'),
            ]

        def fake_ink_box(sh):
            sz = state['size']
            # At 24pt it sits too close to bottom (404 > 396); at 22pt it fits 392 with orphan; at 20pt fits 365 without orphan
            bot = 404.0 if sz >= 24.0 else (392.0 if sz >= 22.0 else 365.0)
            return (538.0, 212.0, 830.0, bot)

        def fake_ink_height(sh):
            return fake_ink_box(sh)[3] - 212.0

        with patch.object(boards, 'set_text_box', side_effect=fake_set_tb), \
             patch.object(boards, 'native_lines', side_effect=fake_native_lines), \
             patch.object(boards, 'ink_box', side_effect=fake_ink_box), \
             patch.object(boards, 'ink_height', side_effect=fake_ink_height):
            cfg = boards._fit_study_split_defs(fake_sh, defs_texts, {})
        self.assertEqual(cfg['dsz'], 20.0)
        self.assertLessEqual(cfg['final_bottom_y'], 396.0)

        # 2b. com_geometry_audit detects bottom-touching defs (<4.0pt from 406.0) and orphan warning
        touch_deck = _FakeDeck([[
            _FakeShape('研读｜词义板', 520.0, 120.0, 340.0, 300.0),
            _FakeShape('研读｜释义', 538.0, 212.0, 305.0, 194.0, '鼎铛玉石：极度奢侈。', ink=(538.0, 212.0, 280.0, 193.0)),  # bot=405 -> 1pt gap
        ]])
        errs, _ = self._codes(touch_deck)
        self.assertIn('词义贴底', errs)

        orphan_sh = _FakeShape(
            '研读｜释义', 538.0, 212.0, 305.0, 194.0,
            '鼎铛玉石：把宝鼎当作铁锅，形容极度奢侈。\r逦迤：连续不断。',
            ink=(538.0, 212.0, 280.0, 140.0),
        )
        fake_orphan_lines = [
            (1, '鼎铛玉石：把宝鼎当作铁锅，形容极度奢', (538.0, 212.0, 820.0, 236.0)),
            (2, '侈。', (538.0, 240.0, 580.0, 264.0)),
            (3, '逦迤：连续不断。', (538.0, 270.0, 740.0, 294.0)),
        ]
        with patch.object(geometry, '_line_ink_rects', return_value=fake_orphan_lines):
            errs_o, warns_o = self._codes(_FakeDeck([[
                _FakeShape('研读｜词义板', 520.0, 120.0, 340.0, 300.0),
                orphan_sh,
            ]]))
        self.assertNotIn('词义贴底', errs_o)
        self.assertIn('词义孤字断行', warns_o)

    def test_3_l3_reading_focus_page_limits_unlabeled_and_misplaced_intro(self):
        ft_txt = '甲乙丙丁戊己庚辛壬癸子丑寅卯辰巳午未申酉戌亥。'
        # 3a. 7 focus reading slides on L3 -> warning (not error); 9 -> hard error
        def _make_l3_plan(n_focus, *, unlabeled=0, tail_intro=False):
            slides = [{'type': 'fulltext', 'paragraphs': [ft_txt], 'notes': '读全文。'}]
            for i in range(n_focus):
                sl = {'type': 'reading', 'focus': ft_txt[i % 10:i % 10 + 2], 'notes': f'讲第{i + 1}处。'}
                if i >= unlabeled:
                    sl['label'] = f'结构{i + 1}'
                slides.append(sl)
            if tail_intro:
                slides.append({'type': 'reading', 'reading_intro': True, 'notes': '通读总结。'})
            return {'level': 'L3', 'slides': slides}

        e7, w7 = gate.check_plan(_make_l3_plan(7))
        self.assertFalse(any('虚线框页数' in e for e in e7), e7)
        self.assertTrue(any('虚线框页数' in w for w in w7), w7)

        e9, _ = gate.check_plan(_make_l3_plan(9))
        self.assertTrue(any('虚线框页数' in e for e in e9), e9)

        # 3b. >=2 unlabeled naked dashed frames on L3 -> hard error
        e_unlbl, _ = gate.check_plan(_make_l3_plan(4, unlabeled=2))
        self.assertTrue(any('缺少黄色 3D label' in e for e in e_unlbl), e_unlbl)

        # 3c. reading_intro: true placed at end (non-first reading slide) -> hard error
        e_intro, _ = gate.check_plan(_make_l3_plan(3, tail_intro=True))
        self.assertTrue(any('reading_intro: true' in e and '非首张通读页' in e for e in e_intro), e_intro)

    def test_4_study_wide_long_passage_with_bottom_board_blocked(self):
        long_130 = '嗟乎！一人之心，千万人之心也。' * 10  # 140 chars > 120
        bad_plan = {
            'level': 'L3',
            'slides': [{
                'type': 'study_wide',
                'original': long_130,
                'focus_note': '秦朝奢靡导致速亡',
                'notes': '这一段揭示了秦朝奢靡亡国的根源。',
            }],
        }
        errs = policy.content_errors(bad_plan)
        self.assertTrue(any('study_wide' in e and '120' in e for e in errs), errs)

        short_ok = {
            'level': 'L3',
            'slides': [{
                'type': 'study_wide',
                'original': '嗟乎！一人之心，千万人之心也。',
                'focus_note': '人心相通',
                'notes': '人心相通。',
            }],
        }
        self.assertEqual(policy.content_errors(short_ok), [])

    def test_5_below_line_capsule_keeps_standard_size_when_vertical_clearance_allows(self):
        cap_sh = _FakeShape('研读｜分类胶囊｜1', 0.0, 0.0, 90.0, 30.0, '词类活用')
        defs_sh = _FakeShape('研读｜释义', 538.0, 212.0, 305.0, 194.0, '第一条较长释义。\r第二条释义。')
        contract = solver.default_right_def_board_contract()
        std_cw, std_ch, std_fsz = boards._capsule_dims(4, compact=False)
        cmp_cw, cmp_ch, cmp_fsz = boards._capsule_dims(4, compact=True)

        # Ample vertical gap (32pt >= std_ch=27.5pt): uses standard size
        with patch.object(boards, '_para_end_metrics', side_effect=[(830.0, 224.0, 236.0), (830.0, 224.0, 236.0)]), \
             patch.object(boards, '_para_first_top', return_value=272.0):
            boards.place_inline_capsule(None, cap_sh, defs_sh, 0, contract=contract)
        self.assertAlmostEqual(cap_sh.Width, std_cw, places=1)
        self.assertAlmostEqual(cap_sh.Height, std_ch, places=1)
        self.assertAlmostEqual(cap_sh.TextFrame2.TextRange.Font.Size, std_fsz, places=1)

        # Tight vertical gap (25.5pt < std_ch=27.5pt, >= cmp_ch=24.5pt): falls back to compact size
        with patch.object(boards, '_para_end_metrics', side_effect=[(830.0, 224.0, 236.0), (830.0, 224.0, 236.0)]), \
             patch.object(boards, '_para_first_top', return_value=265.5):
            boards.place_inline_capsule(None, cap_sh, defs_sh, 0, contract=contract)
        self.assertAlmostEqual(cap_sh.Width, cmp_cw, places=1)
        self.assertAlmostEqual(cap_sh.Height, cmp_ch, places=1)
        self.assertAlmostEqual(cap_sh.TextFrame2.TextRange.Font.Size, cmp_fsz, places=1)

    def test_6_study_split_ellipsis_limit_and_justified_stretch_fallback(self):
        # 6a. >=3 ellipses in study_split blocked; <=2 allowed
        bad_orig = '钉头磷磷……多于在庾之粟粒……瓦缝参差……管弦呕哑。'
        bad_plan = {
            'level': 'L3',
            'slides': [{
                'type': 'study_split',
                'original': bad_orig,
                'red': ['庾'],
                'definitions': [{'word': '庾', 'text': '庾：谷仓。'}],
                'notes': '庾是谷仓。',
            }],
        }
        self.assertTrue(any('省略号' in e for e in policy.content_errors(bad_plan)))

        ok_orig = '……钉头磷磷，多于在庾之粟粒……'
        ok_plan = {
            'level': 'L3',
            'slides': [{
                'type': 'study_split',
                'original': ok_orig,
                'red': ['庾'],
                'definitions': [{'word': '庾', 'text': '庾：谷仓。'}],
                'notes': '庾是谷仓。',
            }],
        }
        self.assertEqual(policy.content_errors(ok_plan), [])

        # 6b. detect_justified_stretch + guard_justified_stretch falls back to Alignment=1 keeping 2-char indent
        class _MockLine:
            def __init__(self, text, c0_left, cn_left, cw=20.0):
                self.Text = text
                self._c0 = c0_left
                self._cn = cn_left
                self._cw = cw

            def _FlagAsMethod(self, name):
                pass

            def Characters(self, start, length):
                if start == 1:
                    return SimpleNamespace(BoundLeft=self._c0, BoundWidth=self._cw)
                return SimpleNamespace(BoundLeft=self._cn, BoundWidth=self._cw)

        class _MockParaLeg:
            def __init__(self, lines):
                self._lines = lines

            def _FlagAsMethod(self, name):
                pass

            def Lines(self, idx=None, cnt=None):
                if idx is None:
                    return SimpleNamespace(Count=len(self._lines))
                return self._lines[idx - 1]

        class _MockTRLeg:
            def __init__(self, paras):
                self._paras = paras
                self.ParagraphFormat = SimpleNamespace(HangingPunctuation=-1)

            def _FlagAsMethod(self, name):
                pass

            def Paragraphs(self, idx, cnt):
                return self._paras[idx - 1]

        # Line 1 has 8 chars stretched across 310pt at 20pt font -> avg_step = 310/7 = 44.3pt = 2.21 * 20pt > 1.65
        l1 = _MockLine('磷，多于在庾之粟', 148.0, 458.0, cw=20.0)
        l2 = _MockLine('粒；瓦缝参差。', 148.0, 268.0, cw=20.0)
        tr_leg = _MockTRLeg([_MockParaLeg([l1, l2])])
        pf2 = SimpleNamespace(Alignment=4, FirstLineIndent=41.2)
        p2 = SimpleNamespace(ParagraphFormat=pf2, Font=SimpleNamespace(Size=20.0))
        tr2 = SimpleNamespace(
            Font=SimpleNamespace(Size=20.0),
            Paragraphs=SimpleNamespace(Count=1, Item=lambda i: p2),
        )
        fake_body = SimpleNamespace(
            TextFrame=SimpleNamespace(TextRange=tr_leg),
            TextFrame2=SimpleNamespace(TextRange=tr2),
        )
        with patch('win32com.client.dynamic.Dispatch', side_effect=lambda x: x):
            hits = metrics.detect_justified_stretch(fake_body)
            self.assertEqual(len(hits), 1)
            self.assertGreater(hits[0]['ratio'], 1.65)
            fell_back = metrics.guard_justified_stretch(fake_body)
        self.assertTrue(fell_back)
        self.assertEqual(pf2.Alignment, 1)
        self.assertEqual(pf2.FirstLineIndent, 40.0)
        self.assertEqual(tr_leg.ParagraphFormat.HangingPunctuation, 0)

    def test_7_single_transcript_forward_coverage_catches_drops_without_screen_false_positives(self):
        orig_text = '嗟乎！一人之心，千万人之心也。秦爱纷奢，人亦念其家。'
        tr_md = (
            '【标题页】同学们好，欢迎来到古文精读课堂！\n'
            f'【{orig_text}】\n'
            f'“{orig_text}”\n'
            '先看这一句，揭示了人心相通的道理。\n'
            '杜牧担心重蹈覆辙。\n'
        )
        with tempfile.TemporaryDirectory() as td:
            tr_path = Path(td) / 'tr.md'
            tr_path.write_text(tr_md, encoding='utf-8')

            # Missing spoken sentence '杜牧担心重蹈覆辙。' -> blocked even without --recording!
            plan_miss = {
                'level': 'L3',
                'slides': [
                    {'type': 'cover', 'notes': '同学们好，欢迎来到古文精读课堂！'},
                    {'type': 'fulltext', 'paragraphs': [orig_text], 'notes': '先看这一句，揭示了人心相通的道理。'},
                ],
            }
            errs_miss, _ = gate.check_plan(plan_miss, transcript_path=tr_path)
            self.assertTrue(any('口播无声丢失' in e for e in errs_miss), errs_miss)
            self.assertTrue(any('杜牧担心重蹈覆辙' in e for e in errs_miss), errs_miss)
            # Quoted screen original text is NOT reported as missing!
            self.assertFalse(any('千万人之心也' in e for e in errs_miss), errs_miss)

            # Covering all spoken sentences (still omitting quoted screen original) passes cleanly
            plan_ok = {
                'level': 'L3',
                'slides': [
                    {'type': 'cover', 'notes': '同学们好，欢迎来到古文精读课堂！'},
                    {'type': 'fulltext', 'paragraphs': [orig_text], 'notes': '先看这一句，揭示了人心相通的道理。'},
                    {'type': 'study_wide', 'original': orig_text, 'notes': '杜牧担心重蹈覆辙。'},
                ],
            }
            errs_ok, _ = gate.check_plan(plan_ok, transcript_path=tr_path)
            self.assertEqual(errs_ok, [])

    def test_8_structure_label_width_shrink_and_badges_vertical_shift_without_footer(self):
        # 8a. place_structure_label shrinks Width based on ink_box so right edge stays off wood roller
        lbl = _FakeShape('旧花字', 700.0, 80.0, 260.0, 44.0, '覆盖三百多里', size=34.0, ink=(700.0, 82.0, 170.0, 38.0))
        with patch.object(boards, 'ink_box', side_effect=[
            (700.0, 82.0, 870.0, 120.0),  # initial ink width = 170
            (700.0, 82.0, 870.0, 120.0),  # after width shrink
        ]):
            boards.place_structure_label(lbl, '覆盖三百多里', [(120.0, 180.0, 300.0, 26.0)], [], fixed_slot=True)
        self.assertLessEqual(lbl.Width, 190.0)
        self.assertLessEqual(lbl.Left + lbl.Width, 900.0)

        # 8b. _place_badges_board shifts down ~18pt when footer is absent vs present
        def _run_badges(has_footer):
            ovals = []

            class _BShapes(list):
                def AddShape(self, kind, l, t, w, h):
                    sh = _FakeShape('', l, t, w, h)
                    sh.Fill = SimpleNamespace(Visible=0, ForeColor=SimpleNamespace(RGB=0))
                    sh.Line = SimpleNamespace(Visible=0, ForeColor=SimpleNamespace(RGB=0), Weight=1.0, DashStyle=1)
                    ovals.append(sh)
                    return sh

                def AddTextbox(self, o, l, t, w, h):
                    return _FakeShape('', l, t, w, h)

            b = {'kind': 'badges', 'slots': ['铺排', '夸张']}
            if has_footer:
                b['footer'] = '气势磅礴'
            with patch.object(boards, 'set_text_box'):
                boards._place_badges_board(SimpleNamespace(Shapes=_BShapes()), b, {})
            return ovals[0].Top

        top_no_footer = _run_badges(False)
        top_with_footer = _run_badges(True)
        self.assertGreaterEqual(top_no_footer - top_with_footer, 30.0)
        self.assertAlmostEqual(top_no_footer, 203.0, places=1)

    def test_9_place_callout_frame_inner_clamp_no_top_slit_and_badges_top_gap(self):
        frame = (104.7, 104.9, 754.4, 349.5)  # fl=104.7, ft=104.9, fr_r=859.1, fr_b=454.4
        inner_l, inner_r = 104.7 + 22.0, 859.1 - 22.0
        inner_t, inner_b = 104.9 + 16.0, 454.4 - 16.0

        def _run_callout(text, *, anchor_rects, blocked):
            sh = _FakeShape('花字模板', 100.0, 100.0, 200.0, 40.0, '花字', size=34.0)

            def _fake_ink_box(s):
                fsz = float(s.TextFrame2.TextRange.Font.Size)
                txt = s.TextFrame.TextRange.Text
                w = max(60.0, len(txt) * fsz * 1.1)
                h = max(26.0, fsz * 1.48)
                return (float(s.Left), float(s.Top), float(s.Left) + w, float(s.Top) + h)

            with patch.object(boards, 'clone_preinjected', return_value=sh), \
                 patch.object(boards, 'ink_box', side_effect=_fake_ink_box):
                placed = boards.place_callout(
                    None, None, text,
                    anchor_rects=anchor_rects,
                    blocked=blocked,
                    frame_rect=frame,
                )
            return placed, float(sh.TextFrame2.TextRange.Font.Size)

        # 9a. S30 case: long callout near end of line 6 must NOT overflow right green border (fr_r - 22)
        s30_lines = [
            (164.7, 158.1 + i * 30.0, 799.1, 181.2 + i * 30.0) for i in range(5)
        ] + [(164.7, 312.2, 581.9, 335.3)]
        cite_obs = [(645.0, 385.0, 809.0, 409.0)]
        box30, _ = _run_callout(
            '不爱惜百姓灭亡越快',
            anchor_rects=[(760.1, 282.2, 40.9, 23.1), (162.8, 312.2, 419.0, 23.1)],
            blocked=s30_lines + cite_obs,
        )
        self.assertGreaterEqual(box30[0], inner_l)
        self.assertLessEqual(box30[2], inner_r)
        self.assertGreaterEqual(box30[1], inner_t)
        self.assertLessEqual(box30[3], inner_b)

        # 9b. S29 case: mid-paragraph anchor must NOT squeeze into top slit (< 104.9 or < 68.0)
        box29, _ = _run_callout(
            '对比秦朝快速灭亡',
            anchor_rects=[(274.8, 282.2, 273.4, 23.1)],
            blocked=s30_lines + cite_obs,
        )
        self.assertGreaterEqual(box29[0], inner_l)
        self.assertLessEqual(box29[2], inner_r)
        self.assertGreaterEqual(box29[1], inner_t)
        self.assertLessEqual(box29[3], inner_b)

        # 9c. Tight frame where default 27pt cannot fit -> shrinks cleanly (>= 22pt) inside white area
        tight_obs = [
            (130.0, 130.0, 825.0, 386.0),  # fills almost entire white interior leaving only 44pt bottom strip
            (130.0, 386.0, 595.0, 430.0),  # leaves only [595..831] (~236pt wide x 44pt tall) in bottom-right
        ]
        box_shrink, sz_shrink = _run_callout(
            '不爱惜百姓灭亡越快',
            anchor_rects=[(160.0, 280.0, 200.0, 24.0)],
            blocked=tight_obs,
        )
        self.assertGreaterEqual(sz_shrink, 22.0)
        self.assertLess(sz_shrink, 27.0)
        self.assertGreaterEqual(box_shrink[0], inner_l)
        self.assertLessEqual(box_shrink[2], inner_r)
        self.assertGreaterEqual(box_shrink[1], inner_t)
        self.assertLessEqual(box_shrink[3], inner_b)

        # 9d. _place_badges_board with has_top_title=True leaves >= 18pt gap below author bottom
        title_sh = _FakeShape('全文｜篇名', 180.0, 87.6, 600.0, 29.0, '阿房宫赋', ink=(380.0, 87.6, 200.0, 29.0))
        author_sh = _FakeShape('全文｜作者', 180.0, 124.6, 600.0, 21.5, '唐·杜牧', ink=(440.0, 124.6, 80.0, 18.3))
        created_tbs = []

        class _BadgeShapes(list):
            def Item(self, key):
                for sh in self:
                    if sh.Name == key:
                        return sh
                raise KeyError(key)

            def AddShape(self, kind, l, t, w, h):
                sh = _FakeShape('', l, t, w, h)
                sh.Fill = SimpleNamespace(Visible=0, ForeColor=SimpleNamespace(RGB=0))
                sh.Line = SimpleNamespace(Visible=0, ForeColor=SimpleNamespace(RGB=0), Weight=1.0, DashStyle=1)
                self.append(sh)
                return sh

            def AddTextbox(self, o, l, t, w, h):
                sh = _FakeShape('', l, t, w, h)
                created_tbs.append(sh)
                self.append(sh)
                return sh

        b_shapes = _BadgeShapes([title_sh, author_sh])
        with patch.object(boards, 'set_text_box'), \
             patch.object(boards, 'ink_box', side_effect=lambda s: (
                 s.TextFrame2.TextRange.BoundLeft,
                 s.TextFrame2.TextRange.BoundTop,
                 s.TextFrame2.TextRange.BoundLeft + s.TextFrame2.TextRange.BoundWidth,
                 s.TextFrame2.TextRange.BoundTop + s.TextFrame2.TextRange.BoundHeight,
             )):
            boards._place_badges_board(
                SimpleNamespace(Shapes=b_shapes),
                {'kind': 'badges', 'title': '赋的写法', 'slots': ['铺排', '夸张'], 'footer': '阿房宫的奢华与庞大'},
                {},
            )
        badge_title = next(sh for sh in created_tbs if sh.Name == '板子｜徽章标题')
        self.assertGreaterEqual(badge_title.Top - (author_sh.Top + author_sh.Height), 18.0)

    def test_10_com_geometry_audit_wide_board_4edge_straddle_and_top_slit(self):
        wide_frame = lambda: _FakeShape('研读｜宽板', 104.7, 104.9, 754.4, 349.5)
        body = lambda: _FakeShape('研读｜原文', 164.7, 158.1, 634.4, 185.1, SAMPLE_PASSAGE, ink=(164.7, 158.1, 634.4, 185.1))

        # 10a. Right-border straddle (S30 regression)
        right_hit = _FakeDeck([[wide_frame(), body(), _FakeShape('花字｜右骑框', 584.7, 303.9, 267.3, 40.0, '不爱惜百姓灭亡越快')]])
        errs_r, _ = self._codes(right_hit)
        self.assertIn('花字骑跨边框', errs_r)

        # 10b. Top-border straddle + top-slit (< 68pt, S29 regression)
        top_hit = _FakeDeck([[wide_frame(), body(), _FakeShape('花字｜顶狭缝', 633.1, 62.9, 240.3, 40.0, '对比秦朝快速灭亡')]])
        errs_t, _ = self._codes(top_hit)
        self.assertIn('花字骑跨边框', errs_t)
        self.assertIn('花字贴顶越界', errs_t)

        # 10c. Left-border straddle
        left_hit = _FakeDeck([[wide_frame(), body(), _FakeShape('花字｜左骑框', 110.0, 350.0, 180.0, 38.0, '左骑框测试')]])
        errs_l, _ = self._codes(left_hit)
        self.assertIn('花字骑跨边框', errs_l)

        # 10d. Bottom-border straddle
        bot_hit = _FakeDeck([[wide_frame(), body(), _FakeShape('花字｜下骑框', 300.0, 420.0, 200.0, 38.0, '下骑框测试')]])
        errs_b, _ = self._codes(bot_hit)
        self.assertIn('花字骑跨边框', errs_b)

        # 10e. Clean in-frame placement passes with 0 errors and 0 warnings
        cite = _FakeShape('研读｜出处', 645.0, 382.8, 164.0, 28.0, '——选自《阿房宫赋》')
        clean = _FakeDeck([[wide_frame(), body(), cite, _FakeShape('花字｜内白区安全', 260.0, 352.0, 240.0, 38.0, '对比秦朝快速灭亡')]])
        rep_ok = geometry.audit_open_deck(clean)
        self.assertEqual(rep_ok['errors'], [])
        self.assertEqual(rep_ok['warnings'], [])


if __name__ == '__main__':
    unittest.main()
