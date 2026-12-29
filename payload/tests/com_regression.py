"""Standalone 10-page real PowerPoint COM boundary regression suite (~30s).

Usage:
    python .agents/skills/classical-ppt-simple/tests/com_regression.py

Synthesizes a 10-slide L3 stress deck (P01..P10) covering 7 high-risk boundary classes,
runs render_lesson.render_plan(..., skip_gate=True) + com_geometry_audit.audit_pptx_file(...),
asserts strict COM geometry invariants per slide, exports 10 PNGs via PowerPoint COM,
and stitches a labeled contact sheet PNG.
"""
from __future__ import annotations

import json
import math
from pathlib import Path
import shutil
import sys
import time

sys.stdout.reconfigure(encoding='utf-8')

SKILL_ROOT = Path(__file__).resolve().parents[1]
REPO_ROOT = Path(__file__).resolve().parents[4]
SCRIPTS_DIR = SKILL_ROOT / 'scripts'
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from PIL import Image, ImageDraw, ImageFont
import win32com.client
from win32com.client.dynamic import Dispatch

import com_geometry_audit as geom_audit
import lesson_compiler as compiler
from native import saved_copy
import render_lesson as render
from study_group import char_span, quiet_powerpoint


OUT_DIR = REPO_ROOT / 'work' / 'com-regression'
OUT_PPTX = OUT_DIR / 'boundary_regression.pptx'
PLAN_PATH = OUT_DIR / 'render_plan.json'
STATE_MAP_PATH = OUT_DIR / 'state-map.json'
AUDIT_REPORT_PATH = OUT_DIR / 'audit_report.json'
SLIDES_PNG_DIR = OUT_DIR / 'slides_png'
LOCAL_SHEET_PATH = OUT_DIR / 'contact_sheet.png'

# Compliant L3 classical Chinese text excerpts (《阿房宫赋》)
P1_TEXT = (
    '六王毕，四海一，蜀山兀，阿房出。覆压三百余里，隔离天日。骊山北构而西折，'
    '直走咸阳。二川溶溶，流入宫墙。五步一楼，十步一阁；廊腰缦回，檐牙高啄。'
)  # 71 chars
P2_TEXT = (
    '各抱地势，钩心斗角。盘盘焉，囷囷焉，蜂房水涡，矗不知其几千万落。'
    '一日之内，一宫之间，而气候不齐。明星荧荧，开妆镜也；绿云扰扰，梳晓鬟也；'
    '渭流涨腻，弃脂水也；烟斜雾横，焚椒兰也。雷霆乍惊，宫车过也；辘辘远听，杳不知其所之也。'
)  # 111 chars
P3_TEXT = (
    '嗟乎！一人之心，千万人之心也。秦爱纷奢，人亦念其家。奈何取之尽锱铢，'
    '用之如泥沙？使负栋之柱，多于南亩之农夫；架梁之椽，多于机上之工女；'
    '钉头磷磷，多于在庾之粟粒；管弦呕哑，多于市人之言语。'
)  # 93 chars -> total 274 chars

STUDY_LONG_71 = (
    '六王毕，四海一，蜀山兀，阿房出。覆压三百余里，隔离天日。骊山北构而西折，'
    '直走咸阳。二川溶溶，流入宫墙。五步一楼，十步一阁；廊腰缦回，檐牙高啄。'
)  # exact 71 chars

STUDY_SHORT_43 = '廊腰缦回，檐牙高啄；鼎铛玉石，金块珠砾，弃掷逦迤，秦人视之，亦不甚惜。'  # 35 chars -> short passage with 鼎铛玉石 & 逦迤


def build_regression_actions() -> dict:
    assert 270 <= len(P1_TEXT + P2_TEXT + P3_TEXT) <= 295
    assert len(STUDY_LONG_71) == 71

    def_1 = {'text': '腰：名词作状语，像人腰一样连绵。', 'category': '词类活用'}
    def_2 = {'text': '鼎铛玉石：把宝鼎当作铁锅，把美玉当作石头，形容极度奢侈。'}
    def_3 = {'text': '逦迤：连续不断的样子。', 'category': '词类活用'}

    summary_knowledge = [
        '毕：完结，灭亡。',
        '腰：名词作状语，像人腰一样连绵不断。',
        '鼎铛玉石：把宝鼎当作铁锅，形容极度奢侈。',
        '逦迤：连续不断的样子。',
        '一：数词作动词，统一天下。',
        '兀：形容词作动词，把山上的树木砍光。',
        '北：名作状，向北。',
        '西：名作状，向西。',
        '直走：一直通向，直达。',
        '溶溶：水流宽广舒缓。',
        '缦回：萦绕曲折的样子。',
        '囷囷：楼阁屈曲盘旋。',
        '荧荧：光亮闪烁的样子。',
        '扰扰：纷乱繁多的样子。',
        '涨腻：河水泛起一层油腻。',
        '幸：帝王到某处宠幸妃嫔。',
        '纷奢：过分奢侈浪费。',
        '锱铢：极小的重量单位，代微末钱财。',
    ]
    assert len(summary_knowledge) == 18

    return {
        'level': 'L3',
        'title': '阿房宫赋（节选）',
        'author': '唐·杜牧',
        'book_citation': '——选自《樊川文集》',
        'lesson_citation': '——选自《阿房宫赋》',
        'third_section_title': '写法赏析',
        'style_preset': 'prose_balanced',
        'actions': [
            # P01: L3 multi-paragraph long fulltext (289 chars)
            {
                'id': 'p01-fulltext',
                'type': 'fulltext',
                'title': '阿房宫赋（节选）',
                'paragraphs': [P1_TEXT, P2_TEXT, P3_TEXT],
                'notes': '请同学们自由朗读课文，注意读准字音、读通文句。',
            },
            # P02: L3 reading orange dashed frame + yellow 3D label
            {
                'id': 'p02-reading',
                'type': 'reading',
                'section': '古文通读',
                'focus': '六王毕，四海一，蜀山兀，阿房出。覆压三百余里，隔离天日。骊山北构而西折，直走咸阳。二川溶溶，流入宫墙。',
                'label': '秦宫之宏',
                'notes': '这一层先写出阿房宫占地广袤、气势宏伟的规模。',
            },
            # P03: Pure single-card prompt (no answer box)
            {
                'id': 'p03-prompt',
                'type': 'prompt',
                'section': '古文通读',
                'prompt_kind': 'think',
                'question': '秦始皇倾尽天下人力物力修建阿房宫，最终却招致了怎样的结局？',
                'notes': '大家思考一个问题：秦始皇倾尽天下人力物力修建阿房宫，最终却招致了怎样的结局？',
            },
            # P04: study_split 71-char baseline
            {
                'id': 'p04-study-long',
                'type': 'study',
                'section': '语段研读',
                'text': STUDY_LONG_71,
                'highlight': '六王毕，四海一，蜀山兀，阿房出。',
                'red': ['毕'],
                'definitions': [{'word': '毕', 'meaning': '完结，灭亡。'}],
                'notes': '“毕”是完结、灭亡的意思。',
            },
            # P05: study_split 43-char short passage step 1 (same-lesson frame/cite lock + vertical centering)
            {
                'id': 'p05-study-short-1',
                'type': 'study',
                'section': '语段研读',
                'text': STUDY_SHORT_43,
                'board_group_id': 'short43#b1',
                'highlight': '廊腰缦回，檐牙高啄；',
                'red': ['腰'],
                'definitions': [def_1],
                'notes': '“腰”在这里是名词作状语，像人腰一样连绵。',
            },
            # P06: study_split 3-def orphan-trigger ('侈。') + below-line & inline capsule size consistency + bottom breathing margin
            {
                'id': 'p06-study-short-2',
                'type': 'study',
                'section': '语段研读',
                'text': STUDY_SHORT_43,
                'board_group_id': 'short43#b1',
                'merge_reason': '右栏词义孤字消解、底距留白与同行/行下胶囊一致回归测试',
                'highlight': '鼎铛玉石，金块珠砾，弃掷逦迤，',
                'red': ['腰', '鼎铛玉石', '逦迤'],
                'definitions': [def_1, def_2, def_3],
                'notes': '再看“鼎铛玉石”和“逦迤”的意思。',
            },
            # P07: appreciation reuse_fulltext + viewpoint_dashed + blue/green brush + red clash avoidance
            {
                'id': 'p07-appreciation',
                'type': 'appreciation',
                'section': '写法赏析',
                'paragraphs': [P1_TEXT, P2_TEXT, P3_TEXT],
                'reuse_fulltext': True,
                'theme_tag': {'text': '铺陈极写，对比鲜明', 'style': 'viewpoint_dashed'},
                'marks': [
                    {'text': '六王毕，四海一，蜀山兀，阿房出。', 'color': 'blue'},
                    {'text': '奈何取之尽锱铢，用之如泥沙？', 'color': 'green'},
                ],
                'red': ['取之尽锱铢'],
                'notes': '作者先铺写秦宫声势，再以“取之尽锱铢”发出痛惜之问。',
            },
            # P08: Section 3 standalone centered numbered_list with title+author + 4 items + footer (must stay <= 485pt)
            {
                'id': 'p08-board',
                'type': 'board',
                'section': '写法赏析',
                'show_lesson_title': True,
                'board': {
                    'kind': 'numbered_list',
                    'title': '以史为鉴四重递进',
                    'slots': [
                        {'title': '铺写奢华。', 'text': '“取之尽锱铢，用之如泥沙”'},
                        {'title': '民怨沸腾。', 'text': '“使天下之人，不敢言而敢怒”'},
                        {'title': '秦朝速亡。', 'text': '“戍卒叫，函谷举，楚人一炬，可怜焦土”'},
                        {'title': '借古讽今。', 'text': '“后人哀之而不鉴之，亦使后人而复哀后人也”'},
                    ],
                    'visible_count': 4,
                    'footer': '爱民则存，失民则亡',
                },
                'notes': '由此可以看出文章由奢华写到灭亡、借古讽今的四重递进。',
            },
            # P09: Section 3 standalone centered native contrast table (3 cols x 4 rows + highlight_row 2)
            {
                'id': 'p09-table',
                'type': 'table',
                'section': '写法赏析',
                'headers': ['描写对象', '原文例句', '核心对比'],
                'rows': [
                    ['栋柱农夫', '“使负栋之柱，多于南亩之农夫”', '宫殿之柱多于耕者'],
                    ['梁椽工女', '“架梁之椽，多于机上之工女”', '屋宇之椽多于织女'],
                    ['管弦言语', '“管弦呕哑，多于市人之言语”', '靡靡之音盖过民声'],
                ],
                'highlight_row': 2,
                'notes': '连用一组排比对比，把统治者的奢靡与百姓的劳苦摆在眼前。',
            },
            # P10: summary 3 columns, 18 long items
            {
                'id': 'p10-summary',
                'type': 'summary',
                'section': '总结与收获',
                'columns': 3,
                'knowledge': summary_knowledge,
                'takeaway': '《阿房宫赋》借铺陈阿房宫的宏伟与奢靡，深刻揭示了秦王朝挥霍无度而自取灭亡的历史教训。',
                'notes': '以上就是本节课梳理的重点文言字词与写作主旨。',
            },
        ],
    }


def _rect(sh):
    return (float(sh.Left), float(sh.Top), float(sh.Left + sh.Width), float(sh.Top + sh.Height))


def _shape_text(sh) -> str:
    try:
        if sh.HasTextFrame and sh.TextFrame.HasText:
            return sh.TextFrame.TextRange.Text.replace('\x0b', '\n')
    except Exception:
        pass
    return ''


def _walk_shapes(container):
    for sh in container:
        yield sh
        try:
            if sh.Type == 6:
                for sub in _walk_shapes(sh.GroupItems):
                    yield sub
        except Exception:
            pass


def _ink_rect(sh):
    tr = sh.TextFrame2.TextRange
    w, h = float(tr.BoundWidth), float(tr.BoundHeight)
    if w <= 0.1 or h <= 0.1:
        return None
    l, t = float(tr.BoundLeft), float(tr.BoundTop)
    return (l, t, l + w, t + h)


def _line_ink_rects(sh):
    out = []
    tr_leg = Dispatch(sh.TextFrame.TextRange)
    tr_leg._FlagAsMethod('Lines')
    cnt = int(tr_leg.Lines().Count)
    for idx in range(1, cnt + 1):
        ln = tr_leg.Lines(idx, 1)
        txt = ln.Text.rstrip('\r\n')
        if not txt.strip():
            continue
        l, t, w, h = float(ln.BoundLeft), float(ln.BoundTop), float(ln.BoundWidth), float(ln.BoundHeight)
        out.append((idx, txt, (l, t, l + w, t + h)))
    return out


def _justified_indent_diffs(sh) -> list[float]:
    """Measure |Line1.Char1.Left - Line2.Char3.Left| for each >=2-line justified paragraph."""
    tr_leg = Dispatch(sh.TextFrame.TextRange)
    tr_leg._FlagAsMethod('Paragraphs')
    tr2 = sh.TextFrame2.TextRange
    p_cnt = int(tr2.Paragraphs.Count)
    diffs = []
    for p_idx in range(1, p_cnt + 1):
        p_leg = Dispatch(tr_leg.Paragraphs(p_idx, 1))
        p_leg._FlagAsMethod('Lines')
        if int(p_leg.Lines().Count) < 2:
            continue
        l1 = Dispatch(p_leg.Lines(1, 1))
        l1._FlagAsMethod('Characters')
        l1_txt = l1.Text.rstrip('\r\n')
        l2 = Dispatch(p_leg.Lines(2, 1))
        l2._FlagAsMethod('Characters')
        l2_txt = l2.Text.rstrip('\r\n')
        if not l1_txt or len(l2_txt) < 3:
            continue
        c1_x = float(l1.Characters(*char_span(l1_txt, 0, 1)).BoundLeft)
        c3_x = float(l2.Characters(*char_span(l2_txt, 2, 1)).BoundLeft)
        diffs.append(abs(c1_x - c3_x))
    return diffs


def _cjk_count(s: str) -> int:
    return sum(1 for ch in s if '\u4e00' <= ch <= '\u9fff')


def _rgb_to_bgr_tuple(rgb_int: int) -> tuple[int, int, int]:
    r = rgb_int & 0xFF
    g = (rgb_int >> 8) & 0xFF
    b = (rgb_int >> 16) & 0xFF
    return (r, g, b)


def _para_first_line_top(sh, full_text: str, paras: list[str], para_idx: int) -> float:
    offset = sum(len(p) + 1 for p in paras[:para_idx])
    ws = len(paras[para_idx]) - len(paras[para_idx].lstrip())
    tr_leg = Dispatch(sh.TextFrame.TextRange)
    tr_leg._FlagAsMethod('Characters')
    g = tr_leg.Characters(*char_span(full_text, offset + ws, 1))
    return float(g.BoundTop)


def run_com_assertions_and_export(pptx_path: Path, png_dir: Path) -> list[dict]:
    """Open PPTX in PowerPoint COM, assert all P01..P10 hard invariants, and export 10 PNGs."""
    png_dir.mkdir(parents=True, exist_ok=True)
    app = win32com.client.Dispatch('PowerPoint.Application')
    metrics_rows = []
    with saved_copy(app, pptx_path) as (deck, _):
        assert int(deck.Slides.Count) == 10, f'Expected 10 slides, got {deck.Slides.Count}'

        def shapes_by_name(sld):
            d = {}
            for sh in sld.Shapes:
                nm = sh.Name or ''
                if nm and nm not in d:
                    d[nm] = sh
            return d

        # --- P01: fulltext ---
        s1 = deck.Slides.Item(1)
        m1 = shapes_by_name(s1)
        assert '全文｜竹叶' in m1, 'P01 缺少 全文｜竹叶'
        b1 = m1['全文｜原文']
        b1_ir = _ink_rect(b1)
        b1_vis_r = render._visual_ink_right(b1)
        b1_fsz = float(b1.TextFrame2.TextRange.Font.Size)
        b1_indent_diffs = _justified_indent_diffs(b1)
        assert b1_ir[0] >= 75.0, f'P01 left ink {b1_ir[0]:.2f} < 75.0pt (too close to left roller)'
        assert b1_vis_r <= 885.0, f'P01 right visual ink {b1_vis_r:.2f} > 885.0pt (too close to right roller)'
        assert b1_ir[2] <= 888.0, f'P01 right bound {b1_ir[2]:.2f} > 888.0pt'
        assert b1_fsz >= 20.0, f'P01 font size {b1_fsz:.1f}pt < 20.0pt'
        assert b1_indent_diffs and max(b1_indent_diffs) <= 1.5, f'P01 两字缩进偏差过大: {b1_indent_diffs}'
        p01_lines = _line_ink_rects(b1)
        p01_meta_xy = {
            nm: (float(m1[nm].Left), float(m1[nm].Top))
            for nm in ('全文｜篇名', '全文｜作者', '全文｜出处')
            if nm in m1
        }
        metrics_rows.append({
            'slide': 'P01 fulltext',
            'detail': f'size={b1_fsz:.1f}pt inkX=[{b1_ir[0]:.1f},{b1_vis_r:.1f}] indent_diff={max(b1_indent_diffs):.2f}pt',
        })

        # --- P02: reading ---
        s2 = deck.Slides.Item(2)
        m2 = shapes_by_name(s2)
        assert '全文｜竹叶' not in m2, 'P02 不应含 全文｜竹叶'
        assert '全文｜出处' in m2, 'P02 丢失 全文｜出处'
        b2 = m2['全文｜原文']
        p02_lines = _line_ink_rects(b2)
        assert [x[1] for x in p02_lines] == [x[1] for x in p01_lines], 'P02 与 P01 断行字序不同'
        line_drift = max(
            max(abs(a[2][0] - b[2][0]), abs(a[2][1] - b[2][1]))
            for a, b in zip(p01_lines, p02_lines)
        )
        assert line_drift <= 0.5, f'P02 相对 P01 发生跳行/跳位: {line_drift:.2f}pt'
        cal2 = next((sh for sh in s2.Shapes if (sh.Name or '').startswith(('通读｜结构花字', '花字｜', '通读花字｜'))), None)
        assert cal2 is not None, 'P02 缺少黄色结构花字'
        c2_ir = _ink_rect(cal2) or _rect(cal2)
        c2_box = (c2_ir[0] - 2.0, c2_ir[1] - 2.0, c2_ir[2] + 2.0, c2_ir[3] + 2.0)
        b2_fsz = float(b2.TextFrame2.TextRange.Font.Size)
        for _, _, lbox in p02_lines:
            assert not geom_audit.severe_callout_overlap(c2_box, lbox, b2_fsz), 'P02 结构花字压盖正文'
        assert float(cal2.Left + cal2.Width) <= 905.0, f'P02 结构花字空框右沿越界: {cal2.Left + cal2.Width:.1f}pt'
        metrics_rows.append({
            'slide': 'P02 reading',
            'detail': f'line_drift={line_drift:.2f}pt lbl_R={cal2.Left + cal2.Width:.1f}pt cite=True bamboo=False',
        })

        # --- P03: prompt ---
        s3 = deck.Slides.Item(3)
        m3 = shapes_by_name(s3)
        assert '交互｜思考板' in m3, 'P03 缺少 交互｜思考板'
        assert '交互｜揭晓板' not in m3, 'P03 违规存在 交互｜揭晓板'
        for sh in _walk_shapes([m3['交互｜思考板']]):
            txt = _shape_text(sh).strip()
            if not txt:
                continue
            lns = _line_ink_rects(sh)
            if len(lns) >= 2:
                last_cjk = _cjk_count(lns[-1][1])
                assert last_cjk > 1, f'P03 思考板末行单字孤行: {lns[-1][1]!r}'
        metrics_rows.append({
            'slide': 'P03 prompt',
            'detail': 'think_card=True reveal_board=False orphan=0',
        })

        # --- P04: study_split 71-char baseline ---
        s4 = deck.Slides.Item(4)
        m4 = shapes_by_name(s4)
        p04_frame_rc = _rect(m4['研读｜左板'])
        p04_fh = p04_frame_rc[3] - p04_frame_rc[1]
        p04_cite_ir = _ink_rect(m4['研读｜出处'])
        p04_cite_y = p04_cite_ir[1]
        p04_body = m4['研读｜原文']
        p04_indent_diffs = _justified_indent_diffs(p04_body)
        assert p04_indent_diffs and max(p04_indent_diffs) <= 1.5, f'P04 两字缩进偏差: {p04_indent_diffs}'
        metrics_rows.append({
            'slide': 'P04 study_split(71)',
            'detail': f'frame_h={p04_fh:.2f}pt cite_y={p04_cite_y:.2f}pt indent_diff={max(p04_indent_diffs):.2f}pt',
        })

        # --- P05: study_split 43-char short passage step 1 ---
        s5 = deck.Slides.Item(5)
        m5 = shapes_by_name(s5)
        p05_frame_rc = _rect(m5['研读｜左板'])
        p05_fh = p05_frame_rc[3] - p05_frame_rc[1]
        p05_cite_ir = _ink_rect(m5['研读｜出处'])
        p05_cite_y = p05_cite_ir[1]
        p05_body = m5['研读｜原文']
        p05_orig_top = float(p05_body.Top)
        p05_body_ir = _ink_rect(p05_body)

        fh_diff = abs(p05_fh - p04_fh)
        cite_diff = abs(p05_cite_y - p04_cite_y)
        assert fh_diff == 0.0, f'P05 vs P04 外框高度差 {fh_diff:.4f}pt != 0.00pt'
        assert cite_diff <= 0.5, f'P05 vs P04 出处 Y 差 {cite_diff:.2f}pt > 0.5pt'

        inner_top = p05_frame_rc[1] + 24.0
        avail_bot = p05_cite_y - 14.0
        top_gap = p05_body_ir[1] - inner_top
        bot_gap = avail_bot - p05_body_ir[3]
        gap_ratio = top_gap / max(1.0, bot_gap)
        assert 0.60 <= gap_ratio <= 1.65, f'P05 短段留白失衡: top={top_gap:.1f}pt bot={bot_gap:.1f}pt ratio={gap_ratio:.2f}'
        metrics_rows.append({
            'slide': 'P05 study_split(43)',
            'detail': f'fh_diff={fh_diff:.2f}pt cite_diff={cite_diff:.2f}pt top/bot={top_gap:.1f}/{bot_gap:.1f}pt (ratio={gap_ratio:.2f})',
        })

        # --- P06: study_split orphan elimination ('侈。') + bottom breathing margin <= 396pt + capsule consistency ---
        s6 = deck.Slides.Item(6)
        m6 = shapes_by_name(s6)
        p06_orig_top = float(m6['研读｜原文'].Top)
        orig_top_jump = abs(p06_orig_top - p05_orig_top)
        assert orig_top_jump <= 0.1, f'P06 vs P05 左栏正文 orig_top 跳动 {orig_top_jump:.3f}pt > 0.1pt'

        defs_sh = m6['研读｜释义']
        defs_ir = _ink_rect(defs_sh)
        assert defs_ir is not None and defs_ir[3] <= 396.0, (
            f'P06 词义底边 {defs_ir[3] if defs_ir else None}pt > 396.0pt（距白纸底 406pt 不足 10pt）'
        )
        defs_full = defs_sh.TextFrame.TextRange.Text
        defs_paras = defs_full.split('\r')
        defs_lines = _line_ink_rects(defs_sh)
        # Verify NO single-char orphan (like '侈。') in any wrapped definition paragraph
        p_groups = [[] for _ in defs_paras]
        p_cur, acc_l = 0, 0
        for _, ltxt, _ in defs_lines:
            if p_cur < len(defs_paras):
                p_groups[p_cur].append(ltxt.strip())
                acc_l += len(ltxt)
                if acc_l >= len(defs_paras[p_cur].rstrip()):
                    p_cur += 1
                    acc_l = 0
        for grp in p_groups:
            if len(grp) >= 2:
                last_cjk = _cjk_count(grp[-1])
                assert last_cjk > 1, f'P06 右栏词义出现单字孤行: {grp[-1]!r}'

        caps = sorted([sh for sh in s6.Shapes if (sh.Name or '').startswith('研读｜分类胶囊｜')], key=lambda x: x.Name)
        assert len(caps) >= 2, f'P06 预期至少 2 个分类胶囊，实际 {len(caps)}'
        cap1 = m6['研读｜分类胶囊｜1']
        cap1_rc = _rect(cap1)
        assert cap1_rc[3] <= 406.0, f'P06 行下胶囊1底边 {cap1_rc[3]:.1f}pt > 406.0pt'
        next_p_top_1 = _para_first_line_top(defs_sh, defs_full, defs_paras, 1)
        cap1_gap = next_p_top_1 - cap1_rc[3]
        assert cap1_gap >= 1.5, f'P06 行下胶囊1距下段顶边 {cap1_gap:.2f}pt < 1.5pt'

        cap2 = m6['研读｜分类胶囊｜3']
        cap2_rc = _rect(cap2)
        assert cap2_rc[3] <= 406.0, f'P06 行尾胶囊底边 {cap2_rc[3]:.1f}pt > 406.0pt'
        assert abs((cap1_rc[2] - cap1_rc[0]) - (cap2_rc[2] - cap2_rc[0])) <= 1.0, (
            f'P06 行下胶囊与行尾胶囊宽度不一致: {cap1_rc[2]-cap1_rc[0]:.1f} vs {cap2_rc[2]-cap2_rc[0]:.1f}'
        )
        assert abs((cap1_rc[3] - cap1_rc[1]) - (cap2_rc[3] - cap2_rc[1])) <= 1.0, (
            f'P06 行下胶囊与行尾胶囊高度不一致: {cap1_rc[3]-cap1_rc[1]:.1f} vs {cap2_rc[3]-cap2_rc[1]:.1f}'
        )
        metrics_rows.append({
            'slide': 'P06 study_split(orphan)',
            'detail': f'defs_bot={defs_ir[3]:.1f}pt(<=396) orphan=0 cap1_gap={cap1_gap:.1f}pt cap_eq=True',
        })

        # --- P07: appreciation reuse_fulltext + viewpoint_dashed + red-on-green avoidance ---
        s7 = deck.Slides.Item(7)
        m7 = shapes_by_name(s7)
        meta_drifts = []
        for nm in ('全文｜篇名', '全文｜作者', '全文｜出处'):
            assert nm in m7, f'P07 丢失 {nm}'
            d_xy = max(abs(float(m7[nm].Left) - p01_meta_xy[nm][0]), abs(float(m7[nm].Top) - p01_meta_xy[nm][1]))
            meta_drifts.append(d_xy)
        max_meta_drift = max(meta_drifts)
        assert max_meta_drift <= 0.5, f'P07 篇名/作者/出处相对 P01 跳动 {max_meta_drift:.2f}pt > 0.5pt'

        vc = next((sh for sh in s7.Shapes if (sh.Name or '').startswith('主题标签｜观点卡｜')), None)
        assert vc is not None, 'P07 缺少 viewpoint_dashed 观点卡'
        vc_rc = _rect(vc)
        assert vc_rc[2] <= 856.0, f'P07 观点卡右缘 {vc_rc[2]:.1f}pt > 856.0pt'
        for nm in ('全文｜篇名', '全文｜作者', '全文｜出处', '全文｜原文'):
            tgt_ir = _ink_rect(m7[nm])
            iw, ih = geom_audit._intersect(vc_rc, tgt_ir)
            assert not (iw > 1.5 and ih > 1.5), f'P07 观点卡压盖 {nm}: {iw:.1f}x{ih:.1f}pt'

        # Verify NO red text glyph sits over any green brush shape
        green_brushes = []
        for sh in s7.Shapes:
            if (sh.Name or '').startswith('品读｜刷条｜'):
                try:
                    r, g, b = _rgb_to_bgr_tuple(int(sh.Fill.ForeColor.RGB))
                    if g > r + 40 and g > b + 40:
                        green_brushes.append(_rect(sh))
                except Exception:
                    pass
        p7_body = m7['全文｜原文']
        p7_full = p7_body.TextFrame.TextRange.Text
        tr7_leg = Dispatch(p7_body.TextFrame.TextRange)
        tr7_leg._FlagAsMethod('Characters')
        red_count = 0
        for idx in range(len(p7_full)):
            ch = p7_full[idx]
            if ch in '\r\n\x0b ':
                continue
            g = tr7_leg.Characters(*char_span(p7_full, idx, 1))
            if int(g.Font.Color.RGB) == render.RED:
                red_count += 1
                g_box = (float(g.BoundLeft), float(g.BoundTop), float(g.BoundLeft + g.BoundWidth), float(g.BoundTop + g.BoundHeight))
                for gb in green_brushes:
                    iw, ih = geom_audit._intersect(g_box, gb)
                    assert not (iw > 1.0 and ih > 1.0), f'P07 出现红字「{ch}」直接压在绿刷条上'
        assert red_count > 0, 'P07 未检测到标红字符'
        metrics_rows.append({
            'slide': 'P07 appreciation',
            'detail': f'meta_drift={max_meta_drift:.2f}pt vc_right={vc_rc[2]:.1f}pt green_brushes={len(green_brushes)} red_chars={red_count}',
        })

        # --- P08: board numbered_list (with title+author + 4 items + footer; bottom <= 485pt) ---
        s8 = deck.Slides.Item(8)
        m8 = shapes_by_name(s8)
        assert '全文｜篇名' in m8 and '全文｜作者' in m8, 'P08 应保留顶部篇名与作者'
        nl_outer = m8['板子｜序号外框']
        nl_rc = _rect(nl_outer)
        assert nl_rc[2] <= 840.0, f'P08 序号外框右界 {nl_rc[2]:.1f}pt > 840.0pt'
        assert nl_rc[3] <= 485.0, f'P08 序号外框底边 {nl_rc[3]:.1f}pt > 485.0pt（刺穿卷轴）'
        author_ir = _ink_rect(m8['全文｜作者'])
        if author_ir:
            assert nl_rc[1] >= author_ir[3] + 8.0, f'P08 序号外框顶边 {nl_rc[1]:.1f}pt 紧贴/压盖作者底边 {author_ir[3]:.1f}pt'
        assert '板子｜序号底评' in m8, 'P08 缺少 footer 底评'
        for sh in s8.Shapes:
            nm = sh.Name or ''
            if nm.startswith(('板子｜序号正文｜', '板子｜序号圆点｜', '板子｜序号标题', '板子｜序号底评')):
                ir = _ink_rect(sh) or _rect(sh)
                assert ir[0] >= nl_rc[0] - 1.0 and ir[2] <= nl_rc[2] + 1.0 and ir[3] <= nl_rc[3] + 1.0, (
                    f'P08 {nm} 溢出外框: {ir} vs {nl_rc}'
                )
        metrics_rows.append({
            'slide': 'P08 board(4+footer)',
            'detail': f'outer_B={nl_rc[3]:.1f}pt(<=485) outer_R={nl_rc[2]:.1f}pt overflow=0',
        })

        # --- P09: table (3 cols x 4 rows + highlight_row 2) ---
        s9 = deck.Slides.Item(9)
        m9 = shapes_by_name(s9)
        tf_rc = _rect(m9['表格｜外框'])
        assert tf_rc[2] <= 860.0, f'P09 表格外框右界 {tf_rc[2]:.1f}pt > 860.0pt'
        tf_mid = (tf_rc[0] + tf_rc[2]) / 2.0
        assert abs(tf_mid - 480.0) <= 20.0, f'P09 表格未居中: centerX={tf_mid:.1f}pt'
        tbl = m9['课件｜原生表格'].Table
        assert int(tbl.Columns.Count) == 3 and int(tbl.Rows.Count) == 4, (
            f'P09 表格行列数不符: {tbl.Rows.Count}x{tbl.Columns.Count}'
        )
        for r_i in range(1, int(tbl.Rows.Count) + 1):
            for c_i in range(1, int(tbl.Columns.Count) + 1):
                csh = tbl.Cell(r_i, c_i).Shape
                crc = _rect(csh)
                cir = _ink_rect(csh)
                if cir:
                    assert cir[2] <= crc[2] + 2.0 and cir[3] <= crc[3] + 2.0, (
                        f'P09 单元格 ({r_i},{c_i}) 文字溢出: {cir} vs {crc}'
                    )
        metrics_rows.append({
            'slide': 'P09 table(3x4)',
            'detail': f'frame_right={tf_rc[2]:.1f}pt centerX={tf_mid:.1f}pt overflow=0',
        })

        # --- P10: summary (3 cols, 18 items, no 1-char continuation orphan, aligned left spine) ---
        s10 = deck.Slides.Item(10)
        m10 = shapes_by_name(s10)
        for req_col in ('总结｜文言知识', '总结｜文言知识｜列2', '总结｜文言知识｜列3'):
            assert req_col in m10, f'P10 未生成三列: 缺少 {req_col}'
        for col_nm in ('总结｜文言知识', '总结｜文言知识｜列2', '总结｜文言知识｜列3'):
            lns = _line_ink_rects(m10[col_nm])
            prev_t = ''
            for _, ln_t, _ in lns:
                is_cont = ('：' not in ln_t[:12] and ':' not in ln_t[:12]) and bool(prev_t)
                if is_cont:
                    assert _cjk_count(ln_t) > 1, f'P10 {col_nm} 续行出现单字孤行: {ln_t!r}'
                prev_t = ln_t
        u_left = _line_ink_rects(m10['总结｜文言知识'])[0][2][0]
        l_lines = _line_ink_rects(m10['总结｜品读收获'])
        l_left = l_lines[0][2][0]
        spine_diff = abs(u_left - l_left)
        assert spine_diff <= 3.0, f'P10 上下栏左起笔偏差 {spine_diff:.2f}pt > 3.0pt'
        metrics_rows.append({
            'slide': 'P10 summary(3col)',
            'detail': f'cols=3 upperX={u_left:.2f}pt lowerX={l_left:.2f}pt spine_diff={spine_diff:.2f}pt orphan=0',
        })

        # Export all 10 slides via PowerPoint COM
        for idx in range(1, 11):
            png_path = png_dir / f'slide_{idx:02d}.png'
            deck.Slides.Item(idx).Export(str(png_path), 'PNG', 960, 540)

    return metrics_rows


def build_contact_sheet(png_dir: Path, labels: list[str], out_paths: list[Path]) -> None:
    """Stitch 10 exported slide PNGs into a high-res labeled 2x5 contact sheet."""
    tile_w, tile_h = 640, 360
    bar_h = 34
    pad = 14
    cols, rows = 2, 5
    sheet_w = cols * tile_w + (cols + 1) * pad
    sheet_h = rows * (tile_h + bar_h) + (rows + 1) * pad
    canvas = Image.new('RGB', (sheet_w, sheet_h), (240, 237, 230))
    draw = ImageDraw.Draw(canvas)
    try:
        font = ImageFont.truetype(r'C:\Windows\Fonts\msyh.ttc', 20)
    except Exception:
        font = ImageFont.load_default()

    for idx in range(10):
        c, r = idx % cols, idx // cols
        x0 = pad + c * (tile_w + pad)
        y0 = pad + r * (tile_h + bar_h + pad)
        draw.rectangle([x0, y0, x0 + tile_w, y0 + bar_h], fill=(42, 54, 48))
        draw.text((x0 + 12, y0 + 6), labels[idx], fill=(248, 246, 240), font=font)
        slide_png = png_dir / f'slide_{idx + 1:02d}.png'
        with Image.open(slide_png) as im:
            tile = im.convert('RGB').resize((tile_w, tile_h), Image.Resampling.LANCZOS)
        canvas.paste(tile, (x0, y0 + bar_h))
        draw.rectangle([x0, y0, x0 + tile_w, y0 + bar_h + tile_h], outline=(170, 165, 155), width=2)

    for dest in out_paths:
        dest.parent.mkdir(parents=True, exist_ok=True)
        canvas.save(str(dest), format='PNG', optimize=True)


def main():
    t0 = time.perf_counter()
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    actions = build_regression_actions()
    plan, _ = compiler.compile_plan('', actions)
    PLAN_PATH.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding='utf-8')

    print(f'[1/4] Rendering 10-page COM boundary deck -> {OUT_PPTX}')
    render.render_plan(
        PLAN_PATH,
        OUT_PPTX,
        state_map_path=STATE_MAP_PATH,
        skip_gate=True,
    )

    print('[2/4] Running com_geometry_audit.audit_pptx_file...')
    with quiet_powerpoint():
        report = geom_audit.audit_pptx_file(OUT_PPTX)
        AUDIT_REPORT_PATH.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
        assert report.get('passed') is True and report.get('error_count', 1) == 0, (
            f"com_geometry_audit failed: {report.get('errors')}"
        )

        print('[3/4] Running per-slide P01..P10 COM hard invariant assertions & exporting PNGs...')
        metrics_rows = run_com_assertions_and_export(OUT_PPTX, SLIDES_PNG_DIR)

    print('[4/4] Stitching 2x5 contact sheet PNG...')
    labels = [row['slide'] for row in metrics_rows]
    build_contact_sheet(SLIDES_PNG_DIR, labels, [LOCAL_SHEET_PATH])

    elapsed = time.perf_counter() - t0
    print('\n=== 10-Slide COM Boundary Regression Summary ===')
    print(f'Audit: passed={report["passed"]}, errors={report["error_count"]}, warnings={report["warning_count"]}')
    for row in metrics_rows:
        print(f'  PASS | {row["slide"]:<21} | {row["detail"]}')
    print(f'Contact sheet -> {LOCAL_SHEET_PATH}')
    print(f'Total elapsed: {elapsed:.2f}s')


if __name__ == '__main__':
    main()
