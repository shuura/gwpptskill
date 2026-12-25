"""Universal lesson PPTX renderer: turns a concise lesson_plan.json into an editable native PPTX.

Supports L1 / L2 / L3 masters, shared study/summary pages, and all 9 core slide types:
  cover, section, fulltext, reading, study_split, study_wide, prompt, appreciation, summary

Usage:
  python scripts/render_lesson.py plan.json output.pptx [--state-map state-map.json]
"""
import argparse
import json
import math
import re
import shutil
import tempfile
import time
from pathlib import Path
from uuid import uuid4

from course_review import check as check_placeholders
from native import by_id, next_state, page_from, put_notes, saved_copy
from ooxml_inject import (
    PRE_PREFIX,
    cleanup_preinjected,
    clone_preinjected,
    find_preinjected,
    inject_prototypes,
)
from study_group import (
    BODY,
    DARK,
    DEFINITION_FACE,
    GRAY,
    MASTERS,
    MATERIAL,
    PINYIN_E_CHARS,
    PINYIN_E_FONT,
    PINYIN_FONT,
    PINYIN_RE,
    RED,
    SHARED,
    apply_pinyin_fonts,
    quiet_powerpoint,
    send_behind,
    char_span,
    characters,
    geometry,
    locate,
    normalize,
    normalize_pinyin_parens,
    paste,
    place_syntax,
    require,
    set_geometry,
    words,
)

# Master file mapping
LEVEL_MASTERS = {
    'L1': MASTERS / 'L1占位母版.pptx',
    'L2': MASTERS / 'L2占位母版.pptx',
    'L3': MASTERS / 'L3占位母版.pptx',
}

# Reading yellow structure label shape ID & native dashed frame ID on page 4 of each master
READING_LABEL_ID = {'L1': 20, 'L2': 28, 'L3': 18}
READING_FRAME_ID = {'L2': 22, 'L3': 33}

# Shared page index for right-board category capsules (shape ID 3 on SHARED pages 2..7)
CATEGORY_PAGE = {
    '古今异义': 2,
    '通假字': 3,
    '词类活用': 4,
    '使动用法': 5,
    '意动用法': 6,
    '一字多义': 7,
}

# Brush highlight shape IDs on page 2 of 小古文模板素材.pptx (item32..item35)
BRUSH_ID = {
    'blue': 34, 'item32': 34,
    'green': 37, 'item33': 37,
    'orange': 40, 'item34': 40,
    'red': 62, 'item35': 62,
}
BRUSH_COLOR = {shape_id: color for color, shape_id in BRUSH_ID.items() if not color.startswith('item')}
BRUSH_SEAM_OVERLAP = 3.5

# Callout shape IDs on page 1 of 小古文模板素材.pptx (item27..item31)
CALLOUT_ID = {
    'blue': 13, 'item27': 13,
    'orange': 14, 'item28': 14,
    'yellow': 17, 'item29': 17,
    'orange_grad': 15, 'item30': 15,
    'green_grad': 16, 'green_q': 16, 'item31': 16,
}

# Hierarchy tag shape IDs on page 9 of 小古文模板素材.pptx (item12..item25)
HIERARCHY_TAG = {
    'l1_orange_outline': [5], 'item12': [5],
    'l1_orange': [8], 'item13': [8],
    'l1_green_outline': [28, 29], 'item14': [28, 29],
    'l1_green': [30, 31, 32], 'item15': [30, 31, 32],
    'l1_blue_outline': [38, 39], 'item16': [38, 39],
    'l1_blue': [40, 41, 42], 'item17': [40, 41, 42],
    'l1_red_outline': [46, 47], 'item18': [46, 47],
    'l1_red': [48, 49, 50], 'item19': [48, 49, 50],
    'l2_orange': [15, 16], 'item20': [15, 16],
    'l2_green': [34, 35], 'item21': [34, 35],
    'l2_blue': [43, 44], 'item22': [43, 44],
    'l3_orange': [4, 17], 'item23': [4, 17],
    'l3_green': [27, 36], 'item24': [27, 36],
    'l3_blue': [37, 45], 'item25': [37, 45],
}

# Canonical board aliases mapping all 13 boards (item01..item11, item36..item37) + item26 sequence card
BOARD_KIND_MAP = {
    'item01': 'character', 'character': 'character',
    'item02': 'blue_dashed', 'blue_dashed': 'blue_dashed', 'reason_blue': 'blue_dashed', 'definitions': 'definitions',
    'item03': 'question_bar', 'question_bar': 'question_bar', 'interactive': 'question_bar',
    'item04': 'reading_task', 'reading_task': 'reading_task', 'think': 'reading_task',
    'item05': 'moral', 'moral': 'moral', 'moral_green': 'moral',
    'item06': 'title_note', 'title_note': 'title_note', 'note_tag': 'title_note',
    'item07': 'idiom', 'idiom': 'idiom',
    'item08': 'syntax', 'syntax': 'syntax',
    'item09': 'allusion', 'allusion': 'allusion',
    'item10': 'pin_moral', 'pin_moral': 'pin_moral',
    'item11': 'sentence_gloss', 'sentence_gloss': 'sentence_gloss', 'translation': 'sentence_gloss',
    'item36': 'focus_note', 'focus_note': 'focus_note', 'point_board': 'focus_note', 'explain_board': 'focus_note',
    'item37': 'reading_frame', 'reading_frame': 'reading_frame',
    'item26': 'sequence_card', 'sequence_card': 'sequence_card', 'order_card': 'sequence_card',
    'badges': 'badges', 'badge': 'badges', 'circle_badges': 'badges',
    'numbered_list': 'numbered_list', 'numbered': 'numbered_list', 'points_card': 'numbered_list',
}

# Canonical video-keyframe chrome coordinates (matched across L1/L2/L3/SHARED masters)
CHROME_BG_RECT = (0.0, 0.0, 960.0, 540.0)
CHROME_BANNER_RECT = (-0.1, 0.0, 472.5, 86.3)
CHROME_TITLE_RECT = (155.6, 11.2, 195.0, 41.4)
CHROME_BAMBOO_RECT = (867.8, 445.6, 92.2, 98.7)


def _normalize_chrome(slide, *, bg_name=None, banner_name=None, title_name=None, bamboo_name=None):
    """Lock recurring chrome shapes to canonical coordinates so slide transitions never flicker."""
    pairs = (
        (bg_name, CHROME_BG_RECT),
        (banner_name, CHROME_BANNER_RECT),
        (title_name, CHROME_TITLE_RECT),
        (bamboo_name, CHROME_BAMBOO_RECT),
    )
    for nm, rect in pairs:
        if not nm:
            continue
        try:
            sh = slide.Shapes.Item(nm)
            set_geometry(sh, *rect)
        except Exception:
            pass


def _clean_slide_title(title):
    """Fulltext/reading/appreciation headings omit outer book-title marks 《》."""
    t = normalize(title or '').strip()
    return re.sub(r'^《([^《》]+)》((?:[（(][^）)]+[）)])?)$', r'\1\2', t)


def _default_lesson_citation(meta):
    if meta.get('lesson_citation'):
        return meta['lesson_citation']
    raw = normalize(meta.get('title', '')).strip()
    if raw.startswith('《') and '》' in raw:
        return f'——选自{raw}'
    return f'——选自《{raw}》'


def keep_ids(slide, ids):
    for sh in list(slide.Shapes):
        if sh.Id not in ids and not str(sh.Name).startswith(PRE_PREFIX):
            sh.Delete()


def _inject_inline_pinyin(def_text, pinyin_str):
    """Attach inline Chinese-parenthesized pinyin right after the headword before '：' (e.g. 衣（yì）：穿。)."""
    py = (pinyin_str or '').strip().strip('()（）')
    if not py:
        return normalize_pinyin_parens(def_text)
    norm = normalize_pinyin_parens(def_text)
    if f'（{py}）' in norm:
        return norm
    for sep in ('：', ':'):
        pos = norm.find(sep)
        if pos > 0:
            return f'{norm[:pos]}（{py}）{norm[pos:]}'
    return f'{norm}（{py}）'


def clone_textbox(dst_slide, src_sh):
    """Clone a plain formatted textbox across slides without touching the Windows clipboard."""
    l, t, w, h = geometry(src_sh)
    dst = dst_slide.Shapes.AddTextbox(1, l, t, w, h)
    dst.Fill.Visible = 0
    dst.Line.Visible = 0
    stf, dtf = src_sh.TextFrame2, dst.TextFrame2
    for attr in ('AutoSize', 'WordWrap', 'VerticalAnchor', 'MarginLeft', 'MarginRight', 'MarginTop', 'MarginBottom'):
        try:
            setattr(dtf, attr, getattr(stf, attr))
        except Exception:
            pass
    str_ = stf.TextRange
    dtr = dtf.TextRange
    txt = words(src_sh)
    dtr.Text = txt
    if txt:
        sf, df = str_.Font, dtr.Font
        for attr in ('Name', 'NameFarEast', 'NameAscii', 'Size', 'Bold', 'Spacing'):
            try:
                val = getattr(sf, attr)
                if val is not None and val != '':
                    setattr(df, attr, val)
            except Exception:
                pass
        try:
            df.Fill.ForeColor.RGB = sf.Fill.ForeColor.RGB
        except Exception:
            pass
        spf, dpf = str_.ParagraphFormat, dtr.ParagraphFormat
        for attr in ('Alignment', 'LeftIndent', 'RightIndent', 'FirstLineIndent',
                     'LineRuleBefore', 'LineRuleAfter', 'LineRuleWithin',
                     'SpaceBefore', 'SpaceAfter', 'SpaceWithin'):
            try:
                setattr(dpf, attr, getattr(spf, attr))
            except Exception:
                pass
        try:
            dst.TextFrame.TextRange.ParagraphFormat.HangingPunctuation = (
                src_sh.TextFrame.TextRange.ParagraphFormat.HangingPunctuation
            )
        except Exception:
            pass
        apply_pinyin_fonts(dst, base_font=str(sf.NameFarEast or sf.Name or BODY))
    return dst


def set_text_box(sh, text, *, font=BODY, size=24, line=None, line_multiple=None, align=1, indent=0, color=DARK, anchor=1, after=0, bold=0):
    tf = sh.TextFrame2
    for attr, val in (('AutoSize', 0), ('WordWrap', -1)):
        try:
            setattr(tf, attr, val)
        except Exception:
            pass
    tf.VerticalAnchor = anchor
    tf.MarginLeft = tf.MarginRight = tf.MarginTop = tf.MarginBottom = 0
    tr = tf.TextRange
    norm_txt = normalize(text)
    tr.Text = norm_txt
    if not text:
        return
    tr.Font.Name = tr.Font.NameFarEast = font
    tr.Font.Size = size
    tr.Font.Bold = bold
    tr.Font.Spacing = 0
    tr.Font.Fill.ForeColor.RGB = color
    pf = tr.ParagraphFormat
    pf.Alignment = align
    pf.LeftIndent = pf.RightIndent = 0
    pf.FirstLineIndent = indent
    pf.LineRuleBefore = pf.LineRuleAfter = 0
    pf.SpaceBefore = 0
    pf.SpaceAfter = after
    if line_multiple is not None:
        pf.LineRuleWithin = -1
        pf.SpaceWithin = round(float(line_multiple), 2)
    else:
        pf.LineRuleWithin = 0
        pf.SpaceWithin = line if line is not None else round(size * 1.45, 1)
    try:
        sh.TextFrame.TextRange.ParagraphFormat.HangingPunctuation = 0
    except Exception:
        pass
    # Automatically apply PINYIN_FONT (+ PINYIN_E_FONT for e-series vowels) to any pinyin inside text
    apply_pinyin_fonts(sh, base_font=font)


def walk_text_shapes(shape):
    """Yield all leaf shapes with a text frame, recursing into nested groups."""
    if shape.Type == 6:
        for i in range(1, shape.GroupItems.Count + 1):
            yield from walk_text_shapes(shape.GroupItems.Item(i))
    elif shape.HasTextFrame:
        yield shape


def set_group_text(shape, text):
    """Replace text in a shape or the first non-empty text-bearing leaf in a (possibly nested) group."""
    for it in walk_text_shapes(shape):
        if words(it).strip():
            it.TextFrame.TextRange.Text = normalize(text)
            return
    for it in walk_text_shapes(shape):
        it.TextFrame.TextRange.Text = normalize(text)
        return


def ink_box(sh):
    tr = sh.TextFrame2.TextRange
    left, top = tr.BoundLeft, tr.BoundTop
    return left, top, left + tr.BoundWidth, top + tr.BoundHeight


def ink_height(sh):
    return sh.TextFrame2.TextRange.BoundHeight


def native_lines(sh):
    """Use PowerPoint's line breaks, including punctuation rules and first-line indent."""
    from win32com.client.dynamic import Dispatch
    tr = Dispatch(sh.TextFrame.TextRange)
    tr._FlagAsMethod('Lines')
    count = tr.Lines().Count
    return [tr.Lines(i, 1) for i in range(1, count + 1)]


LEFT_PUNCT = set('，。、；：”’」』）》')
MID_PUNCT = set('！？')
OPEN_PUNCT = set('“‘「『（《')

# Per-run in-memory caches (cleared at the start of render_plan)
_CHAR_BOXES_CACHE = {}
_LAYOUT_CACHE = {}
_INK_RIGHT_CACHE = {}
_LINE_SPANS_CACHE = {}


def clear_render_caches():
    _CHAR_BOXES_CACHE.clear()
    _LAYOUT_CACHE.clear()
    _INK_RIGHT_CACHE.clear()
    _LINE_SPANS_CACHE.clear()


def _layout_metrics(sh, full):
    tf = sh.TextFrame2
    tr2 = tf.TextRange
    size = float(tr2.Font.Size)
    pf = tr2.ParagraphFormat
    # PowerPoint's g.BoundHeight includes SpaceAfter on the last line of non-final paragraphs
    # and drops trailing leading on the very last line of the textbox, whereas the glyph's visual
    # vertical center relative to BoundTop depends ONLY on (size, line_pitch) uniformly across ALL lines.
    try:
        lr_within = int(pf.LineRuleWithin)
        sw_val = float(pf.SpaceWithin or 0.0)
        if lr_within == 0 and sw_val > 0:
            line_pitch = sw_val
        else:
            line_pitch = size * 1.20 * max(0.8, sw_val or 1.0)
    except Exception:
        lr_within, sw_val, line_pitch = 0, size * 1.45, size * 1.45
    line_pitch = max(size * 1.12, line_pitch)

    l0, t0 = float(sh.Left), float(sh.Top)
    anchor = int(tf.VerticalAnchor)
    try:
        hp = int(sh.TextFrame.TextRange.ParagraphFormat.HangingPunctuation)
    except Exception:
        hp = 0
    cache_key = (
        full,
        round(float(sh.Width), 2),
        round(size, 2),
        lr_within,
        round(line_pitch, 2),
        round(float(pf.SpaceAfter or 0.0), 2),
        round(float(pf.FirstLineIndent or 0.0), 2),
        int(pf.Alignment),
        anchor,
        round(float(sh.Height), 2) if anchor != 1 else None,
        str(tr2.Font.NameFarEast or ''),
        round(float(tf.MarginLeft or 0.0), 1),
        round(float(tf.MarginTop or 0.0), 1),
        round(float(tf.MarginRight or 0.0), 1),
        round(float(tf.MarginBottom or 0.0), 1) if anchor != 1 else None,
        hp,
    )
    return cache_key, l0, t0, size, line_pitch


def _native_line_spans(sh, full, key):
    """Cache Python indices for real lines. PowerPoint's Start counts UTF-16 units."""
    if key not in _LINE_SPANS_CACHE:
        offset = 0
        spans = []
        for line in native_lines(sh):
            text = line.Text.rstrip('\r\n')
            if not text:
                continue
            start = full.find(text, offset)
            require(start >= 0, '无法定位原文自然行：' + text[:20])
            offset = start + len(text)
            spans.append((start, offset))
        _LINE_SPANS_CACHE[key] = spans
    return _LINE_SPANS_CACHE[key]


def char_boxes(sh, indices=None, *, full=None, line_edges=False):
    """Return a Python-indexed box list. Only fill missing glyphs requested by this operation."""
    if full is None:
        full = words(sh)
    key, l0, t0, size, line_pitch = _layout_metrics(sh, full)
    if line_edges and indices is not None:
        # Dashed frames compare the selected range with the outer edges of each line.
        # No glyphs in the middle of unrelated text are needed for that comparison.
        indices = set(indices)
        for a, end in _native_line_spans(sh, full, key):
            indices.update((a, end - 1))
    rel_boxes = _CHAR_BOXES_CACHE.setdefault(key, {})
    char = None
    # Calibrated against PowerPoint PNG ink for BODY (霞鹜文楷 GB). The visual
    # center moves by 3/4 of a line-pitch change, including on the final line.
    # BoundHeight also includes paragraph spacing, so it cannot locate this center.
    cy_offset = 0.75 * line_pitch - 0.36 * size
    boxes = [None] * len(full)
    if indices is None:
        indices = range(len(full))
    for i in indices:
        c = full[i]
        if c in ('\r', '\n'):
            continue
        if i in rel_boxes:
            x, y, r, b = rel_boxes[i]
            boxes[i] = (x + l0, y + t0, r + l0, b + t0)
            continue
        if char is None:
            char = characters(sh)
        g = char(*char_span(full, i, 1))
        x, y, w = g.BoundLeft, g.BoundTop, g.BoundWidth
        x0, x1 = x, x + w
        # Tighten CJK full-width punctuation to its actual glyph ink so highlights cover the mark without painting trailing blank space
        if c in LEFT_PUNCT:
            x1 = x + w * 0.45
        elif c in MID_PUNCT:
            x1 = x + w * 0.58
        elif c in OPEN_PUNCT:
            x0 = x + w * 0.45
        cy = y + cy_offset
        glyph_top = cy - size * 0.52
        glyph_bot = cy + size * 0.52
        boxes[i] = (x0, glyph_top, x1, glyph_bot)
        rel_boxes[i] = (x0 - l0, glyph_top - t0, x1 - l0, glyph_bot - t0)
    return boxes


def group_lines(boxes):
    lines = []
    for box in boxes:
        if box is None:
            continue
        x, y, r, b = box
        if lines and abs(y - lines[-1][1]) < 2.0:
            lines[-1] = (min(lines[-1][0], x), min(lines[-1][1], y), max(lines[-1][2], r), max(lines[-1][3], b))
        else:
            lines.append((x, y, r, b))
    return lines


def smart_left_layout(sh, text, *, frame_left, frame_width, frame_top, frame_height,
                      top_reserve, bottom_reserve, min_side_pad,
                      max_fill_ratio, sz_cands, line_ratio_fn,
                      width_deltas=None, padding='normal', lock_size=False, width_offset=0.0):
    """Strict left-aligned breathing-room layout:
    1) Hard minimum left/right/top/bottom breathing margins (never expand outward into margins)
    2) Keep strict left alignment (align=1) + native Kinsoku (no leading punctuation, no manual breaks)
    3) Priority: uniform breathing margins > smooth right-edge rag > gentle orphan avoidance
    4) Shift text box horizontally so actual glyph ink block is visually centered inside the frame
    """
    pad_scale = {'loose': 1.15, 'normal': 1.0, 'compact': 0.85}.get(padding or 'normal', 1.0)
    eff_side = min_side_pad * pad_scale
    eff_ratio = min(0.86, max_fill_ratio / pad_scale) if pad_scale > 1.0 else min(0.86, max_fill_ratio * (1.0 / pad_scale if pad_scale < 1.0 else 1.0))
    inner_l = frame_left + eff_side
    inner_r = frame_left + frame_width - eff_side
    max_w = inner_r - inner_l
    avail_top = frame_top + top_reserve
    avail_h = frame_height - top_reserve - bottom_reserve
    frame_cx = frame_left + frame_width / 2.0

    w_off = float(width_offset or 0.0)
    base_w = max(min(max_w, 160.0), min(max_w, frame_width * eff_ratio + w_off))
    base_x = frame_cx - base_w / 2.0

    # Allow small width increases inside max_w to avoid a lone final character.
    if width_deltas is None:
        width_deltas = (0.0, 10.0, 20.0, -8.0, -16.0) if base_w > 450 else (0.0, 8.0, -6.0)

    line_sig = tuple(round(float(line_ratio_fn(sz)), 4) for sz in sz_cands)
    layout_key = (
        normalize(text),
        round(float(frame_left), 2), round(float(frame_width), 2),
        round(float(frame_top), 2), round(float(frame_height), 2),
        round(float(top_reserve), 2), round(float(bottom_reserve), 2),
        round(float(min_side_pad), 2), round(float(max_fill_ratio), 4),
        tuple(sz_cands), tuple(width_deltas), padding or 'normal', line_sig, bool(lock_size), round(w_off, 2),
    )

    def format_body(sz, lr):
        set_text_box(sh, text, font=BODY, size=sz, line_multiple=lr,
                     align=4, indent=sz * 2, anchor=1)

    cached_layout = _LAYOUT_CACHE.get(layout_key)
    if cached_layout is not None:
        new_x, bw, sz, lr, actual_h = cached_layout
        set_geometry(sh, new_x, avail_top, bw, avail_h)
        format_body(sz, lr)
        return new_x, bw, sz, actual_h

    # Measure at the widest setting first. Narrower widths cannot rescue an over-height
    # paragraph. Reuse the formatted text and prune candidates by their minimum score.
    best = None
    fitting = 0
    set_geometry(sh, base_x, avail_top, base_w, avail_h)
    for sz in sz_cands:
        if best and best[0] < 10000.0 and (lock_size or fitting >= 2 or best[0] <= fitting * 18.0):
            break
        lr = line_ratio_fn(sz)
        sh.Width = min(max_w, base_w + max(width_deltas))
        format_body(sz, lr)
        last_formatted = sz
        if ink_height(sh) > avail_h:
            continue
        rank = fitting
        fitting += 1
        for dw in width_deltas:
            floor = rank * 18.0 + abs(dw) * 0.5
            cw = base_w + dw
            if not 0 < cw <= max_w or (best and floor >= best[0]):
                continue
            sh.Width = cw
            actual_h = ink_height(sh)
            if actual_h > avail_h:
                continue
            lines = native_lines(sh)
            score = floor
            if len(lines) >= 2:
                last_text = lines[-1].Text.strip()
                last_han = sum(char.isalnum() for char in last_text)
                score += 10000.0 if last_han <= 1 else 0.0
                score += 60.0 if last_han == 2 else 0.0
            if len(lines) >= 3:
                rights = [line.BoundLeft + line.BoundWidth for line in lines[:-1]]
                last = len(lines[-1].Text.strip())
                score += (max(rights) - min(rights)) * 2.2
                score += 35.0 if last <= 2 else (12.0 if last == 3 else 0.0)
            if best is None or score < best[0]:
                best = (score, cw, sz, lr, actual_h)

    if best is None:
        sz = sz_cands[-1]
        lr = line_ratio_fn(sz)
        sh.Width = base_w
        if sz != last_formatted:
            format_body(sz, lr)
            last_formatted = sz
        best = (0.0, base_w, sz, lr, ink_height(sh))
    _, bw, sz, lr, actual_h = best
    bx = frame_cx - bw / 2.0
    set_geometry(sh, bx, avail_top, bw, avail_h)
    if sz != last_formatted:
        format_body(sz, lr)
    ink_l, _, ink_r, _ = ink_box(sh)
    # Visual center shift: center actual glyph ink block [ink_l, ink_r] inside the frame
    ink_cx = (ink_l + ink_r) / 2.0
    shift_x = frame_cx - ink_cx
    new_x = max(inner_l, min(inner_r - bw, bx + shift_x))
    sh.Left = new_x
    _LAYOUT_CACHE[layout_key] = (new_x, bw, sz, lr, actual_h)
    return new_x, bw, sz, actual_h


def selector_obj(spec):
    if isinstance(spec, str):
        return {'text': spec}
    return spec


def apply_red(sh, reds):
    if not reds:
        return
    full = words(sh)
    char = characters(sh)
    for item in reds or []:
        start, count = locate(full, selector_obj(item), '标红')
        char(*char_span(full, start, count)).Font.Color.RGB = RED


def locate_span(full, item):
    """Locate either a direct text match or a start..end span across paragraphs."""
    if isinstance(item, dict) and 'start' in item and 'end' in item:
        s_idx, _ = locate(full, {'text': item['start'], **({'occurrence': item['start_occ']} if 'start_occ' in item else {})}, '起句')
        tail_idx = full.find(item['end'], s_idx)
        require(tail_idx >= 0, f'找不到止句 {item["end"]!r}')
        return s_idx, tail_idx + len(item['end']) - s_idx
    if isinstance(item, str):
        return locate(full, {'text': item}, '高亮/框选')
    sel = {'text': item['text']}
    if 'occurrence' in item:
        sel['occurrence'] = item['occurrence']
    return locate(full, sel, '高亮/框选')


def split_non_ellipsis_spans(full, start, count):
    """Split a character span around ellipses (…… / … / ...) so highlights never paint over ellipses."""
    segment = full[start:start + count]
    spans = []
    cur = 0
    for m in re.finditer(r'…+|\.{3,}', segment):
        if m.start() > cur:
            sub = segment[cur:m.start()]
            ls = len(sub) - len(sub.lstrip('\r\n '))
            rs = len(sub) - len(sub.rstrip('\r\n '))
            if m.start() - rs > cur + ls:
                spans.append((start + cur + ls, (m.start() - rs) - (cur + ls)))
        cur = m.end()
    if cur < len(segment):
        sub = segment[cur:]
        ls = len(sub) - len(sub.lstrip('\r\n '))
        rs = len(sub) - len(sub.rstrip('\r\n '))
        if len(segment) - rs > cur + ls:
            spans.append((start + cur + ls, (len(segment) - rs) - (cur + ls)))
    return spans or [(start, count)]


def _frame_rects_for_span(all_lines, sel_lines, font_size):
    """Build tight dashed-frame rectangle(s) hugging ONLY the selected text head-to-tail.

    - Single line (full or partial): 1 tight rectangle around [lx, lr].
    - Multi-line starting mid-line (unrelated prefix on first line) or ending mid-line
      (unrelated suffix on last line): split partial first/last line into tight small box(es)
      kissing the main big box cleanly at the inter-line seam, never enclosing unrelated text.
    """
    pad_x = 4.0
    pad_y = 2.5
    if not sel_lines:
        return []

    def _match_full(sl):
        cy = (sl[1] + sl[3]) / 2.0
        return min(all_lines, key=lambda fl: abs((fl[1] + fl[3]) / 2.0 - cy))

    if len(sel_lines) == 1:
        x, y, r, b = sel_lines[0]
        return [(x - pad_x, y - pad_y, r - x + 2.0 * pad_x, b - y + 2.0 * pad_y)]

    first_sl, last_sl = sel_lines[0], sel_lines[-1]
    first_fl = _match_full(first_sl)
    last_fl = _match_full(last_sl)
    # Paragraph 2-char indent has first_sl[0] == first_fl[0], so has_prefix is False for paragraph starts.
    has_prefix = (first_sl[0] - first_fl[0]) > font_size * 0.55
    # Short paragraph-end line has last_sl[2] == last_fl[2], so has_suffix is False when nothing follows on that line.
    has_suffix = (last_fl[2] - last_sl[2]) > font_size * 0.55

    top_part = first_sl if has_prefix else None
    bot_part = last_sl if has_suffix else None
    mid = sel_lines[(1 if top_part else 0) : (len(sel_lines) - 1 if bot_part else len(sel_lines))]

    rects = []
    if top_part and not mid and bot_part:
        seam = (top_part[3] + bot_part[1]) / 2.0
        t_top = top_part[1] - pad_y
        rects.append((top_part[0] - pad_x, t_top, top_part[2] - top_part[0] + 2.0 * pad_x, max(top_part[3] - t_top + 1.0, seam - t_top)))
        b_bot = bot_part[3] + pad_y
        b_top = min(bot_part[1] - 1.0, seam)
        rects.append((bot_part[0] - pad_x, b_top, bot_part[2] - bot_part[0] + 2.0 * pad_x, b_bot - b_top))
        return rects

    seam_top = ((top_part[3] + mid[0][1]) / 2.0) if (top_part and mid) else None
    seam_bot = ((mid[-1][3] + bot_part[1]) / 2.0) if (mid and bot_part) else None

    if top_part:
        t_top = top_part[1] - pad_y
        t_bot = max(top_part[3] + 1.0, seam_top)
        rects.append((top_part[0] - pad_x, t_top, top_part[2] - top_part[0] + 2.0 * pad_x, t_bot - t_top))

    if mid:
        ml = min(l[0] for l in mid)
        mr = max(l[2] for l in mid)
        m_top = min(mid[0][1] - 1.0, seam_top) if seam_top is not None else (mid[0][1] - pad_y)
        m_bot = max(mid[-1][3] + 1.0, seam_bot) if seam_bot is not None else (mid[-1][3] + pad_y)
        rects.append((ml - pad_x, m_top, mr - ml + 2.0 * pad_x, m_bot - m_top))

    if bot_part:
        b_top = min(bot_part[1] - 1.0, seam_bot)
        b_bot = bot_part[3] + pad_y
        rects.append((bot_part[0] - pad_x, b_top, bot_part[2] - bot_part[0] + 2.0 * pad_x, b_bot - b_top))

    return rects


DEFAULT_BRUSH_HEIGHT_RATIO = 1.25

# Three genre-oriented layout starting points (explicit layout_overrides always override per key)
STYLE_PRESETS = {
    'lyric_airy': {
        'fulltext': {'line_spacing_delta': 0.10, 'body_width_delta': -24.0},
        'study_wide': {'line_spacing_delta': 0.08},
        'study_split': {'line_spacing_delta': 0.06},
        'appreciation': {'line_spacing_delta': 0.08},
        'summary': {'line_spacing_delta': 0.05},
    },
    'prose_balanced': {},
    'long_compact': {
        'fulltext': {'line_spacing_delta': -0.06, 'body_width_delta': 32.0},
        'study_wide': {'line_spacing_delta': -0.05},
        'study_split': {'line_spacing_delta': -0.05},
        'appreciation': {'line_spacing_delta': -0.05},
        'summary': {'line_spacing_delta': -0.04},
    },
}

LAYOUT_OVERRIDE_FAMILIES = (
    'global', 'fulltext', 'reading', 'study_split', 'study_wide', 'appreciation', 'summary',
)
LAYOUT_OVERRIDE_BOUNDS = {
    'brush_height_ratio': (1.05, 1.35),
    'font_size_delta': (-4.0, 4.0),
    'line_spacing_delta': (-0.15, 0.25),
    'body_y_offset': (-24.0, 24.0),
    'body_width_delta': (-48.0, 48.0),
    'cite_bottom_pad': (18.0, 56.0),
}


def validate_layout_overrides(raw):
    """Validate optional aesthetic overrides JSON (never mutates text or slide paging)."""
    if not raw:
        return {}
    if not isinstance(raw, dict):
        raise ValueError('layout_overrides 必须为 JSON 对象')
    cleaned = {}
    for family, cfg in raw.items():
        if family not in LAYOUT_OVERRIDE_FAMILIES:
            raise ValueError(f'layout_overrides 不支持的版式族：{family}')
        if not isinstance(cfg, dict):
            raise ValueError(f'layout_overrides.{family} 必须为对象')
        fam_clean = {}
        for key, val in cfg.items():
            if key not in LAYOUT_OVERRIDE_BOUNDS:
                raise ValueError(f'layout_overrides.{family} 不支持的参数：{key}')
            if isinstance(val, bool) or not isinstance(val, (int, float)):
                raise ValueError(f'layout_overrides.{family}.{key} 必须为数字')
            lo, hi = LAYOUT_OVERRIDE_BOUNDS[key]
            fval = float(val)
            if not (lo <= fval <= hi):
                raise ValueError(f'layout_overrides.{family}.{key}={fval} 超出安全范围 [{lo}, {hi}]')
            fam_clean[key] = fval
        if fam_clean:
            cleaned[family] = fam_clean
    return cleaned


def resolve_layout_overrides(raw=None, style_preset=None):
    """Merge an optional genre preset with explicit layout_overrides (explicit values win)."""
    if style_preset is not None and style_preset not in STYLE_PRESETS:
        raise ValueError(f'不支持的体裁预设 style_preset：{style_preset}（可选：{" / ".join(STYLE_PRESETS)}）')
    merged = {fam: dict(cfg) for fam, cfg in STYLE_PRESETS.get(style_preset or 'prose_balanced', {}).items()}
    explicit = validate_layout_overrides(raw)
    for fam, cfg in explicit.items():
        merged.setdefault(fam, {}).update(cfg)
    return validate_layout_overrides(merged)


def _find_shape_by_name(slide, *names):
    for nm in names:
        try:
            return slide.Shapes.Item(nm)
        except Exception:
            continue
    return None


def _shape_line_spacing_info(sh):
    try:
        tr2 = sh.TextFrame2.TextRange
        sz = round(float(tr2.Font.Size), 1)
        pf = tr2.ParagraphFormat
        lr_within = int(pf.LineRuleWithin)
        sw = round(float(pf.SpaceWithin or 0.0), 2)
        if lr_within == 0 and sw > 0:
            return sz, round(sw / max(1.0, sz), 2), sw
        return sz, sw if sw > 0 else None, None
    except Exception:
        return None, None, None


def collect_sample_metrics(deck, sample_pairs, *, style_preset='prose_balanced', effective_overrides=None):
    """Collect real-ink spatial density & breathing-room metrics for --sample-pages review."""
    pages = []
    for sample_idx, (source_page, spec) in enumerate(sample_pairs, 1):
        sld = deck.Slides.Item(sample_idx)
        stype = spec.get('type', 'unknown')
        body_sh = _find_shape_by_name(sld, '全文｜原文', '研读｜原文', '品读｜原文')
        cite_sh = _find_shape_by_name(sld, '全文｜出处', '研读｜出处', '品读｜出处')
        frame_sh = _find_shape_by_name(sld, '研读｜左板', '研读｜宽板', '品读｜原文框')
        reuses_fulltext = bool(stype in ('reading', 'appreciation') and _find_shape_by_name(sld, '全文｜原文') is not None)
        override_family = 'fulltext' if reuses_fulltext else (stype if stype in LAYOUT_OVERRIDE_FAMILIES else None)

        entry = {
            'sample_page': sample_idx,
            'source_page': source_page,
            'type': stype,
            'override_family': override_family,
            'status': '舒展',
            'hints': [],
        }
        if reuses_fulltext:
            entry['reuses_fulltext'] = True

        if stype == 'summary':
            u_boxes = [sh for sh in sld.Shapes if (sh.Name or '').startswith('总结｜文言知识')]
            l_sh = _find_shape_by_name(sld, '总结｜品读收获')
            h_line = _find_shape_by_name(sld, '总结｜横虚线')
            usz, _, _ = _shape_line_spacing_info(u_boxes[0]) if u_boxes else (None, None, None)
            lsz, _, _ = _shape_line_spacing_info(l_sh) if l_sh else (None, None, None)
            u_ink_h = max((ink_height(b) for b in u_boxes), default=0.0)
            l_ink_h = ink_height(l_sh) if l_sh else 0.0
            wrap_extra = 0
            for b in u_boxes:
                try:
                    n_paras = len([x for x in words(b).splitlines() if x.strip()])
                    n_lns = len(native_lines(b))
                    wrap_extra += max(0, n_lns - n_paras)
                except Exception:
                    pass
            div_y = round(float(h_line.Top), 1) if h_line is not None else None
            board_h = 470.6 - 99.1
            fill = round((u_ink_h + l_ink_h) / board_h, 3)
            entry.update({
                'summary_columns': len(u_boxes),
                'upper_font_size_pt': usz,
                'lower_font_size_pt': lsz,
                'upper_wrapped_lines': wrap_extra,
                'divider_y_pt': div_y,
                'vertical_fill_ratio': fill,
            })
            if fill < 0.35:
                entry['status'] = '偏空'
                entry['hints'].append('总结页留白较多，可按需调大 summary.line_spacing_delta 或 summary.font_size_delta')
            elif fill > 0.82 or wrap_extra >= 2:
                entry['status'] = '偏紧'
                entry['hints'].append(f'总结页较满（折行 {wrap_extra} 处），可微调 summary.font_size_delta 或 summary.line_spacing_delta')
            pages.append(entry)
            continue

        if body_sh is None:
            entry['note'] = '无正文框（组件/收束板页，重点查看实图居中与留白）'
            pages.append(entry)
            continue

        txt = words(body_sh).strip()
        sz, lr_mult, lr_pt = _shape_line_spacing_info(body_sh)
        bl, bt, br, bb = ink_box(body_sh)
        body_w = round(br - bl, 1)
        body_h = round(bb - bt, 1)
        lns = native_lines(body_sh)
        ln_texts = [ln.Text.rstrip('\r\n') for ln in lns if ln.Text.strip()]
        ln_widths = [float(ln.BoundWidth) for ln in lns if ln.Text.strip()]
        n_lines = len(ln_texts)
        max_lw = max(ln_widths) if ln_widths else 1.0
        last_ratio = round(ln_widths[-1] / max(1.0, max_lw), 3) if n_lines >= 2 else 1.0
        chars_cnt = len(re.sub(r'\s+', '', txt))
        entry.update({
            'chars': chars_cnt,
            'font_size_pt': sz,
            'line_spacing_multiple': lr_mult,
            'line_count': n_lines,
            'avg_chars_per_line': round(chars_cnt / max(1, n_lines), 1),
            'body_width_pt': body_w,
            'body_height_pt': body_h,
            'last_line_text': ln_texts[-1] if ln_texts else '',
            'last_line_fill_ratio': last_ratio,
        })
        if lr_pt is not None:
            entry['line_spacing_pt'] = lr_pt

        cite_ink = ink_box(cite_sh) if cite_sh is not None else None
        if cite_ink is not None:
            entry['body_to_cite_gap_pt'] = round(cite_ink[1] - bb, 1)

        if stype == 'fulltext' or reuses_fulltext:
            usable_top, usable_bot = 76.0, 482.0
            group_top = bt
            for nm in ('全文｜篇名', '全文｜作者'):
                msh = _find_shape_by_name(sld, nm)
                if msh is not None:
                    try:
                        group_top = min(group_top, ink_box(msh)[1])
                    except Exception:
                        pass
            group_bot = max(bb, cite_ink[3]) if cite_ink is not None else bb
            fill = round((group_bot - group_top) / (usable_bot - usable_top), 3)
            entry['vertical_fill_ratio'] = fill
            if cite_ink is not None:
                entry['cite_bottom_gap_pt'] = round(usable_bot - cite_ink[3], 1)
            lo_fill, hi_fill = 0.56, 0.88
        elif frame_sh is not None:
            fl, ft, fw, fh = geometry(frame_sh)
            inner_h = max(1.0, fh - 32.0)
            content_bot = max(bb, cite_ink[3]) if cite_ink is not None else bb
            fill = round((content_bot - bt) / inner_h, 3)
            entry['frame_height_pt'] = round(fh, 1)
            entry['vertical_fill_ratio'] = fill
            if cite_ink is not None:
                entry['cite_bottom_gap_pt'] = round((ft + fh - 16.0) - cite_ink[3], 1)
            lo_fill, hi_fill = 0.42, 0.84
        else:
            fill = round(body_h / 360.0, 3)
            entry['vertical_fill_ratio'] = fill
            lo_fill, hi_fill = 0.40, 0.84

        if stype == 'study_split':
            def_sh = _find_shape_by_name(sld, '研读｜释义')
            if def_sh is not None:
                dsz, _, _ = _shape_line_spacing_info(def_sh)
                entry['right_def_font_size_pt'] = dsz
                entry['right_def_fill_ratio'] = round(ink_height(def_sh) / 190.0, 3)

        fam_label = override_family or stype
        if fill < lo_fill:
            entry['status'] = '偏空'
            entry['hints'].append(f'纵向填充率 {fill:.0%} 偏低，可试调大 {fam_label}.line_spacing_delta 或 {fam_label}.font_size_delta')
        elif fill > hi_fill:
            entry['status'] = '偏紧'
            entry['hints'].append(f'纵向填充率 {fill:.0%} 偏满，可试调小 {fam_label}.line_spacing_delta 或调宽 {fam_label}.body_width_delta')

        b2c = entry.get('body_to_cite_gap_pt')
        if b2c is not None:
            if b2c > 68.0:
                entry['hints'].append(f'正文距出处 {b2c:.0f}pt 偏远，可调大 {fam_label}.line_spacing_delta 或调正 {fam_label}.body_y_offset')
            elif b2c < 16.0:
                entry['hints'].append(f'正文距出处 {b2c:.0f}pt 偏近，可调小 {fam_label}.line_spacing_delta 或调负 {fam_label}.body_y_offset')

        if n_lines >= 3 and sum(1 for ch in ln_texts[-1] if '\u4e00' <= ch <= '\u9fff') <= 1:
            entry['hints'].append(f'末行「{ln_texts[-1]}」仅剩单字孤行，可微调 {fam_label}.body_width_delta 收回')

        pages.append(entry)

    return {
        'style_preset': style_preset or 'prose_balanced',
        'effective_overrides': effective_overrides or {},
        'pages': pages,
    }


def format_sample_metrics_summary(metrics):
    """Format a compact multi-line Chinese report of sample-page density metrics for console output."""
    lines = [f'[样页疏密体检] 体裁预设：{metrics.get("style_preset", "prose_balanced")}（共 {len(metrics.get("pages", []))} 页）']
    for item in metrics.get('pages', []):
        prefix = f'  S{item["sample_page"]:02d}←P{item["source_page"]:02d} [{item["type"]}]'
        if item['type'] == 'summary':
            lines.append(
                f'{prefix} {item.get("summary_columns", 1)}列 '
                f'上{item.get("upper_font_size_pt")}pt/下{item.get("lower_font_size_pt")}pt '
                f'折行{item.get("upper_wrapped_lines", 0)} 填充{item.get("vertical_fill_ratio", 0):.0%} ｜{item["status"]}'
            )
        elif 'font_size_pt' not in item:
            lines.append(f'{prefix} {item.get("note", "无正文框")}')
        else:
            lr_s = f'{item["line_spacing_multiple"]}x' if item.get('line_spacing_multiple') else f'{item.get("line_spacing_pt")}pt'
            gap_s = f' 距出处{item["body_to_cite_gap_pt"]:.0f}pt' if item.get('body_to_cite_gap_pt') is not None else ''
            rdef_s = f' 右栏{item["right_def_fill_ratio"]:.0%}' if item.get('right_def_fill_ratio') is not None else ''
            lines.append(
                f'{prefix} {item["font_size_pt"]}pt/{lr_s} {item["line_count"]}行 '
                f'末行{item["last_line_fill_ratio"]:.0%} 填充{item["vertical_fill_ratio"]:.0%}{gap_s}{rdef_s} ｜{item["status"]}'
            )
        for h in item.get('hints', []):
            lines.append(f'    ↳ {h}')
    return '\n'.join(lines)


def select_sample_slides(slides):
    """Select 1 representative slide per layout family for rapid visual polish (~5-7 slides)."""
    chosen = []
    seen_idx = set()

    def _pick(predicate):
        for idx, spec in enumerate(slides, 1):
            if idx not in seen_idx and predicate(spec):
                chosen.append((idx, spec))
                seen_idx.add(idx)
                return True
        return False

    # Always include fulltext first so reading / reuse_fulltext / title-keeping board slides have fulltext_slide available
    _pick(lambda s: s.get('type') == 'fulltext')
    if not _pick(lambda s: s.get('type') == 'reading' and not s.get('reading_intro') and (s.get('focus') or s.get('marks') or s.get('highlight'))):
        _pick(lambda s: s.get('type') == 'reading')
    if not _pick(lambda s: s.get('type') == 'study_wide' and (s.get('marks') or s.get('highlight'))):
        _pick(lambda s: s.get('type') == 'study_wide')
    # Pick the densest study_split slide (most definitions, preferring category capsule) to stress-test right board
    split_cands = [
        (
            len(s.get('definitions') or []),
            1 if (s.get('category') or any(isinstance(d, dict) and d.get('category') for d in (s.get('definitions') or []))) else 0,
            1 if (s.get('marks') or s.get('highlight')) else 0,
            -idx,
            idx,
            s,
        )
        for idx, s in enumerate(slides, 1)
        if idx not in seen_idx and s.get('type') == 'study_split'
    ]
    if split_cands:
        _, _, _, _, best_idx, best_spec = max(split_cands)
        chosen.append((best_idx, best_spec))
        seen_idx.add(best_idx)
    # Cover both bottom-board appreciation and framed/marked appreciation if present
    _pick(lambda s: s.get('type') == 'appreciation' and (s.get('board') or s.get('focus_note')))
    _pick(lambda s: s.get('type') == 'appreciation' and (s.get('require_green_frame') or s.get('marks')))
    # Include the last standalone board/table closing slide if present (often the fullest state)
    for idx in range(len(slides), 0, -1):
        if idx not in seen_idx and slides[idx - 1].get('type') in ('board', 'table'):
            chosen.append((idx, slides[idx - 1]))
            seen_idx.add(idx)
            break
    _pick(lambda s: s.get('type') == 'summary')
    return chosen


def brush_rect(line, font_size, fixed_offset=False, height_ratio=DEFAULT_BRUSH_HEIGHT_RATIO,
               left_pad=None, right_pad=None):
    x, top, right, bottom = line
    height = font_size * float(height_ratio)
    padding = font_size * 0.10
    left_pad = padding if left_pad is None else float(left_pad)
    right_pad = padding if right_pad is None else float(right_pad)
    width = right - x + left_pad + right_pad
    center_fraction = 0.5
    if fixed_offset:
        upper, lower, offset, alpha = 438 / 628, 206 / 628, min(width / 2, 42333 / 12700), 0.25
        first_area = (width - offset) * upper
        second_area = (width - offset) * (1 - lower)
        overlap_area = max(0, width - 2 * offset) * (upper - lower)
        mass = alpha * (first_area + second_area) - alpha ** 2 * overlap_area
        moment = alpha * (first_area * upper / 2 + second_area * (1 + lower) / 2) - alpha ** 2 * overlap_area * (upper + lower) / 2
        center_fraction = moment / mass
    return x - left_pad, (top + bottom) / 2 - height * center_fraction, width, height


def brush_gap_is_joinable(text):
    """Bridge intervening punctuation or spaces, preserving words and ellipses."""
    punctuation = '，。；：！？、,;:!?“”‘’「」『』（）()《》〈〉—'
    return all(c in punctuation or (c.isspace() and c not in '\r\n\v') for c in text)


def join_brush_segments(segments, full):
    """Join actual paint on the same line, including the native brush's two paths."""
    ordered = sorted(segments, key=lambda item: (item['line'][1], item['line'][0]))
    for left, right in zip(ordered, ordered[1:]):
        if (abs(left['line'][1] - right['line'][1]) >= 2.0 or
                left['end'] > right['start'] or
                not brush_gap_is_joinable(full[left['end']:right['start']])):
            continue
        seam = (left['line'][2] + right['line'][0]) / 2
        lx, ly, lw, lh = left['rect']
        rx, _, rw, _ = right['rect']
        left['rect'] = (lx, ly, seam + BRUSH_SEAM_OVERLAP - lx, lh)
        right_x = seam - BRUSH_SEAM_OVERLAP
        right['rect'] = (right_x, ly, rx + rw - right_x, lh)


def merge_brush_spans(marks_spec, spans, full=None, default_color='orange'):
    """Merge continuous same-color text, including punctuation between selections."""
    merged = []
    brush_groups = {}
    brush_order = []
    for item, (start, count) in zip(marks_spec, spans):
        if count <= 0:
            continue
        if isinstance(item, str):
            mode, color = 'brush', default_color
        else:
            mode = item.get('mode', 'brush')
            color = item.get('color') or default_color
        if mode == 'frame':
            merged.append((mode, color, start, count))
            continue
        color = BRUSH_COLOR[BRUSH_ID.get(color, 40)]
        if color not in brush_groups:
            brush_groups[color] = []
            brush_order.append(color)
        brush_groups[color].append((start, start + count))
    for color in brush_order:
        intervals = sorted(brush_groups[color])
        cur_start, cur_end = intervals[0]
        for next_start, next_end in intervals[1:]:
            can_join = next_start <= cur_end
            if not can_join and full is not None and brush_gap_is_joinable(full[cur_end:next_start]):
                can_join = not any(
                    a < next_start and b > cur_end
                    for other_color, other_intervals in brush_groups.items() if other_color != color
                    for a, b in other_intervals
                )
            if can_join:
                cur_end = max(cur_end, next_end)
            else:
                merged.append(('brush', color, cur_start, cur_end - cur_start))
                cur_start, cur_end = next_start, next_end
        merged.append(('brush', color, cur_start, cur_end - cur_start))
    return merged


def apply_marks(slide, material, text_sh, marks_spec, prefix='研读｜刷条｜', frame_proto=None,
                height_ratio=DEFAULT_BRUSH_HEIGHT_RATIO, default_color='orange'):
    """Add native brush highlights or master's native orange dashed frames behind text_sh."""
    if not marks_spec:
        return []
    full = words(text_sh)
    spans = [locate_span(full, item) for item in marks_spec]
    has_frame = any(isinstance(item, dict) and item.get('mode') == 'frame' for item in marks_spec)
    merged_spans = merge_brush_spans(marks_spec, spans, full=full, default_color=default_color)
    indices = {i for _, _, start, count in merged_spans for i in range(start, start + count)}
    boxes = char_boxes(text_sh, indices, full=full, line_edges=has_frame)
    all_lines = group_lines(boxes) if has_frame else []
    key, _, _, font_size, _ = _layout_metrics(text_sh, full)
    phys_spans = _native_line_spans(text_sh, full, key) if not has_frame else []
    all_rects = []
    draw_items = []
    for mode, color, start, count in merged_spans:
        sub_spans = [(start, count)] if mode == 'frame' else split_non_ellipsis_spans(full, start, count)
        for s_start, s_count in sub_spans:
            lines = group_lines(boxes[s_start:s_start + s_count])
            if not lines:
                continue
            if mode == 'frame':
                rects = _frame_rects_for_span(all_lines, lines, font_size)
                draw_items.extend({'mode': 'frame', 'rect': rect} for rect in rects)
            else:
                brush_id = BRUSH_ID.get(color, 40)
                for line in lines:
                    line_indices = [i for i in range(s_start, s_start + s_count)
                                    if boxes[i] is not None and abs(boxes[i][1] - line[1]) < 2.0]
                    mid_i = line_indices[0]
                    phys_idx = next((pi for pi, (pa, pb) in enumerate(phys_spans) if pa <= mid_i < pb), None)
                    draw_items.append({
                        'mode': 'brush', 'brush_id': brush_id, 'line': line, 'phys_idx': phys_idx,
                        'start': line_indices[0], 'end': line_indices[-1] + 1,
                        'rect': brush_rect(line, font_size, fixed_offset=True, height_ratio=height_ratio),
                    })
    # Lock all brush segments sharing the same physical native line to one exact vertical baseline
    by_phys = {}
    for item in draw_items:
        if item['mode'] == 'brush' and item.get('phys_idx') is not None:
            by_phys.setdefault(item['phys_idx'], []).append(item)
    for items_on_line in by_phys.values():
        if len(items_on_line) >= 2:
            canon_top = sum(it['line'][1] for it in items_on_line) / len(items_on_line)
            canon_bot = sum(it['line'][3] for it in items_on_line) / len(items_on_line)
            for it in items_on_line:
                lx0, _, lx1, _ = it['line']
                it['line'] = (lx0, canon_top, lx1, canon_bot)
                it['rect'] = brush_rect(it['line'], font_size, fixed_offset=True, height_ratio=height_ratio)
    join_brush_segments([item for item in draw_items if item['mode'] == 'brush'], full)
    for idx, item in enumerate(draw_items, 1):
        rect = item['rect']
        if item['mode'] == 'frame':
            if frame_proto is not None:
                obj = frame_proto.Duplicate().Item(1)
            else:
                # Fallback to item37 for the native dashed frame.
                obj = clone_preinjected(slide, 'M', 6, 16, fallback_deck=material, fallback_paste=paste)
        else:
            obj = clone_preinjected(slide, 'M', 2, item['brush_id'], fallback_deck=material, fallback_paste=paste)
        set_geometry(obj, *rect)
        obj.Name = f'{prefix}{idx}'
        send_behind(slide, obj, text_sh)
        all_rects.append(rect)
    return all_rects


def apply_inline_notes(slide, text_sh, notes_spec):
    """Place compact light-yellow inline gloss tags right above/below target words."""
    if not notes_spec:
        return
    full = words(text_sh)
    boxes = char_boxes(text_sh)
    for idx, item in enumerate(notes_spec, 1):
        anchor = item['anchor']
        note_text = item['text']
        pos = item.get('pos', 'above')
        sel = {'text': anchor}
        if 'occurrence' in item:
            sel['occurrence'] = item['occurrence']
        start, count = locate(full, sel, '行间便签锚点')
        lines = group_lines(boxes[start:start + count])
        ax, ay, ar, ab = lines[0]
        # Clean rounded rectangle tag (msoShapeRoundedRectangle = 5)
        w = max(56.0, min(240.0, len(note_text) * 14.0 + 14.0))
        h = 20.0
        x = max(78.0, min(882.0 - w, (ax + ar - w) / 2))
        y = (ay - h - 1.5) if pos == 'above' else (ab + 1.5)
        if y < 74.0:
            y = ab + 1.5
        elif y + h > 474.0:
            y = ay - h - 1.5
        tag = slide.Shapes.AddShape(5, x, y, w, h)
        tag.Name = f'品读｜行间便签｜{idx}'
        tag.Fill.Visible = -1
        tag.Fill.ForeColor.RGB = 0xD6F6FF  # BGR for #FFF6D6 warm light yellow
        tag.Line.Visible = -1
        tag.Line.ForeColor.RGB = 0x4CB8E6  # BGR for #E6B84C soft gold border
        tag.Line.Weight = 0.85
        set_text_box(tag, note_text, font=DEFINITION_FACE, size=13, line=15, align=2, color=DARK, anchor=3)
        tag.TextFrame2.MarginLeft = tag.TextFrame2.MarginRight = 5
        tag.TextFrame2.MarginTop = tag.TextFrame2.MarginBottom = 1


def place_inline_capsule(slide, cap_shape, defs_sh, line_index, *, group_bottom_y=None):
    """Scale native category capsule compactly and place it inline at the right end of the target definition line."""
    # Find the character index of the last non-whitespace char of paragraph `line_index` (0-based)
    full = words(defs_sh)
    paras = full.split('\r')
    if not (0 <= line_index < len(paras)) or not paras[line_index].strip():
        return
    offset = sum(len(p) + 1 for p in paras[:line_index])
    last_i = offset + len(paras[line_index].rstrip()) - 1
    g = characters(defs_sh)(*char_span(full, last_i, 1))
    end_x = g.BoundLeft + g.BoundWidth
    mid_y = g.BoundTop + g.BoundHeight / 2
    # Slightly smaller than header "词义解释" (146.7 x 32.6, 20pt) so hierarchy is clear yet balanced
    cat_len = max((len(words(leaf).strip()) for leaf in walk_text_shapes(cap_shape) if words(leaf).strip()), default=4)
    cw, ch = max(84.0, cat_len * 18.0 + 14.0), 28.5
    if end_x + 8.0 + cw <= 846.0:
        cx, cy = end_x + 8.0, mid_y - ch / 2
    else:
        # Never collide with subsequent definition lines (e.g. 古今异义's second line "(今)…"):
        # place cleanly below the board group's final text bottom, clamped inside 研读｜词义板
        base_bot = max(float(group_bottom_y or 0.0), ink_box(defs_sh)[3])
        cx = defs_sh.Left
        cy = min(430.0 - ch, base_bot + 10.0)
    set_geometry(cap_shape, cx, cy, cw, ch)
    for leaf in walk_text_shapes(cap_shape):
        if words(leaf).strip():
            leaf.TextFrame2.AutoSize = 0
            leaf.TextFrame2.WordWrap = 0
            leaf.TextFrame2.VerticalAnchor = 3
            leaf.TextFrame2.MarginLeft = leaf.TextFrame2.MarginRight = 4
            leaf.TextFrame2.MarginTop = leaf.TextFrame2.MarginBottom = 0
            leaf.TextFrame2.TextRange.Font.Size = 16.5
            leaf.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
            leaf.TextFrame2.TextRange.ParagraphFormat.FirstLineIndent = 0
            leaf.TextFrame2.TextRange.ParagraphFormat.LeftIndent = 0


def overlap(a, b, margin=1):
    return min(a[2], b[2]) + margin > max(a[0], b[0]) and min(a[3], b[3]) + margin > max(a[1], b[1])


def place_theme_tag(slide, material, spec, *, default_style='l1_orange', locked_max_len=None, locked_pos=None):
    """Paste one or more native hierarchy tags (item12..item25 on material P9) or the fixed top-right
    sun-dashed viewpoint card (`style: "viewpoint_dashed"`), preserving tier proportions and section-wide locks.
    """
    if not spec:
        return
    if isinstance(spec, list):
        for idx, item in enumerate(spec):
            if isinstance(item, str):
                item = {'text': item}
            if not item.get('pos') and len(spec) > 1:
                span_w = 200.0
                start_x = (960.0 - len(spec) * span_w) / 2 + idx * span_w + 10.0
                item = {**item, 'pos': [start_x, 76.0]}
            place_theme_tag(slide, material, item, default_style=default_style)
        return
    if isinstance(spec, str):
        text, style, pos = spec, default_style, None
    else:
        text = spec['text']
        style = spec.get('style') or default_style
        pos = spec.get('pos')

    if style in ('viewpoint_dashed', 'card_dashed'):
        eff_len = max(len(text), int(locked_max_len or 0))
        if isinstance(pos, (list, tuple)) and len(pos) == 4:
            tx, ty, tw, th = [float(v) for v in pos]
        elif isinstance(pos, (list, tuple)) and len(pos) == 2:
            tx, ty, tw, th = float(pos[0]), float(pos[1]), 302.0, 68.0
        elif locked_pos is not None:
            tx, ty, tw, th = locked_pos
        else:
            title_right = 556.0
            title_top = 86.0
            for meta_nm in ('全文｜篇名', '品读｜篇名', '全文｜作者'):
                try:
                    mir = ink_box(slide.Shapes.Item(meta_nm))
                    title_right = max(title_right, mir[2])
                    if meta_nm in ('全文｜篇名', '品读｜篇名'):
                        title_top = mir[1]
                except Exception:
                    pass
            tx = max(584.0, title_right + 24.0)
            tw = max(140.0, min(302.0, 888.0 - tx))
            ty = max(69.0, title_top - 4.0)
            th = 68.0
            try:
                body_sh = slide.Shapes.Item('全文｜原文')
                b_top = ink_box(body_sh)[1]
                if ty + th > b_top - 8.0:
                    th = max(48.0, b_top - ty - 10.0)
            except Exception:
                pass
        font_sz = 20 if eff_len <= 12 else (18 if eff_len <= 18 else 16)
        card = slide.Shapes.AddShape(5, tx, ty, tw, th)
        card.Name = f'主题标签｜观点卡｜{text[:8]}'
        card.Fill.Visible = -1
        card.Fill.ForeColor.RGB = 0xF2FDFF  # BGR for #FFFDF2
        card.Line.Visible = -1
        card.Line.ForeColor.RGB = 0x48A8E8  # BGR for #E8A848
        card.Line.Weight = 1.5
        try:
            card.Line.DashStyle = 4
        except Exception:
            pass
        set_text_box(card, text, font=DEFINITION_FACE, size=font_sz, line=round(font_sz * 1.32, 1),
                     align=2, indent=0, color=DARK, anchor=3)
        card.TextFrame2.WordWrap = -1
        card.TextFrame2.MarginLeft = card.TextFrame2.MarginRight = 14
        card.TextFrame2.MarginTop = card.TextFrame2.MarginBottom = 6
        sun = slide.Shapes.AddShape(9, tx - 8.0, ty - 8.0, 22.0, 22.0)
        sun.Name = '主题标签｜观点图标'
        sun.Fill.Visible = -1
        sun.Fill.ForeColor.RGB = 0x4DB8FF  # BGR for #FFB84D
        sun.Line.Visible = -1
        sun.Line.ForeColor.RGB = 0x8AD9FF  # BGR for #FFD98A
        sun.Line.Weight = 1.5
        return

    ids = HIERARCHY_TAG.get(style, [8])
    is_l3 = style in ('l3_orange', 'l3_green', 'l3_blue', 'item23', 'item24', 'item25')
    is_l2 = style in ('l2_orange', 'l2_green', 'l2_blue', 'item20', 'item21', 'item22')
    pasted = [clone_preinjected(slide, 'M', 9, sid, fallback_deck=material, fallback_paste=paste) for sid in ids]
    min_l = min(sh.Left for sh in pasted)
    min_t = min(sh.Top for sh in pasted)
    max_r = max(sh.Left + sh.Width for sh in pasted)
    max_b = max(sh.Top + sh.Height for sh in pasted)
    orig_w, orig_h = max(1.0, max_r - min_l), max(1.0, max_b - min_t)
    eff_len = max(len(text), int(locked_max_len or 0))
    font_sz = 20 if (is_l2 or is_l3) else 22
    target_w = max(132.0 if (is_l2 or is_l3) else 176.0, eff_len * (font_sz + 3.0) + (46.0 if (is_l2 or is_l3) else 64.0))
    target_h = orig_h if is_l3 else (34.0 if is_l2 else 42.0)
    if isinstance(pos, (list, tuple)) and len(pos) == 2:
        tx, ty = float(pos[0]), float(pos[1])
    elif locked_pos is not None:
        tx, ty = locked_pos[0], locked_pos[1]
        if len(locked_pos) == 4:
            target_w, target_h = locked_pos[2], locked_pos[3]
    else:
        # If slide keeps a centered lesson title (e.g. fulltext-reused appreciation), place tag in the top-right blank zone beside title
        t_sh = None
        for t_nm in ('全文｜篇名', '品读｜篇名'):
            try:
                t_sh = slide.Shapes.Item(t_nm)
                break
            except Exception:
                pass
        if t_sh is not None:
            t_ir = ink_box(t_sh)
            right_room = 898.0 - (t_ir[2] + 18.0)
            if target_w > right_room and font_sz > 18:
                font_sz = 18
                target_w = max(124.0, eff_len * (font_sz + 2.2) + 38.0)
                target_h = min(target_h, 36.0)
            tx = max(548.0, min(898.0 - target_w, t_ir[2] + 18.0))
            ty = max(70.0, t_ir[1] + (t_ir[3] - t_ir[1] - target_h) / 2.0)
        else:
            tx, ty = (960.0 - target_w) / 2, 75.0
    sx, sy = target_w / orig_w, target_h / orig_h
    for sh in pasted:
        rl, rt = sh.Left - min_l, sh.Top - min_t
        set_geometry(sh, tx + rl * sx, ty + rt * sy, sh.Width * sx, sh.Height * sy)
        sh.Name = f'主题标签｜{text[:8]}'
        for leaf in walk_text_shapes(sh):
            if words(leaf).strip():
                leaf.TextFrame.TextRange.Text = normalize(text)
                leaf.TextFrame2.WordWrap = 0
                leaf.TextFrame2.TextRange.Font.Size = font_sz
                leaf.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
                leaf.TextFrame2.VerticalAnchor = 3


def place_sequence_cards(slide, material, spec, default_y=156.0):
    """Paste item26 (空间顺序·整套 on material P9: ID 19 header pill + ID 23 body card + ID 24 item rows).
    Supports a single card dict {'title': ..., 'items': [...]} or a list of 1..4 cards side-by-side.
    """
    if not spec:
        return
    cards = spec if isinstance(spec, list) else [spec]
    n_cards = len(cards)
    max_chars = max((max((len(str(it)) for it in c.get('items', [''])), default=4) for c in cards), default=4)
    card_w = max(148.0, min(240.0 if n_cards >= 3 else 300.0, max_chars * 21.0 + 48.0))
    gap = 28.0 if n_cards <= 3 else 18.0
    total_w = n_cards * card_w + (n_cards - 1) * gap
    start_x = (960.0 - total_w) / 2
    for idx, c in enumerate(cards):
        title = c.get('title', '梳理')
        items = c.get('items', [])
        cx = float(c['pos'][0]) if isinstance(c.get('pos'), (list, tuple)) else (start_x + idx * (card_w + gap))
        cy = float(c['pos'][1]) if isinstance(c.get('pos'), (list, tuple)) else default_y
        # 1. Header pill (ID 19)
        hdr = clone_preinjected(slide, 'M', 9, 19, fallback_deck=material, fallback_paste=paste)
        hdr.Name = f'序列卡头｜{idx + 1}'
        hdr_w = max(card_w, len(title) * 22.0 + 44.0)
        set_geometry(hdr, cx + (card_w - hdr_w) / 2, cy, hdr_w, 36.0)
        for leaf in walk_text_shapes(hdr):
            if words(leaf).strip():
                leaf.TextFrame.TextRange.Text = normalize(title)
                leaf.TextFrame2.WordWrap = 0
                leaf.TextFrame2.TextRange.Font.Size = 20
                leaf.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
                leaf.TextFrame2.VerticalAnchor = 3
        # 2. Body rounded container (ID 23)
        row_h = 34.0
        body_h = max(84.0, len(items) * row_h + 22.0)
        body = clone_preinjected(slide, 'M', 9, 23, fallback_deck=material, fallback_paste=paste)
        body.Name = f'序列卡底｜{idx + 1}'
        set_geometry(body, cx, cy + 44.0, card_w, body_h)
        # 3. Row items cloned from ID 24
        for r_idx, item_txt in enumerate(items):
            row_sh = clone_preinjected(slide, 'M', 9, 24, fallback_deck=material, fallback_paste=paste)
            row_sh.Name = f'序列卡项｜{idx + 1}_{r_idx + 1}'
            set_geometry(row_sh, cx + 8.0, cy + 54.0 + r_idx * row_h, card_w - 16.0, 30.0)
            row_sh.TextFrame.TextRange.Text = normalize(str(item_txt))
            row_sh.TextFrame2.WordWrap = -1
            row_sh.TextFrame2.TextRange.Font.Size = 19 if len(str(item_txt)) <= 10 else 17
            row_sh.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
            row_sh.TextFrame2.VerticalAnchor = 3


def place_callout(slide, material, spec, anchor_rects=None, blocked=None, text_sh=None, frame_rect=None):
    """Paste a native callout (or list of callouts) from 小古文模板素材.pptx page 1 (item27..item31)
    preserving native display size and strictly avoiding collision with body text lines, boards, and banner
    (overlapping the green decorative frame border is allowed so callouts stay close to highlighted text).
    """
    if not spec:
        return
    obs = list(blocked) if blocked else []
    if text_sh is not None and not obs:
        obs = group_lines(char_boxes(text_sh))
    # Always avoid top-left section banner (x=0..478, y=0..90)
    obs.append((0.0, 0.0, 480.0, 92.0))
    if isinstance(spec, list):
        for item in spec:
            placed_box = place_callout(slide, material, item, anchor_rects=anchor_rects, blocked=obs, text_sh=text_sh, frame_rect=None)
            if placed_box:
                obs.append(placed_box)
        return None
    if isinstance(spec, str):
        text, style, pos, anchor_txt = spec, 'orange_grad', 'near', None
    else:
        text = spec['text']
        style = spec.get('style', 'orange_grad')
        pos = spec.get('pos', 'near' if (spec.get('anchor') or anchor_rects) else 'top')
        anchor_txt = spec.get('anchor')
    cid = CALLOUT_ID.get(style, 15)
    sh = clone_preinjected(slide, 'M', 1, cid, fallback_deck=material, fallback_paste=paste)
    sh.Name = f'花字｜{text[:10]}'
    native_sz = sh.TextFrame2.TextRange.Font.Size  # 54pt on 3D (13,14,17), 40pt on gradient (15,16)
    sh.TextFrame.TextRange.Text = normalize(text)
    # Keep native visual weight: never allow tiny shrunk sizes like 19pt; gently scale only for long phrases
    if native_sz >= 50:
        sz = 38.0 if len(text) <= 4 else (34.0 if len(text) <= 6 else 30.0)
    else:
        sz = 34.0 if len(text) <= 5 else (30.0 if len(text) <= 7 else 27.0)
    sh.TextFrame2.TextRange.Font.Size = sz
    sh.TextFrame2.WordWrap = 0
    sh.Width = max(120, sz * (len(text) + 0.9))
    l, t, r, b = ink_box(sh)
    w, h = max(60, r - l), max(26, b - t)
    ox, oy = l - sh.Left, t - sh.Top

    # Build ordered candidate positions (preferring near target anchor/highlight, never covering body lines or green border)
    cands = []
    if anchor_txt and text_sh is not None:
        full = words(text_sh)
        boxes = char_boxes(text_sh)
        sel = anchor_txt if isinstance(anchor_txt, dict) else {'text': anchor_txt}
        st, cnt = locate(full, sel, '花字锚点')
        lines = group_lines(boxes[st:st + cnt])
        if lines:
            first, last = lines[0], lines[-1]
            mid_x = max(80, min(880 - w, (first[0] + first[2] - w) / 2))
            if pos == 'below':
                cands.extend([
                    (mid_x, last[3] + 6),
                    (last[2] + 12, (last[1] + last[3] - h) / 2),
                    (mid_x, first[1] - h - 6),
                    (first[0] - w - 12, (first[1] + first[3] - h) / 2),
                ])
            else:
                cands.extend([
                    (mid_x, first[1] - h - 6),
                    (last[2] + 12, (last[1] + last[3] - h) / 2),
                    (mid_x, last[3] + 6),
                    (first[0] - w - 12, (first[1] + first[3] - h) / 2),
                    (860 - w, first[1] - h - 6),
                    (860 - w, last[3] + 6),
                ])
            if frame_rect is not None:
                fl, ft, fw, fh = frame_rect
                # Clean outside-frame spots aligned to the anchor when inside-frame spot would hit the green border
                cands.extend([
                    (mid_x, ft - h - 6),
                    (mid_x, ft + fh + 10),
                    (fl + fw - w - 12, ft - h - 6),
                    (fl + fw - w - 12, ft + fh + 10),
                ])
    if anchor_rects:
        ar = [(rx, ry, rx + rw, ry + rh) for rx, ry, rw, rh in anchor_rects]
        first, last = ar[0], ar[-1]
        mid_ax = max(80, min(880 - w, (first[0] + first[2] - w) / 2))
        cands.extend([
            (max(80, min(880 - w, first[0])), first[1] - h - 6),
            (last[2] + 10, (last[1] + last[3] - h) / 2),
            (max(80, min(880 - w, last[0])), last[3] + 6),
            (865 - w, first[1] - h - 6),
            (865 - w, last[3] + 6),
            (first[0] - w - 10, first[1]),
        ])
        if frame_rect is not None:
            fl, ft, fw, fh = frame_rect
            cands.extend([
                (mid_ax, ft - h - 6),
                (mid_ax, ft + fh + 10),
                (fl + fw - w - 12, ft - h - 6),
                (fl + fw - w - 12, ft + fh + 10),
            ])
    if isinstance(pos, (list, tuple)) and len(pos) == 2:
        cands.insert(0, (float(pos[0]) + ox, float(pos[1]) + oy))
    elif pos == 'right_top':
        cands.insert(0, (868 - w, 82))
    elif pos == 'left_top':
        cands.insert(0, (142, 92))
    elif pos == 'bottom':
        cands.insert(0, ((960 - w) / 2, 398))
    elif pos == 'top':
        cands.insert(0, ((960 - w) / 2, 94))

    # Safe margin fallbacks: prefer clean below-frame / above-frame cream parchment space
    if frame_rect is not None:
        fl, ft, fw, fh = frame_rect
        cands.extend([
            ((960 - w) / 2, ft + fh + 10),
            (fl + fw - w - 12, ft + fh + 10),
            (fl + 12, ft + fh + 10),
            (fl + fw - w - 12, ft - h - 6),
            ((960 - w) / 2, ft - h - 6),
        ])
    cands.extend([
        ((960 - w) / 2, 434),
        (850 - w, 434),
        (140, 434),
        ((960 - w) / 2, 404),
        (850 - w, 404),
        (140, 404),
        (850 - w, 74),
        ((960 - w) / 2, 74),
    ])

    chosen = None
    for cx, cy in cands:
        bb = (cx, cy, cx + w, cy + h)
        if 105 <= cx and cx + w <= 855 and 66 <= cy and cy + h <= 486:
            if not any(overlap(bb, o, 2) for o in obs):
                chosen = (cx, cy)
                break
    if chosen is None:
        # Pick candidate inside scroll safe area with minimum overlap area against body lines
        def penalty(pt):
            cx, cy = pt
            cx = max(105, min(855 - w, cx))
            cy = max(68, min(484 - h, cy))
            bb = (cx, cy, cx + w, cy + h)
            ov = sum(max(0, min(bb[2], o[2]) - max(bb[0], o[0])) * max(0, min(bb[3], o[3]) - max(bb[1], o[1])) for o in obs)
            return ov
        best = min(cands, key=penalty)
        chosen = (max(105, min(855 - w, best[0])), max(68, min(484 - h, best[1])))

    x, y = chosen
    sh.Left, sh.Top = x - ox, y - oy
    return (x, y, x + w, y + h)


def place_structure_label(label, text, rects, blocked, *, fixed_slot=True, title_box=None):
    """Position the master's native yellow structure callout. Prefers a fixed top-right blank anchor so
    reading slides do not jump across the canvas; falls back to searching near the marked passage only if occupied.
    """
    blocked = list(blocked or []) + [(0.0, 0.0, 480.0, 92.0)]
    label.TextFrame.TextRange.Text = text
    label.Name = '通读｜结构花字'
    sz = label.TextFrame2.TextRange.Font.Size
    label.TextFrame2.WordWrap = 0
    label.Width = max(label.Width, sz * (len(text) + 0.6))
    l, t, r, b = ink_box(label)
    ox, oy = l - label.Left, t - label.Top
    w, h = r - l, b - t
    if fixed_slot:
        fx = max(552.0, 882.0 - w)
        if title_box is not None:
            fy = max(72.0, (title_box[1] + title_box[3] - h) / 2.0)
        else:
            fy = 84.0
        bb_fix = (fx, fy, fx + w, fy + h)
        if 520.0 <= fx and fx + w <= 898.0 and 68.0 <= fy and fy + h <= 160.0:
            if not any(overlap(bb_fix, o, 4) for o in blocked):
                label.Left, label.Top = fx - ox, fy - oy
                return
    ar = [(x, y, x + ww, y + hh) for x, y, ww, hh in rects]
    first, last = ar[0], ar[-1]
    top, bottom = first[1], last[3]
    left, right = min(v[0] for v in ar), max(v[2] for v in ar)
    poses = [
        (first[0], top - h - 10),
        (right - w, top - h - 10),
        (max(560.0, 882.0 - w), 84.0),
        (last[2] + 12, (last[1] + last[3] - h) / 2),
        (left, bottom + 8),
        (right - w, bottom + 8),
        (first[0] - w - 10, first[1]),
    ]
    xs = [left, right - w, (left + right - w) / 2, last[2] + 12, first[0] - w - 10]
    ys = [top - h - 10, bottom + 8, (last[1] + last[3] - h) / 2]
    candidates = poses + sorted(((x, y) for x in xs for y in ys),
                                key=lambda p: min(math.hypot(p[0] - x, p[1] - y) for x, y in poses))
    # Never cover body text lines (6pt margin accounts for 3D yellow bevel/stroke); slight frame-edge overlap is allowed.
    for x, y in candidates:
        bb = (x, y, x + w, y + h)
        if x < 62 or y < 70 or x + w > 898 or y + h > 482:
            continue
        if any(overlap(bb, o, 6) for o in blocked):
            continue
        label.Left, label.Top = x - ox, y - oy
        return
    # Fallback: dense full text leaves no gap beside the passage. Scan the scroll for the
    # nearest blank spot that covers no body text instead of forcing an overlap.
    cy0 = (top + bottom) / 2
    cx0 = (left + right) / 2
    grid = []
    for gy in range(70, int(482 - h) + 1, 4):
        for gx in range(62, int(898 - w) + 1, 6):
            bb = (gx, gy, gx + w, gy + h)
            if any(overlap(bb, o, 5) for o in blocked):
                continue
            grid.append((math.hypot((gx + w / 2 - cx0) * 0.6, gy + h / 2 - cy0), gx, gy))
    if grid:
        _, gx, gy = min(grid)
        label.Left, label.Top = gx - ox, gy - oy
        return
    label.Left = max(65, min(895 - w, left)) - ox
    label.Top = max(72, min(480 - h, bottom + 4)) - oy


def place_title_note(slide, material, spec, default_pos=(568.0, 86.0)):
    """Paste item06 (题目备注标签 on material P5: IDs 15 shadow, 6 card, 7 text)."""
    if not spec:
        return
    text = spec if isinstance(spec, str) else spec.get('text', '')
    pos = None if isinstance(spec, str) else spec.get('pos')
    tx, ty = (float(pos[0]), float(pos[1])) if isinstance(pos, (list, tuple)) and len(pos) == 2 else default_pos
    shadow = clone_preinjected(slide, 'M', 5, 15, fallback_deck=material, fallback_paste=paste)
    card = clone_preinjected(slide, 'M', 5, 6, fallback_deck=material, fallback_paste=paste)
    tb = clone_preinjected(slide, 'M', 5, 7, fallback_deck=material, fallback_paste=paste)
    shadow.Name, card.Name, tb.Name = '备注标签｜阴影', '备注标签｜底板', '备注标签｜正文'
    w = max(220.0, min(360.0, len(text) * 18.5 + 36.0))
    lines_est = max(1, math.ceil(len(text) / max(1, int((w - 28.0) / 18.5))))
    h = max(46.0, lines_est * 26.0 + 18.0)
    if pos is None:
        for t_nm in ('全文｜篇名', '品读｜篇名'):
            try:
                t_ir = ink_box(slide.Shapes.Item(t_nm))
                tx = max(tx, t_ir[2] + 16.0)
                break
            except Exception:
                pass
    tx = min(tx, 900.0 - w)
    set_geometry(shadow, tx + 4.5, ty + 3.0, w, h)
    set_geometry(card, tx, ty, w, h)
    set_geometry(tb, tx + 14.0, ty + 6.0, w - 28.0, h - 12.0)
    set_text_box(tb, text, font=DEFINITION_FACE, size=18, line=24, align=2 if lines_est == 1 else 1, color=DARK, anchor=3)


def place_translation_tag(slide, material, spec, default_rect=(148.0, 98.0, 336.0, 46.0), name='研读｜句译框', anchor_rects=None):
    """Paste item11 (句子释义标签 on material P8: ID 8) with clean breathing padding, anchored near the highlighted text when possible."""
    if not spec:
        return
    text = spec if isinstance(spec, str) else spec.get('text', '')
    pos = None if isinstance(spec, str) else spec.get('pos')
    dx, dy, dw, dh = default_rect
    sz = 18.5 if len(text) <= 24 else (17 if len(text) <= 40 else 15.5)
    chars_per_line = max(12, int((dw - 40.0) / (sz + 0.5)))
    lines_est = max(1, math.ceil(len(text) / chars_per_line))
    # Auto-widen slightly if 1-2 extra chars wrap awkwardly onto a sparse second line
    if lines_est == 2 and len(text) <= chars_per_line + 4 and dw < 620.0:
        dw = min(640.0, dw + (len(text) - chars_per_line + 2) * (sz + 1.0))
        dx = (960.0 - dw) / 2
        chars_per_line = max(12, int((dw - 40.0) / (sz + 0.5)))
        lines_est = max(1, math.ceil(len(text) / chars_per_line))
    h = max(dh, lines_est * (sz * 1.48) + 22.0)

    if isinstance(pos, (list, tuple)) and len(pos) >= 2:
        dx, dy = float(pos[0]), float(pos[1])
        if len(pos) >= 4:
            dw, h = float(pos[2]), float(pos[3])
    elif anchor_rects:
        # Tuck closely below the highlighted original line (hugging the original text, inside safe scroll height)
        last_r = anchor_rects[-1]
        cand_y = last_r[1] + last_r[3] + 10.0
        if cand_y + h <= 468.0:
            dy = cand_y

    tb = clone_preinjected(slide, 'M', 8, 8, fallback_deck=material, fallback_paste=paste)
    tb.Name = name
    set_geometry(tb, dx, dy, dw, h)
    for leaf in walk_text_shapes(tb):
        if words(leaf).strip():
            set_text_box(leaf, text, font=DEFINITION_FACE, size=sz, line=round(sz * 1.42, 1),
                         align=2 if lines_est == 1 else 1, color=DARK, anchor=3)
            leaf.TextFrame2.MarginLeft = leaf.TextFrame2.MarginRight = 18
            leaf.TextFrame2.MarginTop = leaf.TextFrame2.MarginBottom = 8
            break


def place_syntax_card(slide, material, spec, box=(240.0, 146.0, 480.0, 260.0)):
    """Clone item08 (句式讲解板 on material P6: IDs 8, 12, 13) into an arbitrary target box (for wide/board slides)."""
    x, y, w, h = box
    proto8 = find_preinjected(slide, 'M', 6, 8)
    source = material.Slides.Item(6) if (proto8 is None and material is not None) else None
    bx, by, bw, bh = geometry(proto8 if proto8 is not None else by_id(source, 8))
    scale = min(w / bw, h / bh)
    X, Y = x + (w - bw * scale) / 2, y + (h - bh * scale) / 2
    label_txt = spec.get('label', '句式讲解')
    body_txt = spec.get('body') or spec.get('text', '')
    for id_, nm in zip((8, 12, 13), ('板子｜句式底板', '板子｜句式正文', '板子｜句式标签')):
        proto = find_preinjected(slide, 'M', 6, id_)
        old = proto if proto is not None else by_id(source, id_)
        l, t, a, b_h = geometry(old)
        new = clone_preinjected(slide, 'M', 6, id_, fallback_deck=material, fallback_paste=paste)
        new.Name = nm
        set_geometry(new, X + (l - bx) * scale, Y + (t - by) * scale, a * scale, b_h * scale)
        if id_ == 12:
            set_text_box(new, body_txt, font=DEFINITION_FACE, size=22, line=32, align=1, color=DARK, anchor=1)
        elif id_ == 13:
            lbl = new.GroupItems.Item(2)
            bx2, by2, bw2, bh2 = geometry(new.GroupItems.Item(1))
            pill_w = max(bw2, len(label_txt) * 20.0 + 28.0)
            set_geometry(new.GroupItems.Item(1), bx2, by2, pill_w, bh2)
            set_geometry(lbl, bx2 + 4, by2, pill_w - 8, bh2)
            set_text_box(lbl, label_txt, font=DEFINITION_FACE, size=18, line=22, align=2, color=DARK, anchor=3)
            lbl.TextFrame2.WordWrap = 0


_BOTTOM_BOARD_KINDS = {
    'character', 'definitions', 'blue_dashed', 'moral', 'idiom', 'allusion',
    'syntax', 'reading_task', 'question_bar', 'sequence_card', 'focus_note', 'numbered_list',
}

_BOTTOM_BOARD_HEIGHT = {
    'character': 74.0,
    'question_bar': 62.0,
    'focus_note': 86.0,
    'moral': 116.0,
    'definitions': 118.0,
    'blue_dashed': 118.0,
    'idiom': 122.0,
    'reading_task': 130.0,
    'allusion': 152.0,
    'syntax': 152.0,
    'pin_moral': 154.0,
    'sequence_card': 146.0,
    'title_note': 54.0,
    'sentence_gloss': 52.0,
}


def _detect_bottom_board(spec):
    """Detect whether this slide actually displays a bottom board (never triggered by bare reserve_bottom without a board).
    Returns (has_bottom_board: bool, btype: str | None, board_h: float).
    """
    if spec.get('focus_note'):
        return True, 'focus_note', _BOTTOM_BOARD_HEIGHT['focus_note']
    if spec.get('sequence_cards'):
        cards = spec['sequence_cards']
        cards = cards if isinstance(cards, list) else [cards]
        max_items = max((len(c.get('items', [])) for c in cards if isinstance(c, dict)), default=3)
        seq_h = 44.0 + max(84.0, max_items * 34.0 + 22.0)
        return True, 'sequence_card', min(168.0, seq_h)
    b = spec.get('board')
    if b:
        raw_bkind = (b.get('kind', 'character') if isinstance(b, dict) else 'character')
        btype = BOARD_KIND_MAP.get(raw_bkind, raw_bkind)
        if btype in _BOTTOM_BOARD_KINDS or (btype == 'pin_moral' and isinstance(b, dict) and b.get('pos') == 'bottom'):
            if btype == 'numbered_list' and isinstance(b, dict):
                n_items = max(1, len(b.get('slots') or b.get('items') or []))
                return True, btype, min(164.0, 42.0 + n_items * 40.0)
            return True, btype, _BOTTOM_BOARD_HEIGHT.get(btype, 110.0)
    return False, None, 0.0


def _center_framed_scroll(bh, max_frame_h, bottom_board_h=0.0):
    """Optically center a green-framed passage inside scroll [66, 504] (height 438pt).
    - Without a bottom board: centers the green frame at 44:56 (gently above geometric center, never cramped at top).
    - With a bottom board: centers the combined (green frame + gap + bottom board) pair at 45:55 so neither
      the frame nor the bottom board looks slammed to an edge or leaves a lopsided void.
    Returns (bh, bt, board_y).
    """
    scroll_top, scroll_bot = 66.0, 504.0
    scroll_h = scroll_bot - scroll_top
    if bottom_board_h > 0.0:
        gap = 18.0 if bottom_board_h <= 100.0 else 16.0
        max_allowed_bh = min(max_frame_h, scroll_h - bottom_board_h - gap - 36.0)
        bh = min(bh, max(180.0, max_allowed_bh))
        total_h = bh + gap + bottom_board_h
        slack = max(0.0, scroll_h - total_h)
        bt = max(84.0, scroll_top + slack * 0.45)
        board_y = bt + bh + gap
        if board_y + bottom_board_h > 496.0:
            shift = (board_y + bottom_board_h) - 496.0
            bt = max(78.0, bt - shift)
            board_y = bt + bh + gap
        return bh, bt, board_y
    bt = max(84.0, scroll_top + (scroll_h - bh) * 0.44)
    return bh, bt, None


def _style_question_bar(q, text, *, size=None):
    """Enforce item03's native typography (江城圆体 500W, bold, #B4987A, 2pt spacing, 9pt white glow)."""
    try:
        q.AutoShapeType = 5  # msoShapeRoundedRectangle
    except Exception:
        pass
    q_txt = normalize(text)
    if size is None:
        q_lines = max(1, math.ceil(len(q_txt) / 23))
        size = 24 if q_lines == 1 else (22 if q_lines == 2 else 20)
    for leaf in walk_text_shapes(q):
        try:
            leaf.TextFrame.TextRange.Text = q_txt
        except Exception:
            leaf.TextFrame2.TextRange.Text = q_txt
        tf = leaf.TextFrame2
        tf.WordWrap = -1
        tf.AutoSize = 0
        tf.VerticalAnchor = 3
        tf.MarginLeft = tf.MarginRight = 24
        tf.MarginTop = tf.MarginBottom = 6
        tr = tf.TextRange
        f = tr.Font
        f.Name = f.NameFarEast = f.NameAscii = DEFINITION_FACE
        try:
            f.NameOther = DEFINITION_FACE
        except Exception:
            pass
        f.Bold = -1
        f.Size = size
        f.Spacing = 2.0
        f.Fill.ForeColor.RGB = 0x7A98B4  # BGR for #B4987A
        try:
            f.Glow.Radius = 9.0
            f.Glow.Color.RGB = 0xFFFFFF
            f.Glow.Transparency = 0.0
        except Exception:
            pass
        tr.ParagraphFormat.Alignment = 2
        tr.ParagraphFormat.LineRuleWithin = 0
        tr.ParagraphFormat.SpaceWithin = round(size * 1.40, 1)
        apply_pinyin_fonts(leaf, base_font=DEFINITION_FACE)
        break


def _set_shape_adj(sh, idx, val):
    """Set rounded-rect/autoshape adjustment via SetItem (indexing Adjustments[1] silently fails in win32com)."""
    try:
        sh.Adjustments.SetItem(int(idx), float(val))
    except Exception:
        try:
            sh.Adjustments._oleobj_.Invoke(0, 0, 4, 0, int(idx), float(val))
        except Exception:
            pass


def _set_soft_shadow(sh, transparency=0.87, blur=10.0, offset_y=2.5, color_bgr=0x376971):
    try:
        sh.Shadow.Visible = -1
        sh.Shadow.Type = 21  # msoShadow21 outer drop shadow
        sh.Shadow.ForeColor.RGB = color_bgr
        sh.Shadow.Transparency = float(transparency)
        sh.Shadow.Blur = float(blur)
        sh.Shadow.OffsetX = 0.0
        sh.Shadow.OffsetY = float(offset_y)
    except Exception:
        pass


def _add_styled_rounded_rect(slide, x, y, w, h, *, fill=None, line_color=None, line_weight=1.0,
                             dash=None, adj=None, shadow=False, shadow_transparency=0.87, name='card'):
    sh = slide.Shapes.AddShape(5, float(x), float(y), float(w), float(h))
    sh.Name = name
    if adj is not None:
        _set_shape_adj(sh, 1, adj)
    if fill is None:
        sh.Fill.Visible = 0
    else:
        sh.Fill.Visible = -1
        sh.Fill.Solid()
        sh.Fill.ForeColor.RGB = fill
    if line_color is None:
        sh.Line.Visible = 0
    else:
        sh.Line.Visible = -1
        sh.Line.ForeColor.RGB = line_color
        sh.Line.Weight = float(line_weight)
        if dash is not None:
            try:
                sh.Line.DashStyle = dash
            except Exception:
                pass
    if shadow:
        _set_soft_shadow(sh, transparency=shadow_transparency, blur=10.0, offset_y=2.5)
    else:
        try:
            sh.Shadow.Visible = 0
        except Exception:
            pass
    return sh


def _clear_table_style(tbl):
    try:
        tbl.ApplyStyle('{2D5ABB26-0587-4C30-8999-92F81FD0307C}', True)
    except Exception:
        pass
    for attr in ('FirstRow', 'LastRow', 'FirstCol', 'LastCol', 'HorizBanding', 'VertBanding'):
        try:
            setattr(tbl, attr, False)
        except Exception:
            pass


def _slot_key(item):
    if isinstance(item, dict):
        return json.dumps(item, ensure_ascii=False, sort_keys=True)
    return str(item).strip()


def _parse_numbered_item(item, default_num):
    """Normalize a numbered_list entry (dict or str) into (num_str, lead_str, body_str)."""
    if isinstance(item, dict):
        num_s = str(item.get('num') if item.get('num') is not None else default_num).strip()
        lead_s = ''
        for k in ('title', 'lead', 'keyword', 'label'):
            if item.get(k):
                lead_s = str(item[k]).strip()
                break
        body_s = ''
        for k in ('text', 'desc', 'quote', 'body'):
            if item.get(k):
                body_s = str(item[k]).strip()
                break
        return num_s, lead_s, body_s
    s = str(item).strip()
    num_s = str(default_num)
    for sep in ('：', ':'):
        pos = s.find(sep)
        if 0 < pos <= 8 and pos + 1 < len(s):
            return num_s, s[:pos + 1], s[pos + 1:].strip()
    pos_dot = s.find('。')
    if 0 < pos_dot <= 6 and pos_dot + 1 < len(s):
        return num_s, s[:pos_dot + 1], s[pos_dot + 1:].strip()
    return num_s, '', s


def place_board(slide, material, b, layout='bottom', bottom_y=None, group_lock=None):
    """Unified dispatcher for all 11 template boards (item01..item11) + item26 sequence cards + circular badges.
    layout: 'bottom' (under fulltext/table) or 'center' (main focal point on slide).
    """
    if not b:
        return
    if isinstance(b, list):
        # Multiple boards (e.g. stacked character cards on a summary/comparison slide)
        n = len(b)
        start_y = 138.0 if n >= 3 else (158.0 if n == 2 else 195.0)
        step_y = 104.0 if n >= 3 else 124.0
        for idx, item in enumerate(b):
            item_copy = dict(item)
            item_copy.setdefault('_stack_rect', (180.0, start_y + idx * step_y, 600.0, 82.0))
            place_board(slide, material, item_copy, layout='center')
        return

    raw_kind = b.get('kind', 'character')
    btype = BOARD_KIND_MAP.get(raw_kind, raw_kind)
    is_bottom = (layout == 'bottom')
    glock = group_lock if isinstance(group_lock, dict) else {}

    def _by(default_y, nh):
        if is_bottom and bottom_y is not None:
            return min(496.0 - nh, max(310.0, float(bottom_y)))
        return default_y

    if btype == 'badges':
        # Pure native circular badge sequence board (3-5 big pastel circles revealed step by step)
        all_slots = [str(x).strip() for x in (glock.get('slots') or b.get('slots') or b.get('items') or []) if str(x).strip()]
        if not all_slots:
            return
        if b.get('visible_count') is not None:
            vis_indices = set(range(max(0, min(len(all_slots), int(b['visible_count'])))))
        elif b.get('slots') and b.get('items') is not None:
            want = [str(x).strip() for x in b['items'] if str(x).strip()]
            vis_indices, used = set(), set()
            for w_it in want:
                for s_i, s_txt in enumerate(all_slots):
                    if s_i not in used and s_txt == w_it:
                        vis_indices.add(s_i)
                        used.add(s_i)
                        break
        else:
            vis_indices = set(range(len(all_slots)))
        has_top_title = any(sh.Name in ('全文｜篇名', '品读｜篇名') for sh in slide.Shapes)
        has_title = bool(glock.get('has_title', bool(b.get('title'))))
        has_footer = bool(glock.get('has_footer', bool(b.get('footer'))))
        n = len(all_slots)
        diam = 162.0 if n <= 3 else (138.0 if n == 4 else 118.0)
        gap = 42.0 if n <= 3 else (28.0 if n == 4 else 18.0)
        total_w = n * diam + (n - 1) * gap
        start_x = (960.0 - total_w) / 2.0
        cy_mid = 274.0 if has_top_title else 266.0
        if has_title and not has_footer:
            cy_mid += 18.0
        elif has_footer and not has_title:
            cy_mid -= 18.0
        top_y = cy_mid - diam / 2.0
        if has_top_title:
            meta_bot = 0.0
            for meta_nm in ('全文｜篇名', '品读｜篇名', '全文｜作者'):
                try:
                    meta_bot = max(meta_bot, ink_box(slide.Shapes.Item(meta_nm))[3])
                except Exception:
                    pass
            if meta_bot > 0.0:
                min_top = meta_bot + (58.0 if has_title else 16.0)
                max_top = 478.0 - (48.0 if has_footer else 0.0) - diam
                top_y = max(top_y, min_top)
                if top_y > max_top:
                    top_y = max(min_top, max_top)
        if b.get('title'):
            t_sh = slide.Shapes.AddTextbox(1, 120.0, top_y - 54.0, 720.0, 40.0)
            t_sh.Name = '板子｜徽章标题'
            set_text_box(t_sh, str(b['title']).strip(), font=DEFINITION_FACE, size=24, line=30,
                         align=2, indent=0, color=DARK, anchor=3, bold=-1)
        palette = [
            (0xE6F4FE, 0x5CADF2),  # warm gold
            (0xEAF8EC, 0x6DBB72),  # soft sage
            (0xFCF3EA, 0xD69B5C),  # sky blue
            (0xEBEEFD, 0x7C84E6),  # soft rose
        ]
        max_len = max((len(x) for x in all_slots), default=4)
        bsz = 22 if (max_len <= 6 and diam >= 138.0) else (19 if max_len <= 8 else 17)
        for idx_s, txt in enumerate(all_slots):
            if idx_s not in vis_indices:
                continue
            px = start_x + idx_s * (diam + gap)
            fill_rgb, line_rgb = palette[idx_s % len(palette)]
            ov = slide.Shapes.AddShape(9, px, top_y, diam, diam)
            ov.Name = f'板子｜圆徽章｜{idx_s + 1}'
            ov.Fill.Visible = -1
            ov.Fill.ForeColor.RGB = fill_rgb
            ov.Line.Visible = -1
            ov.Line.ForeColor.RGB = line_rgb
            ov.Line.Weight = 2.0
            try:
                ov.Line.DashStyle = 1
            except Exception:
                pass
            set_text_box(ov, txt, font=DEFINITION_FACE, size=bsz, line=round(bsz * 1.32, 1),
                         align=2, indent=0, color=DARK, anchor=3, bold=-1)
            ov.TextFrame2.WordWrap = -1
            ov.TextFrame2.MarginLeft = ov.TextFrame2.MarginRight = 14
            ov.TextFrame2.MarginTop = ov.TextFrame2.MarginBottom = 10
        if b.get('footer'):
            ft_txt = str(b['footer']).strip()
            ft_sh = slide.Shapes.AddTextbox(1, 140.0, top_y + diam + 24.0, 680.0, 38.0)
            ft_sh.Name = '板子｜徽章底评'
            fsz = 21 if len(ft_txt) <= 18 else 19
            set_text_box(ft_sh, ft_txt, font=DEFINITION_FACE, size=fsz, line=round(fsz * 1.3, 1),
                         align=2, indent=0, color=RED, anchor=3, bold=-1)
        return

    if btype == 'numbered_list':
        # Style 06: double-layer slate-blue dashed rounded card + coral-red numbered circle badges
        all_raw = list(glock.get('slots') or b.get('slots') or b.get('items') or [])
        if not all_raw:
            return
        if b.get('visible_count') is not None:
            vis_indices = set(range(max(0, min(len(all_raw), int(b['visible_count'])))))
        elif b.get('slots') and b.get('items') is not None:
            want = [_slot_key(x) for x in b['items']]
            vis_indices, used = set(), set()
            for w_k in want:
                for s_i, s_item in enumerate(all_raw):
                    if s_i not in used and _slot_key(s_item) == w_k:
                        vis_indices.add(s_i)
                        used.add(s_i)
                        break
        else:
            vis_indices = set(range(len(all_raw)))

        parsed = [_parse_numbered_item(item, i + 1) for i, item in enumerate(all_raw)]
        has_top_title = any(sh.Name in ('全文｜篇名', '品读｜篇名') for sh in slide.Shapes)
        has_title = bool(glock.get('has_title', bool(b.get('title'))))
        has_footer = bool(glock.get('has_footer', bool(b.get('footer'))))

        C_WHITE = 0xFFFFFF
        C_BLUE_OUTER = 0xE3D6CA  # BGR for #CAD6E3
        C_BLUE_DASH = 0xC0A086   # BGR for #86A0C0
        C_CORAL = 0x677BE0       # BGR for #E07B67
        C_OLIVE = 0x376971       # BGR for #716937

        n = len(parsed)
        dot_d = 34.0 if n <= 4 else 30.0
        max_chars = max((len(ld + bd) for _, ld, bd in parsed), default=8)
        item_sz = 22.5 if (n <= 3 and max_chars <= 20) else (20.5 if (n <= 4 and max_chars <= 24) else 18.5)
        est_content_w = dot_d + 18.0 + max_chars * (item_sz * 1.02)
        ow = max(540.0, min(696.0, est_content_w + 136.0))
        ox = 476.0 - ow / 2.0
        inner_avail = ow - 88.0
        pad_l = min(114.0, max(44.0, (ow - est_content_w) * 0.44)) if est_content_w < inner_avail else 44.0
        dot_x = ox + pad_l
        text_x = dot_x + dot_d + 18.0
        text_w = (ox + ow) - text_x - 36.0

        max_lines = max(
            1,
            max(math.ceil(len(ld + bd) * (item_sz * 1.02) / max(120.0, text_w)) for _, ld, bd in parsed),
        )
        row_h_est = max(dot_d + 8.0, max_lines * item_sz * 1.42 + 8.0)
        if max_lines == 1:
            row_pitch = 62.0 if n <= 3 else (54.0 if n == 4 else 46.0)
        else:
            row_pitch = max(66.0, row_h_est + 14.0)
        title_h = 44.0 if has_title else 0.0
        footer_h = 42.0 if has_footer else 0.0
        pad_v = 24.0 if is_bottom else 32.0
        oh = pad_v * 2.0 + title_h + footer_h + (n - 1) * row_pitch + row_h_est
        if is_bottom:
            oh = min(164.0, max(120.0, oh))
            oy = _by(340.0, oh)
        elif has_top_title:
            oh = min(352.0, max(168.0, oh))
            meta_bot = 0.0
            for meta_nm in ('全文｜篇名', '品读｜篇名', '全文｜作者'):
                try:
                    meta_bot = max(meta_bot, ink_box(slide.Shapes.Item(meta_nm))[3])
                except Exception:
                    pass
            top_lim = max(100.0, meta_bot + 18.0) if meta_bot > 0.0 else 100.0
            bot_lim = 478.0
            oy = max(top_lim, min(bot_lim - oh, (top_lim + bot_lim - oh) / 2.0))
        else:
            oh = min(352.0, max(168.0, oh))
            oy = max(96.0, min(476.0 - oh, 282.0 - oh / 2.0))

        _add_styled_rounded_rect(
            slide, ox, oy, ow, oh,
            fill=C_WHITE, line_color=C_BLUE_OUTER, line_weight=1.0,
            adj=0.062, shadow=True, shadow_transparency=0.88, name='板子｜序号外框',
        )
        inset = 7.0
        _add_styled_rounded_rect(
            slide, ox + inset, oy + inset, ow - 2 * inset, oh - 2 * inset,
            fill=C_WHITE, line_color=C_BLUE_DASH, line_weight=1.5,
            dash=4, adj=0.052, shadow=False, name='板子｜序号内虚线框',
        )

        if b.get('title'):
            t_sh = slide.Shapes.AddTextbox(1, ox + 28.0, oy + 16.0, ow - 56.0, 34.0)
            t_sh.Name = '板子｜序号标题'
            set_text_box(t_sh, str(b['title']).strip(), font='江城圆体 600W', size=21, line=28,
                         align=2, indent=0, color=C_OLIVE, anchor=3, bold=-1)

        band_top = oy + pad_v + title_h
        band_bot = oy + oh - pad_v - footer_h
        block_h = (n - 1) * row_pitch + row_h_est
        first_mid = band_top + max(0.0, (band_bot - band_top - block_h) / 2.0) + row_h_est / 2.0

        for idx_s, (num_s, lead_s, body_s) in enumerate(parsed):
            if idx_s not in vis_indices:
                continue
            rmid = first_mid + idx_s * row_pitch
            dot = slide.Shapes.AddShape(9, dot_x, rmid - dot_d / 2.0, dot_d, dot_d)
            dot.Name = f'板子｜序号圆点｜{idx_s + 1}'
            dot.Fill.Visible = -1
            dot.Fill.Solid()
            dot.Fill.ForeColor.RGB = C_CORAL
            dot.Line.Visible = 0
            try:
                dot.Shadow.Visible = 0
            except Exception:
                pass
            tf_d = dot.TextFrame2
            tf_d.AutoSize = 0
            tf_d.WordWrap = 0
            tf_d.VerticalAnchor = 3
            tf_d.MarginLeft = tf_d.MarginRight = tf_d.MarginTop = tf_d.MarginBottom = 0
            tr_d = dot.TextFrame.TextRange
            tr_d.Text = num_s
            fd = tr_d.Font
            fd.Name = fd.NameFarEast = fd.NameAscii = '江城圆体 600W'
            fd.Size = 18.5 if dot_d >= 34.0 else 16.5
            fd.Color.RGB = C_WHITE
            fd.Bold = -1
            tr_d.ParagraphFormat.Alignment = 2

            tb = slide.Shapes.AddTextbox(1, text_x, rmid - row_h_est / 2.0, text_w, row_h_est)
            tb.Name = f'板子｜序号正文｜{idx_s + 1}'
            tb.Fill.Visible = 0
            tb.Line.Visible = 0
            tf_t = tb.TextFrame2
            tf_t.AutoSize = 0
            tf_t.WordWrap = -1
            tf_t.VerticalAnchor = 3
            tf_t.MarginLeft = tf_t.MarginRight = tf_t.MarginTop = tf_t.MarginBottom = 0
            norm_lead = normalize(lead_s)
            norm_body = normalize(body_s)
            full_txt = norm_lead + norm_body
            tr_t = tb.TextFrame.TextRange
            tr_t.Text = full_txt
            tr_t.ParagraphFormat.Alignment = 1
            tr_t.ParagraphFormat.LineRuleWithin = 0
            tr_t.ParagraphFormat.SpaceWithin = round(item_sz * 1.40, 1)
            body_font = BODY if any(q in norm_body for q in ('“', '”', '「', '」')) else DEFINITION_FACE
            if norm_lead and norm_body:
                r_ld = tr_t.Characters(1, len(norm_lead))
                fld = r_ld.Font
                fld.Name = fld.NameFarEast = fld.NameAscii = '江城圆体 600W'
                fld.Size = float(item_sz)
                fld.Color.RGB = RED
                fld.Bold = -1
                r_bd = tr_t.Characters(len(norm_lead) + 1, len(norm_body))
                fbd = r_bd.Font
                fbd.Name = fbd.NameFarEast = fbd.NameAscii = body_font
                fbd.Size = float(item_sz)
                fbd.Color.RGB = DARK
                fbd.Bold = 0
            elif norm_lead:
                fld = tr_t.Font
                fld.Name = fld.NameFarEast = fld.NameAscii = '江城圆体 600W'
                fld.Size = float(item_sz)
                fld.Color.RGB = RED
                fld.Bold = -1
            else:
                fbd = tr_t.Font
                fbd.Name = fbd.NameFarEast = fbd.NameAscii = body_font
                fbd.Size = float(item_sz)
                fbd.Color.RGB = DARK
                fbd.Bold = 0
            apply_pinyin_fonts(tb, base_font=body_font if norm_body else DEFINITION_FACE)

        if b.get('footer'):
            ft_txt = str(b['footer']).strip()
            ft_sh = slide.Shapes.AddTextbox(1, ox + 28.0, oy + oh - footer_h - 8.0, ow - 56.0, 34.0)
            ft_sh.Name = '板子｜序号底评'
            fsz = 20 if len(ft_txt) <= 18 else 18
            set_text_box(ft_sh, ft_txt, font='江城圆体 600W', size=fsz, line=round(fsz * 1.3, 1),
                         align=2, indent=0, color=RED, anchor=3, bold=-1)
        return

    if btype == 'character':
        # item01 = P3 ID 7 (人物板) — supports both compact (name + text) and progressive multi-capsule centered card (items / slots)
        card = clone_preinjected(slide, 'M', 3, 7, fallback_deck=material, fallback_paste=paste)
        parts = list(card.Ungroup()) if card.Type == 6 else [card]
        border = next((p for p in parts if not (p.HasTextFrame and words(p).strip())), parts[0])
        pill = next((p for p in parts if p.HasTextFrame and words(p).strip()), None)
        capsule_slots = [str(x).strip() for x in (glock.get('slots') or b.get('slots') or b.get('items') or []) if str(x).strip()]
        use_capsule_grid = bool(not is_bottom and '_stack_rect' not in b and capsule_slots)
        if use_capsule_grid:
            has_top_title = any(sh.Name in ('全文｜篇名', '品读｜篇名') for sh in slide.Shapes)
            has_footer = bool(glock.get('has_footer', bool(b.get('footer'))))
            has_group_boxes = bool(glock.get('has_group_boxes', bool(b.get('group_boxes'))))
            cx, nw = 168.0, 624.0
            if has_top_title:
                meta_bot = 0.0
                for meta_nm in ('全文｜篇名', '品读｜篇名', '全文｜作者'):
                    try:
                        meta_bot = max(meta_bot, ink_box(slide.Shapes.Item(meta_nm))[3])
                    except Exception:
                        pass
                cy = max(186.0, meta_bot + 30.0) if meta_bot > 0.0 else 186.0
                nh = max(200.0, min(482.0 - cy, 254.0 if has_footer else 228.0))
            else:
                cy = 158.0
                nh = 268.0 if has_footer else 238.0
            border.Name = '板子｜人物底板'
            set_geometry(border, cx, cy, nw, nh)
            # Subtle inner dashed rounded rectangle (double-layer card matching finalized decks)
            inner_bd = slide.Shapes.AddShape(5, cx + 14.0, cy + 18.0, nw - 28.0, nh - 32.0)
            inner_bd.Name = '板子｜人物内虚线框'
            inner_bd.Fill.Visible = 0
            inner_bd.Line.Visible = -1
            inner_bd.Line.ForeColor.RGB = 0xE3D6CA  # BGR for #CAD6E3 soft slate-blue
            inner_bd.Line.Weight = 1.25
            try:
                inner_bd.Line.DashStyle = 4
            except Exception:
                pass
            name_txt = b.get('name') or b.get('title') or '人物形象'
            pill_w = max(136.0, len(name_txt) * 22.0 + 42.0)
            if pill is not None:
                pill.Name = '板子｜人物胶囊'
                pill.TextFrame.TextRange.Text = normalize(name_txt)
                set_geometry(pill, cx + (nw - pill_w) / 2.0, cy - 20.0, pill_w, 46.0)
                pill.TextFrame2.WordWrap = 0
                pill.TextFrame2.TextRange.Font.Size = 22
                pill.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
                pill.TextFrame2.VerticalAnchor = 3
                try:
                    pill.ZOrder(0)  # msoBringToFront so straddling pill sits above inner dashed border
                except Exception:
                    pass
            # Determine which slots are visible on this step (preserving fixed coordinates across progressive steps)
            if b.get('visible_count') is not None:
                vis_indices = set(range(max(0, min(len(capsule_slots), int(b['visible_count'])))))
            elif b.get('slots') and b.get('items') is not None:
                want = [str(x).strip() for x in b['items'] if str(x).strip()]
                vis_indices = set()
                used = set()
                for w_it in want:
                    for s_i, s_txt in enumerate(capsule_slots):
                        if s_i not in used and s_txt == w_it:
                            vis_indices.add(s_i)
                            used.add(s_i)
                            break
            else:
                vis_indices = set(range(len(capsule_slots)))
            # Row partitioning (locked across progressive group so row 1 never shifts when row 2 or group_boxes appears)
            n_s = len(capsule_slots)
            rows_cfg = glock.get('rows_layout') or b.get('rows_layout')
            if isinstance(rows_cfg, list) and rows_cfg and all(isinstance(v, int) and v > 0 for v in rows_cfg) and sum(rows_cfg) == n_s:
                row_counts = list(rows_cfg)
            elif n_s <= 3:
                row_counts = [n_s]
            elif n_s == 4:
                row_counts = [2, 2]
            elif n_s == 5:
                row_counts = [3, 2]
            elif n_s == 6:
                row_counts = [4, 2] if has_group_boxes else [3, 3]
            else:
                top_n = math.ceil(n_s / 2)
                row_counts = [top_n, n_s - top_n]
            band_top = cy + 44.0
            band_bot = cy + nh - (64.0 if has_footer else 26.0)
            n_rows = len(row_counts)
            pill_h = 38.0
            row_gap = min(38.0, max(16.0, (band_bot - band_top - n_rows * pill_h) / max(1, n_rows)))
            total_rows_h = n_rows * pill_h + (n_rows - 1) * row_gap
            start_ry = band_top + max(0.0, (band_bot - band_top - total_rows_h) * 0.45)
            row_bboxes = {}
            cur_slot = 0
            for r_i, cnt in enumerate(row_counts):
                row_slots = list(range(cur_slot, cur_slot + cnt))
                cur_slot += cnt
                max_len = max((len(capsule_slots[idx_s]) for idx_s in row_slots), default=4)
                cap_sz = 19 if (cnt >= 4 or max_len >= 6) else 20
                cap_w = min((nw - 64.0 - (cnt - 1) * 18.0) / max(1, cnt), max(116.0, max_len * (cap_sz + 1.5) + 34.0))
                col_gap = min(36.0, max(16.0, (nw - 64.0 - cnt * cap_w) / max(1, cnt + 1)))
                row_total_w = cnt * cap_w + (cnt - 1) * col_gap
                rx0 = cx + (nw - row_total_w) / 2.0
                ry = start_ry + r_i * (pill_h + row_gap)
                row_bboxes[r_i + 1] = (rx0 - 10.0, ry - 7.0, row_total_w + 20.0, pill_h + 14.0)
                for c_i, idx_s in enumerate(row_slots):
                    if idx_s not in vis_indices:
                        continue
                    c_txt = capsule_slots[idx_s]
                    px = rx0 + c_i * (cap_w + col_gap)
                    cap_sh = slide.Shapes.AddShape(5, px, ry, cap_w, pill_h)
                    cap_sh.Name = f'板子｜特质胶囊｜{idx_s + 1}'
                    cap_sh.Fill.Visible = -1
                    cap_sh.Fill.ForeColor.RGB = 0xE6F4FE if r_i % 2 == 0 else 0xEAF8EC  # warm cream-gold / soft sage
                    cap_sh.Line.Visible = -1
                    cap_sh.Line.ForeColor.RGB = 0x5CADF2 if r_i % 2 == 0 else 0x6DBB72
                    cap_sh.Line.Weight = 1.2
                    set_text_box(cap_sh, c_txt, font=DEFINITION_FACE, size=cap_sz, line=round(cap_sz * 1.25, 1), align=2, color=DARK, anchor=3)
            # Optional dashed grouping boxes around rows (e.g. [{"row": 1, "color": "orange"}, {"row": 2, "color": "green"}])
            grp_colors = {'orange': 0x2F82EE, 'green': 0x42BD75, 'blue': 0xF4A548}
            for g_idx, g_spec in enumerate(b.get('group_boxes') or [], 1):
                if not isinstance(g_spec, dict):
                    continue
                r_no = int(g_spec.get('row', g_idx))
                if r_no not in row_bboxes:
                    continue
                gx, gy, gw, gh = row_bboxes[r_no]
                g_box = slide.Shapes.AddShape(1, gx, gy, gw, gh)
                g_box.Name = f'板子｜分组虚线框｜{g_idx}'
                g_box.Fill.Visible = 0
                g_box.Line.Visible = -1
                g_box.Line.ForeColor.RGB = grp_colors.get(g_spec.get('color', 'orange'), 0x2F82EE)
                g_box.Line.Weight = 1.5
                try:
                    g_box.Line.DashStyle = 4
                except Exception:
                    pass
            if b.get('footer'):
                ft_txt = str(b['footer']).strip()
                ft_sh = slide.Shapes.AddTextbox(1, cx + 32.0, cy + nh - 54.0, nw - 64.0, 36.0)
                ft_sh.Name = '板子｜人物底评'
                fsz = 21 if len(ft_txt) <= 18 else 19
                set_text_box(ft_sh, ft_txt, font=DEFINITION_FACE, size=fsz, line=round(fsz * 1.3, 1), align=2, color=RED, anchor=3, bold=-1)
        else:
            if '_stack_rect' in b:
                cx, cy, nw, nh = b['_stack_rect']
            elif is_bottom:
                cx, nw, nh = 200.0, 560.0, 74.0
                cy = _by(366.0, nh)
            else:
                cx, cy, nw, nh = 170.0, 204.0, 620.0, 118.0
            border.Name = '板子｜人物底板'
            set_geometry(border, cx, cy, nw, nh)
            name_txt = b.get('name', '')
            pill_w = max(104.0, len(name_txt) * 20.0 + 34.0)
            if pill is not None:
                pill.Name = '板子｜人物胶囊'
                pill.TextFrame.TextRange.Text = normalize(name_txt)
                set_geometry(pill, cx + 22.0, cy + (nh - 36.0) / 2, pill_w, 36.0)
                pill.TextFrame2.WordWrap = 0
                pill.TextFrame2.TextRange.Font.Size = 20
                pill.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
                pill.TextFrame2.VerticalAnchor = 3
            if b.get('text'):
                tb = slide.Shapes.AddTextbox(1, cx + pill_w + 38.0, cy + 8.0, nw - pill_w - 56.0, nh - 16.0)
                tb.Name = '板子｜人物评价'
                eval_txt = b['text']
                tsz = 23 if len(eval_txt) <= 16 else (20 if len(eval_txt) <= 30 else 18)
                set_text_box(tb, eval_txt, font=DEFINITION_FACE, size=tsz, line=round(tsz * 1.35, 1), align=1, color=RED, anchor=3)

    elif btype in ('definitions', 'blue_dashed'):
        # item02 = P3 ID 16 (道理板·蓝色虚线 / 品读释义小板)
        raw_card = clone_preinjected(slide, 'M', 3, 16, fallback_deck=material, fallback_paste=paste)
        if raw_card.Type == 6:
            parts = list(raw_card.Ungroup())
            card = parts[0]
            for extra in parts[1:]:
                extra.Delete()
        else:
            card = raw_card
        card.Name = '板子｜蓝虚线板'
        if is_bottom:
            cx, nw, nh = 108.0, 744.0, 118.0
            cy = _by(356.0, nh)
        else:
            cx, cy, nw, nh = 136.0, 174.0, 688.0, 196.0
        set_geometry(card, cx, cy, nw, nh)
        if b.get('items'):
            items = b['items']
            norm_items = [d if d.rstrip('”’」』）').endswith(('。', '？', '！')) else d + '。' for d in items]
            body_str = '\r'.join(norm_items)
            indent_val, font_face = 0, DEFINITION_FACE
        else:
            body_str = b.get('text', '')
            indent_val = 42 if len(body_str) > 24 else 0
            font_face = DEFINITION_FACE
        if glock.get('font_size') is not None:
            dsz = float(glock['font_size'])
            use_align = int(glock.get('align', 1))
            use_indent = float(glock.get('indent', indent_val))
            set_text_box(card, body_str, font=font_face, size=dsz, line=round(dsz * 1.42, 1), align=use_align, indent=use_indent, anchor=3)
            card.TextFrame2.MarginLeft = card.TextFrame2.MarginRight = 20
            card.TextFrame2.MarginTop = card.TextFrame2.MarginBottom = 10
        else:
            for dsz in (22, 20, 18.5, 17, 15.5, 14):
                set_text_box(card, body_str, font=font_face, size=dsz, line=round(dsz * 1.42, 1), align=1, indent=indent_val, anchor=3)
                card.TextFrame2.MarginLeft = card.TextFrame2.MarginRight = 20
                card.TextFrame2.MarginTop = card.TextFrame2.MarginBottom = 10
                if not body_str or (ink_height(card) <= nh - 16):
                    break
            if body_str and not b.get('items') and '\r' not in normalize(body_str) and len(native_lines(card)) <= 1:
                set_text_box(card, body_str, font=font_face, size=dsz, line=round(dsz * 1.42, 1), align=2, indent=0, anchor=3)
                card.TextFrame2.MarginLeft = card.TextFrame2.MarginRight = 20
                card.TextFrame2.MarginTop = card.TextFrame2.MarginBottom = 10

    elif btype == 'question_bar':
        # item03 = P4 ID 15 (提问横条)
        q = clone_preinjected(slide, 'M', 4, 15, fallback_deck=material, fallback_paste=paste)
        q.Name = '板子｜提问横条'
        q_txt = b.get('question') or b.get('text', '')
        cy = _by(378.0, 62.0) if is_bottom else 228.0
        set_geometry(q, 130.0, cy, 700.0, 62.0)
        _style_question_bar(q, q_txt)

    elif btype == 'reading_task':
        # item04 = P4 ID 14 (朗读任务板 / 思考板)
        q = clone_preinjected(slide, 'M', 4, 14, fallback_deck=material, fallback_paste=paste)
        q.Name = '板子｜朗读任务板'
        default_lbl = '读一读：' if raw_kind in ('item04', 'reading_task') else '想一想：'
        q_label = b.get('prompt_title') or b.get('title') or default_lbl
        q_text = normalize(b.get('question') or b.get('text', ''))
        if is_bottom:
            qh = 130.0
            qy = _by(348.0, qh)
        else:
            qy, qh = 174.0, 185.0
        set_geometry(q, 130.0, qy, 700.0, qh)
        text_items = [sh for sh in walk_text_shapes(q) if words(sh).strip()]
        if len(text_items) >= 2:
            text_items[0].TextFrame.TextRange.Text = q_label
            text_items[0].TextFrame2.WordWrap = 0
            set_geometry(text_items[0], 176.0, qy + (16.0 if is_bottom else 28.0), 220.0, 36.0)
            text_items[0].TextFrame2.TextRange.Font.Size = 22 if is_bottom else 24
            qsz = (20 if is_bottom else 24) if len(q_text) <= 22 else (18 if is_bottom else 22)
            set_geometry(text_items[1], 176.0, qy + (54.0 if is_bottom else 72.0), 604.0, qh - (62.0 if is_bottom else 84.0))
            set_text_box(text_items[1], q_text, font=BODY, size=qsz, line=round(qsz * 1.42, 1), align=1, indent=0, color=DARK, anchor=1)
        else:
            set_group_text(q, f'{q_label}\r{q_text}')

    elif btype == 'moral':
        # item05 = P4 IDs 17 (polygon) + 4 (text with 道理：)
        bg = clone_preinjected(slide, 'M', 4, 17, fallback_deck=material, fallback_paste=paste)
        bg.Name = '板子｜道理底板'
        tb = clone_preinjected(slide, 'M', 4, 4, fallback_deck=material, fallback_paste=paste)
        tb.Name = '板子｜道理正文'
        if is_bottom:
            bx, bw, bh = 120.0, 720.0, 116.0
            by = _by(358.0, bh)
        else:
            bx, by, bw, bh = 136.0, 174.0, 688.0, 190.0
        set_geometry(bg, bx, by, bw, bh)
        set_geometry(tb, bx + 28.0, by + 12.0, bw - 56.0, bh - 22.0)
        label_txt = b.get('label', '道理：')
        msz = 20 if is_bottom else 23
        set_text_box(tb, f'{label_txt}\r{b.get("text", "")}', font=BODY, size=msz, line=round(msz * 1.45, 1), align=1, indent=msz * 2, anchor=3)
        p1 = tb.TextFrame2.TextRange.Paragraphs.Item(1)
        p1.ParagraphFormat.FirstLineIndent = 0
        p1.Font.Fill.ForeColor.RGB = RED

    elif btype == 'title_note':
        # item06 = P5 IDs 15, 6, 7 (题目备注标签)
        place_title_note(slide, material, b, default_pos=(310.0, _by(382.0, 54.0)) if is_bottom else (310.0, 226.0))

    elif btype == 'idiom':
        # item07 = P5 IDs 11 (orange dashed rounded rect) + 19 (text)
        card = clone_preinjected(slide, 'M', 5, 11, fallback_deck=material, fallback_paste=paste)
        tb = clone_preinjected(slide, 'M', 5, 19, fallback_deck=material, fallback_paste=paste)
        card.Name, tb.Name = '板子｜成语底板', '板子｜成语正文'
        if is_bottom:
            bx, bw, bh = 116.0, 728.0, 122.0
            by = _by(354.0, bh)
        else:
            bx, by, bw, bh = 120.0, 172.0, 720.0, 206.0
        set_geometry(card, bx, by, bw, bh)
        set_geometry(tb, bx + 28.0, by + 14.0, bw - 56.0, bh - 28.0)
        lines = []
        if b.get('title'):
            lines.append(b['title'])
        if b.get('items'):
            lines.extend(b['items'])
        elif b.get('text'):
            lines.append(b['text'])
        body_str = '\r'.join(lines)
        if glock.get('font_size') is not None:
            isz = float(glock['font_size'])
            use_align = int(glock.get('align', 1))
            set_text_box(tb, body_str, font=DEFINITION_FACE, size=isz, line=round(isz * 1.45, 1), align=use_align, indent=0, color=DARK, anchor=3)
        else:
            for isz in (24, 22, 20, 18):
                set_text_box(tb, body_str, font=DEFINITION_FACE, size=isz, line=round(isz * 1.45, 1), align=1, indent=0, color=DARK, anchor=3)
                if ink_height(tb) <= bh - 24:
                    break
            if body_str and not b.get('title') and not b.get('items') and '\r' not in normalize(body_str) and len(native_lines(tb)) <= 1:
                set_text_box(tb, body_str, font=DEFINITION_FACE, size=isz, line=round(isz * 1.45, 1), align=2, indent=0, color=DARK, anchor=3)
        if b.get('title'):
            p1 = tb.TextFrame2.TextRange.Paragraphs.Item(1)
            p1.Font.Fill.ForeColor.RGB = RED
            p1.Font.Bold = -1

    elif btype == 'syntax':
        # item08 = P6 IDs 8, 12, 13 (句式讲解板)
        target = (220.0, _by(338.0, 152.0), 520.0, 152.0) if is_bottom else (230.0, 146.0, 500.0, 270.0)
        place_syntax_card(slide, material, b, box=target)

    elif btype == 'allusion':
        # item09 = P7 IDs 4 (rounded card) + 5 (group with ID 8 title, ID 7 典故, ID 6 寓意)
        bg = clone_preinjected(slide, 'M', 7, 4, fallback_deck=material, fallback_paste=paste)
        grp = clone_preinjected(slide, 'M', 7, 5, fallback_deck=material, fallback_paste=paste)
        bg.Name = '板子｜典故底板'
        if is_bottom:
            bx, bw, bh = 120.0, 720.0, 152.0
            by = _by(336.0, bh)
        else:
            bx, by, bw, bh = 129.0, 156.0, 702.0, 236.0
        set_geometry(bg, bx, by, bw, bh)
        parts = list(grp.Ungroup()) if grp.Type == 6 else [grp]
        # Native children order in Group 4: [寓意 (id=6), 典故 (id=7), 标题 (id=8)]
        title_txt = b.get('title', '')
        story_txt = b.get('allusion') or b.get('story', '')
        if story_txt and not story_txt.startswith('典故：'):
            story_txt = f'典故：{story_txt}'
        moral_txt = b.get('meaning') or b.get('moral') or b.get('text', '')
        if moral_txt and not moral_txt.startswith('寓意：'):
            moral_txt = f'寓意：{moral_txt}'
        if len(parts) >= 3:
            moral_sh, story_sh, title_sh = parts[0], parts[1], parts[2]
            title_sh.Name, story_sh.Name, moral_sh.Name = '板子｜典故标题', '板子｜典故内容', '板子｜寓意内容'
            tsz = 26 if is_bottom else 30
            bsz = 19 if is_bottom else 23
            set_geometry(title_sh, bx + 40.0, by + 12.0, bw - 80.0, 38.0)
            set_text_box(title_sh, title_txt, font=BODY, size=tsz, line=round(tsz * 1.25, 1), align=2, color=RED, anchor=3, bold=-1)
            set_geometry(story_sh, bx + 32.0, by + (52.0 if is_bottom else 64.0), bw - 64.0, 44.0 if is_bottom else 72.0)
            set_text_box(story_sh, story_txt, font=BODY, size=bsz, line=round(bsz * 1.38, 1), align=1, color=DARK, anchor=1)
            set_geometry(moral_sh, bx + 32.0, by + (98.0 if is_bottom else 142.0), bw - 64.0, 46.0 if is_bottom else 80.0)
            set_text_box(moral_sh, moral_txt, font=BODY, size=bsz, line=round(bsz * 1.38, 1), align=1, color=DARK, anchor=1)

    elif btype == 'pin_moral':
        # item10 = P8 ID 17 (thumbtack + shadow + light-green paper + text)
        # Preserve native un-squashed proportions and bound text strictly inside paper!
        raw_grp = clone_preinjected(slide, 'M', 8, 17, fallback_deck=material, fallback_paste=paste)
        outer_parts = list(raw_grp.Ungroup()) if raw_grp.Type == 6 else [raw_grp]
        paper_grp = next((p for p in outer_parts if p.Type == 6), outer_parts[0])
        txt_sh = next((p for p in outer_parts if p.HasTextFrame), None)
        px = 156.0
        if is_bottom or b.get('pos') == 'bottom':
            pw, ph = 648.0, 154.0
            py = _by(342.0, ph)
            inner_x, inner_y, inner_w, inner_h = px + 42.0, py + 24.0, pw - 70.0, ph - 36.0
            sz_choices = (20, 18.5, 17, 15.5)
        else:
            py, pw, ph = 176.0, 648.0, 198.0
            inner_x, inner_y, inner_w, inner_h = px + 44.0, py + 34.0, pw - 74.0, ph - 50.0
            sz_choices = (23, 22, 20, 18.5, 17)
        paper_grp.Name = '板子｜图钉纸片'
        set_geometry(paper_grp, px, py, pw, ph)
        if txt_sh is None:
            txt_sh = slide.Shapes.AddTextbox(1, inner_x, inner_y, inner_w, inner_h)
        txt_sh.Name = '板子｜图钉道理正文'
        set_geometry(txt_sh, inner_x, inner_y, inner_w, inner_h)
        label_txt = b.get('label', '道理：')
        body_txt = b.get('text', '')
        full_pin = f'{label_txt}\r{body_txt}' if label_txt else body_txt
        pin_is_bottom = bool(is_bottom or b.get('pos') == 'bottom')
        if glock.get('font_size') is not None:
            psz = float(glock['font_size'])
            set_text_box(txt_sh, full_pin, font=BODY, size=psz, line=round(psz * 1.40, 1), align=1, indent=psz * 2, color=DARK, anchor=1)
            if label_txt:
                p1 = txt_sh.TextFrame2.TextRange.Paragraphs.Item(1)
                p1.ParagraphFormat.FirstLineIndent = 0
                p1.Font.Name = p1.Font.NameFarEast = BODY
                p1.Font.Size = psz + 1
                p1.Font.Fill.ForeColor.RGB = RED
        else:
            for psz in sz_choices:
                set_text_box(txt_sh, full_pin, font=BODY, size=psz, line=round(psz * 1.40, 1), align=1, indent=psz * 2, color=DARK, anchor=1)
                if label_txt:
                    p1 = txt_sh.TextFrame2.TextRange.Paragraphs.Item(1)
                    p1.ParagraphFormat.FirstLineIndent = 0
                    p1.Font.Name = p1.Font.NameFarEast = BODY
                    p1.Font.Size = psz + 1
                    p1.Font.Fill.ForeColor.RGB = RED  # Matches new 2026-12-04 template item10 native text style
                if ink_height(txt_sh) <= inner_h:
                    break
        if not pin_is_bottom and ink_height(txt_sh) < inner_h * 0.55:
            txt_sh.TextFrame2.VerticalAnchor = 3

    elif btype == 'focus_note':
        # item36 = P5 ID 10 (非翻译解释板／点题板): keep top-left icon original aspect ratio, resize frames + text
        raw_grp = clone_preinjected(slide, 'M', 5, 10, fallback_deck=material, fallback_paste=paste)
        outer = list(raw_grp.Ungroup()) if raw_grp.Type == 6 else [raw_grp]
        bg_grp = next((p for p in outer if p.Type == 6), outer[0])
        txt_sh = next((p for p in outer if p.HasTextFrame), None)
        bg_parts = list(bg_grp.Ungroup()) if bg_grp.Type == 6 else [bg_grp]
        card_grp = next((p for p in bg_parts if p.Type == 6), bg_parts[0])
        icon_pic = next((p for p in bg_parts if p.Type != 6), None)
        if is_bottom:
            bx, bw, bh = 136.0, 688.0, 86.0
            by = _by(366.0, bh)
        else:
            bx, by, bw, bh = 156.0, 212.0, 648.0, 102.0
        card_grp.Name = '板子｜点题底板'
        set_geometry(card_grp, bx + 16.0, by + 12.0, bw - 16.0, bh - 12.0)
        if icon_pic is not None:
            icon_pic.Name = '板子｜点题图标'
            iw, ih = icon_pic.Width, icon_pic.Height
            set_geometry(icon_pic, bx, by, iw, ih)
        if txt_sh is None:
            txt_sh = slide.Shapes.AddTextbox(1, bx + 76.0, by + 18.0, bw - 96.0, bh - 24.0)
        txt_sh.Name = '板子｜点题正文'
        body_txt = b.get('text', '')
        norm_body = normalize(body_txt)
        sym_x, sym_w = bx + 64.0, bw - 112.0  # centered on card [bx+16, bx+bw] while clearing top-left icon
        ml_x, ml_w = bx + 76.0, bw - 96.0
        if glock.get('font_size') is not None:
            fsz = float(glock['font_size'])
            use_align = int(glock.get('align', 1))
            if use_align == 2:
                set_geometry(txt_sh, sym_x, by + 18.0, sym_w, bh - 24.0)
            else:
                set_geometry(txt_sh, ml_x, by + 18.0, ml_w, bh - 24.0)
            set_text_box(txt_sh, body_txt, font=DEFINITION_FACE, size=fsz, line=round(fsz * 1.40, 1),
                         align=use_align, indent=0, color=DARK, anchor=3)
        else:
            placed_single = False
            if norm_body and '\r' not in norm_body:
                set_geometry(txt_sh, sym_x, by + 18.0, sym_w, bh - 24.0)
                for fsz in (22, 20, 18.5):
                    set_text_box(txt_sh, body_txt, font=DEFINITION_FACE, size=fsz, line=round(fsz * 1.40, 1),
                                 align=2, indent=0, color=DARK, anchor=3)
                    if len(native_lines(txt_sh)) <= 1 and ink_height(txt_sh) <= bh - 24.0:
                        placed_single = True
                        break
            if not placed_single:
                set_geometry(txt_sh, ml_x, by + 18.0, ml_w, bh - 24.0)
                for fsz in (22, 20, 18.5, 17):
                    set_text_box(txt_sh, body_txt, font=DEFINITION_FACE, size=fsz, line=round(fsz * 1.40, 1),
                                 align=1, indent=0, color=DARK, anchor=3)
                    if ink_height(txt_sh) <= bh - 24.0:
                        break
                if norm_body and '\r' not in norm_body and len(native_lines(txt_sh)) <= 1:
                    set_text_box(txt_sh, body_txt, font=DEFINITION_FACE, size=fsz, line=round(fsz * 1.40, 1),
                                 align=2, indent=0, color=DARK, anchor=3)

    elif btype == 'reading_frame':
        # item37 = P6 ID 16 (全文通读·虚线框)
        rect = b.get('box') or (120.0, 140.0, 720.0, 220.0)
        fr = clone_preinjected(slide, 'M', 6, 16, fallback_deck=material, fallback_paste=paste)
        fr.Name = '板子｜通读虚线框'
        set_geometry(fr, *[float(v) for v in rect])

    elif btype == 'sentence_gloss':
        # item11 = P8 ID 8 (句子释义标签)
        rect = (210.0, _by(382.0, 46.0), 540.0, 46.0) if is_bottom else (210.0, 224.0, 540.0, 52.0)
        place_translation_tag(slide, material, b, default_rect=rect, name='板子｜句子释义')

    elif btype == 'sequence_card':
        # item26 = P9 IDs 19, 23, 24..26 (空间顺序·整套)
        cards = b.get('cards') or [b]
        place_sequence_cards(slide, material, cards, default_y=_by(338.0, 146.0) if is_bottom else 160.0)


def _compute_table_layout(all_rows, has_headers, tw, *, has_bottom=False, has_tag=False):
    """Compute locked column weights, font size, header/row heights, and optically centered box."""
    n_rows = max(1, len(all_rows))
    n_cols = max((len(r) for r in all_rows), default=1)
    n_data = max(1, n_rows - (1 if has_headers else 0))

    def _cell_longest_line(val):
        lines = str(val).replace('\r\n', '\n').replace('\r', '\n').split('\n')
        return max((len(ln) for ln in lines), default=0)

    col_max_lines = []
    col_weights = []
    for c in range(n_cols):
        max_len = max((_cell_longest_line(r[c]) if c < len(r) else 2) for r in all_rows)
        col_max_lines.append(max_len)
        col_weights.append(max(3.5, min(26.0, float(max_len) + 1.5)))
    max_cell_chars = max((len(str(cell)) for r in all_rows for cell in r), default=0)
    if n_rows >= 6 or max_cell_chars > 36:
        cell_sz = 18
    elif n_rows == 5 or max_cell_chars > 24:
        cell_sz = 20
    else:
        cell_sz = 22
    # Prevent short label/header columns (<=6 chars/line) from orphan-wrapping like "屠户态/度"
    # when paired with a wider multi-line description column.
    if n_cols >= 2:
        total_wt = sum(col_weights)
        est_widths = [tw * (w / total_wt) for w in col_weights]
        min_req = []
        for c, max_len in enumerate(col_max_lines):
            if 1 <= max_len <= 6:
                min_req.append(max_len * (cell_sz * 1.06) + 28.0)
            else:
                min_req.append(64.0)
        if sum(min_req) <= tw:
            locked_total = 0.0
            flex_wt = 0.0
            for c in range(n_cols):
                if est_widths[c] < min_req[c]:
                    est_widths[c] = min_req[c]
                    locked_total += min_req[c]
                else:
                    flex_wt += col_weights[c]
            if locked_total > 0.0 and flex_wt > 0.0:
                rem = max(0.0, tw - locked_total)
                for c in range(n_cols):
                    if col_max_lines[c] > 6 or est_widths[c] > min_req[c]:
                        est_widths[c] = rem * (col_weights[c] / flex_wt)
                scale = sum(col_weights) / max(1.0, sum(est_widths))
                col_weights = [round(w * scale, 4) for w in est_widths]
    hdr_h = (52.0 if cell_sz >= 21 else (48.0 if cell_sz >= 20 else 44.0)) if has_headers else 0.0
    if has_bottom:
        band_top = 128.0 if has_tag else 102.0
        band_bot = 338.0
        max_inner_h = 200.0
    elif has_tag:
        band_top = 134.0
        band_bot = 466.0
        max_inner_h = 290.0
    else:
        band_top = 98.0
        band_bot = 466.0
        max_inner_h = 316.0

    avail_data_h = max(38.0, max_inner_h - hdr_h)
    row_h = max(38.0, min(72.0, avail_data_h / n_data))
    total_wt = sum(col_weights)
    max_est_lines = 1
    data_rows = all_rows[1:] if has_headers else all_rows
    for r in data_rows:
        for c in range(n_cols):
            val = str(r[c]) if c < len(r) else ''
            if not val:
                continue
            cw_pt = max(60.0, tw * (col_weights[c] / total_wt) - 24.0)
            est_lines = 0
            for para in val.replace('\r\n', '\n').replace('\r', '\n').split('\n'):
                est_lines += max(1, math.ceil(len(para) * (cell_sz * 1.02) / cw_pt))
            max_est_lines = max(max_est_lines, est_lines)
    if max_est_lines > 1:
        row_h = min(avail_data_h / n_data, max(row_h, max_est_lines * cell_sz * 1.42 + 16.0))
    final_tbl_h = hdr_h + n_data * row_h
    band_mid = (band_top + band_bot) / 2.0
    top_y = max(band_top + 14.0, min(band_bot - 14.0 - final_tbl_h, band_mid - final_tbl_h / 2.0))
    return col_weights, cell_sz, hdr_h, row_h, top_y, final_tbl_h


def place_native_table(slide, spec, box=(134.0, 148.0, 684.0, 268.0), table_lock=None):
    """Create a framed olive-sage rounded card wrapping a pure-white hairline native PowerPoint table (Style 01)."""
    if not spec:
        return None
    headers = spec.get('headers') or []
    rows = spec.get('rows') or []
    all_rows = ([headers] if headers else []) + rows
    require(all_rows and all_rows[0], 'table 需要非空 rows')
    n_rows = len(all_rows)
    n_cols = max(len(r) for r in all_rows)
    has_headers = bool(headers)
    tx, ty, tw, th = box
    if isinstance(spec.get('box'), (list, tuple)) and len(spec['box']) == 4:
        tx, ty, tw, th = [float(v) for v in spec['box']]

    tlock = table_lock if isinstance(table_lock, dict) else {}
    if tlock.get('col_weights') and len(tlock['col_weights']) >= n_cols:
        col_weights = list(tlock['col_weights'][:n_cols])
        cell_sz = int(tlock['cell_sz'])
        hdr_h = float(tlock.get('hdr_h', 52.0 if has_headers else 0.0)) if has_headers else 0.0
        row_h = float(tlock['row_h'])
        cur_tbl_h = hdr_h + len(rows) * row_h
    else:
        col_weights, cell_sz, hdr_h, row_h, _, _ = _compute_table_layout(all_rows, has_headers, tw)
        n_data = max(1, n_rows - (1 if has_headers else 0))
        if n_data * row_h + hdr_h > th:
            row_h = max(34.0, (th - hdr_h) / n_data)
        cur_tbl_h = hdr_h + len(rows) * row_h if has_headers else n_rows * row_h

    # Palette (Style 01: olive-sage rounded frame + pure white hairline native table, no zebra striping)
    C_GREEN_LIGHT = 0xE3F4ED  # BGR for #EDF4E3
    C_GREEN_TINT = 0xF0FAF6   # BGR for #F6FAF0
    C_GREEN_LINE = 0xBCD3C8   # BGR for #C8D3BC
    C_GREEN_FRAME = 0xA7C7B9  # BGR for #B9C7A7
    C_OLIVE = 0x376971        # BGR for #716937
    C_WHITE = 0xFFFFFF

    pad = 14.0
    _add_styled_rounded_rect(
        slide, tx - pad, ty - pad, tw + 2 * pad, cur_tbl_h + 2 * pad,
        fill=C_GREEN_LIGHT, line_color=C_GREEN_FRAME, line_weight=1.75,
        adj=0.042, shadow=True, shadow_transparency=0.87, name='表格｜外框',
    )

    tbl_sh = slide.Shapes.AddTable(n_rows, n_cols, tx, ty, tw, cur_tbl_h)
    tbl_sh.Name = '课件｜原生表格'
    tbl = tbl_sh.Table
    _clear_table_style(tbl)

    total_wt = sum(col_weights)
    for c in range(n_cols):
        tbl.Columns.Item(c + 1).Width = tw * (col_weights[c] / total_wt)

    hl_rows = spec.get('highlight_rows') or ([spec['highlight_row']] if spec.get('highlight_row') else [])
    hl_set = set(hl_rows)  # 1-based data row indices (excluding header if headers is provided)

    raw_hl_col = spec.get('highlight_col')
    if isinstance(raw_hl_col, int):
        hl_cols = {raw_hl_col}
    elif isinstance(raw_hl_col, (list, tuple, set)):
        hl_cols = {int(v) for v in raw_hl_col}
    elif n_cols == 2:
        hl_cols = {2} if col_weights[0] > col_weights[1] else {1}
    elif n_cols >= 3:
        hl_cols = {2} if col_weights[1] <= 9.5 else {1}
    else:
        hl_cols = {1}

    quote_hdr_kw = ('原文', '原句', '诗句', '文句', '名句', '例句')
    hdr_sz = max(18, cell_sz - 1)
    for r_idx, row_vals in enumerate(all_rows, 1):
        is_hdr = bool(has_headers and r_idx == 1)
        tbl.Rows.Item(r_idx).Height = hdr_h if is_hdr else row_h
        data_idx = (r_idx - 1) if has_headers else r_idx
        is_hl = (not is_hdr) and (data_idx in hl_set)
        for c_idx in range(1, n_cols + 1):
            val = str(row_vals[c_idx - 1]) if c_idx - 1 < len(row_vals) else ''
            cell = tbl.Cell(r_idx, c_idx)
            sh = cell.Shape
            sh.Fill.Visible = -1
            sh.Fill.Solid()
            if is_hdr:
                sh.Fill.ForeColor.RGB = C_GREEN_LIGHT
            elif is_hl:
                sh.Fill.ForeColor.RGB = C_GREEN_TINT
            else:
                sh.Fill.ForeColor.RGB = C_WHITE
            for b_dir in (1, 2, 3, 4):
                try:
                    bd = cell.Borders.Item(b_dir)
                    bd.Visible = -1
                    if is_hdr and b_dir == 3:
                        bd.ForeColor.RGB = C_GREEN_FRAME
                        bd.Weight = 1.25
                    else:
                        bd.ForeColor.RGB = C_GREEN_LINE
                        bd.Weight = 0.75
                except Exception:
                    pass
            hdr_label = str(headers[c_idx - 1]) if (has_headers and c_idx - 1 < len(headers)) else ''
            is_quote_col = any(kw in hdr_label for kw in quote_hdr_kw) or any(q in val for q in ('“', '”', '「', '」'))
            is_short_col = (not is_hdr) and (col_weights[c_idx - 1] <= 8.5) and (not is_quote_col)
            if is_hdr:
                set_text_box(
                    sh, val, font='江城圆体 600W', size=hdr_sz,
                    line=round(hdr_sz * 1.32, 1), align=2, indent=0,
                    color=C_OLIVE, anchor=3, bold=-1,
                )
                sh.TextFrame2.MarginLeft = sh.TextFrame2.MarginRight = 10.0
                sh.TextFrame2.MarginTop = sh.TextFrame2.MarginBottom = 5.0
            else:
                is_hl_key = is_hl and (c_idx in hl_cols)
                cell_font = '江城圆体 600W' if is_hl_key else (BODY if is_quote_col else DEFINITION_FACE)
                set_text_box(
                    sh, val, font=cell_font, size=cell_sz,
                    line=round(cell_sz * 1.38, 1),
                    align=2 if is_short_col else 1, indent=0,
                    color=RED if is_hl_key else DARK,
                    anchor=3, bold=-1 if is_hl_key else 0,
                )
                if is_short_col:
                    sh.TextFrame2.MarginLeft = sh.TextFrame2.MarginRight = 10.0
                else:
                    sh.TextFrame2.MarginLeft = 26.0
                    sh.TextFrame2.MarginRight = 16.0
                sh.TextFrame2.MarginTop = sh.TextFrame2.MarginBottom = 5.0
    return tbl_sh


# Exact visual ink right-edge ratios (xMax / advanceWidth) measured from LXGWWenKaiGB-Regular.ttf
_INK_RIGHT_RATIO = {
    '》': 0.48, '）': 0.30, '。': 0.36, '，': 0.25, '、': 0.36,
    '；': 0.32, '：': 0.32, '！': 0.30, '？': 0.50, '”': 0.85,
    '’': 0.85, '」': 0.50, '』': 0.50,
}


def _visual_ink_right(sh):
    """Measure only each native line's last visible glyph. Cache relative to the shape."""
    txt = words(sh)
    if not txt.strip():
        return ink_box(sh)[2]
    key, left, _, _, _ = _layout_metrics(sh, txt)
    if key not in _INK_RIGHT_CACHE:
        char = characters(sh)
        ends = []
        for start, end in _native_line_spans(sh, txt, key):
            content = txt[start:end].rstrip()
            if content:
                g = char(*char_span(txt, start + len(content) - 1, 1))
                ends.append(g.BoundLeft + g.BoundWidth * _INK_RIGHT_RATIO.get(content[-1], 0.96))
        _INK_RIGHT_CACHE[key] = max(ends) - left
    return left + _INK_RIGHT_CACHE[key]


def align_citation_to_board(cite_sh, board_left, board_width, *, right_pad=42.0, body_sh=None, lock_to_frame=True):
    """Anchor '——选自《……》' strictly to the locked container frame right inner padding.
    Set lock_to_frame=False only when caller explicitly wants text-edge tracking.
    """
    mark = cite_sh.TextFrame2.TextRange
    cite_ink_r = _visual_ink_right(cite_sh)
    board_limit = board_left + board_width - right_pad
    target_right = board_limit
    if not lock_to_frame and body_sh is not None:
        try:
            body_ink_r = _visual_ink_right(body_sh)
            if body_ink_r > board_left + board_width * 0.50:
                target_right = min(board_limit, body_ink_r)
        except Exception:
            pass
    shift = target_right - cite_ink_r
    if mark.BoundLeft + shift < board_left + 16.0:
        shift = (board_left + 16.0) - mark.BoundLeft
    cite_sh.Left += shift


def place_frame_citation(cite_sh, frame_l, frame_t, frame_w, frame_h, *, right_pad=42.0, body_sh=None, border_inset=16.0, bottom_pad_override=None):
    """Anchor citation to fixed container inner right/bottom padding so flipping passages never jumps."""
    align_citation_to_board(cite_sh, frame_l, frame_w, right_pad=right_pad, body_sh=None, lock_to_frame=True)
    target_bot_gap = float(bottom_pad_override) if bottom_pad_override is not None else 34.0
    _, cite_ink_t, _, cite_ink_b = ink_box(cite_sh)
    desired_ink_b = (frame_t + frame_h - border_inset) - target_bot_gap
    shift_y = desired_ink_b - cite_ink_b
    if body_sh is not None:
        try:
            body_ink_b = ink_box(body_sh)[3]
            min_ink_t = body_ink_b + 10.0
            if cite_ink_t + shift_y < min_ink_t:
                shift_y = min_ink_t - cite_ink_t
        except Exception:
            pass
    cite_sh.Top += shift_y


def align_citation(cite_sh, body_sh, box_left, box_width):
    """Legacy wrapper: anchor citation to the board's right edge rather than floating with body text."""
    align_citation_to_board(cite_sh, box_left, box_width, right_pad=0.0)


def clean_placeholders(slide):
    for sh in list(slide.Shapes):
        try:
            if sh.Type == 14:  # msoPlaceholder
                txt = words(sh).strip() if sh.HasTextFrame else ''
                if not txt or txt.startswith(('单击此处添加', 'Click to add')) or txt == 'vv':
                    sh.Delete()
        except Exception:
            pass


def base_slide_source(level, spec):
    """Return (source_pptx_path, 1-based_page) used as the base slide for a given spec."""
    master = LEVEL_MASTERS[level]
    stype = spec['type']
    if stype == 'cover':
        return master, 1
    if stype == 'section':
        return master, 3
    if stype == 'fulltext':
        return LEVEL_MASTERS['L1'], 2
    if stype == 'reading':
        return master, 4
    if stype == 'study_split':
        return SHARED, CATEGORY_PAGE.get(spec.get('category'), 1)
    if stype == 'study_wide':
        return LEVEL_MASTERS['L3'], 11
    if stype in ('prompt', 'table', 'board'):
        return SHARED, 1
    if stype == 'appreciation':
        return LEVEL_MASTERS['L1'], 30
    if stype == 'summary':
        return SHARED, 16
    raise ValueError(f'不支持的页型：{stype}')


def _citation_marks_spec(spec, citation):
    """Build marks_spec for highlighting the citation textbox when highlight_citation is set."""
    hc = spec.get('highlight_citation')
    if not hc or not citation:
        return []
    if isinstance(hc, bool):
        return [citation]
    if isinstance(hc, str):
        return [hc.strip() or citation]
    if isinstance(hc, dict):
        item = dict(hc)
        item.setdefault('text', citation)
        return [item]
    return []


def resolve_reading_marks(level, spec):
    """Normalize reading-slide marks by level policy:
    - L1 / L2: ALWAYS use precise highlight brush ('brush') hugging exact sentence start..end;
    - L3: ALWAYS use precise orange dashed frame ('frame', auto big+small boxes for partial lines),
      preserving explicit multi-color brush only when a slide distinguishes multiple characters by color.
    """
    if 'focus' in spec and spec['focus']:
        f = spec['focus']
        item = dict(f) if isinstance(f, dict) else {'text': f}
        item['mode'] = 'frame' if level == 'L3' else 'brush'
        item.setdefault('color', spec.get('color', 'orange'))
        return [item]
    raw = spec.get('marks') or ([spec['highlight']] if spec.get('highlight') else [])
    if not raw:
        return []
    items = [dict(m) if isinstance(m, dict) else {'text': m} for m in raw]
    distinct_colors = {it.get('color', spec.get('color', 'orange')) for it in items}
    for it in items:
        it.setdefault('color', spec.get('color', 'orange'))
        if level in ('L1', 'L2'):
            it['mode'] = 'brush'
        else:
            # L3 defaults to dashed frame; keep explicit brush only for multi-color character contrast
            if not (it.get('mode') == 'brush' and len(distinct_colors) > 1):
                it['mode'] = 'frame'
    return items


def collect_slide_injections(plan, level):
    """Statically scan lesson_plan slides and return {slide_idx_1based: [(src_key, page, shape_id), ...]}."""
    result = {}

    def _add(bucket, key):
        if key not in bucket:
            bucket.append(key)

    def _add_callouts(bucket, spec_val):
        if not spec_val:
            return
        items = spec_val if isinstance(spec_val, list) else [spec_val]
        for it in items:
            style = 'orange_grad' if isinstance(it, str) else it.get('style', 'orange_grad')
            _add(bucket, ('M', 1, CALLOUT_ID.get(style, 15)))

    def _add_theme_tags(bucket, spec_val):
        if not spec_val:
            return
        items = spec_val if isinstance(spec_val, list) else [spec_val]
        for it in items:
            style = 'l1_orange' if isinstance(it, str) else (it.get('style') or 'l1_orange')
            if style in ('viewpoint_dashed', 'card_dashed'):
                continue
            for sid in HIERARCHY_TAG.get(style, [8]):
                _add(bucket, ('M', 9, sid))

    def _add_seq_cards(bucket, spec_val):
        if not spec_val:
            return
        for sid in (19, 23, 24):
            _add(bucket, ('M', 9, sid))

    def _add_title_note(bucket, spec_val):
        if not spec_val:
            return
        for sid in (15, 6, 7):
            _add(bucket, ('M', 5, sid))

    def _add_syntax(bucket):
        for sid in (8, 12, 13):
            _add(bucket, ('M', 6, sid))

    def _add_board(bucket, b):
        if not b:
            return
        if isinstance(b, list):
            for it in b:
                _add_board(bucket, it)
            return
        raw_kind = b.get('kind', 'character')
        btype = BOARD_KIND_MAP.get(raw_kind, raw_kind)
        if btype in ('badges', 'numbered_list'):
            return
        if btype == 'character':
            _add(bucket, ('M', 3, 7))
        elif btype in ('definitions', 'blue_dashed'):
            _add(bucket, ('M', 3, 16))
        elif btype == 'question_bar':
            _add(bucket, ('M', 4, 15))
        elif btype == 'reading_task':
            _add(bucket, ('M', 4, 14))
        elif btype == 'moral':
            _add(bucket, ('M', 4, 17))
            _add(bucket, ('M', 4, 4))
        elif btype == 'title_note':
            _add_title_note(bucket, b)
        elif btype == 'idiom':
            _add(bucket, ('M', 5, 11))
            _add(bucket, ('M', 5, 19))
        elif btype == 'syntax':
            _add_syntax(bucket)
        elif btype == 'allusion':
            _add(bucket, ('M', 7, 4))
            _add(bucket, ('M', 7, 5))
        elif btype == 'pin_moral':
            _add(bucket, ('M', 8, 17))
        elif btype == 'focus_note':
            _add(bucket, ('M', 5, 10))
        elif btype == 'reading_frame':
            _add(bucket, ('M', 6, 16))
        elif btype == 'sentence_gloss':
            _add(bucket, ('M', 8, 8))
        elif btype == 'sequence_card':
            _add_seq_cards(bucket, b)

    def _add_marks(bucket, marks_spec, has_frame_proto=False, default_color='orange'):
        if not marks_spec:
            return
        for m in marks_spec:
            if isinstance(m, str):
                mode, color = 'brush', default_color
            else:
                mode = m.get('mode', 'brush')
                color = m.get('color') or default_color
            if mode == 'frame':
                if not has_frame_proto:
                    _add(bucket, ('M', 6, 16))
            else:
                _add(bucket, ('M', 2, BRUSH_ID.get(color, 40)))

    ft_norm = ''
    for idx, spec in enumerate(plan.get('slides', []), 1):
        stype = spec['type']
        bucket = []
        if stype == 'fulltext':
            ft_norm = normalize('\r'.join(spec.get('paragraphs') or [])).strip()
            _add_marks(bucket, _citation_marks_spec(spec, spec.get('citation') or plan.get('book_citation', '') or '出处'), has_frame_proto=False)
            _add_title_note(bucket, spec.get('title_note'))
        elif stype == 'reading':
            marks_spec = resolve_reading_marks(level, spec)
            _add_marks(bucket, marks_spec, has_frame_proto=(level in READING_FRAME_ID))
            _add_marks(bucket, _citation_marks_spec(spec, spec.get('citation') or plan.get('book_citation', '') or '出处'), has_frame_proto=False)
            _add_title_note(bucket, spec.get('title_note'))
            if spec.get('focus_note'):
                _add(bucket, ('M', 5, 10))
            _add_theme_tags(bucket, spec.get('theme_tag'))
            _add_seq_cards(bucket, spec.get('sequence_cards'))
            _add_board(bucket, spec.get('board'))
            _add_callouts(bucket, spec.get('callouts') or spec.get('callout'))
        elif stype == 'study_split':
            marks_spec = spec.get('marks') or ([spec['highlight']] if spec.get('highlight') else [])
            _add_marks(bucket, marks_spec, has_frame_proto=False, default_color=spec.get('color') or 'orange')
            if spec.get('syntax'):
                _add_syntax(bucket)
            else:
                raw_defs = spec.get('definitions', [])
                line_cats = {}
                for i_d, item in enumerate(raw_defs):
                    if isinstance(item, dict) and item.get('category'):
                        line_cats[i_d] = item['category']
                if spec.get('category') and not line_cats and raw_defs:
                    line_cats[len(raw_defs) - 1] = spec['category']
                for cat_name in line_cats.values():
                    src_p = CATEGORY_PAGE.get(cat_name)
                    if src_p:
                        _add(bucket, ('S', src_p, 3))
            if spec.get('translation'):
                _add(bucket, ('M', 8, 8))
            _add_title_note(bucket, spec.get('title_note'))
            if spec.get('focus_note'):
                _add(bucket, ('M', 5, 10))
            _add_theme_tags(bucket, spec.get('theme_tag'))
            _add_callouts(bucket, spec.get('callouts') or spec.get('callout'))
        elif stype == 'study_wide':
            marks_spec = spec.get('marks') or ([spec['highlight']] if spec.get('highlight') else [])
            _add_marks(bucket, marks_spec, has_frame_proto=False, default_color=spec.get('color') or 'orange')
            if spec.get('translation'):
                _add(bucket, ('M', 8, 8))
            _add_title_note(bucket, spec.get('title_note'))
            if spec.get('focus_note'):
                _add(bucket, ('M', 5, 10))
            _add_theme_tags(bucket, spec.get('theme_tag'))
            _add_seq_cards(bucket, spec.get('sequence_cards'))
            _add_board(bucket, spec.get('board'))
            _add_callouts(bucket, spec.get('callouts') or spec.get('callout'))
        elif stype == 'prompt':
            kind = spec.get('prompt_kind', 'think')
            _add(bucket, ('M', 4, 15) if kind in ('bar', 'question_bar') else ('M', 4, 14))
            if spec.get('answer'):
                _add(bucket, ('M', 3, 16))
            _add_callouts(bucket, spec.get('callout'))
        elif stype == 'appreciation':
            app_full = '\r'.join(spec.get('paragraphs') or [])
            app_fulltext = bool(
                spec.get('no_frame')
                or spec.get('reuse_fulltext')
                or (ft_norm and normalize(app_full).strip() == ft_norm and not spec.get('require_green_frame'))
                or '通读' in str(spec.get('section', '') or '')
            )
            _add_marks(bucket, spec.get('marks', []), has_frame_proto=False, default_color=spec.get('color') or 'blue')
            if spec.get('translation'):
                _add(bucket, ('M', 8, 8))
            _add_title_note(bucket, spec.get('title_note'))
            if spec.get('focus_note'):
                _add(bucket, ('M', 5, 10))
            tt_spec = spec.get('theme_tag')
            if app_fulltext and isinstance(tt_spec, str):
                tt_spec = {'text': tt_spec, 'style': 'viewpoint_dashed'}
            _add_theme_tags(bucket, tt_spec)
            _add_seq_cards(bucket, spec.get('sequence_cards'))
            _add_board(bucket, spec.get('board'))
            _add_callouts(bucket, spec.get('callouts') or spec.get('callout'))
        elif stype == 'table':
            _add_theme_tags(bucket, spec.get('theme_tag'))
            _add_title_note(bucket, spec.get('title_note'))
            _add_board(bucket, spec.get('board'))
            _add_callouts(bucket, spec.get('callouts') or spec.get('callout'))
        elif stype == 'board':
            _add_theme_tags(bucket, spec.get('theme_tag'))
            _add_title_note(bucket, spec.get('title_note'))
            _add_seq_cards(bucket, spec.get('sequence_cards'))
            _add_board(bucket, spec.get('board'))
            _add_callouts(bucket, spec.get('callouts') or spec.get('callout'))
        if bucket:
            result[idx] = bucket
    return result


def compute_study_base_size(slides):
    """Compute a unified lesson-wide base font size for study_split / study_wide slides
    so adjacent slides of similar layout don't jump up and down in font size."""
    split_lens = [len(s.get('original', '')) for s in slides if s.get('type') == 'study_split' and s.get('original')]
    wide_lens = [len(s.get('original', '')) for s in slides if s.get('type') == 'study_wide' and s.get('original')]
    if split_lens:
        anchor = max(split_lens)
    elif wide_lens:
        anchor = max(wide_lens)
    else:
        return None
    if anchor <= 38:
        return 28.0
    if anchor <= 65:
        return 26.0
    if anchor <= 75:
        return 23.0
    if anchor <= 105:
        return 20.0
    return 18.5


def _def_norm_texts(spec):
    """Build normalized right-column definition lines + inline category map for a study_split spec."""
    raw_defs = spec.get('definitions', [])
    category = spec.get('category')
    defs_texts = []
    line_cats = {}
    for i_d, item in enumerate(raw_defs):
        if isinstance(item, dict):
            t = item['text']
            if item.get('pinyin'):
                t = _inject_inline_pinyin(t, item['pinyin'])
            if item.get('category'):
                line_cats[i_d] = item['category']
        else:
            t = item
        t = normalize_pinyin_parens(t)
        defs_texts.append(t if t.rstrip('”’」』）').endswith(('。', '？', '！')) else t + '。')
    if category and not line_cats and defs_texts:
        line_cats[len(defs_texts) - 1] = category
    if spec.get('pinyin') and defs_texts:
        target_idx = max(0, min(len(defs_texts) - 1, spec.get('pinyin_line', len(defs_texts) - 1)))
        defs_texts[target_idx] = _inject_inline_pinyin(defs_texts[target_idx], spec['pinyin'])
    return defs_texts, line_cats


def resolve_continuity_groups(slides_spec):
    """Pure-Python pre-pass assigning deterministic continuity groups across progressive slides.

    Returns dict with keys:
      - split_def_group_by_idx: {slide_idx_0based: gid}
      - split_def_final: {gid: spec_of_fullest_slide}
      - board_group_by_idx: {slide_idx_0based: gid}
      - board_group_state: {gid: merged_final_state_dict}
      - table_group_by_idx: {slide_idx_0based: gid}
      - table_group_state: {gid: merged_final_table_dict}
      - theme_tag_max_len: {(section, style): int_max_len}
    """
    split_def_group_by_idx = {}
    split_def_members = {}
    board_group_by_idx = {}
    board_group_members = {}
    table_group_by_idx = {}
    table_group_members = {}
    theme_tag_max_len = {}

    def _is_def_prefix(prev_defs, cur_defs):
        if not prev_defs or len(cur_defs) < len(prev_defs):
            return False
        for a, b in zip(prev_defs, cur_defs):
            ta = a['text'] if isinstance(a, dict) else str(a)
            tb = b['text'] if isinstance(b, dict) else str(b)
            if ta != tb:
                return False
        return True

    auto_split_id = 0
    prev_split_idx = None
    prev_split_orig = None
    prev_split_defs = None
    prev_split_gid = None

    auto_board_id = 0
    prev_board_key = None
    prev_board_gid = None

    auto_table_id = 0
    prev_table_key = None
    prev_table_rows = None
    prev_table_gid = None

    ft_norm = ''
    for idx, spec in enumerate(slides_spec):
        stype = spec.get('type')
        if stype == 'fulltext':
            ft_norm = normalize('\r'.join(spec.get('paragraphs') or [])).strip()

        # Track section-wide theme_tag max length per (section, style)
        tt = spec.get('theme_tag')
        if tt and not isinstance(tt, list):
            sec_nm = str(spec.get('section') or '').strip()
            app_ft = (stype == 'appreciation') and bool(
                spec.get('no_frame') or spec.get('reuse_fulltext')
                or (ft_norm and normalize('\r'.join(spec.get('paragraphs') or [])).strip() == ft_norm and not spec.get('require_green_frame'))
            )
            default_st = 'viewpoint_dashed' if app_ft else 'l1_orange'
            if isinstance(tt, str):
                t_text, t_style = tt, default_st
            else:
                t_text, t_style = tt.get('text', ''), tt.get('style') or default_st
            if t_text:
                tk = (sec_nm, t_style)
                theme_tag_max_len[tk] = max(theme_tag_max_len.get(tk, 0), len(t_text))

        # 1. study_split right-column definition groups
        if stype == 'study_split' and not spec.get('syntax'):
            defs = spec.get('definitions') or []
            if defs:
                explicit_gid = spec.get('board_group_id')
                orig = spec.get('original', '')
                if explicit_gid:
                    gid = str(explicit_gid)
                elif (prev_split_idx == idx - 1 and orig == prev_split_orig and _is_def_prefix(prev_split_defs, defs)):
                    gid = prev_split_gid
                else:
                    auto_split_id += 1
                    gid = f'auto_split#{auto_split_id}'
                split_def_group_by_idx[idx] = gid
                split_def_members.setdefault(gid, []).append(spec)
                prev_split_idx, prev_split_orig, prev_split_defs, prev_split_gid = idx, orig, defs, gid
            else:
                prev_split_idx = None
        else:
            prev_split_idx = None

        # 2. progressive board groups (board / appreciation / study_wide)
        b = spec.get('board')
        if isinstance(b, dict):
            raw_kind = b.get('kind', 'character')
            btype = BOARD_KIND_MAP.get(raw_kind, raw_kind)
            slots_tup = tuple(_slot_key(x) for x in (b.get('slots') or []))
            if btype in ('badges', 'numbered_list') and slots_tup:
                ident = (stype, btype, slots_tup)
            else:
                ident = (stype, btype, str(b.get('name') or b.get('title') or ''), slots_tup)
            explicit_gid = spec.get('board_group_id')
            if explicit_gid:
                gid = str(explicit_gid)
            elif prev_board_key == ident:
                gid = prev_board_gid
            else:
                auto_board_id += 1
                gid = f'auto_board#{auto_board_id}'
            board_group_by_idx[idx] = gid
            board_group_members.setdefault(gid, []).append((spec, btype, b))
            prev_board_key, prev_board_gid = ident, gid
        else:
            prev_board_key = None

        # 3. progressive table groups
        if stype == 'table':
            t_spec = spec.get('table') or spec
            hdrs = tuple(str(x) for x in (t_spec.get('headers') or []))
            rows = t_spec.get('rows') or []
            explicit_gid = spec.get('board_group_id')
            is_prefix_chain = (
                prev_table_key == hdrs
                and prev_table_rows is not None
                and len(rows) >= len(prev_table_rows)
                and rows[:len(prev_table_rows)] == prev_table_rows
            )
            if explicit_gid:
                gid = str(explicit_gid)
            elif is_prefix_chain:
                gid = prev_table_gid
            else:
                auto_table_id += 1
                gid = f'auto_table#{auto_table_id}'
            table_group_by_idx[idx] = gid
            table_group_members.setdefault(gid, []).append((spec, t_spec))
            prev_table_key, prev_table_rows, prev_table_gid = hdrs, list(rows), gid
        else:
            prev_table_key, prev_table_rows = None, None

    split_def_final = {}
    for gid, members in split_def_members.items():
        split_def_final[gid] = max(members, key=lambda sp: len(sp.get('definitions') or []))

    board_group_state = {}
    for gid, members in board_group_members.items():
        _, btype, _ = members[0]
        if btype == 'character':
            all_slots = max((list(mb.get('slots') or mb.get('items') or []) for _, _, mb in members), key=len, default=[])
            has_footer = any(bool(mb.get('footer')) for _, _, mb in members)
            has_group_boxes = any(bool(mb.get('group_boxes')) for _, _, mb in members)
            rows_layout = next((list(mb['rows_layout']) for _, _, mb in members if isinstance(mb.get('rows_layout'), list)), None)
            board_group_state[gid] = {
                'btype': btype,
                'slots': [str(x).strip() for x in all_slots if str(x).strip()],
                'has_footer': has_footer,
                'has_group_boxes': has_group_boxes,
                'rows_layout': rows_layout,
            }
        elif btype == 'badges':
            all_slots = max((list(mb.get('slots') or mb.get('items') or []) for _, _, mb in members), key=len, default=[])
            board_group_state[gid] = {
                'btype': btype,
                'slots': [str(x).strip() for x in all_slots if str(x).strip()],
                'has_title': any(bool(mb.get('title')) for _, _, mb in members),
                'has_footer': any(bool(mb.get('footer')) for _, _, mb in members),
            }
        elif btype == 'numbered_list':
            all_slots = max((list(mb.get('slots') or mb.get('items') or []) for _, _, mb in members), key=len, default=[])
            board_group_state[gid] = {
                'btype': btype,
                'slots': list(all_slots),
                'has_title': any(bool(mb.get('title')) for _, _, mb in members),
                'has_footer': any(bool(mb.get('footer')) for _, _, mb in members),
            }
        elif btype in ('blue_dashed', 'definitions', 'idiom', 'pin_moral', 'focus_note'):
            def _b_weight(mb):
                parts = [str(mb.get('title', '')), str(mb.get('text', ''))]
                parts.extend(str(x) for x in (mb.get('items') or []))
                return sum(len(p) for p in parts)
            fullest_sp, _, fullest_mb = max(members, key=lambda item: _b_weight(item[2]))
            board_group_state[gid] = {
                'btype': btype,
                'fullest_spec': fullest_sp,
                'fullest_board': fullest_mb,
                'is_bottom': any(sp.get('type') != 'board' for sp, _, _ in members),
            }

    table_group_state = {}
    for gid, members in table_group_members.items():
        fullest_sp, fullest_tbl = max(members, key=lambda item: len(item[1].get('rows') or []))
        headers = fullest_tbl.get('headers') or []
        all_rows = ([headers] if headers else []) + (fullest_tbl.get('rows') or [])
        has_bottom = any(bool(sp.get('board')) for sp, _ in members)
        has_tag = any(bool(sp.get('theme_tag')) for sp, _ in members)
        tw = 684.0
        col_weights, cell_sz, hdr_h, row_h, top_y, final_tbl_h = _compute_table_layout(
            all_rows, bool(headers), tw, has_bottom=has_bottom, has_tag=has_tag
        )
        table_group_state[gid] = {
            'col_weights': col_weights,
            'cell_sz': cell_sz,
            'hdr_h': hdr_h,
            'row_h': row_h,
            'box': (134.0, top_y, tw, final_tbl_h),
        }

    return {
        'split_def_group_by_idx': split_def_group_by_idx,
        'split_def_final': split_def_final,
        'board_group_by_idx': board_group_by_idx,
        'board_group_state': board_group_state,
        'table_group_by_idx': table_group_by_idx,
        'table_group_state': table_group_state,
        'theme_tag_max_len': theme_tag_max_len,
    }


class LessonRenderer:
    def __init__(self, app, level, meta, *, can_park=False, shared_deck=None, layout_overrides=None, study_base_size=None):
        require(level in LEVEL_MASTERS, f'不支持的级别：{level}（应为 L1/L2/L3）')
        self.app = app
        self.level = level
        self.master_path = LEVEL_MASTERS[level]
        self.meta = meta
        self.can_park = can_park
        self.shared_deck = shared_deck
        self.layout_overrides = validate_layout_overrides(layout_overrides)
        self.study_base_size = float(study_base_size) if study_base_size else None
        self._tpl_cache = {}        # (resolved_source, page) -> parked template slide
        self._parked_count = 0
        self._pre_slide = None      # Active pre-scaffolded slide during Stage 3
        self.fulltext_slide = None  # Cached unmarked fulltext slide for reading reuse
        self.reading_cache = {}     # Cached multi-page reading slides by page_key
        self.state_map = []
        self._cur_slide_idx = -1
        self._continuity_groups = {}
        self._split_frame_lock = None
        self._wide_frame_locks = {}
        self._app_frame_locks = {}
        self._split_def_locks = {}
        self._board_group_locks = {}
        self._table_group_locks = {}
        self._theme_tag_max_len = {}

    def _ovr(self, family, key, default=None):
        fam = self.layout_overrides.get(family, {})
        if key in fam:
            return fam[key]
        return self.layout_overrides.get('global', {}).get(key, default)

    def _brush_ratio(self, family=None):
        if family:
            val = self._ovr(family, 'brush_height_ratio', None)
            if val is not None:
                return float(val)
        return float(self.layout_overrides.get('global', {}).get('brush_height_ratio', DEFAULT_BRUSH_HEIGHT_RATIO))

    def _shift_sz_cands(self, family, cands):
        delta = self._ovr(family, 'font_size_delta', 0.0)
        if not delta:
            return cands
        return tuple(max(13.0, min(36.0, round(float(c) + delta, 1))) for c in cands)

    def _cap_study_cands(self, family, cands):
        """Anchor study_split / study_wide candidates to lesson-wide study_base_size."""
        if self.study_base_size is not None and cands and cands[0] >= self.study_base_size:
            capped = [c for c in cands if c <= self.study_base_size]
            if not capped or capped[0] < self.study_base_size:
                capped = [self.study_base_size] + capped
            cands = tuple(capped)
        return self._shift_sz_cands(family, cands)

    def _shift_line_fn(self, family, fn):
        delta = self._ovr(family, 'line_spacing_delta', 0.0)
        if not delta:
            return fn
        return lambda x: max(1.15, min(1.65, fn(x) + delta))

    def _page_from(self, deck, source, page):
        """Return active Stage-3 slide, or insert template slide once and duplicate in memory."""
        if self._pre_slide is not None:
            return self._pre_slide
        key = (str(Path(source).resolve()), int(page))
        tpl = self._tpl_cache.get(key)
        if tpl is None:
            tpl = page_from(deck, source, page)
            if not self.can_park:
                return tpl
            tpl.MoveTo(1)
            self._tpl_cache[key] = tpl
            self._parked_count += 1
        dup = tpl.Duplicate().Item(1)
        dup.MoveTo(deck.Slides.Count)
        return dup

    def scaffold_slides(self, deck, slides_spec):
        """Stage 1: append all base template slides in order using cached in-memory duplicates."""
        for idx, spec in enumerate(slides_spec, 1):
            src_path, src_page = base_slide_source(self.level, spec)
            self._page_from(deck, src_path, src_page)
            if idx % 5 == 0 or idx == len(slides_spec):
                progress(f'Stage 1/3 底页 {idx}/{len(slides_spec)}')

    def _prepare_continuity_locks(self, deck, slides_spec):
        """Two-Pass pre-measurement: lock frames, citations, definition font sizes, and progressive board/table
        slots across the entire lesson before Stage 3 lays out individual slides.
        """
        groups = resolve_continuity_groups(slides_spec)
        self._continuity_groups = groups
        self._theme_tag_max_len = groups['theme_tag_max_len']
        self._table_group_locks = groups['table_group_state']
        self._board_group_locks = {}
        for gid, gstate in groups['board_group_state'].items():
            if gstate['btype'] in ('character', 'badges', 'numbered_list'):
                self._board_group_locks[gid] = gstate

        pad_mode = self.meta.get('padding', 'normal')
        ft_norm = next(
            (normalize('\r'.join(sp.get('paragraphs') or [])).strip() for sp in slides_spec if sp.get('type') == 'fulltext'),
            '',
        )

        # 1. Lock study_split left frame height, citation Y, body top, and per-group right definition font size
        first_split_idx = next((i for i, sp in enumerate(slides_spec) if sp.get('type') == 'study_split'), None)
        if first_split_idx is not None:
            probe_s = deck.Slides.Item(first_split_idx + 1)
            probe_orig = by_id(probe_s, 17)
            frame_l, frame_t, frame_w, base_frame_h = 116.5, 87.8, 391.8, 364.4
            seen_orig = set()
            max_actual_h = 0.0
            for sp in slides_spec:
                if sp.get('type') != 'study_split':
                    continue
                ot = sp.get('original', '')
                if not ot or ot in seen_orig:
                    continue
                seen_orig.add(ot)
                n_orig = len(ot)
                if n_orig <= 38:
                    sz_cands = (30, 29, 28, 27, 26, 25, 24)
                elif n_orig <= 65:
                    sz_cands = (27, 26, 25, 24, 23, 22)
                elif n_orig <= 75:
                    sz_cands = (23, 22, 21, 20, 18.5)
                elif n_orig <= 105:
                    sz_cands = (20, 19, 18, 17, 15.5)
                else:
                    sz_cands = (18.5, 17.5, 16.5, 15, 14)
                sz_cands = self._cap_study_cands('study_split', sz_cands)
                _, _, _, ah = smart_left_layout(
                    probe_orig, ot,
                    frame_left=frame_l, frame_width=frame_w, frame_top=frame_t, frame_height=base_frame_h,
                    top_reserve=36.0, bottom_reserve=96.0, min_side_pad=32.0,
                    max_fill_ratio=0.81 if n_orig <= 75 else 0.83,
                    sz_cands=sz_cands,
                    line_ratio_fn=self._shift_line_fn('study_split', lambda x: 1.38 if x >= 24 else (1.35 if x >= 21 else 1.28)),
                    width_deltas=(0.0, 8.0, -6.0, -12.0),
                    padding=sp.get('padding') or pad_mode,
                    lock_size=True,
                    width_offset=float(self._ovr('study_split', 'body_width_delta', 0.0) or 0.0),
                )
                max_actual_h = max(max_actual_h, ah)
            cite_bot_pad = self._ovr('study_split', 'cite_bottom_pad', None)
            locked_fh = min(414.0, max(base_frame_h, max_actual_h + 136.0))
            locked_cite_y = frame_t + locked_fh - (float(cite_bot_pad) + 42.0 if cite_bot_pad is not None else 76.0)
            inner_top = frame_t + 24.0
            avail_bot = locked_cite_y - 14.0
            y_off = float(self._ovr('study_split', 'body_y_offset', 0.0) or 0.0)
            ideal_top = frame_t + (locked_fh - max_actual_h) * 0.5 - 14.0 + y_off
            if ideal_top >= inner_top + 6.0 and ideal_top + max_actual_h <= avail_bot:
                locked_orig_top = ideal_top
            else:
                band_h = max(max_actual_h, avail_bot - inner_top)
                locked_orig_top = max(inner_top + 4.0, min(avail_bot - max_actual_h, inner_top + max(6.0, (band_h - max_actual_h) * 0.5) + y_off))
            self._split_frame_lock = {
                'frame_h': locked_fh,
                'cite_y': locked_cite_y,
                'orig_top': locked_orig_top,
            }

            # Right-column definition font-size & line-multiple locks per group
            probe_defs = by_id(probe_s, 21)
            set_geometry(probe_defs, 538, 212, 298, 196)
            for gid, final_sp in groups['split_def_final'].items():
                defs_texts, line_cats = _def_norm_texts(final_sp)
                chosen_dsz = 17.0
                for dsz in (24, 22, 20, 18.5, 17):
                    set_text_box(
                        probe_defs, '\r'.join(defs_texts),
                        font=DEFINITION_FACE, size=dsz,
                        line_multiple=1.35 if dsz >= 19 else 1.28,
                        align=1, anchor=1, after=4 if len(defs_texts) > 1 else 0,
                    )
                    if not defs_texts:
                        chosen_dsz = dsz
                        break
                    if ink_height(probe_defs) > 190:
                        continue
                    if line_cats and dsz > 20.0:
                        can_inline = all(
                            not (0 <= idx_l < len(defs_texts)) or (len(defs_texts[idx_l]) * dsz + 94.0 <= 308.0)
                            for idx_l in line_cats
                        )
                        if not can_inline:
                            continue
                    chosen_dsz = dsz
                    break
                self._split_def_locks[gid] = {
                    'dsz': chosen_dsz,
                    'line_multiple': 1.35 if chosen_dsz >= 19 else 1.28,
                    'after': 4 if len(defs_texts) > 1 else 0,
                    'final_bottom_y': ink_box(probe_defs)[3] if defs_texts else 212.0,
                }

        # 2. Lock study_wide frames separately for no_bottom and with_bottom sub-families
        first_wide_idx = next((i for i, sp in enumerate(slides_spec) if sp.get('type') == 'study_wide'), None)
        if first_wide_idx is not None:
            probe_w = deck.Slides.Item(first_wide_idx + 1)
            probe_w_orig = by_id(probe_w, 7)
            for has_bot in (False, True):
                sub_slides = [sp for sp in slides_spec if sp.get('type') == 'study_wide' and _detect_bottom_board(sp)[0] == has_bot]
                if not sub_slides:
                    continue
                max_frame_h = 268.0 if has_bot else 356.0
                max_bot_h = max((_detect_bottom_board(sp)[2] for sp in sub_slides), default=0.0) if has_bot else 0.0
                show_cite = (not has_bot) and any(sp.get('show_citation', True) for sp in sub_slides)
                seen_orig = set()
                max_ah = 0.0
                for sp in sub_slides:
                    ot = sp.get('original', '')
                    if not ot or ot in seen_orig:
                        continue
                    seen_orig.add(ot)
                    n_orig = len(ot)
                    wide_cands = (32, 30, 29, 28, 26, 25) if n_orig <= 50 else ((26, 25, 24, 22, 20) if n_orig <= 95 else (22, 21, 20, 18.5, 17))
                    wide_cands = self._cap_study_cands('study_wide', wide_cands)
                    _, _, _, ah = smart_left_layout(
                        probe_w_orig, ot,
                        frame_left=104.7, frame_width=754.4, frame_top=116.2, frame_height=max_frame_h,
                        top_reserve=34.0 if has_bot else 42.0,
                        bottom_reserve=34.0 if has_bot else (102.0 if show_cite else 44.0),
                        min_side_pad=60.0,
                        max_fill_ratio=0.83 if n_orig <= 110 else 0.85,
                        sz_cands=wide_cands,
                        line_ratio_fn=self._shift_line_fn('study_wide', lambda x: 1.40 if x >= 25 else (1.35 if x >= 22 else 1.28)),
                        width_deltas=(0.0, 10.0, -8.0, -16.0),
                        padding=sp.get('padding') or pad_mode,
                        lock_size=True,
                        width_offset=float(self._ovr('study_wide', 'body_width_delta', 0.0) or 0.0),
                    )
                    max_ah = max(max_ah, ah)
                cite_gap, cite_h = (16.0, 24.0) if show_cite else (0.0, 0.0)
                block_h = max_ah + cite_gap + cite_h
                raw_bh = max(210.0, min(max_frame_h, block_h + 76.0)) if has_bot else max(260.0, min(max_frame_h, block_h + 118.0))
                bh, bt, board_y = _center_framed_scroll(raw_bh, max_frame_h, max_bot_h)
                cite_bot_pad = self._ovr('study_wide', 'cite_bottom_pad', None)
                cy = (bt + bh - (float(cite_bot_pad) + 42.0 if cite_bot_pad is not None else 74.0)) if show_cite else (bt + bh - 22.0)
                inner_top = bt + 22.0
                avail_bot = (cy - 14.0) if show_cite else (bt + bh - 22.0)
                y_off = float(self._ovr('study_wide', 'body_y_offset', 0.0) or 0.0)
                ideal_top = bt + (bh - max_ah) * 0.5 - (12.0 if show_cite else 0.0) + y_off
                if ideal_top >= inner_top + 6.0 and ideal_top + max_ah <= avail_bot:
                    orig_top = ideal_top
                else:
                    band_h = max(max_ah, avail_bot - inner_top)
                    orig_top = max(inner_top + 4.0, min(avail_bot - max_ah, inner_top + max(6.0, (band_h - max_ah) * 0.5) + y_off))
                self._wide_frame_locks[has_bot] = {
                    'bh': bh, 'bt': bt, 'board_y': board_y, 'cite_y': cy, 'orig_top': orig_top,
                }

        # 3. Lock progressive text-board font size & alignment per group (blue_dashed/idiom/pin_moral/focus_note)
        probe_tb_slide = deck.Slides.Item(1)
        tmp_tb = probe_tb_slide.Shapes.AddTextbox(1, 136.0, 174.0, 648.0, 180.0)
        try:
            for gid, gstate in groups['board_group_state'].items():
                bt_kind = gstate['btype']
                if bt_kind not in ('blue_dashed', 'definitions', 'idiom', 'pin_moral', 'focus_note'):
                    continue
                fb = gstate['fullest_board']
                is_bot = gstate['is_bottom']
                if bt_kind in ('blue_dashed', 'definitions'):
                    nw, nh = (744.0, 118.0) if is_bot else (688.0, 196.0)
                    if fb.get('items'):
                        norm_items = [d if d.rstrip('”’」』）').endswith(('。', '？', '！')) else d + '。' for d in fb['items']]
                        bstr = '\r'.join(norm_items)
                        ind = 0
                    else:
                        bstr = fb.get('text', '')
                        ind = 42 if len(bstr) > 24 else 0
                    set_geometry(tmp_tb, 108.0, 174.0, nw, nh)
                    chosen_sz = 14.0
                    for dsz in (22, 20, 18.5, 17, 15.5, 14):
                        set_text_box(tmp_tb, bstr, font=DEFINITION_FACE, size=dsz, line=round(dsz * 1.42, 1), align=1, indent=ind, anchor=3)
                        tmp_tb.TextFrame2.MarginLeft = tmp_tb.TextFrame2.MarginRight = 20
                        tmp_tb.TextFrame2.MarginTop = tmp_tb.TextFrame2.MarginBottom = 10
                        chosen_sz = dsz
                        if not bstr or ink_height(tmp_tb) <= nh - 16:
                            break
                    is_single = bool(bstr and not fb.get('items') and '\r' not in normalize(bstr) and len(native_lines(tmp_tb)) <= 1)
                    self._board_group_locks[gid] = {'font_size': chosen_sz, 'align': 2 if is_single else 1, 'indent': 0 if is_single else ind}
                elif bt_kind == 'idiom':
                    bw, bh = (728.0, 122.0) if is_bot else (720.0, 206.0)
                    lines = ([fb['title']] if fb.get('title') else []) + (list(fb['items']) if fb.get('items') else ([fb['text']] if fb.get('text') else []))
                    bstr = '\r'.join(lines)
                    set_geometry(tmp_tb, 120.0, 172.0, bw - 56.0, bh - 28.0)
                    chosen_sz = 18.0
                    for isz in (24, 22, 20, 18):
                        set_text_box(tmp_tb, bstr, font=DEFINITION_FACE, size=isz, line=round(isz * 1.45, 1), align=1, indent=0, anchor=3)
                        chosen_sz = isz
                        if ink_height(tmp_tb) <= bh - 24:
                            break
                    is_single = bool(bstr and not fb.get('title') and not fb.get('items') and '\r' not in normalize(bstr) and len(native_lines(tmp_tb)) <= 1)
                    self._board_group_locks[gid] = {'font_size': chosen_sz, 'align': 2 if is_single else 1}
                elif bt_kind == 'pin_moral':
                    pin_bot = is_bot or fb.get('pos') == 'bottom'
                    pw, ph = (648.0, 154.0) if pin_bot else (648.0, 198.0)
                    inner_w, inner_h = (pw - 70.0, ph - 36.0) if pin_bot else (pw - 74.0, ph - 50.0)
                    cands = (20, 18.5, 17, 15.5) if pin_bot else (23, 22, 20, 18.5, 17)
                    lbl = fb.get('label', '道理：')
                    btxt = fb.get('text', '')
                    full_pin = f'{lbl}\r{btxt}' if lbl else btxt
                    set_geometry(tmp_tb, 156.0, 176.0, inner_w, inner_h)
                    chosen_sz = cands[-1]
                    for psz in cands:
                        set_text_box(tmp_tb, full_pin, font=BODY, size=psz, line=round(psz * 1.40, 1), align=1, indent=psz * 2, anchor=1)
                        if lbl:
                            tmp_tb.TextFrame2.TextRange.Paragraphs.Item(1).ParagraphFormat.FirstLineIndent = 0
                        chosen_sz = psz
                        if ink_height(tmp_tb) <= inner_h:
                            break
                    self._board_group_locks[gid] = {'font_size': chosen_sz, 'align': 1}
                elif bt_kind == 'focus_note':
                    bw, bh = (688.0, 86.0) if is_bot else (648.0, 102.0)
                    btxt = fb.get('text', '')
                    norm_b = normalize(btxt)
                    placed_single = False
                    chosen_sz = 17.0
                    if norm_b and '\r' not in norm_b:
                        set_geometry(tmp_tb, 156.0, 212.0, bw - 112.0, bh - 24.0)
                        for fsz in (22, 20, 18.5):
                            set_text_box(tmp_tb, btxt, font=DEFINITION_FACE, size=fsz, line=round(fsz * 1.40, 1), align=2, indent=0, anchor=3)
                            if len(native_lines(tmp_tb)) <= 1 and ink_height(tmp_tb) <= bh - 24.0:
                                chosen_sz = fsz
                                placed_single = True
                                break
                    if not placed_single:
                        set_geometry(tmp_tb, 156.0, 212.0, bw - 96.0, bh - 24.0)
                        for fsz in (22, 20, 18.5, 17):
                            set_text_box(tmp_tb, btxt, font=DEFINITION_FACE, size=fsz, line=round(fsz * 1.40, 1), align=1, indent=0, anchor=3)
                            chosen_sz = fsz
                            if ink_height(tmp_tb) <= bh - 24.0:
                                break
                        if norm_b and '\r' not in norm_b and len(native_lines(tmp_tb)) <= 1:
                            placed_single = True
                    self._board_group_locks[gid] = {'font_size': chosen_sz, 'align': 2 if placed_single else 1}
        finally:
            tmp_tb.Delete()

        # 4. Lock framed appreciation slides (skip unframed / fulltext-reused ones)
        framed_app_indices = []
        for idx, sp in enumerate(slides_spec):
            if sp.get('type') != 'appreciation':
                continue
            full_s = normalize('\r'.join(sp.get('paragraphs') or [])).strip()
            is_ft = bool(sp.get('no_frame') or sp.get('reuse_fulltext') or (ft_norm and full_s == ft_norm and not sp.get('require_green_frame')))
            if not is_ft:
                framed_app_indices.append(idx)
        if framed_app_indices:
            probe_a = deck.Slides.Item(framed_app_indices[0] + 1)
            probe_a_body = by_id(probe_a, 18)
            for has_bot in (False, True):
                sub_items = [slides_spec[i] for i in framed_app_indices if _detect_bottom_board(slides_spec[i])[0] == has_bot]
                if not sub_items:
                    continue
                is_long_any = any((len('\r'.join(sp['paragraphs'])) > 110 or len(sp['paragraphs']) >= 4) for sp in sub_items)
                show_title_any = any(bool(sp.get('show_title', False)) for sp in sub_items)
                show_cite_any = (not has_bot) and any(sp.get('show_citation', True) for sp in sub_items)
                max_bot_h = max((_detect_bottom_board(sp)[2] for sp in sub_items), default=0.0) if has_bot else 0.0
                frame_l, frame_w = (96.0, 768.0) if is_long_any else (104.7, 754.4)
                max_frame_h = 268.0 if has_bot else (386.0 if is_long_any else 352.0)
                base_top = 84.0 if has_bot else (88.0 if is_long_any else 112.0)
                top_res = 34.0 if has_bot else (68.0 if show_title_any else 44.0)
                bot_res = 34.0 if has_bot else (94.0 if show_cite_any else 44.0)
                max_ah = 0.0
                seen_f = set()
                for sp in sub_items:
                    full = '\r'.join(sp['paragraphs'])
                    if full in seen_f:
                        continue
                    seen_f.add(full)
                    n_full = len(full)
                    app_cands = (26, 25, 24, 22, 20) if n_full <= 55 else ((24, 23, 22, 20, 18.5, 17) if n_full <= 110 else (21, 20, 19, 18, 17, 16, 15, 14))
                    app_cands = self._cap_study_cands('appreciation', app_cands)
                    _, _, _, ah = smart_left_layout(
                        probe_a_body, full,
                        frame_left=frame_l, frame_width=frame_w, frame_top=base_top, frame_height=max_frame_h,
                        top_reserve=top_res, bottom_reserve=bot_res,
                        min_side_pad=54.0 if is_long_any else 60.0,
                        max_fill_ratio=0.83 if n_full <= 110 else 0.85,
                        sz_cands=app_cands,
                        line_ratio_fn=self._shift_line_fn('appreciation', lambda x: 1.38 if x >= 24 else (1.35 if x >= 21 else 1.28)),
                        width_deltas=(0.0, 10.0, -8.0, -16.0),
                        padding=sp.get('padding') or pad_mode,
                        lock_size=True,
                        width_offset=float(self._ovr('appreciation', 'body_width_delta', 0.0) or 0.0),
                    )
                    max_ah = max(max_ah, ah)
                cite_gap, cite_h = (16.0, 24.0) if show_cite_any else (0.0, 0.0)
                title_block = 36.0 if show_title_any else 0.0
                block_h = title_block + max_ah + cite_gap + cite_h
                raw_bh = max(210.0, min(max_frame_h, block_h + 76.0)) if has_bot else max(248.0, min(max_frame_h, block_h + 110.0))
                bh, bt, board_y = _center_framed_scroll(raw_bh, max_frame_h, max_bot_h)
                app_cite_pad = self._ovr('appreciation', 'cite_bottom_pad', None)
                app_y_off = float(self._ovr('appreciation', 'body_y_offset', 0.0) or 0.0)
                white_h = bh - 32.0
                block_top = bt + 16.0 + max(14.0, (white_h - block_h) * 0.42 + app_y_off)
                cite_y = bt + bh - (float(app_cite_pad) + 42.0 if app_cite_pad is not None else 74.0)
                self._app_frame_locks[has_bot] = {
                    'frame_l': frame_l, 'frame_w': frame_w, 'bh': bh, 'bt': bt,
                    'board_y': board_y, 'block_top': block_top, 'orig_top': block_top + title_block, 'cite_y': cite_y,
                }

    def render_preinjected(self, deck, slides_spec):
        """Stage 3: lay out every pre-scaffolded & OOXML-injected slide with zero clipboard usage."""
        self._prepare_continuity_locks(deck, slides_spec)
        for idx, spec in enumerate(slides_spec, 1):
            stype = spec['type']
            handler = getattr(self, f'build_{stype}', None)
            require(handler is not None, f'不支持的页型：{stype}')
            self._pre_slide = deck.Slides.Item(idx)
            self._cur_slide_idx = idx - 1
            try:
                slide = handler(deck, None, spec)
            finally:
                self._pre_slide = None
            cleanup_preinjected(slide)
            clean_placeholders(slide)
            put_notes(slide, spec.get('notes', ''))
            if idx % 5 == 0 or idx == len(slides_spec):
                progress(f'Stage 3/3 排版 {idx}/{len(slides_spec)} ({stype})')
            self.state_map.append({
                'page': idx,
                'type': stype,
                'section': spec.get('section', ''),
                'notes': spec.get('notes', ''),
            })

    def render(self, deck, material, slides_spec):
        for spec in slides_spec:
            stype = spec['type']
            handler = getattr(self, f'build_{stype}', None)
            require(handler is not None, f'不支持的页型：{stype}')
            slide = handler(deck, material, spec)
            clean_placeholders(slide)
            put_notes(slide, spec.get('notes', ''))
            self.state_map.append({
                'page': slide.SlideIndex,
                'type': stype,
                'section': spec.get('section', ''),
                'notes': spec.get('notes', ''),
            })

    def build_cover(self, deck, material, spec):
        s = self._page_from(deck, self.master_path, 1)
        keep_ids(s, {4, 10, 11, 12})
        return s

    def build_section(self, deck, material, spec):
        s = self._page_from(deck, self.master_path, 3)
        keep_ids(s, {4, 9})
        set_group_text(by_id(s, 9), spec['title'])
        return s

    def build_fulltext(self, deck, material, spec):
        # Always base fulltext on L1 P02's clean square-frame + bamboo layout (identical canvas 960x540 across levels)
        s = self._page_from(deck, LEVEL_MASTERS['L1'], 2)
        keep_ids(s, {4, 5, 6, 7})
        by_id(s, 5).Name, by_id(s, 6).Name = '全文｜方框背景', '全文｜竹叶'
        title_sh, body_sh = by_id(s, 4), by_id(s, 7)
        title_sh.Name, body_sh.Name = '全文｜篇名', '全文｜原文'
        paragraphs = spec['paragraphs']
        full = '\r'.join(paragraphs)
        author = spec.get('author') or self.meta.get('author', '')
        title = _clean_slide_title(spec.get('title') or self.meta['title'])
        citation = spec.get('citation') or self.meta.get('book_citation', '')

        n_chars = len(full)
        n_paras = len(paragraphs)
        if n_chars <= 75:
            bx, bw = 146.0, 668.0
        elif n_chars <= 160:
            bx, bw = 122.0, 716.0
        else:
            bx, bw = 92.0, 776.0
        ft_w_delta = float(self._ovr('fulltext', 'body_width_delta', 0.0) or 0.0)
        if ft_w_delta:
            bw = max(480.0, min(812.0, bw + ft_w_delta))
            bx = (960.0 - bw) / 2.0

        # Frame usable vertical band [76, 482] (keeps title comfortably below scroll top bar when cloned to reading)
        frame_top, frame_bot = 76.0, 482.0
        frame_h = frame_bot - frame_top
        max_body_h = (274.0 if author else 300.0) - (34.0 if citation else 0.0)
        set_geometry(body_sh, bx, 148.0, bw, max_body_h)
        chosen_size, chosen_lr, chosen_after, h = 16.0, 1.30, 6.0, max_body_h
        ft_cands = self._shift_sz_cands('fulltext', (30, 29, 28, 27, 26, 25, 24) if n_chars <= 55 else (28, 27, 26, 25, 24, 23, 22, 20, 18.5, 17, 16))
        ft_lr_delta = float(self._ovr('fulltext', 'line_spacing_delta', 0.0) or 0.0)
        for size in ft_cands:
            base_after = 8.0 if (n_paras > 1 and size >= 20) else 5.0
            set_text_box(body_sh, full, font=BODY, size=size, line_multiple=max(1.15, min(1.65, 1.30 + ft_lr_delta)), align=4, indent=size * 2, after=base_after)
            h = ink_height(body_sh)
            if h <= max_body_h:
                chosen_size, chosen_lr, chosen_after = size, max(1.15, min(1.65, 1.30 + ft_lr_delta)), base_after
                break

        # When vertical space is generous, relax multiple line spacing flexibly around 1.35~1.45x
        title_sz = max(21, min(30, round(chosen_size + 3)))
        author_sz = max(15.5, min(20, round(chosen_size * 0.78)))
        title_h = title_sz + 8.0
        author_h = (author_sz + 6.0) if author else 0.0
        gap_ta = 8.0 if author else 0.0
        gap_ab = 20.0 if chosen_size >= 22 else 16.0
        cite_h = 28.0 if citation else 0.0
        gap_bc = (20.0 if chosen_size >= 22 else 16.0) if citation else 0.0
        non_body_h = title_h + gap_ta + author_h + gap_ab + gap_bc + cite_h
        generous_body_cap = min(max_body_h + 32.0, frame_h - non_body_h - 28.0)
        for cand_lr, cand_after in ((1.45, 12.0), (1.40, 10.0), (1.35, 9.0), (1.30, 8.0), (1.25, chosen_after)):
            adj_lr = max(1.15, min(1.65, cand_lr + ft_lr_delta))
            use_after = cand_after if n_paras > 1 else chosen_after
            set_text_box(body_sh, full, font=BODY, size=chosen_size, line_multiple=adj_lr, align=4, indent=chosen_size * 2, after=use_after)
            cand_h = ink_height(body_sh)
            if cand_h <= generous_body_cap:
                chosen_lr, chosen_after, h = adj_lr, use_after, cand_h
                break
        else:
            set_text_box(body_sh, full, font=BODY, size=chosen_size, line_multiple=chosen_lr, align=4, indent=chosen_size * 2, after=chosen_after)
            h = ink_height(body_sh)

        # Optical horizontal ink centering inside 960pt canvas
        ink_l, _, ink_r, _ = ink_box(body_sh)
        shift_x = 480.0 - (ink_l + ink_r) / 2.0
        bx = max(84.0, min(960.0 - 84.0 - bw, bx + shift_x))

        # Optical vertical centering of the entire (title + author + body + citation) group at 46:54
        group_h = non_body_h + h
        slack = max(0.0, frame_h - group_h)
        ft_y_off = float(self._ovr('fulltext', 'body_y_offset', 0.0) or 0.0)
        group_top = max(86.0, min(frame_bot - group_h, frame_top + slack * 0.46 + ft_y_off))

        set_geometry(title_sh, 180.0, group_top, 600.0, title_h)
        set_text_box(title_sh, title, font=BODY, size=title_sz, line=round(title_sz * 1.22, 1), align=2)
        cur_y = group_top + title_h
        if author:
            cur_y += gap_ta
            au = title_sh.Duplicate().Item(1)
            au.Name = '全文｜作者'
            set_geometry(au, 180.0, cur_y, 600.0, author_h)
            set_text_box(au, author, font=BODY, size=author_sz, line=round(author_sz * 1.24, 1), align=2, color=GRAY)
            cur_y += author_h

        body_top = cur_y + gap_ab
        set_geometry(body_sh, bx, body_top, bw, max(48.0, h + 16.0))

        if citation:
            c = title_sh.Duplicate().Item(1)
            c.Name = '全文｜出处'
            cite_y = min(450.0, max(body_top + h + gap_bc, 428.0))
            set_geometry(c, 117.0, cite_y, 730.0, cite_h)
            set_text_box(c, citation, font=BODY, size=min(22, max(18, round(chosen_size * 0.78))), line=26, align=3, color=DARK)
            align_citation_to_board(c, 84.0, 792.0, right_pad=30.0)
            cite_marks = _citation_marks_spec(spec, citation)
            if cite_marks:
                apply_marks(s, material, c, cite_marks, prefix='全文｜出处刷条｜', height_ratio=self._brush_ratio('fulltext'))

        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        _normalize_chrome(s, bg_name='全文｜方框背景', bamboo_name='全文｜竹叶')

        if self.fulltext_slide is None or not spec.get('highlight_citation'):
            self.fulltext_slide = s
        return s

    def build_reading(self, deck, material, spec):
        s = self._page_from(deck, self.master_path, 4)
        label_id = READING_LABEL_ID[self.level]
        frame_id = READING_FRAME_ID.get(self.level)
        keep_ids(s, {9, 13, label_id} | ({frame_id} if frame_id else set()))
        by_id(s, 9).Name = '通读｜卷轴背景'
        by_id(s, 13).Name = '通读｜环节横幅'
        _normalize_chrome(s, bg_name='通读｜卷轴背景', banner_name='通读｜环节横幅')
        lab = by_id(s, label_id)
        lab.Name = '通读｜结构花字'
        frame_proto = by_id(s, frame_id) if frame_id else None

        # Support multi-page reading via optional paragraphs / page_key (keeping author & typography consistent!)
        page_key = spec.get('page_key')
        if spec.get('paragraphs'):
            require(self.fulltext_slide is not None, 'reading 页型之前必须先有一个 fulltext 页')
            for nm in ('全文｜原文', '全文｜篇名', '全文｜出处', '全文｜作者'):
                try:
                    src_sh = self.fulltext_slide.Shapes.Item(nm)
                except Exception:
                    continue
                dst_sh = clone_textbox(s, src_sh)
                dst_sh.Name = nm
            body_sh = s.Shapes.Item('全文｜原文')
            title_sh = s.Shapes.Item('全文｜篇名')
            has_author = False
            try:
                au_sh = s.Shapes.Item('全文｜作者')
                has_author = True
            except Exception:
                au_sh = None
            full = '\r'.join(spec['paragraphs'])
            n_chars = len(full)
            bx, bw = (146.0, 668.0) if n_chars <= 75 else ((122.0, 716.0) if n_chars <= 160 else (100.0, 760.0))
            body_top, body_max_h = (136, 304) if has_author else (118, 324)
            set_geometry(body_sh, bx, body_top, bw, body_max_h)
            for size in ((30, 29, 28, 27, 26, 25, 24) if n_chars <= 55 else (25, 24, 22, 20, 19, 18, 16.5, 15.5, 14.5)):
                set_text_box(body_sh, full, font=BODY, size=size, line_multiple=1.35 if size >= 19 else 1.28, align=4, indent=size * 2, after=5)
                h = ink_height(body_sh)
                if h <= body_max_h:
                    break
            body_sh.Top = body_top + max(0, (body_max_h - h) / 2)
            body_sh.Height = min(body_max_h, max(48.0, h + 16.0))
            title_sz = max(21, min(30, round(size + 3)))
            set_text_box(title_sh, _clean_slide_title(spec.get('title') or self.meta['title']), font=BODY, size=title_sz, line=round(title_sz * 1.22, 1), align=2)
            if has_author:
                au_sz = max(15.5, min(19, round(size * 0.78)))
                t_top = max(78.0, body_sh.Top - (title_sz + au_sz + 36))
                set_geometry(title_sh, 180, t_top, 600, title_sz + 10)
                set_geometry(au_sh, 180, t_top + title_sz + 10, 600, au_sz + 8)
                set_text_box(au_sh, words(au_sh), font=BODY, size=au_sz, line=round(au_sz * 1.24, 1), align=2, color=GRAY)
            else:
                t_top = max(84.0, body_sh.Top - (title_sz + 26))
                set_geometry(title_sh, 180, t_top, 600, title_sz + 10)
            if page_key:
                self.reading_cache[page_key] = s
        else:
            ref_slide = self.reading_cache.get(page_key) if page_key else self.fulltext_slide
            require(ref_slide is not None, 'reading 页型找不到对应的基准全文页')
            for nm in ('全文｜原文', '全文｜篇名', '全文｜出处', '全文｜作者'):
                try:
                    src_sh = ref_slide.Shapes.Item(nm)
                except Exception:
                    continue
                dst_sh = clone_textbox(s, src_sh)
                dst_sh.Name = nm

        body_sh = s.Shapes.Item('全文｜原文')
        # Keep reading title clear of the scroll top bar and dodge bottom boards when present
        has_bottom_board, _, bottom_board_h = _detect_bottom_board(spec)
        cloned_names = [nm for nm in ('全文｜篇名', '全文｜作者', '全文｜原文', '全文｜出处') if any(sh.Name == nm for sh in s.Shapes)]
        if cloned_names:
            try:
                t_sh = s.Shapes.Item('全文｜篇名')
                if t_sh.Top < 86.0:
                    dy = 86.0 - t_sh.Top
                    for nm in cloned_names:
                        s.Shapes.Item(nm).Top += dy
            except Exception:
                pass
        reading_board_y = None
        if has_bottom_board and bottom_board_h > 0:
            reading_board_y = min(404.0, 500.0 - bottom_board_h)
            safe_bot = reading_board_y - 12.0
            body_bot = ink_box(body_sh)[3]
            cite_sh_r = None
            try:
                cite_sh_r = s.Shapes.Item('全文｜出处')
            except Exception:
                pass
            content_bot = max(body_bot, ink_box(cite_sh_r)[3]) if cite_sh_r is not None else body_bot
            if content_bot > safe_bot:
                try:
                    t_top_now = s.Shapes.Item('全文｜篇名').Top
                except Exception:
                    t_top_now = body_sh.Top
                max_up = max(0.0, t_top_now - 78.0)
                shift_up = min(max_up, content_bot - safe_bot)
                if shift_up > 0:
                    for nm in cloned_names:
                        s.Shapes.Item(nm).Top -= shift_up
                # If citation still collides with bottom board, drop citation on this reading slide so body stays clean
                if cite_sh_r is not None and ink_box(cite_sh_r)[3] > safe_bot:
                    cite_sh_r.Delete()
                    cloned_names = [nm for nm in cloned_names if nm != '全文｜出处']
                    body_bot = ink_box(body_sh)[3]
                    if body_bot > safe_bot:
                        reading_board_y = min(426.0, max(reading_board_y, body_bot + 10.0))

        marks_spec = resolve_reading_marks(self.level, spec)
        mark_prefix = '通读｜刷条｜' if self.level in ('L1', 'L2') else '通读｜结构框｜'
        rects = apply_marks(s, material, body_sh, marks_spec, prefix=mark_prefix, frame_proto=frame_proto, height_ratio=self._brush_ratio('reading'))
        if spec.get('highlight_citation') and '全文｜出处' in cloned_names:
            cite_sh_hl = s.Shapes.Item('全文｜出处')
            cite_marks = _citation_marks_spec(spec, words(cite_sh_hl).strip())
            if cite_marks:
                apply_marks(s, material, cite_sh_hl, cite_marks, prefix='通读｜出处刷条｜', height_ratio=self._brush_ratio('reading'))
        if frame_proto is not None:
            frame_proto.Delete()

        label_text = spec.get('label')
        reading_meta_obs = []
        title_box = None
        for meta_nm in ('全文｜篇名', '全文｜作者', '全文｜出处'):
            try:
                mb = ink_box(s.Shapes.Item(meta_nm))
                reading_meta_obs.append(mb)
                if meta_nm == '全文｜篇名':
                    title_box = mb
            except Exception:
                pass
        if label_text and rects:
            blocked = group_lines(char_boxes(body_sh)) + reading_meta_obs
            place_structure_label(lab, label_text, rects, blocked, fixed_slot=True, title_box=title_box)
        else:
            lab.Delete()
        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        if spec.get('focus_note'):
            place_board(s, material, {'kind': 'item36', 'text': spec['focus_note']}, layout='bottom', bottom_y=reading_board_y)
        if spec.get('theme_tag'):
            place_theme_tag(s, material, spec['theme_tag'])
        if spec.get('sequence_cards'):
            place_sequence_cards(s, material, spec['sequence_cards'], default_y=reading_board_y if reading_board_y is not None else 156.0)
        if spec.get('board'):
            place_board(s, material, spec['board'], layout='bottom', bottom_y=reading_board_y)
        if spec.get('callout') or spec.get('callouts'):
            tag_obs = [(sh.Left, sh.Top, sh.Left + sh.Width, sh.Top + sh.Height) for sh in s.Shapes if sh.Name.startswith(('主题标签｜', '备注标签｜'))]
            place_callout(s, material, spec.get('callouts') or spec.get('callout'),
                          anchor_rects=rects, blocked=group_lines(char_boxes(body_sh)) + reading_meta_obs + tag_obs, text_sh=body_sh)
        return s

    def build_study_split(self, deck, material, spec):
        category = spec.get('category')
        shared_page = CATEGORY_PAGE.get(category, 1)
        s = self._page_from(deck, SHARED, shared_page)
        slot_names = {
            4: '研读｜背景', 5: '研读｜横幅', 6: '研读｜左板', 14: '研读｜标题',
            15: '研读｜词义板', 21: '研读｜释义', 17: '研读｜原文', 22: '研读｜出处', 2: '研读｜词义板头',
        }
        for sid, nm in slot_names.items():
            by_id(s, sid).Name = nm
        if category and shared_page in CATEGORY_PAGE.values():
            cap = by_id(s, 3)
            cap.Name = '研读｜分类胶囊'
        else:
            cap = None

        if spec.get('section'):
            set_group_text(s.Shapes.Item('研读｜标题'), spec['section'])
        _normalize_chrome(s, bg_name='研读｜背景', banner_name='研读｜横幅', title_name='研读｜标题')
        hdr_sh = s.Shapes.Item('研读｜词义板头')
        if spec.get('header'):
            set_group_text(hdr_sh, spec['header'])
        # Restore standard finalized header capsule proportions & exact vertical centering (matched to Suwu finalized deck)
        try:
            if hdr_sh.Type == 6 and hdr_sh.GroupItems.Count >= 2:
                set_geometry(hdr_sh, 612.5, 150.4, 146.7, 45.4)
                for gi in range(1, hdr_sh.GroupItems.Count + 1):
                    it = hdr_sh.GroupItems.Item(gi)
                    if it.HasTextFrame and words(it).strip():
                        tf = it.TextFrame2
                        tf.VerticalAnchor = 1
                        tf.MarginTop = 3.6
                        tf.MarginBottom = 3.6
                        tf.TextRange.Font.Size = 24.0
                        tf.TextRange.ParagraphFormat.Alignment = 2
                        tf.TextRange.ParagraphFormat.LineRuleWithin = -1
                        tf.TextRange.ParagraphFormat.SpaceWithin = 1.0
                        set_geometry(it, 612.5, 158.2, 146.7, 36.4)
                    else:
                        set_geometry(it, 619.1, 150.4, 133.5, 45.4)
        except Exception:
            pass

        # Left board: master proportions (L=116.5, T=87.8, W=391.8, H=364.4); auto-grow downward for long passages
        left_board = s.Shapes.Item('研读｜左板')
        frame_l, frame_t, frame_w, base_frame_h = 116.5, 87.8, 391.8, 364.4
        orig_sh = s.Shapes.Item('研读｜原文')
        orig_text = spec['original']
        n_orig = len(orig_text)
        pad_mode = spec.get('padding') or self.meta.get('padding', 'normal')
        if n_orig <= 38:
            sz_cands = (30, 29, 28, 27, 26, 25, 24)
        elif n_orig <= 65:
            sz_cands = (27, 26, 25, 24, 23, 22)
        elif n_orig <= 75:
            sz_cands = (23, 22, 21, 20, 18.5)
        elif n_orig <= 105:
            sz_cands = (20, 19, 18, 17, 15.5)
        else:
            sz_cands = (18.5, 17.5, 16.5, 15, 14)
        sz_cands = self._cap_study_cands('study_split', sz_cands)
        ox, ow, sz, actual_h = smart_left_layout(
            orig_sh, orig_text,
            frame_left=frame_l, frame_width=frame_w, frame_top=frame_t, frame_height=base_frame_h,
            top_reserve=36.0, bottom_reserve=96.0, min_side_pad=32.0,
            max_fill_ratio=0.81 if n_orig <= 75 else 0.83,
            sz_cands=sz_cands,
            line_ratio_fn=self._shift_line_fn('study_split', lambda x: 1.38 if x >= 24 else (1.35 if x >= 21 else 1.28)),
            width_deltas=(0.0, 8.0, -6.0, -12.0),
            padding=pad_mode,
            lock_size=True,
            width_offset=float(self._ovr('study_split', 'body_width_delta', 0.0) or 0.0),
        )
        # Use Two-Pass locked frame height, citation Y, and body top baseline across all study_split slides
        cite_bot_pad = self._ovr('study_split', 'cite_bottom_pad', None)
        if self._split_frame_lock is not None:
            frame_h = float(self._split_frame_lock['frame_h'])
            cite_y = float(self._split_frame_lock['cite_y'])
            orig_top = float(self._split_frame_lock['orig_top'])
            # Safety guard if current text ever exceeds locked slot
            if orig_top + actual_h > cite_y - 14.0:
                orig_top = max(frame_t + 26.0, cite_y - 14.0 - actual_h)
        else:
            needed_h = actual_h + 136.0
            frame_h = min(414.0, max(base_frame_h, needed_h))
            cite_y = frame_t + frame_h - (float(cite_bot_pad) + 42.0 if cite_bot_pad is not None else 76.0)
            inner_top = frame_t + 24.0
            avail_bot = cite_y - 14.0
            y_off = float(self._ovr('study_split', 'body_y_offset', 0.0) or 0.0)
            ideal_top = frame_t + (frame_h - actual_h) * 0.5 - 14.0 + y_off
            if ideal_top >= inner_top + 6.0 and ideal_top + actual_h <= avail_bot:
                orig_top = ideal_top
            else:
                body_band_h = max(actual_h, avail_bot - inner_top)
                orig_top = max(inner_top + 4.0, min(avail_bot - actual_h, inner_top + max(6.0, (body_band_h - actual_h) * 0.5) + y_off))
        set_geometry(left_board, frame_l, frame_t, frame_w, frame_h)
        set_geometry(orig_sh, ox, orig_top, ow, actual_h + 8.0)

        # Citation aligned to body text's visual rightmost ink edge with equalized bottom inner padding
        cite = spec.get('citation') or _default_lesson_citation(self.meta)
        cite_sh = s.Shapes.Item('研读｜出处')
        set_geometry(cite_sh, frame_l + 24.0, cite_y, frame_w - 60.0, 28)
        set_text_box(cite_sh, cite, font=BODY, size=18, line=24, align=3, color=GRAY)
        place_frame_citation(cite_sh, frame_l, frame_t, frame_w, frame_h, right_pad=36.0, body_sh=orig_sh, bottom_pad_override=cite_bot_pad)

        # Highlights and red words on original text
        rects = apply_marks(s, material, orig_sh, spec.get('marks') or ([spec['highlight']] if spec.get('highlight') else []), prefix='研读｜刷条｜', height_ratio=self._brush_ratio('study_split'))
        apply_red(orig_sh, spec.get('red', []))

        # Right board: syntax replacement OR definitions (supports both plain strings and {"text": ..., "category": ...})
        if spec.get('syntax'):
            if cap is not None:
                cap.Delete()
            place_syntax(s, material, spec['syntax'])
        else:
            defs_texts, line_cats = _def_norm_texts(spec)
            defs_sh = s.Shapes.Item('研读｜释义')
            set_geometry(defs_sh, 538, 212, 298, 196)
            split_gid = (self._continuity_groups.get('split_def_group_by_idx') or {}).get(self._cur_slide_idx)
            def_lock = self._split_def_locks.get(split_gid) if split_gid else None
            group_bot_y = def_lock['final_bottom_y'] if def_lock else None
            if def_lock is not None:
                set_text_box(
                    defs_sh, '\r'.join(defs_texts),
                    font=DEFINITION_FACE, size=def_lock['dsz'],
                    line_multiple=def_lock['line_multiple'],
                    align=1, anchor=1, after=def_lock['after'],
                )
            else:
                for dsz in (24, 22, 20, 18.5, 17):
                    set_text_box(defs_sh, '\r'.join(defs_texts), font=DEFINITION_FACE, size=dsz, line_multiple=1.35 if dsz >= 19 else 1.28, align=1, anchor=1, after=4 if len(defs_texts) > 1 else 0)
                    if not defs_texts:
                        break
                    if ink_height(defs_sh) > 190:
                        continue
                    if line_cats and dsz > 20.0:
                        can_inline = all(
                            not (0 <= idx_l < len(defs_texts)) or (len(defs_texts[idx_l]) * dsz + 94.0 <= 308.0)
                            for idx_l in line_cats
                        )
                        if not can_inline:
                            continue
                    break

            # Place compact inline category capsules right next to their corresponding definition line
            if cap is not None:
                cap.Delete()
            if line_cats and defs_texts:
                def _place_caps(sd=None):
                    for idx_line, cat_name in line_cats.items():
                        src_p = CATEGORY_PAGE.get(cat_name)
                        if not src_p:
                            continue
                        new_cap = clone_preinjected(s, 'S', src_p, 3, fallback_deck=sd, fallback_paste=paste)
                        new_cap.Name = f'研读｜分类胶囊｜{idx_line + 1}'
                        place_inline_capsule(s, new_cap, defs_sh, idx_line, group_bottom_y=group_bot_y)
                all_pre = all(
                    find_preinjected(s, 'S', CATEGORY_PAGE[c], 3) is not None
                    for c in line_cats.values() if c in CATEGORY_PAGE
                )
                if all_pre:
                    _place_caps(None)
                elif self.shared_deck is not None:
                    _place_caps(self.shared_deck)
                else:
                    with saved_copy(self.app, SHARED) as (shared_deck, _):
                        _place_caps(shared_deck)

        # Optional sentence translation box (item11) / title note (item06) / theme tag (item12..25)
        if spec.get('translation'):
            place_translation_tag(s, material, spec['translation'], default_rect=(148.0, 96.0, 336.0, 42.0))
        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        if spec.get('focus_note'):
            place_board(s, material, {'kind': 'item36', 'text': spec['focus_note']}, layout='bottom')
        if spec.get('theme_tag'):
            place_theme_tag(s, material, spec['theme_tag'])

        # Optional short keyword callout
        if spec.get('callout') or spec.get('callouts'):
            # Block body lines, citation, and right board (green frame border may be overlapped)
            frame_obs = group_lines(char_boxes(orig_sh)) + [
                ink_box(cite_sh),
                (512.0, 88.0, 868.0, 462.0),
            ]
            place_callout(s, material, spec.get('callouts') or spec.get('callout'),
                          anchor_rects=rects, blocked=frame_obs, text_sh=orig_sh)
        return s

    def build_study_wide(self, deck, material, spec):
        orig_text = spec['original']
        # Always use L3 P11's native wide green frame locked to exact human proportions (104.7, 116.2, 754.4, 327.0)
        s = self._page_from(deck, LEVEL_MASTERS['L3'], 11)
        keep_ids(s, {4, 5, 6, 14, 7})
        by_id(s, 4).Name, by_id(s, 5).Name, by_id(s, 6).Name, by_id(s, 14).Name = (
            '研读｜背景', '研读｜横幅', '研读｜宽板', '研读｜标题'
        )
        if spec.get('section'):
            set_group_text(s.Shapes.Item('研读｜标题'), spec['section'])
        _normalize_chrome(s, bg_name='研读｜背景', banner_name='研读｜横幅', title_name='研读｜标题')

        board = s.Shapes.Item('研读｜宽板')
        n_orig = len(orig_text)
        pad_mode = spec.get('padding') or self.meta.get('padding', 'normal')
        has_bottom_board, btype, bottom_board_h = _detect_bottom_board(spec)
        show_cite = (not has_bottom_board) and spec.get('show_citation', True)
        orig_sh = by_id(s, 7)
        orig_sh.Name = '研读｜原文'
        wide_cands = (32, 30, 29, 28, 26, 25) if n_orig <= 50 else ((26, 25, 24, 22, 20) if n_orig <= 95 else (22, 21, 20, 18.5, 17))
        wide_cands = self._cap_study_cands('study_wide', wide_cands)
        max_frame_h = 268.0 if has_bottom_board else 356.0
        set_geometry(board, 104.7, 116.2, 754.4, max_frame_h)
        tx, tw, sz, actual_h = smart_left_layout(
            orig_sh, orig_text,
            frame_left=104.7, frame_width=754.4, frame_top=116.2, frame_height=max_frame_h,
            top_reserve=34.0 if has_bottom_board else 42.0,
            bottom_reserve=34.0 if has_bottom_board else (102.0 if show_cite else 44.0),
            min_side_pad=60.0,
            max_fill_ratio=0.83 if n_orig <= 110 else 0.85,
            sz_cands=wide_cands,
            line_ratio_fn=self._shift_line_fn('study_wide', lambda x: 1.40 if x >= 25 else (1.35 if x >= 22 else 1.28)),
            width_deltas=(0.0, 10.0, -8.0, -16.0),
            padding=pad_mode,
            lock_size=True,
            width_offset=float(self._ovr('study_wide', 'body_width_delta', 0.0) or 0.0),
        )

        # Use Two-Pass locked wide frame geometry per (has_bottom_board) sub-family
        cite_bot_pad = self._ovr('study_wide', 'cite_bottom_pad', None)
        wlock = self._wide_frame_locks.get(has_bottom_board)
        if wlock is not None:
            bh, bt, board_y = float(wlock['bh']), float(wlock['bt']), wlock['board_y']
            cy = float(wlock['cite_y'])
            orig_top = float(wlock['orig_top'])
            avail_bot = (cy - 14.0) if show_cite else (bt + bh - 22.0)
            if orig_top + actual_h > avail_bot:
                orig_top = max(bt + 22.0, avail_bot - actual_h)
        else:
            cite_gap, cite_h = (16.0, 24.0) if show_cite else (0.0, 0.0)
            block_h = actual_h + cite_gap + cite_h
            raw_bh = max(210.0, min(max_frame_h, block_h + 76.0)) if has_bottom_board else max(260.0, min(max_frame_h, block_h + 118.0))
            bh, bt, board_y = _center_framed_scroll(raw_bh, max_frame_h, bottom_board_h)
            cy = (bt + bh - (float(cite_bot_pad) + 42.0 if cite_bot_pad is not None else 74.0)) if show_cite else (bt + bh - 22.0)
            inner_top = bt + 22.0
            avail_bot = (cy - 14.0) if show_cite else (bt + bh - 22.0)
            y_off = float(self._ovr('study_wide', 'body_y_offset', 0.0) or 0.0)
            ideal_top = bt + (bh - actual_h) * 0.5 - (12.0 if show_cite else 0.0) + y_off
            if ideal_top >= inner_top + 6.0 and ideal_top + actual_h <= avail_bot:
                orig_top = ideal_top
            else:
                body_band_h = max(actual_h, avail_bot - inner_top)
                orig_top = max(inner_top + 4.0, min(avail_bot - actual_h, inner_top + max(6.0, (body_band_h - actual_h) * 0.5) + y_off))
        set_geometry(board, 104.7, bt, 754.4, bh)
        set_geometry(orig_sh, tx, orig_top, tw, actual_h + 8.0)

        cite_sh = None
        if show_cite:
            cite = spec.get('citation') or _default_lesson_citation(self.meta)
            cite_sh = orig_sh.Duplicate().Item(1)
            cite_sh.Name = '研读｜出处'
            set_geometry(cite_sh, 104.7 + 44.0, cy, 754.4 - 94.0, 28)
            set_text_box(cite_sh, cite, font=BODY, size=18, line=24, align=3, color=GRAY)
            place_frame_citation(cite_sh, 104.7, bt, 754.4, bh, right_pad=50.0, body_sh=orig_sh, bottom_pad_override=cite_bot_pad)

        rects = apply_marks(s, material, orig_sh, spec.get('marks') or ([spec['highlight']] if spec.get('highlight') else []), prefix='研读｜刷条｜', height_ratio=self._brush_ratio('study_wide'))
        apply_red(orig_sh, spec.get('red', []))
        apply_inline_notes(s, orig_sh, spec.get('inline_notes'))

        if spec.get('translation'):
            place_translation_tag(s, material, spec['translation'], default_rect=(180.0, bt + bh + 12.0, 600.0, 48.0), anchor_rects=rects)
        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        if spec.get('focus_note'):
            place_board(s, material, {'kind': 'item36', 'text': spec['focus_note']}, layout='bottom', bottom_y=board_y)
        if spec.get('theme_tag'):
            place_theme_tag(s, material, spec['theme_tag'])
        if spec.get('sequence_cards'):
            place_sequence_cards(s, material, spec['sequence_cards'], default_y=board_y if board_y is not None else 338.0)
        if spec.get('board'):
            b_gid = (self._continuity_groups.get('board_group_by_idx') or {}).get(self._cur_slide_idx)
            place_board(s, material, spec['board'], layout='bottom', bottom_y=board_y,
                        group_lock=self._board_group_locks.get(b_gid))
        if spec.get('callout') or spec.get('callouts'):
            frame_obs = group_lines(char_boxes(orig_sh))
            if cite_sh is not None:
                frame_obs.append(ink_box(cite_sh))
            if board_y is not None and bottom_board_h > 0:
                frame_obs.append((100.0, board_y - 6.0, 865.0, board_y + bottom_board_h + 6.0))
            place_callout(s, material, spec.get('callouts') or spec.get('callout'),
                          anchor_rects=rects, blocked=frame_obs, text_sh=orig_sh,
                          frame_rect=(104.7, bt, 754.4, bh))
        return s

    def build_prompt(self, deck, material, spec):
        s = self._page_from(deck, SHARED, 1)
        keep_ids(s, {4, 5, 14})
        by_id(s, 4).Name, by_id(s, 5).Name, by_id(s, 14).Name = '交互｜背景', '交互｜横幅', '交互｜标题'
        set_group_text(s.Shapes.Item('交互｜标题'), spec.get('section', '语段研读'))
        _normalize_chrome(s, bg_name='交互｜背景', banner_name='交互｜横幅', title_name='交互｜标题')

        kind = spec.get('prompt_kind', 'think')  # default: high-contrast two-tone 想一想 board (item04); 'bar' -> item03
        if kind in ('bar', 'question_bar'):
            q = clone_preinjected(s, 'M', 4, 15, fallback_deck=material, fallback_paste=paste)
            q.Name = '交互｜提问横条'
            q_txt = normalize(spec['question'])
            q_lines = max(1, math.ceil(len(q_txt) / 23))
            qh = 64.0 if q_lines == 1 else (96.0 if q_lines == 2 else 128.0)
            qy = (142.0 if spec.get('answer') else (268.0 - qh / 2))
            set_geometry(q, 110.0, qy, 740.0, qh)
            qsz = 24 if q_lines == 1 else (22 if q_lines == 2 else 20)
            _style_question_bar(q, q_txt, size=qsz)
        else:
            q = clone_preinjected(s, 'M', 4, 14, fallback_deck=material, fallback_paste=paste)
            q.Name = '交互｜思考板'
            default_lbl = '读一读：' if kind == 'reading_task' else '想一想：'
            q_label = spec.get('prompt_title', default_lbl)
            q_text = normalize(spec['question'])
            has_ans = bool(spec.get('answer'))
            qy = 135 if has_ans else 168
            qh = 175 if has_ans else 200
            set_geometry(q, 130, qy, 700, qh)
            text_items = [sh for sh in walk_text_shapes(q) if words(sh).strip()]
            if len(text_items) >= 2:
                lbl_sz = 25 if has_ans else 30
                qsz = (24 if len(q_text) <= 22 else 22) if has_ans else (32 if len(q_text) <= 18 else (28 if len(q_text) <= 32 else 24))
                text_items[0].TextFrame.TextRange.Text = q_label
                text_items[0].TextFrame2.WordWrap = 0
                set_geometry(text_items[0], 178, qy + (26 if has_ans else 34), 240, lbl_sz + 12)
                text_items[0].TextFrame2.TextRange.Font.Size = lbl_sz
                set_geometry(text_items[1], 178, qy + (68 if has_ans else 86), 604, qh - (84 if has_ans else 108))
                set_text_box(text_items[1], q_text, font=BODY, size=qsz, line=round(qsz * 1.42, 1), align=1, indent=0, color=DARK, anchor=3)
            else:
                set_group_text(q, f'{q_label}\r{q_text}')

        if spec.get('answer'):
            raw_ans = clone_preinjected(s, 'M', 3, 16, fallback_deck=material, fallback_paste=paste)
            if raw_ans.Type == 6:
                parts = list(raw_ans.Ungroup())
                ans = parts[0]
                for extra in parts[1:]:
                    extra.Delete()
            else:
                ans = raw_ans
            ans.Name = '交互｜揭晓板'
            set_geometry(ans, 145, 248 if kind in ('bar', 'question_bar') else 340, 670, 165)
            set_text_box(ans, spec['answer'], font=BODY, size=24, line=36, align=1, indent=48, anchor=3)

        if spec.get('callout'):
            place_callout(s, material, spec['callout'])
        return s

    def build_appreciation(self, deck, material, spec):
        s = self._page_from(deck, LEVEL_MASTERS['L1'], 30)
        keep_ids(s, {4, 5, 12, 16, 18, 19})
        by_id(s, 4).Name, by_id(s, 5).Name, by_id(s, 12).Name = '品读｜背景', '品读｜横幅', '品读｜标题'
        board = by_id(s, 16)
        board.Name = '品读｜原文框'
        body_sh = by_id(s, 18)
        body_sh.Name = '品读｜原文'
        title_sh = by_id(s, 19)
        title_sh.Name = '品读｜篇名'
        set_group_text(s.Shapes.Item('品读｜标题'), spec.get('section', '人物品读'))
        _normalize_chrome(s, bg_name='品读｜背景', banner_name='品读｜横幅', title_name='品读｜标题')

        # Dynamic green frame sizing: only slides with an ACTUAL bottom board reserve bottom space;
        # bare reserve_bottom without a board never shoves the green frame up leaving a giant empty bottom void!
        b = spec.get('board')
        needs_bottom_space, btype, bottom_board_h = _detect_bottom_board(spec)
        # Match finalized PPTs: appreciation green frames do NOT show a redundant title inside unless explicitly requested
        hide_title = not bool(spec.get('show_title', False))
        # Auto-detect fulltext reuse: if appreciation displays the full lesson text (or requests reuse_fulltext),
        # keep the exact clean scroll fulltext layout from fulltext_slide instead of cramming 5 paragraphs into a green box!
        paragraphs = spec['paragraphs']
        full = '\r'.join(paragraphs)
        fulltext_match = False
        if self.fulltext_slide is not None:
            try:
                ft_txt = words(self.fulltext_slide.Shapes.Item('全文｜原文')).strip()
                if ft_txt and not spec.get('require_green_frame') and (spec.get('reuse_fulltext') or normalize(full).strip() == normalize(ft_txt).strip()):
                    fulltext_match = True
            except Exception:
                pass
        no_frame = bool(spec.get('no_frame') or fulltext_match)
        is_long_body = (len(full) > 110 or len(paragraphs) >= 4)

        pad_mode = spec.get('padding') or self.meta.get('padding', 'normal')
        show_cite = (not needs_bottom_space and not fulltext_match and spec.get('show_citation', True))
        cite_y = 376.0
        tx, tw = 187.0, 590.0
        frame_rect = None
        board_y = None

        if no_frame:
            board.Delete()
            if fulltext_match:
                title_sh.Delete()
                body_sh.Delete()
                for nm in ('全文｜原文', '全文｜篇名', '全文｜出处', '全文｜作者'):
                    # 除非显式设了 hide_title: true，否则全程保留篇名与作者固定不动（theme_tag 自动锚定到篇名右侧空白区）
                    if spec.get('hide_title') and nm in ('全文｜篇名', '全文｜作者'):
                        continue
                    # 带底部板书的无框品读页：底板占用出处区域，不再克隆出处避免压字露尾
                    if needs_bottom_space and nm == '全文｜出处':
                        continue
                    try:
                        src_sh = self.fulltext_slide.Shapes.Item(nm)
                    except Exception:
                        continue
                    dst_sh = clone_textbox(s, src_sh)
                    dst_sh.Name = nm
                body_sh = s.Shapes.Item('全文｜原文')
                hide_title = True
                body_max_h = 0
            elif hide_title:
                title_sh.Delete()
                set_geometry(body_sh, 116.0, 108.0, 728.0, 238.0 if needs_bottom_space else 330.0)
                body_max_h = 238 if needs_bottom_space else 330
            else:
                set_geometry(title_sh, 240.0, 74.0, 480.0, 38.0)
                set_geometry(body_sh, 116.0, 118.0, 728.0, 224.0 if needs_bottom_space else 318.0)
                body_max_h = 224 if needs_bottom_space else 318
            if not hide_title:
                app_title_sz = 22 if needs_bottom_space else 24
                set_text_box(title_sh, _clean_slide_title(spec.get('title') or self.meta['title']), font=BODY, size=app_title_sz, line=round(app_title_sz * 1.25, 1), align=2)
            if body_max_h > 0:
                for sz in ((30, 29, 28, 26, 25, 24) if len(full) <= 55 else (24, 22, 21, 20, 19, 18, 17, 16, 15, 14)):
                    set_text_box(body_sh, full, font=BODY, size=sz, line_multiple=1.35 if sz >= 19 else 1.28, align=4, indent=sz * 2, after=4, anchor=3 if hide_title else 1)
                    actual_h = ink_height(body_sh)
                    if actual_h <= body_max_h:
                        break
        else:
            # All framed appreciation slides share the EXACT same smart_left_layout & unified optical vertical centering as study_wide
            if hide_title:
                title_sh.Delete()
            else:
                app_title_sz = 22 if needs_bottom_space else 24
                set_text_box(title_sh, _clean_slide_title(spec.get('title') or self.meta['title']), font=BODY, size=app_title_sz, line=round(app_title_sz * 1.25, 1), align=2)

            frame_l, frame_w = (96.0, 768.0) if is_long_body else (104.7, 754.4)
            max_frame_h = 268.0 if needs_bottom_space else (386.0 if is_long_body else 352.0)
            base_top = 84.0 if needs_bottom_space else (88.0 if is_long_body else 112.0)
            top_res = 34.0 if needs_bottom_space else (68.0 if not hide_title else 44.0)
            bot_res = 34.0 if needs_bottom_space else (94.0 if show_cite else 44.0)
            n_full = len(full)
            app_cands = (26, 25, 24, 22, 20) if n_full <= 55 else ((24, 23, 22, 20, 18.5, 17) if n_full <= 110 else (21, 20, 19, 18, 17, 16, 15, 14))
            app_cands = self._cap_study_cands('appreciation', app_cands)
            set_geometry(board, frame_l, base_top, frame_w, max_frame_h)
            tx, tw, sz, actual_h = smart_left_layout(
                body_sh, full,
                frame_left=frame_l, frame_width=frame_w, frame_top=base_top, frame_height=max_frame_h,
                top_reserve=top_res, bottom_reserve=bot_res,
                min_side_pad=54.0 if is_long_body else 60.0,
                max_fill_ratio=0.83 if n_full <= 110 else 0.85,
                sz_cands=app_cands,
                line_ratio_fn=self._shift_line_fn('appreciation', lambda x: 1.38 if x >= 24 else (1.35 if x >= 21 else 1.28)),
                width_deltas=(0.0, 10.0, -8.0, -16.0),
                padding=pad_mode,
                lock_size=True,
                width_offset=float(self._ovr('appreciation', 'body_width_delta', 0.0) or 0.0),
            )
            cite_gap, cite_h = (16.0, 24.0) if show_cite else (0.0, 0.0)
            title_block = 36.0 if not hide_title else 0.0
            alock = self._app_frame_locks.get(needs_bottom_space)
            if alock is not None:
                frame_l, frame_w = float(alock['frame_l']), float(alock['frame_w'])
                bh, bt, board_y = float(alock['bh']), float(alock['bt']), alock['board_y']
                block_top = float(alock['block_top'])
                orig_top = float(alock['orig_top'])
                cite_y = float(alock['cite_y'])
                avail_bot = (cite_y - 14.0) if show_cite else (bt + bh - 22.0)
                if orig_top + actual_h > avail_bot:
                    orig_top = max(bt + 16.0 + title_block, avail_bot - actual_h)
            else:
                block_h = title_block + actual_h + cite_gap + cite_h
                raw_bh = max(210.0, min(max_frame_h, block_h + 76.0)) if needs_bottom_space else max(248.0, min(max_frame_h, block_h + 110.0))
                bh, bt, board_y = _center_framed_scroll(raw_bh, max_frame_h, bottom_board_h)
                app_cite_pad = self._ovr('appreciation', 'cite_bottom_pad', None)
                app_y_off = float(self._ovr('appreciation', 'body_y_offset', 0.0) or 0.0)
                white_h = bh - 32.0
                block_top = bt + 16.0 + max(14.0, (white_h - block_h) * 0.42 + app_y_off)
                orig_top = block_top + title_block
                cite_y = bt + bh - (float(app_cite_pad) + 42.0 if app_cite_pad is not None else 74.0)
            frame_rect = (frame_l, bt, frame_w, bh)
            set_geometry(board, frame_l, bt, frame_w, bh)
            if not hide_title:
                set_geometry(title_sh, 240.0, block_top, 480.0, 32.0)
            set_geometry(body_sh, tx, orig_top, tw, actual_h + 8.0)

        cite_sh = None
        if show_cite:
            cite = spec.get('citation') or _default_lesson_citation(self.meta)
            cite_sh = body_sh.Duplicate().Item(1)
            cite_sh.Name = '品读｜出处'
            if frame_rect is not None:
                fl, ft, fw, fh = frame_rect
                set_geometry(cite_sh, fl + 44.0, cite_y, fw - 94.0, 28)
                set_text_box(cite_sh, cite, font=BODY, size=18, line=24, align=3, color=GRAY)
                place_frame_citation(cite_sh, fl, ft, fw, fh, right_pad=50.0, body_sh=body_sh, bottom_pad_override=self._ovr('appreciation', 'cite_bottom_pad', None))
            else:
                set_geometry(cite_sh, 84.0 + 30.0, cite_y, 792.0 - 60.0, 28)
                set_text_box(cite_sh, cite, font=BODY, size=18, line=24, align=3, color=GRAY)
                align_citation_to_board(cite_sh, 84.0, 792.0, right_pad=30.0)

        rects = apply_marks(s, material, body_sh, spec.get('marks', []), prefix='品读｜刷条｜',
                            height_ratio=self._brush_ratio('appreciation'),
                            default_color=spec.get('color') or 'blue')
        apply_red(body_sh, spec.get('red', []))
        apply_inline_notes(s, body_sh, spec.get('inline_notes'))
        if spec.get('translation'):
            place_translation_tag(s, material, spec['translation'], default_rect=(180.0, 396.0, 600.0, 48.0), anchor_rects=rects)
        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        if spec.get('focus_note'):
            place_board(s, material, {'kind': 'item36', 'text': spec['focus_note']}, layout='bottom', bottom_y=board_y)
        if spec.get('theme_tag'):
            tt_spec = spec['theme_tag']
            def_st = 'viewpoint_dashed' if fulltext_match else 'l1_orange'
            sec_nm = str(spec.get('section') or '').strip()
            eff_st = def_st if isinstance(tt_spec, str) else (tt_spec.get('style') or def_st) if isinstance(tt_spec, dict) else def_st
            place_theme_tag(s, material, tt_spec, default_style=def_st,
                            locked_max_len=self._theme_tag_max_len.get((sec_nm, eff_st)))
        if spec.get('sequence_cards'):
            place_sequence_cards(s, material, spec['sequence_cards'], default_y=board_y if board_y is not None else (338.0 if needs_bottom_space else 156.0))
        if b:
            b_gid = (self._continuity_groups.get('board_group_by_idx') or {}).get(self._cur_slide_idx)
            place_board(s, material, b, layout='bottom' if needs_bottom_space else 'center', bottom_y=board_y,
                        group_lock=self._board_group_locks.get(b_gid))

        if spec.get('callout') or spec.get('callouts'):
            obs = group_lines(char_boxes(body_sh))
            if cite_sh is not None:
                obs.append(ink_box(cite_sh))
            for meta_nm in ('全文｜篇名', '全文｜作者', '全文｜出处', '品读｜篇名', '品读｜出处'):
                try:
                    obs.append(ink_box(s.Shapes.Item(meta_nm)))
                except Exception:
                    pass
            for sh_it in s.Shapes:
                if sh_it.Name.startswith(('主题标签｜', '备注标签｜')):
                    obs.append((sh_it.Left, sh_it.Top, sh_it.Left + sh_it.Width, sh_it.Top + sh_it.Height))
            if board_y is not None and bottom_board_h > 0:
                obs.append((100.0, board_y - 6.0, 865.0, board_y + bottom_board_h + 6.0))
            place_callout(s, material, spec.get('callouts') or spec.get('callout'),
                          anchor_rects=rects, blocked=obs, text_sh=body_sh, frame_rect=frame_rect)
        return s

    def build_table(self, deck, material, spec):
        """Native editable table slide (e.g. 人物｜行为 contrast, 宴前/宴中/宴后 structure, seating/camp summary)."""
        s = self._page_from(deck, SHARED, 1)
        keep_ids(s, {4, 5, 14})
        by_id(s, 4).Name, by_id(s, 5).Name, by_id(s, 14).Name = '表格｜背景', '表格｜横幅', '表格｜标题'
        set_group_text(s.Shapes.Item('表格｜标题'), spec.get('section', '古文通读'))
        _normalize_chrome(s, bg_name='表格｜背景', banner_name='表格｜横幅', title_name='表格｜标题')
        has_bottom = bool(spec.get('board'))
        has_tag = bool(spec.get('theme_tag'))
        t_gid = (self._continuity_groups.get('table_group_by_idx') or {}).get(self._cur_slide_idx)
        t_lock = self._table_group_locks.get(t_gid) if t_gid else None
        if t_lock is not None:
            tbl_box = t_lock['box']
            tx, top_y, tw, tbl_h = tbl_box
        else:
            tx, tw = 134.0, 684.0
            top_y = 134.0 if has_tag else 148.0
            tbl_h = (200.0 if has_bottom else 268.0) - (16.0 if has_tag else 0.0)
            tbl_box = (tx, top_y, tw, tbl_h)
        tbl_spec = spec.get('table') or spec
        place_native_table(s, tbl_spec, box=tbl_box, table_lock=t_lock)
        if has_tag:
            sec_nm = str(spec.get('section') or '').strip()
            tt_spec = spec['theme_tag']
            eff_st = 'l1_orange' if isinstance(tt_spec, str) else (tt_spec.get('style') or 'l1_orange') if isinstance(tt_spec, dict) else 'l1_orange'
            place_theme_tag(s, material, tt_spec, locked_max_len=self._theme_tag_max_len.get((sec_nm, eff_st)))
        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        if has_bottom:
            b_gid = (self._continuity_groups.get('board_group_by_idx') or {}).get(self._cur_slide_idx)
            place_board(s, material, spec['board'], layout='bottom', group_lock=self._board_group_locks.get(b_gid))
        if spec.get('callout') or spec.get('callouts'):
            place_callout(s, material, spec.get('callouts') or spec.get('callout'),
                          blocked=[(tx - 14.0, top_y - 14.0, tx + tw + 14.0, top_y + tbl_h + 14.0)])
        return s

    def build_board(self, deck, material, spec):
        """Standalone native component slide for full-focus boards (item01..item11, item26 sequence cards, badges, etc.)."""
        s = self._page_from(deck, SHARED, 1)
        keep_ids(s, {4, 5, 14})
        by_id(s, 4).Name, by_id(s, 5).Name, by_id(s, 14).Name = '组件｜背景', '组件｜横幅', '组件｜标题'
        set_group_text(s.Shapes.Item('组件｜标题'), spec.get('section', '语段研读'))
        _normalize_chrome(s, bg_name='组件｜背景', banner_name='组件｜横幅', title_name='组件｜标题')
        if spec.get('show_lesson_title') and self.fulltext_slide is not None:
            for nm in ('全文｜篇名', '全文｜作者'):
                try:
                    src_sh = self.fulltext_slide.Shapes.Item(nm)
                except Exception:
                    continue
                dst_sh = clone_textbox(s, src_sh)
                dst_sh.Name = nm
        if spec.get('theme_tag'):
            sec_nm = str(spec.get('section') or '').strip()
            tt_spec = spec['theme_tag']
            eff_st = 'l1_orange' if isinstance(tt_spec, str) else (tt_spec.get('style') or 'l1_orange') if isinstance(tt_spec, dict) else 'l1_orange'
            place_theme_tag(s, material, tt_spec, locked_max_len=self._theme_tag_max_len.get((sec_nm, eff_st)))
        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        if spec.get('sequence_cards'):
            place_sequence_cards(s, material, spec['sequence_cards'], default_y=152.0)
        if spec.get('board'):
            b_gid = (self._continuity_groups.get('board_group_by_idx') or {}).get(self._cur_slide_idx)
            place_board(s, material, spec['board'], layout='center', group_lock=self._board_group_locks.get(b_gid))
        if spec.get('callout') or spec.get('callouts'):
            obs = [(sh_it.Left, sh_it.Top, sh_it.Left + sh_it.Width, sh_it.Top + sh_it.Height)
                   for sh_it in s.Shapes if sh_it.Name.startswith(('板子｜', '序列卡', '全文｜篇名', '全文｜作者', '主题标签｜', '备注标签｜'))]
            place_callout(s, material, spec.get('callouts') or spec.get('callout'), blocked=obs)
        return s

    def build_summary(self, deck, material, spec):
        s = self._page_from(deck, SHARED, 16)
        by_id(s, 5).Name = '总结｜背景'
        upper_lbl_sh = by_id(s, 7)
        lower_lbl_sh = by_id(s, 8)
        upper_lbl_sh.Name = '总结｜上栏标签'
        lower_lbl_sh.Name = '总结｜下栏标签'
        upper_sh = by_id(s, 6)
        lower_sh = by_id(s, 9)
        upper_sh.Name = '总结｜文言知识'
        lower_sh.Name = '总结｜品读收获'
        v_line = by_id(s, 10)
        h_line = by_id(s, 11)
        v_line.Name = '总结｜竖虚线'
        h_line.Name = '总结｜横虚线'

        upper_lbl = spec.get('upper_label') or '文言知识'
        lower_lbl = spec.get('lower_label')
        if not lower_lbl:
            # Summary lower-left label keeps "品读" first: 人物品读 -> 品读人物, 道理品读 -> 品读道理
            third_sec = next(
                (m['section'] for m in reversed(self.state_map) if m.get('section') and m['section'] not in ('古文通读', '语段研读', '总结与收获')),
                ''
            )
            if third_sec.endswith('品读') and len(third_sec) > 2:
                lower_lbl = '品读' + third_sec[:-2]
            elif third_sec:
                lower_lbl = '品读收获'
            else:
                lower_lbl = '品读收获'

        # Inner cream board bounds from SHARED slide 16 dashed connectors
        board_l, board_r = 69.5, 888.0
        board_t, board_b = 99.1, 470.6
        board_h = board_b - board_t
        content_r = 874.0

        raw_k = spec['knowledge']
        k_lines = [normalize_pinyin_parens(x) for x in raw_k] if isinstance(raw_k, list) else normalize_pinyin_parens(raw_k)
        takeaway = spec['takeaway']
        is_list = isinstance(k_lines, list)

        # Auto-select column count (1 / 2 / 3) based on item count & average length
        cols = spec.get('columns')
        if cols is None and is_list:
            n_k = len(k_lines)
            avg_len = sum(len(x) for x in k_lines) / max(1, n_k)
            if n_k >= 13 and avg_len <= 15.0:
                cols = 3
            elif n_k >= 6 and avg_len <= 20.0:
                cols = 2
            else:
                cols = 1
        cols = max(1, min(3, int(cols or 1))) if is_list else 1

        # Dynamically choose vertical dashed divider X based on content density (or explicit override)
        if spec.get('divider_x') is not None:
            div_x = max(215.0, min(310.0, float(spec['divider_x'])))
        elif cols == 3:
            div_x = 240.0
        else:
            div_x = 270.0  # Matches native SHARED slide 16 proportion

        side_pad = 20.0 if cols == 3 else 44.0
        base_left = div_x + side_pad
        base_right = board_r - side_pad
        avail_w = base_right - base_left
        lower_left = base_left
        lower_w = avail_w
        upper_left = base_left
        upper_total_w = avail_w
        gap = 16.0 if cols == 3 else (40.0 if cols == 2 else 0.0)
        col_w = (upper_total_w - gap * (cols - 1)) / cols

        def est_w(s):
            return sum(0.55 if (ord(ch) < 128 or ch in 'āáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜü') else 1.0 for ch in s)

        def alloc_col_widths(chunks_list, sz):
            """Allocate column widths proportionally to each column's longest line so slightly longer definitions don't orphan-wrap."""
            n_c = len(chunks_list)
            usable = upper_total_w - gap * max(0, n_c - 1)
            if n_c <= 1:
                return [usable]
            needs = [max(72.0, max((est_w(x) * (sz * 1.02) + 16.0 for x in ch), default=80.0)) for ch in chunks_list]
            tot_need = sum(needs)
            if tot_need <= usable:
                slack = (usable - tot_need) / n_c
                return [w + slack for w in needs]
            min_cw = max(110.0, usable / n_c * 0.72)
            scaled = [max(min_cw, usable * (w / max(1.0, tot_need))) for w in needs]
            scale_fix = usable / max(1.0, sum(scaled))
            return [w * scale_fix for w in scaled]

        def balance_chunks(items, n_cols, cw, sz):
            """Partition items sequentially into n_cols visually balanced columns by estimated wrapped lines."""
            if n_cols <= 1 or len(items) <= n_cols:
                return [[x] for x in items] if len(items) <= n_cols else [items]
            cpl = max(5.0, cw / (sz * 1.02))
            weights = [max(1, math.ceil(est_w(x) / cpl)) for x in items]
            n = len(items)
            if n_cols == 2:
                best_split = None
                for i in range(1, n):
                    w1, w2 = sum(weights[:i]), sum(weights[i:])
                    key = (max(w1, w2), abs(w1 - w2), -i)
                    if best_split is None or key < best_split[0]:
                        best_split = (key, [items[:i], items[i:]])
                return best_split[1]
            # 3 columns
            best_split = None
            for i in range(1, n - 1):
                w1 = sum(weights[:i])
                for j in range(i + 1, n):
                    w2 = sum(weights[i:j])
                    w3 = sum(weights[j:])
                    m = max(w1, w2, w3)
                    # Slight preference for col1 >= col2 >= col3 (natural reading waterfall)
                    order_pen = (0.5 if w3 > w1 else 0.0) + (0.2 if w2 > w1 + 1 else 0.0)
                    spread = (w1 - m) ** 2 + (w2 - m) ** 2 + (w3 - m) ** 2
                    key = (m, spread + order_pen, abs(i - (j - i)))
                    if best_split is None or key < best_split[0]:
                        best_split = (key, [items[:i], items[i:j], items[j:]])
            return best_split[1]

        sum_lr_delta = float(self._ovr('summary', 'line_spacing_delta', 0.0) or 0.0)
        # Pre-measure lower takeaway height across candidate font sizes (flush-left, indent=0 so upper & lower share 1 crisp left spine)
        lower_cands = self._shift_sz_cands('summary', (24, 23, 22, 21, 20, 19, 18, 17, 16))
        lower_metrics = []
        set_geometry(lower_sh, lower_left, 320.0, lower_w, 200.0)
        for lsz in lower_cands:
            lline = round(lsz * max(1.20, min(1.65, 1.42 + sum_lr_delta)), 1)
            set_text_box(lower_sh, takeaway, font=BODY, size=lsz, line=lline, align=1, indent=0, anchor=1)
            lh = ink_height(lower_sh)
            lower_metrics.append((lsz, lline, lh))

        # Pre-create column boxes if multi-column
        col_boxes = [upper_sh]
        if is_list and cols >= 2:
            for c_idx in range(1, min(cols, len(k_lines))):
                dup = upper_sh.Duplicate().Item(1)
                dup.Name = f'总结｜文言知识｜列{c_idx + 1}'
                col_boxes.append(dup)

        # Measure upper knowledge height across candidate font sizes
        raw_upper_cands = (20, 19, 18.5, 18, 17, 16, 15, 14) if cols == 3 else (24, 23, 22, 21, 20, 19, 18, 17, 16, 15)
        upper_cands = self._shift_sz_cands('summary', raw_upper_cands)
        upper_metrics = []
        for usz in upper_cands:
            base_ur = (1.36 if cols == 3 else (1.42 if cols == 2 else 1.44)) + sum_lr_delta
            uline = round(usz * max(1.20, min(1.65, base_ur)), 1)
            if is_list and cols >= 2:
                chunks = balance_chunks(k_lines, len(col_boxes), col_w, usz)
                col_ws = alloc_col_widths(chunks, usz)
                max_ch = 0.0
                orphan_wraps = 0
                cx_tmp = upper_left
                for c_idx, (box, ch_lines, cw_i) in enumerate(zip(col_boxes, chunks, col_ws)):
                    set_geometry(box, cx_tmp, board_t + 16.0, cw_i, 300.0)
                    set_text_box(box, '\r'.join(ch_lines), font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1)
                    max_ch = max(max_ch, ink_height(box))
                    n_lines = native_lines(box)
                    if len(n_lines) > len(ch_lines):
                        for ln_obj in n_lines:
                            ln_t = ln_obj.Text.strip()
                            if ln_t and '：' not in ln_t and ':' not in ln_t:
                                cjk_n = sum(1 for ch in ln_t if '\u4e00' <= ch <= '\u9fff')
                                orphan_wraps += 2 if cjk_n <= 2 else 1
                    cx_tmp += cw_i + gap
                upper_metrics.append((usz, uline, max_ch, chunks, orphan_wraps))
            else:
                k_text = '\r'.join(k_lines) if is_list else k_lines
                set_geometry(upper_sh, upper_left, board_t + 16.0, upper_total_w, 300.0)
                set_text_box(upper_sh, k_text, font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1)
                uh = ink_height(upper_sh)
                upper_metrics.append((usz, uline, uh, None, 0))

        # Jointly pick the most readable & harmonious (upper_sz, lower_sz, div_y)
        fixed_div_y = float(spec['divider_y']) if spec.get('divider_y') is not None else None
        preferred_div = board_t + board_h * 0.56  # ~307pt, matches SHARED slide 16's 304.7pt proportion
        best_choice = None
        for u_rank, (usz, uline, uh, chunks, orphan_wraps) in enumerate(upper_metrics):
            for l_rank, (lsz, lline, lh) in enumerate(lower_metrics):
                if fixed_div_y is not None:
                    div_y = max(200.0, min(388.0, fixed_div_y))
                    u_avail = div_y - board_t
                    l_avail = board_b - div_y
                    if uh + 24.0 > u_avail or lh + 24.0 > l_avail:
                        continue
                else:
                    min_u_band = uh + 38.0
                    min_l_band = lh + 36.0
                    if min_u_band + min_l_band > board_h:
                        continue
                    lo_y = max(220.0, board_t + min_u_band)
                    hi_y = min(372.0, board_b - min_l_band)
                    if lo_y > hi_y:
                        continue
                    slack = board_h - (uh + lh)
                    natural_div = board_t + uh + max(19.0, min(slack - 36.0, slack * 0.52) / 2.0) * 2.0
                    # Blend gently toward SHARED's balanced 56:44 split when both bands have generous room
                    if lo_y <= preferred_div <= hi_y:
                        div_y = max(lo_y, min(hi_y, preferred_div * 0.65 + natural_div * 0.35))
                    else:
                        div_y = max(lo_y, min(hi_y, natural_div))
                # Score: prioritize crisp readable upper_sz & lower_sz + zero orphan line wraps
                harmony_pen = abs(lsz - usz) * 1.8
                score = u_rank * 4.0 + l_rank * 2.5 + harmony_pen + orphan_wraps * 14.0
                if best_choice is None or score < best_choice[0]:
                    best_choice = (score, usz, uline, uh, chunks, lsz, lline, lh, div_y)

        if best_choice is None:
            # Fallback to smallest measured sizes
            usz, uline, uh, chunks, _ = upper_metrics[-1]
            lsz, lline, lh = lower_metrics[-1]
            div_y = fixed_div_y if fixed_div_y is not None else max(220.0, min(372.0, board_t + board_h * (uh / max(1.0, uh + lh))))
        else:
            _, usz, uline, uh, chunks, lsz, lline, lh, div_y = best_choice

        # Position vertical & horizontal dashed dividers cleanly
        set_geometry(v_line, div_x, board_t, 0.0, board_h)
        set_geometry(h_line, board_l, div_y, board_r - board_l, 0.0)

        # Measure real ink widths of both upper block and lower takeaway, then compute ONE shared optical left spine
        u_band_h = div_y - board_t
        l_band_h = board_b - div_y
        u_top = board_t + max(14.0, (u_band_h - uh) * 0.48)
        l_top = div_y + max(14.0, (l_band_h - lh) * 0.48)

        # Measure lower takeaway actual width first
        set_geometry(lower_sh, base_left, l_top, avail_w, max(36.0, lh + 10.0))
        set_text_box(lower_sh, takeaway, font=BODY, size=lsz, line=lline, align=1, indent=0, anchor=1)
        l_ink_l, _, l_ink_r, _ = ink_box(lower_sh)
        l_ink_w = max(0.0, l_ink_r - l_ink_l)

        if is_list and cols >= 2 and chunks:
            col_ws_final = alloc_col_widths(chunks, usz)
            col_ink_ws = []
            cx_m = base_left
            for c_idx, (box, ch_lines, cw_i) in enumerate(zip(col_boxes, chunks, col_ws_final)):
                set_geometry(box, cx_m, u_top, cw_i, max(36.0, uh + 10.0))
                set_text_box(box, '\r'.join(ch_lines), font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1)
                il, _, ir, _ = ink_box(box)
                col_ink_ws.append(min(cw_i, max(40.0, ir - il)))
                cx_m += cw_i + gap
            sum_col_w = sum(col_ink_ws)
            spare_w = max(0.0, avail_w - sum_col_w)
            # Keep inter-column gutter crisp & comfortable (never a 130pt empty canyon)
            tight_gap = max(20.0 if cols == 3 else 40.0, min(38.0 if cols == 3 else 64.0, spare_w / (cols + 0.6)))
            if sum_col_w + tight_gap * (cols - 1) > avail_w:
                tight_gap = max(14.0, (avail_w - sum_col_w) / max(1, cols - 1))
            u_block_w = sum_col_w + tight_gap * (cols - 1)
            group_w = max(u_block_w, l_ink_w)
            extra_x = max(0.0, avail_w - group_w)
            content_left = base_left + min(42.0, extra_x * 0.45)
            cur_x = content_left
            for c_idx, (box, ch_lines, cw_ink, cw_alloc) in enumerate(zip(col_boxes, chunks, col_ink_ws, col_ws_final)):
                box_w = min(base_right - cur_x, max(cw_ink + 16.0, cw_alloc if c_idx == len(chunks) - 1 else cw_ink + 14.0))
                set_geometry(box, cur_x, u_top, box_w, max(36.0, uh + 10.0))
                set_text_box(box, '\r'.join(ch_lines), font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1)
                cur_x += cw_ink + tight_gap
        else:
            k_text = '\r'.join(k_lines) if is_list else k_lines
            set_geometry(upper_sh, base_left, u_top, avail_w, max(36.0, uh + 10.0))
            set_text_box(upper_sh, k_text, font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1)
            ul, _, ur, _ = ink_box(upper_sh)
            u_block_w = max(0.0, ur - ul)
            group_w = max(u_block_w, l_ink_w)
            extra_x = max(0.0, avail_w - group_w)
            content_left = base_left + min(42.0, extra_x * 0.45)
            set_geometry(upper_sh, content_left, u_top, base_right - content_left, max(36.0, uh + 10.0))
            set_text_box(upper_sh, k_text, font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1)

        # Apply final lower layout at the EXACT same content_left spine (flush alignment with upper block)
        lower_avail_w = max(180.0, base_right - content_left)
        set_geometry(lower_sh, content_left, l_top, lower_avail_w, max(36.0, lh + 10.0))
        set_text_box(lower_sh, takeaway, font=BODY, size=lsz, line=lline, align=1, indent=0, anchor=1)
        lh_final = ink_height(lower_sh)
        l_top_final = div_y + max(14.0, (l_band_h - lh_final) * 0.48)
        set_geometry(lower_sh, content_left, l_top_final, lower_avail_w, max(36.0, lh_final + 10.0))

        # Dynamically size & center the two orange section labels in the left column
        left_w = div_x - board_l
        max_lbl_len = max(len(upper_lbl), len(lower_lbl), 4)
        if spec.get('label_size') is not None:
            lbl_sz = float(spec['label_size'])
        else:
            lbl_sz = 20.0
            for cand_lbl in (28.0, 26.0, 24.0, 22.0, 20.0):
                if max_lbl_len * cand_lbl <= left_w - 46.0:
                    lbl_sz = cand_lbl
                    break
        lbl_h = lbl_sz * 1.55 + 8.0
        for lbl_sh, lbl_txt, band_t, band_h in (
            (upper_lbl_sh, upper_lbl, board_t, u_band_h),
            (lower_lbl_sh, lower_lbl, div_y, l_band_h),
        ):
            lbl_sh.TextFrame.TextRange.Text = normalize(lbl_txt)
            tf = lbl_sh.TextFrame2
            tf.WordWrap = 0
            tf.AutoSize = 0
            tf.VerticalAnchor = 3
            tf.MarginLeft = tf.MarginRight = 4
            tf.MarginTop = tf.MarginBottom = 2
            tr = tf.TextRange
            tr.Font.Size = lbl_sz
            tr.ParagraphFormat.Alignment = 2
            set_geometry(lbl_sh, board_l + 6.0, band_t + (band_h - lbl_h) / 2.0, left_w - 12.0, lbl_h)

        return s


def progress(message):
    print(f'[{time.strftime("%H:%M:%S")}] {message}', flush=True)


def _pick_extremal_slides(plan_slides: list[dict], geom_rep: dict) -> list[int]:
    """Select <=8 highest-density representative slides (plus any geometry-flagged pages) for 1-sheet review."""
    picks = []
    def add(p):
        if 1 <= p <= len(plan_slides) and p not in picks:
            picks.append(p)

    for e in geom_rep.get('errors', []) + geom_rep.get('warnings', []):
        add(int(e['page']))

    # Fulltext, densest reading, densest study_split, callout/longest study_wide, appreciation with board, table, summary
    for idx, sl in enumerate(plan_slides, 1):
        if sl.get('type') == 'fulltext':
            add(idx)
            break
    reading_cands = [(len(str(sl.get('label', '')) + str(sl.get('callout', ''))), idx)
                     for idx, sl in enumerate(plan_slides, 1) if sl.get('type') == 'reading']
    if reading_cands:
        add(max(reading_cands)[1])
    split_cands = [(len(sl.get('definitions', [])), idx)
                   for idx, sl in enumerate(plan_slides, 1) if sl.get('type') == 'study_split']
    if split_cands:
        add(max(split_cands)[1])
    wide_list = [((100 if (sl.get('callout') or sl.get('translation')) else 0) + len(sl.get('original', '')), idx)
                 for idx, sl in enumerate(plan_slides, 1) if sl.get('type') == 'study_wide']
    if wide_list:
        add(max(wide_list)[1])
    app_list = [((100 if (sl.get('board') or sl.get('callout')) else 0), idx)
                for idx, sl in enumerate(plan_slides, 1) if sl.get('type') == 'appreciation']
    if app_list:
        add(max(app_list)[1])
    for idx in range(len(plan_slides), 0, -1):
        if plan_slides[idx - 1].get('type') == 'board':
            add(idx)
            break
    for idx, sl in enumerate(plan_slides, 1):
        if sl.get('type') in ('table', 'summary'):
            add(idx)
    return sorted(picks[:8])


def _export_extremal_sheet(deck, slide_indices: list[int], sheet_path: Path, tmp_dir: Path):
    """Export <=8 key slides in-process (no second PPTX open!) and stitch 1 lightweight labeled JPEG."""
    if not slide_indices:
        return
    pngs = []
    for idx in slide_indices:
        p = tmp_dir / f'ext-{idx:03d}.png'
        deck.Slides.Item(idx).Export(str(p), 'PNG', 960, 540)
        pngs.append((idx, p))
    try:
        from PIL import Image, ImageDraw
        cols = 2 if len(pngs) <= 4 else 3
        rows = math.ceil(len(pngs) / cols)
        tw, th = 480, 270
        canvas = Image.new('RGB', (cols * tw, rows * th), (245, 242, 235))
        draw = ImageDraw.Draw(canvas)
        for k, (s_idx, fp) in enumerate(pngs):
            with Image.open(fp) as image:
                im = image.convert('RGB').resize((tw, th), Image.Resampling.LANCZOS)
            gx, gy = (k % cols) * tw, (k // cols) * th
            canvas.paste(im, (gx, gy))
            draw.rectangle([gx + 6, gy + 6, gx + 68, gy + 30], fill=(30, 30, 30))
            draw.text((gx + 14, gy + 11), f'P{s_idx:02d}', fill=(255, 255, 255))
        sheet_path.parent.mkdir(parents=True, exist_ok=True)
        canvas.save(str(sheet_path), format='JPEG', quality=82, optimize=True)
        progress(f'已同进程导出 {len(pngs)} 张极值页拼图 -> {sheet_path} ({sheet_path.stat().st_size // 1024} KB)')
    except ImportError:
        raise RuntimeError('生成巡检拼图需要安装 Pillow')


def patch_pages(plan, out_path, only_slides):
    from final_review import noted, ordered
    from zipfile import ZipFile
    slides = plan['slides']
    if not re.fullmatch(r'\s*\d+(?:\s*,\s*\d+)*\s*', only_slides):
        raise ValueError('--only-slides 请用逗号分隔正整数页码')
    targets = {int(v) for v in only_slides.split(',')}
    if min(targets) < 1 or max(targets) > len(slides):
        raise ValueError('局部重渲页码超出计划')
    if not out_path.is_file():
        raise ValueError('--only-slides 需指定已有成品')
    with ZipFile(out_path) as z:
        paths = ordered(z)
        if len(paths) != len(slides):
            raise ValueError('计划与成品页数不同，请整课重渲')
        for i, (path, spec) in enumerate(zip(paths, slides), 1):
            if i not in targets and noted(z, path).split() != spec.get('notes', '').split():
                raise ValueError(f'第 {i} 页备注与计划不符，请核对成品或整课重渲')
    work = targets.copy()
    if any(slides[i-1]['type'] in ('reading', 'appreciation') for i in targets):
        first = next((i for i, spec in enumerate(slides, 1) if spec['type']=='fulltext'), None)
        if first:
            work.add(first)
    return targets, sorted(work)


def review_deck(deck, slides, sheet, folder):
    from com_geometry_audit import audit_open_deck
    report = audit_open_deck(deck)
    progress(f"COM 几何检查：{report['error_count']} 错误，{report['warning_count']} 提醒")
    for item in report['errors'] + report['warnings']:
        print(f"P{item['page']:02d} {item['code']}：{item['message']}")
    if sheet:
        _export_extremal_sheet(deck, _pick_extremal_slides(slides, report), Path(sheet), Path(folder))
    return report


def render_plan(plan_path, out_pptx, state_map_path=None, recording_path=None, transcript_path=None, skip_gate=False, sample_pages=False, layout_overrides_path=None,
                *, only_slides=None, review_sheet_path=None, skip_geom_gate=False, style_preset=None, metrics_out_path=None):
    t_start = time.perf_counter()
    progress('读取规划与检查原稿')
    plan = json.loads(Path(plan_path).read_text(encoding='utf-8-sig'))
    raw_overrides = None
    if layout_overrides_path:
        raw_overrides = json.loads(Path(layout_overrides_path).read_text(encoding='utf-8-sig'))
    active_preset = style_preset or plan.get('style_preset') or 'prose_balanced'
    layout_overrides = resolve_layout_overrides(raw_overrides, style_preset=active_preset)
    if not skip_gate and not sample_pages:
        from harness_gate import check_plan
        gate_errors, gate_warnings = check_plan(plan, recording_path, transcript_path)
        for w in gate_warnings:
            print(f'[Harness提醒] {w}')
        if gate_errors:
            for e in gate_errors:
                print(f'[Harness拦截] {e}')
            raise SystemExit(1)
    if only_slides is not None and sample_pages:
        raise ValueError('--only-slides 不能与 --sample-pages 一起使用')
    if review_sheet_path and Path(review_sheet_path).suffix.lower() not in ('.jpg', '.jpeg'):
        raise ValueError('巡检拼图请使用 .jpg 或 .jpeg')
    all_slides = plan['slides']
    study_base_size = compute_study_base_size(all_slides)
    sampled = None
    if sample_pages:
        sampled = select_sample_slides(all_slides)
        plan = {**plan, 'slides': [spec for _, spec in sampled]}
        labels = ', '.join(f'P{idx:02d}({spec.get("type")})' for idx, spec in sampled)
        progress(f'样页抽检模式：仅渲染 {len(sampled)} 页代表版式 [{labels}]（体裁预设：{active_preset}）')
    level = plan['level']
    meta = {
        'title': plan['title'],
        'author': plan.get('author', ''),
        'book_citation': plan.get('book_citation', ''),
        'lesson_citation': plan.get('lesson_citation', f'——选自{plan["title"]}'),
    }
    out_path = Path(out_pptx).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)

    slides = plan['slides']
    sample_metrics = None
    targets = set()
    if only_slides is not None:
        targets, indices = patch_pages(plan, out_path, only_slides)
        plan = {**plan, 'slides': [slides[i-1] for i in indices]}

    clear_render_caches()
    progress(f'Stage 1/3 启动 PowerPoint，{level} 共 {len(plan["slides"])} 页')
    slide_injections = collect_slide_injections(plan, level)
    with quiet_powerpoint() as app, tempfile.TemporaryDirectory(prefix='render-lesson-', dir=out_path.parent) as work:
        renderer = LessonRenderer(app, level, meta, can_park=True, layout_overrides=layout_overrides, study_base_size=study_base_size)
        scratch = Path(work) / (uuid4().hex + '.pptx')
        shutil.copyfile(LEVEL_MASTERS[level], scratch)

        # Stage 1 (COM): scaffold all N base slides via cached in-memory duplicates (zero clipboard)
        deck = app.Presentations.Open(str(scratch), 0, 0, 0)
        try:
            initial_count = deck.Slides.Count
            renderer.scaffold_slides(deck, plan['slides'])
            for i in range(initial_count + renderer._parked_count, 0, -1):
                deck.Slides.Item(i).Delete()
            deck.Save()
        finally:
            if not deck.Saved:
                deck.Saved = True
            deck.Close()

        # Stage 2 (OOXML): pre-inject required native component prototypes directly into ZIP (~0.3s, zero clipboard)
        progress('Stage 2/3 注入原生组件')
        inject_sources = {'M': MATERIAL, 'S': SHARED}
        if any(src_key == 'L1' for items in slide_injections.values() for src_key, _, _ in items):
            inject_sources['L1'] = LEVEL_MASTERS['L1']
        injected_cnt = inject_prototypes(scratch, inject_sources, slide_injections)

        progress(f'Stage 3/3 已注入 {injected_cnt} 个组件，开始排版')
        # Stage 3 (COM): lay out text, marks, and boards in-place with zero Copy()/Paste()
        deck = app.Presentations.Open(str(scratch), 0, 0, 0)
        try:
            renderer.render_preinjected(deck, plan['slides'])
            if not targets:
                report = review_deck(deck, slides, review_sheet_path, work)
                if sample_pages and sampled is not None:
                    sample_metrics = collect_sample_metrics(
                        deck, sampled, style_preset=active_preset, effective_overrides=layout_overrides
                    )
                    print(format_sample_metrics_summary(sample_metrics), flush=True)
            progress('Stage 3/3 保存课件')
            deck.Save()
        finally:
            if not deck.Saved:
                deck.Saved = True
            deck.Close()

        if targets:
            merged = Path(work) / 'merged.pptx'
            shutil.copyfile(out_path, merged)
            deck = app.Presentations.Open(str(merged), 0, 0, 0)
            try:
                for local, page in enumerate(indices, 1):
                    if page in targets:
                        if deck.Slides.InsertFromFile(str(scratch), page-1, local, local) != 1:
                            raise ValueError(f'第 {page} 页插入失败')
                        deck.Slides.Item(page+1).Delete()
                report = review_deck(deck, slides, review_sheet_path, work)
                deck.Save()
            finally:
                deck.Saved = True
                deck.Close()
            scratch = merged
            renderer.state_map = [
                dict(page=i, type=spec['type'], section=spec.get('section',''), notes=spec.get('notes',''))
                for i, spec in enumerate(slides, 1)
            ]

        # Verify zero default placeholders before committing output
        progress('Stage 3/3 检查占位框并写入成品')
        check_placeholders(scratch)
        if not report['passed'] and not (skip_geom_gate or sample_pages):
            failed = out_path.with_suffix('.failed-geom.pptx')
            scratch.replace(failed)
            raise SystemExit(f'几何检查未通过，原成品未动，检查副本见 {failed}')
        scratch.replace(out_path)

    map_path = Path(state_map_path) if state_map_path else out_path.with_name('state-map.json')
    map_path.parent.mkdir(parents=True, exist_ok=True)
    state_payload = {
        'level': level,
        'title': meta['title'],
        'style_preset': active_preset,
        'slides': renderer.state_map,
        'geometry_audit': report,
    }
    if sample_metrics is not None:
        state_payload['sample_metrics'] = sample_metrics
        m_path = Path(metrics_out_path) if metrics_out_path else out_path.with_name(f'{out_path.stem}-metrics.json')
        m_path.parent.mkdir(parents=True, exist_ok=True)
        m_path.write_text(json.dumps(sample_metrics, ensure_ascii=False, indent=2), encoding='utf-8')
        progress(f'样页疏密体检单 -> {m_path}')
    map_path.write_text(json.dumps(state_payload, ensure_ascii=False, indent=2), encoding='utf-8')
    elapsed = time.perf_counter() - t_start
    progress(f'Rendered {len(renderer.state_map)} slides ({level}) in {elapsed:.1f}s '
          f'(0-clipboard, injected={injected_cnt}, cache: tpl={len(renderer._tpl_cache)}, '
          f'layout={len(_LAYOUT_CACHE)}, char={len(_CHAR_BOXES_CACHE)}) -> {out_path}')
    print(f'State map -> {map_path}')


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('plan', type=Path, help='整课规划 JSON 文件')
    p.add_argument('output', type=Path, help='输出的 .pptx 路径')
    p.add_argument('--state-map', type=Path, help='输出的 state-map.json 路径（默认同目录）')
    p.add_argument('--recording', type=Path, help='录音稿路径（启用逐句覆盖门禁）')
    p.add_argument('--transcript', type=Path, help='带标记逐字稿路径（启用【】标记去向门禁）')
    p.add_argument('--skip-gate', action='store_true', help='跳过 Harness 渲染前门禁')
    p.add_argument('--review-sheet', type=Path, help='输出最多 8 张关键页的 JPG 巡检拼图')
    p.add_argument('--only-slides', help='在已有成品上局部替换页码，如 26,33')
    p.add_argument('--no-geom-gate', action='store_true', help='记录几何错误但不阻断保存，仅供试排')
    p.add_argument('--sample-pages', action='store_true', help='仅渲染每个版式族的 1 张代表页，并输出疏密体检单')
    p.add_argument('--layout-overrides', type=Path, help='可选版式微调 JSON（同版式族全局生效，不改文字与切页）')
    p.add_argument('--style-preset', choices=tuple(STYLE_PRESETS), help='可选体裁预设起点：lyric_airy / prose_balanced / long_compact')
    p.add_argument('--metrics-out', type=Path, help='样页疏密体检 JSON 输出路径（默认 <output>-metrics.json）')
    args = p.parse_args()
    render_plan(
        args.plan,
        args.output,
        args.state_map,
        args.recording,
        args.transcript,
        args.skip_gate,
        sample_pages=args.sample_pages,
        layout_overrides_path=args.layout_overrides,
        only_slides=args.only_slides, review_sheet_path=args.review_sheet, skip_geom_gate=args.no_geom_gate,
        style_preset=args.style_preset, metrics_out_path=args.metrics_out,
    )


if __name__ == '__main__':
    main()
