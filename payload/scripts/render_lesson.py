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
}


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
    """Attach inline parenthesized pinyin right after the headword before '：' (e.g. 衣(yì)：穿。)."""
    py = (pinyin_str or '').strip().strip('()（）')
    if not py:
        return normalize_pinyin_parens(def_text)
    norm = normalize_pinyin_parens(def_text)
    if f'({py})' in norm:
        return norm
    for sep in ('：', ':'):
        pos = norm.find(sep)
        if pos > 0:
            return f'{norm[:pos]}({py}){norm[pos:]}'
    return f'{norm}({py})'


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
    cy_offset = line_pitch - 0.78 * size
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
                      width_deltas=None, padding='normal'):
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

    base_w = min(max_w, frame_width * eff_ratio)
    base_x = frame_cx - base_w / 2.0

    # Keep narrow delta band so sibling slides maintain consistent visual margin width (no sudden skinny column)
    if width_deltas is None:
        width_deltas = (0.0, -8.0, -16.0) if base_w > 450 else (0.0, -6.0)

    line_sig = tuple(round(float(line_ratio_fn(sz)), 4) for sz in sz_cands)
    layout_key = (
        normalize(text),
        round(float(frame_left), 2), round(float(frame_width), 2),
        round(float(frame_top), 2), round(float(frame_height), 2),
        round(float(top_reserve), 2), round(float(bottom_reserve), 2),
        round(float(min_side_pad), 2), round(float(max_fill_ratio), 4),
        tuple(sz_cands), tuple(width_deltas), padding or 'normal', line_sig,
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
        if best and best[0] < 10000.0 and (fitting >= 2 or best[0] <= fitting * 18.0):
            break
        lr = line_ratio_fn(sz)
        sh.Width = base_w
        format_body(sz, lr)
        last_formatted = sz
        base_h = ink_height(sh)
        if base_h > avail_h:
            continue
        rank = fitting
        fitting += 1
        for dw in width_deltas:
            floor = rank * 18.0 + abs(dw) * 0.5
            cw = base_w + dw
            if not 0 < cw <= max_w or (best and floor >= best[0]):
                continue
            sh.Width = cw
            actual_h = ink_height(sh) if dw else base_h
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


DEFAULT_BRUSH_HEIGHT_RATIO = 0.95

LAYOUT_OVERRIDE_FAMILIES = (
    'global', 'fulltext', 'reading', 'study_split', 'study_wide', 'appreciation', 'summary',
)
LAYOUT_OVERRIDE_BOUNDS = {
    'brush_height_ratio': (0.85, 1.15),
    'font_size_delta': (-4.0, 4.0),
    'line_spacing_delta': (-0.15, 0.20),
    'body_y_offset': (-24.0, 24.0),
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


def select_sample_slides(slides):
    """Select 1 representative slide per layout family for rapid visual polish (~4-6 slides)."""
    chosen = []
    seen_idx = set()

    def _pick(predicate):
        for idx, spec in enumerate(slides, 1):
            if idx not in seen_idx and predicate(spec):
                chosen.append((idx, spec))
                seen_idx.add(idx)
                return True
        return False

    # Always include fulltext first so reading / reuse_fulltext slides have fulltext_slide available
    _pick(lambda s: s.get('type') == 'fulltext')
    if not _pick(lambda s: s.get('type') == 'reading' and not s.get('reading_intro') and (s.get('focus') or s.get('marks') or s.get('highlight'))):
        _pick(lambda s: s.get('type') == 'reading')
    if not _pick(lambda s: s.get('type') == 'study_wide' and (s.get('marks') or s.get('highlight'))):
        _pick(lambda s: s.get('type') == 'study_wide')
    if not _pick(lambda s: s.get('type') == 'study_split' and (s.get('marks') or s.get('highlight')) and s.get('definitions')):
        _pick(lambda s: s.get('type') == 'study_split')
    # Cover both bottom-board appreciation and framed/marked appreciation if present
    _pick(lambda s: s.get('type') == 'appreciation' and (s.get('board') or s.get('focus_note')))
    _pick(lambda s: s.get('type') == 'appreciation' and (s.get('require_green_frame') or s.get('marks')))
    _pick(lambda s: s.get('type') == 'summary')
    return chosen


def brush_rect(line, font_size, fixed_offset=False, height_ratio=DEFAULT_BRUSH_HEIGHT_RATIO):
    x, top, right, bottom = line
    height = font_size * float(height_ratio)
    padding = max(3.5, font_size * 0.12)
    width = right - x + padding * 2
    center_fraction = 0.5
    if fixed_offset:
        upper, lower, offset, alpha = 438 / 628, 206 / 628, min(width / 2, 42333 / 12700), 0.25
        first_area = (width - offset) * upper
        second_area = (width - offset) * (1 - lower)
        overlap_area = max(0, width - 2 * offset) * (upper - lower)
        mass = alpha * (first_area + second_area) - alpha ** 2 * overlap_area
        moment = alpha * (first_area * upper / 2 + second_area * (1 + lower) / 2) - alpha ** 2 * overlap_area * (upper + lower) / 2
        center_fraction = moment / mass
    return x - padding, (top + bottom) / 2 - height * center_fraction, width, height


def apply_marks(slide, material, text_sh, marks_spec, prefix='研读｜刷条｜', frame_proto=None, height_ratio=DEFAULT_BRUSH_HEIGHT_RATIO):
    """Add native brush highlights or master's native orange dashed frames behind text_sh."""
    if not marks_spec:
        return []
    full = words(text_sh)
    spans = [locate_span(full, item) for item in marks_spec]
    has_frame = any(isinstance(item, dict) and item.get('mode') == 'frame' for item in marks_spec)
    indices = {i for start, n in spans for i in range(start, start + n)}
    boxes = char_boxes(text_sh, indices, full=full, line_edges=has_frame)
    all_lines = group_lines(boxes) if has_frame else []
    font_size = float(text_sh.TextFrame2.TextRange.Font.Size)
    all_rects = []
    idx = 0
    for item, (start, count) in zip(marks_spec, spans):
        if isinstance(item, str):
            mode, color = 'brush', 'orange'
        else:
            mode = item.get('mode', 'brush')
            color = item.get('color', 'orange')
        sub_spans = [(start, count)] if mode == 'frame' else split_non_ellipsis_spans(full, start, count)
        for s_start, s_count in sub_spans:
            lines = group_lines(boxes[s_start:s_start + s_count])
            if not lines:
                continue
            if mode == 'frame':
                rects = _frame_rects_for_span(all_lines, lines, font_size)
                brush_id = None
            else:
                brush_id = BRUSH_ID.get(color, 40)
                rects = [brush_rect(line, font_size, fixed_offset=True, height_ratio=height_ratio) for line in lines]
            for rect in rects:
                idx += 1
                if mode == 'frame':
                    if frame_proto is not None:
                        obj = frame_proto.Duplicate().Item(1)
                    else:
                        # Fallback to item37 (material P6 ID 16) so L1/L2/L3 all share the exact standard dashed frame
                        obj = clone_preinjected(slide, 'M', 6, 16, fallback_deck=material, fallback_paste=paste)
                    set_geometry(obj, *rect)
                else:
                    obj = clone_preinjected(slide, 'M', 2, brush_id, fallback_deck=material, fallback_paste=paste)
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


def place_inline_capsule(slide, cap_shape, defs_sh, line_index):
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
    cw, ch = max(96.0, cat_len * 20.0 + 26.0), 29.0
    if end_x + 12.0 + cw <= 842.0:
        cx, cy = end_x + 12.0, mid_y - ch / 2
    else:
        # Never collide with subsequent definition lines (e.g. 古今异义's second line "(今)…"):
        # try the last line's right end first, otherwise sit cleanly below all text in defs_sh
        last_p_idx = len(paras) - 1
        last_off = sum(len(p) + 1 for p in paras[:last_p_idx])
        g_last = characters(defs_sh)(*char_span(full, last_off + len(paras[last_p_idx].rstrip()) - 1, 1))
        if last_p_idx != line_index and (g_last.BoundLeft + g_last.BoundWidth + 12.0 + cw <= 842.0):
            cx, cy = g_last.BoundLeft + g_last.BoundWidth + 12.0, g_last.BoundTop + g_last.BoundHeight / 2 - ch / 2
        else:
            cx, cy = defs_sh.Left, max(g.BoundTop + g_last.BoundHeight, ink_box(defs_sh)[3]) + 10.0
    set_geometry(cap_shape, cx, cy, cw, ch)
    for leaf in walk_text_shapes(cap_shape):
        if words(leaf).strip():
            leaf.TextFrame2.AutoSize = 0
            leaf.TextFrame2.WordWrap = 0
            leaf.TextFrame2.VerticalAnchor = 3
            leaf.TextFrame2.MarginLeft = leaf.TextFrame2.MarginRight = 4
            leaf.TextFrame2.MarginTop = leaf.TextFrame2.MarginBottom = 0
            leaf.TextFrame2.TextRange.Font.Size = 17.5
            leaf.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
            leaf.TextFrame2.TextRange.ParagraphFormat.FirstLineIndent = 0
            leaf.TextFrame2.TextRange.ParagraphFormat.LeftIndent = 0


def overlap(a, b, margin=1):
    return min(a[2], b[2]) + margin > max(a[0], b[0]) and min(a[3], b[3]) + margin > max(a[1], b[1])


def place_theme_tag(slide, material, spec):
    """Paste one or more native hierarchy tags (item12..item25 on material P9) preserving tier proportions."""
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
            place_theme_tag(slide, material, item)
        return
    if isinstance(spec, str):
        text, style, pos = spec, 'l1_orange', None
    else:
        text = spec['text']
        style = spec.get('style', 'l1_orange')
        pos = spec.get('pos')
    ids = HIERARCHY_TAG.get(style, [8])
    is_l3 = style in ('l3_orange', 'l3_green', 'l3_blue', 'item23', 'item24', 'item25')
    is_l2 = style in ('l2_orange', 'l2_green', 'l2_blue', 'item20', 'item21', 'item22')
    pasted = [clone_preinjected(slide, 'M', 9, sid, fallback_deck=material, fallback_paste=paste) for sid in ids]
    min_l = min(sh.Left for sh in pasted)
    min_t = min(sh.Top for sh in pasted)
    max_r = max(sh.Left + sh.Width for sh in pasted)
    max_b = max(sh.Top + sh.Height for sh in pasted)
    orig_w, orig_h = max(1.0, max_r - min_l), max(1.0, max_b - min_t)
    font_sz = 20 if (is_l2 or is_l3) else 22
    target_w = max(132.0 if (is_l2 or is_l3) else 176.0, len(text) * (font_sz + 3.0) + (46.0 if (is_l2 or is_l3) else 64.0))
    target_h = orig_h if is_l3 else (34.0 if is_l2 else 42.0)
    if isinstance(pos, (list, tuple)) and len(pos) == 2:
        tx, ty = float(pos[0]), float(pos[1])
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


def place_structure_label(label, text, rects, blocked):
    """Position the master's native yellow structure callout near the marked passage without covering body text."""
    label.TextFrame.TextRange.Text = text
    label.Name = '通读｜结构花字'
    sz = label.TextFrame2.TextRange.Font.Size
    label.TextFrame2.WordWrap = 0
    label.Width = max(label.Width, sz * (len(text) + 0.6))
    l, t, r, b = ink_box(label)
    ox, oy = l - label.Left, t - label.Top
    w, h = r - l, b - t
    ar = [(x, y, x + ww, y + hh) for x, y, ww, hh in rects]
    first, last = ar[0], ar[-1]
    top, bottom = first[1], last[3]
    left, right = min(v[0] for v in ar), max(v[2] for v in ar)
    poses = [
        (first[0], top - h - 6),
        (right - w, top - h - 6),
        (last[2] + 12, (last[1] + last[3] - h) / 2),
        (left, bottom + 6),
        (right - w, bottom + 6),
        (first[0] - w - 10, first[1]),
    ]
    xs = [left, right - w, (left + right - w) / 2, last[2] + 12, first[0] - w - 10]
    ys = [top - h - 6, bottom + 6, (last[1] + last[3] - h) / 2]
    candidates = poses + sorted(((x, y) for x in xs for y in ys),
                                key=lambda p: min(math.hypot(p[0] - x, p[1] - y) for x, y in poses))
    # Never cover body text lines; slight frame-edge overlap is allowed.
    for x, y in candidates:
        bb = (x, y, x + w, y + h)
        if x < 62 or y < 70 or x + w > 898 or y + h > 482:
            continue
        if any(overlap(bb, o, 1) for o in blocked):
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
            if any(overlap(bb, o, 1) for o in blocked):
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
    'syntax', 'reading_task', 'question_bar', 'sequence_card', 'focus_note',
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


def place_board(slide, material, b, layout='bottom', bottom_y=None):
    """Unified dispatcher for all 11 template boards (item01..item11) + item26 sequence cards.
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

    def _by(default_y, nh):
        if is_bottom and bottom_y is not None:
            return min(496.0 - nh, max(310.0, float(bottom_y)))
        return default_y

    if btype == 'character':
        # item01 = P3 ID 7 (人物板)
        card = clone_preinjected(slide, 'M', 3, 7, fallback_deck=material, fallback_paste=paste)
        parts = list(card.Ungroup()) if card.Type == 6 else [card]
        border = next((p for p in parts if not (p.HasTextFrame and words(p).strip())), parts[0])
        pill = next((p for p in parts if p.HasTextFrame and words(p).strip()), None)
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


def place_native_table(slide, spec, box=(136.0, 146.0, 688.0, 256.0)):
    """Create a 100% native editable PowerPoint table styled cleanly for classical Chinese lessons."""
    if not spec:
        return None
    headers = spec.get('headers') or []
    rows = spec.get('rows') or []
    all_rows = ([headers] if headers else []) + rows
    require(all_rows and all_rows[0], 'table 需要非空 rows')
    n_rows = len(all_rows)
    n_cols = max(len(r) for r in all_rows)
    tx, ty, tw, th = box
    if isinstance(spec.get('box'), (list, tuple)) and len(spec['box']) == 4:
        tx, ty, tw, th = [float(v) for v in spec['box']]

    tbl_sh = slide.Shapes.AddTable(n_rows, n_cols, tx, ty, tw, th)
    tbl_sh.Name = '课件｜原生表格'
    tbl = tbl_sh.Table

    # Proportional column widths (with sensible minimum width so short 2-char columns stay neat)
    col_weights = []
    for c in range(n_cols):
        max_len = max((len(str(r[c])) if c < len(r) else 2) for r in all_rows)
        col_weights.append(max(3.5, min(26.0, float(max_len) + 1.5)))
    total_wt = sum(col_weights)
    for c in range(n_cols):
        tbl.Columns.Item(c + 1).Width = tw * (col_weights[c] / total_wt)

    # Choose uniform comfortable font size based on row count & cell text density
    max_cell_chars = max(len(str(cell)) for r in all_rows for cell in r)
    if n_rows >= 6 or max_cell_chars > 36:
        cell_sz = 18
    elif n_rows == 5 or max_cell_chars > 24:
        cell_sz = 20
    else:
        cell_sz = 22

    hl_rows = spec.get('highlight_rows') or ([spec['highlight_row']] if spec.get('highlight_row') else [])
    hl_set = set(hl_rows)  # 1-based data row indices (excluding header if headers is provided)

    BORDER_RGB = 0x9CB5D5   # BGR for #D5B59C warm classical border
    HEADER_BG = 0xC8E2F5    # BGR for #F5E2C8 warm sand header
    ROW_EVEN_BG = 0xF8FDFF  # BGR for #FFFDF8 warm ivory
    ROW_ODD_BG = 0xEAF5FB   # BGR for #FBF5EA soft parchment
    HL_BG = 0xB8E4FF        # BGR for #FFE4B8 warm active highlight

    row_h = max(36.0, min(68.0, th / n_rows))
    for r_idx, row_vals in enumerate(all_rows, 1):
        tbl.Rows.Item(r_idx).Height = row_h
        is_hdr = bool(headers and r_idx == 1)
        data_idx = (r_idx - 1) if headers else r_idx
        is_hl = (not is_hdr) and (data_idx in hl_set)
        for c_idx in range(1, n_cols + 1):
            val = str(row_vals[c_idx - 1]) if c_idx - 1 < len(row_vals) else ''
            cell = tbl.Cell(r_idx, c_idx)
            sh = cell.Shape
            sh.Fill.Visible = -1
            if is_hdr:
                sh.Fill.ForeColor.RGB = HEADER_BG
            elif is_hl:
                sh.Fill.ForeColor.RGB = HL_BG
            else:
                sh.Fill.ForeColor.RGB = ROW_EVEN_BG if data_idx % 2 == 1 else ROW_ODD_BG
            for b_dir in (1, 2, 3, 4):
                try:
                    bd = cell.Borders.Item(b_dir)
                    bd.Visible = -1
                    bd.ForeColor.RGB = BORDER_RGB
                    bd.Weight = 1.25
                except Exception:
                    pass
            is_short_col = (col_weights[c_idx - 1] <= 7.5) or is_hdr
            set_text_box(
                sh,
                val,
                font='江城圆体 600W' if is_hdr else BODY,
                size=cell_sz,
                line=round(cell_sz * 1.32, 1),
                align=2 if is_short_col else 1,
                indent=0,
                color=RED if (is_hl and c_idx == 1) else DARK,
                anchor=3,
                bold=-1 if is_hdr else 0,
            )
            sh.TextFrame2.MarginLeft = sh.TextFrame2.MarginRight = 10
            sh.TextFrame2.MarginTop = sh.TextFrame2.MarginBottom = 5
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


def align_citation_to_board(cite_sh, board_left, board_width, *, right_pad=42.0, body_sh=None):
    """Anchor '——选自《……》' to body text's visual rightmost ink edge (fallback to board inner right)."""
    mark = cite_sh.TextFrame2.TextRange
    cite_ink_r = _visual_ink_right(cite_sh)
    board_limit = board_left + board_width - right_pad
    target_right = board_limit
    if body_sh is not None:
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
    """Align citation horizontally to body right ink edge and vertically so bottom breathing space matches right inner space."""
    align_citation_to_board(cite_sh, frame_l, frame_w, right_pad=right_pad, body_sh=body_sh)
    cite_ink_r = _visual_ink_right(cite_sh)
    right_inner_gap = max(20.0, (frame_l + frame_w - border_inset) - cite_ink_r)
    if bottom_pad_override is not None:
        target_bot_gap = float(bottom_pad_override)
    else:
        target_bot_gap = max(32.0, min(44.0, right_inner_gap * 0.92))
    _, cite_ink_t, _, cite_ink_b = ink_box(cite_sh)
    desired_ink_b = (frame_t + frame_h - border_inset) - target_bot_gap
    shift_y = desired_ink_b - cite_ink_b
    if body_sh is not None:
        try:
            body_ink_b = ink_box(body_sh)[3]
            min_ink_t = body_ink_b + 14.0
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
            style = 'l1_orange' if isinstance(it, str) else it.get('style', 'l1_orange')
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

    def _add_marks(bucket, marks_spec, has_frame_proto=False):
        if not marks_spec:
            return
        for m in marks_spec:
            if isinstance(m, str):
                mode, color = 'brush', 'orange'
            else:
                mode = m.get('mode', 'brush')
                color = m.get('color', 'orange')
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
            _add_title_note(bucket, spec.get('title_note'))
        elif stype == 'reading':
            marks_spec = resolve_reading_marks(level, spec)
            _add_marks(bucket, marks_spec, has_frame_proto=(level in READING_FRAME_ID))
            _add_title_note(bucket, spec.get('title_note'))
            if spec.get('focus_note'):
                _add(bucket, ('M', 5, 10))
            _add_theme_tags(bucket, spec.get('theme_tag'))
            _add_seq_cards(bucket, spec.get('sequence_cards'))
            _add_board(bucket, spec.get('board'))
            _add_callouts(bucket, spec.get('callouts') or spec.get('callout'))
        elif stype == 'study_split':
            marks_spec = spec.get('marks') or ([spec['highlight']] if spec.get('highlight') else [])
            _add_marks(bucket, marks_spec, has_frame_proto=False)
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
            _add_marks(bucket, marks_spec, has_frame_proto=False)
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
            _add(bucket, ('M', 4, 15) if kind != 'reading_task' else ('M', 4, 14))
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
            if app_fulltext:
                _add(bucket, ('L1', 2, 6))
            _add_marks(bucket, spec.get('marks', []), has_frame_proto=False)
            if spec.get('translation'):
                _add(bucket, ('M', 8, 8))
            _add_title_note(bucket, spec.get('title_note'))
            if spec.get('focus_note'):
                _add(bucket, ('M', 5, 10))
            _add_theme_tags(bucket, spec.get('theme_tag'))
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


class LessonRenderer:
    def __init__(self, app, level, meta, *, can_park=False, shared_deck=None, layout_overrides=None):
        require(level in LEVEL_MASTERS, f'不支持的级别：{level}（应为 L1/L2/L3）')
        self.app = app
        self.level = level
        self.master_path = LEVEL_MASTERS[level]
        self.meta = meta
        self.can_park = can_park
        self.shared_deck = shared_deck
        self.layout_overrides = validate_layout_overrides(layout_overrides)
        self._tpl_cache = {}        # (resolved_source, page) -> parked template slide
        self._parked_count = 0
        self._pre_slide = None      # Active pre-scaffolded slide during Stage 3
        self.fulltext_slide = None  # Cached unmarked fulltext slide for reading reuse
        self.reading_cache = {}     # Cached multi-page reading slides by page_key
        self.state_map = []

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

    def render_preinjected(self, deck, slides_spec):
        """Stage 3: lay out every pre-scaffolded & OOXML-injected slide with zero clipboard usage."""
        for idx, spec in enumerate(slides_spec, 1):
            stype = spec['type']
            handler = getattr(self, f'build_{stype}', None)
            require(handler is not None, f'不支持的页型：{stype}')
            self._pre_slide = deck.Slides.Item(idx)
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
            bx, bw = 98.0, 764.0

        # Frame usable vertical band [76, 482] (keeps title comfortably below scroll top bar when cloned to reading)
        frame_top, frame_bot = 76.0, 482.0
        frame_h = frame_bot - frame_top
        max_body_h = (258.0 if author else 288.0) - (36.0 if citation else 0.0)
        set_geometry(body_sh, bx, 148.0, bw, max_body_h)
        chosen_size, chosen_lr, chosen_after, h = 16.0, 1.30, 6.0, max_body_h
        ft_cands = self._shift_sz_cands('fulltext', (30, 29, 28, 27, 26, 25, 24) if n_chars <= 55 else (28, 27, 26, 25, 24, 22, 20, 18.5, 17, 16))
        ft_lr_delta = float(self._ovr('fulltext', 'line_spacing_delta', 0.0) or 0.0)
        for size in ft_cands:
            base_after = 8.0 if (n_paras > 1 and size >= 20) else 5.0
            set_text_box(body_sh, full, font=BODY, size=size, line_multiple=max(1.15, min(1.65, 1.30 + ft_lr_delta)), align=4, indent=size * 2, after=base_after)
            h = ink_height(body_sh)
            if h <= max_body_h:
                chosen_size, chosen_lr, chosen_after = size, max(1.15, min(1.65, 1.30 + ft_lr_delta)), base_after
                break

        # When vertical space is generous, relax multiple line spacing flexibly around 1.35x (1.25~1.45)
        title_sz = max(21, min(30, round(chosen_size + 3)))
        author_sz = max(15.5, min(20, round(chosen_size * 0.78)))
        title_h = title_sz + 8.0
        author_h = (author_sz + 6.0) if author else 0.0
        gap_ta = 8.0 if author else 0.0
        gap_ab = 22.0 if chosen_size >= 22 else 16.0
        cite_h = 28.0 if citation else 0.0
        gap_bc = (22.0 if chosen_size >= 22 else 16.0) if citation else 0.0
        non_body_h = title_h + gap_ta + author_h + gap_ab + gap_bc + cite_h
        generous_body_cap = min(max_body_h + 24.0, frame_h - non_body_h - 44.0)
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
        group_top = max(80.0, min(frame_bot - group_h, frame_top + slack * 0.46 + ft_y_off))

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

        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])

        self.fulltext_slide = s
        return s

    def build_reading(self, deck, material, spec):
        s = self._page_from(deck, self.master_path, 4)
        label_id = READING_LABEL_ID[self.level]
        frame_id = READING_FRAME_ID.get(self.level)
        keep_ids(s, {9, 6, 13, label_id} | ({frame_id} if frame_id else set()))
        by_id(s, 9).Name = '通读｜卷轴背景'
        bamboo = by_id(s, 6)
        bamboo.Name = '全文｜竹叶'
        by_id(s, 13).Name = '通读｜环节横幅'
        if bamboo.ZOrderPosition < by_id(s, 9).ZOrderPosition:
            send_behind(s, by_id(s, 9), bamboo)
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
        if frame_proto is not None:
            frame_proto.Delete()

        label_text = spec.get('label')
        if label_text and rects:
            blocked = group_lines(char_boxes(body_sh)) + [ink_box(s.Shapes.Item('全文｜篇名'))]
            try:
                blocked.append(ink_box(s.Shapes.Item('全文｜出处')))
            except Exception:
                pass
            place_structure_label(lab, label_text, rects, blocked)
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
            place_callout(s, material, spec.get('callouts') or spec.get('callout'),
                          anchor_rects=rects, blocked=group_lines(char_boxes(body_sh)), text_sh=body_sh)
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
        sz_cands = self._shift_sz_cands('study_split', sz_cands)
        ox, ow, sz, actual_h = smart_left_layout(
            orig_sh, orig_text,
            frame_left=frame_l, frame_width=frame_w, frame_top=frame_t, frame_height=base_frame_h,
            top_reserve=36.0, bottom_reserve=96.0, min_side_pad=32.0,
            max_fill_ratio=0.81 if n_orig <= 75 else 0.83,
            sz_cands=sz_cands,
            line_ratio_fn=self._shift_line_fn('study_split', lambda x: 1.38 if x >= 24 else (1.35 if x >= 21 else 1.28)),
            width_deltas=(0.0, -6.0),
            padding=pad_mode,
        )
        # If a long passage needs more vertical room than the default master left frame, grow frame downward
        needed_h = actual_h + 136.0
        frame_h = min(414.0, max(base_frame_h, needed_h))
        if frame_h > base_frame_h + 1.0:
            set_geometry(left_board, frame_l, frame_t, frame_w, frame_h)
        # Citation anchored cleanly inside bottom-right of left board with generous bottom breathing room
        cite_bot_pad = self._ovr('study_split', 'cite_bottom_pad', None)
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
            raw_defs = spec.get('definitions', [])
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
            # Inline parenthesized pinyin right after headword (e.g. 衣(yì)：穿。), replacing old floating ruby
            if spec.get('pinyin') and defs_texts:
                target_idx = spec.get('pinyin_line', len(defs_texts) - 1)
                target_idx = max(0, min(len(defs_texts) - 1, target_idx))
                defs_texts[target_idx] = _inject_inline_pinyin(defs_texts[target_idx], spec['pinyin'])

            defs_sh = s.Shapes.Item('研读｜释义')
            set_geometry(defs_sh, 538, 212, 298, 196)
            for dsz in (24, 22, 20, 18.5, 17):
                set_text_box(defs_sh, '\r'.join(defs_texts), font=DEFINITION_FACE, size=dsz, line_multiple=1.35 if dsz >= 19 else 1.28, align=1, anchor=1, after=4 if len(defs_texts) > 1 else 0)
                if not defs_texts or (ink_height(defs_sh) <= 190):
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
                        place_inline_capsule(s, new_cap, defs_sh, idx_line)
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

        board = s.Shapes.Item('研读｜宽板')
        n_orig = len(orig_text)
        pad_mode = spec.get('padding') or self.meta.get('padding', 'normal')
        has_bottom_board, btype, bottom_board_h = _detect_bottom_board(spec)
        show_cite = (not has_bottom_board) and spec.get('show_citation', True)
        orig_sh = by_id(s, 7)
        orig_sh.Name = '研读｜原文'
        wide_cands = (32, 30, 29, 28, 26, 25) if n_orig <= 50 else ((26, 25, 24, 22, 20) if n_orig <= 95 else (22, 21, 20, 18.5, 17))
        wide_cands = self._shift_sz_cands('study_wide', wide_cands)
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
            width_deltas=(0.0, -8.0, -16.0),
            padding=pad_mode,
        )

        # Unified optical vertical centering inside scroll [66, 504]
        cite_gap, cite_h = (16.0, 24.0) if show_cite else (0.0, 0.0)
        block_h = actual_h + cite_gap + cite_h
        raw_bh = max(210.0, min(max_frame_h, block_h + 76.0)) if has_bottom_board else max(260.0, min(max_frame_h, block_h + 118.0))
        bh, bt, board_y = _center_framed_scroll(raw_bh, max_frame_h, bottom_board_h)
        set_geometry(board, 104.7, bt, 754.4, bh)
        cite_bot_pad = self._ovr('study_wide', 'cite_bottom_pad', None)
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
            place_board(s, material, spec['board'], layout='bottom', bottom_y=board_y)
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

        kind = spec.get('prompt_kind', 'think')  # unified rounded green bar (item03) for all questions; 'reading_task' -> item04
        if kind != 'reading_task':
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
            q_label = spec.get('prompt_title', '读一读：')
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
            set_geometry(ans, 145, 248 if kind != 'reading_task' else 340, 670, 165)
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
            # Keep the bottom-right bamboo ornament consistent with fulltext/reading scroll slides
            proto_bamboo = find_preinjected(s, 'L1', 2, 6)
            if proto_bamboo is not None:
                bl, bt_, bw, bh = geometry(proto_bamboo)
                bamboo = proto_bamboo.Duplicate().Item(1)
                bamboo.Name = '全文｜竹叶'
                set_geometry(bamboo, bl, bt_, bw, bh)
                send_behind(s, bamboo, s.Shapes.Item('品读｜横幅'))
            if fulltext_match:
                title_sh.Delete()
                body_sh.Delete()
                for nm in ('全文｜原文', '全文｜篇名', '全文｜出处', '全文｜作者'):
                    # 带一级标签的品读页：标签占用篇名位置，不再克隆篇名与作者，避免相互压盖
                    if spec.get('theme_tag') and nm in ('全文｜篇名', '全文｜作者'):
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
            app_cands = self._shift_sz_cands('appreciation', app_cands)
            set_geometry(board, frame_l, base_top, frame_w, max_frame_h)
            tx, tw, sz, actual_h = smart_left_layout(
                body_sh, full,
                frame_left=frame_l, frame_width=frame_w, frame_top=base_top, frame_height=max_frame_h,
                top_reserve=top_res, bottom_reserve=bot_res,
                min_side_pad=54.0 if is_long_body else 60.0,
                max_fill_ratio=0.83 if n_full <= 110 else 0.85,
                sz_cands=app_cands,
                line_ratio_fn=self._shift_line_fn('appreciation', lambda x: 1.38 if x >= 24 else (1.35 if x >= 21 else 1.28)),
                width_deltas=(0.0, -8.0, -16.0),
                padding=pad_mode,
            )
            cite_gap, cite_h = (16.0, 24.0) if show_cite else (0.0, 0.0)
            title_block = 36.0 if not hide_title else 0.0
            block_h = title_block + actual_h + cite_gap + cite_h
            raw_bh = max(210.0, min(max_frame_h, block_h + 76.0)) if needs_bottom_space else max(248.0, min(max_frame_h, block_h + 110.0))
            bh, bt, board_y = _center_framed_scroll(raw_bh, max_frame_h, bottom_board_h)
            frame_rect = (frame_l, bt, frame_w, bh)
            set_geometry(board, frame_l, bt, frame_w, bh)
            app_cite_pad = self._ovr('appreciation', 'cite_bottom_pad', None)
            app_y_off = float(self._ovr('appreciation', 'body_y_offset', 0.0) or 0.0)
            white_h = bh - 32.0
            block_top = bt + 16.0 + max(14.0, (white_h - block_h) * 0.42 + app_y_off)
            if not hide_title:
                set_geometry(title_sh, 240.0, block_top, 480.0, 32.0)
            orig_top = block_top + title_block
            set_geometry(body_sh, tx, orig_top, tw, actual_h + 8.0)
            cite_y = bt + bh - (float(app_cite_pad) + 42.0 if app_cite_pad is not None else 74.0)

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

        rects = apply_marks(s, material, body_sh, spec.get('marks', []), prefix='品读｜刷条｜', height_ratio=self._brush_ratio('appreciation'))
        apply_red(body_sh, spec.get('red', []))
        apply_inline_notes(s, body_sh, spec.get('inline_notes'))
        if spec.get('translation'):
            place_translation_tag(s, material, spec['translation'], default_rect=(180.0, 396.0, 600.0, 48.0), anchor_rects=rects)
        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        if spec.get('focus_note'):
            place_board(s, material, {'kind': 'item36', 'text': spec['focus_note']}, layout='bottom', bottom_y=board_y)
        if spec.get('theme_tag'):
            place_theme_tag(s, material, spec['theme_tag'])
        if spec.get('sequence_cards'):
            place_sequence_cards(s, material, spec['sequence_cards'], default_y=board_y if board_y is not None else (338.0 if needs_bottom_space else 156.0))
        if b:
            place_board(s, material, b, layout='bottom' if needs_bottom_space else 'center', bottom_y=board_y)

        if spec.get('callout') or spec.get('callouts'):
            obs = group_lines(char_boxes(body_sh))
            if cite_sh is not None:
                obs.append(ink_box(cite_sh))
            if not hide_title and not fulltext_match:
                try:
                    obs.append(ink_box(title_sh))
                except Exception:
                    pass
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
        has_bottom = bool(spec.get('board'))
        has_tag = bool(spec.get('theme_tag'))
        top_y = 132.0 if has_tag else 116.0
        tbl_h = (212.0 if has_bottom else 318.0) - (16.0 if has_tag else 0.0)
        tbl_spec = spec.get('table') or spec
        place_native_table(s, tbl_spec, box=(126.0, top_y, 708.0, tbl_h))
        if has_tag:
            place_theme_tag(s, material, spec['theme_tag'])
        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        if has_bottom:
            place_board(s, material, spec['board'], layout='bottom')
        if spec.get('callout') or spec.get('callouts'):
            place_callout(s, material, spec.get('callouts') or spec.get('callout'),
                          blocked=[(126.0, top_y, 834.0, top_y + tbl_h)])
        return s

    def build_board(self, deck, material, spec):
        """Standalone native component slide for full-focus boards (item01..item11, item26 sequence cards, etc.)."""
        s = self._page_from(deck, SHARED, 1)
        keep_ids(s, {4, 5, 14})
        by_id(s, 4).Name, by_id(s, 5).Name, by_id(s, 14).Name = '组件｜背景', '组件｜横幅', '组件｜标题'
        set_group_text(s.Shapes.Item('组件｜标题'), spec.get('section', '语段研读'))
        if spec.get('theme_tag'):
            place_theme_tag(s, material, spec['theme_tag'])
        if spec.get('title_note'):
            place_title_note(s, material, spec['title_note'])
        if spec.get('sequence_cards'):
            place_sequence_cards(s, material, spec['sequence_cards'], default_y=152.0)
        if spec.get('board'):
            place_board(s, material, spec['board'], layout='center')
        if spec.get('callout') or spec.get('callouts'):
            place_callout(s, material, spec.get('callouts') or spec.get('callout'))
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
            div_x = 250.0
        else:
            div_x = 270.0  # Matches native SHARED slide 16 proportion

        side_pad = 28.0 if cols == 3 else 44.0
        base_left = div_x + side_pad
        base_right = board_r - side_pad
        avail_w = base_right - base_left
        lower_left = base_left
        lower_w = avail_w
        upper_left = base_left
        upper_total_w = avail_w
        gap = 18.0 if cols == 3 else (40.0 if cols == 2 else 0.0)
        col_w = (upper_total_w - gap * (cols - 1)) / cols

        def balance_chunks(items, n_cols, cw, sz):
            """Partition items sequentially into n_cols visually balanced columns by estimated wrapped lines."""
            if n_cols <= 1 or len(items) <= n_cols:
                return [[x] for x in items] if len(items) <= n_cols else [items]
            cpl = max(5.0, cw / (sz * 1.02))
            def est_w(s):
                return sum(0.55 if (ord(ch) < 128 or ch in 'āáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜü') else 1.0 for ch in s)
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
                max_ch = 0.0
                for c_idx, (box, ch_lines) in enumerate(zip(col_boxes, chunks)):
                    set_geometry(box, upper_left + c_idx * (col_w + gap), board_t + 16.0, col_w, 300.0)
                    set_text_box(box, '\r'.join(ch_lines), font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1)
                    max_ch = max(max_ch, ink_height(box))
                upper_metrics.append((usz, uline, max_ch, chunks))
            else:
                k_text = '\r'.join(k_lines) if is_list else k_lines
                set_geometry(upper_sh, upper_left, board_t + 16.0, upper_total_w, 300.0)
                set_text_box(upper_sh, k_text, font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1)
                uh = ink_height(upper_sh)
                upper_metrics.append((usz, uline, uh, None))

        # Jointly pick the most readable & harmonious (upper_sz, lower_sz, div_y)
        fixed_div_y = float(spec['divider_y']) if spec.get('divider_y') is not None else None
        preferred_div = board_t + board_h * 0.56  # ~307pt, matches SHARED slide 16's 304.7pt proportion
        best_choice = None
        for u_rank, (usz, uline, uh, chunks) in enumerate(upper_metrics):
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
                # Score: prioritize crisp readable upper_sz & lower_sz + identical/harmonious visual scale
                harmony_pen = abs(lsz - usz) * 1.8
                score = u_rank * 4.0 + l_rank * 2.5 + harmony_pen
                if best_choice is None or score < best_choice[0]:
                    best_choice = (score, usz, uline, uh, chunks, lsz, lline, lh, div_y)

        if best_choice is None:
            # Fallback to smallest measured sizes
            usz, uline, uh, chunks = upper_metrics[-1]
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
            col_ink_ws = []
            for c_idx, (box, ch_lines) in enumerate(zip(col_boxes, chunks)):
                set_geometry(box, base_left + c_idx * (col_w + gap), u_top, col_w, max(36.0, uh + 10.0))
                set_text_box(box, '\r'.join(ch_lines), font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1)
                il, _, ir, _ = ink_box(box)
                col_ink_ws.append(min(col_w, max(40.0, ir - il)))
            sum_col_w = sum(col_ink_ws)
            spare_w = max(0.0, avail_w - sum_col_w)
            # Keep inter-column gutter crisp & comfortable (never a 130pt empty canyon)
            tight_gap = max(24.0 if cols == 3 else 40.0, min(42.0 if cols == 3 else 64.0, spare_w / (cols + 0.6)))
            if sum_col_w + tight_gap * (cols - 1) > avail_w:
                tight_gap = max(16.0, (avail_w - sum_col_w) / max(1, cols - 1))
            u_block_w = sum_col_w + tight_gap * (cols - 1)
            group_w = max(u_block_w, l_ink_w)
            extra_x = max(0.0, avail_w - group_w)
            content_left = base_left + min(42.0, extra_x * 0.45)
            cur_x = content_left
            for c_idx, (box, ch_lines, cw_ink) in enumerate(zip(col_boxes, chunks, col_ink_ws)):
                box_w = min(base_right - cur_x, max(cw_ink + 18.0, col_w if c_idx == len(chunks) - 1 else cw_ink + 14.0))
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


def render_plan(plan_path, out_pptx, state_map_path=None, recording_path=None, transcript_path=None, skip_gate=False, sample_pages=False, layout_overrides_path=None):
    t_start = time.perf_counter()
    progress('读取规划与检查原稿')
    plan = json.loads(Path(plan_path).read_text(encoding='utf-8-sig'))
    layout_overrides = {}
    if layout_overrides_path:
        raw_ovr = json.loads(Path(layout_overrides_path).read_text(encoding='utf-8-sig'))
        layout_overrides = validate_layout_overrides(raw_ovr)
    if not skip_gate and not sample_pages:
        from harness_gate import check_plan
        gate_errors, gate_warnings = check_plan(plan, recording_path, transcript_path)
        for w in gate_warnings:
            print(f'[Harness提醒] {w}')
        if gate_errors:
            for e in gate_errors:
                print(f'[Harness拦截] {e}')
            raise SystemExit(1)
    if sample_pages:
        sampled = select_sample_slides(plan['slides'])
        plan = {**plan, 'slides': [spec for _, spec in sampled]}
        labels = ', '.join(f'P{idx:02d}({spec.get("type")})' for idx, spec in sampled)
        progress(f'样页抽检模式：仅渲染 {len(sampled)} 页代表版式 [{labels}]')
    level = plan['level']
    meta = {
        'title': plan['title'],
        'author': plan.get('author', ''),
        'book_citation': plan.get('book_citation', ''),
        'lesson_citation': plan.get('lesson_citation', f'——选自{plan["title"]}'),
    }
    out_path = Path(out_pptx).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)

    clear_render_caches()
    progress(f'Stage 1/3 启动 PowerPoint，{level} 共 {len(plan["slides"])} 页')
    slide_injections = collect_slide_injections(plan, level)
    with quiet_powerpoint() as app, tempfile.TemporaryDirectory(prefix='render-lesson-', dir=out_path.parent) as work:
        renderer = LessonRenderer(app, level, meta, can_park=True, layout_overrides=layout_overrides)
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
            progress('Stage 3/3 保存课件')
            deck.Save()
        finally:
            if not deck.Saved:
                deck.Saved = True
            deck.Close()

        # Verify zero default placeholders before committing output
        progress('Stage 3/3 检查占位框并写入成品')
        check_placeholders(scratch)
        scratch.replace(out_path)

    map_path = Path(state_map_path) if state_map_path else out_path.with_name('state-map.json')
    map_path.parent.mkdir(parents=True, exist_ok=True)
    map_path.write_text(json.dumps({'level': level, 'title': meta['title'], 'slides': renderer.state_map},
                                   ensure_ascii=False, indent=2), encoding='utf-8')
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
    p.add_argument('--sample-pages', action='store_true', help='仅渲染每个版式族的 1 张代表页，用于快速视觉微调')
    p.add_argument('--layout-overrides', type=Path, help='可选版式微调 JSON（同版式族全局生效，不改文字与切页）')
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
    )


if __name__ == '__main__':
    main()
