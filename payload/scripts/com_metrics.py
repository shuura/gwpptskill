"""PowerPoint COM real-ink glyph measurement and typography calibration layer."""
from __future__ import annotations

from study_group import char_span, characters, require, words

LEFT_PUNCT = set('，。、；：」』）》')
MID_PUNCT = set('！？')
OPEN_PUNCT = set('「『（《')
NARROW_CLOSE_QUOTE = set('”’')
NARROW_OPEN_QUOTE = set('“‘')

# Exact visual ink right-edge ratios (xMax / advanceWidth) measured from LXGWWenKaiGB-Regular.ttf
_INK_RIGHT_RATIO = {
    '》': 0.48, '）': 0.30, '。': 0.36, '，': 0.25, '、': 0.36,
    '；': 0.32, '：': 0.32, '！': 0.30, '？': 0.50, '”': 0.85,
    '’': 0.85, '」': 0.50, '』': 0.50,
}

# Per-run in-memory caches (cleared at the start of render_plan)
_CHAR_BOXES_CACHE: dict = {}
_LAYOUT_CACHE: dict = {}
_INK_RIGHT_CACHE: dict = {}
_LINE_SPANS_CACHE: dict = {}


def clear_render_caches():
    """Clear all per-run COM measurement and layout caches."""
    _CHAR_BOXES_CACHE.clear()
    _LAYOUT_CACHE.clear()
    _INK_RIGHT_CACHE.clear()
    _LINE_SPANS_CACHE.clear()


def ink_box(sh):
    """Return (left, top, right, bottom) of a shape's TextRange2 ink bounds."""
    tr = sh.TextFrame2.TextRange
    left, top = tr.BoundLeft, tr.BoundTop
    return left, top, left + tr.BoundWidth, top + tr.BoundHeight


def ink_height(sh):
    """Return TextRange2 ink BoundHeight of a shape."""
    return sh.TextFrame2.TextRange.BoundHeight


def native_lines(sh):
    """Use PowerPoint's line breaks, including punctuation rules and first-line indent."""
    from win32com.client.dynamic import Dispatch
    tr = Dispatch(sh.TextFrame.TextRange)
    tr._FlagAsMethod('Lines')
    count = tr.Lines().Count
    return [tr.Lines(i, 1) for i in range(1, count + 1)]


def _layout_metrics(sh, full):
    """Build a deterministic cache key plus geometry/pitch tuple for a formatted textbox."""
    tf = sh.TextFrame2
    tr2 = tf.TextRange
    size = float(tr2.Font.Size)
    pf = tr2.ParagraphFormat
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
    try:
        p_cnt = tr2.Paragraphs.Count
        para_indents = tuple(
            round(float(tr2.Paragraphs.Item(i).ParagraphFormat.FirstLineIndent or 0.0), 2)
            for i in range(1, p_cnt + 1)
        )
    except Exception:
        para_indents = (round(float(pf.FirstLineIndent or 0.0), 2),)
    cache_key = (
        full,
        round(float(sh.Width), 2),
        round(size, 2),
        lr_within,
        round(line_pitch, 2),
        round(float(pf.SpaceAfter or 0.0), 2),
        para_indents,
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


def _native_line_spans(sh, full, key, *, native_lines_fn=None):
    """Cache Python indices for real lines. PowerPoint's Start counts UTF-16 units."""
    lines_fn = native_lines_fn or native_lines
    if key not in _LINE_SPANS_CACHE:
        offset = 0
        spans = []
        for line in lines_fn(sh):
            text = line.Text.rstrip('\r\n')
            if not text:
                continue
            start = full.find(text, offset)
            require(start >= 0, '无法定位原文自然行：' + text[:20])
            offset = start + len(text)
            spans.append((start, offset))
        _LINE_SPANS_CACHE[key] = spans
    return _LINE_SPANS_CACHE[key]


def char_boxes(
    sh,
    indices=None,
    *,
    full=None,
    line_edges=False,
    layout_metrics_fn=None,
    characters_fn=None,
    words_fn=None,
    native_lines_fn=None,
):
    """Return a Python-indexed box list. Only fill missing glyphs requested by this operation."""
    get_words = words_fn or words
    get_layout_metrics = layout_metrics_fn or _layout_metrics
    get_characters = characters_fn or characters
    if full is None:
        full = get_words(sh)
    key, l0, t0, size, line_pitch = get_layout_metrics(sh, full)
    if line_edges and indices is not None:
        indices = set(indices)
        for a, end in _native_line_spans(sh, full, key, native_lines_fn=native_lines_fn):
            indices.update((a, end - 1))
    rel_boxes = _CHAR_BOXES_CACHE.setdefault(key, {})
    char = None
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
            char = get_characters(sh)
        g = char(*char_span(full, i, 1))
        x, y, w = g.BoundLeft, g.BoundTop, g.BoundWidth
        x0, x1 = x, x + w
        if c in LEFT_PUNCT or (c in NARROW_CLOSE_QUOTE and w > size * 0.65):
            x1 = x + w * 0.45
        elif c in MID_PUNCT:
            x1 = x + w * 0.58
        elif c in OPEN_PUNCT or (c in NARROW_OPEN_QUOTE and w > size * 0.65):
            x0 = x + w * 0.45
        cy = y + cy_offset
        glyph_top = cy - size * 0.52
        glyph_bot = cy + size * 0.52
        boxes[i] = (x0, glyph_top, x1, glyph_bot)
        rel_boxes[i] = (x0 - l0, glyph_top - t0, x1 - l0, glyph_bot - t0)
    return boxes


def group_lines(boxes):
    """Merge per-character bounding boxes sharing a line baseline into line rectangles."""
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


def _para_end_metrics(defs_sh, full, paras, line_index, *, characters_fn=None):
    """Measure end_x, visual glyph mid_y, and glyph bot_y (excluding ParagraphFormat.SpaceAfter!)."""
    if not (0 <= line_index < len(paras)) or not paras[line_index].strip():
        return None
    get_characters = characters_fn or characters
    offset = sum(len(p) + 1 for p in paras[:line_index])
    last_i = offset + len(paras[line_index].rstrip()) - 1
    g = get_characters(defs_sh)(*char_span(full, last_i, 1))
    end_x = float(g.BoundLeft + g.BoundWidth)
    top_y = float(g.BoundTop)
    raw_h = float(g.BoundHeight)
    try:
        font_sz = float(defs_sh.TextFrame2.TextRange.Font.Size or 17.0)
    except Exception:
        font_sz = 17.0
    try:
        para_sa = float(defs_sh.TextFrame2.TextRange.Paragraphs.Item(line_index + 1).ParagraphFormat.SpaceAfter or 0.0)
    except Exception:
        para_sa = 0.0
    # PowerPoint's BoundHeight on the last line of a non-final paragraph includes SpaceAfter;
    # strip SpaceAfter and clamp to actual glyph line height so mid_y / bot_y hug the text line itself.
    glyph_h = max(font_sz * 1.15, min(max(font_sz * 1.15, raw_h - para_sa), font_sz * 1.35))
    mid_y = top_y + glyph_h / 2.0
    bot_y = top_y + glyph_h
    return end_x, mid_y, bot_y


def _para_first_top(defs_sh, full, paras, line_index, *, characters_fn=None):
    """Return BoundTop of the first non-whitespace character of paragraph `line_index`, or None."""
    if not (0 <= line_index < len(paras)) or not paras[line_index].strip():
        return None
    get_characters = characters_fn or characters
    offset = sum(len(p) + 1 for p in paras[:line_index])
    leading_ws = len(paras[line_index]) - len(paras[line_index].lstrip())
    g = get_characters(defs_sh)(*char_span(full, offset + leading_ws, 1))
    return float(g.BoundTop)


def _visual_ink_right(
    sh,
    *,
    words_fn=None,
    layout_metrics_fn=None,
    native_lines_fn=None,
    characters_fn=None,
):
    """Measure only each native line's last visible glyph. Cache relative to the shape."""
    get_words = words_fn or words
    get_layout_metrics = layout_metrics_fn or _layout_metrics
    get_characters = characters_fn or characters
    txt = get_words(sh)
    if not txt.strip():
        return ink_box(sh)[2]
    key, left, _, _, _ = get_layout_metrics(sh, txt)
    if key not in _INK_RIGHT_CACHE:
        char = get_characters(sh)
        ends = []
        for start, end in _native_line_spans(sh, txt, key, native_lines_fn=native_lines_fn):
            content = txt[start:end].rstrip()
            if content:
                g = char(*char_span(txt, start + len(content) - 1, 1))
                ends.append(g.BoundLeft + g.BoundWidth * _INK_RIGHT_RATIO.get(content[-1], 0.96))
        _INK_RIGHT_CACHE[key] = max(ends) - left
    return left + _INK_RIGHT_CACHE[key]


def calibrate_justified_indent(sh):
    """Align each justified paragraph's Line 1 char 1 to Line 2+ char 3 via PowerPoint FirstLineIndent."""
    from win32com.client.dynamic import Dispatch

    try:
        tr2 = sh.TextFrame2.TextRange
        p_cnt = int(tr2.Paragraphs.Count)
    except Exception:
        return ()
    if p_cnt <= 0:
        return ()

    narrow_quotes = NARROW_OPEN_QUOTE | NARROW_CLOSE_QUOTE
    tr_leg = Dispatch(sh.TextFrame.TextRange)
    tr_leg._FlagAsMethod('Paragraphs')
    final_indents = []

    for p_idx in range(1, p_cnt + 1):
        p_tr2 = tr2.Paragraphs.Item(p_idx)
        cur_indent = float(p_tr2.ParagraphFormat.FirstLineIndent or 0.0)
        try:
            align = int(p_tr2.ParagraphFormat.Alignment)
        except Exception:
            align = 1
        if align != 4 or cur_indent <= 0.5:
            final_indents.append(round(cur_indent, 2))
            continue

        sz = float(p_tr2.Font.Size or tr2.Font.Size or 24.0)
        min_indent = round(sz * 1.95, 2)
        max_indent = round(sz * 2.38, 2)

        for _ in range(2):
            p_leg = Dispatch(tr_leg.Paragraphs(p_idx, 1))
            p_leg._FlagAsMethod('Lines')
            line_cnt = int(p_leg.Lines().Count)
            if line_cnt < 2:
                break
            l1 = Dispatch(p_leg.Lines(1, 1))
            l1._FlagAsMethod('Characters')
            l1_txt = l1.Text.rstrip('\r\n')
            if not l1_txt:
                break
            l1_c1_left = float(l1.Characters(*char_span(l1_txt, 0, 1)).BoundLeft)

            ref_left = None
            for l_no in range(2, line_cnt + 1):
                ln = Dispatch(p_leg.Lines(l_no, 1))
                ln._FlagAsMethod('Characters')
                ln_txt = ln.Text.rstrip('\r\n')
                if len(ln_txt) < 3:
                    continue
                if any(ch in narrow_quotes or ord(ch) < 128 for ch in ln_txt[:2]):
                    continue
                c1_left = float(ln.Characters(*char_span(ln_txt, 0, 1)).BoundLeft)
                c3_left = float(ln.Characters(*char_span(ln_txt, 2, 1)).BoundLeft)
                if min_indent <= (c3_left - c1_left) <= max_indent:
                    ref_left = c3_left
                    break

            if ref_left is None:
                break
            delta = ref_left - l1_c1_left
            if abs(delta) <= 0.15:
                break
            prev_indent = float(p_tr2.ParagraphFormat.FirstLineIndent)
            target = round(prev_indent + delta, 2)
            if not (min_indent <= target <= max_indent):
                break
            p_tr2.ParagraphFormat.FirstLineIndent = target
            new_line_cnt = int(p_leg.Lines().Count)
            if new_line_cnt > line_cnt:
                last_txt = Dispatch(p_leg.Lines(new_line_cnt, 1)).Text.rstrip('\r\n')
                last_cjk = sum(1 for ch in last_txt if '\u4e00' <= ch <= '\u9fff')
                if last_cjk <= 1 or ink_height(sh) > float(sh.Height):
                    p_tr2.ParagraphFormat.FirstLineIndent = prev_indent
                    break

        final_indents.append(round(float(p_tr2.ParagraphFormat.FirstLineIndent or 0.0), 2))
    return tuple(final_indents)


def detect_justified_stretch(sh, *, max_step_ratio=1.65, min_chars=4):
    """Detect non-final justified lines with extreme inter-character accordion stretching."""
    from win32com.client.dynamic import Dispatch

    stretched = []
    try:
        tr2 = sh.TextFrame2.TextRange
        p_cnt = int(tr2.Paragraphs.Count)
    except Exception:
        return stretched
    if p_cnt <= 0:
        return stretched

    try:
        tr_leg = Dispatch(sh.TextFrame.TextRange)
        tr_leg._FlagAsMethod('Paragraphs')
    except Exception:
        return stretched

    for p_idx in range(1, p_cnt + 1):
        try:
            p_tr2 = tr2.Paragraphs.Item(p_idx)
            align = int(p_tr2.ParagraphFormat.Alignment)
        except Exception:
            continue
        if align != 4:
            continue
        sz = float(p_tr2.Font.Size or tr2.Font.Size or 24.0)
        if sz <= 0.0:
            continue
        try:
            p_leg = Dispatch(tr_leg.Paragraphs(p_idx, 1))
            p_leg._FlagAsMethod('Lines')
            line_cnt = int(p_leg.Lines().Count)
        except Exception:
            continue
        if line_cnt < 2:
            continue
        for l_no in range(1, line_cnt):
            try:
                ln = Dispatch(p_leg.Lines(l_no, 1))
                ln._FlagAsMethod('Characters')
                ln_txt = ln.Text.rstrip('\r\n')
                stripped = ln_txt.rstrip()
                if len(stripped) < min_chars:
                    continue
                g0 = ln.Characters(*char_span(stripped, 0, 1))
                gn = ln.Characters(*char_span(stripped, len(stripped) - 1, 1))
                c0_cx = float(g0.BoundLeft) + float(g0.BoundWidth) / 2.0
                cn_cx = float(gn.BoundLeft) + float(gn.BoundWidth) / 2.0
                avg_step = (cn_cx - c0_cx) / max(1, len(stripped) - 1)
                if avg_step > float(max_step_ratio) * sz:
                    stretched.append({
                        'para': p_idx,
                        'line': l_no,
                        'text': stripped,
                        'avg_step': round(avg_step, 2),
                        'font_size': round(sz, 2),
                        'ratio': round(avg_step / sz, 2),
                    })
            except Exception:
                continue
    return stretched


def guard_justified_stretch(sh, *, max_step_ratio=1.65, min_chars=4):
    """Fallback a justified textbox to left-aligned (preserving 2-char indent) if any non-final line stretches."""
    hits = detect_justified_stretch(sh, max_step_ratio=max_step_ratio, min_chars=min_chars)
    if not hits:
        return False
    try:
        tr2 = sh.TextFrame2.TextRange
        p_cnt = int(tr2.Paragraphs.Count)
        for p_idx in range(1, p_cnt + 1):
            p_tr2 = tr2.Paragraphs.Item(p_idx)
            pf = p_tr2.ParagraphFormat
            sz = float(p_tr2.Font.Size or tr2.Font.Size or 24.0)
            pf.Alignment = 1
            if float(pf.FirstLineIndent or 0.0) > 0.5:
                pf.FirstLineIndent = round(sz * 2.0, 2)
        try:
            sh.TextFrame.TextRange.ParagraphFormat.HangingPunctuation = 0
        except Exception:
            pass
    except Exception:
        return False
    return True


def _shape_line_spacing_info(sh):
    """Return (font_size_pt, line_multiple, line_pt) for sample metrics inspection."""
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
