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

import board_components as _board_components
import com_metrics as _com_metrics
from board_components import (
    CALLOUT_ID,
    HIERARCHY_TAG,
    THINK_TITLE_FONT,
    THINK_TITLE_GREEN,
    _add_styled_rounded_rect,
    _below_anchor_para,
    _capsule_dims,
    _clear_table_style,
    _fit_study_split_defs,
    _parse_numbered_item,
    _set_shape_adj,
    _set_soft_shadow,
    _style_question_bar,
    _style_think_board,
    overlap,
    place_board,
    place_inline_capsule,
    place_native_table,
    place_sequence_cards,
    place_structure_label,
    place_syntax_card,
    place_theme_tag,
    place_title_note,
    place_translation_tag,
    set_group_text,
    set_text_box,
    tighten_pinyin_paren_spacing,
    walk_text_shapes,
)
from com_metrics import (
    LEFT_PUNCT,
    MID_PUNCT,
    NARROW_CLOSE_QUOTE,
    NARROW_OPEN_QUOTE,
    OPEN_PUNCT,
    _CHAR_BOXES_CACHE,
    _INK_RIGHT_CACHE,
    _INK_RIGHT_RATIO,
    _LAYOUT_CACHE,
    _LINE_SPANS_CACHE,
    _layout_metrics,
    _native_line_spans,
    _shape_line_spacing_info,
    calibrate_justified_indent,
    clear_render_caches,
    group_lines,
    guard_justified_stretch,
    ink_box,
    ink_height,
    native_lines,
)
from course_review import check as check_placeholders
from layout_solver import (
    BOARD_KIND_MAP,
    CAPSULE_BELOW_SPACE_AFTER,
    CAPSULE_SAFE_BOTTOM_Y,
    DEFAULT_BRUSH_HEIGHT_RATIO,
    LAYOUT_OVERRIDE_BOUNDS,
    LAYOUT_OVERRIDE_FAMILIES,
    STYLE_PRESETS,
    _BOTTOM_BOARD_HEIGHT,
    _BOTTOM_BOARD_KINDS,
    _center_body_in_frame,
    _center_framed_scroll,
    _compute_table_layout,
    _def_norm_texts,
    _detect_bottom_board,
    _inject_inline_pinyin,
    _slot_key,
    _study_wide_cands,
    _study_wide_line_ratio,
    compute_fulltext_box,
    compute_study_base_size,
    compute_study_wide_base_size,
    default_right_def_board_contract,
    resolve_continuity_groups,
    resolve_layout_overrides,
    solve_framed_appreciation_contract,
    solve_fulltext_contract,
    solve_study_split_contract,
    solve_study_wide_contract,
    validate_layout_overrides,
)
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
    PINYIN_PAREN_RE,
    PINYIN_RE,
    RED,
    SHARED,
    _is_pinyin_paren_match,
    apply_pinyin_fonts,
    char_span,
    characters,
    geometry,
    locate,
    normalize,
    normalize_pinyin_parens,
    paste,
    place_syntax,
    quiet_powerpoint,
    require,
    send_behind,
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
HETERO_BRUSH_SEAM_OVERLAP = 0.85  # ~1.7pt seam kiss for adjacent different-color brushes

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
    from lesson_policy import default_lesson_citation
    raw = normalize(meta.get('title', '')).strip()
    return default_lesson_citation(raw) or (f'——选自{raw}' if raw.startswith('《') and '》' in raw else f'——选自《{raw}》')


def keep_ids(slide, ids):
    for sh in list(slide.Shapes):
        if sh.Id not in ids and not str(sh.Name).startswith(PRE_PREFIX):
            sh.Delete()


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
        for attr in ('Alignment', 'LeftIndent', 'RightIndent',
                     'LineRuleBefore', 'LineRuleAfter', 'LineRuleWithin',
                     'SpaceBefore', 'SpaceAfter', 'SpaceWithin'):
            try:
                setattr(dpf, attr, getattr(spf, attr))
            except Exception:
                pass
        try:
            common_indent = float(spf.FirstLineIndent)
            if common_indent > -1e6:
                dpf.FirstLineIndent = common_indent
        except Exception:
            pass
        try:
            p_cnt = str_.Paragraphs.Count
            for p_i in range(1, p_cnt + 1):
                sp_pf = str_.Paragraphs.Item(p_i).ParagraphFormat
                dp_pf = dtr.Paragraphs.Item(p_i).ParagraphFormat
                dp_pf.Alignment = sp_pf.Alignment
                dp_pf.FirstLineIndent = sp_pf.FirstLineIndent
        except Exception:
            pass
        try:
            dst.TextFrame.TextRange.ParagraphFormat.HangingPunctuation = (
                src_sh.TextFrame.TextRange.ParagraphFormat.HangingPunctuation
            )
        except Exception:
            pass
        base_face = str(sf.NameFarEast or sf.Name or BODY)
        apply_pinyin_fonts(dst, base_font=base_face)
        tighten_pinyin_paren_spacing(dst, base_font=base_face)
    return dst


def char_boxes(sh, indices=None, *, full=None, line_edges=False):
    """Thin mock-compatible wrapper delegating to com_metrics.char_boxes."""
    return _com_metrics.char_boxes(
        sh,
        indices,
        full=full,
        line_edges=line_edges,
        layout_metrics_fn=_layout_metrics,
        characters_fn=characters,
        words_fn=words,
        native_lines_fn=native_lines,
    )


def _visual_ink_right(sh):
    """Thin mock-compatible wrapper delegating to com_metrics._visual_ink_right."""
    return _com_metrics._visual_ink_right(
        sh,
        words_fn=words,
        layout_metrics_fn=_layout_metrics,
        native_lines_fn=native_lines,
        characters_fn=characters,
    )


def _para_end_metrics(defs_sh, full, paras, line_index):
    return _com_metrics._para_end_metrics(defs_sh, full, paras, line_index, characters_fn=characters)


def _para_first_top(defs_sh, full, paras, line_index):
    return _com_metrics._para_first_top(defs_sh, full, paras, line_index, characters_fn=characters)


def place_callout(slide, material, spec, anchor_rects=None, blocked=None, text_sh=None, frame_rect=None):
    return _board_components.place_callout(
        slide,
        material,
        spec,
        anchor_rects=anchor_rects,
        blocked=blocked,
        text_sh=text_sh,
        frame_rect=frame_rect,
        char_boxes_fn=char_boxes,
    )


def align_citation_to_board(cite_sh, board_left, board_width, *, right_pad=42.0, body_sh=None, lock_to_frame=True):
    return _board_components.align_citation_to_board(
        cite_sh,
        board_left,
        board_width,
        right_pad=right_pad,
        body_sh=body_sh,
        lock_to_frame=lock_to_frame,
        visual_ink_right_fn=_visual_ink_right,
    )


def place_frame_citation(cite_sh, frame_l, frame_t, frame_w, frame_h, *, right_pad=42.0, body_sh=None, border_inset=16.0, bottom_pad_override=None):
    return _board_components.place_frame_citation(
        cite_sh,
        frame_l,
        frame_t,
        frame_w,
        frame_h,
        right_pad=right_pad,
        body_sh=body_sh,
        border_inset=border_inset,
        bottom_pad_override=bottom_pad_override,
        visual_ink_right_fn=_visual_ink_right,
    )


def align_citation(cite_sh, body_sh, box_left, box_width):
    return _board_components.align_citation(
        cite_sh,
        body_sh,
        box_left,
        box_width,
        visual_ink_right_fn=_visual_ink_right,
    )


def smart_left_layout(sh, text, *, frame_left, frame_width, frame_top, frame_height,
                      top_reserve, bottom_reserve, min_side_pad,
                      max_fill_ratio, sz_cands, line_ratio_fn,
                      width_deltas=None, padding='normal', lock_size=False, width_offset=0.0,
                      justify_stretch_guard=False):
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
        bool(justify_stretch_guard),
    )

    def format_body(sz, lr, align_val=4):
        set_text_box(sh, text, font=BODY, size=sz, line_multiple=lr,
                     align=align_val, indent=sz * 2, anchor=1)

    cached_layout = _LAYOUT_CACHE.get(layout_key)
    if cached_layout is not None:
        new_x, bw, sz, lr, actual_h, para_indents, eff_align = cached_layout
        set_geometry(sh, new_x, avail_top, bw, avail_h)
        format_body(sz, lr, align_val=eff_align)
        for p_i, p_ind in enumerate(para_indents, 1):
            sh.TextFrame2.TextRange.Paragraphs.Item(p_i).ParagraphFormat.FirstLineIndent = p_ind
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
    para_indents = calibrate_justified_indent(sh)
    eff_align = 4
    if justify_stretch_guard and guard_justified_stretch(sh):
        eff_align = 1
        try:
            tr2 = sh.TextFrame2.TextRange
            para_indents = tuple(
                round(float(tr2.Paragraphs.Item(i).ParagraphFormat.FirstLineIndent or 0.0), 2)
                for i in range(1, int(tr2.Paragraphs.Count) + 1)
            )
        except Exception:
            para_indents = (round(sz * 2.0, 2),)
    actual_h = ink_height(sh)
    ink_l, _, _, _ = ink_box(sh)
    ink_r = _visual_ink_right(sh)
    # Visual center shift: center actual glyph ink block [ink_l, ink_r] inside the frame
    ink_cx = (ink_l + ink_r) / 2.0
    shift_x = frame_cx - ink_cx
    new_x = max(inner_l, min(inner_r - bw, bx + shift_x))
    sh.Left = new_x
    _LAYOUT_CACHE[layout_key] = (new_x, bw, sz, lr, actual_h, para_indents, eff_align)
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


def _clean_orth_polygon(pts):
    """Remove duplicate and collinear vertices from a closed orthogonal polygon."""
    if not pts:
        return []
    dedup = []
    for pt in pts:
        x, y = round(float(pt[0]), 2), round(float(pt[1]), 2)
        if not dedup or abs(x - dedup[-1][0]) > 0.05 or abs(y - dedup[-1][1]) > 0.05:
            dedup.append((x, y))
    if len(dedup) >= 2 and abs(dedup[0][0] - dedup[-1][0]) <= 0.05 and abs(dedup[0][1] - dedup[-1][1]) <= 0.05:
        dedup.pop()
    changed = True
    while changed and len(dedup) >= 4:
        changed = False
        nxt = []
        n = len(dedup)
        for i in range(n):
            p_prev = dedup[(i - 1) % n]
            p_cur = dedup[i]
            p_next = dedup[(i + 1) % n]
            same_x = abs(p_prev[0] - p_cur[0]) <= 0.05 and abs(p_cur[0] - p_next[0]) <= 0.05
            same_y = abs(p_prev[1] - p_cur[1]) <= 0.05 and abs(p_cur[1] - p_next[1]) <= 0.05
            if same_x or same_y:
                changed = True
                continue
            nxt.append(p_cur)
        dedup = nxt
    return dedup


def _polygon_bbox(pts):
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    x0, x1 = min(xs), max(xs)
    y0, y1 = min(ys), max(ys)
    return (x0, y0, max(1.0, x1 - x0), max(1.0, y1 - y0))


def _frame_polygons_for_span(all_lines, sel_lines, font_size, *, max_right=None):
    """Build unified closed orthogonal dashed-frame polygon(s) hugging ONLY the selected text.

    - Single-line or pure-block selections produce a single 4-vertex rectangle.
    - Multi-line wrapped selections with prefix/suffix (L-shape, inverted-L, 8-vertex staircase)
      are merged into ONE continuous outer-contour polygon with ZERO interior seam bars,
      falling back to 2 separate boxes ONLY when two lines have no horizontal overlap at all.
    """
    pad_l = 2.5
    pad_r = 2.0
    pad_y = 2.2
    if not sel_lines:
        return []

    def _clamp_r(x1):
        return min(float(x1), float(max_right)) if max_right is not None else float(x1)

    def _rect_poly(x0, y0, x1, y1, *, compact=False):
        pl = 1.8 if compact else pad_l
        pr = 1.5 if compact else pad_r
        rx0 = float(x0) - pl
        rx1 = _clamp_r(float(x1) + pr)
        rx1 = max(rx0 + font_size * 0.85, rx1)
        ry1 = max(float(y0) + font_size * 0.85, float(y1))
        pts = _clean_orth_polygon([(rx0, y0), (rx1, y0), (rx1, ry1), (rx0, ry1)])
        return {'points': pts, 'rect': _polygon_bbox(pts)}

    def _match_full(sl):
        cy = (sl[1] + sl[3]) / 2.0
        return min(all_lines, key=lambda fl: abs((fl[1] + fl[3]) / 2.0 - cy))

    if len(sel_lines) == 1:
        x, y, r, b = sel_lines[0]
        compact = (r - x) <= font_size * 1.45
        py = 1.6 if compact else pad_y
        return [_rect_poly(x, y - py, r, b + py, compact=compact)]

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

    # Pure rectangular block (no prefix and no suffix)
    if not top_part and not bot_part:
        x0 = min(l[0] for l in sel_lines)
        x1 = max(l[2] for l in sel_lines)
        return [_rect_poly(x0, sel_lines[0][1] - pad_y, x1, sel_lines[-1][3] + pad_y)]

    non_prefix = [l for l in sel_lines if l is not top_part]
    non_suffix = [l for l in sel_lines if l is not bot_part]
    full_xL = min(l[0] for l in (non_prefix or sel_lines)) - pad_l
    full_xR = _clamp_r(max(l[2] for l in (non_suffix or sel_lines)) + pad_r)

    bands = []  # list of [xL, xR, yT_raw, yB_raw]
    if top_part is not None:
        t_xL = float(top_part[0]) - pad_l
        if abs(t_xL - full_xL) <= font_size * 0.6:
            t_xL = full_xL
        t_xR = max(t_xL + font_size * 0.85, full_xR)
        bands.append([t_xL, t_xR, float(top_part[1]), float(top_part[3])])
    if mid:
        m_xR = max(full_xL + font_size * 0.85, full_xR)
        bands.append([full_xL, m_xR, float(mid[0][1]), float(mid[-1][3])])
    if bot_part is not None:
        b_xR = _clamp_r(float(bot_part[2]) + pad_r)
        if abs(full_xR - b_xR) <= font_size * 0.6:
            b_xR = full_xR
        b_xR = max(full_xL + font_size * 0.85, b_xR)
        bands.append([full_xL, b_xR, float(bot_part[1]), float(bot_part[3])])

    # Merge adjacent bands that share identical horizontal bounds
    merged_bands = []
    for b in bands:
        if merged_bands and abs(merged_bands[-1][0] - b[0]) <= 0.5 and abs(merged_bands[-1][1] - b[1]) <= 0.5:
            merged_bands[-1][3] = b[3]
        else:
            merged_bands.append(list(b))
    bands = merged_bands

    if len(bands) == 1:
        b = bands[0]
        pts = _clean_orth_polygon([(b[0], b[2] - pad_y), (b[1], b[2] - pad_y), (b[1], b[3] + pad_y), (b[0], b[3] + pad_y)])
        return [{'points': pts, 'rect': _polygon_bbox(pts)}]

    # Check horizontal connectivity between every adjacent pair of bands
    min_overlap = max(8.0, font_size * 0.45)
    connected = all(
        (min(bands[i][1], bands[i + 1][1]) - max(bands[i][0], bands[i + 1][0])) >= min_overlap
        for i in range(len(bands) - 1)
    )
    if not connected:
        # Disjoint 2-line selection (e.g. rightmost 1-2 chars on line 1 + leftmost 1-2 chars on line 2)
        out = []
        for idx_b, b in enumerate(bands):
            y0 = b[2] - pad_y
            y1 = b[3] + pad_y
            if idx_b + 1 < len(bands):
                seam = (b[3] + bands[idx_b + 1][2]) / 2.0
                y1 = min(y1, seam - 1.25)
            if idx_b > 0:
                seam = (bands[idx_b - 1][3] + b[2]) / 2.0
                y0 = max(y0, seam + 1.25)
            pts = _clean_orth_polygon([(b[0], y0), (b[1], y0), (b[1], y1), (b[0], y1)])
            out.append({'points': pts, 'rect': _polygon_bbox(pts)})
        return out

    # Single unified closed orthogonal polygon (zero interior horizontal seams)
    n = len(bands)
    y_tops = [bands[0][2] - pad_y]
    y_bots = []
    for i in range(n - 1):
        seam = (bands[i][3] + bands[i + 1][2]) / 2.0
        y_bots.append(seam)
        y_tops.append(seam)
    y_bots.append(bands[-1][3] + pad_y)

    raw_pts = []
    # Trace right boundary top -> bottom
    for i in range(n):
        raw_pts.append((bands[i][1], y_tops[i]))
        raw_pts.append((bands[i][1], y_bots[i]))
    # Trace left boundary bottom -> top
    for i in range(n - 1, -1, -1):
        raw_pts.append((bands[i][0], y_bots[i]))
        raw_pts.append((bands[i][0], y_tops[i]))

    pts = _clean_orth_polygon(raw_pts)
    return [{'points': pts, 'rect': _polygon_bbox(pts)}]


def _frame_rects_for_span(all_lines, sel_lines, font_size, *, max_right=None):
    """Compatibility wrapper returning bounding rect(s) of unified dashed-frame polygon(s)."""
    return [item['rect'] for item in _frame_polygons_for_span(all_lines, sel_lines, font_size, max_right=max_right)]


def _build_dashed_frame_shape(slide, material, rect, points, *, frame_proto=None, font_size=20.0):
    """Create a native editable orange dashed frame (rectangle or unified closed orthogonal polygon)."""
    is_polygon = bool(points and len(points) >= 5)
    if not is_polygon:
        if frame_proto is not None:
            obj = frame_proto.Duplicate().Item(1)
        else:
            obj = clone_preinjected(slide, 'M', 6, 16, fallback_deck=material, fallback_paste=paste)
        set_geometry(obj, *rect)
        if rect[2] < font_size * 2.4:
            try:
                obj.Line.Weight = 1.75
            except Exception:
                pass
        return obj

    # Native editable freeform polygon matching template orange dashed frame (#EE752F, 3pt, sysDash)
    line_rgb = 0x2F75EE
    line_weight = 3.0
    line_dash = 4  # msoLineSysDash / sysDash
    if frame_proto is not None:
        try:
            line_rgb = int(frame_proto.Line.ForeColor.RGB)
        except Exception:
            pass
        try:
            w = float(frame_proto.Line.Weight)
            if w > 0.5:
                line_weight = w
        except Exception:
            pass
        try:
            ds = int(frame_proto.Line.DashStyle)
            if ds > 0:
                line_dash = ds
        except Exception:
            pass
    fb = slide.Shapes.BuildFreeform(0, float(points[0][0]), float(points[0][1]))
    for x, y in points[1:]:
        fb.AddNodes(0, 0, float(x), float(y))
    fb.AddNodes(0, 0, float(points[0][0]), float(points[0][1]))
    obj = fb.ConvertToShape()
    try:
        obj.Fill.Visible = 0
    except Exception:
        pass
    try:
        obj.Line.Visible = -1
        obj.Line.ForeColor.RGB = line_rgb
        obj.Line.Weight = line_weight
        obj.Line.DashStyle = line_dash
    except Exception:
        pass
    return obj



def _find_shape_by_name(slide, *names):
    for nm in names:
        try:
            return slide.Shapes.Item(nm)
        except Exception:
            continue
    return None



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
        is_hetero = (
            left.get('brush_id') is not None
            and right.get('brush_id') is not None
            and left.get('brush_id') != right.get('brush_id')
        )
        seam_pad = HETERO_BRUSH_SEAM_OVERLAP if is_hetero else BRUSH_SEAM_OVERLAP
        left['rect'] = (lx, ly, seam + seam_pad - lx, lh)
        right_x = seam - seam_pad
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


QUOTE_PAIRS = (('“', '”'), ('‘', '’'), ('「', '」'), ('『', '』'))
_QUOTE_INNER_END_PUNCT = set('。！？，；：')


def expand_matched_quotes(full, start, count, blocked=None):
    """Expand a span to include immediately enclosing matched quote pairs only.

    Never grabs a dangling single opening/closing quote on a partial clause.
    `blocked`, if provided, is a set of character indices already claimed by sibling spans.
    """
    if not full or count <= 0:
        return start, count
    s, e = start, start + count
    n = len(full)
    blocked = blocked or set()

    def _can_add(lo, hi):
        return all(i not in blocked for i in range(lo, hi))

    while True:
        changed = False
        for open_q, close_q in QUOTE_PAIRS:
            if s > 0 and full[s - 1] == open_q:
                new_e = None
                if e < n and full[e] == close_q:
                    new_e = e + 1
                elif e + 1 < n and full[e] in _QUOTE_INNER_END_PUNCT and full[e + 1] == close_q:
                    new_e = e + 2
                if new_e is not None and _can_add(s - 1, s) and _can_add(e, new_e):
                    s, e = s - 1, new_e
                    changed = True
                    break
            seg = full[s:e]
            open_cnt = seg.count(open_q)
            close_cnt = seg.count(close_q)
            if open_cnt > close_cnt:
                new_e = None
                if e < n and full[e] == close_q:
                    new_e = e + 1
                elif e + 1 < n and full[e] in _QUOTE_INNER_END_PUNCT and full[e + 1] == close_q:
                    new_e = e + 2
                if new_e is not None and _can_add(e, new_e):
                    e = new_e
                    changed = True
                    break
            if close_cnt > open_cnt and s > 0 and full[s - 1] == open_q and _can_add(s - 1, s):
                s -= 1
                changed = True
                break
        if not changed:
            break
    return s, e - s


def expand_merged_quote_spans(merged_spans, full):
    """Expand each merged mark span to wrap matched quote pairs without colliding with sibling spans."""
    if not full or not merged_spans:
        return merged_spans
    result = list(merged_spans)
    for idx, (mode, color, start, count) in enumerate(result):
        blocked = {
            i
            for other_idx, (_, _, os_, oc_) in enumerate(result)
            if other_idx != idx
            for i in range(os_, os_ + oc_)
        }
        ns, nc = expand_matched_quotes(full, start, count, blocked=blocked)
        result[idx] = (mode, color, ns, nc)
    return result


def _brush_right_pad(full, end, font_size):
    """Compensate for the native brush's upper-right staggered recess when a line ends on a high closing quote."""
    if 0 < end <= len(full) and full[end - 1] in NARROW_CLOSE_QUOTE:
        return font_size * 0.10 + BRUSH_SEAM_OVERLAP
    return None


def _resolve_red_green_clash(merged_spans, red_intervals):
    """Avoid placing #C00000 red text directly over bright lime-green (#2CC428) brush.

    If any green brush overlaps a red span on the slide, remap green brushes consistently
    to warm amber ('orange') when unused, or light sky-blue ('blue') otherwise.
    """
    if not red_intervals or not merged_spans:
        return merged_spans
    has_clash = any(
        mode == 'brush' and color == 'green'
        and any(rs < start + count and re_ > start for rs, re_ in red_intervals)
        for mode, color, start, count in merged_spans
    )
    if not has_clash:
        return merged_spans
    used_colors = {color for mode, color, _, _ in merged_spans if mode == 'brush'}
    fallback = 'orange' if 'orange' not in used_colors else ('blue' if 'blue' not in used_colors else 'orange')
    return [
        (mode, fallback if (mode == 'brush' and color == 'green') else color, start, count)
        for mode, color, start, count in merged_spans
    ]


def apply_marks(slide, material, text_sh, marks_spec, prefix='研读｜刷条｜', frame_proto=None,
                height_ratio=DEFAULT_BRUSH_HEIGHT_RATIO, default_color='orange', red_spec=None):
    """Add native brush highlights or master's native orange dashed frames behind text_sh."""
    if not marks_spec:
        return []
    full = words(text_sh)
    spans = [locate_span(full, item) for item in marks_spec]
    has_frame = any(isinstance(item, dict) and item.get('mode') == 'frame' for item in marks_spec)
    merged_spans = merge_brush_spans(marks_spec, spans, full=full, default_color=default_color)
    merged_spans = expand_merged_quote_spans(merged_spans, full)
    if red_spec:
        red_intervals = []
        for r_item in red_spec:
            try:
                rs, rc = locate(full, selector_obj(r_item), '标红')
                red_intervals.append((rs, rs + rc))
            except Exception:
                continue
        merged_spans = _resolve_red_green_clash(merged_spans, red_intervals)
    indices = {i for _, _, start, count in merged_spans for i in range(start, start + count)}
    boxes = char_boxes(text_sh, indices, full=full, line_edges=has_frame)
    all_lines = group_lines(boxes) if has_frame else []
    key, _, _, font_size, _ = _layout_metrics(text_sh, full)
    phys_spans = _native_line_spans(text_sh, full, key) if not has_frame else []
    frame_max_right = float(text_sh.Left) + float(text_sh.Width) + min(7.5, font_size * 0.42)
    all_rects = []
    draw_items = []
    for mode, color, start, count in merged_spans:
        sub_spans = [(start, count)] if mode == 'frame' else split_non_ellipsis_spans(full, start, count)
        for s_start, s_count in sub_spans:
            lines = group_lines(boxes[s_start:s_start + s_count])
            if not lines:
                continue
            if mode == 'frame':
                # Drop pure-punctuation stray fragments on multi-line spans so lone marks never get detached boxes
                if len(lines) >= 2:
                    kept = []
                    for ln in lines:
                        ln_chars = [
                            full[i] for i in range(s_start, s_start + s_count)
                            if boxes[i] is not None and abs(boxes[i][1] - ln[1]) < 2.0
                        ]
                        if any(ch.isalnum() or ('\u4e00' <= ch <= '\u9fff') for ch in ln_chars):
                            kept.append(ln)
                    if kept:
                        lines = kept
                polys = _frame_polygons_for_span(all_lines, lines, font_size, max_right=frame_max_right)
                draw_items.extend({'mode': 'frame', 'rect': poly['rect'], 'points': poly['points']} for poly in polys)
            else:
                brush_id = BRUSH_ID.get(color, 40)
                for line in lines:
                    line_indices = [i for i in range(s_start, s_start + s_count)
                                    if boxes[i] is not None and abs(boxes[i][1] - line[1]) < 2.0]
                    mid_i = line_indices[0]
                    seg_end = line_indices[-1] + 1
                    seg_right_pad = _brush_right_pad(full, seg_end, font_size)
                    phys_idx = next((pi for pi, (pa, pb) in enumerate(phys_spans) if pa <= mid_i < pb), None)
                    draw_items.append({
                        'mode': 'brush', 'brush_id': brush_id, 'line': line, 'phys_idx': phys_idx,
                        'start': line_indices[0], 'end': seg_end, 'right_pad': seg_right_pad,
                        'rect': brush_rect(line, font_size, fixed_offset=True, height_ratio=height_ratio, right_pad=seg_right_pad),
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
                it['rect'] = brush_rect(it['line'], font_size, fixed_offset=True, height_ratio=height_ratio, right_pad=it.get('right_pad'))
    join_brush_segments([item for item in draw_items if item['mode'] == 'brush'], full)
    for idx, item in enumerate(draw_items, 1):
        rect = item['rect']
        if item['mode'] == 'frame':
            obj = _build_dashed_frame_shape(
                slide, material, rect, item.get('points'),
                frame_proto=frame_proto, font_size=font_size,
            )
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



def _citation_font_size(body_sz, *, max_size=18.0):
    """Ensure citation font size is always strictly smaller than body text (never inverted)."""
    return min(float(max_size), max(13.5, round(float(body_sz) - 1.5, 1)))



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
    - L3: `focus` defaults to unified-polygon orange dashed frame ('frame', unless explicit mode='brush');
      `highlight` / `marks` default to sentence-by-sentence highlight brush ('brush') so long-narration
      reading slides advance visual focus sentence by sentence while keeping the section's yellow 3D label
      fixed (honoring explicit mode='frame' when requested).
    """
    if 'focus' in spec and spec['focus']:
        f = spec['focus']
        item = dict(f) if isinstance(f, dict) else {'text': f}
        if level in ('L1', 'L2'):
            item['mode'] = 'brush'
        else:
            item.setdefault('mode', 'frame')
        item.setdefault('color', spec.get('color', 'orange'))
        return [item]
    raw = spec.get('marks') or ([spec['highlight']] if spec.get('highlight') else [])
    if not raw:
        return []
    items = [dict(m) if isinstance(m, dict) else {'text': m} for m in raw]
    for it in items:
        it.setdefault('color', spec.get('color', 'orange'))
        if level in ('L1', 'L2'):
            it['mode'] = 'brush'
        else:
            it['mode'] = 'frame' if it.get('mode') == 'frame' else 'brush'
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

    def _add_theme_tags(bucket, spec_val, default_style='l1_orange'):
        if not spec_val:
            return
        items = spec_val if isinstance(spec_val, list) else [spec_val]
        for it in items:
            style = default_style if isinstance(it, str) else (it.get('style') or default_style)
            if style in ('point_tag', 'item36', 'focus_note', 'note_tag', 'item06', 'viewpoint_dashed', 'card_dashed'):
                _add(bucket, ('M', 5, 10))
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

    def _add_marks(bucket, marks_spec, has_frame_proto=False, default_color='orange', has_red=False):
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
                bid = BRUSH_ID.get(color, 40)
                _add(bucket, ('M', 2, bid))
                if has_red and bid == BRUSH_ID['green']:
                    _add(bucket, ('M', 2, BRUSH_ID['orange']))
                    _add(bucket, ('M', 2, BRUSH_ID['blue']))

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
            _add_marks(bucket, marks_spec, has_frame_proto=False, default_color=spec.get('color') or 'orange', has_red=bool(spec.get('red')))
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
            _add_marks(bucket, marks_spec, has_frame_proto=False, default_color=spec.get('color') or 'orange', has_red=bool(spec.get('red')))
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
            _add_callouts(bucket, spec.get('callout'))
        elif stype == 'appreciation':
            app_full = '\r'.join(spec.get('paragraphs') or [])
            app_fulltext = bool(
                spec.get('no_frame')
                or spec.get('reuse_fulltext')
                or (ft_norm and normalize(app_full).strip() == ft_norm and not spec.get('require_green_frame'))
                or '通读' in str(spec.get('section', '') or '')
            )
            _add_marks(bucket, spec.get('marks', []), has_frame_proto=False, default_color=spec.get('color') or 'blue', has_red=bool(spec.get('red')))
            if spec.get('translation'):
                _add(bucket, ('M', 8, 8))
            _add_title_note(bucket, spec.get('title_note'))
            if spec.get('focus_note'):
                _add(bucket, ('M', 5, 10))
            tt_spec = spec.get('theme_tag')
            _add_theme_tags(bucket, tt_spec, default_style='point_tag' if app_fulltext else 'l1_orange')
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
    def __init__(self, app, level, meta, *, can_park=False, shared_deck=None, layout_overrides=None, study_base_size=None, study_wide_base_size=None):
        require(level in LEVEL_MASTERS, f'不支持的级别：{level}（应为 L1/L2/L3）')
        self.app = app
        self.level = level
        self.master_path = LEVEL_MASTERS[level]
        self.meta = meta
        self.can_park = can_park
        self.shared_deck = shared_deck
        self.layout_overrides = validate_layout_overrides(layout_overrides)
        self.study_base_size = float(study_base_size) if study_base_size else None
        self.study_wide_base_size = float(study_wide_base_size) if study_wide_base_size else None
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
        """Anchor study_split to split base size and wide frames/appreciation to wide base size."""
        if family == 'study_split':
            cap = self.study_base_size
        elif family == 'study_wide':
            cap = self.study_wide_base_size if self.study_wide_base_size is not None else (
                self.study_base_size if (self.study_base_size is not None and self.study_base_size >= 24.0) else None
            )
        else:
            cap = self.study_wide_base_size if (self.study_wide_base_size is not None and self.study_wide_base_size >= 24.0) else None
        if cap is not None and cands and cands[0] >= cap:
            capped = [c for c in cands if c <= cap]
            if not capped or capped[0] < cap:
                capped = [cap] + capped
            cands = tuple(capped)
        return self._shift_sz_cands(family, cands)

    def _shift_line_fn(self, family, fn):
        delta = self._ovr(family, 'line_spacing_delta', 0.0)
        if not delta:
            return fn
        return lambda x: max(1.15, min(1.65, fn(x) + delta))

    def _optically_center_body(self, body_sh, frame_t, frame_h, *, cite_sh=None, border_inset=32.0, y_off=0.0):
        """Optically center actual glyph ink vertically inside [frame_t + border_inset, cite_top]
        so multi-line passages never crowd the top green border while leaving excess space above citation.
        """
        try:
            lines = group_lines(char_boxes(body_sh))
        except Exception:
            lines = []
        if not lines:
            return
        glyph_t = float(lines[0][1])
        glyph_b = float(lines[-1][3])
        glyph_h = max(1.0, glyph_b - glyph_t)
        vis_top = float(frame_t) + float(border_inset)
        if cite_sh is not None:
            try:
                vis_bot = float(ink_box(cite_sh)[1])
            except Exception:
                vis_bot = float(frame_t) + float(frame_h) - float(border_inset)
        else:
            vis_bot = float(frame_t) + float(frame_h) - float(border_inset)
        band_h = vis_bot - vis_top
        if band_h <= glyph_h + 12.0:
            return
        slack = band_h - glyph_h
        target_t = vis_top + slack * 0.50 + float(y_off or 0.0)
        min_t = vis_top + min(22.0, slack * 0.48)
        max_t = vis_bot - glyph_h - min(16.0, slack * 0.48)
        if max_t >= min_t:
            target_t = max(min_t, min(max_t, target_t))
        delta = target_t - glyph_t
        if abs(delta) >= 0.5:
            body_sh.Top = float(body_sh.Top) + delta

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
            min_split_sz = None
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
                _, _, s_sz, ah = smart_left_layout(
                    probe_orig, ot,
                    frame_left=frame_l, frame_width=frame_w, frame_top=frame_t, frame_height=base_frame_h,
                    top_reserve=36.0, bottom_reserve=96.0, min_side_pad=32.0,
                    max_fill_ratio=0.81 if n_orig <= 75 else 0.83,
                    sz_cands=sz_cands,
                    line_ratio_fn=self._shift_line_fn('study_split', lambda x: 1.40 if x >= 24 else (1.36 if x >= 21 else 1.34)),
                    width_deltas=(0.0, 8.0, -6.0, -12.0),
                    padding=sp.get('padding') or pad_mode,
                    lock_size=True,
                    width_offset=float(self._ovr('study_split', 'body_width_delta', 0.0) or 0.0),
                )
                max_actual_h = max(max_actual_h, ah)
                min_split_sz = s_sz if min_split_sz is None else min(min_split_sz, s_sz)
            cite_bot_pad = self._ovr('study_split', 'cite_bottom_pad', None)
            split_contract = solve_study_split_contract(
                body_left=frame_l,
                body_width=frame_w,
                actual_h=max_actual_h,
                cite_bottom_pad=cite_bot_pad,
            )
            self._split_frame_lock = {
                'frame_h': split_contract.frame_rect.height,
                'cite_y': split_contract.cite_rect.top,
                'cite_sz': _citation_font_size(min_split_sz if min_split_sz is not None else 20.0, max_size=18.0),
                'cite_box': None,
            }

            # Right-column definition font-size, line-multiple & below-line capsule spacing locks per group
            probe_defs = by_id(probe_s, 21)
            right_contract = default_right_def_board_contract()
            set_geometry(probe_defs, *right_contract.safe_rect.to_tuple())
            for gid, final_sp in groups['split_def_final'].items():
                defs_texts, line_cats = _def_norm_texts(final_sp)
                self._split_def_locks[gid] = _fit_study_split_defs(probe_defs, defs_texts, line_cats)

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
                min_wide_sz = None
                max_wide_sz = None
                for sp in sub_slides:
                    ot = sp.get('original', '')
                    if not ot or ot in seen_orig:
                        continue
                    seen_orig.add(ot)
                    n_orig = len(ot)
                    wide_cands = self._cap_study_cands('study_wide', _study_wide_cands(n_orig))
                    _, _, w_sz, ah = smart_left_layout(
                        probe_w_orig, ot,
                        frame_left=104.7, frame_width=754.4, frame_top=116.2, frame_height=max_frame_h,
                        top_reserve=32.0 if not has_bot else 30.0,
                        bottom_reserve=30.0 if has_bot else (82.0 if show_cite else 34.0),
                        min_side_pad=48.0 if n_orig > 130 else 60.0,
                        max_fill_ratio=0.87 if n_orig > 130 else (0.83 if n_orig <= 110 else 0.85),
                        sz_cands=wide_cands,
                        line_ratio_fn=self._shift_line_fn('study_wide', _study_wide_line_ratio),
                        width_deltas=(0.0, 10.0, -8.0, -16.0),
                        padding=sp.get('padding') or pad_mode,
                        lock_size=True,
                        width_offset=float(self._ovr('study_wide', 'body_width_delta', 0.0) or 0.0),
                    )
                    max_ah = max(max_ah, ah)
                    min_wide_sz = w_sz if min_wide_sz is None else min(min_wide_sz, w_sz)
                    max_wide_sz = w_sz if max_wide_sz is None else max(max_wide_sz, w_sz)
                # Lock uniform body font size across passages in the same wide sub-family when sizes are close
                locked_wide_body_sz = (
                    float(min_wide_sz)
                    if (min_wide_sz is not None and max_wide_sz is not None and (max_wide_sz - min_wide_sz) <= 4.0)
                    else None
                )
                cite_bot_pad = self._ovr('study_wide', 'cite_bottom_pad', None)
                wide_contract = solve_study_wide_contract(
                    body_left=104.7,
                    body_width=754.4,
                    actual_h=max_ah,
                    has_bottom_board=has_bot,
                    bottom_board_h=max_bot_h,
                    show_citation=show_cite,
                    cite_bottom_pad=cite_bot_pad,
                )
                self._wide_frame_locks[has_bot] = {
                    'bh': wide_contract.frame_rect.height,
                    'bt': wide_contract.frame_rect.top,
                    'board_y': wide_contract.board_rect.top if wide_contract.board_rect else None,
                    'cite_y': wide_contract.cite_rect.top if wide_contract.cite_rect else (wide_contract.frame_rect.bottom - 22.0),
                    'cite_sz': _citation_font_size(min_wide_sz if min_wide_sz is not None else 20.0, max_size=18.0),
                    'body_sz': locked_wide_body_sz,
                    'cite_box': None,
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
                min_app_sz = None
                seen_f = set()
                for sp in sub_items:
                    full = '\r'.join(sp['paragraphs'])
                    if full in seen_f:
                        continue
                    seen_f.add(full)
                    n_full = len(full)
                    app_cands = (26, 25, 24, 22, 20) if n_full <= 55 else ((24, 23, 22, 20, 18.5, 17) if n_full <= 110 else (21, 20, 19, 18, 17, 16, 15, 14))
                    app_cands = self._cap_study_cands('appreciation', app_cands)
                    _, _, a_sz, ah = smart_left_layout(
                        probe_a_body, full,
                        frame_left=frame_l, frame_width=frame_w, frame_top=base_top, frame_height=max_frame_h,
                        top_reserve=top_res, bottom_reserve=bot_res,
                        min_side_pad=54.0 if is_long_any else 60.0,
                        max_fill_ratio=0.83 if n_full <= 110 else 0.85,
                        sz_cands=app_cands,
                        line_ratio_fn=self._shift_line_fn('appreciation', lambda x: 1.42 if x >= 24 else (1.38 if x >= 21 else 1.34)),
                        width_deltas=(0.0, 10.0, -8.0, -16.0),
                        padding=sp.get('padding') or pad_mode,
                        lock_size=True,
                        width_offset=float(self._ovr('appreciation', 'body_width_delta', 0.0) or 0.0),
                    )
                    max_ah = max(max_ah, ah)
                    min_app_sz = a_sz if min_app_sz is None else min(min_app_sz, a_sz)
                app_cite_pad = self._ovr('appreciation', 'cite_bottom_pad', None)
                app_contract = solve_framed_appreciation_contract(
                    body_left=frame_l,
                    body_width=frame_w,
                    actual_h=max_ah,
                    is_long_body=is_long_any,
                    has_bottom_board=has_bot,
                    bottom_board_h=max_bot_h,
                    show_title=show_title_any,
                    show_citation=show_cite_any,
                    locked_frame_l=frame_l,
                    locked_frame_w=frame_w,
                    cite_bottom_pad=app_cite_pad,
                )
                self._app_frame_locks[has_bot] = {
                    'frame_l': app_contract.frame_rect.left,
                    'frame_w': app_contract.frame_rect.width,
                    'bh': app_contract.frame_rect.height,
                    'bt': app_contract.frame_rect.top,
                    'board_y': app_contract.board_rect.top if app_contract.board_rect else None,
                    'cite_y': app_contract.cite_rect.top if app_contract.cite_rect else (app_contract.frame_rect.bottom - 22.0),
                    'cite_sz': _citation_font_size(min_app_sz if min_app_sz is not None else 20.0, max_size=18.0),
                    'cite_box': None,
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
        ft_w_delta = float(self._ovr('fulltext', 'body_width_delta', 0.0) or 0.0)
        bx, bw = compute_fulltext_box(n_chars, ft_w_delta)

        # Frame usable vertical band [76, 482] (keeps title comfortably below scroll top bar when cloned to reading)
        frame_top, frame_bot = 76.0, 482.0
        frame_h = frame_bot - frame_top
        max_body_h = (296.0 if author else 320.0) - (26.0 if citation else 0.0)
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

        calibrate_justified_indent(body_sh)
        h = ink_height(body_sh)

        # Optical horizontal ink centering inside 960pt canvas
        ink_l, _, _, _ = ink_box(body_sh)
        ink_r = _visual_ink_right(body_sh)
        shift_x = 480.0 - (ink_l + ink_r) / 2.0
        bx = max(84.0, min(960.0 - 84.0 - bw, bx + shift_x))

        ft_y_off = float(self._ovr('fulltext', 'body_y_offset', 0.0) or 0.0)
        ft_contract = solve_fulltext_contract(
            body_left=bx,
            body_width=bw,
            actual_h=h,
            chosen_size=chosen_size,
            has_author=bool(author),
            has_citation=bool(citation),
            body_y_offset=ft_y_off,
        )
        set_geometry(title_sh, *ft_contract.title_rect.to_tuple())
        set_text_box(title_sh, title, font=BODY, size=title_sz, line=round(title_sz * 1.22, 1), align=2)
        if author:
            au = title_sh.Duplicate().Item(1)
            au.Name = '全文｜作者'
            set_geometry(au, 180.0, ft_contract.title_rect.bottom + gap_ta, 600.0, author_h)
            set_text_box(au, author, font=BODY, size=author_sz, line=round(author_sz * 1.24, 1), align=2, color=GRAY)

        set_geometry(body_sh, *ft_contract.body_rect.to_tuple())

        if citation and ft_contract.cite_rect is not None:
            c = title_sh.Duplicate().Item(1)
            c.Name = '全文｜出处'
            cite_sz = _citation_font_size(chosen_size, max_size=20.0)
            set_geometry(c, *ft_contract.cite_rect.to_tuple())
            set_text_box(c, citation, font=BODY, size=cite_sz, line=round(cite_sz * 1.35, 1), align=3, color=DARK)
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
            calibrate_justified_indent(body_sh)
            h = ink_height(body_sh)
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
            try:
                r_cite_sh = s.Shapes.Item('全文｜出处')
                r_cite_sz = _citation_font_size(size, max_size=20.0)
                if float(r_cite_sh.TextFrame2.TextRange.Font.Size) > r_cite_sz:
                    set_text_box(r_cite_sh, words(r_cite_sh), font=BODY, size=r_cite_sz, line=round(r_cite_sz * 1.35, 1), align=3, color=DARK)
                    align_citation_to_board(r_cite_sh, 84.0, 792.0, right_pad=30.0)
            except Exception:
                pass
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
        has_frame_mark = any(isinstance(m, dict) and m.get('mode') == 'frame' for m in marks_spec)
        mark_prefix = '通读｜结构框｜' if has_frame_mark else '通读｜刷条｜'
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
            line_ratio_fn=self._shift_line_fn('study_split', lambda x: 1.40 if x >= 24 else (1.36 if x >= 21 else 1.34)),
            width_deltas=(0.0, 8.0, -6.0, -12.0),
            padding=pad_mode,
            lock_size=True,
            width_offset=float(self._ovr('study_split', 'body_width_delta', 0.0) or 0.0),
            justify_stretch_guard=True,
        )
        # Lock frame height & citation Y across study_split slides; vertically center current passage by its own actual_h
        cite_bot_pad = self._ovr('study_split', 'cite_bottom_pad', None)
        y_off = float(self._ovr('study_split', 'body_y_offset', 0.0) or 0.0)
        split_contract = solve_study_split_contract(
            body_left=ox,
            body_width=ow,
            actual_h=actual_h,
            locked_frame_h=(float(self._split_frame_lock['frame_h']) if self._split_frame_lock is not None else None),
            locked_cite_y=(float(self._split_frame_lock['cite_y']) if self._split_frame_lock is not None else None),
            cite_bottom_pad=cite_bot_pad,
            body_y_offset=y_off,
        )
        frame_h = split_contract.frame_rect.height
        cite_y = split_contract.cite_rect.top
        set_geometry(left_board, *split_contract.frame_rect.to_tuple())
        set_geometry(orig_sh, *split_contract.body_rect.to_tuple())

        # Citation locked to family-wide font size & coordinates so flipping passages never jumps
        cite = spec.get('citation') or _default_lesson_citation(self.meta)
        cite_sh = s.Shapes.Item('研读｜出处')
        cite_sz = (
            float(self._split_frame_lock['cite_sz'])
            if (self._split_frame_lock is not None and self._split_frame_lock.get('cite_sz') is not None)
            else _citation_font_size(sz, max_size=18.0)
        )
        set_geometry(cite_sh, *split_contract.cite_rect.to_tuple())
        set_text_box(cite_sh, cite, font=BODY, size=cite_sz, line=round(cite_sz * 1.35, 1), align=3, color=GRAY)
        place_frame_citation(cite_sh, frame_l, frame_t, frame_w, frame_h, right_pad=36.0, body_sh=orig_sh, bottom_pad_override=cite_bot_pad)
        if self._split_frame_lock is not None:
            if self._split_frame_lock.get('cite_box') is None:
                self._split_frame_lock['cite_box'] = (float(cite_sh.Left), float(cite_sh.Top), float(cite_sh.Width), float(cite_sh.Height))
            else:
                cl, ct, cw, ch = self._split_frame_lock['cite_box']
                if float(cite_sh.Top) <= ct + 0.5:
                    set_geometry(cite_sh, cl, ct, cw, ch)
        self._optically_center_body(orig_sh, frame_t, frame_h, cite_sh=cite_sh, border_inset=32.0, y_off=y_off)

        # Highlights and red words on original text
        rects = apply_marks(
            s, material, orig_sh,
            spec.get('marks') or ([spec['highlight']] if spec.get('highlight') else []),
            prefix='研读｜刷条｜', height_ratio=self._brush_ratio('study_split'),
            red_spec=spec.get('red', []),
        )
        apply_red(orig_sh, spec.get('red', []))

        # Right board: syntax replacement OR definitions (supports both plain strings and {"text": ..., "category": ...})
        if spec.get('syntax'):
            if cap is not None:
                cap.Delete()
            place_syntax(s, material, spec['syntax'])
        else:
            defs_texts, line_cats = _def_norm_texts(spec)
            defs_sh = s.Shapes.Item('研读｜释义')
            right_contract = default_right_def_board_contract()
            set_geometry(defs_sh, *right_contract.safe_rect.to_tuple())
            split_gid = (self._continuity_groups.get('split_def_group_by_idx') or {}).get(self._cur_slide_idx)
            def_lock = self._split_def_locks.get(split_gid) if split_gid else None
            used_cfg = _fit_study_split_defs(defs_sh, defs_texts, line_cats, locked_cfg=def_lock)
            group_bot_y = used_cfg['final_bottom_y'] if used_cfg else None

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
                        place_inline_capsule(s, new_cap, defs_sh, idx_line, group_bottom_y=group_bot_y, contract=right_contract)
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
        wlock = self._wide_frame_locks.get(has_bottom_board)
        wide_cands = self._cap_study_cands('study_wide', _study_wide_cands(n_orig))
        if wlock is not None and wlock.get('body_sz') is not None:
            locked_sz = float(wlock['body_sz'])
            wide_cands = tuple([locked_sz] + [c for c in wide_cands if c < locked_sz])
        max_frame_h = 268.0 if has_bottom_board else 356.0
        set_geometry(board, 104.7, 116.2, 754.4, max_frame_h)
        tx, tw, sz, actual_h = smart_left_layout(
            orig_sh, orig_text,
            frame_left=104.7, frame_width=754.4, frame_top=116.2, frame_height=max_frame_h,
            top_reserve=32.0 if not has_bottom_board else 30.0,
            bottom_reserve=30.0 if has_bottom_board else (82.0 if show_cite else 34.0),
            min_side_pad=48.0 if n_orig > 130 else 60.0,
            max_fill_ratio=0.87 if n_orig > 130 else (0.83 if n_orig <= 110 else 0.85),
            sz_cands=wide_cands,
            line_ratio_fn=self._shift_line_fn('study_wide', _study_wide_line_ratio),
            width_deltas=(0.0, 10.0, -8.0, -16.0),
            padding=pad_mode,
            lock_size=True,
            width_offset=float(self._ovr('study_wide', 'body_width_delta', 0.0) or 0.0),
        )

        # Lock wide frame geometry & citation Y per (has_bottom_board) sub-family; vertically center current passage by actual_h
        cite_bot_pad = self._ovr('study_wide', 'cite_bottom_pad', None)
        y_off = float(self._ovr('study_wide', 'body_y_offset', 0.0) or 0.0)
        wide_contract = solve_study_wide_contract(
            body_left=tx,
            body_width=tw,
            actual_h=actual_h,
            has_bottom_board=has_bottom_board,
            bottom_board_h=bottom_board_h,
            show_citation=show_cite,
            locked_bh=(float(wlock['bh']) if wlock is not None else None),
            locked_bt=(float(wlock['bt']) if wlock is not None else None),
            locked_board_y=(wlock['board_y'] if wlock is not None else None),
            locked_cite_y=(float(wlock['cite_y']) if wlock is not None else None),
            cite_bottom_pad=cite_bot_pad,
            body_y_offset=y_off,
        )
        bt, bh = wide_contract.frame_rect.top, wide_contract.frame_rect.height
        board_y = wide_contract.board_rect.top if wide_contract.board_rect else None
        set_geometry(board, *wide_contract.frame_rect.to_tuple())
        set_geometry(orig_sh, *wide_contract.body_rect.to_tuple())

        cite_sh = None
        if show_cite and wide_contract.cite_rect is not None:
            cite = spec.get('citation') or _default_lesson_citation(self.meta)
            cite_sh = orig_sh.Duplicate().Item(1)
            cite_sh.Name = '研读｜出处'
            cite_sz = (
                float(wlock['cite_sz'])
                if (wlock is not None and wlock.get('cite_sz') is not None)
                else _citation_font_size(sz, max_size=18.0)
            )
            set_geometry(cite_sh, *wide_contract.cite_rect.to_tuple())
            set_text_box(cite_sh, cite, font=BODY, size=cite_sz, line=round(cite_sz * 1.35, 1), align=3, color=GRAY)
            place_frame_citation(cite_sh, 104.7, bt, 754.4, bh, right_pad=50.0, body_sh=orig_sh, bottom_pad_override=cite_bot_pad)
            if wlock is not None:
                if wlock.get('cite_box') is None:
                    wlock['cite_box'] = (float(cite_sh.Left), float(cite_sh.Top), float(cite_sh.Width), float(cite_sh.Height))
                else:
                    cl, ct, cw, ch = wlock['cite_box']
                    if float(cite_sh.Top) <= ct + 0.5:
                        set_geometry(cite_sh, cl, ct, cw, ch)
        self._optically_center_body(orig_sh, bt, bh, cite_sh=cite_sh, border_inset=32.0, y_off=y_off)

        rects = apply_marks(
            s, material, orig_sh,
            spec.get('marks') or ([spec['highlight']] if spec.get('highlight') else []),
            prefix='研读｜刷条｜', height_ratio=self._brush_ratio('study_wide'),
            red_spec=spec.get('red', []),
        )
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
            qy = 268.0 - qh / 2
            set_geometry(q, 110.0, qy, 740.0, qh)
            qsz = 24 if q_lines == 1 else (22 if q_lines == 2 else 20)
            _style_question_bar(q, q_txt, size=qsz)
        else:
            q = clone_preinjected(s, 'M', 4, 14, fallback_deck=material, fallback_paste=paste)
            q.Name = '交互｜思考板'
            default_lbl = '读一读：' if kind == 'reading_task' else '想一想：'
            q_label = spec.get('prompt_title', default_lbl)
            q_text = normalize(spec['question'])
            qy, qh = 172.2, 195.8
            qy, qh = _style_think_board(q, q_label, q_text, qx=130.0, qy=qy, qw=700.0, qh=qh, is_bottom=False)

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
                calibrate_justified_indent(body_sh)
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
                line_ratio_fn=self._shift_line_fn('appreciation', lambda x: 1.42 if x >= 24 else (1.38 if x >= 21 else 1.34)),
                width_deltas=(0.0, 10.0, -8.0, -16.0),
                padding=pad_mode,
                lock_size=True,
                width_offset=float(self._ovr('appreciation', 'body_width_delta', 0.0) or 0.0),
            )
            app_cite_pad = self._ovr('appreciation', 'cite_bottom_pad', None)
            app_y_off = float(self._ovr('appreciation', 'body_y_offset', 0.0) or 0.0)
            alock = self._app_frame_locks.get(needs_bottom_space)
            app_contract = solve_framed_appreciation_contract(
                body_left=tx,
                body_width=tw,
                actual_h=actual_h,
                is_long_body=is_long_body,
                has_bottom_board=needs_bottom_space,
                bottom_board_h=bottom_board_h,
                show_title=not hide_title,
                show_citation=show_cite,
                locked_frame_l=(float(alock['frame_l']) if alock is not None else None),
                locked_frame_w=(float(alock['frame_w']) if alock is not None else None),
                locked_bh=(float(alock['bh']) if alock is not None else None),
                locked_bt=(float(alock['bt']) if alock is not None else None),
                locked_board_y=(alock['board_y'] if alock is not None else None),
                locked_cite_y=(float(alock['cite_y']) if alock is not None else None),
                cite_bottom_pad=app_cite_pad,
                body_y_offset=app_y_off,
            )
            frame_rect = app_contract.frame_rect.to_tuple()
            board_y = app_contract.board_rect.top if app_contract.board_rect else None
            if app_contract.cite_rect is not None:
                cite_y = app_contract.cite_rect.top
            set_geometry(board, *frame_rect)
            if not hide_title and app_contract.title_rect is not None:
                set_geometry(title_sh, *app_contract.title_rect.to_tuple())
            set_geometry(body_sh, *app_contract.body_rect.to_tuple())

        cite_sh = None
        if show_cite:
            cite = spec.get('citation') or _default_lesson_citation(self.meta)
            cite_sh = body_sh.Duplicate().Item(1)
            cite_sh.Name = '品读｜出处'
            try:
                app_body_sz = float(body_sh.TextFrame2.TextRange.Font.Size)
            except Exception:
                app_body_sz = 20.0
            alock_cite = self._app_frame_locks.get(needs_bottom_space) if frame_rect is not None else None
            cite_sz = (
                float(alock_cite['cite_sz'])
                if (alock_cite is not None and alock_cite.get('cite_sz') is not None)
                else _citation_font_size(app_body_sz, max_size=18.0)
            )
            if frame_rect is not None:
                fl, ft, fw, fh = frame_rect
                set_geometry(cite_sh, fl + 44.0, cite_y, fw - 94.0, 28)
                set_text_box(cite_sh, cite, font=BODY, size=cite_sz, line=round(cite_sz * 1.35, 1), align=3, color=GRAY)
                place_frame_citation(cite_sh, fl, ft, fw, fh, right_pad=50.0, body_sh=body_sh, bottom_pad_override=self._ovr('appreciation', 'cite_bottom_pad', None))
                if alock_cite is not None:
                    if alock_cite.get('cite_box') is None:
                        alock_cite['cite_box'] = (float(cite_sh.Left), float(cite_sh.Top), float(cite_sh.Width), float(cite_sh.Height))
                    else:
                        cl, ct, cw, ch = alock_cite['cite_box']
                        if float(cite_sh.Top) <= ct + 0.5:
                            set_geometry(cite_sh, cl, ct, cw, ch)
            else:
                set_geometry(cite_sh, 84.0 + 30.0, cite_y, 792.0 - 60.0, 28)
                set_text_box(cite_sh, cite, font=BODY, size=cite_sz, line=round(cite_sz * 1.35, 1), align=3, color=GRAY)
                align_citation_to_board(cite_sh, 84.0, 792.0, right_pad=30.0)

        rects = apply_marks(s, material, body_sh, spec.get('marks', []), prefix='品读｜刷条｜',
                            height_ratio=self._brush_ratio('appreciation'),
                            default_color=spec.get('color') or 'blue',
                            red_spec=spec.get('red', []))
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
            def_st = 'point_tag' if fulltext_match else 'l1_orange'
            sec_nm = str(spec.get('section') or '').strip()
            eff_st = def_st if isinstance(tt_spec, str) else (tt_spec.get('style') or def_st) if isinstance(tt_spec, dict) else def_st
            canon_st = 'point_tag' if eff_st in ('point_tag', 'item36', 'focus_note', 'note_tag', 'item06', 'viewpoint_dashed', 'card_dashed') else eff_st
            place_theme_tag(s, material, tt_spec, default_style=def_st,
                            locked_max_len=self._theme_tag_max_len.get((sec_nm, canon_st)))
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

        side_pad = 20.0 if cols == 3 else (28.0 if cols == 2 else 44.0)
        base_left = div_x + side_pad
        base_right = board_r - side_pad
        avail_w = base_right - base_left
        lower_left = base_left
        lower_w = avail_w
        upper_left = base_left
        upper_total_w = avail_w
        gap = 16.0 if cols == 3 else (26.0 if cols == 2 else 0.0)
        col_w = (upper_total_w - gap * (cols - 1)) / cols
        upper_para_after = (5.0 if cols == 3 else 6.0) if (is_list and len(k_lines) > 1) else 0.0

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

        _SPLIT_WORDS = (
            '动词', '名词', '形容', '容词', '代词', '副词', '这里', '意思', '样子',
            '用作', '当作', '表示', '比喻', '通假', '古义', '今义', '连续', '不断',
            '极度', '奢侈', '重量', '单位', '统治', '治者', '消灭', '放火', '攻占',
        )
        _NATURAL_BREAK_END = set('，、；：。）”’」』')

        def wrap_quality_penalty(box, ch_lines):
            """Penalize 1-char orphans (车。) and repeated mid-word splits (动 / 词) on wrapped summary entries."""
            n_lines = native_lines(box)
            if len(n_lines) <= len(ch_lines):
                return 0.0
            pen = 0.0
            prev_txt = ''
            for ln_obj in n_lines:
                ln_t = ln_obj.Text.strip()
                if not ln_t:
                    continue
                is_cont = ('：' not in ln_t[:12] and ':' not in ln_t[:12]) and bool(prev_txt)
                if is_cont:
                    cjk_n = sum(1 for ch in ln_t if '\u4e00' <= ch <= '\u9fff')
                    if cjk_n <= 1:
                        pen += 8.0
                    elif cjk_n == 2:
                        pen += 3.0
                    else:
                        pen += 0.5
                    if prev_txt[-1] not in _NATURAL_BREAK_END:
                        pair = prev_txt[-1] + ln_t[0]
                        pen += 4.5 if pair in _SPLIT_WORDS else 1.8
                prev_txt = ln_t
            return pen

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
        lower_cands = self._shift_sz_cands('summary', (24, 23, 22, 21, 20, 19, 18.5, 17.5, 17, 16))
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

        # Measure upper knowledge height across candidate font sizes (avoid exact 18.0 default so XML always writes explicit sz)
        raw_upper_cands = (20, 19, 18.5, 17.5, 17, 16, 15, 14) if cols == 3 else (24, 23, 22, 21, 20, 19, 18.5, 17.5, 17, 16, 15)
        upper_cands = self._shift_sz_cands('summary', raw_upper_cands)
        upper_metrics = []
        for usz in upper_cands:
            base_ur = (1.36 if cols == 3 else (1.42 if cols == 2 else 1.44)) + sum_lr_delta
            uline = round(usz * max(1.20, min(1.65, base_ur)), 1)
            if is_list and cols >= 2:
                chunks = balance_chunks(k_lines, len(col_boxes), col_w, usz)
                col_ws = alloc_col_widths(chunks, usz)
                max_ch = 0.0
                wrap_pen = 0.0
                cx_tmp = upper_left
                for c_idx, (box, ch_lines, cw_i) in enumerate(zip(col_boxes, chunks, col_ws)):
                    set_geometry(box, cx_tmp, board_t + 16.0, cw_i, 300.0)
                    set_text_box(box, '\r'.join(ch_lines), font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1, after=upper_para_after)
                    max_ch = max(max_ch, ink_height(box))
                    wrap_pen += wrap_quality_penalty(box, ch_lines)
                    cx_tmp += cw_i + gap
                upper_metrics.append((usz, uline, max_ch, chunks, wrap_pen, col_ws))
            else:
                k_text = '\r'.join(k_lines) if is_list else k_lines
                set_geometry(upper_sh, upper_left, board_t + 16.0, upper_total_w, 300.0)
                set_text_box(upper_sh, k_text, font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1, after=upper_para_after)
                uh = ink_height(upper_sh)
                wrap_pen = wrap_quality_penalty(upper_sh, k_lines) if is_list else 0.0
                upper_metrics.append((usz, uline, uh, None, wrap_pen, None))

        # Jointly pick the most readable & harmonious (upper_sz, lower_sz, div_y)
        fixed_div_y = float(spec['divider_y']) if spec.get('divider_y') is not None else None
        preferred_div = board_t + board_h * 0.56  # ~307pt, matches SHARED slide 16's 304.7pt proportion
        best_choice = None
        for u_rank, (usz, uline, uh, chunks, wrap_pen, col_ws_m) in enumerate(upper_metrics):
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
                # Keep upper vocab and lower takeaway harmoniously balanced (penalize lsz > usz + 2pt)
                harmony_pen = abs(lsz - usz) * 2.5 + (18.0 if (lsz - usz) > 2.0 else 0.0)
                score = u_rank * 3.8 + l_rank * 2.5 + harmony_pen + wrap_pen * 6.0
                if best_choice is None or score < best_choice[0]:
                    best_choice = (score, usz, uline, uh, chunks, lsz, lline, lh, div_y, col_ws_m)

        if best_choice is None:
            # Fallback to smallest measured sizes
            usz, uline, uh, chunks, _, col_ws_m = upper_metrics[-1]
            lsz, lline, lh = lower_metrics[-1]
            div_y = fixed_div_y if fixed_div_y is not None else max(220.0, min(372.0, board_t + board_h * (uh / max(1.0, uh + lh))))
        else:
            _, usz, uline, uh, chunks, lsz, lline, lh, div_y, col_ws_m = best_choice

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
            col_ws_final = col_ws_m if col_ws_m is not None else alloc_col_widths(chunks, usz)
            col_ink_ws = []
            cx_m = base_left
            for c_idx, (box, ch_lines, cw_i) in enumerate(zip(col_boxes, chunks, col_ws_final)):
                set_geometry(box, cx_m, u_top, cw_i, max(36.0, uh + 10.0))
                set_text_box(box, '\r'.join(ch_lines), font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1, after=upper_para_after)
                il, _, ir, _ = ink_box(box)
                col_ink_ws.append(min(cw_i, max(40.0, ir - il)))
                cx_m += cw_i + gap
            sum_col_w = sum(col_ink_ws)
            spare_w = max(0.0, avail_w - sum_col_w)
            tight_gap = max(18.0 if cols == 3 else 26.0, min(36.0 if cols == 3 else 56.0, spare_w / (cols + 0.6)))
            if sum_col_w + tight_gap * (cols - 1) > avail_w:
                tight_gap = max(14.0, (avail_w - sum_col_w) / max(1, cols - 1))
            u_block_w = sum_col_w + tight_gap * (cols - 1)
            need_total_w = sum(col_ink_ws[:-1]) + tight_gap * (cols - 1) + max(col_ink_ws[-1], col_ws_final[-1])
            max_shift = max(0.0, avail_w - need_total_w)
            group_w = max(u_block_w, l_ink_w)
            extra_x = max(0.0, avail_w - group_w)
            content_left = base_left + min(36.0, max_shift, extra_x * 0.45)
            cur_x = content_left
            for c_idx, (box, ch_lines, cw_ink, cw_alloc) in enumerate(zip(col_boxes, chunks, col_ink_ws, col_ws_final)):
                # Never shrink below measured cw_alloc so final text never re-wraps worse than measured
                box_w = min(base_right - cur_x, max(cw_alloc, cw_ink + 14.0))
                set_geometry(box, cur_x, u_top, box_w, max(36.0, uh + 10.0))
                set_text_box(box, '\r'.join(ch_lines), font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1, after=upper_para_after)
                cur_x += cw_ink + tight_gap
        else:
            k_text = '\r'.join(k_lines) if is_list else k_lines
            set_geometry(upper_sh, base_left, u_top, avail_w, max(36.0, uh + 10.0))
            set_text_box(upper_sh, k_text, font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1, after=upper_para_after)
            ul, _, ur, _ = ink_box(upper_sh)
            u_block_w = max(0.0, ur - ul)
            group_w = max(u_block_w, l_ink_w)
            extra_x = max(0.0, avail_w - group_w)
            content_left = base_left + min(36.0, extra_x * 0.45)
            set_geometry(upper_sh, content_left, u_top, base_right - content_left, max(36.0, uh + 10.0))
            set_text_box(upper_sh, k_text, font=BODY, size=usz, line=uline, align=1, indent=0, anchor=1, after=upper_para_after)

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
    study_wide_base_size = compute_study_wide_base_size(all_slides)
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
        'lesson_citation': plan.get('lesson_citation') or _default_lesson_citation({'title': plan.get('title', '')}),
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
        renderer = LessonRenderer(
            app, level, meta, can_park=True, layout_overrides=layout_overrides,
            study_base_size=study_base_size, study_wide_base_size=study_wide_base_size,
        )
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
    try:
        from auto_update import maybe_sync_in_background
        maybe_sync_in_background()
    except Exception:
        pass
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
