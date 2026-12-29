"""Modular PowerPoint component renderers and board dispatchers."""
from __future__ import annotations

import math

from com_metrics import (
    _para_end_metrics,
    _para_first_top,
    _visual_ink_right,
    char_boxes,
    group_lines,
    ink_box,
    ink_height,
    native_lines,
)
from layout_solver import (
    BOARD_KIND_MAP,
    CAPSULE_BELOW_SPACE_AFTER,
    CAPSULE_SAFE_BOTTOM_Y,
    RightDefBoardContract,
    _compute_table_layout,
    _slot_key,
    default_right_def_board_contract,
)
from native import by_id
from ooxml_inject import clone_preinjected, find_preinjected
from study_group import (
    BODY,
    DARK,
    DEFINITION_FACE,
    PINYIN_PAREN_RE,
    RED,
    _is_pinyin_paren_match,
    apply_pinyin_fonts,
    char_span,
    geometry,
    locate,
    normalize,
    paste,
    require,
    set_geometry,
    words,
)

THINK_TITLE_GREEN = 0x358254  # BGR for #548235 deep sage green
THINK_TITLE_FONT = '字魂5号-无外润黑体'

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


def tighten_pinyin_paren_spacing(sh, *, base_font=None):
    """Tighten excessive sidebearing whitespace around fullwidth parens on inline pinyin."""
    try:
        if sh.Type == 6:
            for i in range(1, sh.GroupItems.Count + 1):
                tighten_pinyin_paren_spacing(sh.GroupItems.Item(i), base_font=base_font)
            return
        if not sh.HasTextFrame:
            return
        full_s = words(sh)
    except Exception:
        return
    if not full_s or '（' not in full_s or '）' not in full_s:
        return
    try:
        from win32com.client.dynamic import Dispatch
        tr2 = Dispatch(sh.TextFrame2.TextRange)
        tr2._FlagAsMethod('Characters')
        sz = float(tr2.Font.Size or 0.0)
    except Exception:
        return
    if sz <= 0.0:
        return
    face = base_font or ''
    is_def_face = (face == DEFINITION_FACE)
    before_open_han = -round(sz * 0.42, 1)
    after_close_punct = -round(sz * (0.56 if is_def_face else 0.48), 1)
    after_close_han = -round(sz * 0.42, 1)
    for m in PINYIN_PAREN_RE.finditer(full_s):
        if not _is_pinyin_paren_match(full_s, m):
            continue
        s_idx, e_idx = m.start(), m.end() - 1
        if full_s[s_idx] != '（' or full_s[e_idx] != '）':
            continue
        if s_idx > 0 and '\u4e00' <= full_s[s_idx - 1] <= '\u9fff':
            try:
                f_prev = tr2.Characters(*char_span(full_s, s_idx - 1, 1)).Font
                f_prev.Spacing = before_open_han
                if face:
                    f_prev.Name = f_prev.NameFarEast = f_prev.NameAscii = face
            except Exception:
                pass
        nxt = e_idx + 1
        if nxt < len(full_s) and full_s[nxt] not in ('\r', '\n', '\v', ' '):
            spc_val = after_close_punct if full_s[nxt] in '：，。；、' else after_close_han
            try:
                f_close = tr2.Characters(*char_span(full_s, e_idx, 1)).Font
                f_close.Spacing = spc_val
                if face:
                    f_close.Name = f_close.NameFarEast = f_close.NameAscii = face
            except Exception:
                pass


def set_text_box(sh, text, *, font=BODY, size=24, line=None, line_multiple=None, align=1, indent=0, color=DARK, anchor=1, after=0, bold=0, hanging_punctuation=None):
    """Apply normalized typography, alignment, line spacing, and pinyin styling to a textbox."""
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
    tr.Font.Name = tr.Font.NameFarEast = tr.Font.NameAscii = font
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
    hp_val = -1 if (hanging_punctuation is True or (hanging_punctuation is None and align == 4)) else 0
    try:
        sh.TextFrame.TextRange.ParagraphFormat.HangingPunctuation = hp_val
    except Exception:
        pass
    apply_pinyin_fonts(sh, base_font=font)
    tighten_pinyin_paren_spacing(sh, base_font=font)


def walk_text_shapes(shape):
    """Yield all leaf shapes with a text frame, recursing into nested groups."""
    if shape.Type == 6:
        for i in range(1, shape.GroupItems.Count + 1):
            yield from walk_text_shapes(shape.GroupItems.Item(i))
    elif shape.HasTextFrame:
        yield shape


def set_group_text(shape, text):
    """Replace text in a shape or the first non-empty text-bearing leaf in a group."""
    for it in walk_text_shapes(shape):
        if words(it).strip():
            it.TextFrame.TextRange.Text = normalize(text)
            return
    for it in walk_text_shapes(shape):
        it.TextFrame.TextRange.Text = normalize(text)
        return


def _capsule_dims(cat_len, *, compact=False):
    n = max(2, int(cat_len or 4))
    if compact:
        return max(68.0, n * 15.0 + 12.0), 24.5, 14.5
    return max(78.0, n * 17.5 + 14.0), 27.5, 16.5


def _below_anchor_para(paras, line_index):
    """Keep a below-line capsule under a 古今异义's (今) continuation line instead of colliding with it."""
    if 0 <= line_index + 1 < len(paras) and paras[line_index + 1].lstrip().startswith(('（今）', '(今)')):
        return line_index + 1
    return line_index


def _def_orphan_count(defs_sh, paras):
    """Count definition paragraphs that wrap onto >=2 lines with a <=1 CJK/alnum orphan last line."""
    try:
        lns = native_lines(defs_sh)
    except Exception:
        return 0
    if not lns:
        return 0
    para_lines = [[] for _ in paras]
    p_idx = 0
    acc_len = 0
    for ln in lns:
        raw = str(getattr(ln, 'Text', ln))
        stripped = raw.rstrip('\r\n')
        if not stripped.strip():
            if raw.endswith(('\r', '\n')) and p_idx + 1 < len(paras):
                p_idx += 1
                acc_len = 0
            continue
        if p_idx < len(paras):
            para_lines[p_idx].append(stripped.strip())
            acc_len += len(stripped)
            if raw.endswith(('\r', '\n')) or acc_len >= len(paras[p_idx].rstrip()):
                p_idx += 1
                acc_len = 0
    orphans = 0
    for grp in para_lines:
        if len(grp) >= 2:
            last_t = grp[-1]
            core_n = sum(1 for ch in last_t if '\u4e00' <= ch <= '\u9fff' or ch.isalnum())
            if core_n <= 1:
                orphans += 1
    return orphans


def _apply_study_split_def_cfg(defs_sh, defs_texts, cfg):
    """Apply a resolved definition typography config onto defs_sh."""
    set_text_box(
        defs_sh, '\r'.join(defs_texts),
        font=DEFINITION_FACE, size=cfg['dsz'],
        line_multiple=cfg['line_multiple'],
        align=1, anchor=1, after=cfg['after'],
    )
    for anc in cfg.get('below_space_paras', ()):
        if 0 <= anc < len(defs_texts):
            try:
                defs_sh.TextFrame2.TextRange.Paragraphs.Item(anc + 1).ParagraphFormat.SpaceAfter = CAPSULE_BELOW_SPACE_AFTER
            except Exception:
                pass


def _fit_study_split_defs(defs_sh, defs_texts, line_cats, *, locked_cfg=None, contract: RightDefBoardContract | None = None):
    """Lay out right-column study_split definitions, avoiding 1-char orphans and reserving breathing space."""
    eff_contract = contract or default_right_def_board_contract()
    safe_l = eff_contract.safe_rect.left
    safe_r = eff_contract.safe_rect.right
    safe_bot = eff_contract.safe_rect.bottom
    safe_h = eff_contract.safe_rect.height
    breath_bot = min(safe_bot - 10.0, 396.0)
    breath_h = max(48.0, breath_bot - eff_contract.safe_rect.top)

    if locked_cfg is not None:
        _apply_study_split_def_cfg(defs_sh, defs_texts, locked_cfg)
        return locked_cfg

    if not defs_texts:
        set_text_box(defs_sh, '', font=DEFINITION_FACE, size=24, line_multiple=1.35, align=1, anchor=1, after=0)
        return {'dsz': 24.0, 'line_multiple': 1.35, 'after': 0.0, 'below_space_paras': (), 'final_bottom_y': eff_contract.safe_rect.top}

    cands = (24, 22, 20, 18.5, 17, 16, 15.5)
    chosen = None
    best_breath = None   # (orphan_count, -dsz, cfg)
    best_hard = None     # (orphan_count, -dsz, cfg)
    last_applied_dsz = None

    for dsz in cands:
        lm = 1.35 if dsz >= 19 else 1.28
        base_after = 4.0 if len(defs_texts) > 1 else 0.0
        set_text_box(
            defs_sh, '\r'.join(defs_texts),
            font=DEFINITION_FACE, size=dsz, line_multiple=lm,
            align=1, anchor=1, after=base_after,
        )
        last_applied_dsz = float(dsz)
        full = words(defs_sh)
        paras = full.split('\r')
        need_below = []
        for idx_l, cat_name in (line_cats or {}).items():
            if not (0 <= idx_l < len(paras)) or not paras[idx_l].strip():
                continue
            m = _para_end_metrics(defs_sh, full, paras, idx_l)
            if m is None:
                continue
            cmp_cw, _, _ = _capsule_dims(len(str(cat_name).strip()), compact=True)
            if m[0] + 5.0 + cmp_cw > safe_r:
                need_below.append(idx_l)

        if need_below and dsz > 17.0:
            can_recover_inline = any(
                (safe_l + len(defs_texts[idx_l]) * 16.5 + 5.0 + _capsule_dims(len(str(line_cats[idx_l]).strip()), compact=True)[0]) <= safe_r
                for idx_l in need_below
                if 0 <= idx_l < len(defs_texts)
            )
            if can_recover_inline:
                continue

        below_space_paras = set()
        extra_tail = 0.0
        for idx_l in need_below:
            anc = _below_anchor_para(paras, idx_l)
            if anc < len(paras) - 1:
                below_space_paras.add(anc)
                try:
                    defs_sh.TextFrame2.TextRange.Paragraphs.Item(anc + 1).ParagraphFormat.SpaceAfter = CAPSULE_BELOW_SPACE_AFTER
                except Exception:
                    pass
            else:
                extra_tail = max(extra_tail, CAPSULE_BELOW_SPACE_AFTER)

        ib = float(ink_box(defs_sh)[3])
        ih = float(ink_height(defs_sh))
        orphans = _def_orphan_count(defs_sh, paras)
        cand_cfg = {
            'dsz': float(dsz),
            'line_multiple': lm,
            'after': base_after,
            'below_space_paras': tuple(sorted(below_space_paras)),
            'final_bottom_y': ib,
        }
        chosen = cand_cfg

        fits_hard = (ib + extra_tail <= safe_bot - 1.0) and (ih + extra_tail <= safe_h - 1.0)
        fits_breath = (
            fits_hard
            and (ib <= breath_bot + 0.01)
            and (ih <= breath_h + 0.01)
        )
        if fits_hard:
            key = (orphans, -float(dsz))
            if best_hard is None or key < best_hard[:2]:
                best_hard = (orphans, -float(dsz), cand_cfg)
        if fits_breath:
            key = (orphans, -float(dsz))
            if best_breath is None or key < best_breath[:2]:
                best_breath = (orphans, -float(dsz), cand_cfg)
            if orphans == 0:
                break
            # Only step down to >= 18.5pt to eliminate 1-char orphans; never shrink below 18.5pt solely for an orphan
            if dsz <= 18.5:
                break

    final_cfg = best_breath[2] if best_breath is not None else (best_hard[2] if best_hard is not None else chosen)
    if final_cfg is not None and last_applied_dsz != final_cfg['dsz']:
        _apply_study_split_def_cfg(defs_sh, defs_texts, final_cfg)
    return final_cfg


def place_inline_capsule(slide, cap_shape, defs_sh, line_index, *, group_bottom_y=None, contract: RightDefBoardContract | None = None):
    """Scale native category capsule compactly and place it inline or inside its reserved below-line gap."""
    eff_contract = contract or default_right_def_board_contract()
    safe_r = eff_contract.safe_rect.right
    safe_bot = eff_contract.safe_rect.bottom

    full = words(defs_sh)
    paras = full.split('\r')
    m = _para_end_metrics(defs_sh, full, paras, line_index)
    if m is None:
        return
    end_x, mid_y, _ = m
    cat_len = max((len(words(leaf).strip()) for leaf in walk_text_shapes(cap_shape) if words(leaf).strip()), default=4)
    std_cw, std_ch, std_fsz = _capsule_dims(cat_len, compact=False)
    cmp_cw, cmp_ch, cmp_fsz = _capsule_dims(cat_len, compact=True)

    if end_x + 7.0 + std_cw <= safe_r - 1.0:
        cx, cy, cw, ch, cap_fsz = end_x + 7.0, mid_y - std_ch / 2.0, std_cw, std_ch, std_fsz
    elif end_x + 5.0 + cmp_cw <= safe_r:
        cx, cy, cw, ch, cap_fsz = end_x + 5.0, mid_y - cmp_ch / 2.0, cmp_cw, cmp_ch, cmp_fsz
    else:
        anc = _below_anchor_para(paras, line_index)
        anc_m = _para_end_metrics(defs_sh, full, paras, anc) or m
        cx = float(defs_sh.Left)
        slot_top = anc_m[2] + 2.0
        next_top = _para_first_top(defs_sh, full, paras, anc + 1)
        if next_top is not None:
            slot_bot = next_top - 2.0
            avail_gap = slot_bot - slot_top
            if avail_gap >= std_ch:
                cw, ch, cap_fsz = std_cw, std_ch, std_fsz
                cy = slot_top + (avail_gap - ch) / 2.0
            elif avail_gap >= cmp_ch:
                cw, ch, cap_fsz = cmp_cw, cmp_ch, cmp_fsz
                cy = slot_top + (avail_gap - ch) / 2.0
            else:
                cw, ch, cap_fsz = cmp_cw, max(20.0, avail_gap), cmp_fsz
                cy = min(slot_top, slot_bot - ch)
        else:
            avail_bot = safe_bot - slot_top
            if avail_bot >= std_ch:
                cw, ch, cap_fsz = std_cw, std_ch, std_fsz
                cy = slot_top
            else:
                cw, ch, cap_fsz = cmp_cw, min(cmp_ch, max(20.0, avail_bot)), cmp_fsz
                cy = slot_top

    cy = min(safe_bot - ch, cy)
    cx = min(safe_r + 1.0 - cw, cx)
    set_geometry(cap_shape, cx, cy, cw, ch)
    for leaf in walk_text_shapes(cap_shape):
        if words(leaf).strip():
            leaf.TextFrame2.AutoSize = 0
            leaf.TextFrame2.WordWrap = 0
            leaf.TextFrame2.VerticalAnchor = 3
            leaf.TextFrame2.MarginLeft = leaf.TextFrame2.MarginRight = 4
            leaf.TextFrame2.MarginTop = leaf.TextFrame2.MarginBottom = 0
            leaf.TextFrame2.TextRange.Font.Size = cap_fsz
            leaf.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
            leaf.TextFrame2.TextRange.ParagraphFormat.FirstLineIndent = 0
            leaf.TextFrame2.TextRange.ParagraphFormat.LeftIndent = 0


def overlap(a, b, margin=1):
    return min(a[2], b[2]) + margin > max(a[0], b[0]) and min(a[3], b[3]) + margin > max(a[1], b[1])


def place_theme_tag(slide, material, spec, *, default_style='l1_orange', locked_max_len=None, locked_pos=None):
    """Paste native hierarchy tags (item12..item25 on P9) or native yellow/blue-dashed note_tag (item06 on P5)."""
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

    if style in ('point_tag', 'item36', 'focus_note', 'note_tag', 'item06', 'viewpoint_dashed', 'card_dashed'):
        eff_len = max(len(text), int(locked_max_len or 0))
        font_sz = 20 if eff_len <= 10 else (18 if eff_len <= 16 else 16)
        ideal_tw = max(144.0, min(268.0, eff_len * (font_sz + 1.5) + 60.0))
        max_card_right = 856.0
        if isinstance(pos, (list, tuple)) and len(pos) == 4:
            tx, ty, tw, th = [float(v) for v in pos]
            if tx + tw > max_card_right:
                tw = max(132.0, max_card_right - tx)
        elif isinstance(pos, (list, tuple)) and len(pos) == 2:
            tw = ideal_tw
            th = 48.0 if (eff_len * (font_sz + 1.0) + 46.0 <= tw) else 62.0
            tx = min(float(pos[0]), max_card_right - tw)
            ty = float(pos[1])
        elif locked_pos is not None:
            tx, ty, tw, th = locked_pos
            if tx + tw > max_card_right:
                tx = max(576.0, max_card_right - tw)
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
            min_tx = max(576.0, title_right + 18.0)
            avail_w = max(132.0, max_card_right - min_tx)
            tw = min(ideal_tw, avail_w)
            tx = max(min_tx, max_card_right - tw)
            is_single_line = (eff_len * (font_sz + 1.0) + 46.0) <= tw
            ty = max(72.0, title_top - 4.0)
            th = 48.0 if is_single_line else 62.0
            try:
                body_sh = slide.Shapes.Item('全文｜原文')
                b_top = ink_box(body_sh)[1]
                if ty + th > b_top - 8.0:
                    th = max(40.0, b_top - ty - 10.0)
            except Exception:
                pass
        # Clone native item36 (非翻译类型解释板子、点题板子 on material P5: ID 10)
        raw_grp = clone_preinjected(slide, 'M', 5, 10, fallback_deck=material, fallback_paste=paste)
        outer = list(raw_grp.Ungroup()) if raw_grp.Type == 6 else [raw_grp]
        bg_grp = next((p for p in outer if p.Type == 6), outer[0])
        tb = next((p for p in outer if p.HasTextFrame), None)
        bg_parts = list(bg_grp.Ungroup()) if bg_grp.Type == 6 else [bg_grp]
        card_grp = next((p for p in bg_parts if p.Type == 6), bg_parts[0])
        icon_pic = next((p for p in bg_parts if p.Type != 6), None)
        card_x = tx + 10.0
        card_y = ty + 6.0
        card_w = max(122.0, tw - 10.0)
        card_h = max(34.0, th - 6.0)
        card_grp.Name = f'主题标签｜观点卡｜{text[:8]}'
        set_geometry(card_grp, card_x, card_y, card_w, card_h)
        if icon_pic is not None:
            icon_pic.Name = f'主题标签｜图标｜{text[:8]}'
            nat_w = float(icon_pic.Width) if float(icon_pic.Width) > 1.0 else 58.7
            nat_h = float(icon_pic.Height) if float(icon_pic.Height) > 1.0 else 53.4
            ih = min(31.0, max(24.0, card_h * 0.72))
            iw = round(ih * (nat_w / nat_h), 1)
            set_geometry(icon_pic, tx, ty, iw, ih)
            try:
                icon_pic.ZOrder(0)
            except Exception:
                pass
        if tb is None:
            tb = slide.Shapes.AddTextbox(1, card_x + 22.0, card_y + 4.0, max(60.0, card_w - 34.0), max(24.0, card_h - 8.0))
        tb.Name = f'主题标签｜正文｜{text[:8]}'
        set_geometry(tb, card_x + 22.0, card_y + 4.0, max(60.0, card_w - 34.0), max(24.0, card_h - 8.0))
        set_text_box(tb, text, font=DEFINITION_FACE, size=font_sz, line=round(font_sz * 1.32, 1),
                     align=2, indent=0, color=DARK, anchor=3)
        tb.TextFrame2.WordWrap = -1
        try:
            tb.ZOrder(0)
        except Exception:
            pass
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
    """Paste item26 (空间顺序·整套 on material P9: IDs 19, 23, 24) for 1..4 side-by-side cards."""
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
        row_h = 34.0
        body_h = max(84.0, len(items) * row_h + 22.0)
        body = clone_preinjected(slide, 'M', 9, 23, fallback_deck=material, fallback_paste=paste)
        body.Name = f'序列卡底｜{idx + 1}'
        set_geometry(body, cx, cy + 44.0, card_w, body_h)
        for r_idx, item_txt in enumerate(items):
            row_sh = clone_preinjected(slide, 'M', 9, 24, fallback_deck=material, fallback_paste=paste)
            row_sh.Name = f'序列卡项｜{idx + 1}_{r_idx + 1}'
            set_geometry(row_sh, cx + 8.0, cy + 54.0 + r_idx * row_h, card_w - 16.0, 30.0)
            row_sh.TextFrame.TextRange.Text = normalize(str(item_txt))
            row_sh.TextFrame2.WordWrap = -1
            row_sh.TextFrame2.TextRange.Font.Size = 19 if len(str(item_txt)) <= 10 else 17
            row_sh.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
            row_sh.TextFrame2.VerticalAnchor = 3


def place_callout(slide, material, spec, anchor_rects=None, blocked=None, text_sh=None, frame_rect=None, *, char_boxes_fn=None):
    """Paste native callout(s) from 小古文模板素材.pptx page 1 avoiding text lines, boards, frame borders, and banner."""
    if not spec:
        return
    get_char_boxes = char_boxes_fn or char_boxes
    obs = list(blocked) if blocked else []
    body_lines = group_lines(get_char_boxes(text_sh)) if text_sh is not None else []
    if body_lines and not obs:
        obs = list(body_lines)
    obs.append((0.0, 0.0, 480.0, 92.0))
    if isinstance(spec, list):
        for item in spec:
            placed_box = place_callout(
                slide, material, item,
                anchor_rects=anchor_rects, blocked=obs, text_sh=text_sh,
                frame_rect=frame_rect, char_boxes_fn=get_char_boxes,
            )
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
    native_sz = sh.TextFrame2.TextRange.Font.Size
    sh.TextFrame.TextRange.Text = normalize(text)
    if native_sz >= 50:
        base_sz = 38.0 if len(text) <= 4 else (34.0 if len(text) <= 6 else 30.0)
    else:
        base_sz = 34.0 if len(text) <= 5 else (30.0 if len(text) <= 7 else 27.0)
    sh.TextFrame2.WordWrap = 0

    anchor_lines = []
    if anchor_txt and text_sh is not None:
        full = words(text_sh)
        boxes = get_char_boxes(text_sh)
        sel = anchor_txt if isinstance(anchor_txt, dict) else {'text': anchor_txt}
        st, cnt = locate(full, sel, '花字锚点')
        anchor_lines = group_lines(boxes[st:st + cnt])

    ar_boxes = [(rx, ry, rx + rw, ry + rh) for rx, ry, rw, rh in anchor_rects] if anchor_rects else []

    if frame_rect is not None:
        fl, ft, fw, fh = [float(v) for v in frame_rect]
        fr_r, fr_b = fl + fw, ft + fh
        inner_l = fl + 24.0
        inner_r = fr_r - 28.0
        inner_t = ft + 22.0
        inner_b = fr_b - 24.0
        min_x, max_x, min_y, max_y = inner_l, inner_r, inner_t, inner_b
        sz_steps = [base_sz]
        for s_cand in (28.0, 26.0, 24.0, 22.0):
            if s_cand < sz_steps[-1] - 0.5:
                sz_steps.append(s_cand)
    else:
        fl = ft = fw = fh = fr_r = fr_b = None
        min_x, max_x, min_y, max_y = 105.0, 855.0, 70.0, 486.0
        sz_steps = [base_sz]

    def _build_candidates(w, h, ox, oy):
        cands = []
        if anchor_lines:
            first, last = anchor_lines[0], anchor_lines[-1]
            mid_first_x = max(min_x, min(max_x - w, (first[0] + first[2] - w) / 2.0))
            mid_last_x = max(min_x, min(max_x - w, (last[0] + last[2] - w) / 2.0))
            if pos == 'below':
                cands.extend([
                    (mid_last_x, last[3] + 8.0),
                    (last[2] + 12.0, (last[1] + last[3] - h) / 2.0),
                    (mid_first_x, first[1] - h - 6.0),
                    (first[0] - w - 12.0, (first[1] + first[3] - h) / 2.0),
                ])
            else:
                cands.extend([
                    (mid_first_x, first[1] - h - 6.0),
                    (last[2] + 12.0, (last[1] + last[3] - h) / 2.0),
                    (mid_last_x, last[3] + 8.0),
                    (first[0] - w - 12.0, (first[1] + first[3] - h) / 2.0),
                    (max_x - w, first[1] - h - 6.0),
                    (max_x - w, last[3] + 8.0),
                ])
        if ar_boxes:
            first, last = ar_boxes[0], ar_boxes[-1]
            mid_first_x = max(min_x, min(max_x - w, (first[0] + first[2] - w) / 2.0))
            mid_last_x = max(min_x, min(max_x - w, (last[0] + last[2] - w) / 2.0))
            cands.extend([
                (max(min_x, min(max_x - w, first[0])), first[1] - h - 6.0),
                (last[2] + 10.0, (last[1] + last[3] - h) / 2.0),
                (mid_last_x, last[3] + 8.0),
                (max(min_x, min(max_x - w, last[0])), last[3] + 8.0),
                (mid_first_x, first[1] - h - 6.0),
                (max_x - w, first[1] - h - 6.0),
                (max_x - w, last[3] + 8.0),
                (first[0] - w - 10.0, first[1]),
            ])
        if isinstance(pos, (list, tuple)) and len(pos) == 2:
            cands.insert(0, (float(pos[0]) + ox, float(pos[1]) + oy))
        elif pos == 'right_top':
            cands.insert(0, (max_x - w, min_y + 4.0 if frame_rect is not None else 82.0))
        elif pos == 'left_top':
            cands.insert(0, (min_x + 8.0 if frame_rect is not None else 142.0, min_y + 4.0 if frame_rect is not None else 92.0))
        elif pos == 'bottom':
            cands.insert(0, ((min_x + max_x - w) / 2.0, max_y - h - 4.0 if frame_rect is not None else 398.0))
        elif pos == 'top':
            cands.insert(0, ((min_x + max_x - w) / 2.0, min_y + 2.0 if frame_rect is not None else 94.0))

        if frame_rect is not None:
            if body_lines:
                b_first, b_last = body_lines[0], body_lines[-1]
                b_top, b_bot = b_first[1], b_last[3]
                cands.extend([
                    (b_last[2] + 12.0, (b_last[1] + b_last[3] - h) / 2.0),
                    ((min_x + max_x - w) / 2.0, b_bot + 10.0),
                    (max_x - w, b_bot + 10.0),
                    (max(min_x, min(max_x - w, b_last[0])), b_bot + 10.0),
                    (min_x + 12.0, b_bot + 10.0),
                    (max_x - w, max(min_y, (min_y + b_top - h) / 2.0)),
                    ((min_x + max_x - w) / 2.0, max(min_y, (min_y + b_top - h) / 2.0)),
                ])
            cands.extend([
                ((min_x + max_x - w) / 2.0, max_y - h - 4.0),
                (min_x + 12.0, max_y - h - 4.0),
                (max_x - w, max_y - h - 4.0),
                (max_x - w, min_y + 2.0),
                ((min_x + max_x - w) / 2.0, min_y + 2.0),
                (min_x + 12.0, min_y + 2.0),
            ])
        else:
            cands.extend([
                ((960.0 - w) / 2.0, 434.0),
                (850.0 - w, 434.0),
                (140.0, 434.0),
                ((960.0 - w) / 2.0, 404.0),
                (850.0 - w, 404.0),
                (140.0, 404.0),
                (850.0 - w, 74.0),
                ((960.0 - w) / 2.0, 74.0),
            ])
        return cands

    chosen = None
    chosen_metrics = None
    last_state = None
    for sz in sz_steps:
        sh.TextFrame2.TextRange.Font.Size = sz
        sh.Width = max(120.0, sz * (len(text) + 0.9))
        l, t, r, b = ink_box(sh)
        ox, oy = l - sh.Left, t - sh.Top
        # WordArt/bevel display callouts render wider than TextRange.BoundWidth; cover full shape + glyph box
        w = max(60.0, r - l, float(sh.Width) - max(0.0, ox), len(text) * sz * 1.08)
        h = max(26.0, b - t, float(sh.Height) - max(0.0, oy))
        cands = _build_candidates(w, h, ox, oy)
        last_state = (sz, w, h, ox, oy, cands)
        for cx, cy in cands:
            sh_l = cx - ox
            sh_t = cy - oy
            sh_r = max(cx + w, sh_l + float(sh.Width))
            sh_b = max(cy + h, sh_t + float(sh.Height))
            if (
                min_x <= min(cx, sh_l) and sh_r <= max_x
                and min_y <= min(cy, sh_t) and sh_b <= max_y
            ):
                bb = (min(cx, sh_l), min(cy, sh_t), sh_r, sh_b)
                if not any(overlap(bb, o, 2) for o in obs):
                    chosen = (cx, cy)
                    chosen_metrics = (w, h, ox, oy)
                    break
        if chosen is not None:
            break

    if chosen is None and frame_rect is not None:
        # Try clean outside-frame space only when strictly clear of all 4 borders and top scroll line
        sz, w, h, ox, oy, cands = last_state
        ext_cands = []
        if fr_b + 10.0 + h <= 484.0:
            ext_cands.extend([
                ((960.0 - w) / 2.0, fr_b + 10.0),
                (fr_r - w - 12.0, fr_b + 10.0),
                (fl + 12.0, fr_b + 10.0),
            ])
        if ft >= 125.0 and ft - h - 8.0 >= 70.0:
            ext_cands.extend([
                (fr_r - w - 12.0, ft - h - 8.0),
                ((960.0 - w) / 2.0, ft - h - 8.0),
            ])
        for cx, cy in ext_cands:
            if 105.0 <= cx and cx + w <= 855.0 and 70.0 <= cy and cy + h <= 484.0:
                bb = (cx, cy, cx + w, cy + h)
                if not any(overlap(bb, o, 2) for o in obs):
                    chosen = (cx, cy)
                    chosen_metrics = (w, h, ox, oy)
                    break

    if chosen is None:
        sz, w, h, ox, oy, cands = last_state
        cx_hi = max(min_x, max_x - w)
        cy_hi = max(min_y, max_y - h)

        def penalty(pt):
            cx = max(min_x, min(cx_hi, pt[0]))
            cy = max(min_y, min(cy_hi, pt[1]))
            bb = (cx, cy, cx + w, cy + h)
            return sum(
                max(0.0, min(bb[2], o[2]) - max(bb[0], o[0])) * max(0.0, min(bb[3], o[3]) - max(bb[1], o[1]))
                for o in obs
            )

        best = min(cands, key=penalty)
        chosen = (max(min_x, min(cx_hi, best[0])), max(min_y, min(cy_hi, best[1])))
        chosen_metrics = (w, h, ox, oy)

    w, h, ox, oy = chosen_metrics
    x, y = chosen
    sh.Left, sh.Top = x - ox, y - oy
    return (x, y, x + w, y + h)


def place_structure_label(label, text, rects, blocked, *, fixed_slot=True, title_box=None):
    """Position the master's native yellow structure callout."""
    blocked = list(blocked or []) + [(0.0, 0.0, 480.0, 92.0)]
    label.TextFrame.TextRange.Text = text
    label.Name = '通读｜结构花字'
    sz = label.TextFrame2.TextRange.Font.Size
    label.TextFrame2.WordWrap = 0
    label.Width = max(label.Width, sz * (len(text) + 0.6))
    l, t, r, b = ink_box(label)
    w, h = r - l, b - t
    tight_w = max(w + 16.0, float(sz) * 1.2)
    if float(label.Width) > tight_w + 1.0:
        label.Width = tight_w
        l, t, r, b = ink_box(label)
        w, h = r - l, b - t
    ox, oy = l - label.Left, t - label.Top
    if fixed_slot:
        fx = max(552.0, 882.0 - w)
        fy = max(72.0, (title_box[1] + title_box[3] - h) / 2.0) if title_box is not None else 84.0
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
    for x, y in candidates:
        bb = (x, y, x + w, y + h)
        if x < 62 or y < 70 or x + w > 898 or y + h > 482:
            continue
        if any(overlap(bb, o, 6) for o in blocked):
            continue
        label.Left, label.Top = x - ox, y - oy
        return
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
    """Paste item11 (句子释义标签 on material P8: ID 8) anchored near highlighted text."""
    if not spec:
        return
    text = spec if isinstance(spec, str) else spec.get('text', '')
    pos = None if isinstance(spec, str) else spec.get('pos')
    dx, dy, dw, dh = default_rect
    sz = 18.5 if len(text) <= 24 else (17 if len(text) <= 40 else 15.5)
    chars_per_line = max(12, int((dw - 40.0) / (sz + 0.5)))
    lines_est = max(1, math.ceil(len(text) / chars_per_line))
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
    """Clone item08 (句式讲解板 on material P6: IDs 8, 12, 13) into an arbitrary target box."""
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


def _style_think_board(q, q_label, q_text, *, qx, qy, qw, qh, is_bottom=False):
    """Apply the unified torn-paper 想一想 board styling (explicit RGB #548235 title + clean-wrap body)."""
    q_label = normalize(str(q_label or '')).replace(':', '：')
    set_geometry(q, qx, qy, qw, qh)
    text_items = [sh for sh in walk_text_shapes(q) if words(sh).strip()]
    if len(text_items) < 2:
        set_group_text(q, f'{q_label}\r{q_text}')
        return qy, qh
    lbl_sh, body_sh = text_items[0], text_items[1]
    lbl_sz = 22 if is_bottom else 36
    lbl_sh.TextFrame.TextRange.Text = q_label
    lbl_sh.TextFrame2.WordWrap = 0
    tr_lbl = lbl_sh.TextFrame2.TextRange
    tr_lbl.Font.NameFarEast = tr_lbl.Font.Name = THINK_TITLE_FONT
    tr_lbl.Font.Size = lbl_sz
    tr_lbl.Font.Fill.ForeColor.RGB = THINK_TITLE_GREEN
    lbl_y_off = 14.0 if is_bottom else 26.0
    set_geometry(lbl_sh, qx + 48.0, qy + lbl_y_off, 260.0, lbl_sz + 14.0)

    body_x = qx + 55.9
    body_w = qw - 103.9
    body_top_off = 50.0 if is_bottom else 81.8
    body_bot_pad = 12.0 if is_bottom else 22.0
    body_h = max(48.0, qh - body_top_off - body_bot_pad)
    set_geometry(body_sh, body_x, qy + body_top_off, body_w, body_h)
    sz_cands = (22, 20, 18) if is_bottom else (28, 26, 24, 22, 20)

    def _apply_q(qsz_v, ind_v):
        set_text_box(
            body_sh, q_text, font=BODY, size=qsz_v, line=round(qsz_v * 1.42, 1),
            align=1, indent=ind_v, color=DARK, anchor=3,
        )
        body_sh.TextFrame2.MarginLeft = body_sh.TextFrame2.MarginRight = 0
        body_sh.TextFrame2.MarginTop = body_sh.TextFrame2.MarginBottom = 0

    def _is_clean_wrap():
        try:
            lns = native_lines(body_sh)
        except Exception:
            return True
        if len(lns) <= 1:
            return True
        last_txt = lns[-1].Text.strip()
        last_cjk = sum(1 for ch in last_txt if '\u4e00' <= ch <= '\u9fff')
        return len(last_txt) > 3 and last_cjk > 2

    if q_text:
        chosen = None
        fallback_fit = None
        for qsz in sz_cands:
            for ind_val in (round(qsz * 2, 1), 0.0):
                _apply_q(qsz, ind_val)
                fits_h = ink_height(body_sh) <= body_h + 2.0
                if fits_h and fallback_fit is None:
                    fallback_fit = (qsz, 0.0)
                if fits_h and _is_clean_wrap():
                    chosen = (qsz, ind_val)
                    break
            if chosen is not None:
                break
        if chosen is None:
            final_sz, final_ind = fallback_fit if fallback_fit is not None else (sz_cands[-1], 0.0)
            _apply_q(final_sz, final_ind)
    else:
        _apply_q(sz_cands[0], 0.0)

    if not is_bottom and q_text:
        need_h = ink_height(body_sh)
        if need_h > body_h + 2.0:
            new_qh = min(280.0, qh + (need_h - body_h) + 8.0)
            new_qy = max(126.0, 270.0 - new_qh / 2.0)
            set_geometry(q, qx, new_qy, qw, new_qh)
            set_geometry(lbl_sh, qx + 48.0, new_qy + lbl_y_off, 260.0, lbl_sz + 14.0)
            set_geometry(body_sh, body_x, new_qy + body_top_off, body_w, max(48.0, new_qh - body_top_off - body_bot_pad))
            return new_qy, new_qh
    return qy, qh


def _style_question_bar(q, text, *, size=None):
    """Enforce item03's native typography (江城圆体 500W, bold, #B4987A, 2pt spacing, 9pt white glow)."""
    try:
        q.AutoShapeType = 5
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
        f.Fill.ForeColor.RGB = 0x7A98B4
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
    """Set rounded-rect/autoshape adjustment via SetItem."""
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
        sh.Shadow.Type = 21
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


def _resolve_visible_slot_indices(b, all_slots, key_fn=lambda x: str(x).strip()):
    """Resolve visible slot indices for progressive boards (`visible_count` or `slots` + `items`)."""
    if b.get('visible_count') is not None:
        return set(range(max(0, min(len(all_slots), int(b['visible_count'])))))
    if b.get('slots') and b.get('items') is not None:
        want = [key_fn(x) for x in b['items'] if key_fn(x)]
        vis_indices, used = set(), set()
        slot_keys = [key_fn(s) for s in all_slots]
        for w_k in want:
            for s_i, s_k in enumerate(slot_keys):
                if s_i not in used and s_k == w_k:
                    vis_indices.add(s_i)
                    used.add(s_i)
                    break
        return vis_indices
    return set(range(len(all_slots)))


def _board_y(is_bottom, bottom_y, default_y, nh):
    if is_bottom and bottom_y is not None:
        return min(496.0 - nh, max(310.0, float(bottom_y)))
    return default_y


def _place_badges_board(slide, b, glock):
    all_slots = [str(x).strip() for x in (glock.get('slots') or b.get('slots') or b.get('items') or []) if str(x).strip()]
    if not all_slots:
        return
    vis_indices = _resolve_visible_slot_indices(b, all_slots)
    has_top_title = any(sh.Name in ('全文｜篇名', '品读｜篇名') for sh in slide.Shapes)
    has_title = bool(glock.get('has_title', bool(b.get('title'))))
    has_footer = bool(glock.get('has_footer', bool(b.get('footer'))))
    n = len(all_slots)
    diam = 162.0 if n <= 3 else (138.0 if n == 4 else 118.0)
    gap = 42.0 if n <= 3 else (28.0 if n == 4 else 18.0)
    total_w = n * diam + (n - 1) * gap
    start_x = (960.0 - total_w) / 2.0
    cy_mid = 274.0 if has_top_title else 266.0
    if not has_footer:
        cy_mid += 18.0
    if has_title and not has_footer:
        cy_mid += 18.0
    elif has_footer and not has_title:
        cy_mid -= 18.0
    top_y = cy_mid - diam / 2.0
    if has_top_title:
        meta_bot = 0.0
        for meta_nm in ('全文｜篇名', '品读｜篇名', '全文｜作者'):
            try:
                m_sh = slide.Shapes.Item(meta_nm)
                meta_bot = max(meta_bot, ink_box(m_sh)[3], float(m_sh.Top + m_sh.Height))
            except Exception:
                pass
        if meta_bot > 0.0:
            min_top = meta_bot + (74.0 if has_title else 20.0)
            max_top = 478.0 - (62.0 if has_footer else 0.0) - diam
            top_y = max(top_y, min_top)
            if top_y > max_top:
                top_y = max(min_top, max_top)
    if b.get('title'):
        t_sh = slide.Shapes.AddTextbox(1, 120.0, top_y - 54.0, 720.0, 40.0)
        t_sh.Name = '板子｜徽章标题'
        set_text_box(t_sh, str(b['title']).strip(), font=DEFINITION_FACE, size=24, line=30,
                     align=2, indent=0, color=DARK, anchor=3, bold=-1)
    palette = [
        (0xE6F4FE, 0x5CADF2),
        (0xEAF8EC, 0x6DBB72),
        (0xFCF3EA, 0xD69B5C),
        (0xEBEEFD, 0x7C84E6),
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


def _place_numbered_list_board(slide, b, glock, is_bottom, bottom_y):
    all_raw = list(glock.get('slots') or b.get('slots') or b.get('items') or [])
    if not all_raw:
        return
    vis_indices = _resolve_visible_slot_indices(b, all_raw, key_fn=_slot_key)
    parsed = [_parse_numbered_item(item, i + 1) for i, item in enumerate(all_raw)]
    has_top_title = any(sh.Name in ('全文｜篇名', '品读｜篇名') for sh in slide.Shapes)
    has_title = bool(glock.get('has_title', bool(b.get('title'))))
    has_footer = bool(glock.get('has_footer', bool(b.get('footer'))))

    C_WHITE = 0xFFFFFF
    C_BLUE_OUTER = 0xE3D6CA
    C_BLUE_DASH = 0xC0A086
    C_CORAL = 0x677BE0
    C_OLIVE = 0x376971

    n = len(parsed)
    max_chars = max((len(ld + bd) for _, ld, bd in parsed), default=8)
    base_item_sz = 22.5 if (n <= 3 and max_chars <= 20) else (20.5 if (n <= 4 and max_chars <= 24) else 18.5)

    if is_bottom:
        top_lim, bot_lim = 310.0, 496.0
        max_oh = 164.0
    elif has_top_title:
        meta_bot = 0.0
        for meta_nm in ('全文｜篇名', '品读｜篇名', '全文｜作者'):
            try:
                meta_bot = max(meta_bot, ink_box(slide.Shapes.Item(meta_nm))[3])
            except Exception:
                pass
        top_lim = max(100.0, meta_bot + 16.0) if meta_bot > 0.0 else 100.0
        bot_lim = 478.0
        max_oh = max(140.0, bot_lim - top_lim)
    else:
        top_lim, bot_lim = 96.0, 476.0
        max_oh = min(352.0, bot_lim - top_lim)

    sz_cands = [base_item_sz]
    for step_sz in (20.5, 19.0, 18.0, 17.0, 16.0, 15.0):
        if step_sz < sz_cands[-1] - 0.1:
            sz_cands.append(step_sz)

    chosen_layout = None
    for cand_sz in sz_cands:
        dot_d = 34.0 if (n <= 4 and cand_sz >= 19.5) else (30.0 if cand_sz >= 17.5 else 26.0)
        est_content_w = dot_d + 18.0 + max_chars * (cand_sz * 1.02)
        ow = max(540.0, min(696.0, est_content_w + 136.0))
        ox = 476.0 - ow / 2.0
        inner_avail = ow - 88.0
        pad_l = min(114.0, max(44.0, (ow - est_content_w) * 0.44)) if est_content_w < inner_avail else 44.0
        dot_x = ox + pad_l
        text_x = dot_x + dot_d + 18.0
        text_w = (ox + ow) - text_x - 36.0

        line_mult = 1.40 if cand_sz >= 19.0 else 1.32
        max_lines = max(
            1,
            max(math.ceil(len(ld + bd) * (cand_sz * 1.02) / max(120.0, text_w)) for _, ld, bd in parsed),
        )
        row_h_est = max(dot_d + 6.0, max_lines * cand_sz * line_mult + 6.0)
        if max_lines == 1:
            row_pitch = 62.0 if n <= 3 else (54.0 if n == 4 else 46.0)
        else:
            row_pitch = max(62.0 if cand_sz >= 19.0 else 50.0, row_h_est + 12.0)

        title_h = 42.0 if has_title else 0.0
        footer_h = 40.0 if has_footer else 0.0
        pad_v = 24.0 if is_bottom else 30.0
        raw_oh = pad_v * 2.0 + title_h + footer_h + (n - 1) * row_pitch + row_h_est
        fits = raw_oh <= max_oh
        if not fits:
            pad_v = 16.0 if not is_bottom else 14.0
            title_h = 34.0 if has_title else 0.0
            footer_h = 34.0 if has_footer else 0.0
            avail_rows_h = max_oh - pad_v * 2.0 - title_h - footer_h
            if n <= 1:
                fits = row_h_est <= avail_rows_h
                raw_oh = pad_v * 2.0 + title_h + footer_h + row_h_est
            else:
                max_pitch = (avail_rows_h - row_h_est) / (n - 1)
                if max_pitch >= row_h_est + 4.0:
                    row_pitch = min(row_pitch, max_pitch)
                    raw_oh = pad_v * 2.0 + title_h + footer_h + (n - 1) * row_pitch + row_h_est
                    fits = raw_oh <= max_oh + 0.5
        chosen_layout = (
            cand_sz, dot_d, ow, ox, dot_x, text_x, text_w,
            row_h_est, row_pitch, title_h, footer_h, pad_v, raw_oh, line_mult,
        )
        if fits:
            break

    (
        item_sz, dot_d, ow, ox, dot_x, text_x, text_w,
        row_h_est, row_pitch, title_h, footer_h, pad_v, raw_oh, line_mult,
    ) = chosen_layout

    if raw_oh > max_oh:
        pad_v = min(pad_v, 14.0)
        title_h = min(title_h, 32.0) if has_title else 0.0
        footer_h = min(footer_h, 30.0) if has_footer else 0.0
        avail_rows_h = max(40.0, max_oh - pad_v * 2.0 - title_h - footer_h)
        if n > 1:
            row_pitch = max(row_h_est, (avail_rows_h - row_h_est) / (n - 1))
        raw_oh = max_oh

    is_progressive = bool(glock.get('slots') or b.get('slots'))
    min_oh = 120.0 if is_bottom else (128.0 if (n <= 2 and not is_progressive) else 156.0)
    oh = min(max_oh, max(min(min_oh, max_oh), raw_oh))
    if is_bottom:
        oy = _board_y(is_bottom, bottom_y, 340.0, oh)
    elif has_top_title:
        oy = max(top_lim, min(bot_lim - oh, (top_lim + bot_lim - oh) / 2.0))
    else:
        oy = max(top_lim, min(bot_lim - oh, 282.0 - oh / 2.0))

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
        t_box_h = max(28.0, min(34.0, title_h))
        t_sh = slide.Shapes.AddTextbox(1, ox + 28.0, oy + max(10.0, pad_v - 4.0), ow - 56.0, t_box_h)
        t_sh.Name = '板子｜序号标题'
        t_sz = 21 if title_h >= 38.0 else 19
        set_text_box(t_sh, str(b['title']).strip(), font='江城圆体 600W', size=t_sz, line=round(t_sz * 1.3, 1),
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
        tr_t = tb.TextFrame.TextRange
        tr_t.Text = norm_lead + norm_body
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
        ft_box_h = max(26.0, min(34.0, footer_h))
        ft_y = oy + oh - max(10.0, pad_v - 4.0) - ft_box_h
        ft_sh = slide.Shapes.AddTextbox(1, ox + 28.0, ft_y, ow - 56.0, ft_box_h)
        ft_sh.Name = '板子｜序号底评'
        fsz = (20 if len(ft_txt) <= 18 else 18) if footer_h >= 36.0 else (18 if len(ft_txt) <= 18 else 16.5)
        set_text_box(ft_sh, ft_txt, font='江城圆体 600W', size=fsz, line=round(fsz * 1.28, 1),
                     align=2, indent=0, color=RED, anchor=3, bold=-1)


def _place_character_board(slide, material, b, glock, is_bottom, bottom_y):
    card = clone_preinjected(slide, 'M', 3, 7, fallback_deck=material, fallback_paste=paste)
    parts = list(card.Ungroup()) if card.Type == 6 else [card]
    border = next((p for p in parts if not (p.HasTextFrame and words(p).strip())), parts[0])
    pill = next((p for p in parts if p.HasTextFrame and words(p).strip()), None)
    capsule_slots = [str(x).strip() for x in (glock.get('slots') or b.get('slots') or b.get('items') or []) if str(x).strip()]
    use_capsule_grid = bool(not is_bottom and '_stack_rect' not in b and capsule_slots)
    if not use_capsule_grid:
        if '_stack_rect' in b:
            cx, cy, nw, nh = b['_stack_rect']
        elif is_bottom:
            cx, nw, nh = 200.0, 560.0, 74.0
            cy = _board_y(is_bottom, bottom_y, 366.0, nh)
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
        return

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
    inner_bd = slide.Shapes.AddShape(5, cx + 14.0, cy + 18.0, nw - 28.0, nh - 32.0)
    inner_bd.Name = '板子｜人物内虚线框'
    inner_bd.Fill.Visible = 0
    inner_bd.Line.Visible = -1
    inner_bd.Line.ForeColor.RGB = 0xE3D6CA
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
            pill.ZOrder(0)
        except Exception:
            pass
    vis_indices = _resolve_visible_slot_indices(b, capsule_slots)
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
            cap_sh.Fill.ForeColor.RGB = 0xE6F4FE if r_i % 2 == 0 else 0xEAF8EC
            cap_sh.Line.Visible = -1
            cap_sh.Line.ForeColor.RGB = 0x5CADF2 if r_i % 2 == 0 else 0x6DBB72
            cap_sh.Line.Weight = 1.2
            set_text_box(cap_sh, c_txt, font=DEFINITION_FACE, size=cap_sz, line=round(cap_sz * 1.25, 1), align=2, color=DARK, anchor=3)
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


def _place_blue_dashed_board(slide, material, b, glock, is_bottom, bottom_y):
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
        cy = _board_y(is_bottom, bottom_y, 356.0, nh)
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


def _place_moral_board(slide, material, b, is_bottom, bottom_y):
    bg = clone_preinjected(slide, 'M', 4, 17, fallback_deck=material, fallback_paste=paste)
    bg.Name = '板子｜道理底板'
    tb = clone_preinjected(slide, 'M', 4, 4, fallback_deck=material, fallback_paste=paste)
    tb.Name = '板子｜道理正文'
    if is_bottom:
        bx, bw, bh = 120.0, 720.0, 116.0
        by = _board_y(is_bottom, bottom_y, 358.0, bh)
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


def _place_idiom_board(slide, material, b, glock, is_bottom, bottom_y):
    card = clone_preinjected(slide, 'M', 5, 11, fallback_deck=material, fallback_paste=paste)
    tb = clone_preinjected(slide, 'M', 5, 19, fallback_deck=material, fallback_paste=paste)
    card.Name, tb.Name = '板子｜成语底板', '板子｜成语正文'
    if is_bottom:
        bx, bw, bh = 116.0, 728.0, 122.0
        by = _board_y(is_bottom, bottom_y, 354.0, bh)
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


def _place_allusion_board(slide, material, b, is_bottom, bottom_y):
    bg = clone_preinjected(slide, 'M', 7, 4, fallback_deck=material, fallback_paste=paste)
    grp = clone_preinjected(slide, 'M', 7, 5, fallback_deck=material, fallback_paste=paste)
    bg.Name = '板子｜典故底板'
    if is_bottom:
        bx, bw, bh = 120.0, 720.0, 152.0
        by = _board_y(is_bottom, bottom_y, 336.0, bh)
    else:
        bx, by, bw, bh = 129.0, 156.0, 702.0, 236.0
    set_geometry(bg, bx, by, bw, bh)
    parts = list(grp.Ungroup()) if grp.Type == 6 else [grp]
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


def _place_pin_moral_board(slide, material, b, glock, is_bottom, bottom_y):
    raw_grp = clone_preinjected(slide, 'M', 8, 17, fallback_deck=material, fallback_paste=paste)
    outer_parts = list(raw_grp.Ungroup()) if raw_grp.Type == 6 else [raw_grp]
    paper_grp = next((p for p in outer_parts if p.Type == 6), outer_parts[0])
    txt_sh = next((p for p in outer_parts if p.HasTextFrame), None)
    px = 156.0
    if is_bottom or b.get('pos') == 'bottom':
        pw, ph = 648.0, 154.0
        py = _board_y(is_bottom, bottom_y, 342.0, ph)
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
                p1.Font.Fill.ForeColor.RGB = RED
            if ink_height(txt_sh) <= inner_h:
                break
    if not pin_is_bottom and ink_height(txt_sh) < inner_h * 0.55:
        txt_sh.TextFrame2.VerticalAnchor = 3


def _place_focus_note_board(slide, material, b, glock, is_bottom, bottom_y):
    raw_grp = clone_preinjected(slide, 'M', 5, 10, fallback_deck=material, fallback_paste=paste)
    outer = list(raw_grp.Ungroup()) if raw_grp.Type == 6 else [raw_grp]
    bg_grp = next((p for p in outer if p.Type == 6), outer[0])
    txt_sh = next((p for p in outer if p.HasTextFrame), None)
    bg_parts = list(bg_grp.Ungroup()) if bg_grp.Type == 6 else [bg_grp]
    card_grp = next((p for p in bg_parts if p.Type == 6), bg_parts[0])
    icon_pic = next((p for p in bg_parts if p.Type != 6), None)
    if is_bottom:
        bx, bw, bh = 136.0, 688.0, 86.0
        by = _board_y(is_bottom, bottom_y, 366.0, bh)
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
    sym_x, sym_w = bx + 64.0, bw - 112.0
    ml_x, ml_w = bx + 76.0, bw - 96.0
    if glock.get('font_size') is not None:
        fsz = float(glock['font_size'])
        use_align = int(glock.get('align', 1))
        set_geometry(txt_sh, sym_x if use_align == 2 else ml_x, by + 18.0, sym_w if use_align == 2 else ml_w, bh - 24.0)
        set_text_box(txt_sh, body_txt, font=DEFINITION_FACE, size=fsz, line=round(fsz * 1.40, 1),
                     align=use_align, indent=0, color=DARK, anchor=3)
        return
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


def place_board(slide, material, b, layout='bottom', bottom_y=None, group_lock=None):
    """Unified dispatcher for all template boards, sequence cards, and native badge/list components."""
    if not b:
        return
    if isinstance(b, list):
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

    if btype == 'badges':
        _place_badges_board(slide, b, glock)
    elif btype == 'numbered_list':
        _place_numbered_list_board(slide, b, glock, is_bottom, bottom_y)
    elif btype == 'character':
        _place_character_board(slide, material, b, glock, is_bottom, bottom_y)
    elif btype in ('definitions', 'blue_dashed'):
        _place_blue_dashed_board(slide, material, b, glock, is_bottom, bottom_y)
    elif btype == 'question_bar':
        q = clone_preinjected(slide, 'M', 4, 15, fallback_deck=material, fallback_paste=paste)
        q.Name = '板子｜提问横条'
        cy = _board_y(is_bottom, bottom_y, 378.0, 62.0) if is_bottom else 228.0
        set_geometry(q, 130.0, cy, 700.0, 62.0)
        _style_question_bar(q, b.get('question') or b.get('text', ''))
    elif btype == 'reading_task':
        q = clone_preinjected(slide, 'M', 4, 14, fallback_deck=material, fallback_paste=paste)
        q.Name = '板子｜朗读任务板'
        default_lbl = '读一读：' if raw_kind in ('item04', 'reading_task') else '想一想：'
        q_label = b.get('prompt_title') or b.get('title') or default_lbl
        q_text = normalize(b.get('question') or b.get('text', ''))
        qy, qh = (_board_y(is_bottom, bottom_y, 348.0, 130.0), 130.0) if is_bottom else (172.2, 195.8)
        _style_think_board(q, q_label, q_text, qx=130.0, qy=qy, qw=700.0, qh=qh, is_bottom=is_bottom)
    elif btype == 'moral':
        _place_moral_board(slide, material, b, is_bottom, bottom_y)
    elif btype == 'title_note':
        place_title_note(slide, material, b, default_pos=(310.0, _board_y(is_bottom, bottom_y, 382.0, 54.0)) if is_bottom else (310.0, 226.0))
    elif btype == 'idiom':
        _place_idiom_board(slide, material, b, glock, is_bottom, bottom_y)
    elif btype == 'syntax':
        target = (220.0, _board_y(is_bottom, bottom_y, 338.0, 152.0), 520.0, 152.0) if is_bottom else (230.0, 146.0, 500.0, 270.0)
        place_syntax_card(slide, material, b, box=target)
    elif btype == 'allusion':
        _place_allusion_board(slide, material, b, is_bottom, bottom_y)
    elif btype == 'pin_moral':
        _place_pin_moral_board(slide, material, b, glock, is_bottom, bottom_y)
    elif btype == 'focus_note':
        _place_focus_note_board(slide, material, b, glock, is_bottom, bottom_y)
    elif btype == 'reading_frame':
        rect = b.get('box') or (120.0, 140.0, 720.0, 220.0)
        fr = clone_preinjected(slide, 'M', 6, 16, fallback_deck=material, fallback_paste=paste)
        fr.Name = '板子｜通读虚线框'
        set_geometry(fr, *[float(v) for v in rect])
    elif btype == 'sentence_gloss':
        rect = (210.0, _board_y(is_bottom, bottom_y, 382.0, 46.0), 540.0, 46.0) if is_bottom else (210.0, 224.0, 540.0, 52.0)
        place_translation_tag(slide, material, b, default_rect=rect, name='板子｜句子释义')
    elif btype == 'sequence_card':
        cards = b.get('cards') or [b]
        place_sequence_cards(slide, material, cards, default_y=_board_y(is_bottom, bottom_y, 338.0, 146.0) if is_bottom else 160.0)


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

    C_GREEN_LIGHT = 0xE3F4ED
    C_GREEN_TINT = 0xF0FAF6
    C_GREEN_LINE = 0xBCD3C8
    C_GREEN_FRAME = 0xA7C7B9
    C_OLIVE = 0x376971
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
    hl_set = set(hl_rows)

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


def align_citation_to_board(cite_sh, board_left, board_width, *, right_pad=42.0, body_sh=None, lock_to_frame=True, visual_ink_right_fn=None):
    """Anchor '——选自《……》' strictly to the locked container frame right inner padding."""
    ink_right_fn = visual_ink_right_fn or _visual_ink_right
    mark = cite_sh.TextFrame2.TextRange
    cite_ink_r = ink_right_fn(cite_sh)
    board_limit = board_left + board_width - right_pad
    target_right = board_limit
    if not lock_to_frame and body_sh is not None:
        try:
            body_ink_r = ink_right_fn(body_sh)
            if body_ink_r > board_left + board_width * 0.50:
                target_right = min(board_limit, body_ink_r)
        except Exception:
            pass
    shift = target_right - cite_ink_r
    if mark.BoundLeft + shift < board_left + 16.0:
        shift = (board_left + 16.0) - mark.BoundLeft
    cite_sh.Left += shift


def place_frame_citation(cite_sh, frame_l, frame_t, frame_w, frame_h, *, right_pad=42.0, body_sh=None, border_inset=16.0, bottom_pad_override=None, visual_ink_right_fn=None):
    """Anchor citation to fixed container inner right/bottom padding so flipping passages never jumps."""
    align_citation_to_board(
        cite_sh, frame_l, frame_w, right_pad=right_pad,
        body_sh=None, lock_to_frame=True, visual_ink_right_fn=visual_ink_right_fn,
    )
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


def align_citation(cite_sh, body_sh, box_left, box_width, *, visual_ink_right_fn=None):
    """Legacy wrapper: anchor citation to the board's right edge rather than floating with body text."""
    align_citation_to_board(cite_sh, box_left, box_width, right_pad=0.0, visual_ink_right_fn=visual_ink_right_fn)
