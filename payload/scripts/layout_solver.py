"""Pure-Python zero-COM geometric contracts, policy-backed presets, and continuity precomputation."""
from __future__ import annotations

from dataclasses import dataclass
import json
import math

from lesson_policy import POLICY
from study_group import normalize, normalize_pinyin_parens

DEFAULT_BRUSH_HEIGHT_RATIO = float(POLICY['highlight_policy']['default_brush_height_ratio'])

STYLE_PRESETS = {
    name: {fam: dict(cfg) for fam, cfg in families.items()}
    for name, families in POLICY['layout_policy']['style_presets'].items()
}

LAYOUT_OVERRIDE_FAMILIES = tuple(POLICY['layout_policy']['override_families'])
LAYOUT_OVERRIDE_BOUNDS = {
    key: (float(bounds[0]), float(bounds[1]))
    for key, bounds in POLICY['layout_policy']['override_bounds'].items()
}

CAPSULE_SAFE_BOTTOM_Y = float(POLICY['continuity_policy']['capsule_safe_bottom_y'])
CAPSULE_BELOW_SPACE_AFTER = float(POLICY['continuity_policy']['capsule_below_space_after_pt'])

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


@dataclass(frozen=True)
class Rect:
    """Immutable rectangle in slide points (left, top, width, height)."""

    left: float
    top: float
    width: float
    height: float

    @property
    def right(self) -> float:
        return float(self.left) + float(self.width)

    @property
    def bottom(self) -> float:
        return float(self.top) + float(self.height)

    def to_tuple(self) -> tuple[float, float, float, float]:
        return (float(self.left), float(self.top), float(self.width), float(self.height))

    def to_ltrb(self) -> tuple[float, float, float, float]:
        return (float(self.left), float(self.top), self.right, self.bottom)


@dataclass(frozen=True)
class FramedPassageContract:
    """Explicit geometric contract separating locked outer chrome from per-passage centered body."""

    frame_rect: Rect
    safe_rect: Rect
    cite_rect: Rect | None
    body_rect: Rect
    board_rect: Rect | None = None
    title_rect: Rect | None = None


@dataclass(frozen=True)
class RightDefBoardContract:
    """Explicit safe-area contract for right-column definitions and inline/below capsules."""

    board_rect: Rect
    safe_rect: Rect


def default_right_def_board_contract() -> RightDefBoardContract:
    """Return the canonical right definition board geometry and capsule safe bounds."""
    return RightDefBoardContract(
        board_rect=Rect(520.0, 120.0, 340.0, 300.0),
        safe_rect=Rect(538.0, 212.0, 843.0 - 538.0, CAPSULE_SAFE_BOTTOM_Y - 212.0),
    )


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


def _detect_bottom_board(spec):
    """Detect whether this slide displays a bottom board. Returns (has_bottom, btype, board_h)."""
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
    """Optically center a green-framed passage inside scroll [66, 504] (height 438pt)."""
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


def _center_body_in_frame(inner_top, avail_bot, actual_h, *, y_off=0.0, min_pad=4.0):
    """Vertically center a text block of height `actual_h` within [inner_top, avail_bot]."""
    band_h = max(0.0, float(avail_bot) - float(inner_top))
    slack = band_h - float(actual_h)
    if slack <= 0.0:
        return max(float(inner_top), float(avail_bot) - float(actual_h))
    centered = float(inner_top) + slack * 0.5 + float(y_off)
    lo = float(inner_top) + min(float(min_pad), slack * 0.5)
    hi = float(avail_bot) - float(actual_h)
    return max(lo, min(hi, centered))


def compute_fulltext_box(n_chars: int, body_width_delta: float = 0.0) -> tuple[float, float]:
    """Compute horizontal box (left, width) for fulltext scroll within wood-roller safe margins."""
    if n_chars <= 75:
        bx, bw = 146.0, 668.0
    elif n_chars <= 160:
        bx, bw = 122.0, 716.0
    else:
        bx, bw = 92.0, 776.0
    if body_width_delta:
        bw = max(480.0, min(812.0, bw + float(body_width_delta)))
        bx = (960.0 - bw) / 2.0
    return bx, bw


def solve_fulltext_contract(
    *,
    body_left: float,
    body_width: float,
    actual_h: float,
    chosen_size: float,
    has_author: bool,
    has_citation: bool,
    body_y_offset: float = 0.0,
) -> FramedPassageContract:
    """Solve explicit fulltext title/body/citation layout inside safe scroll margins."""
    wood_margin = float(POLICY['continuity_policy']['min_scroll_wood_roller_margin_pt'])
    frame_top, frame_bot = 76.0, 482.0
    frame_h = frame_bot - frame_top
    title_sz = max(21, min(30, round(chosen_size + 3)))
    author_sz = max(15.5, min(20, round(chosen_size * 0.78)))
    title_h = title_sz + 8.0
    author_h = (author_sz + 6.0) if has_author else 0.0
    gap_ta = 8.0 if has_author else 0.0
    gap_ab = 20.0 if chosen_size >= 22 else 16.0
    cite_h = 28.0 if has_citation else 0.0
    gap_bc = (20.0 if chosen_size >= 22 else 16.0) if has_citation else 0.0
    non_body_h = title_h + gap_ta + author_h + gap_ab + gap_bc + cite_h
    group_h = non_body_h + float(actual_h)
    slack = max(0.0, frame_h - group_h)
    group_top = max(86.0, min(frame_bot - group_h, frame_top + slack * 0.46 + float(body_y_offset or 0.0)))
    title_rect = Rect(180.0, group_top, 600.0, title_h)
    body_top = group_top + title_h + gap_ta + author_h + gap_ab
    safe_left = max(84.0, wood_margin)
    safe_w = 960.0 - 2.0 * safe_left
    clamped_left = max(safe_left, min(960.0 - safe_left - float(body_width), float(body_left)))
    body_rect = Rect(clamped_left, body_top, float(body_width), max(48.0, float(actual_h) + 16.0))
    cite_rect = None
    if has_citation:
        cite_sz = min(20.0, max(13.5, round(float(chosen_size) - 1.5, 1)))
        cite_y = min(456.0, max(body_top + float(actual_h) + gap_bc, 428.0))
        cite_rect = Rect(117.0, cite_y, 730.0, max(24.0, cite_sz + 8.0))
    return FramedPassageContract(
        frame_rect=Rect(0.0, 0.0, 960.0, 540.0),
        safe_rect=Rect(safe_left, frame_top, safe_w, frame_h),
        cite_rect=cite_rect,
        body_rect=body_rect,
        title_rect=title_rect,
    )


def solve_study_split_contract(
    *,
    body_left: float,
    body_width: float,
    actual_h: float,
    locked_frame_h: float | None = None,
    locked_cite_y: float | None = None,
    cite_bottom_pad: float | None = None,
    body_y_offset: float = 0.0,
) -> FramedPassageContract:
    """Solve explicit study_split geometry: locked frame & citation baseline, centered current body."""
    frame_l, frame_t, frame_w, base_frame_h = 116.5, 87.8, 391.8, 364.4
    if locked_frame_h is not None:
        frame_h = float(locked_frame_h)
    else:
        frame_h = min(414.0, max(base_frame_h, float(actual_h) + 136.0))
    if locked_cite_y is not None:
        cite_y = float(locked_cite_y)
    else:
        cite_y = frame_t + frame_h - (float(cite_bottom_pad) + 42.0 if cite_bottom_pad is not None else 76.0)
    inner_top = frame_t + 36.0
    avail_bot = cite_y - 14.0
    orig_top = _center_body_in_frame(inner_top, avail_bot, actual_h, y_off=body_y_offset, min_pad=6.0)
    return FramedPassageContract(
        frame_rect=Rect(frame_l, frame_t, frame_w, frame_h),
        safe_rect=Rect(frame_l + 32.0, inner_top, frame_w - 64.0, max(0.0, avail_bot - inner_top)),
        cite_rect=Rect(frame_l + 24.0, cite_y, frame_w - 60.0, 28.0),
        body_rect=Rect(float(body_left), orig_top, float(body_width), float(actual_h) + 8.0),
    )


def solve_study_wide_contract(
    *,
    body_left: float,
    body_width: float,
    actual_h: float,
    has_bottom_board: bool,
    bottom_board_h: float = 0.0,
    show_citation: bool = True,
    locked_bh: float | None = None,
    locked_bt: float | None = None,
    locked_board_y: float | None = None,
    locked_cite_y: float | None = None,
    cite_bottom_pad: float | None = None,
    body_y_offset: float = 0.0,
) -> FramedPassageContract:
    """Solve explicit study_wide geometry with locked sub-family chrome and centered body."""
    frame_l, frame_w = 104.7, 754.4
    max_frame_h = 268.0 if has_bottom_board else 356.0
    if locked_bh is not None and locked_bt is not None and locked_cite_y is not None:
        bh, bt, board_y, cy = float(locked_bh), float(locked_bt), locked_board_y, float(locked_cite_y)
    else:
        cite_gap, cite_h = (16.0, 24.0) if show_citation else (0.0, 0.0)
        block_h = float(actual_h) + cite_gap + cite_h
        raw_bh = max(210.0, min(max_frame_h, block_h + 76.0)) if has_bottom_board else max(260.0, min(max_frame_h, block_h + 118.0))
        bh, bt, board_y = _center_framed_scroll(raw_bh, max_frame_h, bottom_board_h)
        cy = (bt + bh - (float(cite_bottom_pad) + 42.0 if cite_bottom_pad is not None else 74.0)) if show_citation else (bt + bh - 22.0)
    inner_top = bt + 32.0
    avail_bot = (cy - 14.0) if show_citation else (bt + bh - 22.0)
    orig_top = _center_body_in_frame(inner_top, avail_bot, actual_h, y_off=body_y_offset, min_pad=6.0)
    board_rect = Rect(frame_l, float(board_y), frame_w, float(bottom_board_h)) if (has_bottom_board and board_y is not None) else None
    cite_rect = Rect(frame_l + 44.0, cy, frame_w - 94.0, 28.0) if show_citation else None
    return FramedPassageContract(
        frame_rect=Rect(frame_l, bt, frame_w, bh),
        safe_rect=Rect(frame_l + 60.0, inner_top, frame_w - 120.0, max(0.0, avail_bot - inner_top)),
        cite_rect=cite_rect,
        body_rect=Rect(float(body_left), orig_top, float(body_width), float(actual_h) + 8.0),
        board_rect=board_rect,
    )


def solve_framed_appreciation_contract(
    *,
    body_left: float,
    body_width: float,
    actual_h: float,
    is_long_body: bool,
    has_bottom_board: bool,
    bottom_board_h: float = 0.0,
    show_title: bool = False,
    show_citation: bool = True,
    locked_frame_l: float | None = None,
    locked_frame_w: float | None = None,
    locked_bh: float | None = None,
    locked_bt: float | None = None,
    locked_board_y: float | None = None,
    locked_cite_y: float | None = None,
    cite_bottom_pad: float | None = None,
    body_y_offset: float = 0.0,
) -> FramedPassageContract:
    """Solve explicit framed appreciation geometry with locked sub-family chrome and centered body."""
    frame_l = float(locked_frame_l) if locked_frame_l is not None else (96.0 if is_long_body else 104.7)
    frame_w = float(locked_frame_w) if locked_frame_w is not None else (768.0 if is_long_body else 754.4)
    max_frame_h = 268.0 if has_bottom_board else (386.0 if is_long_body else 352.0)
    title_block = 36.0 if show_title else 0.0
    if locked_bh is not None and locked_bt is not None and locked_cite_y is not None:
        bh, bt, board_y, cite_y = float(locked_bh), float(locked_bt), locked_board_y, float(locked_cite_y)
    else:
        cite_gap, cite_h = (16.0, 24.0) if show_citation else (0.0, 0.0)
        block_h = title_block + float(actual_h) + cite_gap + cite_h
        raw_bh = max(210.0, min(max_frame_h, block_h + 76.0)) if has_bottom_board else max(248.0, min(max_frame_h, block_h + 110.0))
        bh, bt, board_y = _center_framed_scroll(raw_bh, max_frame_h, bottom_board_h)
        cite_y = bt + bh - (float(cite_bottom_pad) + 42.0 if cite_bottom_pad is not None else 74.0)
    inner_top = bt + 22.0
    avail_bot = (cite_y - 14.0) if show_citation else (bt + bh - 22.0)
    block_top = _center_body_in_frame(inner_top, avail_bot, title_block + float(actual_h), y_off=body_y_offset)
    orig_top = block_top + title_block
    side_pad = 54.0 if is_long_body else 60.0
    title_rect = Rect(240.0, block_top, 480.0, 32.0) if show_title else None
    cite_rect = Rect(frame_l + 44.0, cite_y, frame_w - 94.0, 28.0) if show_citation else None
    board_rect = Rect(frame_l, float(board_y), frame_w, float(bottom_board_h)) if (has_bottom_board and board_y is not None) else None
    return FramedPassageContract(
        frame_rect=Rect(frame_l, bt, frame_w, bh),
        safe_rect=Rect(frame_l + side_pad, inner_top, frame_w - 2.0 * side_pad, max(0.0, avail_bot - inner_top)),
        cite_rect=cite_rect,
        body_rect=Rect(float(body_left), orig_top, float(body_width), float(actual_h) + 8.0),
        board_rect=board_rect,
        title_rect=title_rect,
    )


def compute_study_base_size(slides):
    """Compute a unified lesson-wide base font size for study_split / study_wide slides."""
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


def compute_study_wide_base_size(slides):
    """Compute a unified lesson-wide base font size for 754pt-wide study_wide frames."""
    wide_lens = [len(s.get('original', '')) for s in slides if s.get('type') == 'study_wide' and s.get('original')]
    if not wide_lens:
        return None
    anchor = max(wide_lens)
    if anchor <= 50:
        wide_base = 28.0
    elif anchor <= 95:
        wide_base = 26.0
    elif anchor <= 135:
        wide_base = 24.0
    elif anchor <= 175:
        wide_base = 22.0
    else:
        wide_base = 20.0
    split_base = compute_study_base_size(slides)
    if split_base is not None and split_base >= 26.0:
        wide_base = min(wide_base, split_base)
    return wide_base


def _study_wide_cands(n_orig):
    if n_orig <= 50:
        return (30, 29, 28, 26, 25, 24)
    if n_orig <= 125:
        return (26, 25, 24, 23, 22, 20)
    return (24, 22, 21, 20, 18.5, 17)


def _study_wide_line_ratio(sz):
    return 1.45 if sz >= 24 else (1.40 if sz >= 21 else 1.35)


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


def _slot_key(item):
    if isinstance(item, dict):
        return json.dumps(item, ensure_ascii=False, sort_keys=True)
    return str(item).strip()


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
    if n_cols >= 2:
        total_wt = sum(col_weights)
        est_widths = [tw * (w / total_wt) for w in col_weights]
        min_req = []
        for max_len in col_max_lines:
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


def resolve_continuity_groups(slides_spec):
    """Pure-Python pre-pass assigning deterministic continuity groups across progressive slides."""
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

        tt = spec.get('theme_tag')
        if tt and not isinstance(tt, list):
            sec_nm = str(spec.get('section') or '').strip()
            app_ft = (stype == 'appreciation') and bool(
                spec.get('no_frame') or spec.get('reuse_fulltext')
                or (ft_norm and normalize('\r'.join(spec.get('paragraphs') or [])).strip() == ft_norm and not spec.get('require_green_frame'))
            )
            default_st = 'point_tag' if app_ft else 'l1_orange'
            if isinstance(tt, str):
                t_text, t_style = tt, default_st
            else:
                t_text, t_style = tt.get('text', ''), tt.get('style') or default_st
            canon_st = 'point_tag' if t_style in ('point_tag', 'item36', 'focus_note', 'note_tag', 'item06', 'viewpoint_dashed', 'card_dashed') else t_style
            if t_text:
                tk = (sec_nm, canon_st)
                theme_tag_max_len[tk] = max(theme_tag_max_len.get(tk, 0), len(t_text))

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
