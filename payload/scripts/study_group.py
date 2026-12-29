"""Build or verify a single L1 ordinary-definition study group in PowerPoint."""
import argparse
from contextlib import contextmanager
from functools import lru_cache
import json
import re
import shutil
import tempfile
import time
from pathlib import Path
from uuid import uuid4

from course_review import check as check_placeholders
from native import by_id, next_state, page_from, put_notes, saved_copy
from ooxml_inject import clone_preinjected, find_preinjected

PINYIN_FONT = '澳声通拼音文楷Medium'
PINYIN_E_FONT = '澳声通拼音鼎楷-简'
PINYIN_E_CHARS = set('eēéěèêEĒÉĚÈÊ')
PINYIN_TONE_CHARS = set('āáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜ')
PINYIN_RE = re.compile(r'[a-zA-ZüÜ]*[āáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜ][a-zA-ZüÜ]*')
PINYIN_PAREN_RE = re.compile(
    r"[（(]\s*([a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ'’]+(?:[\s/·、,，]+[a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ'’]+)*)\s*[）)]"
)


def _is_pinyin_paren_match(text, m):
    inner = m.group(1)
    if any(ch in PINYIN_TONE_CHARS for ch in inner):
        return True
    # Allow lowercase neutral-tone pinyin immediately following a CJK character (e.g. 的(de), 夫(fu))
    return inner.islower() and m.start() > 0 and '\u4e00' <= text[m.start() - 1] <= '\u9fff'


def normalize_pinyin_parens(text):
    """Normalize parenthesized pinyin annotations like 衣(yì) to Chinese fullwidth 衣（yì）."""
    if not text:
        return text
    def _repl(m):
        if _is_pinyin_paren_match(text, m):
            return f'（{m.group(1)}）'
        return m.group(0)
    return PINYIN_PAREN_RE.sub(_repl, text)


_CJK_CHAR_RE = re.compile(r'[\u4e00-\u9fff]')
_URL_MASK_RE = re.compile(r'(?:https?|file)://\S+', re.IGNORECASE)
_PINYIN_APOSTROPHE_RE = re.compile(
    r"(?<=[a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ])'(?=[a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ])"
)
_CJK_SINGLE_DOT_RE = re.compile(r'(?<=[\u4e00-\u9fff”’」』）])\.(?!\.)')
_OPEN_QUOTE_PREV = set('：，；、（《「『— \t\u3000')
_SIMPLE_ASCII_PUNCT_MAP = {
    ';': '；',
    '?': '？',
    '!': '！',
    '(': '（',
    ')': '）',
}
_VISIBLE_SKIP_KEYS = frozenset({
    'id', 'action_ids', 'rule_ids', 'master_id', 'board_group_id', 'type', 'level',
    'style', 'style_preset', 'kind', 'prompt_kind', 'color', 'mode', 'pos', 'padding',
    'emphasis_kind', 'occurrence', 'start_occ', 'visible_count', 'board_capacity',
    'priority', 'notes', 'pedagogy_plan', 'highlight_col', 'highlight_row',
    'highlight_rows', 'pinyin',
})


def _replace_ascii_quotes_para(para, target, open_q, close_q):
    if target not in para:
        return para
    out = []
    in_q = False
    for idx, ch in enumerate(para):
        if ch != target:
            out.append(ch)
            continue
        if in_q:
            out.append(close_q)
            in_q = False
        elif idx == 0 or para[idx - 1] in _OPEN_QUOTE_PREV:
            out.append(open_q)
            in_q = True
        else:
            out.append(close_q)
    return ''.join(out)


def _is_digit_flanked(text, idx):
    return idx > 0 and idx + 1 < len(text) and text[idx - 1].isdigit() and text[idx + 1].isdigit()


def _is_letter_flanked(text, idx):
    if idx <= 0 or idx + 1 >= len(text):
        return False
    p, nxt = text[idx - 1], text[idx + 1]
    return (p.isascii() and p.isalpha() or p in PINYIN_TONE_CHARS or p in 'üÜ') and (
        nxt.isascii() and nxt.isalpha() or nxt in PINYIN_TONE_CHARS or nxt in 'üÜ'
    )


def normalize_chinese_punctuation(text):
    """Convert ASCII punctuation inside CJK-bearing text to Chinese fullwidth punctuation.

    Preserves URLs, decimals (1.5), thousand separators (1,000), times (12:30),
    ellipses (...), and letter-flanked apostrophes (xī'ān / don't).
    """
    if not isinstance(text, str) or not text or not _CJK_CHAR_RE.search(text):
        return text
    urls = []
    def _mask_url(m):
        urls.append(m.group(0))
        return f'\ue000{len(urls) - 1}\ue001'
    s = _URL_MASK_RE.sub(_mask_url, text)
    s = re.sub(r',', lambda m: ',' if _is_digit_flanked(s, m.start()) else '，', s)
    s = re.sub(r':', lambda m: ':' if _is_digit_flanked(s, m.start()) else '：', s)
    for asc, cjk in _SIMPLE_ASCII_PUNCT_MAP.items():
        s = s.replace(asc, cjk)
    s = _CJK_SINGLE_DOT_RE.sub('。', s)

    parts = re.split(r'([\r\n]+)', s)
    for i in range(0, len(parts), 2):
        seg = parts[i]
        seg = _replace_ascii_quotes_para(seg, '"', '“', '”')
        if "'" in seg:
            apos = []
            def _mask_apos(m):
                apos.append(m.group(0))
                return f'\ue002{len(apos) - 1}\ue003'
            seg = _PINYIN_APOSTROPHE_RE.sub(_mask_apos, seg)
            seg = _replace_ascii_quotes_para(seg, "'", '‘', '’')
            for ai, val in enumerate(apos):
                seg = seg.replace(f'\ue002{ai}\ue003', val)
        parts[i] = seg
    s = ''.join(parts)
    for ui, val in enumerate(urls):
        s = s.replace(f'\ue000{ui}\ue001', val)
    return s


def find_ascii_punctuation_errors(text):
    """Return deduplicated list of disallowed ASCII punctuation chars in CJK-bearing text."""
    if not isinstance(text, str) or not text or not _CJK_CHAR_RE.search(text):
        return []
    s = _URL_MASK_RE.sub('', text)
    bad = []
    seen = set()
    def _record(ch):
        if ch not in seen:
            seen.add(ch)
            bad.append(ch)
    for idx, ch in enumerate(s):
        if ch == '"' or ch in _SIMPLE_ASCII_PUNCT_MAP:
            _record(ch)
        elif ch in (',', ':'):
            if not _is_digit_flanked(s, idx):
                _record(ch)
        elif ch == "'":
            if not _is_letter_flanked(s, idx):
                _record(ch)
        elif ch == '.':
            if idx > 0 and s[idx - 1] in '”’」』）' or (idx > 0 and '\u4e00' <= s[idx - 1] <= '\u9fff'):
                if not (idx + 1 < len(s) and s[idx + 1] == '.'):
                    _record(ch)
    return bad


def normalize_slide_visible_text(obj, *, skip_keys=_VISIBLE_SKIP_KEYS):
    """Recursively normalize Chinese punctuation on visible slide/plan fields."""
    if isinstance(obj, str):
        return normalize_chinese_punctuation(obj)
    if isinstance(obj, list):
        return [normalize_slide_visible_text(item, skip_keys=skip_keys) for item in obj]
    if isinstance(obj, dict):
        return {
            k: (v if k in skip_keys else normalize_slide_visible_text(v, skip_keys=skip_keys))
            for k, v in obj.items()
        }
    return obj


def apply_pinyin_fonts(sh, *, base_font=None):
    """Apply PINYIN_FONT to pinyin spans and swap e-series vowels to PINYIN_E_FONT."""
    try:
        if sh.Type == 6:
            for i in range(1, sh.GroupItems.Count + 1):
                apply_pinyin_fonts(sh.GroupItems.Item(i), base_font=base_font)
            return
    except Exception:
        pass
    try:
        if not sh.HasTextFrame:
            return
        full_s = words(sh)
    except Exception:
        return
    if not full_s:
        return
    char_font = {}
    if base_font == PINYIN_FONT:
        for i, ch in enumerate(full_s):
            if ch in PINYIN_E_CHARS:
                char_font[i] = PINYIN_E_FONT
    else:
        for m in PINYIN_PAREN_RE.finditer(full_s):
            if not _is_pinyin_paren_match(full_s, m):
                continue
            # Use PINYIN_FONT on compact halfwidth parens; keep body font on fullwidth parens
            if full_s[m.start()] == '(' and full_s[m.end() - 1] == ')':
                char_font[m.start()] = PINYIN_FONT
                char_font[m.end() - 1] = PINYIN_FONT
            for i in range(m.start(1), m.end(1)):
                ch = full_s[i]
                if ch.isalpha() or ch in PINYIN_TONE_CHARS or ch in 'üÜ':
                    char_font[i] = PINYIN_E_FONT if ch in PINYIN_E_CHARS else PINYIN_FONT
        for m in PINYIN_RE.finditer(full_s):
            for i in range(m.start(), m.end()):
                if i not in char_font:
                    ch = full_s[i]
                    char_font[i] = PINYIN_E_FONT if ch in PINYIN_E_CHARS else PINYIN_FONT
    if not char_font:
        return
    chars_fn = characters(sh)
    indices = sorted(char_font.keys())
    span_start = indices[0]
    span_prev = indices[0]
    span_font = char_font[span_start]
    spans = []
    for idx in indices[1:]:
        f = char_font[idx]
        if idx == span_prev + 1 and f == span_font:
            span_prev = idx
        else:
            spans.append((span_start, span_prev - span_start + 1, span_font))
            span_start = span_prev = idx
            span_font = f
    spans.append((span_start, span_prev - span_start + 1, span_font))
    for st, cnt, fname in spans:
        try:
            sub = chars_fn(*char_span(full_s, st, cnt))
            sub.Font.Name = fname
            sub.Font.NameFarEast = fname
            sub.Font.NameAscii = fname
            try:
                sub.Font.NameOther = fname
            except Exception:
                pass
        except Exception:
            pass

ROOT = Path(__file__).resolve().parents[1]
MASTERS = ROOT / 'assets' / '母版'
SHARED = MASTERS / '共用替换页-一页总结示例版.pptx'
MATERIAL = ROOT / 'assets' / '小古文模板库' / '小古文模板素材.pptx'
SLOTS = {4: '研读｜背景', 5: '研读｜横幅', 6: '研读｜左板', 14: '研读｜标题', 15: '研读｜词义板',
         21: '研读｜释义', 17: '研读｜原文', 22: '研读｜出处', 2: '研读｜词义板头'}
BACKGROUND, BANNER, LEFT, TITLE, RIGHT, DEFS, TEXT, CREDIT, LABEL = SLOTS.values()
SYNTAX = ('研读｜句式底板', '研读｜句式正文', '研读｜句式标签')
SWEEP = '研读｜刷条｜'
DARK, RED, GRAY = 0x4B4646, 0x0000C0, 0x7C7C7C
BODY = '霞鹜文楷 GB'
DEFINITION_FACE = '江城圆体 500W'
EPS = 0.7
# The native left board permits punctuation hanging outside the wrap box.
ORIGINAL_INK = (149, 143, 341, 212)
DEFINITION_BOX = (548, 206, 279, 200)
DEFINITION_INK = (548, 206, 288, 200)
SEP = '，。；！？、：'


def require(ok, message):
    if not ok:
        raise ValueError(message)


def fields(obj, exact, where, optional=()):
    require(isinstance(obj, dict) and set(exact) <= obj.keys() <= set(exact) | set(optional),
            f'{where}：字段应为 {", ".join(exact)}；可选 {", ".join(optional) or "无"}')


def string(value, where, empty=False, multiline=False):
    require(isinstance(value, str) and (empty or bool(value.strip())) and
            (multiline or not any(c in value for c in '\r\n\v')),
            f'{where}：需要{"可空" if empty else "非空"}{"文本" if multiline else "单行文字"}')


def locate(text, selector, where):
    fields(selector, ('text',), where, ('occurrence',))
    key = selector['text']
    string(key, where)
    matches = [m.start() for m in re.finditer('(?=' + re.escape(key) + ')', text)]
    n = selector.get('occurrence', 1)
    require(type(n) is int and 1 <= n <= len(matches) and
            (len(matches) == 1 or 'occurrence' in selector),
            f'{where}：{key!r} 找不到或不唯一；有重字时指定第几次出现')
    return matches[n-1], len(key)


def validate(plan):
    fields(plan, ('original', 'citation', 'states'), '页组')
    for k in ('original', 'citation'):
        string(plan[k], k)
    text = plan['original']
    require(isinstance(plan['states'], list) and plan['states'], 'states 至少需要一个画面')
    previous_red = set()
    for i, state in enumerate(plan['states'], 1):
        where = f'状态 {i}'
        require(isinstance(state, dict) and state.get('kind') in ('definitions', 'syntax'),
                f'{where}：kind 必须是 definitions 或 syntax')
        kind = state['kind']
        fields(state, ('kind', 'source', 'notes', 'highlight', 'red', kind), where)
        string(state['source'], where+' 稿件触发')
        string(state['notes'], where+' 备注', empty=True, multiline=True)
        start, length = locate(text, state['highlight'], where+' 刷条')
        end = start+length
        require((start == 0 or text[start-1] in SEP) and
                (end == len(text) or text[end] in SEP or text[end-1] in SEP),
                where+'：刷条必须覆盖至少一个完整分句')
        require(isinstance(state['red'], list), where+'：red 必须是数组')
        red = {locate(text, sel, where+' 红字') for sel in state['red']}
        if kind == 'definitions':
            ds = state[kind]
            require(isinstance(ds, list), where+'：definitions 必须是数组')
            for d in ds:
                string(d, where+' 释义')
                require(re.fullmatch(r'[^：]+：.+。', d), where+'：普通释义用「词：释义。」')
        else:
            fields(state[kind], ('label', 'body'), where+' 句式')
            string(state[kind]['label'], where+' 句式标签')
            string(state[kind]['body'], where+' 句式正文', multiline=True)
        visible_heads = {d.split('：', 1)[0] for d in state.get('definitions', [])}
        for a, n in red:
            require(start <= a and a+n <= end or
                    ((a,n) in previous_red and text[a:a+n] in visible_heads),
                    where+'：新红字必须位于当前刷色范围内；保留旧红字须与仍显示的释义对应')
        previous_red = red
    for i, state in enumerate(plan['states']):
        if state['kind'] == 'definitions' and not state['definitions']:
            # Empty is only the pre-reveal view of the same focus, not an empty right column for narration.
            subsequent = plan['states'][i+1:i+2]
            require(subsequent and subsequent[0]['kind'] == 'definitions' and
                    subsequent[0]['definitions'] and subsequent[0]['highlight'] == state['highlight'],
                    f'状态 {i+1}：空右板只允许用于同焦点下一页马上揭晓的状态')
    return plan


def geometry(sh):
    return tuple(float(getattr(sh, p)) for p in ('Left', 'Top', 'Width', 'Height'))


def set_geometry(sh, x, y, w, h):
    sh.LockAspectRatio = 0
    sh.Left, sh.Top, sh.Width, sh.Height = x, y, w, h


def words(sh):
    return sh.TextFrame.TextRange.Text


def normalize(text):
    return text.replace('\r\n', '\r').replace('\n', '\r')


def set_text(sh, text, *, size=None, anchor=1, line=None, indent=0, color=DARK):
    tf = sh.TextFrame2
    tf.AutoSize, tf.WordWrap, tf.VerticalAnchor = 0, -1, anchor
    tf.MarginLeft = tf.MarginRight = tf.MarginTop = tf.MarginBottom = 0
    r = tf.TextRange
    norm_txt = normalize_pinyin_parens(normalize(text)) if sh.Name == DEFS else normalize(text)
    r.Text = norm_txt
    if not text:
        return
    # Typography is determined by the native slot, not by the lesson plan.
    base_face = DEFINITION_FACE if sh.Name == DEFS else BODY
    r.Font.Name = r.Font.NameFarEast = base_face
    r.Font.Size, r.Font.Bold, r.Font.Spacing = size, 0, 0
    r.Font.Fill.ForeColor.RGB = color
    pf = r.ParagraphFormat
    pf.Alignment, pf.LeftIndent, pf.RightIndent, pf.FirstLineIndent = 1, 0, 0, indent
    pf.LineRuleBefore = pf.LineRuleAfter = pf.LineRuleWithin = 0
    pf.SpaceBefore = pf.SpaceAfter = 0
    pf.SpaceWithin = line
    apply_pinyin_fonts(sh, base_font=base_face)


def characters(sh):
    from win32com.client.dynamic import Dispatch
    r = Dispatch(sh.TextFrame.TextRange)
    r._FlagAsMethod('Characters')
    return r.Characters


@lru_cache(maxsize=128)
def _utf16_offsets(text):
    offsets = [0]
    for c in text:
        offsets.append(offsets[-1] + (2 if ord(c) > 0xffff else 1))
    return offsets


def char_span(text, start, count):
    # Python indexes code points, Office uses 1-based UTF-16 code units.
    offsets = _utf16_offsets(text)
    return offsets[start] + 1, offsets[start + count] - offsets[start]


@contextmanager
def quiet_powerpoint():
    """Suppress modal prompts only for this job. PowerPoint may share a user session."""
    from win32com.client.dynamic import Dispatch
    app = Dispatch('PowerPoint.Application')
    previous = None
    try:
        previous = app.DisplayAlerts
        app.DisplayAlerts = 1  # ppAlertsNone
    except Exception:
        pass
    try:
        yield app
    finally:
        if previous is not None:
            try:
                app.DisplayAlerts = previous
            except Exception:
                pass


def send_behind(slide, shape, text):
    """Move one layer at a time without looping forever on a locked shape."""
    pos = shape.ZOrderPosition
    for _ in range(slide.Shapes.Count + 5):
        if pos < text.ZOrderPosition:
            return
        shape.ZOrder(3)
        current = shape.ZOrderPosition
        if current >= pos:
            break
        pos = current
    require(shape.ZOrderPosition < text.ZOrderPosition, f'{shape.Name} 无法置于正文下层，请检查图层锁定')


def glyph_lines(sh, selector):
    text = words(sh)
    start, n = locate(text, selector, '原文字形')
    char = characters(sh)
    lines = []
    for i in range(start, start+n):
        rect = char(*char_span(text, i, 1))
        x, y = rect.BoundLeft, rect.BoundTop
        box = x, y, x+rect.BoundWidth, y+rect.BoundHeight
        if lines and abs(lines[-1][1]-y) < 1:
            l,t,r,b = lines[-1]
            lines[-1] = min(l,x), min(t,y), max(r,box[2]), max(b,box[3])
        else:
            lines.append(box)
    require(all(r > l and b > t for l,t,r,b in lines), 'PowerPoint 未返回可用字形边界')
    return [(l-1, (t+b-h)/2, r-l+2, h) for l,t,r,b in lines
            for h in [min(24, (b-t)*.69)]]


def fits(sh, box, where):
    if not words(sh):
        return
    a, b, w, h = box
    r = sh.TextFrame2.TextRange
    x, y = r.BoundLeft, r.BoundTop
    require(r.BoundWidth > 0 and r.BoundHeight > 0 and min(x-a,y-b) >= -EPS and
            x+r.BoundWidth <= a+w+EPS and y+r.BoundHeight <= b+h+EPS,
            f'{where}：文字超出可用区域；文字 {(x,y,r.BoundWidth,r.BoundHeight)}，区域 {box}')


def paste(slide, source):
    try:
        expected_txt = words(source) if (source.HasTextFrame and source.Type != 6) else None
    except Exception:
        expected_txt = None
    for retry in range(10):
        try:
            source.Copy()
            if retry > 0:
                time.sleep(0.05 * min(retry, 4))
            obj = slide.Shapes.Paste().Item(1)
            if expected_txt is not None:
                got = words(obj) if (obj.HasTextFrame and obj.Type != 6) else None
                if got != expected_txt:
                    obj.Delete()
                    time.sleep(0.08 * min(retry + 1, 5))
                    continue
            return obj
        except Exception:
            if retry == 9:
                raise
            time.sleep(0.10 * min(retry + 1, 5))
    raise RuntimeError(f'剪贴板粘贴校验失败：{getattr(source, "Name", source)}')


def place_syntax(slide, lib, state):
    right = slide.Shapes.Item(RIGHT)
    x,y,w,h = geometry(right)
    for name in (RIGHT, DEFS, LABEL):
        slide.Shapes.Item(name).Delete()
    proto8 = find_preinjected(slide, 'M', 6, 8)
    source = lib.Slides.Item(6) if (proto8 is None and lib is not None) else None
    bx, by, bw, bh = geometry(proto8 if proto8 is not None else by_id(source, 8))
    scale = min(w/bw, h/bh)
    X, Y = x+(w-bw*scale)/2, y+(h-bh*scale)/2
    for id_, name in zip((8,12,13), SYNTAX):
        proto = find_preinjected(slide, 'M', 6, id_)
        old = proto if proto is not None else by_id(source, id_)
        l,t,a,b = geometry(old)
        new = clone_preinjected(slide, 'M', 6, id_, fallback_deck=lib, fallback_paste=paste)
        new.Name = name
        set_geometry(new, X+(l-bx)*scale, Y+(t-by)*scale, a*scale, b*scale)
        if id_ == 12:
            max_ln = max((len(ln) for ln in normalize(state['body']).split('\r')), default=0)
            ssz = 21 if max_ln >= 12 else 23
            set_text(new, state['body'], size=ssz, line=round(ssz * 1.45, 1), anchor=3)
        if id_ == 13:
            pill_bg = new.GroupItems.Item(1)
            label = new.GroupItems.Item(2)
            bx2, by2, bw2, bh2 = geometry(pill_bg)
            nw2 = max(bw2 * 1.25, len(state['label']) * 22.0 + 28.0)
            nh2 = max(bh2 * 1.15, 34.0)
            nx2 = X + (bw * scale - nw2) / 2
            set_geometry(pill_bg, nx2, by2 - 4.0, nw2, nh2)
            set_geometry(label, nx2 + 4.0, by2 - 4.0, nw2 - 8.0, nh2)
            set_text(label, state['label'], size=20, line=24, anchor=3)
            label.TextFrame2.WordWrap = 0
            label.TextFrame2.TextRange.ParagraphFormat.Alignment = 2


def append_study(deck, library, plan):
    """Append editable pages to the caller's already-open L1 skeleton copy."""
    validate(plan)
    require(abs(deck.PageSetup.SlideWidth - 960) < EPS and
            abs(deck.PageSetup.SlideHeight - 540) < EPS, 'L1 母版应为 960×540 pt')
    first = deck.Slides.Count+1
    slide = page_from(deck, SHARED, 1)
    for id_, name in SLOTS.items():
        by_id(slide, id_).Name = name
    sh = slide.Shapes.Item(TEXT)
    set_geometry(sh, 150, 143, 323, 212)
    set_text(sh, plan['original'], size=24, line=34, indent=48, anchor=3)
    # A hanging punctuation mark may project beyond the white writing area.
    # Let PowerPoint reflow that paragraph; never insert a line break in the source.
    right_bound = ORIGINAL_INK[0] + ORIGINAL_INK[2]
    if sh.TextFrame2.TextRange.BoundLeft + sh.TextFrame2.TextRange.BoundWidth > right_bound + EPS:
        sh.TextFrame.TextRange.ParagraphFormat.HangingPunctuation = 0
    credit = slide.Shapes.Item(CREDIT)
    set_geometry(credit, 155, 379, 326, 28)
    set_text(credit, plan['citation'], size=18, line=26, color=GRAY)
    credit.TextFrame2.TextRange.ParagraphFormat.Alignment = 3
    ink, mark = sh.TextFrame2.TextRange, credit.TextFrame2.TextRange
    credit.Left += (ink.BoundLeft+ink.BoundWidth) - (mark.BoundLeft+mark.BoundWidth)
    set_geometry(slide.Shapes.Item(DEFS), *DEFINITION_BOX)
    # Keep an untouched native definition-layout seed for any return from syntax.
    seed = slide
    for state in plan['states']:
        slide = next_state(seed)
        slide.MoveTo(deck.Slides.Count)
        sh = slide.Shapes.Item(TEXT)
        if state['kind'] == 'definitions':
            set_text(slide.Shapes.Item(DEFS), '\r'.join(state['definitions']), size=25, line=39)
        else:
            place_syntax(slide, library, state['syntax'])
        for i, bounds in enumerate(glyph_lines(sh, state['highlight']), 1):
            highlight = paste(slide, by_id(library.Slides.Item(2),40))
            highlight.Name = SWEEP+str(i)
            set_geometry(highlight, *bounds)
            send_behind(slide, highlight, sh)
        for sel in state['red']:
            characters(sh)(*char_span(words(sh), *locate(words(sh), sel, '红字'))).Font.Color.RGB = RED
        put_notes(slide, state['notes'])
    seed.Delete()
    verify(deck, plan, first)
    return first


def verify(deck, plan, first=1):
    validate(plan)
    require(1 <= first and first + len(plan['states'])-1 <= deck.Slides.Count, '成品页数不足')
    baseline = None
    for index, state in enumerate(plan['states'], first):
        slide = deck.Slides.Item(index)
        where = f'第 {index} 页（{state["source"]}）'
        native_shapes = list(slide.Shapes)
        current = {s.Name: s for s in native_shapes}
        require(len(current) == len(native_shapes), where+'：原生对象重名')
        lock = (LEFT, TITLE, TEXT, CREDIT)
        require(set(lock) <= current.keys(), where+'：缺少左板、标题、原文或出处')
        left,title,text,credit = (current[key] for key in lock)
        require(not any(c in words(text) for c in '\r\n\v'), where+'：单段研读原文有人工换行')
        require(words(text) == plan['original'] and words(credit) == plan['citation'] and
                words(title) == '语段研读', where+'：原文、出处或标题不匹配')
        require(text.TextFrame2.WordWrap == -1 and text.TextFrame2.AutoSize == 0,
                where+'：研读原文须按框宽自然折行，不自动缩字')
        verify_face(text, BODY, where+' 研读原文')
        r = text.TextFrame2.TextRange
        geometry_now = tuple(v for key in lock for v in geometry(current[key])) + (
            r.BoundLeft,r.BoundTop,r.BoundWidth,r.BoundHeight)
        if baseline is None:
            baseline = geometry_now
        require(all(abs(a-b) < EPS for a,b in zip(geometry_now,baseline)), where+'：原文、标题或左板跨页跳位')
        fits(text, ORIGINAL_INK, where+' 原文')
        fits(credit, (149,379,341,28), where+' 出处')
        mark = credit.TextFrame2.TextRange
        require(abs(mark.BoundLeft+mark.BoundWidth-r.BoundLeft-r.BoundWidth)<EPS,
                where+'：出处未对齐原文实际右沿')
        expected_right = (RIGHT, DEFS, LABEL) if state['kind']=='definitions' else SYNTAX
        absent = SYNTAX if state['kind']=='definitions' else (RIGHT, DEFS, LABEL)
        require(set(expected_right) <= current.keys() and not set(absent) & current.keys(),
                where+'：右板组件缺失，或换板后旧组件残留')
        if state['kind']=='definitions':
            sh = current[DEFS]
            require(words(sh)=='\r'.join(state['definitions']), where+'：释义内容不匹配')
            require(all(abs(a-b)<EPS for a,b in zip(geometry(sh),DEFINITION_BOX)),
                    where+'：释义首行起点或文字区偏移')
            require(sh.TextFrame2.VerticalAnchor == 1, where+'：释义未从顶部起排')
            if state['definitions']:
                verify_face(sh, DEFINITION_FACE, where+' 右栏词头与释义')
                first_line = characters(sh)(1,1)
                require(abs(first_line.BoundLeft-548)<EPS and
                        first_line.BoundTop < 235, where+'：释义首行字形起点错误')
            fits(sh,DEFINITION_INK,where+' 释义')
        else:
            sh = current[SYNTAX[1]]
            label = current[SYNTAX[2]].GroupItems.Item(2)
            require(words(sh)==normalize(state['syntax']['body']) and
                    words(label)==state['syntax']['label'], where+'：句式内容不匹配')
            fits(sh,geometry(sh),where+' 句式正文')
            fits(label,geometry(current[SYNTAX[2]].GroupItems.Item(1)),where+' 句式标签')
        highlights = glyph_lines(text,state['highlight'])
        found = {k for k in current if k.startswith(SWEEP)}
        allowed = set(lock) | {BACKGROUND,BANNER} | set(expected_right) | found
        require(set(current) == allowed, where+'：意外的原生对象 '+str(sorted(set(current)-allowed)))
        require(found == {SWEEP+str(i+1) for i in range(len(highlights))}, where+'：刷条数量错误')
        for i, expected in enumerate(highlights,1):
            obj = current[SWEEP+str(i)]
            require(obj.ZOrderPosition < text.ZOrderPosition and
                    all(abs(a-b)<EPS for a,b in zip(geometry(obj),expected)),
                    where+f'：第 {i} 段刷条位置或图层错误')
        red_indices = set()
        for sel in state['red']:
            a,n = locate(words(text),sel,where+' 红字')
            red_indices.update(range(a,a+n))
        char = characters(text)
        for i,c in enumerate(words(text)):
            actual = char(*char_span(words(text),i,1)).Font.Color.RGB
            require(actual == (RED if i in red_indices else DARK), where+f'：第 {i+1} 字颜色错误')
        from_notes = next(o.TextFrame.TextRange.Text for o in slide.NotesPage.Shapes
                          if o.Type == 14 and o.PlaceholderFormat.Type == 2)
        require(from_notes == normalize(state['notes']), where+'：演讲者备注不匹配')


def verify_face(shape, expected, where):
    # Check individual characters, allowing PINYIN_FONT / PINYIN_E_FONT on inline pinyin spans.
    source, char = words(shape), characters(shape)
    py_map = {}
    for m in PINYIN_PAREN_RE.finditer(source):
        if not _is_pinyin_paren_match(source, m):
            continue
        if source[m.start()] == '(' and source[m.end() - 1] == ')':
            py_map[m.start()] = PINYIN_FONT
            py_map[m.end() - 1] = PINYIN_FONT
        for idx in range(m.start(1), m.end(1)):
            ch = source[idx]
            if ch.isalpha() or ch in PINYIN_TONE_CHARS or ch in 'üÜ':
                py_map[idx] = PINYIN_E_FONT if ch in PINYIN_E_CHARS else PINYIN_FONT
    for m in PINYIN_RE.finditer(source):
        for idx in range(m.start(), m.end()):
            if idx not in py_map:
                py_map[idx] = PINYIN_E_FONT if source[idx] in PINYIN_E_CHARS else PINYIN_FONT
    for i, value in enumerate(source):
        if not value.isspace():
            want = py_map.get(i, expected)
            face = char(*char_span(source, i, 1)).Font
            require(face.Name == want and face.NameFarEast == want,
                    f'{where}：第 {i+1} 字 {value!r} 应为 {want}，当前为 {face.Name} / {face.NameFarEast}')


def resolve_refs(source, refs, recording=None):
    """Resolve the production plan from original-file references, never display text."""
    if source.suffix.lower() == '.pdf':
        require(recording is not None, '带标记 PDF 页组还须传入 --recording 录音稿.md')
        from lesson_source import resolve_study
        return resolve_study(source, recording, refs)
    require(recording is None, '额外的录音稿仅用于 PDF 绑定入口')
    from source_study import resolve
    return resolve(source, refs)


def append_from_refs(deck, library, source, refs, recording=None):
    """Production entry point; caller supplies only the manuscript and state references."""
    return append_study(deck, library, resolve_refs(source, refs, recording))


def main():
    p = argparse.ArgumentParser(description=__doc__)
    subs = p.add_subparsers(dest='mode', required=True)
    for mode in ('build','check','produce','audit'):
        s = subs.add_parser(mode)
        s.add_argument('plan',type=Path)
        s.add_argument('pptx',type=Path)
        if mode in ('produce','audit'):
            s.add_argument('--source', required=True,type=Path)
            s.add_argument('--recording', type=Path, help='带标记 PDF 对应的 Markdown 录音稿')
        if mode in ('check','audit'):
            s.add_argument('--first',type=int,default=1)
    args = p.parse_args()
    raw = json.loads(args.plan.read_text(encoding='utf-8-sig'))
    if args.mode in ('produce','audit'):
        plan = resolve_refs(args.source,raw,args.recording)
    else:
        plan = validate(raw)
    path = args.pptx.resolve()
    with quiet_powerpoint() as app:
        _run_study(app, args, path, plan)


def _run_study(app, args, path, plan):
    def reopen(file,first):
        with saved_copy(app,file) as (deck,snapshot):
            check_placeholders(snapshot)
            verify(deck,plan,first)
    if args.mode in ('check','audit'):
        reopen(path,args.first)
    else:
        require(path.suffix.lower()=='.pptx' and not path.exists(), '输出须为未存在的 .pptx 文件')
        path.parent.mkdir(parents=True,exist_ok=True)
        with tempfile.TemporaryDirectory(prefix='study-',dir=path.parent) as work:
            scratch = Path(work)/(uuid4().hex+'.pptx')
            shutil.copyfile(MASTERS/'L1占位母版.pptx',scratch)
            deck = app.Presentations.Open(str(scratch),0,0,0)
            try:
                with saved_copy(app,MATERIAL) as (lib,_):
                    first = append_study(deck,lib,plan)
                for n in range(first-1,0,-1):
                    deck.Slides.Item(n).Delete()
                deck.Save()
            finally:
                if not deck.Saved:
                    deck.Saved = True
                deck.Close()
            reopen(scratch,1)
            scratch.replace(path)
    print(f'{len(plan["states"])} 页研读状态通过检查：{path}')


if __name__ == '__main__':
    main()







