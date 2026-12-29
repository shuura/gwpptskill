"""Shared manuscript checks used by compilation and the pre-render gate."""
import json
import re
from pathlib import Path

from study_group import _VISIBLE_SKIP_KEYS, find_ascii_punctuation_errors, normalize_chinese_punctuation


POLICY_PATH = Path(__file__).resolve().parents[1] / 'policy' / 'policy.json'


def load_policy(path: Path | None = None) -> dict:
    """Load policy.json using UTF-8-SIG so BOM-encoded copies work cleanly."""
    target = Path(path) if path is not None else POLICY_PATH
    return json.loads(target.read_text(encoding='utf-8-sig'))


POLICY = load_policy()

_WORD_BOARD_RE = re.compile(
    r'【(?:词义板|词义解释|词类活用板?|通假字板?|古今异义板?|一字多义板?|使动用法板?|意动用法板?)\s*[：:]([^】]*)】'
)
_MARKER_STRIP_RE = re.compile(r'【[^】]*】|〔[^〕]*〕|\[[^\[\]]*\](?!\()')
_INLINE_PINYIN_PAREN_RE = re.compile(
    r"[（(]\s*[a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ'’\s/·,，、]+\s*[）)]"
)


_CJK_ALNUM_RE = re.compile(r'[\u4e00-\u9fff0-9a-zA-Z]+')


def norm_ws(text: str) -> str:
    return re.sub(r'\s+', '', text or '')


def strip_inline_pinyin(text):
    """Remove parenthesized inline pinyin annotations while preserving Chinese text."""
    return _INLINE_PINYIN_PAREN_RE.sub('', str(text or ''))


def norm_cjk(text: str) -> str:
    """Keep only CJK + ASCII alphanumerics after stripping 【】 and inline pinyin."""
    s = (text or '').replace('\u200b', '')
    s = _MARKER_STRIP_RE.sub('', s)
    s = strip_inline_pinyin(s)
    return ''.join(_CJK_ALNUM_RE.findall(s))


def spoken_char_count(text: str) -> int:
    """Count effective spoken characters (excluding whitespace, cues, and pronunciation parens)."""
    cleaned = _MARKER_STRIP_RE.sub('', strip_inline_pinyin((text or '').replace('\u200b', '')))
    return len(norm_ws(cleaned))


def body_text(slide):
    return slide.get('original') or '\r'.join(slide.get('paragraphs') or []) or slide.get('text', '')


def compact(text):
    return re.sub(r'\s+', '', text or '')


_PART_SUFFIX_RE = re.compile(r'[（(]\s*(?:[上中下一二三四五六七八九十0-9]+|节选|选段)\s*[）)]$')


def canonical_lesson_title(title: str) -> str:
    """Return core lesson title without outer 《》 or trailing （上）/（中）/（下） part suffix."""
    t = str(title or '').strip()
    t = re.sub(r'^《([^《》]+)》((?:[（(][^）)]+[）)])?)$', r'\1\2', t).strip()
    t = _PART_SUFFIX_RE.sub('', t).strip()
    return t.strip('《》').strip()


def default_lesson_citation(title: str) -> str:
    """Build standard study-frame citation '——选自《篇名》' from lesson title."""
    core = canonical_lesson_title(title)
    return f'——选自《{core}》' if core else ''


def _extract_citation_core(citation: str) -> str:
    c = str(citation or '').strip()
    m = re.search(r'《([^《》]+)》', c)
    if m:
        return m.group(1).strip()
    return re.sub(r'^[-—–\s]*选自\s*', '', c).strip()


def citation_matches_title(citation: str, title: str) -> bool:
    """Return True when a study citation refers to the lesson title rather than a different book name."""
    base = canonical_lesson_title(title)
    if not base or base == '未命名':
        return True
    cite_raw = str(citation or '').strip()
    if not cite_raw:
        return True
    cited = _extract_citation_core(cite_raw)
    if not cited:
        return True
    cited_base = canonical_lesson_title(cited)
    full = str(title or '').strip().strip('《》').strip()
    if cited in (base, full) or cited_base == base:
        return True
    # Composite titles such as "世说新语二则·咏雪" / "世说新语二则：咏雪" may cite the sub-title "咏雪"
    parts = [p.strip() for p in re.split(r'[·：:\-—]', base) if p.strip()]
    if len(parts) >= 2 and (cited in parts or cited_base in parts):
        return True
    return False


def definition_meaning(definition) -> str:
    """Extract the explanation text (after '：') from a definition dict or string."""
    if isinstance(definition, dict):
        if definition.get('meaning') is not None and str(definition.get('meaning')).strip():
            return str(definition.get('meaning')).strip()
        raw = str(definition.get('text', '')).strip()
    else:
        raw = str(definition or '').strip()
    if not raw:
        return ''
    parts = re.split(r'[：:＝=]', raw, maxsplit=1)
    return parts[1].strip() if len(parts) == 2 else ''


_DEF_FILLER_TOKENS = {
    '意思', '这里', '文中', '此处', '句中', '表示', '形容', '比喻', '指代', '古代', '原来',
    '本来', '相当', '用于', '用作', '动词', '名词', '形容词', '数词', '副词', '语气', '词类',
    '活用', '使动', '意动', '古义', '今义', '泛指', '特指', '就是', '即是', '相当于',
}


def meaning_grounded_in_source(meaning: str, source: str, min_ratio: float = 0.55) -> bool:
    """Return True when a vocabulary meaning is grounded in the manuscript text."""
    if not meaning or not source:
        return True
    src_cjk = norm_cjk(source)
    if not src_cjk:
        return True
    cand_cjk = norm_cjk(meaning)
    if not cand_cjk:
        return True
    if cand_cjk in src_cjk:
        return True
    # Strip short grammatical labels and punctuation, then check content tokens & bigrams
    cleaned = re.sub(r'[（(]\s*[古今]\s*[）)]', ' ', strip_inline_pinyin(meaning))
    toks = [t for t in re.findall(r'[\u4e00-\u9fff]{2,}', cleaned) if t not in _DEF_FILLER_TOKENS]
    if not toks:
        # Short 1-char meanings like "病。" or "走；跑。"
        chars = [ch for ch in re.findall(r'[\u4e00-\u9fff]', cleaned) if ch not in '的指是同通古今']
        if not chars:
            return True
        hits = sum(1 for ch in chars if ch in src_cjk)
        return (hits / len(chars)) >= min_ratio
    matched_chars = 0
    total_chars = 0
    for t in toks:
        total_chars += len(t)
        if t in src_cjk:
            matched_chars += len(t)
        elif len(t) >= 3:
            hit = sum(1 for k in range(len(t) - 1) if t[k:k + 2] in src_cjk)
            ratio = hit / (len(t) - 1)
            if ratio >= 0.6:
                matched_chars += len(t)
            else:
                matched_chars += int(round(len(t) * ratio * 0.5))
    return total_chars > 0 and (matched_chars / total_chars) >= min_ratio


def definition_headword(definition):
    if isinstance(definition, dict):
        if definition.get('word'):
            cleaned = strip_inline_pinyin(definition['word'].strip())
            return re.split(r'[（(]', cleaned, maxsplit=1)[0].strip()
        definition = definition.get('text', '')
    head = re.split(r'[：:＝=]', str(definition).strip(), maxsplit=1)[0].strip()
    head = strip_inline_pinyin(head)
    return re.split(r'[（(]', head, maxsplit=1)[0].strip()


def red_token_text(item):
    if isinstance(item, dict):
        return str(item.get('text', '')).strip()
    return re.split(r'#', str(item).strip(), maxsplit=1)[0].strip()


def authorized_headwords(source):
    boards = _WORD_BOARD_RE.findall(source or '')
    if not boards:
        return None
    heads = set()
    for board in boards:
        clean_board = strip_inline_pinyin(board)
        matches = re.findall(
            r'(?:^|[\s；;，,、])[「『“‘]?([\u4e00-\u9fff]{1,8})(?:[（(][^）)]*[）)])?[」』”’]?'
            r'(?:\s+[a-zA-ZüÜ\u00c0-\u024f]+)?\s*(?:[：:＝=]|——|—|－)',
            clean_board.strip(),
        )
        if matches:
            heads.update(re.split(r'[（(]', word, maxsplit=1)[0] for word in matches)
        elif not re.search(r'[：:＝=—－]', clean_board):
            heads.update(word for word in re.split(r'[\s；;，,、]+', clean_board.strip()) if word)
    return heads


def is_spoken_explained(word, source, notes='', original=''):
    """Return True when `word` is genuinely explained as a vocabulary item in the manuscript or slide notes."""
    if not word:
        return False
    pool = f'{source or ""}\n{notes or ""}'
    # Strip 【出示...】/【高亮...】 markers so full-sentence display markers don't make every character appear quoted
    spoken = _MARKER_STRIP_RE.sub(' ', pool)
    w = re.escape(word)
    # 1) Explicitly quoted as an individual term accompanied by an explanation cue (not a bare non-vocab quote)
    quoted_explain_pat = (
        rf'[「『“‘"]{w}[」』”’"]\s*'
        rf'(?:[（(][^）)]*[）)]\s*)?'
        rf'(?:读(?:作)?\s*[a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ\s/·]+|'
        rf'(?:在古文里|在文言文里|在古代|在这里|在文中|此处|这里|句中|本来|原本|本)?\s*'
        rf'(?:的意思是|意思是|指的是|是指|意为|就是|即是|相当于|表示|形容|比喻|描写|泛指|特指|'
        rf'译为|可译为|翻译为|解作|作[动名形副使意]|活用为|同[“「『]|指|是|，|：|—|很常见))'
    )
    if re.search(quoted_explain_pat, spoken):
        return True
    if re.search(rf'(?:解释|词义|读作|中的|里的)\s*[「『“‘"]{w}[」』”’"]', spoken):
        return True
    notes_spoken = _MARKER_STRIP_RE.sub(' ', notes or '')
    if notes_spoken and re.search(rf'[「『“‘"]{w}[」』”’"]', notes_spoken) and re.search(r'(?:的意思|意为|是指|指的是|就是|译为|活用|同[“「『]|是[“「『])', notes_spoken):
        return True
    # 2) Unquoted natural explanation pattern: "因是于是" / "环堵萧然形容四壁空空" / "雨在这里作动词"
    explain_pat = (
        rf'(?:^|[，,。；;：:、\s]|这里的?|句中的?|所谓|的){w}\s*'
        rf'(?:[（(][^）)]*[）)]\s*)?'
        rf'(?:读(?:作)?\s*[a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ]+[，,\s]*)?'
        rf'(?:在这里|在文中|此处|这里|句中)?\s*'
        rf'(?:的意思是|意思是|指的是|是指|意为|就是|即是|相当于|表示|形容|比喻|描写|泛指|特指|'
        rf'译为|可译为|翻译为|解作|作[动名形副使意]|活用为|同[“「『]|是|指)'
    )
    if re.search(explain_pat, spoken):
        return True
    # 3) Standalone headword pause in manuscript or slide notes (e.g. "辄，就、总是。" / "造饮辄尽的辄，总是。")
    orig_compact = compact(original)
    if spoken and f'{word}，' not in orig_compact and f'{word}：' not in orig_compact:
        if re.search(rf'(?:^|[，,。；;：:、\s]|的){w}\s*(?:[（(][^）)]*[）)]\s*)?[，,：:—\-]\s*[\u4e00-\u9fff]', spoken):
            return True
    return False


def explicit_shown_passages(source):
    """Extract ordered explicit 【出示「...」】 / 【出示“...”】 passages from the study section."""
    if not source:
        return []
    m = re.search(r'语段研读([\s\S]*?)(?:环节名称|人物品读|道理品读|特点品读|主旨品读|手法品读|主题辨析|总结与收获|$)', source)
    scope = m.group(1) if m else source
    found = re.findall(r'【(?:出示|展示|呈现)(?:原文)?\s*[：:]?\s*[「『“"]([^」』”"]+)[」』”"]\s*】', scope)
    out = []
    for item in found:
        c = compact(item)
        if len(c) >= 6 and c not in out:
            out.append(c)
    return out


def brush_spans(slide, level, text):
    if slide.get('type') == 'reading':
        marks = [slide['focus']] if slide.get('focus') else slide.get('marks') or ([slide['highlight']] if slide.get('highlight') else [])
        framed = level == 'L3'
        colors = {item.get('color', 'orange') if isinstance(item, dict) else 'orange' for item in marks}
    else:
        marks = slide.get('marks') or ([slide['highlight']] if slide.get('highlight') else [])
        framed, colors = False, set()
    spans = []
    for mark in marks:
        item = {'text': mark} if isinstance(mark, str) else mark
        mode = item.get('mode', 'brush')
        if slide.get('type') == 'reading':
            mode = 'frame' if framed and not (mode == 'brush' and len(colors) > 1) else 'brush'
        if mode == 'frame':
            continue
        key = item.get('start', item.get('text', ''))
        positions = [match.start() for match in re.finditer('(?=' + re.escape(key) + ')', text)] if key else []
        occurrence = item.get('start_occ', item.get('occurrence', 1))
        if not isinstance(occurrence, int) or not 1 <= occurrence <= len(positions):
            raise ValueError(f'刷条找不到原文选择范围 {item!r}')
        if len(positions) > 1 and 'occurrence' not in item and 'start_occ' not in item:
            raise ValueError(f'刷条范围不唯一，请指定 occurrence：{key}')
        start = positions[occurrence - 1]
        if 'end' in item:
            end = text.find(item['end'], start)
            if end < 0:
                raise ValueError(f'刷条找不到止句 {item["end"]!r}')
            end += len(item['end'])
        else:
            end = start + len(key)
        spans.append((start, end))
    return spans


def _spoken_sentences(text):
    cleaned = re.sub(r'[（(][a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ\s/·\'’]+[）)]', '', text or '')
    parts = [part.strip() for part in re.split(r'(?<=[。！？])', cleaned) if part.strip()]
    merged = []
    for part in parts:
        if merged and re.fullmatch(r'[”’」』）)]+', part):
            merged[-1] += part
        else:
            merged.append(part)
    return [part for part in merged if re.search(r'[\u4e00-\u9fff0-9a-zA-Z]', part)]


def _has_multi_clause_notes(text):
    cleaned = re.sub(r'[（(][a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ\s/·\'’]+[）)]', '', text or '')
    parts = [part.strip() for part in re.split(r'(?<=[。！？；])', cleaned) if part.strip()]
    merged = []
    for part in parts:
        if merged and re.fullmatch(r'[”’」』）)]+', part):
            merged[-1] += part
        else:
            merged.append(part)
    meaningful = [part for part in merged if re.search(r'[\u4e00-\u9fff0-9a-zA-Z]', part)]
    if len(meaningful) >= 2:
        return True
    return bool(re.search(r'也好[^。！？]*也好|一边[^。！？]*一边|一方面[^。！？]*另一方面', cleaned))


def _reading_section_requires_marks(source):
    if not source:
        return False
    match = re.search(r'古文通读([\s\S]*?)(?:语段研读|总结与收获|课堂练习|课后练习|$)', source)
    if not match:
        return False
    markers = re.findall(r'【([^】]+)】', match.group(1))
    return any(any(kw in mk for kw in ('橘色框', '框选', '框出', '高亮', '刷色', '刷条')) for mk in markers)


def _norm_quote_cjk(text):
    return re.sub(r'[\s“”‘’「」『』"\'，,。；;：:！？!?、（）()]', '', text or '')


def _scan_ascii_punct_errors(obj, where, errors, path=''):
    if isinstance(obj, str):
        bad = find_ascii_punctuation_errors(obj)
        if bad:
            snippet = obj.replace('\r', ' ').replace('\n', ' ').strip()[:28]
            errors.append(f'{where}（{path}）含英文标点 {" ".join(bad)}，请改为中文标点：{snippet}')
    elif isinstance(obj, list):
        for idx, item in enumerate(obj):
            _scan_ascii_punct_errors(item, where, errors, f'{path}[{idx}]' if path else f'[{idx}]')
    elif isinstance(obj, dict):
        for k, v in obj.items():
            if k in _VISIBLE_SKIP_KEYS:
                continue
            sub_path = f'{path}.{k}' if path else k
            _scan_ascii_punct_errors(v, where, errors, sub_path)


def content_errors(plan, source=''):
    errors = []
    allowed = authorized_headwords(source)
    shown_passages = explicit_shown_passages(source)
    shown_norm = [_norm_quote_cjk(p) for p in shown_passages if _norm_quote_cjk(p)]
    presented = set()
    frames = {}
    explicit = {
        compact(normalize_chinese_punctuation(match))
        for match in re.findall(r'【高亮\s*「([^」]+)」\s*】', source or '')
    }
    fulltext = next((body_text(slide) for slide in plan.get('slides', []) if slide.get('type') == 'fulltext'), '')
    reading_pages = []
    reading_has_mark = False
    hl_pol = POLICY['highlight_policy']
    def_pol = POLICY['definition_policy']
    ped_pol = POLICY.get('pedagogy_policy', {})
    fid_pol = POLICY.get('fidelity_policy', {})
    board_cap = int(def_pol['board_capacity_max'])
    max_new_defs = int(def_pol['max_new_per_slide'])
    split_orig_max = int(def_pol['split_original_max_chars'])
    split_max_ellipses = int(def_pol.get('split_original_max_ellipses', 2))
    app_bottom_max = int(hl_pol['appreciation_bottom_board_max_chars'])
    max_unapproved = float(hl_pol['max_unapproved_coverage'])
    forbid_prompt_ans = bool(ped_pol.get('forbid_same_slide_prompt_answer', True))
    reading_intro_clean = bool(hl_pol.get('reading_intro_clean', True))
    app_closing_clean = bool(hl_pol.get('appreciation_closing_clean', True))
    require_lesson_cite = bool(fid_pol.get('require_lesson_citation_match_title', True))
    min_def_meaning_ratio = float(fid_pol.get('min_definition_meaning_grounding_ratio', 0.55))

    plan_title = str(plan.get('title', '') or '').strip()
    if require_lesson_cite and plan_title and canonical_lesson_title(plan_title) not in ('', '未命名'):
        lc = str(plan.get('lesson_citation', '') or '').strip()
        if lc and not citation_matches_title(lc, plan_title):
            errors.append(
                f'语段研读出处 lesson_citation 误写为「{lc}」（严禁错填书名），必须使用本课篇名「{default_lesson_citation(plan_title)}」'
            )

    prev_split_orig = None
    prev_split_heads = []

    for page, slide in enumerate(plan.get('slides', []), 1):
        kind = slide.get('type')
        text = body_text(slide) or (fulltext if kind == 'reading' else '')
        _scan_ascii_punct_errors(slide, f'P{page:02d}', errors)
        if kind != 'study_split':
            prev_split_orig = None
            prev_split_heads = []

        if kind == 'prompt' and forbid_prompt_ans and str(slide.get('answer', '') or '').strip():
            errors.append(
                f'P{page:02d} (prompt) 想一想页严禁同页出答案，答案放后续研读/赏析页'
            )

        if kind == 'reading' and any(slide.get(k) for k in ('board', 'focus_note', 'sequence_cards')):
            errors.append(f'P{page:02d} 通读页不能挂底板，须保留全文出处')

        if kind in ('study_split', 'study_wide') and require_lesson_cite and plan_title and canonical_lesson_title(plan_title) not in ('', '未命名'):
            sc = str(slide.get('citation', '') or '').strip()
            if sc and not citation_matches_title(sc, plan_title):
                errors.append(
                    f'P{page:02d} ({kind}) 语段研读出处误写为「{sc}」（严禁错填书名），必须使用本课篇名「{default_lesson_citation(plan_title)}」'
                )

        if kind in ('study_split', 'study_wide') and text and len(shown_norm) >= 2 and not slide.get('merge_reason'):
            tn = _norm_quote_cjk(text)
            if tn not in shown_norm:
                contained = [idx for idx, sp in enumerate(shown_norm) if len(sp) >= 8 and sp in tn]
                if len(contained) >= 2:
                    errors.append(
                        f'P{page:02d} ({kind}) 擅自合并了原稿 {len(contained)} 段独立的【出示「……」】语段；请严格按逐字稿【出示】边界拆回独立语段'
                    )

        if kind == 'appreciation' and text:
            scroll = bool(slide.get('no_frame') or (fulltext and not slide.get('require_green_frame')
                          and (slide.get('reuse_fulltext') or compact(text) == compact(fulltext))))
            if frames.setdefault(compact(text), scroll) != scroll:
                errors.append(f'P{page:02d} 同一原文品读底板闪跳，请统一有框或无框')
            has_bottom_bd = any(slide.get(k) for k in ('board', 'focus_note', 'sequence_cards'))
            if scroll and has_bottom_bd and len(compact(text)) > app_bottom_max and not slide.get('merge_reason'):
                errors.append(
                    f'P{page:02d} 长全文品读页（{len(compact(text))} 字 > {app_bottom_max} 字）底部无空余留白，禁止直接叠放底部收束板挤压原文与出处；'
                    f'请撤掉全文改用独立 board 或 table 页居中排布（多特质可按 steps 逐页弹出胶囊）'
                )

        if kind == 'study_wide' and text:
            has_bottom_bd = any(slide.get(k) for k in ('board', 'focus_note', 'sequence_cards'))
            if has_bottom_bd and len(compact(text)) > app_bottom_max and not slide.get('merge_reason'):
                errors.append(
                    f'P{page:02d} (study_wide) 长段宽板（{len(compact(text))} 字 > {app_bottom_max} 字）底部无空余留白，'
                    f'禁止直接叠放底部 board / focus_note 挤压绿框与出处；请撤掉长段改用独立居中 board 页逐条呈现'
                )

        if kind == 'study_split':
            cur_orig = compact(text)
            if len(cur_orig) > split_orig_max and not slide.get('merge_reason'):
                errors.append(
                    f'P{page:02d} (study_split) 左窄框正文达 {len(cur_orig)} 字（硬上限 {split_orig_max} 字，理想 40～75 字），'
                    f'严禁把长整段塞进窄左栏；完整段落请在 study_wide 展示，'
                    f'进入 study_split 讲词时须用“……”节选当前词所在 1～2 个完整句子至 ≤90 字'
                )
            ellipsis_cnt = len(re.findall(r'…+|\.{3,}', text or ''))
            if ellipsis_cnt > split_max_ellipses and not slide.get('merge_reason'):
                errors.append(
                    f'P{page:02d} (study_split) 左窄栏原文含 {ellipsis_cnt} 处省略号（上限 {split_max_ellipses} 处），'
                    f'严禁将多处不相邻散句用“……”硬拼进窄栏导致折行拉裂；请改用连续语境节选或拆板讲解'
                )
            heads = [definition_headword(item) for item in slide.get('definitions', []) if definition_headword(item)]
            if POLICY.get('definition_policy', {}).get('forbid_empty_split_definitions', True) and not slide.get('syntax') and not heads:
                errors.append(
                    f'P{page:02d} 分栏讲词页右栏词义板为空，禁止出现无词义的分栏页；语段引入或整句串讲请改用 study_wide'
                )
            presented.update(heads)
            notes_txt = slide.get('notes', '') or ''
            if source:
                for item in slide.get('definitions', []):
                    word = definition_headword(item)
                    if not word:
                        continue
                    in_board = bool(allowed and (word in allowed or any(a in word for a in allowed if a)))
                    if not in_board and not is_spoken_explained(word, source, notes_txt, text):
                        errors.append(f'P{page:02d} 未授权词义「{word}」既不在原稿【词义板】内，也未在口播释词中出现')
                    elif not slide.get('syntax'):
                        meaning = definition_meaning(item)
                        if meaning and not meaning_grounded_in_source(meaning, source, min_ratio=min_def_meaning_ratio):
                            errors.append(
                                f'P{page:02d} 词条「{word}」释义「{meaning[:28]}」脱离逐字稿杜撰，请严格按逐字稿原话精炼释义'
                            )
            if len(heads) > board_cap:
                errors.append(
                    f'P{page:02d} 右栏单板叠加词义达 {len(heads)} 条（上限 {board_cap} 条），请满 4～5 条后翻板清空重排并同步重置左栏标红'
                )
            if not slide.get('merge_reason') and heads:
                if cur_orig == prev_split_orig and prev_split_heads and heads[:len(prev_split_heads)] == prev_split_heads:
                    added_heads = heads[len(prev_split_heads):]
                else:
                    added_heads = heads
                if len(added_heads) > max_new_defs:
                    errors.append(
                        f'P{page:02d} 讲词页单页同时新增了 {len(added_heads)} 条词义（{"、".join(added_heads)}），'
                        f'请按一词一页在同板内逐条叠加切页（确属同短句紧邻并列合讲请注明 merge_reason）'
                    )
            prev_split_orig = cur_orig
            prev_split_heads = list(heads)

            # Left-red & right-definitions synchronization check (prevents left red='甚解' while right shows only '好')
            raw_reds = slide.get('red') or slide.get('red_refs') or []
            red_words = [red_token_text(r) for r in raw_reds if red_token_text(r)]
            if heads and red_words and not slide.get('syntax') and not slide.get('merge_reason'):
                orphan_reds = [rw for rw in red_words if not any(rw in h or h in rw for h in heads if h)]
                if orphan_reds:
                    errors.append(
                        f'P{page:02d} 左栏标红「{"、".join(orphan_reds)}」与右栏当前可见词条「{"、".join(heads)}」不匹配'
                        f'（同板叠加时左右须同步；翻板清空右栏时左栏旧标红须一并重置）'
                    )
                latest_hw = heads[-1]
                if latest_hw and text and latest_hw in text:
                    if not any(latest_hw in rw or rw in latest_hw for rw in red_words):
                        errors.append(f'P{page:02d} 右栏最新词条「{latest_hw}」未在左栏原文同步标红')

        if kind not in hl_pol['page_types']:
            continue
        try:
            spans = brush_spans(slide, plan.get('level', 'L1'), text)
        except ValueError as error:
            errors.append(f'P{page:02d} {error}')
            continue
        intro = slide.get('reading_intro') or (kind == 'reading' and '这则短文仅用' in slide.get('notes', ''))
        if kind == 'reading' and not intro:
            reading_pages.append(page)
            if spans or slide.get('focus') or slide.get('highlight') or slide.get('marks'):
                reading_has_mark = True
        decorative = any(slide.get(key) for key in ('label', 'callout', 'callouts', 'board', 'focus_note', 'theme_tag'))
        if reading_intro_clean and intro and (spans or decorative or slide.get('red')):
            errors.append(f'P{page:02d} 通读总述引出页必须无刷条、无花字')
        # Closing bottom boards on short appreciation pages keep original text clean;
        # note: section sub-heading tags (theme_tag / title_note) accompany evidence slides and are NOT closing bottom boards.
        closing_board = kind == 'appreciation' and any(
            slide.get(key) for key in ('board', 'focus_note', 'sequence_cards')
        )
        if app_closing_clean and closing_board and any(compact(text[start:end]) not in explicit for start, end in spans):
            errors.append(f'P{page:02d} 特点品读收束页原文须保持干净，除非原稿明确标注对应高亮句')
        meaningful = {index for index, char in enumerate(text) if char.isalnum()}
        covered = {index for start, end in spans for index in range(start, end)} & meaningful
        ratio = len(covered) / len(meaningful) if meaningful else 0.0
        if ratio >= max_unapproved:
            unauthorized = [text[start:end] for start, end in spans if compact(text[start:end]) not in explicit]
            if unauthorized:
                errors.append(f'P{page:02d} 全文高亮覆盖 {ratio:.1%}（≥{max_unapproved:.0%}），原稿未明确给出对应全句【高亮「...」】')

    if reading_pages and not reading_has_mark and _reading_section_requires_marks(source):
        errors.append('古文通读原稿含框选/高亮指令，但所有 reading 页均无标注，请按句拆页添加 focus/highlight/marks 或使用 reading_chain/steps')
    if allowed:
        missing = [w for w in sorted(allowed) if w not in presented and not any(w in p for p in presented if p)]
        if missing:
            errors.append('遗漏原稿【词义板】词条：' + '、'.join(missing))
    return errors


def passage_and_density_warnings(plan, tr_show_cjk='', explicit_highlights=None) -> list[str]:
    """Emit soft reminders for excerpt caps, unshown short passages, and brush density."""
    warnings: list[str] = []
    slides = plan.get('slides', [])
    def_pol = POLICY['definition_policy']
    hl_pol = POLICY['highlight_policy']
    excerpt_cap = int(def_pol['split_original_excerpt_cap'])
    split_max = int(def_pol['split_original_max_chars'])
    min_han = int(def_pol['min_unshown_passage_han_chars'])
    min_ft_floor = int(def_pol['min_fulltext_for_passage_floor'])
    max_colors = int(hl_pol['max_colors_per_slide'])
    rec_cov = float(hl_pol['recommended_max_coverage'])
    max_unapproved = float(hl_pol['max_unapproved_coverage'])
    level = plan.get('level', 'L1')
    fulltext = next((body_text(s) for s in slides if s.get('type') == 'fulltext'), '')
    fulltext_len = max(
        (len(''.join(s.get('paragraphs', []))) for s in slides if s.get('type') == 'fulltext'),
        default=999,
    )
    explicit_set = explicit_highlights if explicit_highlights is not None else set()

    for idx, sl in enumerate(slides, 1):
        stype = sl.get('type')
        orig_raw = (sl.get('original') or '').strip()
        if stype == 'study_split' and orig_raw:
            orig_len = len(compact(orig_raw))
            if excerpt_cap < orig_len <= split_max and not sl.get('merge_reason'):
                warnings.append(
                    f'P{idx:02d} (study_split) 左窄框正文达 {orig_len} 字（建议用“……”节选至 ≤{excerpt_cap} 字，硬上限 {split_max} 字）'
                )
        if fulltext_len >= min_ft_floor and stype in ('study_split', 'study_wide') and orig_raw:
            han_cnt = sum(1 for ch in orig_raw if '\u4e00' <= ch <= '\u9fff')
            explicitly_shown = bool(tr_show_cjk and norm_cjk(orig_raw) and norm_cjk(orig_raw) in tr_show_cjk)
            if han_cnt < min_han and not explicitly_shown:
                warnings.append(
                    f'P{idx:02d} ({stype}) 板面正文仅 {han_cnt} 个汉字（“{orig_raw}”），且未见逐字稿明确【出示】该短句；如逐字稿未划定范围，建议按 35～65 汉字语意块或自然段入板'
                )

        if stype not in ('reading', 'appreciation', 'study_wide', 'study_split'):
            continue
        text = body_text(sl) or (fulltext if stype == 'reading' else '')
        if not text:
            continue
        if stype == 'reading':
            marks = [sl['focus']] if sl.get('focus') else sl.get('marks') or ([sl['highlight']] if sl.get('highlight') else [])
            default_col = sl.get('color') or 'orange'
            raw_colors = {m.get('color', default_col) if isinstance(m, dict) else default_col for m in marks}
            framed = level == 'L3'
            brush_colors = {
                (m.get('color') if isinstance(m, dict) else None) or default_col
                for m in marks
                if ('frame' if framed and not ((m.get('mode', 'brush') if isinstance(m, dict) else 'brush') == 'brush' and len(raw_colors) > 1) else 'brush') == 'brush'
            }
        else:
            marks = sl.get('marks') or ([sl['highlight']] if sl.get('highlight') else [])
            default_col = sl.get('color') or (hl_pol.get('appreciation_default_color', 'blue') if stype == 'appreciation' else 'orange')
            brush_colors = {
                (m.get('color') if isinstance(m, dict) else None) or default_col
                for m in marks
                if (m.get('mode', 'brush') if isinstance(m, dict) else 'brush') == 'brush'
            }

        if len(brush_colors) > max_colors:
            warnings.append(
                f'P{idx:02d} ({stype}) 单页使用了 {len(brush_colors)} 种刷色（建议不超过 {max_colors} 种）'
            )

        if stype in ('appreciation', 'study_wide', 'study_split') and marks:
            try:
                spans = brush_spans(sl, level, text)
            except ValueError:
                spans = []
            meaningful = {i for i, ch in enumerate(text) if ch.isalnum()}
            covered = {i for s, e in spans for i in range(s, e)} & meaningful
            ratio = len(covered) / len(meaningful) if meaningful else 0.0
            if (
                len(_spoken_sentences(text)) >= 2
                and len(meaningful) >= min_han
                and rec_cov < ratio < max_unapproved
                and any(compact(text[s:e]) not in explicit_set for s, e in spans)
            ):
                warnings.append(
                    f'P{idx:02d} ({stype}) 多句原文刷色覆盖率达 {ratio:.1%}（建议 ≤{rec_cov:.0%}，原稿未明确【高亮】时请仅刷核心句眼）'
                )
    return warnings
