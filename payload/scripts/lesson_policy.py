"""Shared manuscript checks used by compilation and the pre-render gate."""
import json
import re
from pathlib import Path


POLICY = json.loads((Path(__file__).resolve().parents[1] / 'policy' / 'policy.json').read_text(encoding='utf-8'))

_WORD_BOARD_RE = re.compile(
    r'【(?:词义板|词义解释|词类活用板?|通假字板?|古今异义板?|一字多义板?|使动用法板?|意动用法板?)\s*[：:]([^】]*)】'
)
_MARKER_STRIP_RE = re.compile(r'【[^】]*】|〔[^〕]*〕|\[[^\[\]]*\](?!\()')
_INLINE_PINYIN_PAREN_RE = re.compile(
    r"[（(]\s*[a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ'’\s/·,，、]+\s*[）)]"
)


def strip_inline_pinyin(text):
    """Remove parenthesized inline pinyin annotations while preserving Chinese text."""
    return _INLINE_PINYIN_PAREN_RE.sub('', str(text or ''))


def body_text(slide):
    return slide.get('original') or '\r'.join(slide.get('paragraphs') or []) or slide.get('text', '')


def compact(text):
    return re.sub(r'\s+', '', text or '')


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
    # 1) Explicitly quoted as an individual term in spoken script: 「何许人」 / “鄙” / ‘衣’
    if re.search(rf'[「『“‘"]{w}[」』”’"]', spoken):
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


def content_errors(plan, source=''):
    errors = []
    allowed = authorized_headwords(source)
    shown_passages = explicit_shown_passages(source)
    shown_norm = [_norm_quote_cjk(p) for p in shown_passages if _norm_quote_cjk(p)]
    presented = set()
    frames = {}
    explicit = {compact(match) for match in re.findall(r'【高亮\s*「([^」]+)」\s*】', source or '')}
    fulltext = next((body_text(slide) for slide in plan.get('slides', []) if slide.get('type') == 'fulltext'), '')
    reading_pages = []
    reading_has_mark = False
    board_cap = int(POLICY.get('definition_policy', {}).get('board_capacity_max', 5))
    max_new_defs = int(POLICY.get('definition_policy', {}).get('max_new_per_slide', 1))
    app_bottom_max = int(POLICY.get('highlight_policy', {}).get('appreciation_bottom_board_max_chars', 120))

    prev_split_orig = None
    prev_split_heads = []

    for page, slide in enumerate(plan.get('slides', []), 1):
        kind = slide.get('type')
        text = body_text(slide) or (fulltext if kind == 'reading' else '')
        if kind != 'study_split':
            prev_split_orig = None
            prev_split_heads = []

        if kind == 'reading' and any(slide.get(k) for k in ('board', 'focus_note', 'sequence_cards')):
            errors.append(f'P{page:02d} 通读页不能挂底板，须保留全文出处')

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

        if kind == 'study_split':
            heads = [definition_headword(item) for item in slide.get('definitions', []) if definition_headword(item)]
            if POLICY.get('definition_policy', {}).get('forbid_empty_split_definitions', True) and not slide.get('syntax') and not heads:
                errors.append(
                    f'P{page:02d} 分栏讲词页右栏词义板为空，禁止出现无词义的分栏页；语段引入或整句串讲请改用 study_wide'
                )
            presented.update(heads)
            notes_txt = slide.get('notes', '') or ''
            if source:
                for word in heads:
                    in_board = bool(allowed and (word in allowed or any(a in word for a in allowed if a)))
                    if not in_board and not is_spoken_explained(word, source, notes_txt, text):
                        errors.append(f'P{page:02d} 未授权词义「{word}」既不在原稿【词义板】内，也未在口播释词中出现')
            if len(heads) > board_cap:
                errors.append(
                    f'P{page:02d} 右栏单板叠加词义达 {len(heads)} 条（上限 {board_cap} 条），请满 4～5 条后翻板清空重排并同步重置左栏标红'
                )
            cur_orig = compact(text)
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

        if kind not in POLICY['highlight_policy']['page_types']:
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
        if intro and (spans or decorative or slide.get('red')):
            errors.append(f'P{page:02d} 通读总述引出页必须无刷条、无花字')
        # Closing bottom boards on short appreciation pages keep original text clean;
        # note: section sub-heading tags (theme_tag / title_note) accompany evidence slides and are NOT closing bottom boards.
        closing_board = kind == 'appreciation' and any(
            slide.get(key) for key in ('board', 'focus_note', 'sequence_cards')
        )
        if closing_board and any(compact(text[start:end]) not in explicit for start, end in spans):
            errors.append(f'P{page:02d} 特点品读收束页原文须保持干净，除非原稿明确标注对应高亮句')
        meaningful = {index for index, char in enumerate(text) if char.isalnum()}
        covered = {index for start, end in spans for index in range(start, end)} & meaningful
        ratio = len(covered) / len(meaningful) if meaningful else 0.0
        if ratio >= POLICY['highlight_policy']['max_unapproved_coverage']:
            unauthorized = [text[start:end] for start, end in spans if compact(text[start:end]) not in explicit]
            if unauthorized:
                errors.append(f'P{page:02d} 全文高亮覆盖 {ratio:.1%}（≥85%），原稿未明确给出对应全句【高亮「...」】')

    if reading_pages and not reading_has_mark and _reading_section_requires_marks(source):
        errors.append('古文通读原稿含框选/高亮指令，但所有 reading 页均无标注，请按句拆页添加 focus/highlight/marks 或使用 reading_chain/steps')
    if allowed:
        missing = [w for w in sorted(allowed) if w not in presented and not any(w in p for p in presented if p)]
        if missing:
            errors.append('遗漏原稿【词义板】词条：' + '、'.join(missing))
    return errors
