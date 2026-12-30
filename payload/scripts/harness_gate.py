"""Harness pre-render gate: strict anti-fabrication + coverage audit for classical-ppt-simple.

Hard errors block rendering whenever the plan breaks core manuscript fidelity:
  1) Leaked 【】 production markers in speaker notes;
  2) Dropped recording sentences (neither in notes nor explained in disposition.excluded_sentences);
  3) Fabricated or rewritten speaker notes not grounded verbatim in the recording/transcript
     (works BOTH with --recording and with --transcript alone!);
  4) Fabricated callouts / structure labels / boards / prompt Q&A / translations not requested
     by the manuscript. Uncertain visual cues are flagged for review, never used to waive Q&A checks.
"""
from __future__ import annotations

from pathlib import Path
import argparse
import html
import json
import re
import sys
from lesson_policy import (
    POLICY,
    _has_multi_clause_notes,
    authorized_headwords,
    body_text,
    compact,
    content_errors,
    definition_headword,
    norm_cjk,
    norm_ws,
    passage_and_density_warnings,
    spoken_char_count,
)
from study_group import normalize_chinese_punctuation

SENTENCE_SPLIT_RE = re.compile(r'(?<=[。！？；])')
CLAUSE_SPLIT_RE = re.compile(r'[，。；！？、：—\-\n\r]+')
MARKER_RE = re.compile(r'【([^】]+)】|〔([^〕]+)〕|\[([^\[\]]+)\](?!\()')
PAGE_RE = re.compile(r'(?:[-—–]?\s*[0-9]+\s*[-—–]?|第\s*[0-9]+\s*页)')
SPEAKER_RE = re.compile(r'^(?:老师|教师|师|旁白|讲师|解说|配音员)\s*[：:]\s*')
STAGE_RE = re.compile(
    r'[（(]\s*(?:停顿?(?:\s*[0-9一二三四五六七八九十几.]+\s*秒)?|轻声|重读|慢读|稍停|'
    r'读作[^）)]*|读\s*[a-zA-ZüÜ\u00c0-\u024f\u0300-\u036f\s/·]+|注(?:意)?\s*[：:][^）)]*)\s*[）)]'
)
PINYIN_PAREN_RE = re.compile(r'[（(][a-zA-ZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ\s/·\'’]+[）)]')
CJK_ALNUM_RE = re.compile(r'[\u4e00-\u9fff0-9a-zA-Z]+')
CJK_TOKEN_RE = re.compile(r'[\u4e00-\u9fff]{2,}')

BOILERPLATE_MARKERS = {
    '标题页', '全文展示页', '环节页', '答案', '扇子专场', '扇子转场',
    '思考题页面', '互动', '交互', '环节名称',
}

CALLOUT_MARKER_KW = ('花字', '旁出', '结构', '出字', '关键词', '标出', '提示字', '脉络',
                     '提示', '重点', '标注', '字效')
BOARD_MARKER_KW = (
    '板', '板书', '卡', '人物', '道理', '主旨', '景物', '手法', '典故', '成语',
    '句式', '译文', '句译', '答案', '结论', '要点', '点题', '作用', '特点',
    '对比', '表格', '脉络', '清单', '备注', '释义标签',
    '总结', '归纳', '梳理', '出示', '展示', '屏幕', '画面', '批注', '背景', '简介',
    '作者', '词条', '释义', '解释', '思考', '问题', '名句', '赏析', '字词',
)
TRANSLATION_MARKER_KW = ('译文', '翻译', '句译', '释义框', '释义标签', '整句意思', '白话', '句意')
TABLE_MARKER_KW = ('表格', '对比表', '梳理表', '逐行出表', '复现表', '出表')

_GENERIC_FILLER_TOKENS = {
    '板子', '板书', '人物', '道理', '主旨', '景物', '手法', '特点', '作用',
    '总结', '概括', '结论', '要点', '点题', '内容', '认为', '意思', '表示',
    '形容', '比喻', '解释', '译文', '翻译', '思考', '提问', '问题', '答案',
    '提示', '结构', '花字', '标签', '示例', '如下',
}


def strip_pinyin_parens(text: str) -> str:
    """Strip voice-actor pronunciation hints like （kuài） / (shuò) when comparing loose text."""
    return PINYIN_PAREN_RE.sub('', text or '')


VISUAL_FINGERPRINT_KEYS = (
    'type', 'section', 'title', 'author', 'citation', 'original', 'paragraphs',
    'page_key', 'mode', 'color', 'focus', 'highlight', 'marks', 'red',
    'definitions', 'pinyin', 'syntax', 'translation', 'inline_notes',
    'callout', 'callouts', 'label', 'theme_tag', 'board', 'sequence_cards',
    'table', 'headers', 'rows', 'highlight_row', 'highlight_rows',
    'prompt_kind', 'prompt_title', 'question',
    'knowledge', 'takeaway', 'lower_label', 'title_note', 'focus_note',
    'hide_title', 'reserve_bottom', 'header', 'highlight_citation', 'show_lesson_title',
)


def visual_fingerprint(sl: dict) -> str:
    payload = {k: sl.get(k) for k in VISUAL_FINGERPRINT_KEYS if sl.get(k) not in (None, '', [], {})}
    return json.dumps(payload, ensure_ascii=False, sort_keys=True)


def split_recording_sentences(text: str) -> list[str]:
    """Extract ordered spoken sentences from a markdown/text recording script."""
    sentences = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith('#') or line.startswith('---') or line.startswith('>'):
            continue
        parts = [p.strip() for p in SENTENCE_SPLIT_RE.split(line) if p.strip()]
        merged = []
        for p in parts:
            if merged and re.fullmatch(r'[”’」』）)]+', p):
                merged[-1] += p
            else:
                merged.append(p)
        sentences.extend(merged)
    return sentences


def read_transcript_text(path: Path, marked: list[str] | None = None) -> str:
    suffix = path.suffix.lower()
    if suffix == '.pdf':
        try:
            import pymupdf as fitz
        except ImportError as exc:
            raise RuntimeError('读取 PDF 逐字稿需要安装 PyMuPDF (fitz)') from exc
        doc = fitz.open(str(path))
        try:
            pages = []
            for page in doc:
                pages.append(page.get_text('text'))
                if marked is None:
                    continue
                for block in page.get_text('dict', flags=0)['blocks']:
                    for line in block.get('lines', []):
                        for span in line['spans']:
                            rgb = span['color']
                            channels = (rgb >> 16, (rgb >> 8) & 255, rgb & 255)
                            if max(channels) - min(channels) > 24:
                                marked.append(span['text'])
                for ann in page.annots(types=[fitz.PDF_ANNOT_HIGHLIGHT]):
                    for i in range(0, len(ann.vertices), 4):
                        rect = fitz.Quad(ann.vertices[i:i+4]).rect
                        marked.append(page.get_textbox(rect))
            return '\n'.join(pages)
        finally:
            doc.close()
    if suffix == '.docx':
        from zipfile import ZipFile
        from xml.etree import ElementTree as ET
        with ZipFile(path) as zf:
            xml = ET.fromstring(zf.read('word/document.xml'))
        ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
        paras = []
        for p in xml.findall('.//w:p', ns):
            if marked is not None:
                chunk = []
                for run in p.findall('.//w:r', ns):
                    props = run.find('w:rPr', ns)
                    highlighted = False
                    if props is not None:
                        for tag, attr in (('highlight', 'val'), ('shd', 'fill'), ('color', 'val')):
                            el = props.find('w:' + tag, ns)
                            value = el.get('{' + ns['w'] + '}' + attr, '').lower() if el is not None else ''
                            if value not in ('', 'none', 'auto', 'ffffff', '000000', 'black', 'white'):
                                highlighted = True
                    if highlighted:
                        chunk.extend(x.text or '' for x in run.findall('.//w:t', ns))
                    elif chunk:
                        marked.append(''.join(chunk))
                        chunk.clear()
                if chunk:
                    marked.append(''.join(chunk))
            txt = ''.join(t.text or '' for t in p.findall('.//w:t', ns))
            if txt.strip():
                paras.append(txt)
        return '\n'.join(paras)
    return path.read_text(encoding='utf-8-sig')


def _plain_markup(text: str) -> str:
    text = html.unescape((text or '').replace('\u200b', ''))
    text = re.sub(r'<(title|script|style)\b[^>]*>.*?</\1\s*>', '', text, flags=re.I | re.S)
    text = re.sub(r'<(?:br\b[^>]*|/p\s*)>', '\n', text, flags=re.I)
    text = re.sub(r'</?[a-zA-Z][^>]*>', '', text)
    text = re.sub(r'!?\[([^\]]*)\]\([^\n)]*\)', r'\1', text)
    return re.sub(r'[*_~]+', '', text)


def _cut_post_lesson(text: str) -> str:
    return re.split(r'(?m)^\s*#*\s*(?:上集|中集|下集)?(?:课堂练习|课后练习)(?:\b|[：:])', text, maxsplit=1)[0]


def _spoken_lines(text: str, *, pdf_pages=False) -> str:
    main = _cut_post_lesson(_plain_markup(text))
    main = STAGE_RE.sub('', MARKER_RE.sub('', main))
    kept = []
    for raw in main.splitlines():
        line = SPEAKER_RE.sub('', raw.strip())
        if not line or (pdf_pages and PAGE_RE.fullmatch(line)):
            continue
        kept.append(line)
    return '\n'.join(kept)


def extract_transcript_spoken_text(text: str) -> str:
    """Strip 【】 cues, metadata headings, and post-lesson exercises to recover pure spoken text."""
    main_text = _spoken_lines(text, pdf_pages=True)
    kept = []
    for raw_line in main_text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith(('#', '---', '```')):
            continue
        if re.fullmatch(r'\|[\s\-:|]+\|', line):
            continue
        if re.match(r'^(?:级别|范围|时长|课时|字词（|目标|说明|备注)[：:]', line):
            continue
        if re.fullmatch(r'第[一二三四五六七八九十]+部分[：:\s].*', line):
            continue
        kept.append(line)
    return '\n'.join(kept)


def extract_all_raw_markers(text: str) -> list[str]:
    """Return every 【...】 cue in the main body (excluding post-lesson exercises)."""
    main_text = _cut_post_lesson(_plain_markup(text))
    return [m[m.lastindex].strip() for m in MARKER_RE.finditer(main_text) if m[m.lastindex].strip()]


def extract_transcript_markers(text: str) -> list[str]:
    """Extract non-boilerplate 【...】 production markers from the transcript."""
    markers = []
    for clean in extract_all_raw_markers(text):
        head = clean.split('：', 1)[0].split(':', 1)[0].strip()
        if head in BOILERPLATE_MARKERS or clean in BOILERPLATE_MARKERS:
            continue
        markers.append(clean)
    return markers


_META_TABLE_CELL_RE = re.compile(r'^(?:级别|范围|时长|课时|字词|目标|说明|备注|课题|篇名|作者)[：:]?$')


def _is_real_teaching_table(rows: list[list[str]]) -> bool:
    """Require >=2 rows and >=2 columns, excluding 1x1 framed quote/metadata boxes."""
    if not rows or len(rows) < 2:
        return False
    max_cols = max((len([c for c in r if str(c).strip()]) for r in rows), default=0)
    if max_cols < 2:
        return False
    first_col = [str(r[0]).strip() for r in rows if r and str(r[0]).strip()]
    if first_col and all(_META_TABLE_CELL_RE.fullmatch(c) for c in first_col):
        return False
    return True


def _lesson_body_slice(text: str) -> str:
    """Return transcript body between 【标题页】/【全文展示页】 and 课后练习 when present."""
    main = _cut_post_lesson(text or '')
    m = re.search(r'【(?:标题页|全文展示页)】', main)
    return main[m.start():] if m else main


def extract_transcript_tables(path: Path) -> list[dict]:
    """Extract genuine multi-row, multi-column teaching tables from transcript body (excluding 1x1 frames & pre-lesson headers)."""
    suffix = path.suffix.lower()
    tables = []
    try:
        if suffix == '.pdf':
            import pymupdf
            with pymupdf.open(str(path)) as doc:
                post_hit = False
                for page in doc:
                    page_txt = page.get_text('text') or ''
                    if re.search(r'(?:^|\n)\s*(?:上集|中集|下集)?课后练习\b', page_txt):
                        post_hit = True
                    if post_hit:
                        break
                    found = page.find_tables()
                    for t_obj in getattr(found, 'tables', []):
                        rows = [[(c or '').replace('\n', '').strip() for c in r] for r in t_obj.extract()]
                        rows = [r for r in rows if any(r)]
                        if _is_real_teaching_table(rows):
                            tables.append({'page': page.number + 1, 'rows': rows})
        elif suffix == '.docx':
            from read_source import docx_content
            paras, tbls = docx_content(path)
            start_idx = next(
                (i for i, (ptxt, _) in enumerate(paras) if '【标题页】' in ptxt or '【全文展示页】' in ptxt),
                0,
            )
            end_idx = next(
                (i for i, (ptxt, _) in enumerate(paras) if re.match(r'^\s*(?:上集|中集|下集)?课后练习\b', ptxt)),
                len(paras) + 1,
            )
            for t in tbls:
                after_m = re.fullmatch(r'p(\d+)', str(t.get('after_paragraph', '')))
                after_i = int(after_m.group(1)) if after_m else start_idx
                if after_i < start_idx or after_i >= end_idx:
                    continue
                rows = t.get('rows', [])
                if _is_real_teaching_table(rows):
                    tables.append(t)
        else:
            from read_source import extract_md_tables
            body = _lesson_body_slice(path.read_text(encoding='utf-8-sig'))
            for t in extract_md_tables(body.splitlines()):
                if _is_real_teaching_table(t.get('rows', [])):
                    tables.append(t)
    except Exception:
        pass
    return tables


def _marker_has_payload(mk: str) -> tuple[bool, str]:
    """Split a 【head：payload】 marker; also detect inline quoted payloads like 旁出花字“引出莲”."""
    if '：' in mk:
        _, payload = mk.split('：', 1)
        payload = payload.strip()
        if payload:
            return True, payload
    elif ':' in mk:
        _, payload = mk.split(':', 1)
        payload = payload.strip()
        if payload:
            return True, payload
    quoted = re.findall(r'[“「"]([^”」"]+)[”」"]', mk)
    if quoted:
        return True, ' '.join(quoted)
    return False, ''


def _content_tokens(text: str) -> list[str]:
    raw = ''.join(CJK_ALNUM_RE.findall(strip_pinyin_parens(text or '')))
    if not raw:
        return []
    toks = [t for t in CJK_TOKEN_RE.findall(strip_pinyin_parens(text or '')) if t not in _GENERIC_FILLER_TOKENS]
    if toks:
        return toks
    return [raw] if len(raw) >= 2 else []


def _text_grounded_in(candidate: str, reference_cjk: str, min_ratio: float = 0.5) -> bool:
    """Check whether a short label/callout/board text is genuinely grounded in reference_cjk."""
    cand_cjk = norm_cjk(candidate)
    if not cand_cjk:
        return True
    if cand_cjk in reference_cjk:
        return True
    # Also check bigrams/chunks for slight punctuation/separator differences (e.g. "雄伟壮阔 · 气象万千")
    toks = _content_tokens(candidate)
    if not toks:
        return cand_cjk in reference_cjk
    matched_chars = 0
    total_chars = 0
    for t in toks:
        total_chars += len(t)
        if t in reference_cjk:
            matched_chars += len(t)
        elif len(t) >= 4:
            # Check 2-char sliding windows for long compound phrases
            hit = sum(1 for k in range(len(t) - 1) if t[k:k + 2] in reference_cjk)
            if hit / (len(t) - 1) >= 0.7:
                matched_chars += len(t)
    return total_chars > 0 and (matched_chars / total_chars) >= min_ratio


def _theme_tag_grounded(tag: str, reference_cjk: str, min_ratio: float = 0.65) -> bool:
    """Check whether a concise theme_tag (including compound tags like '铺排与夸张' / '文章主旨') is grounded."""
    if _text_grounded_in(tag, reference_cjk, min_ratio=min_ratio):
        return True
    # Split compound tags joined by connectors (与/和/及/跟/、/·) so each conceptual piece is checked
    parts = [p.strip() for p in re.split(r'[与和及跟、·\s/+＋]+', tag or '') if norm_cjk(p)]
    if len(parts) >= 2:
        total = sum(len(norm_cjk(p)) for p in parts)
        matched = sum(len(norm_cjk(p)) for p in parts if _text_grounded_in(p, reference_cjk, min_ratio=min_ratio))
        if total > 0 and (matched / total) >= min_ratio:
            return True
    # For 4-char composite labels (e.g. '文章主旨' = '文章' + '主旨'), check clean 2-char halves
    c = norm_cjk(tag)
    if len(c) == 4 and c[:2] in reference_cjk and c[2:] in reference_cjk:
        return True
    return False


def _prompt_grounded(text: str, pool: str) -> bool:
    # A genuine opening clause must not mask a fabricated question or answer after it.
    text = re.sub(r'[【】〔〕\[\]]', '', text)
    return all(norm_cjk(clause) in pool for clause in CLAUSE_SPLIT_RE.split(text))


def _notes_slide_unmatched_clauses(notes: str, ref_cjk: str) -> list[str]:
    """Return clauses from slide notes that do NOT appear verbatim in reference spoken text."""
    full_cjk = norm_cjk(notes)
    if not full_cjk:
        return []
    if full_cjk in ref_cjk:
        return []
    bad = []
    checked_count = 0
    for raw_clause in CLAUSE_SPLIT_RE.split(notes):
        c_cjk = norm_cjk(raw_clause)
        if len(c_cjk) < 3:
            continue
        checked_count += 1
        if c_cjk not in ref_cjk:
            bad.append(raw_clause.strip())
    if checked_count == 0 and len(full_cjk) >= 3:
        # Whole note had only short fragments that collectively aren't in source
        bad.append(notes.strip())
    return bad


_NON_GENERIC_BOARD_MARKERS = (
    '问题板', '思考题', '词义板', '释义板', '通假字板', '词类活用板',
    '古今异义板', '一字多义板', '交互', '互动', '答案', '标题页', '环节页',
)


def _board_item_text(item) -> str:
    if isinstance(item, dict):
        return ' '.join(
            str(item[k]) for k in ('title', 'lead', 'keyword', 'label', 'text', 'desc', 'quote', 'body')
            if item.get(k)
        )
    return str(item)


def _is_generic_board_cue(mk: str) -> bool:
    if any(x in mk for x in _NON_GENERIC_BOARD_MARKERS):
        return False
    return any(k in mk for k in BOARD_MARKER_KW)


_LONG_PROSE_BOARD_KINDS = {'board', 'blue_dashed'}
_EXPLICIT_BOARD_MARKER_KW = ('人物板', '道理板', '主旨板', '清板书', '板书', '关系图', '座位图', '对比表', '表格', '序列卡', '卡片')


def _has_explicit_board_marker(markers: list[str]) -> bool:
    return any(any(k in marker for k in _EXPLICIT_BOARD_MARKER_KW) for marker in markers)


def check_plan(plan: dict, recording_path: Path | None = None, transcript_path: Path | None = None) -> tuple[list[str], list[str]]:
    """Return (errors, warnings) for a lesson_plan dict.

    Hard errors block on true manuscript-fidelity violations:
      1) Leaked 【】 markers in speaker notes;
      2) Dropped recording sentences (forward check);
      3) Fabricated / rewritten speaker notes not present in recording/transcript (reverse check);
      4) Fabricated callouts / structure labels / boards / prompt Q&A not requested by 【】 or
         absent from the transcript.
    """
    errors: list[str] = []
    warnings: list[str] = []
    slides = plan.get('slides', [])
    disposition = plan.get('disposition', {})

    # 1. Hard Gate: notes hygiene (no 【】 markers leaked into speaker notes)
    all_notes_raw = []
    for idx, sl in enumerate(slides, 1):
        notes = (sl.get('notes', '') or '').replace('\u200b', '')
        all_notes_raw.append(notes)
        if sl.get('type') not in POLICY['notes_policy']['required_except'] and not notes.strip():
            errors.append(f'P{idx:02d} 内容页空 notes，必须挂载本页对应口播')
        if '【' in notes or '】' in notes:
            errors.append(f'P{idx:02d} 备注残留制作标记【】：{notes[:40]}')
        elif MARKER_RE.search(notes):
            errors.append(f'P{idx:02d} 备注残留方括号制作标记：{notes[:40]}')

    concat_notes_norm = norm_ws(''.join(all_notes_raw))
    concat_notes_loose = norm_ws(strip_pinyin_parens(''.join(all_notes_raw)))
    concat_notes_cjk = norm_cjk(''.join(all_notes_raw))

    for path in (recording_path, transcript_path):
        if path and not path.is_file():
            errors.append(f'找不到提供的稿件：{path}')
    has_rec = bool(recording_path and recording_path.is_file())
    has_tr = bool(transcript_path and transcript_path.is_file())
    marked = []
    tr_text = read_transcript_text(transcript_path, marked) if has_tr else ''
    tr_spoken = extract_transcript_spoken_text(tr_text) if has_tr else ''
    errors.extend(content_errors(plan, _cut_post_lesson(tr_text)))
    rec_text = _spoken_lines(recording_path.read_text(encoding='utf-8-sig')) if has_rec else ''

    if not has_rec and not has_tr:
        warnings.append('未传入 --recording 或 --transcript，已跳过原稿防漏与防加戏硬门禁；正式出稿请务必传入原稿路径')

    # 2. Hard Gate: bidirectional spoken-notes fidelity (works with --recording OR --transcript alone!)
    ref_spoken_text = rec_text if has_rec else tr_spoken
    ref_label = '录音稿' if has_rec else '逐字稿'
    if has_rec or has_tr:
        ref_cjk = norm_cjk(ref_spoken_text)
        # 2a. Forward coverage check (recording or standalone-transcript sentences must not be silently dropped)
        if has_rec:
            rec_sents = split_recording_sentences(rec_text)
            excluded_sents = {
                norm_ws(item['text'] if isinstance(item, dict) else item): (item.get('reason', '') if isinstance(item, dict) else '')
                for item in disposition.get('excluded_sentences', [])
            }
            missing = []
            for s in rec_sents:
                sn = norm_ws(s)
                sn_loose = norm_ws(strip_pinyin_parens(s))
                sn_cjk = norm_cjk(s)
                if sn in concat_notes_norm or sn_loose in concat_notes_loose or (sn_cjk and sn_cjk in concat_notes_cjk):
                    continue
                if sn in excluded_sents or sn_loose in excluded_sents:
                    reason = excluded_sents.get(sn) or excluded_sents.get(sn_loose)
                    if not reason:
                        errors.append(f'录音稿排除句未填写理由：{s[:36]}')
                    continue
                missing.append(s)
            if missing:
                errors.append(f'录音稿有 {len(missing)} 句话无声丢失（既未进备注也未在 disposition.excluded_sentences 说明理由）：')
                for m in missing[:8]:
                    errors.append(f'  - 缺失句：{m[:60]}')
        elif has_tr:
            is_lesson_plan = any(sl.get('type') in ('cover', 'fulltext', 'summary') for sl in slides) or len(slides) >= 4
            if is_lesson_plan:
                tr_non_table = '\n'.join(
                    ln for ln in tr_spoken.splitlines()
                    if not (ln.strip().startswith('|') and ln.strip().endswith('|'))
                )
                tr_sents = split_recording_sentences(tr_non_table)
                screen_orig_cjk = '|'.join(
                    norm_cjk(body_text(sl))
                    for sl in slides
                    if sl.get('type') in ('fulltext', 'reading', 'study_wide', 'study_split', 'appreciation') and body_text(sl)
                )
                excluded_sents = {}
                excluded_cjk = {}
                for item in disposition.get('excluded_sentences', []):
                    raw_ex = item['text'] if isinstance(item, dict) else item
                    reason = item.get('reason', '') if isinstance(item, dict) else ''
                    excluded_sents[norm_ws(raw_ex)] = reason
                    excluded_cjk[norm_cjk(raw_ex)] = reason
                missing = []
                for s in tr_sents:
                    sn = norm_ws(s)
                    sn_loose = norm_ws(strip_pinyin_parens(s))
                    sn_cjk = norm_cjk(s)
                    if len(sn_cjk) < 2:
                        continue
                    if sn in concat_notes_norm or sn_loose in concat_notes_loose or sn_cjk in concat_notes_cjk:
                        continue
                    if screen_orig_cjk and sn_cjk in screen_orig_cjk:
                        continue
                    if sn in excluded_sents or sn_loose in excluded_sents or sn_cjk in excluded_cjk:
                        reason = excluded_sents.get(sn) or excluded_sents.get(sn_loose) or excluded_cjk.get(sn_cjk)
                        if not reason:
                            errors.append(f'逐字稿排除句未填写理由：{s[:36]}')
                        continue
                    missing.append(s)
                if missing:
                    errors.append(f'逐字稿有 {len(missing)} 句口播无声丢失（既未进备注也未在 disposition.excluded_sentences 说明理由）：')
                    for m in missing[:8]:
                        errors.append(f'  - 缺失句：{m[:60]}')

        # 2b. Reverse anti-fabrication check (NO invented / paraphrased speaker notes!)
        # Combine recording + transcript spoken text as allowed verbatim pool when both are given
        allowed_spoken_cjk = ref_cjk + ('|' + norm_cjk(tr_spoken) if (has_rec and has_tr) else '')
        fab_notes = []
        for idx, sl in enumerate(slides, 1):
            notes_txt = (sl.get('notes', '') or '').replace('\u200b', '')
            if not notes_txt.strip():
                continue
            unmatched = _notes_slide_unmatched_clauses(notes_txt, allowed_spoken_cjk)
            if unmatched:
                fab_notes.append((idx, sl.get('type', ''), unmatched))
        if fab_notes:
            errors.append(f'备注存在 {len(fab_notes)} 页未在{ref_label}原文中出现的内容（严禁擅自加戏、补过渡句或改写口播）：')
            for idx, stype, bad_clauses in fab_notes[:8]:
                errors.append(f'  - P{idx:02d} ({stype}) 稿外备注：{" / ".join(bad_clauses[:3])[:80]}')

        notes_pol = POLICY['notes_policy']
        exp_ratio = float(notes_pol['expansion_ratio_max'])
        exp_slack = int(notes_pol['expansion_slack_chars'])
        if has_rec and len(ref_cjk) >= 40 and len(concat_notes_cjk) > int(len(ref_cjk) * exp_ratio) + exp_slack:
            errors.append(
                f'整课备注总字数（{len(concat_notes_cjk)} 字）明显超过录音稿（{len(ref_cjk)} 字），疑似重复粘贴或擅自扩写口播'
            )

        # Gentle pacing reminder ONLY — encourage fine-grained video storyboard cuts without forcing artificial splits
        pac_pol = POLICY['pacing_policy']
        app_warn = int(pac_pol['appreciation_spoken_chars_warn'])
        app_multi_warn = int(pac_pol.get('appreciation_multi_sent_chars_warn', 45))
        split_warn = int(pac_pol['study_split_spoken_chars_warn'])
        wide_warn = int(pac_pol['study_wide_spoken_chars_warn'])
        wide_multi_warn = int(pac_pol.get('study_wide_multi_sent_chars_warn', 34))
        other_warn = int(pac_pol['other_spoken_chars_warn'])
        min_avg_slides = int(pac_pol.get('min_slides_for_avg_check', 12))
        avg_warn = float(pac_pol['avg_spoken_chars_warn'])
        content_lens = []
        for idx, sl in enumerate(slides, 1):
            stype = sl.get('type')
            notes_txt = sl.get('notes', '') or ''
            slen = spoken_char_count(notes_txt)
            if stype not in notes_pol['required_except'] and slen > 0:
                content_lens.append(slen)
            if stype not in ('cover', 'fulltext', 'summary', 'section') and not sl.get('merge_reason'):
                n_sents = len(split_recording_sentences(notes_txt))
                if stype == 'appreciation' and (slen > app_warn or (n_sents >= 3 and slen > app_multi_warn)):
                    warnings.append(
                        f'P{idx:02d} (appreciation) 单页口播 {slen} 字（{n_sents} 句）：请检查口播中间是否有视线落点切换（如追刷第二处原句、抠句内词眼标红、或转入收束）；若属同一原句的顺承短评可保留同页，切勿为拆页把解释口播塞进泛用框'
                    )
                elif stype == 'study_split' and n_sents >= 2 and slen > split_warn:
                    warnings.append(
                        f'P{idx:02d} (study_split) 讲词页单页口播达 {slen} 字（{n_sents} 句），请核对是否把整句串讲/翻译混入了讲词页'
                    )
                elif stype == 'study_wide' and (slen > wide_warn or (n_sents >= 2 and slen > wide_multi_warn)):
                    warnings.append(
                        f'P{idx:02d} (study_wide) 单页串讲口播 {slen} 字（{n_sents} 句）：建议按分号/句号/意群拆页并同步移动刷条'
                    )
                elif stype == 'reading' and plan.get('level') == 'L3' and sl.get('focus'):
                    if slen > 90 and n_sents >= 4:
                        warnings.append(
                            f'P{idx:02d} (reading) L3 静态虚线框单页口播达 {slen} 字（{n_sents} 句），画面停滞偏久；建议改用逐句刷条高亮（highlight/marks），同段黄色 3D 结构花字 label 保持不变'
                        )
                elif stype == 'reading' and plan.get('level') == 'L3' and (sl.get('marks') or sl.get('highlight')):
                    if slen > other_warn or n_sents >= 3:
                        warnings.append(
                            f'P{idx:02d} (reading) 逐句高亮单页口播达 {slen} 字（{n_sents} 句），可按句进一步拆分刷条（同段 label 保持不变）'
                        )
                elif stype not in ('appreciation', 'study_split', 'study_wide') and (slen > other_warn or n_sents >= 3):
                    est_sec = round(slen / 4.5)
                    warnings.append(
                        f'P{idx:02d} ({stype}) 单页口播达 {slen} 字（{n_sents} 句，约 {est_sec} 秒），建议检查是否可按视觉落点拆细'
                    )
                marks_raw = sl.get('marks') or []
                if stype in ('reading', 'study_wide') and len(marks_raw) >= 2 and _has_multi_clause_notes(notes_txt):
                    color_counts = {}
                    for mark in marks_raw:
                        mode = mark.get('mode', 'brush') if isinstance(mark, dict) else 'brush'
                        color = mark.get('color', 'orange') if isinstance(mark, dict) else 'orange'
                        if mode == 'brush':
                            color_counts[color] = color_counts.get(color, 0) + 1
                    if max(color_counts.values(), default=0) >= 2:
                        warnings.append(
                            f'P{idx:02d} ({stype}) 单页同时刷了多处同色高亮且口播含多分句，若口播系按句依次推进建议用 steps 逐句落刷（确需同屏呼应可忽略）'
                        )
        if len(content_lens) >= min_avg_slides:
            avg_c = sum(content_lens) / len(content_lens)
            if avg_c > avg_warn:
                warnings.append(
                    f'整课分镜粒度偏粗：内容页平均每页口播 {avg_c:.1f} 字（定稿基准均值约 20～25 字），请检查宽板串讲、品读证据与收束胶囊是否可按动作拆细'
                )

    # 2c. Hard Gate: consecutive visually identical slides (notes differ, visual identical -> BLOCK)
    prev_fp = None
    for idx, sl in enumerate(slides, 1):
        stype = sl.get('type')
        fp = visual_fingerprint(sl)
        if prev_fp is not None and fp == prev_fp and stype not in ('cover', 'section'):
            errors.append(
                f'P{idx-1:02d} → P{idx:02d} ({stype}) 画面配置完全相同（仅备注不同），违背视觉焦点驱动切页原则：'
                f'严禁无视觉变化强行翻页，请合并为同一页（严禁为切页凭空新增花字或板书）'
            )
        prev_fp = fp

    # 2d. Soft Reminders: passage length sanity & brush density (delegated to lesson_policy)
    tr_show_cjk = ''
    explicit_hl: set[str] = set()
    if has_tr:
        show_mks = [mk for mk in extract_transcript_markers(tr_text) if any(k in mk for k in ('出示', '展示', '呈现'))]
        tr_show_cjk = norm_cjk(' '.join(show_mks))
        explicit_hl = {
            compact(normalize_chinese_punctuation(match))
            for match in re.findall(r'【高亮\s*「([^」]+)」\s*】', _cut_post_lesson(tr_text))
        }
    warnings.extend(passage_and_density_warnings(plan, tr_show_cjk=tr_show_cjk, explicit_highlights=explicit_hl))

    # 2e. Pedagogical soft reminders: unidirectional study loop & Section 3 visual distinction
    if POLICY.get('pedagogy_policy', {}).get('warn_study_loop_thrash', True):
        passage_seq: dict[str, list[str]] = {}
        passage_warned: set[str] = set()
        for idx, sl in enumerate(slides, 1):
            stype = sl.get('type')
            if stype not in ('study_wide', 'study_split'):
                continue
            pkey = norm_cjk(sl.get('original', ''))
            if not pkey:
                continue
            seq = passage_seq.setdefault(pkey, [])
            if not seq or seq[-1] != stype:
                seq.append(stype)
            if (
                len(seq) >= 3
                and pkey not in passage_warned
                and any(seq[i] == 'study_split' and seq[i + 1] == 'study_wide' and seq[i + 2] == 'study_split' for i in range(len(seq) - 2))
            ):
                passage_warned.add(pkey)
                warnings.append(
                    f'P{idx:02d} (study_split) 同一语段在宽板与分栏之间往返切屏（建议单向闭环：宽板亮底 → 连续分栏逐词叠加 → 宽板串讲收束）'
                )

    # 2e-bis. Every definition study_split slide MUST have a left-panel highlight/marks brush
    for idx, sl in enumerate(slides, 1):
        if sl.get('type') != 'study_split' or sl.get('syntax'):
            continue
        if sl.get('definitions') and not (sl.get('highlight') or sl.get('marks')):
            errors.append(
                f'P{idx:02d} (study_split) 词义解释页缺少左侧原文高亮刷条：'
                f'讲字词页必须同时具备「当前词标红 + 所在分句高亮刷条（highlight/marks）」，严禁只标红不出高亮条'
            )

    app_marked_slides = []
    app_has_distinct_visual = False
    for sl in slides:
        stype = sl.get('type')
        if stype == 'appreciation':
            raw_m = sl.get('marks') or ([sl['highlight']] if sl.get('highlight') else [])
            if raw_m:
                app_marked_slides.append(sl)
                if any(isinstance(m, dict) and m.get('mode') == 'frame' for m in raw_m):
                    app_has_distinct_visual = True
            tt = sl.get('theme_tag')
            _distinct_tag_styles = (
                'point_tag', 'item36', 'focus_note', 'note_tag', 'item06',
                'viewpoint_dashed', 'card_dashed',
                'l1_orange_outline', 'l1_blue_outline', 'l1_green_outline', 'l1_orange', 'l1_blue',
            )
            if isinstance(tt, dict) and tt.get('style') in _distinct_tag_styles:
                app_has_distinct_visual = True
            elif isinstance(tt, list) and any(isinstance(x, dict) and x.get('style') in _distinct_tag_styles for x in tt):
                app_has_distinct_visual = True
        elif stype == 'table':
            app_has_distinct_visual = True
        elif stype == 'board' and isinstance(sl.get('board'), dict) and sl['board'].get('kind') in (
            'character', 'badges', 'circle_badges', 'badge', 'numbered_list', 'numbered', 'points_card'
        ):
            app_has_distinct_visual = True
    if len(app_marked_slides) >= 2 and not app_has_distinct_visual:
        all_orange = True
        for sl in app_marked_slides:
            def_col = sl.get('color') or 'orange'
            raw_m = sl.get('marks') or ([sl['highlight']] if sl.get('highlight') else [])
            for m in raw_m:
                col = (m.get('color') or def_col) if isinstance(m, dict) else def_col
                if col != 'orange':
                    all_orange = False
                    break
            if not all_orange:
                break
        if all_orange:
            warnings.append('第三环节连续品读页全部使用默认橙黄刷条且未见观点卡/胶囊卡/圆形徽章/对比表，建议改用 blue/green 刷条或配合第三环节专属组件以区分第二环节')

    # 2f. L3 reading structure-chunk gate & reading_intro placement gate
    pac_pol_r = POLICY.get('pacing_policy', {})
    l3_typ = pac_pol_r.get('l3_reading_typical_pages', [3, 5])
    l3_typ_lo = int(l3_typ[0]) if isinstance(l3_typ, (list, tuple)) and len(l3_typ) >= 1 else 3
    l3_typ_hi = int(l3_typ[1]) if isinstance(l3_typ, (list, tuple)) and len(l3_typ) >= 2 else 5
    l3_focus_warn = int(pac_pol_r.get('l3_reading_focus_pages_warn', max(6, l3_typ_hi + 1)))
    l3_focus_err = int(pac_pol_r.get('l3_reading_focus_pages_error', 9))
    l3_unlabeled_err = int(pac_pol_r.get('l3_reading_unlabeled_focus_error', 2))

    reading_indices = [i for i, sl in enumerate(slides, 1) if sl.get('type') == 'reading']
    if reading_indices:
        first_reading_page = reading_indices[0]
        for i in reading_indices:
            if slides[i - 1].get('reading_intro') and i != first_reading_page:
                errors.append(
                    f'P{i:02d} (reading) 严禁将 reading_intro: true 放在非首张通读页（首张通读页为 P{first_reading_page:02d}）；'
                    f'通读中后段或结语不得用 reading_intro 占位'
                )
        if plan.get('level') == 'L3':
            l3_focus_pages = []
            l3_unlabeled_focus_pages = []
            for i in reading_indices:
                sl = slides[i - 1]
                if sl.get('reading_intro'):
                    continue
                if sl.get('focus'):
                    f_obj = sl['focus']
                    has_dashed_frame = not (isinstance(f_obj, dict) and f_obj.get('mode') == 'brush')
                else:
                    raw_marks = sl.get('marks') or ([sl['highlight']] if sl.get('highlight') else [])
                    if not raw_marks:
                        continue
                    has_dashed_frame = any(isinstance(m, dict) and m.get('mode') == 'frame' for m in raw_marks)
                if has_dashed_frame:
                    l3_focus_pages.append(i)
                    if not str(sl.get('label') or '').strip():
                        l3_unlabeled_focus_pages.append(i)
            if len(l3_focus_pages) >= l3_focus_err:
                errors.append(
                    f'L3 古文通读带 focus 虚线框页数达 {len(l3_focus_pages)} 页（基线 {l3_typ_lo}～{l3_typ_hi} 页，硬上限 <{l3_focus_err} 页）：'
                    f'严禁逐句跳画虚线框；请归并为 3～5 个结构大块（每大块 1 页，严禁同一画面拆成多页只换备注）'
                )
            elif len(l3_focus_pages) > l3_focus_warn:
                warnings.append(
                    f'L3 古文通读带 focus 虚线框页数达 {len(l3_focus_pages)} 页（基线 {l3_typ_lo}～{l3_typ_hi} 页，预警线 >{l3_focus_warn} 页），'
                    f'建议归并为 3～5 个结构大块'
                )
            if len(l3_unlabeled_focus_pages) >= l3_unlabeled_err:
                pages_str = '、'.join(f'P{p:02d}' for p in l3_unlabeled_focus_pages[:8])
                errors.append(
                    f'L3 古文通读有 {len(l3_unlabeled_focus_pages)} 页带虚线框但缺少黄色 3D label（裸虚线框：{pages_str}，上限 <{l3_unlabeled_err} 页），'
                    f'请为结构大块补配简洁 label 或合并回同块'
                )

    # 3. Hard Gate + Reminders against transcript 【】 cues (anti-fabrication for callouts/boards/Q&A/translations)
    if has_tr:
        raw_markers = extract_all_raw_markers(tr_text)
        markers = extract_transcript_markers(tr_text)
        main = _cut_post_lesson(_plain_markup(tr_text))
        marked = [m.strip() for m in marked if m.strip() and m.strip() in main]
        alternate = [m[m.lastindex] for m in MARKER_RE.finditer(main) if m.lastindex != 1]
        marked.extend(alternate)
        marked_cjk = norm_cjk(' '.join(marked))
        all_markers_cjk = norm_cjk(' '.join(raw_markers))
        tr_all_cjk = '|'.join((norm_cjk(main), norm_cjk(tr_spoken), all_markers_cjk, marked_cjk))
        # An untagged PDF may have flattened colour cues. Only visual provenance is
        # uncertain; never downgrade notes, recording omissions or invented Q&A.
        ambiguous = (bool(marked)
                     or (transcript_path.suffix.lower() in ('.pdf', '.docx') and len(markers) <= 1))

        # Partition 【】 cues into callout-authorizing vs board-authorizing cues
        callout_specific_payloads: list[str] = []
        callout_generic_slots = 0
        board_specific_payloads: list[str] = []
        board_generic_slots = 0
        has_translation_cue = False
        has_table_cue = False
        src_tables = extract_transcript_tables(transcript_path)

        for mk in raw_markers:
            has_pay, pay = _marker_has_payload(mk)
            if any(k in mk for k in CALLOUT_MARKER_KW):
                if has_pay:
                    callout_specific_payloads.append(pay)
                else:
                    callout_generic_slots += 1
            if any(k in mk for k in BOARD_MARKER_KW):
                if has_pay:
                    board_specific_payloads.append(pay)
                elif _is_generic_board_cue(mk):
                    board_generic_slots += 1
            if any(k in mk for k in TRANSLATION_MARKER_KW):
                has_translation_cue = True
            if any(k in mk for k in TABLE_MARKER_KW):
                has_table_cue = True

        callout_payload_cjk = norm_cjk(' '.join(callout_specific_payloads + marked))
        board_payload_cjk = norm_cjk(' '.join(board_specific_payloads + marked))
        has_explicit_board_marker = _has_explicit_board_marker(raw_markers)
        # A generic board cue without payload can authorize boards whose text comes from the transcript
        used_generic_callouts: set[str] = set()
        unplanned_callouts: set[str] = set()
        warned_extra_callouts: set[str] = set()
        warned_long_boards: set[str] = set()
        # Each slot represents a board, not the number of progressive reveals on it.
        generic_boards: list[tuple[int, str, str, str]] = []
        unplanned_sec3_boards: list[tuple[int, str, str, str]] = []

        fab_callouts = []
        fab_theme_tags = []
        fab_boards = []
        fab_prompts = []
        fab_translations = []
        fab_tables = []
        fab_takeaways = []
        bad_reading_types = []
        cur_section = ''

        cal_pol = POLICY['callout_policy']
        fid_pol = POLICY.get('fidelity_policy', {})
        read_lbl_max = int(cal_pol['reading_label_max_chars'])
        max_co_chars = int(cal_pol['max_spoken_callout_chars'])
        max_co_extracted = int(cal_pol['max_spoken_extracted_callouts'])
        enforce_co_cap = bool(fid_pol.get('enforce_unplanned_callout_cap', True))
        max_sec3_boards = int(fid_pol.get('max_unplanned_sec3_boards', 1))
        min_ground = float(fid_pol.get('min_unplanned_grounding_ratio', 0.70))
        min_takeaway_ground = float(fid_pol.get('min_summary_takeaway_grounding_ratio', 0.65))
        min_theme_ground = float(fid_pol.get('min_theme_tag_grounding_ratio', 0.65))
        max_theme_chars = int(fid_pol.get('max_theme_tag_chars', 16))

        for idx, sl in enumerate(slides, 1):
            stype = sl.get('type', '')
            if stype == 'section':
                cur_section = str(sl.get('title', '') or '').strip()
            elif sl.get('section'):
                cur_section = str(sl.get('section', '') or '').strip()
            eff_section = str(sl.get('section') or cur_section or '').strip()
            in_third_sec = bool(eff_section) and eff_section not in ('古文通读', '语段研读', '总结与收获')

            # 3a. Callouts & reading structure labels
            if sl.get('label'):
                lb = str(sl['label']).strip()
                if lb:
                    if callout_payload_cjk and _text_grounded_in(lb, callout_payload_cjk, min_ratio=0.5):
                        pass
                    elif all_markers_cjk and _text_grounded_in(lb, all_markers_cjk, min_ratio=0.55):
                        pass
                    elif stype == 'reading' and len(norm_cjk(lb)) <= read_lbl_max and _text_grounded_in(lb, tr_all_cjk, min_ratio=0.5):
                        pass
                    else:
                        fab_callouts.append((idx, stype, lb))

            raw_co = sl.get('callouts') or sl.get('callout')
            co_texts = []
            if raw_co:
                for it in (raw_co if isinstance(raw_co, list) else [raw_co]):
                    co_texts.append(it if isinstance(it, str) else str(it.get('text', '')))
            for ct in co_texts:
                ct = ct.strip()
                if not ct:
                    continue
                if callout_payload_cjk and _text_grounded_in(ct, callout_payload_cjk, min_ratio=0.5):
                    continue
                if all_markers_cjk and _text_grounded_in(ct, all_markers_cjk, min_ratio=0.55):
                    continue
                ct_key = norm_cjk(ct)
                if ct_key and len(ct_key) <= max_co_chars and _text_grounded_in(ct, tr_all_cjk, min_ratio=min_ground):
                    if ct_key in used_generic_callouts or len(used_generic_callouts) < callout_generic_slots:
                        used_generic_callouts.add(ct_key)
                        continue
                    if ct_key in unplanned_callouts or len(unplanned_callouts) < max_co_extracted:
                        unplanned_callouts.add(ct_key)
                        continue
                    if enforce_co_cap:
                        fab_callouts.append((idx, stype, f'{ct}（超出计划外口播提炼上限 {max_co_extracted} 个）'))
                        continue
                    if ct_key not in warned_extra_callouts:
                        warned_extra_callouts.add(ct_key)
                        warnings.append(f'P{idx:02d} ({stype}) 口播提炼短花字「{ct}」超过 {max_co_extracted} 个建议上限，请确认确有必要')
                    continue
                fab_callouts.append((idx, stype, ct))

            # 3a-tag. Theme tags / viewpoint cards must be grounded in transcript
            raw_tt = sl.get('theme_tag')
            if raw_tt:
                tt_items = raw_tt if isinstance(raw_tt, list) else [raw_tt]
                for item in tt_items:
                    t_raw = item.strip() if isinstance(item, str) else str(item.get('text', '') if isinstance(item, dict) else '').strip()
                    if not t_raw:
                        continue
                    if callout_payload_cjk and _text_grounded_in(t_raw, callout_payload_cjk, min_ratio=0.5):
                        continue
                    if all_markers_cjk and _text_grounded_in(t_raw, all_markers_cjk, min_ratio=0.55):
                        continue
                    t_core = re.sub(
                        r'^(?:写法|特点|要点|角度|方面|层面|品质|形象|第)?[一二三四五六七八九十0-9]+[：:、.\s]*',
                        '',
                        t_raw,
                    ).strip() or t_raw
                    if len(norm_cjk(t_raw)) > max_theme_chars or not _theme_tag_grounded(t_core, tr_all_cjk, min_ratio=min_theme_ground):
                        fab_theme_tags.append((idx, stype, t_raw))

            # 3b. Boards / focus_note / title_note / sequence_cards
            board_entries = []
            if sl.get('focus_note'):
                board_entries.append(('focus_note', '', str(sl['focus_note']), []))
            if sl.get('title_note'):
                tn = sl['title_note']
                board_entries.append(('title_note', '', tn if isinstance(tn, str) else str(tn.get('text', '')), []))
            if sl.get('sequence_cards'):
                sc_list = sl['sequence_cards'] if isinstance(sl['sequence_cards'], list) else [sl['sequence_cards']]
                sc_subs = []
                for c in sc_list:
                    if isinstance(c, dict):
                        if c.get('title'):
                            sc_subs.append(str(c['title']))
                        sc_subs.extend(str(x) for x in c.get('items', []) if str(x).strip())
                board_entries.append(('sequence_cards', '', ' '.join(sc_subs), sc_subs))
            if sl.get('board'):
                b_list = sl['board'] if isinstance(sl['board'], list) else [sl['board']]
                for b in b_list:
                    if not isinstance(b, dict):
                        continue
                    kind = b.get('kind', 'board')
                    parts = [
                        str(b.get(k, ''))
                        for k in ('title', 'name', 'text', 'allusion', 'meaning', 'story', 'moral', 'body', 'question', 'footer')
                        if b.get(k)
                    ]
                    sub_items = [
                        str(b.get(k, '')).strip()
                        for k in ('text', 'allusion', 'meaning', 'story', 'moral', 'body', 'question', 'footer')
                        if str(b.get(k, '')).strip()
                    ]
                    if b.get('items'):
                        it_txts = [_board_item_text(x).strip() for x in b['items'] if _board_item_text(x).strip()]
                        parts.extend(it_txts)
                        sub_items.extend(it_txts)
                    if b.get('slots'):
                        slot_texts = [_board_item_text(x).strip() for x in b['slots'] if _board_item_text(x).strip()]
                        parts.extend(t for t in slot_texts if t not in parts)
                        sub_items.extend(t for t in slot_texts if t not in sub_items)
                    theme = norm_cjk(str(b.get('name') or b.get('title') or b.get('label') or ''))
                    board_entries.append((kind, theme, ' '.join(parts), sub_items))

            for bkind, theme, btxt, sub_items in board_entries:
                btxt = btxt.strip()
                if not btxt:
                    continue
                # Check against specific board 【】 payloads first
                if board_payload_cjk and _text_grounded_in(btxt, board_payload_cjk, min_ratio=0.45):
                    continue
                # Also allow if explicitly written inside any 【】 marker (e.g. 【清板书：...】 rendered as sequence_cards)
                if all_markers_cjk and _text_grounded_in(btxt, all_markers_cjk, min_ratio=0.55):
                    continue
                # Per-item grounding helper so real items cannot mask a fabricated item/slot/footer
                def _all_subitems_grounded(items_list: list[str], ratio: float) -> bool:
                    for sub in items_list:
                        if len(norm_cjk(sub)) >= 2 and not _text_grounded_in(sub, tr_all_cjk, min_ratio=ratio):
                            return False
                    return True
                # Lightweight title_note / focus_note grounded in manuscript spoken text is allowed across sections
                if bkind in ('title_note', 'focus_note') and _text_grounded_in(btxt, tr_all_cjk, min_ratio=min_ground):
                    content = norm_cjk(btxt)
                    if len(content) > 28 and not has_explicit_board_marker and content not in warned_long_boards:
                        warned_long_boards.add(content)
                        warnings.append(f'P{idx:02d} ({stype}) 说明签较长（{len(content)} 字），建议精简为短句或直接留作口播')
                    continue
                # Allow if transcript has generic 【出人物板】/【出道理板】 cues AND board text is grounded in transcript
                if board_generic_slots > 0 and _text_grounded_in(btxt, tr_all_cjk, min_ratio=min_ground) and _all_subitems_grounded(sub_items, min_ground):
                    content = norm_cjk(btxt)
                    state = (idx, bkind, theme, content)
                    matched_generic = False
                    for slot, (page, kind, topic, previous) in enumerate(generic_boards):
                        if kind != bkind or theme != topic:
                            continue
                        if previous == content or (page == idx - 1 and (theme or content.startswith(previous))):
                            generic_boards[slot] = state
                            matched_generic = True
                            break
                    if matched_generic:
                        continue
                    if len(generic_boards) < board_generic_slots:
                        generic_boards.append(state)
                        continue
                # Third section (品读/主题辨析): up to max_sec3_boards (default 1) closing board group grounded in manuscript
                if in_third_sec and _text_grounded_in(btxt, tr_all_cjk, min_ratio=min_ground) and _all_subitems_grounded(sub_items, min_ground):
                    content = norm_cjk(btxt)
                    state = (idx, bkind, theme, content)
                    matched_sec3 = False
                    for slot, (page, kind, topic, previous) in enumerate(unplanned_sec3_boards):
                        if kind != bkind or theme != topic:
                            continue
                        if previous == content or (page == idx - 1 and (theme or content.startswith(previous) or previous.startswith(content))):
                            unplanned_sec3_boards[slot] = state
                            matched_sec3 = True
                            break
                    if matched_sec3 or len(unplanned_sec3_boards) < max_sec3_boards:
                        if not matched_sec3:
                            unplanned_sec3_boards.append(state)
                        if (bkind in _LONG_PROSE_BOARD_KINDS and len(content) > 25
                                and not has_explicit_board_marker and content not in warned_long_boards):
                            warned_long_boards.add(content)
                            warnings.append(
                                f'P{idx:02d} ({stype}/{bkind}) 第三环节使用了较长泛用文本框（{len(content)} 字），'
                                f'请确认确属主旨/哲理收束；若只是普通分析口播，建议留在原文页用刷条/追刷/句内标红推进，人物归纳优先用 character 胶囊、对照优先用 table'
                            )
                        continue
                fab_boards.append((idx, stype, bkind, btxt[:50]))

            # 3c. Sentence translation boxes (must come from transcript, and only when requested)
            if sl.get('translation'):
                tt = sl['translation'] if isinstance(sl['translation'], str) else str(sl['translation'].get('text', ''))
                if not _text_grounded_in(tt, tr_all_cjk, min_ratio=0.55):
                    fab_translations.append((idx, stype, f'稿外译文「{tt[:40]}」'))
                elif not has_translation_cue and norm_cjk(tt) not in marked_cjk:
                    fab_translations.append((idx, stype, f'逐字稿【】未要求出句译框却添加了「{tt[:40]}」'))

            # 3d. Prompt question must be grounded in transcript (same-page prompt.answer is blocked by lesson_policy)
            if stype == 'prompt':
                q = str(sl.get('question', '') or '').strip()
                if q and not _prompt_grounded(q, tr_all_cjk):
                    fab_prompts.append((idx, '提问', q[:50]))

            # 3e-reading. 古文通读环节严禁误用 appreciation（否则错用 L1 P29 品读底页并丢失通读分级标注规则）
            in_reading_sec = (cur_section == '古文通读' or str(sl.get('section', '')).strip() == '古文通读')
            if stype == 'appreciation' and in_reading_sec:
                bad_reading_types.append(idx)

            # 3e-pre. Tables: hard-blocked in 古文通读 without explicit cue; elsewhere require every data row grounded in manuscript
            if stype == 'table' or sl.get('table'):
                tbl_obj = sl.get('table') if isinstance(sl.get('table'), dict) else sl
                hdr = tbl_obj.get('headers') or (tbl_obj.get('rows')[0] if tbl_obj.get('rows') else [])
                preview = '｜'.join(str(x) for x in hdr[:3])[:36] if hdr else '表格'
                in_reading = (cur_section == '古文通读' or str(sl.get('section', '')).strip() == '古文通读')
                row_texts = []
                cell_parts = [str(x) for x in (tbl_obj.get('headers') or []) if str(x).strip()]
                for r in (tbl_obj.get('rows') or []):
                    if isinstance(r, list):
                        r_cells = [str(c).strip() for c in r if str(c).strip()]
                        cell_parts.extend(r_cells)
                        if r_cells:
                            row_texts.append(' '.join(r_cells))
                cells_txt = ' '.join(cell_parts)
                if in_reading and not has_table_cue and not src_tables:
                    fab_tables.append((idx, True, f'古文通读未要求出表却使用了表格「{preview}」（情节/结构脉络请改在 reading 页用黄色结构花字 label 配合原文高亮）'))
                elif not has_table_cue and not src_tables:
                    ungrounded_row = next(
                        (rt for rt in row_texts if len(norm_cjk(rt)) >= 2 and not _text_grounded_in(rt, tr_all_cjk, min_ratio=min_ground)),
                        None,
                    )
                    if ungrounded_row is not None:
                        fab_tables.append((idx, False, f'表格内容未在原稿中出现（数据行脱离逐字稿）：「{ungrounded_row[:36]}」'))
                    elif cells_txt and not _text_grounded_in(cells_txt, tr_all_cjk, min_ratio=0.65):
                        fab_tables.append((idx, False, f'表格内容未在原稿中出现：「{preview}」'))

            # 3e-summary. Summary takeaway must be grounded in transcript
            if stype == 'summary':
                tk = str(sl.get('takeaway', '') or '').strip()
                if tk and not _text_grounded_in(tk, tr_all_cjk, min_ratio=min_takeaway_ground):
                    fab_takeaways.append((idx, tk[:50]))

        if ambiguous:
            for idx, stype, ct in fab_callouts:
                warnings.append(f'P{idx:02d} ({stype}) 花字来源待核「{ct}」，请对照原稿颜色或方括号标记')
            for idx, stype, tt_txt in fab_theme_tags:
                warnings.append(f'P{idx:02d} ({stype}) 观点卡来源待核「{tt_txt}」，请对照原稿颜色或方括号标记')
            for idx, stype, kind, txt in fab_boards:
                warnings.append(f'P{idx:02d} ({stype}/{kind}) 板书来源待核「{txt}」，请对照原稿颜色或方括号标记')
            for idx, stype, msg in fab_translations:
                warnings.append(f'P{idx:02d} ({stype}) 句译来源待核，{msg}，请对照原稿颜色或方括号标记')
            for idx, hard_reading, msg in fab_tables:
                if not hard_reading:
                    warnings.append(f'P{idx:02d} (table) 表格来源待核，{msg}')
        if fab_callouts and not ambiguous:
            errors.append(f'发现 {len(fab_callouts)} 处违规花字/结构标签（稿外杜撰，或计划外口播提炼花字超过 {max_co_extracted} 个上限）：')
            for idx, stype, ct in fab_callouts[:10]:
                errors.append(f'  - P{idx:02d} ({stype}) 违规花字：「{ct}」')
        if fab_theme_tags and not ambiguous:
            errors.append(f'发现 {len(fab_theme_tags)} 处脱离逐字稿杜撰或过长的观点卡/主题标签（theme_tag）：')
            for idx, stype, tt_txt in fab_theme_tags[:10]:
                errors.append(f'  - P{idx:02d} ({stype}) 违规观点卡：「{tt_txt}」')
        if fab_boards and not ambiguous:
            errors.append(f'发现 {len(fab_boards)} 处逐字稿【】未要求或脱离原稿的额外板书（第三环节计划外收束板上限 {max_sec3_boards} 组，且每条须源于原稿）：')
            for idx, stype, bkind, btxt in fab_boards[:10]:
                errors.append(f'  - P{idx:02d} ({stype}/{bkind}) 违规板书：「{btxt}」')
        if fab_takeaways and not ambiguous:
            errors.append(f'发现 {len(fab_takeaways)} 处脱离逐字稿杜撰的总结页品读收获（takeaway）：')
            for idx, tk in fab_takeaways[:6]:
                errors.append(f'  - P{idx:02d} (summary) 稿外总结：「{tk}」')
        if fab_translations and not ambiguous:
            errors.append(f'发现 {len(fab_translations)} 处未经原稿要求的句译框：')
            for idx, stype, msg in fab_translations[:8]:
                errors.append(f'  - P{idx:02d} ({stype}) {msg}')
        if bad_reading_types:
            errors.append('古文通读环节严禁套用 appreciation 页型（会错用 P29 品读底页并丢失通读分级标注），请改用 type: "reading"：')
            for idx in bad_reading_types[:8]:
                errors.append(f'  - P{idx:02d} (appreciation) 位于古文通读环节')
        hard_tables = [(idx, msg) for idx, hard_reading, msg in fab_tables if hard_reading or not ambiguous]
        if hard_tables:
            errors.append(f'发现 {len(hard_tables)} 处未经原稿要求的表格页：')
            for idx, msg in hard_tables[:8]:
                errors.append(f'  - P{idx:02d} (table) {msg}')
        if fab_prompts:
            errors.append(f'发现 {len(fab_prompts)} 处逐字稿中不存在的提问/答案：')
            for idx, kind_lbl, txt in fab_prompts[:8]:
                errors.append(f'  - P{idx:02d} 稿外{kind_lbl}：「{txt}」')

        # 3e. Soft Reminders: ensure transcript 【】 cues & non-bracketed tables are not overlooked
        excluded_markers = {
            norm_ws(item['marker'] if isinstance(item, dict) else item): (item.get('reason', '') if isinstance(item, dict) else '')
            for item in disposition.get('excluded_markers', [])
        }
        all_defs, all_boards, all_callouts, all_tables = [], [], [], []
        has_red = has_marks = has_prompt = has_table = False
        for sl in slides:
            for d in sl.get('definitions', []):
                if isinstance(d, dict):
                    all_defs.append(str(d.get('text') or f"{d.get('word', '')}：{d.get('meaning', '')}"))
                else:
                    all_defs.append(str(d))
            if sl.get('board'):
                all_boards.append(json.dumps(sl['board'], ensure_ascii=False))
            if sl.get('sequence_cards'):
                all_boards.append(json.dumps(sl['sequence_cards'], ensure_ascii=False))
            if sl.get('label'):
                all_callouts.append(str(sl['label']))
            if sl.get('callout') or sl.get('callouts'):
                all_callouts.append(json.dumps(sl.get('callouts') or sl.get('callout'), ensure_ascii=False))
            if sl.get('type') == 'table' or sl.get('table'):
                has_table = True
                all_tables.append(json.dumps(sl.get('table') or sl.get('rows', []), ensure_ascii=False))
            if sl.get('red'):
                has_red = True
            if sl.get('marks') or sl.get('highlight') or sl.get('focus'):
                has_marks = True
            if sl.get('type') == 'prompt':
                has_prompt = True
        screen_blob = norm_ws(' '.join(all_defs + all_boards + all_callouts + all_tables))

        for mk in markers:
            mkn = norm_ws(mk)
            if mkn in excluded_markers:
                continue
            if any(k in mk for k in ('关系图', '座位图', '结构图', '示意图', '方位图', '地图', '复现')):
                warnings.append(f'原稿含图示指令【{mk}】：建议用原生组件/表格搭骨架或提醒人工补充微调')
            elif any(k in mk for k in ('词义板', '清板书', '人物板', '道理板', '人物品读板', '景物板')):
                payload = mk.split('：', 1)[1] if '：' in mk else (mk.split(':', 1)[1] if ':' in mk else '')
                tokens = [t for t in re.findall(r'[\u4e00-\u9fff]{2,}', payload) if t not in ('认为', '意思', '板子')]
                if tokens and not any(t in screen_blob for t in tokens):
                    warnings.append(f'逐字稿标记【{mk}】未检出完全同字面文本，请核对是否已漏掉对应板书')
            elif '圈画' in mk and not has_red:
                warnings.append(f'逐字稿含【{mk}】，但整课未见标红重点字')
            elif '高亮' in mk and not has_marks:
                warnings.append(f'逐字稿含【{mk}】，但整课未见刷条/框选')
            elif any(k in mk for k in ('思考题', '交互')) and not has_prompt:
                warnings.append(f'逐字稿含【{mk}】，但整课未见 prompt 页')

        if src_tables and not has_table:
            preview = '｜'.join(src_tables[0]['rows'][0][:3]) if src_tables[0].get('rows') else '表格'
            warnings.append(f'原稿检出 {len(src_tables)} 张表格（首表表头：{preview}），当前编排未使用原生 table 页型，建议核对是否补入')

    # 4. Hard Gate: summary headwords full recovery check
    taught_headwords = []
    for sl in slides:
        if sl.get('type') == 'study_split' and sl.get('header') != '释义':
            for d in sl.get('definitions', []):
                hw = definition_headword(d)
                if hw and len(hw) <= 4 and hw not in taught_headwords:
                    taught_headwords.append(hw)
    summary_slides = [sl for sl in slides if sl.get('type') == 'summary']
    if taught_headwords and summary_slides:
        last_sum = summary_slides[-1]
        if not last_sum.get('allow_partial_summary'):
            k = last_sum.get('knowledge', [])
            k_blob = norm_ws(strip_pinyin_parens('\n'.join(k) if isinstance(k, list) else str(k)))
            missing_hw = [hw for hw in taught_headwords if norm_ws(strip_pinyin_parens(hw)) not in k_blob]
            if missing_hw:
                msg = f'总结页上栏遗漏了语段研读已讲词条（须 100% 去重回收）：{"、".join(missing_hw)}'
                if POLICY.get('pedagogy_policy', {}).get('summary_require_full_recovery', True):
                    errors.append(msg)
                else:
                    warnings.append(msg)

    return errors, warnings


def print_checklist(recording_path: Path | None, transcript_path: Path | None):
    """Print a compact pre-flight checklist of spoken sentences, 【】 cues, and tables."""
    out = {}
    if recording_path and recording_path.is_file():
        rec_raw = recording_path.read_text(encoding='utf-8-sig').replace('\u200b', '')
        sents = split_recording_sentences(_spoken_lines(rec_raw))
        out['recording_count'] = len(sents)
        out['total_spoken_chars'] = sum(spoken_char_count(s) for s in sents)
        out['fidelity_rule'] = (
            '严格按原稿逐字切分备注（禁止补写开场白、过渡句、总结词或改写原话）；'
            '切页只靠原稿已有的逐词标红/词义递增、分句移动高亮与【】明确要求的花字/板书/提问/表格推进，'
            '严禁为凑切页把普通口播擅自提炼成新花字或新板书。'
        )
        out['recording_sentences'] = [f'{i:02d}. {s}' for i, s in enumerate(sents, 1)]
    if transcript_path and transcript_path.is_file():
        marked = []
        txt = read_transcript_text(transcript_path, marked)
        if marked:
            out['colour_marks'] = [m for m in marked if m.strip() and m in _cut_post_lesson(txt)]
        out['markers'] = extract_transcript_markers(txt)
        heads = authorized_headwords(_cut_post_lesson(txt))
        if heads:
            out['explicit_ciyi_board_words'] = sorted(heads)
        out['tables'] = extract_transcript_tables(transcript_path)
        if not recording_path:
            spoken = extract_transcript_spoken_text(txt)
            sents = split_recording_sentences(spoken)
            out['transcript_spoken_count'] = len(sents)
            out['fidelity_rule'] = (
                '未提供单独录音稿，已从逐字稿提取纯口播用于双向防加戏门禁；'
                '备注必须逐字取自逐字稿口播，花字/板书必须有【】依据，严禁擅自加戏。'
            )
    print(json.dumps(out, ensure_ascii=False, indent=2))


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('plan', nargs='?', type=Path, help='整课规划 JSON 文件（传 --checklist 时可省略）')
    p.add_argument('--recording', type=Path, help='录音稿路径（.md / .txt）')
    p.add_argument('--transcript', type=Path, help='带标记逐字稿路径（.md / .txt / .pdf / .docx）')
    p.add_argument('--checklist', action='store_true', help='仅输出原稿极简防漏清单（录音句 + 【】标记 + 表格）')
    args = p.parse_args()
    try:
        from auto_update import maybe_sync_in_background
        maybe_sync_in_background()
    except Exception:
        pass
    if args.checklist:
        print_checklist(args.recording, args.transcript)
        return
    if not args.plan:
        p.error('请提供 plan.json 路径，或使用 --checklist 输出原稿清单')
    plan = json.loads(args.plan.read_text(encoding='utf-8-sig'))
    errors, warnings = check_plan(plan, args.recording, args.transcript)
    for w in warnings:
        print(f'[提醒] {w}')
    for e in errors:
        print(f'[拦截] {e}')
    if errors:
        sys.exit(1)
    print(f'Harness gate PASS ({len(plan.get("slides", []))} slides, {len(warnings)} warnings)')


if __name__ == '__main__':
    main()
