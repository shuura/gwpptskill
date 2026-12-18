"""Shared manuscript checks used by compilation and the pre-render gate."""
import json
import re
from pathlib import Path


POLICY = json.loads((Path(__file__).resolve().parents[1] / 'policy' / 'policy.json').read_text(encoding='utf-8'))


def body_text(slide):
    return slide.get('original') or '\r'.join(slide.get('paragraphs') or []) or slide.get('text', '')


def compact(text):
    return re.sub(r'\s+', '', text or '')


def definition_headword(definition):
    if isinstance(definition, dict):
        if definition.get('word'):
            return definition['word'].strip()
        definition = definition.get('text', '')
    return re.split(r'[：:＝=（(]', str(definition).strip(), maxsplit=1)[0].strip()


def authorized_headwords(source):
    boards = re.findall(r'【词义板\s*[：:]([^】]*)】', source)
    if not boards:
        return None
    heads = set()
    for board in boards:
        matches = re.findall(r'(?:^|[\s；;，,、])[「『“‘]?([\u4e00-\u9fff]{1,8})(?:[（(][^）)]*[）)])?[」』”’]?\s*(?:[：:＝=]|——|—|－)', board.strip())
        if matches:
            heads.update(re.split(r'[（(]', word, maxsplit=1)[0] for word in matches)
        elif not re.search(r'[：:＝=—－]', board):
            heads.update(word for word in re.split(r'[\s；;，,、]+', board.strip()) if word)
    return heads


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


def content_errors(plan, source=''):
    errors = []
    allowed = authorized_headwords(source)
    explicit = {compact(match) for match in re.findall(r'【高亮\s*「([^」]+)」\s*】', source)}
    fulltext = next((body_text(slide) for slide in plan.get('slides', []) if slide.get('type') == 'fulltext'), '')
    for page, slide in enumerate(plan.get('slides', []), 1):
        kind = slide.get('type')
        text = body_text(slide) or (fulltext if kind == 'reading' else '')
        if kind == 'study_split':
            heads = [definition_headword(item) for item in slide.get('definitions', [])]
            if allowed is not None:
                for word in heads:
                    if word not in allowed:
                        errors.append(f'P{page:02d} 未授权词义「{word}」不在原稿【词义板】清单内')
            if len(heads) > 1 and text:
                clauses = re.split(r'[，,。；;！？!?]', text)
                if not any(all(word and word in clause for word in heads) for clause in clauses):
                    errors.append(f'P{page:02d} 不同原文分句的词义必须逐词替换，不可并列：{"、".join(heads)}')
        if kind not in POLICY['highlight_policy']['page_types']:
            continue
        try:
            spans = brush_spans(slide, plan.get('level', 'L1'), text)
        except ValueError as error:
            errors.append(f'P{page:02d} {error}')
            continue
        intro = slide.get('reading_intro') or (kind == 'reading' and '这则短文仅用' in slide.get('notes', ''))
        decorative = any(slide.get(key) for key in ('label', 'callout', 'callouts', 'board', 'focus_note', 'theme_tag'))
        if intro and (spans or decorative or slide.get('red')):
            errors.append(f'P{page:02d} 通读总述引出页必须无刷条、无花字')
        closing_board = kind == 'appreciation' and any(
            slide.get(key) for key in ('label', 'callout', 'callouts', 'board', 'focus_note', 'theme_tag')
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
    return errors
