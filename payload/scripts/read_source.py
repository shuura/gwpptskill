"""Lossless intake for lesson scripts (DOCX / MD / TXT). No external packages.

Every paragraph keeps its raw text. Screen cues 【…】 get their own stable ids (p016#c1 …) and the
character offset where they sit in the spoken text, because an inline cue such as 【得狐】 marks the
trigger point. Quoted original lines (> …) and headings (# …) are not treated as narration.
DOCX highlighted / shaded runs are kept: the scripts use a colour (e.g. yellow) for on-screen text.
"""
import argparse, hashlib, json, pathlib, re, zipfile
import xml.etree.ElementTree as E

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
CUE = re.compile(r'【([^】]*)】')


def docx_content(path):
    with zipfile.ZipFile(path) as z:
        root = E.fromstring(z.read('word/document.xml'))
    body = root.find(W + 'body')
    elements = list(body) if body is not None else list(root)
    out, tables = [], []
    for idx_el, el in enumerate(elements, 1):
        if el.tag == W + 'tbl':
            rows = []
            for tr in el.findall(W + 'tr'):
                row_cells = []
                for tc in tr.findall(W + 'tc'):
                    cell_txt = '\n'.join(''.join(x.text or '' for x in p.iter(W + 't')).strip() for p in tc.findall(W + 'p')).strip()
                    row_cells.append(cell_txt)
                if any(row_cells):
                    rows.append(row_cells)
            if rows:
                tables.append({'id': f'tbl{len(tables) + 1:02d}', 'after_paragraph': f'p{max(0, len(out) - 1):03d}', 'rows': rows})
            continue
        for p in ([el] if el.tag == W + 'p' else el.iter(W + 'p')):
            text, marked = '', []
            for r in p.iter(W + 'r'):
                t = ''.join(x.text or '' for x in r.iter(W + 't'))
                rpr = r.find(W + 'rPr')
                colour = None
                if rpr is not None:
                    hl = rpr.find(W + 'highlight')
                    shd = rpr.find(W + 'shd')
                    if hl is not None and hl.get(W + 'val') not in (None, 'none'):
                        colour = hl.get(W + 'val')
                    elif shd is not None and shd.get(W + 'fill') not in (None, 'auto', 'FFFFFF'):
                        colour = shd.get(W + 'fill')
                if t and colour:
                    if marked and marked[-1]['colour'] == colour and marked[-1]['end'] == len(text):
                        marked[-1]['text'] += t; marked[-1]['end'] += len(text) + len(t) - len(t)
                        marked[-1]['end'] = len(text) + len(t)
                    else:
                        marked.append({'text': t, 'colour': colour, 'start': len(text), 'end': len(text) + len(t)})
                text += t
            out.append((text, marked))
    return out, tables


def extract_md_tables(raw_lines):
    tables = []
    cur = []
    for ln in raw_lines:
        s = ln.strip()
        if s.startswith('|') and s.endswith('|') and s.count('|') >= 2:
            cells = [c.strip() for c in s.strip('|').split('|')]
            if not all(set(c) <= {'-', ':', ' '} for c in cells):
                cur.append(cells)
        else:
            if len(cur) >= 2:
                tables.append({'id': f'tbl{len(tables) + 1:02d}', 'rows': cur})
            cur = []
    if len(cur) >= 2:
        tables.append({'id': f'tbl{len(tables) + 1:02d}', 'rows': cur})
    return tables


def classify(line):
    s = line.strip()
    if s.startswith('>'):
        return 'original'
    if s.startswith('#'):
        return 'heading'
    return 'script'


def intake(path, *, include_digest=True):
    suffix = path.suffix.lower()
    if suffix == '.docx':
        lines, tables = docx_content(path)
    elif suffix in ('.txt', '.md'):
        raw_lines = path.read_text(encoding='utf-8-sig').splitlines()
        lines = [(l, []) for l in raw_lines]
        tables = extract_md_tables(raw_lines)
    else:
        raise ValueError('Only DOCX, MD, TXT are supported')
    paragraphs, cues, warnings = [], [], []
    for i, (line, marked) in enumerate(lines):
        stripped = line.strip().lstrip('>').strip()
        if not stripped or set(stripped) <= {'\\', '*', '-', '_'}:
            continue
        pid = f'p{i:03d}'
        kind = classify(line)
        body = stripped if kind == 'original' else line.strip()
        spoken, found, pos = '', [], 0
        for k, m in enumerate(CUE.finditer(body), 1):
            spoken += body[pos:m.start()]
            text = m.group(1)
            kind_of_cue = 'section' if '环节名称' in text else ('meta' if re.search(r'脚本中|标记是', text) else 'visual')
            found.append({'id': f'{pid}#c{k}', 'paragraph': pid, 'kind': kind_of_cue, 'text': text, 'at': len(spoken)})
            pos = m.end()
        spoken += body[pos:]
        spoken = spoken.strip() if kind == 'script' else ''
        if kind == 'heading':
            name = re.search(r'环节名称[:：]\s*([^】*]+)', body)
            section = name.group(1).strip() if name else None
        else:
            section = None
        paragraphs.append({'id': pid, 'kind': kind, 'raw': line, 'spoken': spoken,
                           'original': stripped if kind == 'original' else None,
                           'section': section, 'cues': [c['id'] for c in found], 'marked': marked})
        cues.extend(found)
    head = ' '.join(l for l, _ in lines[:6])
    if re.search(r'(黄色|颜色|高亮)标记', head) and suffix != '.docx':
        warnings.append('稿件说明用颜色标记板书，但本文件不是 DOCX，颜色信息可能已丢失；请取得带颜色的原件或向用户确认。')
    if suffix == '.docx' and re.search(r'(黄色|颜色|高亮)标记', head) and not any(p['marked'] for p in paragraphs):
        warnings.append('稿件说明用颜色标记板书，但 DOCX 中未读到高亮或底纹；请核对原件。')
    return {'source': str(path.resolve()), **({'sha256': hashlib.sha256(path.read_bytes()).hexdigest()} if include_digest else {}),
            'paragraphs': paragraphs, 'cues': cues, 'tables': tables, 'warnings': warnings}


if __name__ == '__main__':
    p = argparse.ArgumentParser(); p.add_argument('source', type=pathlib.Path); p.add_argument('output', type=pathlib.Path)
    a = p.parse_args(); a.output.parent.mkdir(parents=True, exist_ok=True)
    result = intake(a.source)
    a.output.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({'paragraphs': len(result['paragraphs']), 'cues': len(result['cues']), 'tables': len(result['tables']), 'warnings': result['warnings']}, ensure_ascii=False))

