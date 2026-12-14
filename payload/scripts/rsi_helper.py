"""Lightweight helper for progressive reference invocation & RSI feedback loop:
  1. peer-example   : Extract a compact structural reference card from 1 same-level finalized PPTX in 最新更多范例/
  2. archive-lookup : On-demand keyword lookup across archive/ historical teaching/layout specs
  3. diff           : Compare AI draft PPTX vs human-edited final PPTX to capture real RSI signals
"""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import argparse
import difflib
import json
import posixpath
import re
import statistics
import sys

sys.stdout.reconfigure(encoding='utf-8')

ROOT = Path(__file__).resolve().parents[1]
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def _find_examples_root() -> Path | None:
    for parent in ROOT.parents:
        for folder in ('训练集', '最新更多范例'):
            cand = parent / folder
            if cand.is_dir():
                return cand
    return None


def _parse_pptx_summary(pptx_path: Path) -> list[dict]:
    slides_out = []
    with ZipFile(pptx_path) as z:
        pres = ET.fromstring(z.read('ppt/presentation.xml'))
        rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('ppt/_rels/presentation.xml.rels'))}
        for idx, sld in enumerate(pres.findall(f'./{P}sldIdLst/{P}sldId'), 1):
            rel_t = rels[sld.get(R + 'id')]
            s_path = posixpath.normpath(posixpath.join('ppt', rel_t)).lstrip('/')
            root = ET.fromstring(z.read(s_path))
            tree = root.find(f'{P}cSld/{P}spTree')
            texts, tables, names = [], [], []
            for el in (tree if tree is not None else []):
                cnv = el.find(f'./*/{P}cNvPr')
                nm = cnv.get('name', '') if cnv is not None else ''
                if nm:
                    names.append(nm)
                tbl = el.find(f'.//{A}tbl')
                if tbl is not None:
                    rows = [[''.join(tc.itertext()).strip() for tc in tr.findall(A + 'tc')] for tr in tbl.findall(A + 'tr')]
                    tables.append(rows)
                else:
                    t = ''.join(el.itertext()).strip()
                    if t and t != 'vv' and not t.startswith(('单击此处', '文字文字文字')):
                        texts.append(re.sub(r'\s+', ' ', t))
            # Notes
            fold, fname = posixpath.split(s_path)
            s_rels_p = posixpath.join(fold, '_rels', fname + '.rels')
            note_txt = ''
            if s_rels_p in z.namelist():
                for rel_el in ET.fromstring(z.read(s_rels_p)):
                    if rel_el.get('Type', '').endswith('/notesSlide'):
                        np = posixpath.normpath(posixpath.join(fold, rel_el.get('Target'))).lstrip('/')
                        if np in z.namelist():
                            n_root = ET.fromstring(z.read(np))
                            for sp in n_root.findall(f'.//{P}sp'):
                                if sp.find(f'./{P}nvSpPr/{P}nvPr/{P}ph[@type="body"]') is not None:
                                    note_txt = ''.join(sp.itertext()).strip().replace('\u200b', '')
            slides_out.append({
                'page': idx,
                'texts': texts,
                'tables': tables,
                'names': names,
                'notes': note_txt,
            })
    return slides_out


def cmd_peer_example(args):
    ex_root = Path(args.examples_dir) if args.examples_dir else _find_examples_root()
    if not ex_root or not ex_root.is_dir():
        print('未定位到“训练集”或“最新更多范例”目录，跳过同级范例抽卡（直接按现行规范与模板库编排即可）。')
        return
    # Support both 训练集/定稿ppt/ (flat with L1/L2/L3 in filename) and 最新更多范例/L1..L3/
    train_ppt_dir = ex_root / '定稿ppt'
    lvl_dir = ex_root / args.level
    if train_ppt_dir.is_dir():
        all_ppts = sorted(train_ppt_dir.glob('*.pptx'))
        candidates = [c for c in all_ppts if args.level in c.stem] or all_ppts
    elif lvl_dir.is_dir():
        candidates = sorted(lvl_dir.glob('*.pptx'))
    else:
        candidates = sorted((ex_root / '范例PPT').glob('*.pptx')) if (ex_root / '范例PPT').is_dir() else []
    if not candidates:
        print(f'未在 {ex_root} 找到 {args.level} 定稿 PPTX。')
        return
    chosen = candidates[0]
    if args.keyword:
        for c in candidates:
            if args.keyword in c.stem:
                chosen = c
                break
    slides = _parse_pptx_summary(chosen)
    section_marks = []
    table_pages = []
    sample_highlights = []
    notes_lens = []
    short_count = 0
    incremental_count = 0
    micro_cut_examples = []
    prev_text_set = set()
    for sl in slides:
        joined = ' | '.join(sl['texts'])
        if len(sl['texts']) <= 2 and any(k in joined for k in ('古文精读', '古文通读', '语段研读', '品读', '总结与收获')):
            section_marks.append(f"P{sl['page']:02d}:{joined}")
        if sl['tables']:
            hdr = '｜'.join(sl['tables'][0][0][:3]) if sl['tables'][0] else '表格'
            table_pages.append(f"P{sl['page']:02d}({len(sl['tables'][0])}行:{hdr})")
        if any('道理' in x or '寓意' in x or '词义解释' in x for x in sl['texts']) and len(sample_highlights) < 6:
            sample_highlights.append(f"P{sl['page']:02d}: {joined[:72]}")
        spoken = re.sub(r'【[^】]*】', '', re.sub(r'\s+', '', sl.get('notes', '')))
        cur_text_set = set(sl['texts'])
        added = sorted(cur_text_set - prev_text_set) if prev_text_set else []
        if prev_text_set and cur_text_set:
            overlap = len(prev_text_set & cur_text_set) / max(1, len(prev_text_set | cur_text_set))
            if overlap >= 0.5:
                incremental_count += 1
        if spoken:
            slen = len(spoken)
            notes_lens.append(slen)
            if slen <= 15:
                short_count += 1
            if sl['page'] >= 4 and slen <= 18 and added and len(micro_cut_examples) < 3:
                micro_cut_examples.append(
                    f"P{sl['page']:02d}({slen}字): \"{spoken[:28]}\" | 新增:{[a[:20] for a in added[:2]]}"
                )
        prev_text_set = cur_text_set

    pacing_profile = {}
    if notes_lens:
        sorted_lens = sorted(notes_lens)
        p90 = sorted_lens[min(len(sorted_lens) - 1, int(len(sorted_lens) * 0.9))]
        pacing_profile = {
            'total_spoken_chars': sum(notes_lens),
            'slides_with_notes': len(notes_lens),
            'avg_chars_per_slide': round(statistics.mean(notes_lens), 1),
            'median_chars_per_slide': round(statistics.median(notes_lens), 1),
            'p90_chars_per_slide': p90,
            'short_slide_ratio_le15': f'{round(short_count * 100 / len(notes_lens))}%',
            'incremental_slide_ratio': f'{round(incremental_count * 100 / max(1, len(slides)))}%',
            'micro_cut_examples': micro_cut_examples,
        }
    card = {
        'reference_pptx': str(chosen),
        'level': args.level,
        'total_slides': len(slides),
        'pacing_profile': pacing_profile,
        'section_landmarks': section_marks,
        'native_table_pages': table_pages,
        'representative_boards': sample_highlights,
        'other_available_peers': [c.name for c in candidates[:10]],
    }
    print(json.dumps(card, ensure_ascii=False, indent=2))


def cmd_archive_lookup(args):
    arch = ROOT / 'archive'
    if not arch.is_dir():
        print('archive/ 目录不存在。')
        return
    kw = args.keyword.strip()
    hits = []
    for f in sorted(arch.rglob('*')):
        if not f.is_file() or f.suffix.lower() not in ('.md', '.txt'):
            continue
        lines = f.read_text(encoding='utf-8-sig', errors='ignore').splitlines()
        for idx, ln in enumerate(lines, 1):
            if kw in ln:
                ctx_start = max(0, idx - 2)
                ctx_end = min(len(lines), idx + 2)
                snippet = '\n  '.join(lines[ctx_start:ctx_end])
                hits.append(f'[{f.relative_to(arch)}:{idx}]\n  {snippet}')
                if len(hits) >= args.limit:
                    break
        if len(hits) >= args.limit:
            break
    if not hits:
        print(f'archive/ 中未检索到关键词「{kw}」。')
    else:
        print(f'=== archive/ 关键词「{kw}」命中 {len(hits)} 处 ===\n' + '\n\n'.join(hits))


def cmd_diff(args):
    draft = _parse_pptx_summary(args.draft)
    final = _parse_pptx_summary(args.final)
    draft_sigs = [' || '.join(s['texts'][:3]) + (' [TBL]' if s['tables'] else '') for s in draft]
    final_sigs = [' || '.join(s['texts'][:3]) + (' [TBL]' if s['tables'] else '') for s in final]
    matcher = difflib.SequenceMatcher(a=draft_sigs, b=final_sigs)
    changes = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == 'equal':
            continue
        changes.append({
            'op': tag,
            'draft_pages': f'P{i1+1}..P{i2}' if i1 < i2 else '(无)',
            'final_pages': f'P{j1+1}..P{j2}' if j1 < j2 else '(无)',
            'draft_preview': [s[:80] for s in draft_sigs[i1:i2]],
            'final_preview': [s[:80] for s in final_sigs[j1:j2]],
        })
    report = {
        'draft': str(args.draft),
        'final': str(args.final),
        'draft_slides': len(draft),
        'final_slides': len(final),
        'draft_table_pages': [s['page'] for s in draft if s['tables']],
        'final_table_pages': [s['page'] for s in final if s['tables']],
        'changed_blocks_count': len(changes),
        'changed_blocks': changes[:25],
    }
    txt = json.dumps(report, ensure_ascii=False, indent=2)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(txt, encoding='utf-8')
    print(txt)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    sub = p.add_subparsers(dest='cmd', required=True)

    p_ex = sub.add_parser('peer-example', help='抽 1 篇同级定稿 PPTX 的结构参考卡')
    p_ex.add_argument('--level', required=True, choices=['L1', 'L2', 'L3'])
    p_ex.add_argument('--keyword', default='', help='优先匹配篇名关键词（如 鸿门宴 / 苏武）')
    p_ex.add_argument('--examples-dir', type=Path, help='可选指定范例根目录')

    p_ar = sub.add_parser('archive-lookup', help='按关键词检索 archive/ 历史教研修改意见与规范')
    p_ar.add_argument('keyword', help='要查询的关键词（如 表格 / 座位 / 道理 / 省略号）')
    p_ar.add_argument('--limit', type=int, default=8)

    p_df = sub.add_parser('diff', help='对比 AI 初稿 PPTX 与人工定稿 PPTX，采集真实修改信号')
    p_df.add_argument('draft', type=Path, help='AI 生成初稿 .pptx')
    p_df.add_argument('final', type=Path, help='教研修改定稿 .pptx')
    p_df.add_argument('--output', type=Path, help='可选输出 JSON 路径')

    args = p.parse_args()
    if args.cmd == 'peer-example':
        cmd_peer_example(args)
    elif args.cmd == 'archive-lookup':
        cmd_archive_lookup(args)
    elif args.cmd == 'diff':
        cmd_diff(args)


if __name__ == '__main__':
    main()
