"""Rebind declared native page groups to the manuscript and inspect the saved slides."""
import json
import re
from pathlib import Path
from typing import NamedTuple
from native import saved_copy


class Group(NamedTuple):
    kind: str
    first: int
    last: int
    plan: dict


def _json(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def _bind(entry, directory, source, recording, level):
    if not isinstance(entry, dict) or set(entry) != {'kind', 'first', 'refs'}:
        raise ValueError('每项只填 kind、first 和 refs')
    kind, first, ref = entry['kind'], entry['first'], entry['refs']
    if kind not in ('reading', 'study'):
        raise ValueError('kind 必须为 reading 或 study')
    if type(first) is not int or first < 1:
        raise ValueError('first 必须是整课中从 1 开始的正整数页码')
    if not isinstance(ref, str) or not ref.strip() or Path(ref).anchor or Path(ref).suffix.lower() != '.json':
        raise ValueError('refs 必须是相对画面简表的 JSON 文件路径')
    refs = _json(directory/ref)
    if level != 'L1':
        raise ValueError('这两类固定页组仅支持 L1，不能作为其他级别的合规依据')
    if source is None:
        raise ValueError('页组绑定需要本课原稿')
    if kind == 'reading':
        if source.suffix.lower() != '.pdf' or recording is None:
            raise ValueError('全文通读页组需要带标记的 PDF 和对应录音稿')
        from lesson_source import resolve_reading
        from reading_component import validate
        plan = resolve_reading(source, recording, refs)
        validate(plan)
        count = 2 + len(plan['states'])  # 无框全文、通读环节、各通读状态。
    else:
        if source.suffix.lower() not in ('.pdf', '.docx'):
            raise ValueError('普通研读需要带标记的 PDF 或 DOCX 原稿')
        from study_group import resolve_refs, validate
        plan = resolve_refs(source, refs, recording)
        validate(plan)
        count = len(plan['states'])
    return Group(kind, first, first+count-1, plan)


def _inspect(deck, groups, level, issues):
    count = deck.Slides.Count
    blocked = set()
    for i, g in enumerate(groups):
        if g.last > count:
            issues.append((g.first, f'{g.kind} 页组 {g.first}–{g.last} 越界，成品只有 {count} 页'))
            blocked.add(i)
        for j, other in enumerate(groups[:i]):
            start, end = max(g.first, other.first), min(g.last, other.last)
            if start <= end:
                blocked.update((i,j))
                issues.append((start, f'{g.kind} {g.first}–{g.last} 与 {other.kind} {other.first}–{other.last} 的绑定范围重叠'))
    covered = set()
    for i, g in enumerate(groups):
        if i in blocked:
            continue
        try:
            if g.kind == 'reading':
                from reading_component import verify_reading
                verify_reading(deck,g.plan,g.first,level)
            else:
                from study_group import verify
                verify(deck,g.plan,g.first)
        except Exception as e:
            message = str(e) or type(e).__name__
            found = re.search(r'第\s*(\d+)\s*页',message)
            at = int(found[1]) if found else g.first
            issues.append((at, f'{g.kind} 页组 {g.first}–{g.last} 未通过：{message}'))
        else:
            covered.update(range(g.first,g.last+1))
    return covered


def review_components(pptx, manifest_path, source, recording, level):
    """Return (fully verified handoff pages, [(slide number, finding)]); 0 is manifest-wide."""
    if manifest_path is None:
        return set(), []
    path = Path(manifest_path)
    try:
        manifest = _json(path)
        if not isinstance(manifest,dict) or not isinstance(manifest.get('components',[]),list):
            raise ValueError('画面简表须为 JSON 对象，其中 components 为数组')
    except (OSError, ValueError) as e:
        return set(), [(0, f'无法读取画面简表：{e}')]
    groups, issues = [], []
    source = Path(source) if source is not None else None
    recording = Path(recording) if recording is not None else None
    for n,entry in enumerate(manifest.get('components',[]),1):
        try:
            groups.append(_bind(entry,path.parent,source,recording,level))
        except Exception as e:
            first = entry.get('first') if isinstance(entry,dict) else None
            label = entry.get('refs','') if isinstance(entry,dict) else ''
            issues.append((first if type(first) is int and first>0 else 0,
                           f'第 {n} 个页组的原稿引用无效（{label}）：{str(e) or type(e).__name__}'))
    if not groups:
        return set(), issues
    try:
        from win32com.client.dynamic import Dispatch
        app = Dispatch('PowerPoint.Application')
        with saved_copy(app,pptx) as (deck,_):
            covered = _inspect(deck,groups,level,issues)
    except Exception as e:
        return set(), issues+[(0, f'无法重开并核查成品只读副本：{str(e) or type(e).__name__}')]
    return covered, issues
