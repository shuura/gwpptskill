"""用两份实际生成的 L1 页组回归测试成品审计。只写临时副本。

python tests/test_final_review.py 通读页组.pptx 普通释词页组.pptx
通读组需含原生结构花字；释词组需至少一页已有两项普通释义。
"""
import argparse
from copy import deepcopy
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree as E  # python-pptx 的既有依赖；保留 OOXML 命名空间声明。

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import final_review as review

A, P = review.A, review.P
READ, DEFS, TEXT = '通读｜结构花字', '研读｜释义', '研读｜原文'


def find_page(deck, role, suitable=lambda obj: True):
    with ZipFile(deck) as z:
        for page, part in enumerate(review.ordered(z), 1):
            for obj in review.shapes(z, part):
                if review.name(obj) == role and suitable(obj):
                    return page, part
    raise ValueError(f'{deck}：未找到符合测试条件的“{role}”。请提供脚本生成的原生页组。')


def ordinary_line(text):
    return '：' in text and text.strip().endswith('。')


def change_copy(source, output, part, role, edit):
    with ZipFile(source) as src, ZipFile(output, 'w') as dst:
        for member in src.infolist():
            data = src.read(member)
            if member.filename == part:
                root = E.fromstring(data)
                obj, = [s for s in root.iter(P+'sp') if review.name(s) == role]
                edit(obj)
                data = E.tostring(root, xml_declaration=True, encoding='utf-8', standalone=True)
            dst.writestr(member, data)


def hard_break(obj):
    # 拆开一个 run，以保留每个原字及其样式；原文含冒号时优先在冒号后复现。
    runs = [r for r in obj.iter(A+'r') if review.plain(r).strip()]
    run = next((r for r in runs if '：' in review.plain(r)), max(runs, key=lambda r: len(review.plain(r))))
    t = run.find(A+'t')
    i = t.text.index('：') + 1 if '：' in t.text else max(1, len(t.text)//2)
    suffix = deepcopy(run)
    suffix.find(A+'t').text = t.text[i:]
    t.text = t.text[:i]
    br = E.Element(A+'br')
    run.addnext(br)
    if suffix.find(A+'t').text:
        br.addnext(suffix)


def wrong_font(obj):
    ea = next(p for p in obj.iter(A+'ea') if p.get('typeface') == '江城圆体 500W' and p.getparent().tag == A+'rPr')
    ea.set('typeface', '霞鹜文楷 GB')


def shrink(obj):
    for run in obj.iter(A+'r'):
        if review.plain(run).strip():
            props = run.find(A+'rPr')
            size = int(props.get('sz'))
            props.set('sz', str(min(2500, size//2 if size <= 2500 else size-100)))


def drop_first_period(obj):
    p = next(p for p in obj.findall(f'{P}txBody/{A}p') if ordinary_line(review.plain(p)))
    t = next(t for t in reversed(list(p.iter(A+'t'))) if '。' in (t.text or ''))
    left, right = t.text.rsplit('。', 1)
    t.text = left + right


def check(deck, expected=()):
    report = review.audit(deck, level='L1', scope='group')
    actual = [(e['page'], e['rule']) for e in report['errors']]
    if actual != list(expected):
        raise AssertionError(f'{deck.name}：预期 {list(expected)}，实际 {actual}')
    if '原文自然折行' not in report['executed'] or not report['pending'] or '待' not in report['acceptance']:
        raise AssertionError(f'{deck.name}：必须实查原文折行，并明确仍待人工核验。')
    print(f'通过：{deck.name} / {actual or "原生样片，无机器错误"}')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('reading', type=Path, help='原生 L1 通读页组 PPTX')
    parser.add_argument('study', type=Path, help='普通释词页组 PPTX，含至少一个已出两条普通释义的页面')
    args = parser.parse_args()
    check(args.reading)
    check(args.study)
    rp, rr = find_page(args.reading, READ)
    sp, sr = find_page(args.study, DEFS, lambda o: sum(map(ordinary_line, review.paras(o))) >= 2)
    with TemporaryDirectory() as temp:
        cases = [
            (args.study, sp, sr, TEXT, hard_break, '原文自然折行'),
            (args.study, sp, sr, DEFS, wrong_font, '词义字体'),
            (args.reading, rp, rr, READ, shrink, '结构花字母版'),
            (args.study, sp, sr, DEFS, drop_first_period, '词条句号'),
        ]
        for source, page, part, role, edit, rule in cases:
            output = Path(temp) / (edit.__name__+'.pptx')
            change_copy(source, output, part, role, edit)
            check(output, [(page, rule)])


if __name__ == '__main__':
    main()
