"""Check the local Markdown dependency graph; build a ZIP without developer cache."""
import argparse
from pathlib import Path
import re
from urllib.parse import unquote, urlsplit
from zipfile import ZIP_DEFLATED, ZipFile

LINK = re.compile(r'(?<!!)\]\(([^)]+)\)|!\[[^\]]*\]\(([^)]+)\)')
REQUIRED_ASSETS = (
    'SKILL.md', 'sync_config.json', 'scripts/lesson_compiler.py', 'scripts/render_lesson.py',
    'scripts/course_review.py', 'scripts/harness_gate.py', 'policy/policy.json',
    'assets/母版/L1占位母版.pptx',
    'assets/母版/L2占位母版.pptx',
    'assets/母版/L3占位母版.pptx',
    'assets/母版/共用替换页-一页总结示例版.pptx',
    'assets/小古文模板库/小古文模板素材.pptx',
    'assets/小古文模板库/组件索引.json',
)


def check(root):
    missing_assets = [rel for rel in REQUIRED_ASSETS if not (root / rel).is_file()]
    if missing_assets:
        raise SystemExit('包内必需二进制/模板资产缺失：\n' + '\n'.join(missing_assets))
    import json
    if json.loads((root / 'sync_config.json').read_text(encoding='utf-8-sig')).get('token'):
        raise SystemExit('禁止打包含 token 的更新配置')
    broken = []
    for path in root.rglob('*.md'):
        if 'archive' in path.relative_to(root).parts:
            continue
        source = path.read_text(encoding='utf-8-sig')
        for m in LINK.finditer(source):
            target = (m.group(1) or m.group(2)).strip()
            link = urlsplit(target)
            if link.scheme in ('https','http','mailto') or target.startswith('#'):
                continue
            resolved = (path.parent / unquote(link.path)).resolve()
            if link.scheme or not resolved.is_relative_to(root) or not resolved.exists():
                broken.append(f'{path.relative_to(root)} -> {target}')
    if broken:
        raise SystemExit('包内引用缺失或出界：\n'+'\n'.join(broken))


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--zip',type=Path)
    p.add_argument('--root-name', default='classical-ppt-simple', help='ZIP 顶层目录名（默认 classical-ppt-simple）')
    arg = p.parse_args()
    root = Path(__file__).resolve().parents[1]
    check(root)
    if arg.zip:
        dest = arg.zip.resolve()
        if dest.is_relative_to(root) or dest.exists():
            raise SystemExit('ZIP 须写到包目录外的新路径')
        with ZipFile(dest,'x',compression=ZIP_DEFLATED,compresslevel=3) as archive:
            for path in sorted(root.rglob('*')):
                relative = path.relative_to(root)
                if path.is_file() and not any(p.startswith('.') or p == '__pycache__' or p.endswith(('.log', '.tmp', '.pyc', '.pyo', '.bak', '.lock')) for p in relative.parts):
                    archive.write(path, Path(arg.root_name) / relative)
    print('包内 Markdown 本地引用均可解析')


if __name__ == '__main__':
    main()
