"""Sync Scheme A (partial high-frequency files) from classical-ppt-simple into pptsync-deploy/payload/.

Enforces:
- Strict Scheme A inclusion and exclusion (never includes 200MB L1/L2/L3 master PPTX,
  archive/, assets/layout-reference/, sync_config.json, .sync_*, sync.log, __pycache__).
- ast.parse() syntax gate for every .py file before updating payload/ or manifest.json.
- Deterministic manifest.json with partial=true, version, tree_hash, file_count, total_bytes, files.
- Strict total repo payload check: entire pptsync-deploy directory must stay < 10 MB.
"""
import argparse
import ast
import datetime
import hashlib
import json
import os
import shutil
import sys
from pathlib import Path

DEPLOY_ROOT = Path(__file__).resolve().parent
DEFAULT_SKILL_DIR = DEPLOY_ROOT.parent / '.agents' / 'skills' / 'classical-ppt-simple'

REQUIRED_PARTIAL_FILES = (
    'SKILL.md',
    '安装与依赖.md',
    '开启后台自动更新.bat',
    '关闭后台自动更新.bat',
    'policy/policy.json',
    'scripts/auto_update.py',
    'assets/小古文模板库/小古文模板素材.pptx',
    'assets/小古文模板库/组件索引.json',
    'assets/小古文模板库/模板库.md',
    'assets/母版/共用替换页-一页总结示例版.pptx',
)

INCLUDED_TOP_FILES = (
    'SKILL.md',
    '安装与依赖.md',
    '开启后台自动更新.bat',
    '关闭后台自动更新.bat',
    'assets/母版/共用替换页-一页总结示例版.pptx',
)

EXCLUDED_NAMES = {'__pycache__', 'sync.log', 'sync_config.json', 'archive'}
EXCLUDED_SUFFIXES = ('.pyc', '.pyo', '.tmp', '.bak', '.lock')
FORBIDDEN_PREFIXES = (
    'archive/',
    'assets/layout-reference/',
    'assets/母版/L1占位母版.pptx',
    'assets/母版/L2占位母版.pptx',
    'assets/母版/L3占位母版.pptx',
)

MAX_BYTES_DECIMAL_10MB = 10 * 1000 * 1000  # strictly < 10 MB under both decimal MB and binary MiB


def is_junk(rel_parts: tuple[str, ...]) -> bool:
    for part in rel_parts:
        if part.startswith('.') or part in EXCLUDED_NAMES:
            return True
    return rel_parts[-1].endswith(EXCLUDED_SUFFIXES)


def collect_scheme_a_files(skill_dir: Path) -> dict[str, Path]:
    selected: dict[str, Path] = {}

    # 1. scripts/ (.py and .ps1 only, excluding __pycache__ / .pyc)
    scripts_dir = skill_dir / 'scripts'
    if scripts_dir.is_dir():
        for p in sorted(scripts_dir.rglob('*')):
            if not p.is_file():
                continue
            rel = p.relative_to(skill_dir)
            if is_junk(rel.parts):
                continue
            if p.suffix.lower() not in ('.py', '.ps1'):
                continue
            selected[rel.as_posix()] = p

    # 2. Whole directories: policy/, references/, tests/, assets/小古文模板库/
    for subdir in ('policy', 'references', 'tests', 'assets/小古文模板库'):
        base = skill_dir / Path(*subdir.split('/'))
        if not base.is_dir():
            continue
        for p in sorted(base.rglob('*')):
            if not p.is_file():
                continue
            rel = p.relative_to(skill_dir)
            if is_junk(rel.parts):
                continue
            selected[rel.as_posix()] = p

    # 3. Specific single files
    for rel_posix in INCLUDED_TOP_FILES:
        p = skill_dir / Path(*rel_posix.split('/'))
        if p.is_file():
            selected[rel_posix] = p

    # Defensive verification against forbidden files/prefixes
    for rel_posix in selected:
        if rel_posix in ('sync_config.json', 'sync.log') or rel_posix.startswith('.'):
            raise RuntimeError(f'Forbidden config/runtime file slipped into selection: {rel_posix}')
        for prefix in FORBIDDEN_PREFIXES:
            if rel_posix == prefix or rel_posix.startswith(prefix):
                raise RuntimeError(f'Forbidden excluded file slipped into selection: {rel_posix}')

    missing = [req for req in REQUIRED_PARTIAL_FILES if req not in selected]
    if missing:
        raise RuntimeError('Missing required Scheme A files:\n  ' + '\n  '.join(missing))

    return dict(sorted(selected.items()))


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open('rb') as f:
        while True:
            chunk = f.read(1024 * 1024)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def run_syntax_gates(selected: dict[str, Path]):
    errors = []
    for rel_posix, src in selected.items():
        if rel_posix.endswith('.py'):
            try:
                ast.parse(src.read_text(encoding='utf-8-sig'), filename=rel_posix)
            except Exception as exc:
                errors.append(f'{rel_posix}: {exc}')
        elif rel_posix.endswith('.json'):
            try:
                json.loads(src.read_text(encoding='utf-8-sig'))
            except Exception as exc:
                errors.append(f'{rel_posix}: {exc}')
    if errors:
        raise RuntimeError('Syntax gate failed:\n  ' + '\n  '.join(errors))


def sync_payload(skill_dir: Path, deploy_root: Path, *, check_only: bool = False, max_bytes: int = MAX_BYTES_DECIMAL_10MB, skill_name: str = 'classical-ppt-simple'):
    skill_dir = skill_dir.resolve()
    deploy_root = deploy_root.resolve()
    if not skill_dir.is_dir():
        raise SystemExit(f'Skill directory not found: {skill_dir}')

    selected = collect_scheme_a_files(skill_dir)
    run_syntax_gates(selected)

    files_meta = {}
    payload_bytes = 0
    for rel_posix, src in selected.items():
        size = int(src.stat().st_size)
        digest = sha256_file(src)
        files_meta[rel_posix] = {'size': size, 'sha256': digest}
        payload_bytes += size

    tree_hash = hashlib.sha256(
        json.dumps(files_meta, sort_keys=True, separators=(',', ':')).encode('utf-8')
    ).hexdigest()[:12]

    manifest_path = deploy_root / 'manifest.json'
    payload_dir = deploy_root / 'payload'

    # Deterministic re-use of version/generated_at when tree_hash has not changed
    existing_manifest = None
    if manifest_path.is_file():
        try:
            existing_manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
        except Exception:
            existing_manifest = None

    tz = datetime.timezone(datetime.timedelta(hours=8))
    now = datetime.datetime.now(tz)
    if (
        isinstance(existing_manifest, dict)
        and existing_manifest.get('partial') is True
        and existing_manifest.get('tree_hash') == tree_hash
        and existing_manifest.get('version')
        and existing_manifest.get('generated_at')
    ):
        version = existing_manifest['version']
        generated_at = existing_manifest['generated_at']
    else:
        version = f"{now.strftime('%Y%m%d-%H%M%S')}-{tree_hash[:6]}"
        generated_at = now.isoformat(timespec='seconds')

    manifest = {
        'skill': skill_name,
        'partial': True,
        'version': version,
        'tree_hash': tree_hash,
        'generated_at': generated_at,
        'file_count': len(files_meta),
        'total_bytes': payload_bytes,
        'files': files_meta,
    }

    if check_only:
        print(f'[CHECK] Scheme A files: {len(files_meta)}, payload={payload_bytes:,} bytes '
              f'({payload_bytes / (1024 * 1024):.4f} MiB / {payload_bytes / 1_000_000:.4f} MB), tree_hash={tree_hash}')
        return manifest

    # Atomic sync of payload/ directory via staging inside deploy_root
    stage_dir = deploy_root / '.payload_stage_tmp'
    if stage_dir.exists():
        shutil.rmtree(stage_dir)
    try:
        for rel_posix, src in selected.items():
            dest = stage_dir / Path(*rel_posix.split('/'))
            dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dest)
        old_backup = deploy_root / '.payload_old_tmp'
        if old_backup.exists():
            shutil.rmtree(old_backup)
        if payload_dir.exists():
            os.replace(payload_dir, old_backup)
        os.replace(stage_dir, payload_dir)
        if old_backup.exists():
            shutil.rmtree(old_backup)
    finally:
        if stage_dir.exists():
            shutil.rmtree(stage_dir, ignore_errors=True)

    manifest_tmp = deploy_root / '.manifest.json.tmp'
    manifest_tmp.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    os.replace(manifest_tmp, manifest_path)

    # Measure full deploy_root size (excluding .git and local scratch)
    total_repo_bytes = 0
    total_repo_files = 0
    for p in deploy_root.rglob('*'):
        if not p.is_file():
            continue
        rel = p.relative_to(deploy_root)
        if '.git' in rel.parts or '__pycache__' in rel.parts or 'local_data' in rel.parts:
            continue
        total_repo_bytes += p.stat().st_size
        total_repo_files += 1

    mib = total_repo_bytes / (1024 * 1024)
    mb_dec = total_repo_bytes / 1_000_000
    print(f'[OK] Synced {len(files_meta)} Scheme A files -> {payload_dir}')
    print(f'[OK] Manifest version={version}, tree_hash={tree_hash}, partial=true')
    print(f'[OK] Deploy repo total ({total_repo_files} files): {total_repo_bytes:,} bytes '
          f'({mib:.4f} MiB / {mb_dec:.4f} MB)')

    if total_repo_bytes >= max_bytes:
        raise SystemExit(
            f'[ERROR] pptsync-deploy total size {total_repo_bytes:,} bytes ({mb_dec:.4f} MB) '
            f'exceeds limit {max_bytes:,} bytes!'
        )
    return manifest


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--skill-dir', type=Path, default=DEFAULT_SKILL_DIR, help='Path to classical-ppt-simple directory')
    p.add_argument('--deploy-dir', type=Path, default=DEPLOY_ROOT, help='Path to pptsync-deploy directory')
    p.add_argument('--skill-name', default='classical-ppt-simple', help='Skill name written into manifest.json')
    p.add_argument('--check-only', action='store_true', help='Validate files and syntax without writing payload')
    args = p.parse_args()
    sync_payload(args.skill_dir, args.deploy_dir, check_only=args.check_only, skill_name=args.skill_name)


if __name__ == '__main__':
    main()
