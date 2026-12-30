"""Silent incremental auto-updater for classical-ppt-simple (zero third-party dependencies).

Designed to run via a silent Windows Scheduled Task (pythonw.exe) or manually with --verbose.
- Connects to the configured host URLs in sync_config.json (tries each in order; supports HTTP/HTTPS).
- If the host is offline/unreachable, exits 0 silently without touching local files.
- Downloads ONLY files whose SHA-256 differs from local disk (skips unchanged files).
- Supports both full manifests and partial manifests ("partial": true), never deleting local
  large master PPTX files or archive/ when syncing against a partial online host.
- Preserves colleague's local sync_config.json and any extra local files.
- Verifies SHA-256 of every downloaded file in a staging folder before atomic replacement.
"""
import argparse
import datetime
import getpass
import hashlib
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from urllib.error import URLError
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

SKILL_ROOT = Path(__file__).resolve().parents[1]
CONFIG_FILE = SKILL_ROOT / 'sync_config.json'
STATE_FILE = SKILL_ROOT / '.sync_state.json'
LOCK_FILE = SKILL_ROOT / '.sync.lock'
LOG_FILE = SKILL_ROOT / 'sync.log'

# Local user config is never overwritten once present
PRESERVE_IF_EXISTS = {'sync_config.json'}

# Never deleted when syncing from a partial manifest ("partial": true)
PARTIAL_PROTECTED_FILES = {
    'sync_config.json',
    'assets/母版/L1占位母版.pptx',
    'assets/母版/L2占位母版.pptx',
    'assets/母版/L3占位母版.pptx',
}
PARTIAL_PROTECTED_PREFIXES = (
    'archive/',
    'assets/layout-reference/',
)
USER_AGENT = 'ClassicalPptAutoUpdate/2.0'
BASELINE_VERSION = '20261230-120000'
_VERSION_TS_RE = re.compile(r'^(\d{8})-(\d{6})(?:-|$)')


def parse_version_ts(version: str):
    if not isinstance(version, str):
        return None
    m = _VERSION_TS_RE.match(version.strip())
    if not m:
        return None
    return int(m.group(1)), int(m.group(2))


def effective_local_version(state: dict) -> str:
    local_ver = str((state or {}).get('version', '') or '').strip()
    local_ts = parse_version_ts(local_ver)
    base_ts = parse_version_ts(BASELINE_VERSION)
    if local_ts and base_ts:
        return local_ver if local_ts >= base_ts else BASELINE_VERSION
    return local_ver or BASELINE_VERSION


def is_older_version(remote_ver: str, local_ver: str) -> bool:
    r_ts = parse_version_ts(remote_ver)
    l_ts = parse_version_ts(local_ver)
    if r_ts is None or l_ts is None:
        return False
    return r_ts < l_ts


def is_protected_in_partial(rel_posix: str) -> bool:
    if rel_posix in PARTIAL_PROTECTED_FILES:
        return True
    return any(rel_posix.startswith(prefix) for prefix in PARTIAL_PROTECTED_PREFIXES)


def is_safe_rel_path(rel_posix: str) -> bool:
    if not isinstance(rel_posix, str) or not rel_posix:
        return False
    if rel_posix.startswith('/') or '\\' in rel_posix or '\x00' in rel_posix:
        return False
    parts = rel_posix.split('/')
    if any(seg in ('', '.', '..') for seg in parts):
        return False
    if ':' in parts[0]:
        return False
    try:
        dest = (SKILL_ROOT / Path(*parts)).resolve()
        dest.relative_to(SKILL_ROOT.resolve())
    except (ValueError, OSError):
        return False
    return True


def _safe_print(text: str):
    try:
        print(text, flush=True)
    except UnicodeEncodeError:
        enc = getattr(sys.stdout, 'encoding', None) or 'utf-8'
        safe = text.encode(enc, errors='replace').decode(enc, errors='replace')
        print(safe, flush=True)


def log_line(msg: str, verbose: bool = False):
    ts = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    line = f'[{ts}] {msg}'
    if verbose:
        _safe_print(line)
    try:
        lines = []
        if LOG_FILE.is_file():
            lines = LOG_FILE.read_text(encoding='utf-8', errors='ignore').splitlines()[-119:]
        lines.append(line)
        LOG_FILE.write_text('\n'.join(lines) + '\n', encoding='utf-8')
    except Exception:
        pass


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open('rb') as f:
        while True:
            buf = f.read(1024 * 1024)
            if not buf:
                break
            h.update(buf)
    return h.hexdigest()


def acquire_lock() -> bool:
    try:
        if LOCK_FILE.is_file():
            age = time.time() - LOCK_FILE.stat().st_mtime
            if age < 600:
                return False
            LOCK_FILE.unlink(missing_ok=True)
        LOCK_FILE.write_text(str(os.getpid()), encoding='utf-8')
        return True
    except Exception:
        return False


def release_lock():
    try:
        LOCK_FILE.unlink(missing_ok=True)
    except Exception:
        pass


def load_json(path: Path, default):
    try:
        if path.is_file():
            return json.loads(path.read_text(encoding='utf-8-sig'))
    except Exception:
        pass
    return default


def save_json_atomic(path: Path, data):
    tmp = path.with_suffix(path.suffix + '.tmp')
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    os.replace(tmp, path)


def client_identity():
    try:
        host = socket.gethostname()
    except Exception:
        host = ''
    try:
        user = getpass.getuser()
    except Exception:
        user = ''
    return host, user


def fetch_manifest(urls, token: str, timeout: float, state: dict = None):
    host, user = client_identity()
    headers = {
        'Accept': 'application/json',
        'User-Agent': USER_AGENT,
    }
    if host:
        headers['X-Client-Host'] = quote(host, safe='')
    if user:
        headers['X-Client-User'] = quote(user, safe='')
    if isinstance(state, dict):
        if state.get('version'):
            headers['X-Client-Version'] = str(state['version'])
        if state.get('tree_hash'):
            headers['X-Client-Tree'] = str(state['tree_hash'])
    if token:
        headers['X-Skill-Token'] = token
    last_err = None
    candidates = []
    for idx, base in enumerate(urls):
        base = str(base).strip().rstrip('/')
        if not base:
            continue
        req = Request(f'{base}/manifest.json', headers=headers)
        try:
            with urlopen(req, timeout=timeout) as resp:
                if resp.status == 200:
                    data = json.loads(resp.read().decode('utf-8'))
                    if isinstance(data, dict) and isinstance(data.get('files'), dict):
                        candidates.append((idx, base, data))
                    else:
                        last_err = f'{base}: invalid manifest payload'
                else:
                    last_err = f'{base}: HTTP {resp.status}'
        except Exception as exc:
            last_err = f'{base}: {exc}'
    if candidates:
        _, best_base, best_data = max(
            candidates,
            key=lambda item: (parse_version_ts(item[2].get('version', '')) or (0, 0), -item[0]),
        )
        return best_base, best_data
    return None, last_err


def report_sync_result(base_url: str, token: str, timeout: float, *, version: str, tree_hash: str,
                       status: str, updated: int = 0, locked: int = 0, deleted: int = 0):
    """Best-effort lightweight sync status ping back to host dashboard; never fails a sync."""
    try:
        host, user = client_identity()
        qs = urlencode({
            'host': host,
            'user': user,
            'version': version,
            'tree': tree_hash,
            'status': status,
            'updated': int(updated),
            'locked': int(locked),
            'deleted': int(deleted),
        })
        headers = {
            'Accept': 'application/json',
            'User-Agent': USER_AGENT,
        }
        if token:
            headers['X-Skill-Token'] = token
        req = Request(f'{base_url.rstrip("/")}/report?{qs}', headers=headers)
        with urlopen(req, timeout=min(8.0, max(3.0, timeout))):
            pass
    except Exception:
        pass


def download_file(base_url: str, rel_posix: str, dest: Path, token: str, timeout: float) -> str:
    host, user = client_identity()
    encoded = '/'.join(quote(seg, safe='') for seg in rel_posix.split('/'))
    url = f'{base_url}/files/{encoded}'
    headers = {'User-Agent': USER_AGENT}
    if host:
        headers['X-Client-Host'] = quote(host, safe='')
    if user:
        headers['X-Client-User'] = quote(user, safe='')
    if token:
        headers['X-Skill-Token'] = token
    req = Request(url, headers=headers)
    dest.parent.mkdir(parents=True, exist_ok=True)
    h = hashlib.sha256()
    with urlopen(req, timeout=max(30.0, timeout * 6)) as resp, dest.open('wb') as out:
        while True:
            buf = resp.read(256 * 1024)
            if not buf:
                break
            out.write(buf)
            h.update(buf)
    return h.hexdigest()


def local_sha256(rel_posix: str, hash_cache: dict):
    p = SKILL_ROOT / Path(*rel_posix.split('/'))
    if not p.is_file():
        return None
    st = p.stat()
    mtime_ns, size = int(st.st_mtime_ns), int(st.st_size)
    cached = hash_cache.get(rel_posix)
    if cached and cached[0] == mtime_ns and cached[1] == size:
        return cached[2]
    digest = sha256_file(p)
    hash_cache[rel_posix] = [mtime_ns, size, digest]
    return digest


def apply_migrate_urls(manifest: dict, cfg: dict, verbose: bool) -> list[str]:
    """Merge server-suggested migration URLs (e.g. new online HTTPS host) ahead of existing URLs."""
    raw = manifest.get('migrate_urls')
    if not isinstance(raw, list) or not raw:
        return list(cfg.get('urls', []))
    valid = []
    for item in raw:
        if isinstance(item, str):
            u = item.strip().rstrip('/')
            if u.startswith(('https://', 'http://')) and not any(c.isspace() for c in u):
                valid.append(u)
    if not valid:
        return list(cfg.get('urls', []))

    existing = [str(u).strip().rstrip('/') for u in cfg.get('urls', []) if str(u).strip()]
    merged = []
    for u in valid + existing:
        if u not in merged:
            merged.append(u)

    if merged != existing:
        cfg['urls'] = merged
        try:
            save_json_atomic(CONFIG_FILE, cfg)
            log_line(f'已无感迁移更新地址到 sync_config.json：{", ".join(valid)}', verbose)
        except Exception as exc:
            log_line(f'写入迁移地址失败（不影响本次同步）：{exc}', verbose)
    return merged


def sync_once(override_url=None, check_only=False, verbose=False) -> int:
    if (SKILL_ROOT / '.dev-source').is_file():
        if verbose:
            _safe_print('开发源码目录已禁用后台自动更新，跳过同步。')
        return 0
    cfg = load_json(CONFIG_FILE, {})
    urls = [override_url] if override_url else cfg.get('urls', [])
    if not urls:
        log_line('未配置更新地址（sync_config.json 的 urls 为空），跳过。', verbose)
        return 0
    timeout = float(cfg.get('timeout_seconds', 5))
    token = str(cfg.get('token', ''))

    state = load_json(STATE_FILE, {'version': '', 'tree_hash': '', 'hash_cache': {}, 'tracked': []})
    base_url, manifest_or_err = fetch_manifest(urls, token, timeout, state=state)
    if not base_url or not isinstance(manifest_or_err, dict) or 'files' not in manifest_or_err:
        if not check_only and not override_url:
            state['last_check_ts'] = time.time()
            try:
                save_json_atomic(STATE_FILE, state)
            except Exception:
                pass
        log_line(f'托管主机未在线或不可达，保留当前本地版本（{manifest_or_err}）', verbose)
        return 0

    manifest = manifest_or_err
    if not check_only and not override_url:
        apply_migrate_urls(manifest, cfg, verbose)
    remote_ver = manifest.get('version', '')
    local_ver = effective_local_version(state)
    if is_older_version(remote_ver, local_ver):
        if not check_only:
            state['last_check_ts'] = time.time()
            save_json_atomic(STATE_FILE, state)
        log_line(f'远端版本 ({remote_ver}) 早于本地版本 ({local_ver})，跳过降级覆盖 <- {base_url}', verbose)
        return 0

    raw_remote_files = manifest['files']
    remote_files = {
        rel: meta for rel, meta in raw_remote_files.items()
        if is_safe_rel_path(rel) and isinstance(meta, dict) and 'sha256' in meta
    }
    unsafe_count = len(raw_remote_files) - len(remote_files)
    if unsafe_count:
        log_line(f'忽略清单中的 {unsafe_count} 个非法或缺少摘要的路径条目', verbose)

    is_partial = bool(manifest.get('partial', False))
    remote_tree = manifest.get('tree_hash', '')

    hash_cache = state.get('hash_cache', {})
    # In partial mode, use an isolated partial_tracked set so legacy full tracked lists
    # (which include large L1/L2/L3 master PPTX files and archive/) are never wiped.
    prev_tracked = set(state.get('partial_tracked' if is_partial else 'tracked', []))

    to_download = []
    skipped = 0
    for rel_posix, meta in remote_files.items():
        if rel_posix in PRESERVE_IF_EXISTS and (SKILL_ROOT / Path(*rel_posix.split('/'))).is_file():
            skipped += 1
            continue
        expected_sha = meta['sha256']
        cur_sha = local_sha256(rel_posix, hash_cache)
        if cur_sha == expected_sha:
            skipped += 1
        else:
            to_download.append((rel_posix, expected_sha, int(meta.get('size', 0))))

    to_delete = [
        rel for rel in sorted(prev_tracked)
        if is_safe_rel_path(rel)
        and rel not in remote_files
        and rel not in PRESERVE_IF_EXISTS
        and (not is_partial or not is_protected_in_partial(rel))
    ]

    mode_label = '局部托管' if is_partial else '全量托管'

    if not to_download and not to_delete:
        state['version'] = remote_ver
        state['tree_hash'] = remote_tree
        state['hash_cache'] = hash_cache
        if is_partial:
            state['partial_tracked'] = sorted(remote_files.keys())
        else:
            state['tracked'] = sorted(remote_files.keys())
        if not check_only:
            state['last_check_ts'] = time.time()
            save_json_atomic(STATE_FILE, state)
            report_sync_result(base_url, token, timeout, version=remote_ver, tree_hash=remote_tree, status='up_to_date')
        log_line(f'已是最新版本 ({remote_ver}，{mode_label} {len(remote_files)} 个文件，全部一致) <- {base_url}', verbose)
        return 0

    if check_only:
        log_line(f'发现更新 ({remote_ver}，{mode_label})：需更新 {len(to_download)} 个文件，需清理 {len(to_delete)} 个旧文件', True)
        for rel, _, sz in to_download:
            _safe_print(f'  [更新] {rel} ({sz} B)')
        for rel in to_delete:
            _safe_print(f'  [删除] {rel}')
        return 0

    updated = 0
    locked_skipped = []
    total_bytes = 0
    with tempfile.TemporaryDirectory(prefix='.sync-stage-', dir=SKILL_ROOT) as stage:
        stage_dir = Path(stage)
        for rel_posix, expected_sha, expected_size in to_download:
            staged_file = stage_dir / Path(*rel_posix.split('/'))
            try:
                actual_sha = download_file(base_url, rel_posix, staged_file, token, timeout)
            except Exception as exc:
                log_line(f'下载失败，跳过 {rel_posix}: {exc}', verbose)
                locked_skipped.append(rel_posix)
                continue
            if actual_sha != expected_sha:
                log_line(f'SHA-256 校验失败，拒绝覆盖 {rel_posix}', verbose)
                locked_skipped.append(rel_posix)
                continue

            dest = SKILL_ROOT / Path(*rel_posix.split('/'))
            dest.parent.mkdir(parents=True, exist_ok=True)
            try:
                os.replace(staged_file, dest)
                st = dest.stat()
                hash_cache[rel_posix] = [int(st.st_mtime_ns), int(st.st_size), actual_sha]
                updated += 1
                total_bytes += expected_size
            except PermissionError:
                # e.g. PowerPoint currently has a master .pptx open; retry on next cycle
                locked_skipped.append(rel_posix)
                log_line(f'文件被占用，下次重试：{rel_posix}', verbose)

    deleted = 0
    actually_deleted = set()
    for rel_posix in to_delete:
        target = SKILL_ROOT / Path(*rel_posix.split('/'))
        try:
            if target.is_file():
                target.unlink()
                deleted += 1
            actually_deleted.add(rel_posix)
            hash_cache.pop(rel_posix, None)
        except OSError:
            pass

    if not locked_skipped:
        state['version'] = remote_ver
        state['tree_hash'] = remote_tree
        if is_partial:
            state['partial_tracked'] = sorted(remote_files.keys())
        else:
            state['tracked'] = sorted(remote_files.keys())
    elif is_partial:
        # Track partial files already managed locally without advancing version/tree_hash
        managed = (prev_tracked - actually_deleted) | (set(remote_files.keys()) - set(locked_skipped))
        state['partial_tracked'] = sorted(managed)
    state['hash_cache'] = hash_cache
    state['last_check_ts'] = time.time()
    save_json_atomic(STATE_FILE, state)

    report_sync_result(
        base_url, token, timeout,
        version=state.get('version', ''),
        tree_hash=state.get('tree_hash', ''),
        status='partial_locked' if locked_skipped else 'updated',
        updated=updated,
        locked=len(locked_skipped),
        deleted=deleted,
    )

    kb = total_bytes / 1024.0
    log_line(
        f'同步完成 ({remote_ver}，{mode_label})：更新 {updated} 个文件 ({kb:.1f} KB)，跳过未变 {skipped} 个，清理 {deleted} 个'
        + (f'，暂缓 {len(locked_skipped)} 个' if locked_skipped else '')
        + f' <- {base_url}',
        verbose,
    )
    return 0


def maybe_sync_in_background():
    """Trigger a non-blocking single-shot background sync on entry-script runs (with cooldown)."""
    if (SKILL_ROOT / '.dev-source').is_file():
        return False
    if os.environ.get('CLASSICAL_PPT_NO_AUTO_UPDATE') == '1':
        return False
    cfg = load_json(CONFIG_FILE, {})
    if not cfg.get('urls'):
        return False
    interval_min = max(5, int(cfg.get('interval_minutes', 30) or 30))
    state = load_json(STATE_FILE, {})
    last_ts = float(state.get('last_check_ts', 0) or 0)
    if time.time() - last_ts < interval_min * 60:
        return False
    if LOCK_FILE.is_file():
        try:
            if time.time() - LOCK_FILE.stat().st_mtime < 600:
                return False
        except OSError:
            pass
    exe = Path(sys.executable)
    if os.name == 'nt' and exe.name.lower() == 'python.exe':
        pyw = exe.with_name('pythonw.exe')
        if pyw.is_file():
            exe = pyw
    kwargs = {
        'cwd': str(SKILL_ROOT),
        'stdin': subprocess.DEVNULL,
        'stdout': subprocess.DEVNULL,
        'stderr': subprocess.DEVNULL,
        'close_fds': True,
    }
    if os.name == 'nt':
        kwargs['creationflags'] = getattr(subprocess, 'CREATE_NO_WINDOW', 0x08000000)
    try:
        subprocess.Popen([str(exe), str(Path(__file__).resolve())], **kwargs)
        return True
    except Exception:
        return False


def main():
    p = argparse.ArgumentParser(description='Silent incremental auto-updater for classical-ppt-simple')
    p.add_argument('--url', help='Override host URL for testing')
    p.add_argument('--check-only', action='store_true', help='Only check for updates without modifying files')
    p.add_argument('--verbose', action='store_true', help='Print sync details to stdout')
    p.add_argument('--daemon', action='store_true', help='Keep running silently in background, syncing periodically')
    args = p.parse_args()

    if (SKILL_ROOT / '.dev-source').is_file():
        return sync_once(verbose=args.verbose)
    if args.daemon:
        pid_file = SKILL_ROOT / '.sync_daemon.pid'
        pid_file.write_text(str(os.getpid()), encoding='utf-8')
        log_line(f'后台自动更新守护已启动 (PID={os.getpid()})', args.verbose)
        while True:
            if acquire_lock():
                try:
                    sync_once(override_url=args.url, check_only=False, verbose=args.verbose)
                except Exception as exc:
                    log_line(f'同步异常：{exc}', args.verbose)
                finally:
                    release_lock()
            cfg = load_json(CONFIG_FILE, {})
            interval_min = max(5, int(cfg.get('interval_minutes', 30)))
            time.sleep(interval_min * 60)
        return

    if not acquire_lock():
        return
    try:
        sync_once(override_url=args.url, check_only=args.check_only, verbose=args.verbose)
    finally:
        release_lock()


if __name__ == '__main__':
    main()
