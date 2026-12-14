"""Awesome Deploy v2 HTTP server for classical-ppt-simple partial auto-sync & dashboard.

Design constraints:
- Zero third-party dependencies (pure Python 3.12 standard library).
- Read-only root filesystem compatible: /app/manifest.json and /app/payload are read-only;
  the ONLY runtime write target is DATA_DIR/clients_status.json (default /data/clients_status.json).
- All operational logs go to stdout/stderr (no disk log files; sensitive tokens redacted).
"""
import argparse
import datetime
import html
import json
import os
import re
import sys
import tempfile
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlsplit


def _tz():
    try:
        offset = float(os.environ.get('TZ_OFFSET_HOURS', '8'))
    except ValueError:
        offset = 8.0
    return datetime.timezone(datetime.timedelta(hours=offset))


LOCAL_TZ = _tz()
TOKEN_QUERY_RE = re.compile(r'([?&]token=)[^&]*')


def log_info(msg: str):
    ts = datetime.datetime.now(LOCAL_TZ).strftime('%Y-%m-%d %H:%M:%S')
    sys.stdout.write(f'[{ts}] [INFO] {msg}\n')
    sys.stdout.flush()


def log_err(msg: str):
    ts = datetime.datetime.now(LOCAL_TZ).strftime('%Y-%m-%d %H:%M:%S')
    sys.stderr.write(f'[{ts}] [ERROR] {msg}\n')
    sys.stderr.flush()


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
    return True


def _no_symlink_escape(root: Path, parts: tuple[str, ...]) -> Path | None:
    cur = root
    for part in parts:
        cur = cur / part
        if cur.is_symlink():
            return None
    try:
        resolved = cur.resolve()
        resolved.relative_to(root.resolve())
    except (ValueError, OSError):
        return None
    return resolved


class ManifestStore:
    """Read-only loader and health verifier for pre-built manifest.json + payload/."""

    def __init__(self, app_dir: Path):
        self.app_dir = app_dir
        self.manifest_path = app_dir / 'manifest.json'
        self.payload_dir = app_dir / 'payload'
        self._manifest = None
        self._load_error = None
        self._load()

    def _load(self):
        try:
            raw = self.manifest_path.read_text(encoding='utf-8')
            data = json.loads(raw)
            if not isinstance(data, dict) or not isinstance(data.get('files'), dict):
                raise ValueError('manifest.json missing valid "files" object')
            self._manifest = data
            self._load_error = None
        except Exception as exc:
            self._manifest = None
            self._load_error = f'failed to load manifest.json: {exc}'
            log_err(self._load_error)

    def get_manifest(self) -> dict | None:
        return self._manifest

    def resolve_whitelisted_file(self, rel_posix: str) -> Path | None:
        if not self._manifest or not is_safe_rel_path(rel_posix):
            return None
        files = self._manifest.get('files', {})
        if rel_posix not in files:
            return None
        target = _no_symlink_escape(self.payload_dir, tuple(rel_posix.split('/')))
        if target is None or not target.is_file():
            return None
        return target

    def check_health(self, data_dir: Path) -> dict:
        errors = []
        manifest_ok = False
        payload_ok = False
        data_writable = False

        if not self.manifest_path.is_file():
            errors.append(f'missing manifest: {self.manifest_path}')
        else:
            try:
                data = json.loads(self.manifest_path.read_text(encoding='utf-8'))
                if isinstance(data, dict) and isinstance(data.get('files'), dict):
                    manifest_ok = True
                else:
                    errors.append('manifest.json format invalid')
            except Exception as exc:
                errors.append(f'manifest.json unreadable: {exc}')

        if not self.payload_dir.is_dir():
            errors.append(f'missing payload dir: {self.payload_dir}')
        elif manifest_ok:
            missing_files = []
            for rel_posix in self._manifest['files']:
                if not is_safe_rel_path(rel_posix):
                    missing_files.append(rel_posix)
                    continue
                target = _no_symlink_escape(self.payload_dir, tuple(rel_posix.split('/')))
                if target is None or not target.is_file():
                    missing_files.append(rel_posix)
            if missing_files:
                errors.append(f'payload missing {len(missing_files)} files (e.g. {missing_files[0]})')
            else:
                payload_ok = True

        try:
            data_dir.mkdir(parents=True, exist_ok=True)
            with tempfile.NamedTemporaryFile(dir=data_dir, prefix='.health-', delete=True) as probe:
                probe.write(b'ok')
                probe.flush()
            data_writable = True
        except Exception as exc:
            errors.append(f'data dir not writable ({data_dir}): {exc}')

        ok = manifest_ok and payload_ok and data_writable and not errors
        m = self._manifest or {}
        result = {
            'ok': ok,
            'partial': bool(m.get('partial', False)),
            'skill': m.get('skill', ''),
            'version': m.get('version', ''),
            'tree_hash': m.get('tree_hash', ''),
            'file_count': m.get('file_count', len(m.get('files', {}))),
            'manifest_readable': manifest_ok,
            'payload_readable': payload_ok,
            'data_dir_writable': data_writable,
        }
        if errors:
            result['errors'] = errors
        return result


class ClientTracker:
    """Thread-safe tracker of sync clients, persisted ONLY to DATA_DIR/clients_status.json."""

    MAX_CLIENTS = 500

    def __init__(self, state_file: Path):
        self.state_file = state_file
        self._lock = threading.Lock()
        self._clients = {}
        self._load()

    def _load(self):
        try:
            if self.state_file.is_file():
                data = json.loads(self.state_file.read_text(encoding='utf-8'))
                if isinstance(data, dict):
                    self._clients = data
                    log_info(f'Loaded {len(self._clients)} client record(s) from {self.state_file}')
        except Exception as exc:
            log_err(f'Failed to load {self.state_file}: {exc}')
            self._clients = {}

    def _save(self):
        try:
            self.state_file.parent.mkdir(parents=True, exist_ok=True)
            if len(self._clients) > self.MAX_CLIENTS:
                ordered = sorted(
                    self._clients.items(),
                    key=lambda kv: kv[1].get('last_seen', ''),
                    reverse=True,
                )[:self.MAX_CLIENTS]
                self._clients = dict(ordered)
            tmp = self.state_file.with_suffix('.json.tmp')
            tmp.write_text(json.dumps(self._clients, ensure_ascii=False, indent=2), encoding='utf-8')
            os.replace(tmp, self.state_file)
        except Exception as exc:
            log_err(f'Failed to persist {self.state_file}: {exc}')

    @staticmethod
    def _clean(val: str, limit: int = 80) -> str:
        return (val or '').replace('\r', '').replace('\n', '').strip()[:limit]

    @staticmethod
    def _now() -> str:
        return datetime.datetime.now(LOCAL_TZ).strftime('%Y-%m-%d %H:%M:%S')

    def _resolve_key(self, ip: str, host: str, user: str) -> str:
        if host:
            key = f'{host}|{user}' if user else host
            # Migrate an earlier bare-IP entry only when no other named client shares that IP
            named_same_ip = [k for k, v in self._clients.items() if k != ip and v.get('ip') == ip]
            if ip in self._clients and not named_same_ip:
                if key not in self._clients:
                    self._clients[key] = self._clients.pop(ip)
                elif ip != key:
                    legacy = self._clients.pop(ip)
                    rec = self._clients[key]
                    if legacy.get('recent_downloads') and not rec.get('recent_downloads'):
                        rec['recent_downloads'] = legacy['recent_downloads']
            return key
        matches = [k for k, v in self._clients.items() if v.get('ip') == ip]
        if len(matches) == 1:
            return matches[0]
        return ip

    def record_check(self, ip: str, host: str = '', user: str = '', version: str = '', tree_hash: str = ''):
        ip = self._clean(ip, 64)
        host = self._clean(host, 64)
        user = self._clean(user, 64)
        version = self._clean(version, 48)
        tree_hash = self._clean(tree_hash, 32)
        with self._lock:
            key = self._resolve_key(ip, host, user)
            rec = self._clients.get(key, {
                'ip': ip, 'host': host, 'user': user,
                'version': '', 'tree_hash': '', 'status': 'checking',
                'updated_files': 0, 'locked_files': 0, 'deleted_files': 0,
                'recent_downloads': [], 'sync_count': 0,
            })
            rec['ip'] = ip
            if host:
                rec['host'] = host
            if user:
                rec['user'] = user
            if version:
                rec['version'] = version
            if tree_hash:
                rec['tree_hash'] = tree_hash
            elif not rec.get('tree_hash') and not host:
                rec['status'] = 'legacy_checked'
            rec['last_seen'] = self._now()
            rec['last_action'] = 'check'
            self._clients[key] = rec
            self._save()

    def record_download(self, ip: str, rel_path: str, host: str = '', user: str = ''):
        ip = self._clean(ip, 64)
        host = self._clean(host, 64)
        user = self._clean(user, 64)
        with self._lock:
            key = self._resolve_key(ip, host, user)
            rec = self._clients.get(key, {
                'ip': ip, 'host': host, 'user': user,
                'version': '', 'tree_hash': '', 'status': 'downloading',
                'updated_files': 0, 'locked_files': 0, 'deleted_files': 0,
                'recent_downloads': [], 'sync_count': 0,
            })
            rec['ip'] = ip
            if host:
                rec['host'] = host
            if user:
                rec['user'] = user
            rec['last_seen'] = self._now()
            rec['last_action'] = f'download:{rel_path}'
            if rec.get('status') in ('checking', 'legacy_checked', ''):
                rec['status'] = 'downloading'
            dl = [x for x in rec.get('recent_downloads', []) if x != rel_path]
            dl.append(rel_path)
            rec['recent_downloads'] = dl[-8:]
            self._clients[key] = rec
            self._save()

    def record_report(self, ip: str, host: str, user: str, version: str, tree_hash: str,
                      status: str, updated: int = 0, locked: int = 0, deleted: int = 0):
        ip = self._clean(ip, 64)
        host = self._clean(host, 64)
        user = self._clean(user, 64)
        version = self._clean(version, 48)
        tree_hash = self._clean(tree_hash, 32)
        status = self._clean(status, 32) or 'ok'
        with self._lock:
            key = self._resolve_key(ip, host, user)
            rec = self._clients.get(key, {
                'ip': ip, 'host': host, 'user': user,
                'version': '', 'tree_hash': '', 'status': status,
                'updated_files': 0, 'locked_files': 0, 'deleted_files': 0,
                'recent_downloads': [], 'sync_count': 0,
            })
            rec['ip'] = ip
            if host:
                rec['host'] = host
            if user:
                rec['user'] = user
            if version:
                rec['version'] = version
            if tree_hash:
                rec['tree_hash'] = tree_hash
            rec['status'] = status
            rec['updated_files'] = int(updated)
            rec['locked_files'] = int(locked)
            rec['deleted_files'] = int(deleted)
            rec['last_seen'] = self._now()
            rec['last_action'] = f'report:{status}'
            rec['sync_count'] = int(rec.get('sync_count', 0)) + 1
            self._clients[key] = rec
            self._save()

    def snapshot(self, manifest: dict | None) -> dict:
        m = manifest or {}
        srv_ver = m.get('version', '')
        srv_tree = m.get('tree_hash', '')
        with self._lock:
            items = []
            for key, rec in self._clients.items():
                row = dict(rec)
                row['key'] = key
                row['up_to_date'] = bool(
                    srv_tree and row.get('tree_hash') == srv_tree and int(row.get('locked_files', 0)) == 0
                )
                items.append(row)
        items.sort(key=lambda r: r.get('last_seen', ''), reverse=True)
        return {
            'skill': m.get('skill', 'classical-ppt-simple'),
            'partial': bool(m.get('partial', False)),
            'server_version': srv_ver,
            'server_tree_hash': srv_tree,
            'file_count': m.get('file_count', len(m.get('files', {}))),
            'total_bytes': m.get('total_bytes', 0),
            'client_count': len(items),
            'up_to_date_count': sum(1 for r in items if r['up_to_date']),
            'clients': items,
        }


def render_clients_html(snap: dict) -> bytes:
    status_label = {
        'up_to_date': '已是最新',
        'updated': '更新成功',
        'partial_locked': '部分文件占用待重试',
        'downloading': '正在拉取',
        'legacy_checked': '已检查（未上报版本）',
        'checking': '检查中',
    }
    rows_html = []
    for c in snap['clients']:
        badge = '<span class="ok">最新</span>' if c['up_to_date'] else '<span class="warn">待更新/未知</span>'
        st = status_label.get(c.get('status', ''), c.get('status', ''))
        if c.get('status') == 'updated' and c.get('updated_files'):
            st += f'（+{c["updated_files"]}个文件）'
        elif c.get('status') == 'partial_locked' and c.get('locked_files'):
            st += f'（占用{c["locked_files"]}个）'
        recent = ', '.join(c.get('recent_downloads', [])[-3:]) or '-'
        rows_html.append(
            '<tr>'
            f'<td>{html.escape(c.get("host") or "(未上报电脑名)")}</td>'
            f'<td>{html.escape(c.get("user") or "-")}</td>'
            f'<td>{html.escape(c.get("ip") or "-")}</td>'
            f'<td>{html.escape(c.get("last_seen") or "-")}</td>'
            f'<td><code>{html.escape(c.get("version") or "-")}</code></td>'
            f'<td>{badge}</td>'
            f'<td>{html.escape(st)}</td>'
            f'<td class="muted">{html.escape(recent)}</td>'
            '</tr>'
        )
    body_rows = '\n'.join(rows_html) if rows_html else (
        '<tr><td colspan="8" style="text-align:center;color:#888;padding:24px;">'
        '暂无同事电脑连入记录（客户端每 30 分钟自动检查一次，也可运行 auto_update.py --verbose 立即同步）'
        '</td></tr>'
    )
    mode_text = '局部托管（仅同步高频文件，保留本地大母版与 archive）' if snap.get('partial') else '全量托管'
    total_mb = snap.get('total_bytes', 0) / (1024 * 1024)
    page = f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta http-equiv="refresh" content="30">
<title>小古文 Skill 在线同步看板</title>
<style>
body{{font-family:"Microsoft YaHei","PingFang SC",sans-serif;margin:28px auto;max-width:1160px;color:#222;background:#f8f9fb;padding:0 16px;}}
h1{{font-size:20px;margin:0 0 8px;}}
.meta{{color:#555;font-size:13px;margin-bottom:16px;line-height:1.7;}}
.mode{{display:inline-block;background:#e8f2ff;color:#1456b8;padding:1px 8px;border-radius:10px;font-size:12px;font-weight:600;margin-right:8px;}}
table{{width:100%;border-collapse:collapse;background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.06);font-size:13px;}}
th,td{{padding:10px 12px;border-bottom:1px solid #eee;text-align:left;word-break:break-word;}}
th{{background:#f2f4f7;font-weight:600;white-space:nowrap;}}
.ok{{background:#e6f6ec;color:#16794c;padding:2px 8px;border-radius:10px;font-weight:600;white-space:nowrap;}}
.warn{{background:#fff3e0;color:#b25e00;padding:2px 8px;border-radius:10px;font-weight:600;white-space:nowrap;}}
.muted{{color:#666;font-size:12px;}}
.footer{{margin-top:14px;color:#777;font-size:12px;}}
.footer a{{color:#1456b8;text-decoration:none;margin-right:12px;}}
code{{background:#f3f4f6;padding:1px 5px;border-radius:4px;font-size:12px;}}
</style></head><body>
<h1>小古文 Skill 在线同步看板</h1>
<div class="meta">
<span class="mode">{html.escape(mode_text)}</span>
当前服务端版本：<code>{html.escape(snap['server_version'] or '-')}</code>（共 {snap['file_count']} 个托管文件，{total_mb:.2f} MiB） |
已记录电脑：{snap['client_count']} 台 |
已同步最新：{snap['up_to_date_count']} 台 |
页面每 30 秒自动刷新
</div>
<table><thead><tr>
<th>电脑名</th><th>用户名</th><th>IP</th><th>上次连入 (UTC+8)</th><th>本地版本</th><th>是否最新</th><th>状态</th><th>最近下载文件</th>
</tr></thead><tbody>{body_rows}</tbody></table>
<div class="footer">
<a href="/clients.json">JSON 状态 (/clients.json)</a>
<a href="/manifest.json">更新清单 (/manifest.json)</a>
<a href="/healthz">健康检查 (/healthz)</a>
</div>
</body></html>"""
    return page.encode('utf-8')


def make_handler(store: ManifestStore, tracker: ClientTracker, data_dir: Path, token: str):
    class SkillSyncHandler(BaseHTTPRequestHandler):
        protocol_version = 'HTTP/1.1'

        def log_message(self, fmt, *args):
            msg = fmt % args if args else str(fmt)
            safe_msg = TOKEN_QUERY_RE.sub(r'\1***', msg)
            ip = self._client_ip()
            log_info(f'{ip} {safe_msg}')

        def _client_ip(self) -> str:
            xff = self.headers.get('X-Forwarded-For', '')
            if xff:
                first = xff.split(',')[0].strip()
                if first:
                    return first[:64]
            xri = self.headers.get('X-Real-IP', '').strip()
            if xri:
                return xri[:64]
            return self.client_address[0]

        def _check_auth(self, parsed) -> bool:
            if not token:
                return True
            hdr = self.headers.get('X-Skill-Token', '')
            q = parse_qs(parsed.query).get('token', [''])[0]
            if hdr == token or q == token:
                return True
            self.send_error(403, 'Forbidden')
            return False

        def _send_bytes(self, raw: bytes, content_type: str, status: int = 200, head_only: bool = False):
            self.send_response(status)
            self.send_header('Content-Type', content_type)
            self.send_header('Content-Length', str(len(raw)))
            self.send_header('Cache-Control', 'no-store' if status != 200 else 'no-cache')
            self.send_header('Connection', 'close')
            self.end_headers()
            self.close_connection = True
            if not head_only:
                self.wfile.write(raw)

        def _send_json(self, obj, status: int = 200, head_only: bool = False):
            raw = json.dumps(obj, ensure_ascii=False, indent=2).encode('utf-8')
            self._send_bytes(raw, 'application/json; charset=utf-8', status=status, head_only=head_only)

        def _handle(self, head_only: bool = False):
            parsed = urlsplit(self.path)
            path = parsed.path

            # Health endpoints stay exempt from client token checks so platform probes work cleanly.
            if path in ('/healthz', '/health'):
                health = store.check_health(data_dir)
                snap = tracker.snapshot(store.get_manifest())
                health['client_count'] = snap['client_count']
                health['up_to_date_count'] = snap['up_to_date_count']
                status = 200 if health['ok'] else 503
                self._send_json(health, status=status, head_only=head_only)
                return

            if not self._check_auth(parsed):
                return

            client_ip = self._client_ip()
            manifest = store.get_manifest()

            if path == '/clients.json':
                self._send_json(tracker.snapshot(manifest), head_only=head_only)
                return

            if path in ('/', '/clients'):
                snap = tracker.snapshot(manifest)
                q = parse_qs(parsed.query)
                accept = self.headers.get('Accept', '')
                wants_json = (
                    q.get('format', [''])[0] == 'json'
                    or ('application/json' in accept and 'text/html' not in accept)
                )
                if wants_json:
                    self._send_json(snap, head_only=head_only)
                else:
                    self._send_bytes(render_clients_html(snap), 'text/html; charset=utf-8', head_only=head_only)
                return

            if path == '/report':
                q = parse_qs(parsed.query)

                def _q(k: str, default: str = '') -> str:
                    return unquote(q.get(k, [default])[0])

                def _qi(k: str) -> int:
                    try:
                        return int(q.get(k, ['0'])[0])
                    except ValueError:
                        return 0

                tracker.record_report(
                    ip=client_ip,
                    host=_q('host'),
                    user=_q('user'),
                    version=_q('version'),
                    tree_hash=_q('tree'),
                    status=_q('status', 'ok'),
                    updated=_qi('updated'),
                    locked=_qi('locked'),
                    deleted=_qi('deleted'),
                )
                self._send_json({'ok': True}, head_only=head_only)
                return

            if path == '/manifest.json':
                if manifest is None:
                    self._send_json({'ok': False, 'error': 'manifest unavailable'}, status=503, head_only=head_only)
                    return
                if not head_only:
                    tracker.record_check(
                        ip=client_ip,
                        host=unquote(self.headers.get('X-Client-Host', '')),
                        user=unquote(self.headers.get('X-Client-User', '')),
                        version=self.headers.get('X-Client-Version', ''),
                        tree_hash=self.headers.get('X-Client-Tree', ''),
                    )
                self._send_json(manifest, head_only=head_only)
                return

            if path.startswith('/files/'):
                if manifest is None:
                    self._send_json({'ok': False, 'error': 'manifest unavailable'}, status=503, head_only=head_only)
                    return
                rel_raw = unquote(path[len('/files/'):])
                if not is_safe_rel_path(rel_raw):
                    self.send_error(400, 'Invalid path')
                    return
                target = store.resolve_whitelisted_file(rel_raw)
                if target is None:
                    self.send_error(404, 'Not found')
                    return
                if not head_only:
                    tracker.record_download(
                        client_ip,
                        rel_raw,
                        host=unquote(self.headers.get('X-Client-Host', '')),
                        user=unquote(self.headers.get('X-Client-User', '')),
                    )
                size = target.stat().st_size
                self.send_response(200)
                self.send_header('Content-Type', 'application/octet-stream')
                self.send_header('Content-Length', str(size))
                self.send_header('Cache-Control', 'no-cache')
                self.send_header('Connection', 'close')
                self.end_headers()
                self.close_connection = True
                if not head_only:
                    with target.open('rb') as f:
                        while True:
                            buf = f.read(256 * 1024)
                            if not buf:
                                break
                            self.wfile.write(buf)
                return

            self.send_error(404, 'Not found')

        def do_GET(self):
            self._handle(head_only=False)

        def do_HEAD(self):
            self._handle(head_only=True)

    return SkillSyncHandler


def main():
    p = argparse.ArgumentParser(description='Online partial sync & dashboard server for classical-ppt-simple')
    p.add_argument('--app-dir', type=Path, default=Path(os.environ.get('APP_DIR', str(Path(__file__).resolve().parent))))
    p.add_argument('--data-dir', type=Path, default=Path(os.environ.get('DATA_DIR', '/data')))
    p.add_argument('--host', default=os.environ.get('HOST', '0.0.0.0'))
    p.add_argument('--port', type=int, default=int(os.environ.get('PORT', '8080')))
    p.add_argument('--token', default=os.environ.get('SKILL_SYNC_TOKEN', ''))
    args = p.parse_args()

    store = ManifestStore(args.app_dir)
    tracker = ClientTracker(state_file=args.data_dir / 'clients_status.json')
    health = store.check_health(args.data_dir)
    log_info(
        f'Starting pptsync server on http://{args.host}:{args.port} '
        f'(app_dir={args.app_dir}, data_dir={args.data_dir}, healthy={health["ok"]}, '
        f'files={health["file_count"]}, partial={health["partial"]})'
    )
    if not health['ok']:
        log_err(f'Initial health check warnings: {health.get("errors")}')

    server = ThreadingHTTPServer((args.host, args.port), make_handler(store, tracker, args.data_dir, args.token))
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == '__main__':
    main()
