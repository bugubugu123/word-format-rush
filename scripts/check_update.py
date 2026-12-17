"""Stable release policy. Patch notices are optional. New release series require upgrading."""
from __future__ import annotations
import argparse
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import re
import sys
import time
import urllib.error
import urllib.request
import tempfile

if __name__ == '__main__':
    sys.path.insert(0, str(Path(__file__).resolve().parent))
import install_guard

REPOSITORY = 'bugubugu123/word-format-rush'
RELEASES = 'https://github.com/' + REPOSITORY + '/releases'
API = 'https://api.github.com/repos/' + REPOSITORY + '/releases/latest'
VERSION_FILE = Path(__file__).resolve().parents[1] / 'VERSION'
INTERVAL = 24 * 60 * 60
TIMEOUT = 5
MAX_BYTES = 1024 * 1024


def write_receipt(path, result):
    """Atomically save a nonsecret receipt; the caller owns overwrite policy."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, pending = tempfile.mkstemp(prefix=path.name + '.', suffix='.tmp', dir=path.parent)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as stream:
            json.dump(result, stream, ensure_ascii=False, indent=2)
        os.replace(pending, path)
    finally:
        if os.path.exists(pending): os.unlink(pending)


def version(value):
    if not isinstance(value, str) or len(value) > 64 or not re.fullmatch(r'v?(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)', value):
        raise ValueError('Expected a stable numeric major.minor.patch version')
    return tuple(int(n) for n in value.removeprefix('v').split('.'))


def normalized(value):
    return '.'.join(map(str, version(value)))


def cache_directory():
    if sys.platform == 'win32':
        base = Path(os.environ.get('LOCALAPPDATA') or Path.home() / 'AppData' / 'Local')
    else:
        base = Path(os.environ.get('XDG_CACHE_HOME') or Path.home() / '.cache')
    return base / 'WordFormatRush' / 'updates'


def timestamp(value):
    return datetime.fromtimestamp(value, timezone.utc).isoformat() if value else None


def release_info(data):
    """Allowlist public release fields. Notes remain untrusted display text."""
    if not isinstance(data, dict): raise ValueError('Invalid release response')
    if data.get('draft') is not False or data.get('prerelease') is not False:
        raise ValueError('Not a confirmed stable published release')
    v = normalized(data.get('tag_name'))
    url = data.get('html_url')
    if url not in (RELEASES+'/tag/v'+v, RELEASES+'/tag/'+v):
        raise ValueError('Invalid release URL')
    assets = []
    if not isinstance(data.get('assets', []), list): raise ValueError('Invalid asset list')
    for asset in data.get('assets', []):
        if not isinstance(asset, dict): raise ValueError('Invalid asset')
        name, download = asset.get('name'), asset.get('browser_download_url')
        if not isinstance(name, str) or not isinstance(download, str): raise ValueError('Invalid asset fields')
        if not download.startswith(RELEASES + '/download/'): raise ValueError('Invalid asset URL')
        if name.endswith('.zip') or name == 'SHA256SUMS.txt':
            assets.append({'name': name[:200], 'browser_download_url': download, 'size': asset.get('size'),
                           'digest': asset.get('digest')})
    title, published, notes = data.get('name') or '', data.get('published_at'), data.get('body') or ''
    if not all(isinstance(x, str) for x in (title, published, notes)): raise ValueError('Invalid release text')
    return {'version': v, 'tag_name': 'v' + v, 'draft': False, 'prerelease': False,
            'name': title[:500], 'published_at': published, 'body': notes[:100000],
            'html_url': url, 'assets': assets}


def fetch_release(timeout=TIMEOUT):
    # Fixed public endpoint and generic headers; no API key or user data is sent.
    request = urllib.request.Request(API, headers={'Accept': 'application/vnd.github+json',
        'User-Agent': 'word-format-rush-update-check', 'X-GitHub-Api-Version': '2022-11-28'})
    with urllib.request.urlopen(request, timeout=timeout) as response:
        raw = response.read(MAX_BYTES + 1)
    if len(raw) > MAX_BYTES: raise ValueError('Release response too large')
    return json.loads(raw)


def read_state(path):
    state = {'schema': 1, 'enabled': True, 'reminders': True}
    if not path.exists(): return state
    if path.stat().st_size > MAX_BYTES: raise ValueError('Cache too large')
    data = json.loads(path.read_text(encoding='utf-8'))
    if not isinstance(data, dict) or data.get('schema') != 1: raise ValueError('Invalid cache schema')
    for field in ('enabled', 'reminders'):
        if type(data.get(field, True)) is not bool: raise ValueError('Invalid preference')
        state[field] = data.get(field, True)
    for field in ('last_attempt', 'checked_at', 'notified_at'):
        value = data.get(field, 0)
        if type(value) not in (int, float) or not 0 <= value <= 253402300799: raise ValueError('Invalid cache time')
        state[field] = value
    if data.get('release'): state['release'] = release_info(data['release'])
    if data.get('notified_version'): state['notified_version'] = normalized(data['notified_version'])
    if data.get('last_error') in ('network_unavailable', 'timeout', 'rate_limited', 'http_error', 'release_not_found', 'invalid_response'):
        state['last_error'] = data['last_error']
    return state


def _probe(*, version_file=VERSION_FILE, cache_dir=None, refresh=False, task=False, skip=False,
          enabled=None, reminders=None, mark_notified=None, now=None, fetch=None):
    """Fetch metadata only. All outcomes are evaluated by _decide before returning."""
    now = time.time() if now is None else now
    fetch = fetch_release if fetch is None else fetch
    result = {'status': 'unavailable', 'continue_task': True, 'should_notify': False,
              'source': 'none', 'fresh': False, 'checked_at': None, 'latest_release': None,
              'release_page': RELEASES + '/latest'}
    try:
        current = normalized(Path(version_file).read_text(encoding='utf-8').strip())
    except (OSError, ValueError):
        result.update(status='invalid_local_version', error='Cannot read a stable version from this installation VERSION file')
        return result
    result['current_version'] = current
    if skip:
        result['status'] = 'skipped'
        return result
    directory = Path(cache_dir) if cache_dir is not None else cache_directory()
    path, lock = directory / 'state.json', directory / 'check.lock'
    acquired = False
    try:
        directory.mkdir(parents=True, exist_ok=True)
        # Concurrent task starts must not all call GitHub. No polling or background worker.
        try:
            if lock.exists() and now - lock.stat().st_mtime > 60: lock.unlink()
            fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
            os.close(fd)
            acquired = True
        except FileExistsError:
            result['status'] = 'check_in_progress'
            return result
        try:
            state = read_state(path)
        except (OSError, ValueError):
            # Do not overwrite unreadable preferences or accidentally re-enable checks.
            if not refresh:
                result['error'] = 'cache_unreadable'
                return result
            state = {'schema': 1, 'enabled': True, 'reminders': True}
            result['cache_warning'] = 'Manual refresh used without replacing the unreadable cache'
        writable = 'cache_warning' not in result
        if writable and state.get('release') and state.get('checked_at'):
            _remember_requirement(directory, state['release'], current, state['checked_at'], result)
        if enabled is not None or reminders is not None or mark_notified is not None:
            if not writable: return result
            if enabled is not None: state['enabled'] = enabled
            if reminders is not None: state['reminders'] = reminders
            if mark_notified is not None:
                target = normalized(mark_notified)
                if (state.get('release', {}).get('version') != target or series(target)!=series(current)
                        or version(target)<=version(current)):
                    raise ValueError('Only the last verified release can be marked as notified')
                state.update(notified_version=target, notified_at=now)
            write_receipt(path, state)
            result['status'] = 'settings_updated'
            return result
        if not state['enabled'] and not refresh:
            result['status'] = 'disabled'
            return result
        attempt = state.get('last_attempt', 0)
        due = refresh or task or not attempt or not -60 <= now - attempt < INTERVAL
        if due:
            state['last_attempt'] = now
            if writable:
                try: write_receipt(path, state)  # Persist attempt BEFORE I/O, including failures.
                except OSError:
                    result['cache_warning'] = 'cache_unwritable'
                    if not refresh: return result
                    writable = False
            error = None
            try:
                info = release_info(fetch(TIMEOUT))
            except urllib.error.HTTPError as exc:
                error = ('rate_limited' if exc.code in (403, 429) else
                         'release_not_found' if exc.code == 404 else 'http_error')
            except TimeoutError:
                error = 'timeout'
            except (urllib.error.URLError, ConnectionError, OSError) as exc:
                error = 'timeout' if isinstance(getattr(exc, 'reason', None), TimeoutError) else 'network_unavailable'
            except (ValueError, TypeError, KeyError):
                error = 'invalid_response'
            if error:
                state['last_error'] = error
            else:
                _remember_requirement(directory, info, current, now, result)
                state.update(release=info, checked_at=now)
                state.pop('last_error', None)
            if writable:
                try: write_receipt(path, state)
                except OSError: result['cache_warning'] = 'cache_unwritable'
            result['source'] = 'network'
        else:
            result['source'] = 'cache'
        result.update(checked_at=timestamp(state.get('checked_at')), last_attempt=timestamp(state.get('last_attempt')),
                      latest_release=state.get('release'))
        if state.get('last_error'):
            result['error'] = state['last_error']
            return result  # A stale known release is not evidence of being up to date.
        if not state.get('release'):
            result['error'] = 'No confirmed release information'
            return result
        result['fresh'] = 0 <= now - state['checked_at'] < INTERVAL
        if not result['fresh']:
            result['error'] = 'No fresh release information'
            return result
        latest = state['release']['version']
        result['status'] = ('update_available' if version(current) < version(latest) else
                            'ahead' if version(current) > version(latest) else 'up_to_date')
        result['should_notify'] = (result['status'] == 'update_available' and state['reminders']
                                   and state.get('notified_version') != latest)
        return result
    except (OSError, ValueError):
        result.update(error='local_settings_or_acknowledgment_failed')
        return result
    finally:
        if acquired:
            try: lock.unlink()
            except OSError: pass


# A series is (major, minor). This project's policy deliberately includes 0.x releases.
REQUIRED_EXIT = 5  # 3 already means review required in format_plan and verify
PREVIOUS_SERIES = 'required.json'
HEADING = re.compile(r'^\s{0,3}#{1,6}\s+\[?[vV]?(\d+\.\d+\.\d+)(?=$|[\]\s:：—–]|-\s)')
BULLET = re.compile(r'^\s*(?:[-*+]\s+|\d+[.)]\s+)(.+)')
CONTROL = re.compile(r'[\x00-\x1f\x7f-\x9f\u202a-\u202e\u2066-\u2069]')


def series(v):
    return version(v)[:2]


def highlights(release, installed):
    """Pick changes for the actual upgrade range, not older sections of a changelog."""
    latest = release['version']
    items = []
    section = None
    versioned = False
    fenced = False
    for line in release['body'].splitlines():
        line = line.strip()
        if line.startswith(('~~~', chr(96)*3)):
            fenced = not fenced
            continue
        if fenced:
            continue
        heading = HEADING.match(line)
        if heading:
            versioned = True
            section = heading[1]
            continue
        if line.startswith('#') or not line or line in ('---', '***'):
            continue
        bullet = BULLET.match(line)
        text = CONTROL.sub(' ', bullet[1] if bullet else line).strip()
        if text:
            items.append((section, bool(bullet), text))
    sections = {}
    for label, bullet, text in items:
        if versioned and not label:
            continue
        try:
            number = version(label or latest)
        except ValueError:
            continue
        if version(installed) < number <= version(latest):
            sections.setdefault(number, []).append((bullet, text))
    changes = []
    for number in sorted(sections, reverse=True):
        entries = sections[number]
        lines = [text for bullet, text in entries if bullet] or [text for _, text in entries]
        for text in lines:
            prefix = ('v' + '.'.join(map(str, number)) + ' ') if len(sections)>1 else ''
            changes.append(prefix + text[:400] + ('…' if len(text)>400 else ''))
            if len(changes)==8:
                return changes
    return changes


def _remember_requirement(directory, info, current, now, result):
    """Latch a proven major/minor upgrade separately from mutable reminder preferences."""
    if series(info['version']) <= series(current):
        return
    floor = directory / PREVIOUS_SERIES
    try:
        known = _read_requirement(directory)
        if known and version(known['version']) >= version(info['version']):
            return
        write_receipt(floor, {'schema': 1, 'version': info['version'], 'checked_at': now})
    except (OSError, ValueError):
        result['cache_warning'] = 'Cannot persist the required version separately. Check storage before going offline.'


def _read_requirement(directory):
    path = directory / PREVIOUS_SERIES
    if not path.exists():
        return None
    if path.stat().st_size > 4096:
        raise ValueError('Invalid required version record')
    saved = json.loads(path.read_text(encoding='utf-8'))
    if (not isinstance(saved, dict) or saved.get('schema') != 1
            or type(saved.get('checked_at')) not in (float,int)
            or not 0 < saved['checked_at'] <= 253402300799):
        raise ValueError('Invalid required version record')
    return {'version': normalized(saved.get('version')), 'checked_at': saved['checked_at']}


def _decide(result, directory):
    """Run on every return path, including disabled checks, stale caches and timeouts."""
    current = result.get('current_version')
    info = result.get('latest_release')
    record = None
    try:
        record = _read_requirement(directory)
    except (OSError, ValueError):
        result['cache_warning'] = 'The required version record could not be read.'
    if not info:
        try:
            saved = read_state(directory / 'state.json')
            if saved.get('release') and saved.get('checked_at'):
                info = saved['release']
                if current and series(info['version']) > series(current):
                    result.update(latest_release=info, checked_at=timestamp(saved['checked_at']), source='cache')
        except (OSError, ValueError):
            pass
    target = info['version'] if info else None
    if record and (not current or series(record['version'])>series(current)) and (
            not target or version(record['version']) > version(target)):
        target = record['version']
    required = bool(target and ((current and series(target)>series(current)) or
                                (not current and record)))
    result.update(update_level='none', changes=[], notice='', warning='')
    if required:
        was = result['status']
        result.update(status='update_required', check_status=was, continue_task=False,
                      update_level='required', should_notify=True, required_version=target,
                      minimum_version='.'.join(map(str, series(target)))+'.0')
        if record:
            result['required_checked_at'] = timestamp(record['checked_at'])
        local = 'v'+current if current else '版本未知'
        result['notice'] = (f'【必须更新】Word 紧急排版 当前 {local}，已确认跨系列更新 v{target}。'
                            f'升级到 v{result["minimum_version"]} 或更新版本并重新加载后，才能继续使用。')
    elif result['status']=='update_available':
        result['update_level'] = 'patch'
        if result['should_notify']:
            result['notice'] = (f'【可选更新】Word 紧急排版 v{current} → v{info["version"]}。'
                                '可继续本次任务。')
    elif result['status'] not in ('up_to_date','ahead','settings_updated'):
        result['update_level'] = 'unknown'
        reason = result.get('error') or result['status']
        if reason == 'release_not_found':
            reason = '未找到公开的正式发行版'
        result['warning'] = (f'【当前版本未经确认】本次未核实最新正式版（{reason}）。'
                             '允许继续使用，请在联网后重新检查。')
    if result['update_level'] in ('patch','required'):
        result['update_target'] = target
        if current and info and info['version']==target:
            result['changes'] = highlights(info, current)
        if result['notice']:
            changes = '\n'.join('- '+s for s in result['changes'])
            result['notice'] += '\n'+(changes or '未获得该版本的具体变更，请查看正式发行说明。')
            result['notice'] += '\n'+RELEASES+'/tag/v'+target
            result['notice'] += '\n如需更新，可请 AI 升级并保留旧版备份。'
    return result


def check(*, version_file=VERSION_FILE, cache_dir=None, refresh=False, task=False, skip=False,
          enabled=None, reminders=None, mark_notified=None, now=None, fetch=None):
    directory = Path(cache_dir) if cache_dir is not None else cache_directory()
    result = _probe(version_file=version_file, cache_dir=directory, refresh=refresh, task=task, skip=skip,
                    enabled=enabled, reminders=reminders, mark_notified=mark_notified, now=now, fetch=fetch)
    return _decide(result, directory)


def _safe_check(**options):
    try:
        return check(**options)
    except Exception:
        # Unexpected checker failures must not expose credentials or erase a known requirement.
        result = dict(status='unavailable', error='check_failed', continue_task=True,
                      should_notify=False, fresh=False, source='none', checked_at=None, latest_release=None)
        try:
            result['current_version'] = normalized(VERSION_FILE.read_text(encoding='utf-8').strip())
        except (OSError,ValueError):
            pass
        return _decide(result, cache_directory())


def require_supported():
    """CLI guard, after argument parsing and before reading user inputs or doing any work."""
    try:
        install_guard.hold_for_command()
    except (OSError, ValueError, install_guard.Busy) as exc:
        print(f'【安装目录暂不可用】{exc}', file=sys.stderr, flush=True)
        raise SystemExit(install_guard.BUSY_EXIT)
    result = _safe_check(skip=os.environ.get('WFR_SKIP_NETWORK')=='1')
    message = result['notice'] or result['warning']
    if message:
        print(message, file=sys.stderr, flush=True)
    if not result['continue_task']:
        raise SystemExit(REQUIRED_EXIT)
    if result['update_level']=='patch' and result['should_notify']:
        # A direct CLI notice has now been displayed. The agent acknowledges its JSON separately.
        _safe_check(mark_notified=result['latest_release']['version'])


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--hold', action='store_true', help='Guard a PowerShell conversion until the parent closes stdin')
    mode.add_argument('--task', action='store_true', help='Start a new task with a live check if checks are enabled')
    mode.add_argument('--refresh', action='store_true', help='User-requested live check; overrides the 24-hour interval and disabled checks')
    mode.add_argument('--skip', action='store_true', help='Skip network access. Known mandatory updates still apply.')
    mode.add_argument('--disable-checks', dest='enabled', action='store_false', default=None)
    mode.add_argument('--enable-checks', dest='enabled', action='store_true')
    mode.add_argument('--disable-reminders', dest='reminders', action='store_false', default=None)
    mode.add_argument('--enable-reminders', dest='reminders', action='store_true')
    mode.add_argument('--mark-notified', metavar='VERSION', help='Record a version only after the agent actually showed its update notice')
    args = parser.parse_args(argv)
    options = vars(args)
    if options.pop('hold'):
        require_supported()
        print('WFR_READY', flush=True)
        sys.stdin.buffer.read(1)
        return 0
    if os.environ.get('WFR_SKIP_NETWORK')=='1' and not any((args.refresh,args.enabled is not None,
                                                           args.reminders is not None,args.mark_notified)):
        options['skip'] = True
    if args.task or options.get('skip'):
        try:
            install_guard.hold_for_command()
        except (OSError, ValueError, install_guard.Busy) as exc:
            print(json.dumps(dict(status='installation_busy', continue_task=False, error=str(exc))))
            return install_guard.BUSY_EXIT
    result = _safe_check(**options)
    print(json.dumps(result, ensure_ascii=not (getattr(sys.stdout,'encoding','') or '').lower().startswith('utf')))
    return 0 if result['continue_task'] else REQUIRED_EXIT


if __name__ == '__main__':
    raise SystemExit(main())
