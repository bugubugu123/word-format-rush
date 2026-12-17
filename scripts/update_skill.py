"""Preview a stable update, or install exactly the user-approved version with rollback."""
from __future__ import annotations
import argparse
import importlib.util
import json
import os
from pathlib import Path
import re
import stat
import shutil
import subprocess
import sys
import tempfile
import uuid

if __name__ == '__main__':
    sys.path.insert(0, str(Path(__file__).resolve().parent))
import check_update as policy
import install_guard as guard
import release_bundle as bundle

ROOT = Path(__file__).resolve().parents[1]
JOURNAL = 'pending.json'
PREVIOUS = 'previous'
TX = r'v[0-9]+\.[0-9]+\.[0-9]+-[0-9a-f]{32}'


WORK_FILES = {'.doc', '.docx', '.docm', '.dot', '.dotx', '.dotm', '.rtf', '.odt', '.wps', '.pdf',
              '.bib', '.ris', '.enw', '.rdf', '.sqlite', '.xlsx', '.xls', '.pptx', '.ppt', '.csv'}
ENTRY_POINTS = ('audit', 'format_plan', 'layout', 'verify', 'handoff', 'proof',
                'check_update', 'update_skill')


def _tree(root):
    """No redirects, checkouts, embedded environments, or user work files in the switch."""
    guard.plain(root)
    if root.resolve() != root or not root.is_dir():
        raise ValueError('Cannot identify a plain installation directory')
    files = {}
    for directory, children, names in os.walk(root, onerror=_raise):
        for name in children + names:
            p = Path(directory) / name
            attrs = guard.plain(p)
            if (name.lower() in ('.git', '.venv', 'venv', 'pyvenv.cfg', 'run.json')
                    or p.suffix.lower() in WORK_FILES):
                raise ValueError('Installation contains a checkout, environment or user data. Keep it intact.')
            if stat.S_ISDIR(attrs.st_mode) or (p.parent.name == '__pycache__' and p.suffix == '.pyc'):
                continue
            if attrs.st_size > bundle.TOTAL_LIMIT or len(files) > 2048:
                raise ValueError('Unexpectedly large installation')
            files[p.relative_to(root).as_posix()] = bundle.sha(p.read_bytes())
    if not bundle.REQUIRED.issubset(files):
        raise ValueError('Missing files in the installation')
    return files


def _raise(exc):
    raise exc


def _fingerprint(files):
    return bundle.sha(json.dumps(files, sort_keys=True).encode('utf-8'))


def _probe(root, expected):
    # Use the new interpreter's module search path, never the launcher's loaded modules.
    # No user documents, COM automation, package installations or network requests.
    deps = []
    for module in ('docx', 'lxml'):
        spec = importlib.util.find_spec(module)
        if not spec or not spec.origin:
            raise ValueError('Run the updater with Python containing python-docx and lxml')
        deps.append(str(Path(spec.origin).parent.parent))
    code = """import contextlib, io, json, os, runpy, sys
scripts, docx_path, lxml_path, *commands = sys.argv[1:]
sys.path.insert(0, scripts)
sys.path.extend([docx_path, lxml_path])
os.environ['WFR_SKIP_NETWORK'] = '1'
import update_skill, check_update, integrity, rebuild
r = check_update.check(skip=True)
for command in commands:
    path = os.path.join(scripts, command+'.py')
    sys.argv[:] = [path, '--help']
    help_text = io.StringIO()
    try:
        with contextlib.redirect_stdout(help_text):
            runpy.run_path(path, run_name='__main__')
    except SystemExit as exit_info:
        if exit_info.code == 0 and '--help' in help_text.getvalue():
            continue
    raise RuntimeError(command)
print(json.dumps([str(update_skill.ROOT), r.get('current_version'), r['continue_task']]))
"""
    result = subprocess.run([sys.executable, '-I', '-B', '-S', '-X', 'utf8', '-c', code,
                             str(root / 'scripts'), *deps, *ENTRY_POINTS],
                            cwd=root.parent, stdin=subprocess.DEVNULL, capture_output=True, timeout=25)
    if result.returncode or json.loads(result.stdout) != [str(root), expected, True]:
        failed = [name for name in ENTRY_POINTS if (name + '.py').encode() in result.stderr]
        raise ValueError('Offline startup or version check failed' +
                         (' in ' + ', '.join(failed) if failed else ''))


def _check_powershell(root):
    # Parse the adapter when PowerShell 7 is available. Do not start Word.
    shell = shutil.which('pwsh')
    if not shell:
        return
    command = """
$errors = $null
$tokens = $null
$null = [System.Management.Automation.Language.Parser]::ParseFile(
    $env:WFR_CHECK_SCRIPT, [ref]$tokens, [ref]$errors)
if ($errors.Count) { exit 1 }
"""
    env = dict(os.environ, WFR_CHECK_SCRIPT=str(root / 'scripts' / 'word.ps1'))
    proc = subprocess.run([shell, '-NoProfile', '-NonInteractive', '-Command', command], env=env,
                          stdin=subprocess.DEVNULL, capture_output=True, timeout=15)
    if proc.returncode:
        raise ValueError('PowerShell syntax check failed for word.ps1')


def _validate(root, version, expected):
    if _tree(root) != expected:
        raise ValueError('Files changed before the startup check')
    _check_powershell(root)
    _probe(root, version)
    if _tree(root) != expected:
        raise ValueError('Installed files differ from the verified ZIP')


def _move(source, target):
    """Only callers with verified absolute paths under the installation and its store."""
    guard.plain(source)
    if (not source.is_dir() or source.resolve() != source or target.resolve() != target
            or os.path.lexists(target) or not target.parent.is_dir()
            or source.stat().st_dev != target.parent.stat().st_dev):
        raise ValueError('Directory switch cannot proceed without overwriting or redirecting files')
    source.rename(target)


def _finish(home, tx, entry, status):
    policy.write_receipt(tx / 'result.json', dict(entry, status=status))
    (home / JOURNAL).unlink()


def _recover(root, home, expected_tx=None):
    """Only restore the recorded previous tree. Never overwrite an unrecognized path."""
    journal = home / JOURNAL
    if not os.path.lexists(journal):
        return {'status': 'nothing_to_recover'}
    if guard.plain(journal).st_size > 4096:
        raise ValueError('Invalid pending update record')
    entry = json.loads(journal.read_text(encoding='utf-8'))
    if (not isinstance(entry, dict) or entry.get('installation') != str(root)
            or not re.fullmatch(TX, entry.get('transaction', ''))):
        raise ValueError('The recovery record is for a different installation')
    tx = home / entry['transaction']
    if expected_tx is not None and tx != expected_tx:
        raise ValueError('Only the recorded backup may recover this installation')
    guard.plain(tx)
    previous = tx / PREVIOUS
    if os.path.lexists(previous):
        if _fingerprint(_tree(previous)) != entry['old_tree']:
            raise ValueError('The previous folder has changed. Preserve it for manual recovery.')
        if os.path.lexists(root):
            if _fingerprint(_tree(root)) != entry['new_tree']:
                raise ValueError('The installation changed during the switch. No manual edits overwritten.')
            _move(root, tx / 'failed')
        _move(previous, root)
    if _fingerprint(_tree(root)) != entry['old_tree']:
        raise ValueError('Original installation could not be verified')
    _finish(home, tx, entry, 'rolled_back')
    return dict(status='rolled_back', installation=str(root), restored_version=entry['from_version'],
                recovery_directory=str(tx), reload_required=True)


def _install(root, home, data, old, target, before, report):
    # Keep temporary extraction outside skills/. Its cleanup can never touch the old folder.
    with tempfile.TemporaryDirectory(dir=home, prefix='staging-') as temp:
        candidate = Path(temp) / guard.SKILL
        expected = bundle.extract(data, candidate, target)
        _validate(candidate, target, expected)
        if _tree(root) != before:
            raise ValueError('The installation changed while the package was being verified')
        tx = home / ('v' + old + '-' + uuid.uuid4().hex)
        tx.mkdir(mode=0o700)
        previous = tx / PREVIOUS
        entry = dict(installation=str(root), transaction=tx.name, from_version=old, to_version=target,
                     old_tree=_fingerprint(before), new_tree=_fingerprint(expected), sha256=bundle.sha(data))
        report.update(recovery_directory=str(tx), sha256=entry['sha256'])
        policy.write_receipt(home / JOURNAL, entry)
        try:
            _move(root, previous)
            _move(candidate, root)
            _validate(root, target, expected)
            if _tree(previous) != before:
                raise ValueError('The backup no longer matches the original installation')
            _finish(home, tx, entry, 'installed')
        except (Exception, KeyboardInterrupt) as exc:
            report.update(status='recovery_needed', backup=str(previous))
            restored = _recover(root, home, tx)
            report.update(restored)
            report.pop('backup', None)
            raise RuntimeError('Switch failed. Original files restored. Cause: ' + str(exc)) from exc
        report.update(status='installed', installed_version=target, backup=str(previous),
                      reload_required=True, startup_verified=True,
                      verified_entry_points=list(ENTRY_POINTS))


def _location(source, recover):
    # After a hard interruption between the renames, the old script is in previous/scripts/.
    if recover and source.name == PREVIOUS:
        tx = source.parent
        if tx.parent.name != guard.STORE or not re.fullmatch(TX, tx.name):
            raise ValueError('Unrecognized recovery location')
        return tx.parent.parent / 'skills' / guard.SKILL, tx
    if source.name != guard.SKILL or source.parent.name != 'skills':
        raise ValueError('Run the installed updater under skills/' + guard.SKILL)
    return source, None


def run(*, apply=None, recover=False):
    report = {'status': 'unchanged'}
    try:
        root, recovery_tx = _location(ROOT, recover)
        report['installation'] = str(root)
        if recover:
            with guard.gate(root, exclusive=True) as home:
                report['status'] = 'recovery_needed'
                report.update(_recover(root, home, recovery_tx))
            return report, 0
        if os.environ.get('WFR_SKIP_NETWORK') == '1':
            raise ValueError('Offline mode prevents a verified update')
        if apply is not None:
            apply = policy.normalized(apply)
        with guard.gate(root, exclusive=apply is not None) as home:
            if home is not None and os.path.lexists(home / JOURNAL):
                raise guard.Busy('Recover the interrupted update before starting a new one')
            state = policy.check(version_file=root / 'VERSION', refresh=True, fetch=bundle.latest)
            if state.get('cache_warning'):
                report['cache_warning'] = state['cache_warning']
            info = state.get('latest_release')
            report.update(current_version=state.get('current_version'), update_level=state['update_level'],
                          changes=state['changes'], task_allowed_before_update=state['continue_task'])
            if not info or state['source'] != 'network' or not state['fresh'] or state.get('error'):
                raise ValueError('A fresh stable release could not be confirmed: ' +
                                 str(state.get('error') or state['status']))
            target, old = info['version'], state['current_version']
            report.update(latest_version=target, release=info['html_url'])
            if state.get('required_version', target) != target:
                raise ValueError('Latest release conflicts with a previously confirmed required version')
            if policy.version(target) <= policy.version(old):
                report.update(status='ahead' if target != old else 'up_to_date')
                return report, 0
            if apply is None:
                report['status'] = 'approval_needed'
                return report, 0
            if target != apply:
                raise ValueError('Latest release differs from the approved version. Review the changed release.')
            before = _tree(root)
            if policy.normalized((root / 'VERSION').read_text(encoding='utf-8').strip()) != old:
                raise ValueError('The installed version changed during this check')
            data = bundle.download(info)
            _install(root, home, data, old, target, before, report)
        return report, 0
    except guard.Busy as exc:
        report.update(status='busy', error=str(exc))
        return report, guard.BUSY_EXIT
    except (Exception, KeyboardInterrupt) as exc:
        # Do not echo temporary signed download URLs, query strings or subprocess output.
        message = str(exc) if isinstance(exc, (ValueError, RuntimeError, OSError)) else type(exc).__name__
        report['error'] = message.split('?')[0][:500]
        return report, 1


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--apply', metavar='VERSION', help='Install this exact latest stable version after approval')
    mode.add_argument('--recover', action='store_true', help='Restore the recorded interrupted update offline')
    args = parser.parse_args(argv)
    # Avoid holding a Windows working directory handle inside the tree being replaced.
    if Path.cwd().resolve().is_relative_to(ROOT):
        os.chdir(ROOT.parent)
    result, code = run(**vars(args))
    print(json.dumps(result, ensure_ascii=True))
    return code


if __name__ == '__main__':
    raise SystemExit(main())
