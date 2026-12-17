"""Use synthetic releases, fresh preferences and subprocesses. Never contact live services."""
import contextlib
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
from unittest.mock import Mock, patch

SCRIPTS = Path(__file__).resolve().parents[1] / 'scripts'
sys.path.insert(0, str(SCRIPTS))
import check_update as U


def release(v, body=None):
    return dict(tag_name='v'+v, published_at='2026-12-17T01:00:00Z',
                html_url=U.RELEASES+'/tag/v'+v, draft=False, prerelease=False,
                body=body if body is not None else '# v'+v+'\n- 修复图号核对\n- 校对交叉引用')


class PolicyTests(unittest.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)
        isolated = patch.object(U.install_guard, 'HERE', self.root)
        isolated.start()
        self.addCleanup(isolated.stop)
        self.cache = self.root / 'cache'
        self.version = self.root / 'VERSION'
        self.version.write_text('0.1.1', encoding='utf-8')
        self.fetch = Mock(return_value=release('0.1.2'))
        self.now = time.time()

    def check(self, **kw):
        return U.check(version_file=self.version, fetch=self.fetch,
                       now=kw.pop('now',self.now), cache_dir=self.cache, **kw)

    def confirm(self, latest='0.2.0'):
        self.fetch.return_value = release(latest)
        return self.check(task=True)

    def blocked(self, out):
        self.assertEqual(out['status'], 'update_required')
        self.assertFalse(out['continue_task'])
        self.assertTrue(out['should_notify'])
        self.assertEqual(out['update_level'], 'required')
        self.assertIn('必须更新',out['notice'])

    def test_patch_shows_precise_changes_and_can_continue(self):
        out = self.check(task=True)
        self.assertTrue(out['continue_task'])
        self.assertEqual(out['update_level'],'patch')
        self.assertEqual(out['changes'],['修复图号核对','校对交叉引用'])
        self.assertIn('v0.1.1 → v0.1.2',out['notice'])
        self.assertIn('校对交叉引用',out['notice'])
        self.assertIn(U.RELEASES+'/tag/v0.1.2',out['notice'])
        self.check(mark_notified='0.1.2')
        self.assertFalse(self.check(task=True)['should_notify'])
        self.assertEqual(self.check()['notice'],'')
        self.assertTrue(self.confirm('0.1.3')['should_notify'])

    def test_cumulative_release_notes_exclude_stale_and_future_changes(self):
        body = ('# v0.1.4\n- 未来\n# v0.1.3 — 新版\n- 修复第三项\n'
                '## v0.1.2\n- 修复第二项\n# v0.1.1\n- 旧内容\n')
        self.fetch.return_value = release('0.1.3',body)
        self.assertEqual(self.check()['changes'],['v0.1.3 修复第三项','v0.1.2 修复第二项'])

    def test_empty_notes_do_not_invent_details(self):
        self.fetch.return_value = release('0.1.2','')
        out = self.check()
        self.assertEqual(out['changes'],[])
        self.assertIn('正式发行说明',out['notice'])

    def test_invalid_or_prerelease_is_not_a_requirement(self):
        for bad in (dict(draft=True),dict(prerelease=True),dict(tag_name='v0.2.0-beta.1'),
                    dict(html_url=U.RELEASES+'/tag/v0.1.1')):
            data=release('0.2.0')
            data.update(bad)
            self.fetch.return_value=data
            out=self.check(refresh=True)
            self.assertTrue(out['continue_task'])
            self.assertIn('未经确认',out['warning'])
        self.assertFalse((self.cache/U.PREVIOUS_SERIES).exists())

    def test_task_uses_live_check_and_subcommands_share_cache(self):
        self.check(task=True)
        self.fetch.return_value=release('0.2.0')
        self.assertEqual(self.check()['source'],'cache')
        self.blocked(self.check(task=True))
        self.blocked(self.check())
        self.assertEqual(self.fetch.call_count,2)

    def test_requirement_is_by_series_even_after_skipped_releases(self):
        for tag,floor in [('0.2.0','0.2.0'),('0.2.8','0.2.0'),('0.10.2','0.10.0'),('1.0.2','1.0.0')]:
            with self.subTest(tag=tag):
                out=self.confirm(tag)
                self.blocked(out)
                self.assertEqual(out['minimum_version'],floor)
                self.assertEqual(out['required_version'],tag)

    def test_acknowledgement_cannot_suppress_or_override_required_update(self):
        self.check()
        self.check(mark_notified='0.1.2')
        self.check(reminders=False)
        self.blocked(self.confirm())
        self.blocked(self.check(mark_notified='0.2.0'))
        self.blocked(self.check())
        self.assertNotEqual(U.read_state(self.cache/'state.json').get('notified_version'),'0.2.0')

    def test_skip_disable_or_lock_does_not_clear_known_floor(self):
        self.confirm()
        self.blocked(self.check(enabled=False))
        self.blocked(self.check(task=True))
        self.blocked(self.check(skip=True))
        (self.cache/'check.lock').touch()
        self.blocked(self.check())
        self.assertEqual(self.fetch.call_count,1)

    def test_no_network_unconfirmed_is_allowed_with_warning(self):
        self.fetch.side_effect=TimeoutError()
        out=self.check(task=True)
        self.assertEqual(out['status'],'unavailable')
        self.assertFalse(out['fresh'])
        self.assertTrue(out['continue_task'])
        self.assertIn('当前版本未经确认',out['warning'])

    def test_patch_cached_then_offline_warns_and_continues(self):
        self.check()
        self.fetch.side_effect=TimeoutError()
        out=self.check(task=True)
        self.assertIn('未经确认',out['warning'])
        self.assertTrue(out['continue_task'])
        self.assertFalse(out['should_notify'])

    def test_confirmed_requirement_survives_timeout_and_cache_expiration(self):
        self.confirm()
        self.fetch.side_effect=TimeoutError()
        out=self.check(now=self.now+5*U.INTERVAL)
        self.blocked(out)
        self.assertFalse(out['fresh'])
        self.assertEqual(out['error'],'timeout')

    def test_corrupt_preferences_or_old_releases_cannot_clear_known_requirement(self):
        self.confirm('0.2.3')
        self.blocked(self.confirm('0.1.5'))
        (self.cache/'state.json').write_text('broken')
        self.blocked(self.check())
        self.assertEqual((self.cache/'state.json').read_text(),'broken')

    def test_legacy_cache_prevents_offline_bypass(self):
        self.confirm()
        (self.cache/U.PREVIOUS_SERIES).unlink()
        self.blocked(self.check(skip=True))
        self.fetch.side_effect=TimeoutError()
        self.blocked(self.check(task=True))

    def test_new_series_unblocks_and_can_have_optional_patch(self):
        self.confirm('0.2.2')
        self.version.write_text('0.2.0')
        out=self.check()
        self.assertEqual(out['update_level'],'patch')
        self.assertTrue(out['continue_task'])
        self.version.write_text('0.2.2')
        self.assertEqual(self.check()['status'],'up_to_date')
        self.version.write_text('0.2.4')
        self.assertEqual(self.check()['status'],'ahead')
        self.version.write_text('0.1.9')
        self.blocked(self.check(skip=True))

    def test_only_patch_reminders_can_be_muted(self):
        self.check(reminders=False)
        out=self.check(task=True)
        self.assertFalse(out['should_notify'])
        self.assertEqual(out['notice'],'')
        self.blocked(self.confirm())

    def test_unexpected_error_preserves_known_requirement(self):
        self.confirm()
        with patch.object(U,'check',side_effect=RuntimeError('unexpected')), \
             patch.object(U,'cache_directory',return_value=self.cache), \
             patch.object(U,'VERSION_FILE',self.version):
            self.blocked(U._safe_check())

    def test_patch_notice_is_acknowledged_after_direct_cli_display(self):
        self.check()
        err=io.StringIO()
        with patch.object(U,'_safe_check',side_effect=self.check), contextlib.redirect_stderr(err), \
             patch.dict(os.environ, {'WFR_SKIP_NETWORK':'0'}):
            U.require_supported()
            U.require_supported()
        self.assertEqual(err.getvalue().count('可选更新'),1)
        self.assertIn('修复图号核对',err.getvalue())

    def test_direct_cli_offline_warning_and_success(self):
        self.fetch.side_effect=TimeoutError()
        out=self.check()
        err=io.StringIO()
        with patch.object(U,'_safe_check',return_value=out), contextlib.redirect_stderr(err):
            U.require_supported()
        self.assertIn('当前版本未经确认',err.getvalue())

    def test_released_notes_have_current_section_with_concrete_changes(self):
        root = SCRIPTS.parent
        local=U.normalized((root/'VERSION').read_text(encoding='utf8').strip())
        notes=(root/'RELEASE_NOTES.md').read_text(encoding='utf-8-sig')
        self.assertEqual(U.HEADING.match(notes.splitlines()[0])[1],local)
        self.assertTrue(U.highlights(U.release_info(release(local,notes)),'0.0.0'))


class ProtectedCLI(unittest.TestCase):
    def setUp(self):
        td=tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root=Path(td.name)
        # Test the actual shipping scripts. The fixture uses a separate installed VERSION and app cache.
        self.scripts=self.root/'copy'/'scripts'
        shutil.copytree(SCRIPTS,self.scripts,ignore=shutil.ignore_patterns('__pycache__'))
        self.version=self.scripts.parent/'VERSION'
        self.version.write_text('0.1.1',encoding='utf8')
        self.cache=self.root/'WordFormatRush'/'updates'
        U.check(version_file=self.version,cache_dir=self.cache,fetch=lambda timeout:release('0.2.0'))
        self.env=dict(os.environ,LOCALAPPDATA=str(self.root),XDG_CACHE_HOME=str(self.root),
                      WFR_SKIP_NETWORK='1',PYTHONDONTWRITEBYTECODE='1',PYTHONUTF8='1')

    def cli(self,module,*args):
        return subprocess.run([sys.executable,'-B','-X','utf8',str(self.scripts/(module+'.py')),*args],
                              cwd=self.root,capture_output=True,encoding='utf8',timeout=20,env=self.env)

    def test_check_update_exit_code_and_upgrade(self):
        before=self.cli('check_update','--task')
        self.assertEqual(before.returncode,U.REQUIRED_EXIT,before.stderr)
        self.assertEqual(json.loads(before.stdout)['status'],'update_required')
        self.assertEqual(self.cli('check_update','--skip').returncode,U.REQUIRED_EXIT)
        self.version.write_text('0.2.0',encoding='utf8')
        after=self.cli('check_update','--skip')
        self.assertEqual(after.returncode,0,after.stderr)
        self.assertTrue(json.loads(after.stdout)['continue_task'])

    def test_help_is_available_even_when_blocked(self):
        self.assertEqual(self.cli('audit','--help').returncode,0)
        self.assertEqual(self.cli('check_update','--help').returncode,0)

    @unittest.skipUnless(shutil.which('pwsh'), 'PowerShell 7 required')
    def test_conversion_is_blocked_before_any_document_path_is_read(self):
        command=[shutil.which('pwsh'), '-NoProfile', '-NonInteractive', '-File',
                 str(self.scripts/'word.ps1'), '-Python', sys.executable, '-Source', 'invalid']
        process = subprocess.run(command, cwd=self.root, env=self.env, capture_output=True, timeout=25)
        self.assertNotEqual(process.returncode, 0)
        self.assertIn(b'guard exit code 5', process.stderr)
        self.assertNotIn(b'qualified local drive',process.stderr)
        self.assertIn(b'v0.2.0',process.stderr)

    def test_all_work_entry_points_stop_before_input_access(self):
        cases=[
            ('audit', 'input --json audit.json --media images'),
            ('format_plan', 'summarize input plan'),
            ('format_plan', 'apply input plan candidate'),
            ('layout', 'scan input --json scan.json'),
            ('layout', 'apply template input candidate --rule body:0=0'),
            ('handoff', 'start input --work work'),
            ('handoff', 'deliver work candidate --report report --new final'),
            ('verify', 'input candidate --report report'),
            ('proof', 'input pages'),
            ('check_update', '--hold')]
        before=list(self.root.iterdir())
        for command,args in cases:
            with self.subTest(command=command,args=args):
                completed=self.cli(command,*args.split())
                self.assertEqual(completed.returncode,U.REQUIRED_EXIT,completed.stderr)
                self.assertIn('必须更新',completed.stderr)
                self.assertIn('v0.2.0',completed.stderr)
                self.assertEqual(completed.stdout,'')
                self.assertEqual(before,list(self.root.iterdir()))


if __name__ == '__main__':
    unittest.main()
