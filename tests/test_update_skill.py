"""Isolated installation tests. No GitHub requests or Word access."""
from __future__ import annotations
import hashlib
import io
import json
import os
import shutil
from pathlib import Path
import stat
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

SCRIPTS = Path(__file__).resolve().parents[1] / 'scripts'
sys.path.insert(0, str(SCRIPTS))
import check_update as C
import install_guard as G
import release_bundle as B
import update_skill as U


def _contents(version):
    files = {key: b'fixture' for key in B.REQUIRED}
    files['scripts/word.ps1'] = (SCRIPTS/'word.ps1').read_bytes()
    for s in SCRIPTS.glob('*.py'):
        files['scripts/' + s.name] = s.read_bytes()
    files['SKILL.md'] = b'---\nname: word-format-rush\ndescription: test\n---\n'
    files['VERSION'] = (version + '\n').encode('ascii')
    return files


def _zip(files, extra=None):
    mem = io.BytesIO()
    with zipfile.ZipFile(mem, 'w', compression=zipfile.ZIP_DEFLATED) as z:
        for name, body in files.items():
            z.writestr(G.SKILL + '/' + name, body)
        if extra:
            z.writestr(extra, b'unexpected file')
    return mem.getvalue()


class UpdateTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name).resolve()
        self.root = self.base / 'skills' / G.SKILL
        self.home = G.store(self.root)
        self.cache = self.base / 'cache'
        self.old = _contents('0.1.2')
        self.old['custom-settings.txt'] = b'local only'
        self.old['scripts/obsolete.py'] = b'# obsolete'
        for name, body in self.old.items():
            out = self.root / name
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_bytes(body)
        self.original = U._tree(self.root)
        self.files = _contents('0.1.3')
        self.files['scripts/added.py'] = b'# this version only'
        self.release()
        self.patchenv = patch.dict(os.environ, LOCALAPPDATA=str(self.cache), XDG_CACHE_HOME=str(self.cache),
                                   PYTHONDONTWRITEBYTECODE='1', WFR_SKIP_NETWORK='0')
        self.patchenv.start()
        self.addCleanup(self.patchenv.stop)
        self.replace(U, 'ROOT', self.root)
        self.network = self.replace(B, '_get', side_effect=self.get)

    def replace(self, obj, key, *args, **kwargs):
        handle = patch.object(obj, key, *args, **kwargs)
        self.addCleanup(handle.stop)
        return handle.start()

    def release(self, version='0.1.3', data=None, sums=None):
        tag = 'v' + version
        self.name = G.SKILL + '-' + tag + '.zip'
        self.package = data if data is not None else _zip(self.files)
        self.sums = sums if sums is not None else (B.sha(self.package) + '  ' + self.name + '\n').encode()
        self.assets = {B.SUMS: self.sums, self.name: self.package}
        self.url = C.RELEASES + '/download/' + tag + '/'
        self.info = dict(tag_name=tag, html_url=C.RELEASES + '/tag/' + tag,
                         published_at='2026-12-17T01:00:00Z', name='Release', body='- Example fixes',
                         draft=False, prerelease=False, assets=[
                            dict(name=k, size=len(v), browser_download_url=self.url + k,
                                 digest='sha256:' + hashlib.sha256(v).hexdigest()) for k, v in self.assets.items()])

    def get(self, url, limit, timeout):
        if url == C.API:
            return json.dumps(self.info).encode()
        self.assertTrue(url.startswith(self.url))
        return self.assets[url.removeprefix(self.url)]

    def command(self, script, *args, location=None):
        target = location or self.root
        return subprocess.run([sys.executable, '-B', '-X', 'utf8', str(target/'scripts'/script), *args],
                              cwd=self.base, capture_output=True, encoding='utf-8', timeout=20)

    def untouched(self):
        self.assertEqual(U._tree(self.root), self.original)
        self.assertFalse((self.home/U.JOURNAL).exists())
        self.assertFalse(list(self.home.glob('*/previous')))

    def fail_apply(self):
        result, code = U.run(apply='0.1.3')
        self.assertEqual(code, 1, result)
        self.assertEqual(result['status'], 'unchanged')
        self.untouched()
        return result

    def test_preview_and_version_pin(self):
        report, code = U.run()
        self.assertEqual((report['status'], code), ('approval_needed', 0))
        self.assertEqual(report['changes'], ['Example fixes'])
        self.assertEqual(self.network.call_count, 1)
        report, code = U.run(apply='0.1.4')
        self.assertNotEqual(code, 0)
        self.assertIn('approved version', report['error'])
        self.assertEqual(self.network.call_count, 2)
        self.untouched()

    def test_complete_install_and_next_process(self):
        report, code = U.run(apply='v0.1.3')
        self.assertEqual((report['status'], code), ('installed', 0), report)
        self.assertTrue(report['startup_verified'] and report['reload_required'])
        self.assertEqual(set(report['verified_entry_points']), set(U.ENTRY_POINTS))
        self.assertEqual(report['sha256'], B.sha(self.package))
        self.assertEqual(U._tree(self.root), {k: B.sha(v) for k, v in self.files.items()})
        backup = Path(report['backup'])
        self.assertNotIn(self.root.parent, backup.parents)
        self.assertEqual(U._tree(backup), self.original)
        self.assertTrue((backup/'custom-settings.txt').exists())
        self.assertFalse((self.root/'scripts'/'obsolete.py').exists())
        self.assertFalse((self.home/U.JOURNAL).exists())
        self.assertEqual(json.loads((backup.parent/'result.json').read_text())['status'], 'installed')
        child = self.command('check_update.py', '--skip')
        self.assertEqual(child.returncode, 0, child.stderr)
        self.assertEqual(json.loads(child.stdout)['current_version'], '0.1.3')
        self.assertEqual(U.run(apply='0.1.3')[0]['status'], 'up_to_date')
        self.assertEqual(self.network.call_count, 4)
        self.assertEqual(len(list(self.home.glob('*/previous'))), 1)

    def test_cross_series_success_and_guard_satisfied(self):
        self.files['VERSION'] = b'0.2.0'
        self.release('0.2.0')
        self.assertEqual(U.run()[0]['update_level'], 'required')
        self.assertEqual(self.command('check_update.py', '--skip').returncode, C.REQUIRED_EXIT)
        report, code = U.run(apply='0.2.0')
        self.assertEqual(code, 0, report)
        self.assertEqual(self.command('check_update.py', '--skip').returncode, 0)
        self.assertTrue((C.cache_directory()/C.PREVIOUS_SERIES).exists())

    def test_corrupt_preferences_do_not_trap_a_required_upgrade(self):
        C.cache_directory().mkdir(parents=True)
        broken = C.cache_directory()/'state.json'
        broken.write_bytes(b'broken')
        self.files['VERSION'] = b'0.2.0'
        self.release('0.2.0')
        preview, code = U.run()
        self.assertEqual((preview['status'], code), ('approval_needed', 0), preview)
        self.assertEqual(self.command('check_update.py', '--skip').returncode, C.REQUIRED_EXIT)
        installed, code = U.run(apply='0.2.0')
        self.assertEqual((installed['status'], code), ('installed', 0), installed)
        self.assertIn('cache_warning', installed)
        self.assertEqual(broken.read_bytes(), b'broken')
        self.assertEqual(self.command('check_update.py', '--skip').returncode, 0)

    def test_broken_business_entry_point_fails_before_the_switch(self):
        for script in ('audit', 'layout', 'handoff'):
            with self.subTest(name=script):
                changed = self.files.copy()
                changed['scripts/'+script+'.py'] = b'raise ImportError("broken")'
                self.release(data=_zip(changed))
                result=self.fail_apply()
                self.assertIn(script, result['error'])

    def test_known_newer_series_blocks_stale_approval(self):
        self.release('0.3.1')
        U.run()
        self.release()
        result = self.fail_apply()
        self.assertIn('conflicts', result['error'])
        self.assertEqual(self.network.call_count, 2)
        self.assertEqual(self.command('check_update.py', '--skip').returncode, C.REQUIRED_EXIT)

    def test_no_reinstall_or_downgrade(self):
        for v, expected in [('0.1.2', 'up_to_date'), ('0.1.1', 'ahead')]:
            self.release(v)
            self.assertEqual(U.run(apply=v)[0]['status'], expected)
        self.assertEqual(self.network.call_count, 2)
        self.untouched()

    def test_offline_blocks_install_without_requests(self):
        with patch.dict(os.environ, WFR_SKIP_NETWORK='1'):
            self.fail_apply()
            self.network.assert_not_called()
            child = self.command('update_skill.py', '--apply', '0.1.3')
            self.assertEqual(child.returncode, 1)
            self.assertIn('Offline', json.loads(child.stdout)['error'])

    def test_no_cached_download_after_network_failure(self):
        self.assertEqual(U.run()[0]['status'], 'approval_needed')
        self.network.side_effect = TimeoutError()
        self.assertIn('timeout', self.fail_apply()['error'])

    def test_bad_or_missing_asset_metadata(self):
        for bad in ({'browser_download_url': self.url+'unapproved.zip'}, {'size': B.ZIP_LIMIT+1},
                    {'digest': None}, {'digest': 'md5:abc'}, {'name':'other.zip'}):
            with self.subTest(bad=bad):
                self.release()
                self.info['assets'][1].update(bad)
                self.fail_apply()
        self.release()
        self.info['assets'].append(dict(self.info['assets'][1]))
        self.fail_apply()
        self.assertEqual(self.network.call_count, 6)

    def test_metadata_must_be_stable_and_canonical(self):
        for bad in ({'draft': True}, {'prerelease': True}, {'tag_name': '0.1.3'},
                    {'html_url': C.RELEASES + '/tag/0.1.3'}):
            with self.subTest(bad=bad):
                self.release()
                self.info.update(bad)
                self.fail_apply()
        self.assertEqual(self.network.call_count, 4)

    def test_no_foreign_redirects(self):
        redirect = B.GitHubRedirect()
        req = B.urllib.request.Request(self.url+self.name)
        for url in ('http://release-assets.githubusercontent.com/x', 'https://example.org/x',
                    'https://release-assets.githubusercontent.com@example.org/x',
                    'https://release-assets.githubusercontent.com.evil.test/x', 'file:///x'):
            with self.subTest(url=url), self.assertRaises(ValueError):
                redirect.redirect_request(req, None, 302, '', {}, url)
        good='https://release-assets.githubusercontent.com/x?signature=example'
        self.assertEqual(redirect.redirect_request(req, None, 302, '', {}, good).full_url, good)
        with self.assertRaises(ValueError):
            redirect.redirect_request(B.urllib.request.Request(C.API), None, 302, '', {}, good)

    def test_download_integrity_and_checksum_filename(self):
        self.assets[self.name] = self.package[:-1] + bytes([self.package[-1] ^ 1])
        self.fail_apply()
        self.release()
        self.assets[B.SUMS] = b'X' + self.sums[1:]
        self.fail_apply()
        self.release(sums=self.sums.replace(self.name.encode(), b'unrelated.zip'))
        self.fail_apply()
        self.release(sums=(B.sha(self.package)+'  '+self.name+'\n').encode()*2)
        self.fail_apply()
        self.release(data=b'not a zip')
        self.fail_apply()

    def test_archive_traversal_links_and_collisions(self):
        link = zipfile.ZipInfo(G.SKILL + '/scripts/link.py')
        link.external_attr = (stat.S_IFLNK | 0o777) << 16
        # ZipInfo on Windows normalizes slashes while creating a ZIP. Mutate both stored names.
        raw = _zip(self.files, G.SKILL+'/scripts/back/slash')
        self.release(data=raw.replace(b'/back/slash', b'/back\\slash'))
        self.fail_apply()
        for bad in ('../outside', 'C:/windows/file', 'x//y', 'file:stream',
                    'VERSION.', 'nul.txt', 'version', 'scripts/.git/HEAD', '__pycache__/x.pyc'):
            with self.subTest(name=bad):
                self.release(data=_zip(self.files, G.SKILL+'/'+bad))
                self.fail_apply()
        for bad in (link, 'foreign/f.txt', '/absolute'):
            self.release(data=_zip(self.files, bad))
            self.fail_apply()
        self.assertFalse((self.home/'outside').exists())

    def test_archive_size_bound(self):
        with patch.object(B, 'TOTAL_LIMIT', 100):
            with self.assertRaises(ValueError):
                B.extract(self.package, self.base/'extract', '0.1.3')
        self.assertFalse((self.base/'extract').exists())

    def test_wrong_inner_version_identity_missing_or_broken_module(self):
        for name, body in [('VERSION', b'0.1.4'), ('SKILL.md', b'---\nname: something-else\n---\n'),
                           ('scripts/links.py', b'broken syntax !!'), ('scripts/check_update.py', None),
                           ('scripts/update_skill.py', b'raise SystemExit(2)')]:
            with self.subTest(name=name):
                changed=self.files.copy()
                if body is None:
                    changed.pop(name)
                else:
                    changed[name]=body
                self.release(data=_zip(changed))
                self.fail_apply()

    def test_protect_user_data_and_developer_checkout(self):
        protected = ('.git', '.venv', 'unpublished.docx', 'draft.PDF', 'draft.rtf', 'unpublished.odt')
        for name in protected:
            special = self.root / name
            special.write_text('local')
            result, code = U.run(apply='0.1.3')
            self.assertEqual((code, result['status']), (1, 'unchanged'))
            self.assertEqual(special.read_text(), 'local')
            special.unlink()
        self.assertEqual(self.network.call_count, len(protected))
        self.untouched()

    def test_local_edit_in_flight_is_not_overwritten(self):
        original = B.download
        def edit(info):
            (self.root/'custom-settings.txt').write_bytes(b'edited')
            return original(info)
        with patch.object(B, 'download', side_effect=edit):
            report, code=U.run(apply='0.1.3')
        self.assertNotEqual(code, 0)
        self.assertIn('changed', report['error'])
        self.assertEqual((self.root/'custom-settings.txt').read_bytes(), b'edited')
        self.assertFalse(list(self.home.glob('*/previous')))

    def test_work_and_install_exclude_each_other(self):
        with G.gate(self.root):
            with G.gate(self.root):
                self.assertEqual(U.run(apply='0.1.3')[1], G.BUSY_EXIT)
        self.network.assert_not_called()
        with G.gate(self.root, exclusive=True):
            self.assertEqual(U.run(apply='0.1.3')[1], G.BUSY_EXIT)
            child = self.command('check_update.py', '--task')
            self.assertEqual(child.returncode, G.BUSY_EXIT, child.stderr)
            self.assertFalse(json.loads(child.stdout)['continue_task'])
            child = self.command('audit.py', 'ignore', '--json', 'blocked')
            self.assertEqual(child.returncode, G.BUSY_EXIT, child.stderr)
        self.untouched()

    def test_guard_child_blocks_update_until_conversion_finishes(self):
        env=dict(os.environ, WFR_SKIP_NETWORK='1')
        with subprocess.Popen([sys.executable,'-I','-B','-X','utf8',
                               str(self.root/'scripts'/'check_update.py'),'--hold'],
                              cwd=self.base, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE,env=env) as child:
            try:
                self.assertEqual(child.stdout.readline().strip(), b'WFR_READY')
                self.assertEqual(U.run(apply='0.1.3')[1], G.BUSY_EXIT)
                self.network.assert_not_called()
            finally:
                child.stdin.close()
                self.assertEqual(child.wait(timeout=10),0)
        with G.gate(self.root,exclusive=True):
            self.untouched()

    @unittest.skipUnless(shutil.which('pwsh'), 'PowerShell 7 required')
    def test_invalid_word_powershell_adapter_is_rejected_before_switch(self):
        corrupt=self.files.copy()
        corrupt['scripts/word.ps1']=b'function Broken-Command {'
        self.release(data=_zip(corrupt))
        self.assertIn('PowerShell syntax',self.fail_apply()['error'])

    def test_other_skills_cannot_impose_a_floor_or_supply_an_asset(self):
        other=self.cache/'ZoteroWordCitations'/'updates'
        other.mkdir(parents=True)
        prior=json.dumps(dict(schema=1,version='9.9.9',checked_at=1800000000))
        (other/C.PREVIOUS_SERIES).write_text(prior)
        self.assertNotEqual(C.cache_directory(),other)
        self.assertTrue(C.check(version_file=self.root/'VERSION',skip=True)['continue_task'])
        self.info['assets'][1]['browser_download_url']=self.url.replace(G.SKILL,'zotero-word-citations')+self.name
        self.fail_apply()
        self.assertEqual((other/C.PREVIOUS_SERIES).read_text(),prior)
        self.assertEqual(self.network.call_count,1)

    def test_switch_failure_restores_old_folder(self):
        original = U._move
        def failed(source, dest):
            if dest == self.root and source.name != U.PREVIOUS:
                raise PermissionError('in use')
            original(source, dest)
        with patch.object(U, '_move', side_effect=failed):
            report, code = U.run(apply='0.1.3')
        self.assertEqual((report['status'], code), ('rolled_back', 1), report)
        self.untouched()

    def test_post_activation_failure_preserves_known_requirement(self):
        self.files['VERSION'] = b'0.2.0'
        self.release('0.2.0')
        with patch.object(U, '_probe', side_effect=[None, ValueError('startup failed')]):
            report, code = U.run(apply='0.2.0')
        self.assertEqual((report['status'], code), ('rolled_back', 1), report)
        self.untouched()
        self.assertEqual(self.command('check_update.py', '--skip').returncode, C.REQUIRED_EXIT)
        self.assertTrue((Path(report['recovery_directory'])/'failed'/'VERSION').exists())

    def test_interruption_between_moves_recovers_via_backup_script_offline(self):
        original = U._move
        def abrupt(source, dest):
            original(source, dest)
            raise SystemExit(71)
        with patch.object(U, '_move', side_effect=abrupt), self.assertRaises(SystemExit):
            U.run(apply='0.1.3')
        self.assertFalse(self.root.exists())
        previous = next(self.home.glob('*/previous'))
        with patch.dict(os.environ, WFR_SKIP_NETWORK='1'):
            child=self.command('update_skill.py', '--recover', location=previous)
        self.assertEqual(child.returncode, 0, child.stderr+child.stdout)
        self.assertEqual(json.loads(child.stdout)['status'], 'rolled_back')
        self.untouched()
        self.assertEqual(U.run(recover=True)[0]['status'], 'nothing_to_recover')

    def test_interruption_after_activation_stops_tasks_until_recovery(self):
        with patch.object(U, '_probe', side_effect=[None,SystemExit(71)]), self.assertRaises(SystemExit):
            U.run(apply='0.1.3')
        child=self.command('check_update.py','--skip')
        self.assertEqual(child.returncode, G.BUSY_EXIT, child.stderr)
        self.assertEqual(U.run(apply='0.1.3')[1], G.BUSY_EXIT)
        child=self.command('update_skill.py','--recover')
        self.assertEqual(child.returncode, 0, child.stderr+child.stdout)
        self.assertEqual(json.loads(child.stdout)['status'], 'rolled_back')
        self.untouched()

    def test_unrecognized_recovery_data_never_moves_another_folder(self):
        self.home.mkdir()
        fake = dict(installation=str(self.root), transaction='../something')
        (self.home/U.JOURNAL).write_text(json.dumps(fake))
        report, code=U.run(recover=True)
        self.assertEqual(code, 1)
        self.assertIn('different installation', report['error'])
        self.network.assert_not_called()
        self.assertEqual(self.original, U._tree(self.root))


if __name__ == '__main__':
    unittest.main()
