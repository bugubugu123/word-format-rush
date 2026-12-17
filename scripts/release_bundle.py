"""Bounded, verified GitHub Release download and extraction. No shell or install hooks."""
from __future__ import annotations
import hashlib
import io
import json
from pathlib import Path
import re
import stat
import urllib.parse
import urllib.request
import zipfile

import check_update as policy
from install_guard import SKILL

SUMS = 'SHA256SUMS.txt'
ZIP_LIMIT = 32 * 1024 * 1024
TOTAL_LIMIT = 96 * 1024 * 1024
CDNS = ('release-assets.githubusercontent.com', 'objects.githubusercontent.com')
REQUIRED = {
    'SKILL.md', 'VERSION', 'requirements.txt', 'agents/openai.yaml',
    'references/commands.md', 'references/update-policy.md', 'references/formatting.md',
    'references/content.md', 'references/verification.md', 'references/cases.md',
    'references/licenses/updater-MIT.txt', 'scripts/word.ps1',
} | {'scripts/' + mod + '.py' for mod in (
    'check_update', 'update_skill', 'install_guard', 'release_bundle', 'integrity', 'rebuild',
    'audit', 'format_plan', 'layout', 'verify', 'handoff', 'proof',
)}


class GitHubRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        target = urllib.parse.urlsplit(newurl)
        if (req.full_url == policy.API or target.scheme != 'https'
                or target.netloc not in CDNS or target.fragment):
            raise ValueError('Unexpected download redirect')
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def _get(url, limit, timeout):
    if url != policy.API and not url.startswith(policy.RELEASES + '/download/'):
        raise ValueError('Invalid release endpoint')
    req = urllib.request.Request(url, headers={'User-Agent': SKILL + '-updater',
        'Accept': 'application/vnd.github+json' if url == policy.API else 'application/octet-stream'})
    with urllib.request.build_opener(GitHubRedirect()).open(req, timeout=timeout) as response:
        if response.status != 200:
            raise ValueError('Incomplete download')
        data = response.read(limit + 1)
    if len(data) > limit:
        raise ValueError('Release data exceeds size limit')
    return data


def latest(timeout):
    raw = json.loads(_get(policy.API, policy.MAX_BYTES, timeout))
    info = policy.release_info(raw)
    tag = info['tag_name']
    if raw['tag_name'] != tag or info['html_url'] != policy.RELEASES + '/tag/' + tag:
        raise ValueError('The release tag is inconsistent')
    return raw


def sha(data):
    return hashlib.sha256(data).hexdigest()


def download(info):
    """Require agreement between both API digests, the exact sums entry and ZIP bytes."""
    tag = 'v' + policy.normalized(info['version'])
    package = SKILL + '-' + tag + '.zip'
    assets = {}
    for name, cap in ((SUMS, 65536), (package, ZIP_LIMIT)):
        matches = [a for a in info['assets'] if a['name'] == name]
        if len(matches) != 1:
            raise ValueError('Missing or ambiguous official asset ' + name)
        asset = matches[0]
        url = policy.RELEASES + '/download/' + tag + '/' + name
        size, digest = asset['size'], asset['digest']
        if (asset['browser_download_url'] != url or type(size) is not int or not 0 < size <= cap
                or not isinstance(digest, str) or not re.fullmatch(r'sha256:[a-f0-9]{64}', digest)):
            raise ValueError('Invalid asset location, size or API digest for ' + name)
        assets[name] = (url, size, digest[7:])

    def checked(name):
        url, size, digest = assets[name]
        data = _get(url, size, 30)
        if len(data) != size or sha(data) != digest:
            raise ValueError('Download size or GitHub digest mismatch for ' + name)
        return data

    sums = checked(SUMS).decode('ascii').splitlines()
    if sums != [assets[package][2] + '  ' + package]:
        raise ValueError('SHA256SUMS.txt does not match the release ZIP')
    return checked(package)


def _name(member):
    # Our workflow writes regular files under a single ASCII package root, no directory entries.
    parts = member.orig_filename.split('/')
    if (len(parts) < 2 or parts[0] != SKILL or member.flag_bits & 1
            or member.orig_filename != member.filename or len(parts) > 16
            or stat.S_IFMT(member.external_attr >> 16) not in (0, stat.S_IFREG)
            or member.external_attr & (0x10 | 0x400)
            or member.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED)):
        raise ValueError('Unsupported archive entry')
    for part in parts[1:]:
        if (not re.fullmatch(r'[A-Za-z0-9_.-]{1,150}', part) or part.endswith('.')
                or part.lower() in ('.git', '.venv', '__pycache__') or part.lower().endswith('.pyc')
                or re.fullmatch(r'(?i:con|prn|aux|nul|com[0-9]|lpt[0-9])', part.split('.')[0])):
            raise ValueError('Unsafe or ambiguous path in archive')
    return '/'.join(parts[1:])


def extract(data: bytes, dest: Path, version: str):
    """Write only new regular files in an empty, private directory. No extractall."""
    if len(data) > ZIP_LIMIT:
        raise ValueError('ZIP too large')
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        entries = archive.infolist()
        if len(entries) > 512 or sum(m.file_size for m in entries) > TOTAL_LIMIT:
            raise ValueError('Oversized decompressed archive')
        names = [_name(entry) for entry in entries]
        if len({name.lower() for name in names}) != len(entries):
            raise ValueError('Duplicate archive entry')
        if not REQUIRED.issubset(names):
            raise ValueError('Incomplete skill bundle')
        dest.mkdir(mode=0o700)
        hashes = {}
        for name, member in zip(names, entries):
            body = archive.read(member)  # checks CRC
            if name == 'VERSION' and body.decode('ascii').strip() != version:
                raise ValueError('VERSION does not match the confirmed release')
            if name == 'SKILL.md':
                front = body.decode('utf-8-sig').splitlines()
                if (not front or front[0] != '---' or '---' not in front[1:]
                        or 'name: ' + SKILL not in front[1:front.index('---', 1)]):
                    raise ValueError('Incorrect skill identity')
            if name.endswith('.py'):
                compile(body, name, 'exec', dont_inherit=True)
            file = dest / name
            file.parent.mkdir(parents=True, exist_ok=True)
            with file.open('xb') as stream:
                stream.write(body)
            hashes[name] = sha(body)
        return hashes
