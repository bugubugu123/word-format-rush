"""Coordinate work and folder replacement across processes, including PowerShell conversions."""
from __future__ import annotations
import atexit
from contextlib import contextmanager
import os
from pathlib import Path
import stat

SKILL = 'word-format-rush'
STORE = '.word-format-rush-updates'
BUSY_EXIT = 4
HERE = Path(__file__).resolve().parents[1]


class Busy(RuntimeError):
    pass


def plain(path: Path):
    """A link/junction is never a replacement, backup, or lock target."""
    attrs = path.lstat()
    if stat.S_ISLNK(attrs.st_mode) or getattr(attrs, 'st_file_attributes', 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT:
        raise ValueError('Refusing a link or junction at ' + str(path))
    if not (stat.S_ISDIR(attrs.st_mode) or stat.S_ISREG(attrs.st_mode)):
        raise ValueError('Unexpected file type at ' + str(path))
    return attrs


def store(root):
    if (root.name != SKILL or root.parent.name != 'skills'
            or any(p.name.lower() == 'skills' for p in root.parents[1:])):
        raise ValueError('Automatic installation needs a standalone skills/' + SKILL + ' directory')
    return root.parent.parent / STORE


def _lock(fd, exclusive):
    # Locks are released by closing the handle, including on a process crash.
    if os.name == 'nt':
        import ctypes
        import msvcrt
        from ctypes import wintypes as w
        lock = ctypes.WinDLL('kernel32', use_last_error=True).LockFileEx
        lock.argtypes = [w.HANDLE, w.DWORD, w.DWORD, w.DWORD, w.DWORD, w.LPVOID]
        lock.restype = w.BOOL
        # Zeroed OVERLAPPED, offset 0. This file handle is synchronous.
        overlap = (ctypes.c_size_t * 5)()
        flags = 1 | (2 if exclusive else 0)  # FAIL_IMMEDIATELY, EXCLUSIVE_LOCK
        if not lock(msvcrt.get_osfhandle(fd), flags, 0, 1, 0, ctypes.byref(overlap)):
            raise ctypes.WinError(ctypes.get_last_error())
    else:
        import fcntl
        fcntl.flock(fd, (fcntl.LOCK_EX if exclusive else fcntl.LOCK_SH) | fcntl.LOCK_NB)


@contextmanager
def gate(root, *, exclusive=False):
    home = store(root)
    path = home / 'active.lock'
    try:
        home.mkdir(mode=0o700, exist_ok=True)
        plain(home)
        if home.resolve() != home or home.stat().st_dev != root.parent.stat().st_dev:
            raise ValueError('The backup directory must be on the installation volume')
        if os.path.lexists(path):
            plain(path)
        stream = path.open('a+b')
    except PermissionError:
        # A read-only installation may still run. An installer must acquire the write lock.
        if exclusive:
            raise
        if not path.exists() and not (home / 'pending.json').exists():
            yield None
            return
        stream = path.open('rb')
    with stream:
        try:
            _lock(stream.fileno(), exclusive)
        except OSError as exc:
            raise Busy('Another update or a skill command is active. Retry after it finishes.') from exc
        if not exclusive and os.path.lexists(home / 'pending.json'):
            raise Busy('An interrupted update needs recovery. Run update_skill.py --recover before continuing.')
        yield home


def hold_for_command():
    """Guard only installations eligible for replacement, not arbitrary source trees."""
    if HERE.name != SKILL or HERE.parent.name != 'skills':
        return
    context = gate(HERE)
    context.__enter__()
    atexit.register(context.__exit__, None, None, None)
