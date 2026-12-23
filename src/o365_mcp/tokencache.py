"""One token cache per identity: msal-extensions PersistedTokenCache (spec §3.2).

Plain file with mode 600 and a cross-process lock (``token_cache.bin.lockfile``).
One shared refresh token serves all tenants, so nothing here ever removes accounts.
"""

from __future__ import annotations

import os

from msal_extensions import FilePersistence, PersistedTokenCache

from .config import Paths


def ensure_private(path: os.PathLike[str] | str) -> None:
    """Create the file with mode 600 if missing, tighten the mode if it exists."""
    fd = os.open(path, os.O_RDWR | os.O_CREAT, 0o600)
    os.close(fd)
    os.chmod(path, 0o600)


def build_token_cache(paths: Paths) -> PersistedTokenCache:
    paths.ensure_dir()
    ensure_private(paths.token_cache)
    return PersistedTokenCache(FilePersistence(str(paths.token_cache)))


def is_legacy_cache(paths: Paths) -> bool:
    """A token cache without state.json was not written by this version (old server)."""
    cache = paths.token_cache
    return cache.exists() and cache.stat().st_size > 0 and not paths.state.exists()
