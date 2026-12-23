"""state.json: identity, discovered tenants and the negative cache (spec §3.1, §3.2).

Writes are read-modify-write under an exclusive ``flock`` on ``state.json.lock`` and
replace the file atomically with mode 600, so the CLI and a running server can share it.

Negative cache entries carry the ``login_epoch`` they were recorded in. Every change of
the token cache made by ``login``/``logout`` bumps the epoch, which invalidates all
entries at once; ``tenants refresh`` clears them explicitly. Entries survive restarts.
"""

from __future__ import annotations

import contextlib
import fcntl
import json
import os
import tempfile
from collections.abc import Callable, Iterator
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

from .config import Paths

STATE_FORMAT = 2


def utcnow() -> str:
    return datetime.now(UTC).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def empty_state() -> dict[str, Any]:
    return {
        "format": STATE_FORMAT,
        "identity": None,
        "login_epoch": 0,
        "discovery": {"status": "never"},
        "negative": {},
    }


class StateStore:
    def __init__(self, paths: Paths) -> None:
        self.paths = paths

    @property
    def path(self) -> Path:
        return self.paths.state

    def exists(self) -> bool:
        return self.path.exists()

    def load(self) -> dict[str, Any]:
        try:
            raw = self.path.read_text(encoding="utf-8")
        except FileNotFoundError:
            return empty_state()
        data = json.loads(raw)
        if not isinstance(data, dict) or data.get("format") != STATE_FORMAT:
            raise ValueError(f"{self.path}: unsupported state format")
        base = empty_state()
        base.update(data)
        return base

    @contextlib.contextmanager
    def _locked(self) -> Iterator[None]:
        self.paths.ensure_dir()
        fd = os.open(self.paths.state_lock, os.O_RDWR | os.O_CREAT, 0o600)
        try:
            fcntl.flock(fd, fcntl.LOCK_EX)
            yield
        finally:
            fcntl.flock(fd, fcntl.LOCK_UN)
            os.close(fd)

    def _write(self, data: dict[str, Any]) -> None:
        fd, tmp = tempfile.mkstemp(prefix=".state-", suffix=".json", dir=self.paths.dir)
        try:
            os.fchmod(fd, 0o600)
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(data, fh, indent=2, ensure_ascii=False, sort_keys=True)
                fh.write("\n")
            os.replace(tmp, self.path)
        except BaseException:
            with contextlib.suppress(FileNotFoundError):
                os.unlink(tmp)
            raise

    def update(self, fn: Callable[[dict[str, Any]], None]) -> dict[str, Any]:
        with self._locked():
            data = self.load()
            fn(data)
            self._write(data)
            return data

    # --- identity and epoch -------------------------------------------------

    def record_login(self, identity: dict[str, Any] | None) -> dict[str, Any]:
        """The token cache changed through login: new epoch, negative cache cleared."""

        def apply(data: dict[str, Any]) -> None:
            if identity is not None:
                data["identity"] = identity
            data["login_epoch"] = int(data.get("login_epoch", 0)) + 1
            data["negative"] = {}

        return self.update(apply)

    def record_logout(self) -> dict[str, Any]:
        def apply(data: dict[str, Any]) -> None:
            data["login_epoch"] = int(data.get("login_epoch", 0)) + 1
            data["negative"] = {}

        return self.update(apply)

    # --- negative cache -----------------------------------------------------

    def negative_entry(self, tenant_key: str, data: dict[str, Any] | None = None) -> dict | None:
        data = data if data is not None else self.load()
        entry = data.get("negative", {}).get(tenant_key)
        if not entry or entry.get("epoch") != data.get("login_epoch"):
            return None
        return entry.get("error")

    def record_failure(self, tenant_key: str, error: dict[str, Any]) -> None:
        def apply(data: dict[str, Any]) -> None:
            data.setdefault("negative", {})[tenant_key] = {
                "epoch": data.get("login_epoch", 0),
                "error": error,
            }

        self.update(apply)

    def clear_failure(self, tenant_key: str) -> None:
        def apply(data: dict[str, Any]) -> None:
            data.setdefault("negative", {}).pop(tenant_key, None)

        if self.negative_entry(tenant_key) is not None:
            self.update(apply)

    def clear_negative(self) -> None:
        def apply(data: dict[str, Any]) -> None:
            data["negative"] = {}

        self.update(apply)
