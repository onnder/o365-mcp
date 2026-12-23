"""config.toml: one file = one identity (spec §4).

The file is owned by the user and never written by the program. Everything the
program learns (identity, discovered tenants, negative cache) lives in state.json.
"""

from __future__ import annotations

import os
import re
import tomllib
from dataclasses import dataclass, field
from pathlib import Path

from .constants import GRAPH_CLI_CLIENT_ID

GUID_RE = re.compile(r"^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$")

ENV_CONFIG = "O365_MCP_CONFIG"
_KNOWN_TOP = {"client_id", "tenants"}
_KNOWN_TENANTS = {"include", "exclude", "aliases", "client_override"}


class ConfigError(Exception):
    """config.toml is invalid."""


def is_guid(value: str) -> bool:
    return bool(GUID_RE.match(value))


def default_config_path() -> Path:
    env = os.environ.get(ENV_CONFIG)
    if env:
        return Path(env).expanduser()
    base = os.environ.get("XDG_CONFIG_HOME") or str(Path.home() / ".config")
    return Path(base) / "o365-mcp" / "config.toml"


@dataclass(frozen=True)
class Paths:
    config: Path

    @property
    def dir(self) -> Path:
        return self.config.parent

    @property
    def token_cache(self) -> Path:
        return self.dir / "token_cache.bin"

    @property
    def state(self) -> Path:
        return self.dir / "state.json"

    @property
    def state_lock(self) -> Path:
        return self.dir / "state.json.lock"

    def ensure_dir(self) -> None:
        self.dir.mkdir(mode=0o700, parents=True, exist_ok=True)


@dataclass(frozen=True)
class Config:
    client_id: str | None = None
    include: tuple[str, ...] = ()
    exclude: tuple[str, ...] = ()
    aliases: dict[str, str] = field(default_factory=dict)
    client_override: dict[str, str] = field(default_factory=dict)
    warnings: tuple[str, ...] = ()

    @property
    def effective_client_id(self) -> str:
        return self.client_id or GRAPH_CLI_CLIENT_ID

    @property
    def uses_fallback_client(self) -> bool:
        return self.client_id is None


def _str_list(value: object, name: str) -> tuple[str, ...]:
    if not isinstance(value, list) or not all(isinstance(v, str) for v in value):
        raise ConfigError(f"{name} must be a list of strings")
    return tuple(v.strip() for v in value if v.strip())


def _str_map(value: object, name: str) -> dict[str, str]:
    if not isinstance(value, dict) or not all(
        isinstance(k, str) and isinstance(v, str) for k, v in value.items()
    ):
        raise ConfigError(f"{name} must be a table of strings")
    return {k.strip().lower(): v.strip() for k, v in value.items()}


def parse_config(data: dict[str, object]) -> Config:
    warnings: list[str] = []
    for key in data:
        if key not in _KNOWN_TOP:
            warnings.append(f"config.toml: unknown key '{key}' ignored")

    client_id = data.get("client_id")
    if client_id is not None:
        if not isinstance(client_id, str) or not is_guid(client_id.strip()):
            raise ConfigError("client_id must be an application (client) ID GUID")
        client_id = client_id.strip()

    tenants = data.get("tenants", {})
    if not isinstance(tenants, dict):
        raise ConfigError("[tenants] must be a table")
    for key in tenants:
        if key not in _KNOWN_TENANTS:
            warnings.append(f"config.toml: unknown key 'tenants.{key}' ignored")

    include = _str_list(tenants.get("include", []), "tenants.include")
    exclude = _str_list(tenants.get("exclude", []), "tenants.exclude")
    aliases = _str_map(tenants.get("aliases", {}), "tenants.aliases")
    overrides = _str_map(tenants.get("client_override", {}), "tenants.client_override")
    for tenant, cid in overrides.items():
        if not is_guid(cid):
            raise ConfigError(f"tenants.client_override['{tenant}'] must be a client ID GUID")

    if client_id is None:
        warnings.append(
            "config.toml has no client_id: using the Microsoft Graph Command Line Tools client. "
            "ARM tenant discovery and admin-only scopes may not work."
        )
    return Config(
        client_id=client_id,
        include=include,
        exclude=exclude,
        aliases=aliases,
        client_override=overrides,
        warnings=tuple(warnings),
    )


def load_config(path: Path) -> Config:
    """Load config.toml. A missing file means defaults (fallback client)."""
    if not path.exists():
        return parse_config({})
    try:
        with path.open("rb") as fh:
            data = tomllib.load(fh)
    except tomllib.TOMLDecodeError as exc:
        raise ConfigError(f"{path}: {exc}") from exc
    return parse_config(data)
