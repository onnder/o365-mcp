"""Public repo hygiene: no concrete IDs in the shipped code."""

from __future__ import annotations

import re
from pathlib import Path

from o365_mcp.constants import GRAPH_CLI_CLIENT_ID

ROOT = Path(__file__).parents[1]
GUID = re.compile(r"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}")
# Well-known Microsoft IDs that are the same in every tenant.
ALLOWED = {
    GRAPH_CLI_CLIENT_ID,
    "00000003-0000-0000-c000-000000000000",  # Microsoft Graph resource app
    "797f4846-ba00-4fd7-ba43-dac1f8f63013",  # Azure Service Management resource app
    "00000000-0000-0000-0000-000000000000",  # default app role
}


def test_no_concrete_ids_in_src_and_scripts():
    found = {}
    for path in [*ROOT.joinpath("src").rglob("*.py"), *ROOT.joinpath("scripts").glob("*.py")]:
        ids = set(GUID.findall(path.read_text())) - ALLOWED
        if ids:
            found[str(path.relative_to(ROOT))] = ids
    assert found == {}


def test_only_example_domains_in_docs():
    domain = re.compile(r"\b[a-z0-9-]+\.(?:sk|cz|eu|de|at)\b", re.I)
    hits = {}
    for path in [
        ROOT / "README.md",
        ROOT / "AGENTS.md",
        ROOT / "GLOSSARY.md",
        *ROOT.joinpath("docs").rglob("*.md"),
    ]:
        matches = set(domain.findall(path.read_text()))
        if matches:
            hits[path.name] = matches
    assert hits == {}
