"""Files and sites tools (ticket 26). Filled in wave 1."""

from __future__ import annotations

from mcp.server import MCPServer

from .toolkit import ToolContext


def register(mcp: MCPServer, ctx: ToolContext) -> None:
    """Register the files/sites tools on ``mcp``."""
