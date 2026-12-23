"""Constants shared by the CLI and the server.

There is deliberately no tenant ID, client ID of a concrete app registration or UPN
here. The only well-known ID is the documented fallback client (Microsoft Graph
Command Line Tools), which exists in every tenant.
"""

from __future__ import annotations

AUTHORITY_HOST = "https://login.microsoftonline.com"
GRAPH_HOST = "graph.microsoft.com"
GRAPH_BASE = f"https://{GRAPH_HOST}"
GRAPH_API_VERSIONS = ("v1.0", "beta")
ARM_HOST = "management.azure.com"
ARM_TENANTS_URL = f"https://{ARM_HOST}/tenants?api-version=2022-12-01"

# Microsoft Graph Command Line Tools: first-party public client, present in every tenant.
# Used only when config.toml has no client_id (spec §3.3).
GRAPH_CLI_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"

GRAPH_DEFAULT_SCOPE = "https://graph.microsoft.com/.default"
# ARM needs the double slash with .default (Entra "trailing slash" rule).
ARM_DEFAULT_SCOPE = "https://management.azure.com//.default"

# Tier A: delegated scopes without admin consent (spec §3.3). Only used with the
# Graph CLI fallback client, which needs dynamic consent. The own app always asks .default.
TIER_A_SCOPES = (
    "User.Read",
    "Mail.ReadWrite",
    "Mail.Send",
    "Calendars.ReadWrite",
    "Calendars.Read.Shared",
    "People.Read",
    "Files.ReadWrite.All",
    "Sites.ReadWrite.All",
    "Team.ReadBasic.All",
    "Channel.ReadBasic.All",
    "Chat.ReadWrite",
    "Chat.Create",
    "ChatMessage.Send",
    "ChannelMessage.Send",
    "OnlineMeetings.Read",
)
# Tier A for a guest tenant with a dynamic-consent client (Graph CLI): a guest has no
# mailbox, calendar or people there, so those scopes are not requested at all.
GUEST_TIER_A_SCOPES = tuple(
    s for s in TIER_A_SCOPES if not s.startswith(("Mail.", "Calendars.", "People."))
)
# Tier B: admin consent always. Requested separately, never together with Tier A.
# Reading channel messages needs ChannelMessage.Read.All; ChannelMessage.ReadWrite does
# not cover GET .../channels/{id}/messages (verified live) and stays for editing messages.
TIER_B_SCOPES = (
    "ChannelMessage.Read.All",
    "ChannelMessage.ReadWrite",
    "OnlineMeetingTranscript.Read.All",
)

# Services that exist only in the home tenant (no mailbox, calendar or people for a guest).
HOME_ONLY_SERVICES = frozenset({"mail", "calendar", "people"})

TOP_DEFAULT = 25
TOP_MAX = 100
