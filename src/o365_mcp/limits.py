"""Throttling and transfer limits in one place (spec §3.4, research 15 §9)."""

from __future__ import annotations

TIMEOUT_SECONDS = 30.0
MAX_ATTEMPTS = 3  # total attempts for 429/503/504, including the first one
RETRY_STATUSES = frozenset({429, 503, 504})
BACKOFF_BASE_SECONDS = 1.0
BACKOFF_MAX_SECONDS = 30.0
RETRY_AFTER_MAX_SECONDS = 120.0

# Concurrent requests per (tenant, service). Outlook allows 4 per app and mailbox.
CONCURRENCY = {
    "mail": 4,
    "calendar": 4,
    "people": 4,
    "default": 8,
}
# Minimum interval between requests per (tenant, service). Teams: 1 message per second.
MIN_INTERVAL_SECONDS = {
    "teams_send": 1.0,
}

DOWNLOAD_MAX_BYTES = 50 * 1024 * 1024  # limit for text extraction
UPLOAD_CHUNK_BYTES = 10 * 327_680  # multiple of 320 KiB as Graph requires
MONITOR_POLL_SECONDS = 1.0
MONITOR_TIMEOUT_SECONDS = 300.0
