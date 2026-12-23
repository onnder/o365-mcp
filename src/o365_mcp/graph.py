"""Async Microsoft Graph client (spec §3.4, design ticket 17).

* one ``httpx.AsyncClient`` per process, timeout 30 s;
* retry on 429/503/504 honouring ``Retry-After``, at most 3 attempts, exponential
  backoff with jitter; 401 is never retried and goes to the auth layer;
* semaphore per (tenant, service) and a minimum interval for Teams sends;
* streamed downloads with a size limit, ``follow_redirects`` for ``/content``;
* upload sessions (drive and mail attachments) and copy monitor polling. Requests to
  ``uploadUrl`` and monitor URLs never carry ``Authorization`` (they are pre-authenticated).
"""

from __future__ import annotations

import asyncio
import contextlib
import email.utils
import logging
import random
import re
import time
from collections.abc import Awaitable, Callable
from datetime import UTC, datetime
from typing import Any, Protocol

import httpx

from . import limits
from .constants import GRAPH_API_VERSIONS, GRAPH_BASE, GRAPH_HOST
from .errors import GRAPH_ERROR, SCOPE_UNAVAILABLE, SCOPE_UNAVAILABLE_HINT, AuthError, TenantError
from .state import utcnow
from .tenants import Tenant

USER_AGENT = "o365-mcp/2"

# httpx logs every request URL at INFO; download URLs carry pre-authenticated tokens
# (SharePoint ``tempauth``), so request logging stays off whatever the root level is.
for _name in ("httpx", "httpcore"):
    logging.getLogger(_name).setLevel(logging.WARNING)


class TokenSource(Protocol):
    async def token(self, tenant: Tenant, scopes: list[str] | None = None) -> str: ...

    def unauthorized(self, tenant: Tenant, www_authenticate: str | None) -> AuthError: ...


class GraphError(TenantError):
    """Graph answered with an error status (other than 401)."""

    @property
    def status(self) -> int:
        return int(self.error.get("status") or 0)


def graph_url(path: str) -> str:
    """Relative Graph path (``/me``, ``beta/me``) or absolute Graph URL -> absolute URL."""
    path = path.strip()
    if "://" in path:
        url = httpx.URL(path)
        if url.scheme != "https" or url.host != GRAPH_HOST:
            raise ValueError(f"only https://{GRAPH_HOST} URLs are allowed")
        return str(url)
    rel = path.lstrip("/")
    if not rel:
        raise ValueError("empty Graph path")
    first = rel.split("/", 1)[0]
    if first not in GRAPH_API_VERSIONS:
        rel = f"v1.0/{rel}"
    return f"{GRAPH_BASE}/{rel}"


def parse_retry_after(value: str | None) -> float | None:
    if not value:
        return None
    value = value.strip()
    if value.isdigit():
        return min(float(value), limits.RETRY_AFTER_MAX_SECONDS)
    try:
        when = email.utils.parsedate_to_datetime(value)
    except (TypeError, ValueError):
        return None
    if when.tzinfo is None:
        when = when.replace(tzinfo=UTC)
    delta = (when - datetime.now(UTC)).total_seconds()
    return max(0.0, min(delta, limits.RETRY_AFTER_MAX_SECONDS))


_MISSING_SCOPE = re.compile(r"missing (scope|role) permissions|api requires one of", re.I)
_REQUIRED = re.compile(r"requires one of '([^']+)'", re.I)


def graph_error(tenant: Tenant | None, resp: httpx.Response) -> GraphError:
    code = message = None
    inner: dict[str, Any] = {}
    try:
        body = resp.json()
        err = body.get("error") if isinstance(body, dict) else None
        if isinstance(err, dict):
            code = err.get("code")
            message = err.get("message")
            inner = err.get("innerError") or err.get("innererror") or {}
    except ValueError:
        message = resp.text[:300] if resp.text else None
    classification = GRAPH_ERROR
    extra: dict[str, Any] = {}
    if resp.status_code == 403 and message and _MISSING_SCOPE.search(message):
        classification = SCOPE_UNAVAILABLE
        extra["hint"] = SCOPE_UNAVAILABLE_HINT
        req = _REQUIRED.search(message)
        if req:
            extra["required_scopes"] = [s.strip() for s in req.group(1).split(",") if s.strip()]
    return GraphError(
        {
            "tenant": tenant.label if tenant else None,
            "classification": classification,
            **extra,
            "status": resp.status_code,
            "code": code,
            "message": message,
            "request_id": resp.headers.get("request-id") or inner.get("request-id"),
            "client_request_id": resp.headers.get("client-request-id")
            or inner.get("client-request-id"),
            "timestamp": inner.get("date") or utcnow(),
        }
    )


class GraphClient:
    def __init__(
        self,
        tokens: TokenSource,
        *,
        http: httpx.AsyncClient | None = None,
        transfer_http: httpx.AsyncClient | None = None,
        sleep: Callable[[float], Awaitable[None]] = asyncio.sleep,
        jitter: Callable[[], float] = random.random,
        max_attempts: int = limits.MAX_ATTEMPTS,
    ) -> None:
        self.tokens = tokens
        timeout = httpx.Timeout(limits.TIMEOUT_SECONDS)
        self.http = http or httpx.AsyncClient(timeout=timeout, headers={"User-Agent": USER_AGENT})
        # Separate client for pre-authenticated URLs: never gets an Authorization header.
        self.transfer_http = transfer_http or httpx.AsyncClient(
            timeout=timeout, headers={"User-Agent": USER_AGENT}
        )
        self._sleep = sleep
        self._jitter = jitter
        self.max_attempts = max_attempts
        self._semaphores: dict[tuple[str, str], asyncio.Semaphore] = {}
        self._last_sent: dict[tuple[str, str], float] = {}
        self._interval_locks: dict[tuple[str, str], asyncio.Lock] = {}

    async def aclose(self) -> None:
        await self.http.aclose()
        await self.transfer_http.aclose()

    # --- throttling ---------------------------------------------------------

    def _semaphore(self, tenant: Tenant, service: str) -> asyncio.Semaphore:
        key = (tenant.key, service)
        sem = self._semaphores.get(key)
        if sem is None:
            limit = limits.CONCURRENCY.get(service, limits.CONCURRENCY["default"])
            sem = self._semaphores[key] = asyncio.Semaphore(limit)
        return sem

    async def _respect_interval(self, tenant: Tenant, service: str) -> None:
        interval = limits.MIN_INTERVAL_SECONDS.get(service)
        if not interval:
            return
        key = (tenant.key, service)
        lock = self._interval_locks.setdefault(key, asyncio.Lock())
        async with lock:
            last = self._last_sent.get(key)
            now = time.monotonic()
            if last is not None and now - last < interval:
                await self._sleep(interval - (now - last))
            self._last_sent[key] = time.monotonic()

    def _backoff(self, attempt: int, resp: httpx.Response) -> float:
        retry_after = parse_retry_after(resp.headers.get("Retry-After"))
        if retry_after is not None:
            return retry_after
        delay = limits.BACKOFF_BASE_SECONDS * (2**attempt)
        delay += self._jitter() * limits.BACKOFF_BASE_SECONDS
        return min(delay, limits.BACKOFF_MAX_SECONDS)

    # --- core request --------------------------------------------------------

    async def _with_retry(self, send: Callable[[], Awaitable[httpx.Response]]) -> httpx.Response:
        attempt = 0
        while True:
            resp = await send()
            if resp.status_code in limits.RETRY_STATUSES and attempt + 1 < self.max_attempts:
                delay = self._backoff(attempt, resp)
                await resp.aclose()
                await self._sleep(delay)
                attempt += 1
                continue
            return resp

    async def request(
        self,
        tenant: Tenant,
        method: str,
        path: str,
        *,
        params: dict[str, Any] | None = None,
        json: Any = None,
        content: bytes | None = None,
        headers: dict[str, str] | None = None,
        service: str = "default",
    ) -> httpx.Response:
        """Authenticated Graph request with retry. Raises GraphError / AuthError."""
        url = graph_url(path)

        fresh: str | None = None

        async def send() -> httpx.Response:
            token = fresh or await self.tokens.token(tenant)
            hdrs = {"Authorization": f"Bearer {token}", **(headers or {})}
            await self._respect_interval(tenant, service)
            return await self.http.request(
                method, url, params=params, json=json, content=content, headers=hdrs
            )

        async with self._semaphore(tenant, service):
            resp = await self._with_retry(send)
            err = graph_error(tenant, resp) if resp.status_code >= 400 else None
            if err is not None and err.error.get("classification") == SCOPE_UNAVAILABLE:
                # The token may predate a newly granted permission: renew it once, retry once.
                refresh: Callable[[Tenant], Awaitable[str | None]] | None = getattr(
                    self.tokens, "refresh_for_missing_scope", None
                )
                fresh = await refresh(tenant) if refresh is not None else None
                if fresh:
                    resp = await self._with_retry(send)
                    err = graph_error(tenant, resp) if resp.status_code >= 400 else None
        if resp.status_code == 401:
            raise self.tokens.unauthorized(tenant, resp.headers.get("WWW-Authenticate"))
        if err is not None:
            raise self._with_client(tenant, err)
        return resp

    async def get_json(self, tenant: Tenant, path: str, **kwargs: Any) -> dict[str, Any]:
        resp = await self.request(tenant, "GET", path, **kwargs)
        if not resp.content:
            return {}
        return resp.json()

    async def get_page(
        self,
        tenant: Tenant,
        path: str,
        *,
        params: dict[str, Any] | None = None,
        next_link: str | None = None,
        service: str = "default",
        headers: dict[str, str] | None = None,
    ) -> tuple[list[dict[str, Any]], str | None, dict[str, Any]]:
        """One page: (items, @odata.nextLink, raw body). A non-collection is one item.

        ``headers`` (e.g. ``Prefer``, ``ConsistencyLevel``) are sent on every page.
        """
        if next_link:
            body = await self.get_json(tenant, next_link, service=service, headers=headers)
        else:
            body = await self.get_json(
                tenant, path, params=params, service=service, headers=headers
            )
        if isinstance(body.get("value"), list):
            items = body["value"]
        else:
            items = [{k: v for k, v in body.items() if not k.startswith("@odata.context")}]
        nl = body.get("@odata.nextLink")
        if nl:
            graph_url(nl)  # validate host before it goes into a cursor
        return items, nl, body

    # --- transfers -----------------------------------------------------------

    async def download(
        self,
        tenant: Tenant,
        path: str,
        *,
        max_bytes: int = limits.DOWNLOAD_MAX_BYTES,
        service: str = "default",
    ) -> tuple[bytes, str | None]:
        """Stream a ``/content`` download (follows the redirect to the pre-authenticated
        URL; httpx drops ``Authorization`` on cross-origin redirects)."""
        url = graph_url(path)
        async with self._semaphore(tenant, service):
            token = await self.tokens.token(tenant)
            req = self.http.build_request("GET", url, headers={"Authorization": f"Bearer {token}"})
            resp = await self.http.send(req, stream=True, follow_redirects=True)
            try:
                if resp.status_code == 401:
                    raise self.tokens.unauthorized(tenant, resp.headers.get("WWW-Authenticate"))
                if resp.status_code >= 400:
                    await resp.aread()
                    raise graph_error(tenant, resp)
                length = resp.headers.get("Content-Length")
                if length and length.isdigit() and int(length) > max_bytes:
                    raise self._too_large(tenant, int(length), max_bytes)
                chunks: list[bytes] = []
                total = 0
                async for chunk in resp.aiter_bytes():
                    total += len(chunk)
                    if total > max_bytes:
                        raise self._too_large(tenant, total, max_bytes)
                    chunks.append(chunk)
                return b"".join(chunks), resp.headers.get("Content-Type")
            finally:
                await resp.aclose()

    def _with_client(self, tenant: Tenant, err: GraphError) -> GraphError:
        """scope_unavailable: say which client's token lacked the scope."""
        client_for = getattr(self.tokens, "client_id_for", None)
        if err.error.get("classification") == SCOPE_UNAVAILABLE and callable(client_for):
            err.error["client_id"] = client_for(tenant)
        return err

    @staticmethod
    def _too_large(tenant: Tenant, size: int, limit: int) -> GraphError:
        return GraphError(
            {
                "tenant": tenant.label,
                "classification": GRAPH_ERROR,
                "status": 413,
                "code": "too_large",
                "message": f"content exceeds {limit} bytes (got at least {size})",
                "timestamp": utcnow(),
            }
        )

    async def upload_session(
        self,
        tenant: Tenant,
        create_path: str,
        data: bytes,
        *,
        body: dict[str, Any] | None = None,
        chunk_size: int = limits.UPLOAD_CHUNK_BYTES,
        service: str = "default",
    ) -> dict[str, Any]:
        """createUploadSession + chunked PUTs to ``uploadUrl`` without Authorization.

        Works for drive items and for mail attachments
        (``/me/messages/{id}/attachments/createUploadSession``).
        """
        session = await self.request(tenant, "POST", create_path, json=body or {}, service=service)
        upload_url = session.json()["uploadUrl"]
        total = len(data)
        offset = 0
        last: httpx.Response | None = None
        while offset < total or (total == 0 and last is None):
            chunk = data[offset : offset + chunk_size]
            end = offset + len(chunk) - 1
            headers = {
                "Content-Length": str(len(chunk)),
                "Content-Range": f"bytes {offset}-{max(end, 0)}/{total}",
            }

            async def send(chunk: bytes = chunk, headers: dict[str, str] = headers):
                return await self.transfer_http.put(upload_url, content=chunk, headers=headers)

            last = await self._with_retry(send)
            if last.status_code >= 400:
                raise graph_error(tenant, last)
            offset += len(chunk)
            if total == 0:
                break
        assert last is not None
        result: dict[str, Any] = {"status": last.status_code}
        if last.headers.get("Location"):
            result["location"] = last.headers["Location"]
        if last.content:
            with contextlib.suppress(ValueError):
                result["item"] = last.json()
        return result

    async def poll_monitor(
        self,
        tenant: Tenant,
        monitor_url: str,
        *,
        interval: float = limits.MONITOR_POLL_SECONDS,
        max_wait: float = limits.MONITOR_TIMEOUT_SECONDS,
    ) -> dict[str, Any]:
        """Poll an async-operation monitor URL (copy) until completed or failed."""
        waited = 0.0
        while True:
            resp = await self._with_retry(lambda: self.transfer_http.get(monitor_url))
            if resp.status_code >= 400:
                raise graph_error(tenant, resp)
            body = resp.json() if resp.content else {}
            status = str(body.get("status", "")).lower()
            if status in ("completed", "failed"):
                if status == "failed":
                    raise GraphError(
                        {
                            "tenant": tenant.label,
                            "classification": GRAPH_ERROR,
                            "status": resp.status_code,
                            "code": "operation_failed",
                            "message": str(body.get("error") or body)[:500],
                            "timestamp": utcnow(),
                        }
                    )
                return body
            if waited >= max_wait:
                raise GraphError(
                    {
                        "tenant": tenant.label,
                        "classification": GRAPH_ERROR,
                        "status": 408,
                        "code": "monitor_timeout",
                        "message": f"operation not finished after {max_wait:.0f} s",
                        "timestamp": utcnow(),
                    }
                )
            await self._sleep(interval)
            waited += interval
