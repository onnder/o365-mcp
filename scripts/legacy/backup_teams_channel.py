#!/usr/bin/env python3
"""Backup a Teams channel feed: root posts, thread replies, hosted images, SharePoint files.

Uses the o365-mcp token cache. Writes JSONL (lossless) plus a readable Markdown feed.
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import json
import re
import time
from datetime import datetime, timedelta, timezone
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import quote, urlparse

import httpx

from o365_mcp.auth import get_access_token

GRAPH = "https://graph.microsoft.com/v1.0"
EXT_BY_TYPE = {
    "image/png": ".png",
    "image/jpeg": ".jpg",
    "image/jpg": ".jpg",
    "image/gif": ".gif",
    "image/webp": ".webp",
    "image/bmp": ".bmp",
    "application/pdf": ".pdf",
    "text/plain": ".txt",
}


def share_id(url: str) -> str:
    encoded = base64.urlsafe_b64encode(url.encode("utf-8")).decode("ascii").rstrip("=")
    return "u!" + encoded


def safe_name(name: str) -> str:
    name = re.sub(r"[\\/:\x00-\x1f]", "_", name).strip().strip(".")
    return (name or "file")[:160]


class Graph:
    def __init__(self) -> None:
        self.client = httpx.Client(timeout=120)
        self.token = ""
        self.token_at = 0.0

    def headers(self) -> dict[str, str]:
        if not self.token or time.time() - self.token_at > 1500:
            self.token = get_access_token()
            self.token_at = time.time()
        return {"Authorization": f"Bearer {self.token}"}

    def get_json(self, url: str) -> dict:
        for attempt in range(8):
            resp = self.client.get(url, headers=self.headers())
            if resp.status_code == 401 and attempt == 0:
                self.token = ""
                continue
            if resp.status_code == 429 or resp.status_code >= 500:
                wait = int(resp.headers.get("Retry-After") or min(2 ** attempt, 30))
                time.sleep(wait)
                continue
            if resp.status_code >= 400:
                raise RuntimeError(f"GET {resp.status_code} {url[:160]} {resp.text[:300]}")
            return resp.json()
        raise RuntimeError(f"GET failed after retries: {url[:160]}")

    def get_bytes(self, url: str, auth: bool = True) -> tuple[bytes, str]:
        for attempt in range(6):
            headers = self.headers() if auth else {}
            resp = self.client.get(url, headers=headers, follow_redirects=False)
            if resp.status_code == 401 and auth and attempt == 0:
                self.token = ""
                continue
            if resp.status_code in (301, 302, 303, 307, 308):
                loc = resp.headers.get("location")
                if not loc:
                    raise RuntimeError(f"redirect without location for {url[:160]}")
                resp = self.client.get(loc, follow_redirects=True)
            if resp.status_code == 429 or resp.status_code >= 500:
                wait = int(resp.headers.get("Retry-After") or min(2 ** attempt, 30))
                time.sleep(wait)
                continue
            if resp.status_code >= 400:
                raise RuntimeError(f"GET bytes {resp.status_code} {url[:160]} {resp.text[:200]}")
            ctype = (resp.headers.get("content-type") or "application/octet-stream").split(";")[0].strip()
            return resp.content, ctype
        raise RuntimeError(f"bytes failed after retries: {url[:160]}")

    def close(self) -> None:
        self.client.close()


def paged(graph: Graph, url: str) -> list[dict]:
    items: list[dict] = []
    while url:
        data = graph.get_json(url)
        items.extend(data.get("value") or [])
        url = data.get("@odata.nextLink")
    return items


def parse_dt(value: str | None) -> datetime | None:
    if not value:
        return None
    return datetime.fromisoformat(value.replace("Z", "+00:00"))


def ext_for(content_type: str, fallback: str = ".bin") -> str:
    return EXT_BY_TYPE.get(content_type.lower(), fallback)


def hosted_urls(body: str) -> list[str]:
    return re.findall(r"https://graph\.microsoft\.com/[^\"'\s>]*hostedContents/[^\"'\s>]+/\$value", body or "")


def download_hosted(graph: Graph, message: dict, root_id: str, reply_id: str | None, dest: Path, team: str, channel: str, errors: list) -> list[dict]:
    saved: list[dict] = []
    seen: set[str] = set()
    seen_hash: set[str] = set()
    body = ((message.get("body") or {}).get("content") or "")
    urls = hosted_urls(body)
    if reply_id:
        list_url = (
            f"{GRAPH}/teams/{team}/channels/{quote(channel, safe='')}"
            f"/messages/{quote(root_id, safe='')}/replies/{quote(reply_id, safe='')}/hostedContents"
        )
    else:
        list_url = (
            f"{GRAPH}/teams/{team}/channels/{quote(channel, safe='')}"
            f"/messages/{quote(root_id, safe='')}/hostedContents"
        )
    if urls or "<img" in body.lower():
        try:
            for item in paged(graph, list_url):
                hid = item.get("id")
                if hid:
                    urls.append(list_url + "/" + quote(hid, safe="") + "/$value")
        except Exception as exc:
            errors.append({"messageId": root_id, "replyId": reply_id, "op": "hostedContents", "error": str(exc)})
    for index, url in enumerate(urls, start=1):
        if url in seen:
            continue
        seen.add(url)
        try:
            data, ctype = graph.get_bytes(url, auth=True)
        except Exception as exc:
            errors.append({"messageId": root_id, "replyId": reply_id, "op": "hosted", "url": url[:180], "error": str(exc)})
            continue
        digest = hashlib.sha256(data).hexdigest()
        if digest in seen_hash:
            continue
        seen_hash.add(digest)
        name = f"hosted-{len(saved) + 1:02d}{ext_for(ctype, '.bin')}"
        path = dest / name
        path.write_bytes(data)
        saved.append({
            "kind": "hosted",
            "name": name,
            "relativePath": str(path),
            "sourceUrl": url,
            "contentType": ctype,
            "bytes": len(data),
            "messageId": message.get("id"),
        })
    return saved


def download_files(graph: Graph, message: dict, dest: Path, errors: list) -> list[dict]:
    saved: list[dict] = []
    for att in message.get("attachments") or []:
        if att.get("contentType") != "reference" or not att.get("contentUrl"):
            continue
        url = att["contentUrl"]
        try:
            sid = share_id(url)
            meta = graph.get_json(f"{GRAPH}/shares/{sid}/driveItem?$select=id,name,size")
            size = int(meta.get("size") or 0)
            if size > 200_000_000:
                errors.append({"messageId": message.get("id"), "op": "file-too-large", "name": meta.get("name"), "bytes": size})
                continue
            data, ctype = graph.get_bytes(f"{GRAPH}/shares/{sid}/driveItem/content", auth=True)
            name = safe_name(meta.get("name") or att.get("name") or "file")
            path = dest / name
            if path.exists():
                path = dest / f"{path.stem}-{len(saved)}{path.suffix}"
            path.write_bytes(data)
            saved.append({
                "kind": "file",
                "name": path.name,
                "relativePath": str(path),
                "sourceUrl": url,
                "contentType": ctype,
                "bytes": len(data),
                "messageId": message.get("id"),
            })
        except Exception as exc:
            errors.append({"messageId": message.get("id"), "op": "file", "name": att.get("name"), "url": url, "error": str(exc)})
    return saved


class FeedHTML(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self.images: list[str] = []
        self._href: str | None = None
        self._link_text: list[str] = []
        self._pre = False

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        ad = {k: v or "" for k, v in attrs}
        if tag == "img" and ad.get("src"):
            self.images.append(ad["src"])
        elif tag == "br":
            self.parts.append("\n")
        elif tag in {"p", "div", "li", "tr"}:
            self.parts.append("\n")
        elif tag == "pre":
            self._pre = True
            self.parts.append("\n```\n")
        elif tag == "a":
            self._href = ad.get("href") or ""
            self._link_text = []

    def handle_endtag(self, tag: str) -> None:
        if tag == "pre" and self._pre:
            self._pre = False
            self.parts.append("\n```\n")
        elif tag == "a" and self._href is not None:
            text = "".join(self._link_text).strip()
            href = self._href.strip()
            if href and href not in text:
                self.parts.append(f" ({href})")
            self._href = None
            self._link_text = []

    def handle_data(self, data: str) -> None:
        if self._href is not None:
            self._link_text.append(data)
        self.parts.append(data)

    def text(self) -> str:
        raw = "".join(self.parts)
        raw = re.sub(r"\n{3,}", "\n\n", raw)
        return raw.strip()


def sender(message: dict) -> str:
    from_ = message.get("from") or {}
    user = from_.get("user") or {}
    app = from_.get("application") or {}
    return user.get("displayName") or user.get("userPrincipalName") or app.get("displayName") or "neznámy"


def md_dest(rel: str) -> str:
    if re.search(r"[\s()]", rel):
        return f"<{rel}>"
    return rel


def local_by_source(files: list[dict]) -> dict[str, str]:
    out = {}
    for item in files:
        src = item.get("sourceUrl")
        if src:
            out[src] = item["relativePath"]
    return out


def render_message(message: dict, files: list[dict], heading: str, base: Path) -> str:
    parser = FeedHTML()
    parser.feed(((message.get("body") or {}).get("content") or ""))
    lines = [heading, ""]
    if message.get("deletedDateTime"):
        lines.append(f"_Zmazané {message['deletedDateTime']}._")
        lines.append("")
    body = parser.text()
    if body:
        lines.append(body)
        lines.append("")
    mapped = local_by_source(files)
    used: set[str] = set()
    for src in parser.images:
        rel = mapped.get(src)
        if rel:
            used.add(rel)
            lines.append(f"![]({md_dest(Path(rel).relative_to(base).as_posix())})")
            lines.append("")
    for item in files:
        if item["relativePath"] in used:
            continue
        rel = md_dest(Path(item["relativePath"]).relative_to(base).as_posix())
        label = item["name"].replace("[", "(").replace("]", ")")
        if item["kind"] == "hosted" or str(item.get("contentType", "")).startswith("image/"):
            lines.append(f"![{label}]({rel})")
        else:
            lines.append(f"- súbor: [{label}]({rel})")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def collect_files(graph: Graph, message: dict, root_id: str, reply_id: str | None, dest: Path, team: str, channel: str, errors: list) -> list[dict]:
    dest.mkdir(parents=True, exist_ok=True)
    files = download_hosted(graph, message, root_id, reply_id, dest, team, channel, errors)
    files.extend(download_files(graph, message, dest, errors))
    if not files and dest.exists() and not any(dest.iterdir()):
        dest.rmdir()
    return files


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--team-id", required=True)
    parser.add_argument("--channel-id", required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--years", type=float, default=5)
    args = parser.parse_args()

    cutoff = datetime.now(timezone.utc) - timedelta(days=365.25 * args.years)
    out: Path = args.out
    out.mkdir(parents=True, exist_ok=True)
    files_root = out / "files"
    jsonl_path = out / "messages.jsonl"
    errors: list[dict] = []

    graph = Graph()
    me = graph.get_json(f"{GRAPH}/me?$select=userPrincipalName,displayName")
    channel = graph.get_json(
        f"{GRAPH}/teams/{args.team_id}/channels/{quote(args.channel_id, safe='')}"
        "?$select=id,displayName,description,webUrl"
    )
    team = graph.get_json(f"{GRAPH}/teams/{args.team_id}?$select=id,displayName")
    print(f"user {me.get('userPrincipalName')} team {team.get('displayName')} channel {channel.get('displayName')}", flush=True)

    roots: list[dict] = []
    url = f"{GRAPH}/teams/{args.team_id}/channels/{quote(args.channel_id, safe='')}/messages?$top=50"
    while url:
        data = graph.get_json(url)
        batch = data.get("value") or []
        if not batch:
            break
        stop = False
        for message in batch:
            created = parse_dt(message.get("createdDateTime"))
            if created and created < cutoff:
                stop = True
                continue
            roots.append(message)
        oldest = parse_dt(batch[-1].get("createdDateTime"))
        print(f"roots {len(roots)} oldest {oldest}", flush=True)
        if stop or not data.get("@odata.nextLink"):
            break
        url = data["@odata.nextLink"]

    records = []
    file_count = 0
    reply_count = 0
    with jsonl_path.open("w", encoding="utf-8") as handle:
        for index, message in enumerate(roots, start=1):
            mid = message["id"]
            replies = paged(
                graph,
                f"{GRAPH}/teams/{args.team_id}/channels/{quote(args.channel_id, safe='')}/messages/{quote(mid, safe='')}/replies",
            )
            reply_count += len(replies)
            msg_dir = files_root / mid
            msg_files = collect_files(graph, message, mid, None, msg_dir, args.team_id, args.channel_id, errors)
            reply_records = []
            for reply in replies:
                rid = reply["id"]
                rfiles = collect_files(graph, reply, mid, rid, files_root / mid / rid, args.team_id, args.channel_id, errors)
                file_count += len(rfiles)
                reply_records.append({"message": reply, "files": [dict(f, relativePath=str(Path(f["relativePath"]).relative_to(out))) for f in rfiles]})
            file_count += len(msg_files)
            record = {
                "message": message,
                "files": [dict(f, relativePath=str(Path(f["relativePath"]).relative_to(out))) for f in msg_files],
                "replies": reply_records,
            }
            # store paths relative for the archive
            handle.write(json.dumps(record, ensure_ascii=False) + "\n")
            handle.flush()
            records.append((message, msg_files, reply_records))
            print(f"{index}/{len(roots)} replies={len(replies)} files={len(msg_files)}", flush=True)

    feed = [
        f"# {team.get('displayName')} / {channel.get('displayName')}",
        "",
        f"Záloha z {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M')} UTC, účet {me.get('userPrincipalName')}.",
        f"Príspevky od {cutoff.date().isoformat()} (kanál reálne siaha po najstarší uložený príspevok).",
        channel.get("webUrl") or "",
        "",
    ]
    for message, msg_files, reply_records in reversed(records):
        created = (message.get("createdDateTime") or "")[:16].replace("T", " ")
        feed.append(render_message(message, msg_files, f"## {created} UTC — {sender(message)}", out))
        if reply_records:
            feed.append("### Odpovede\n")
            for reply_record in reversed(reply_records):
                reply = reply_record["message"]
                rcreated = (reply.get("createdDateTime") or "")[:16].replace("T", " ")
                rfiles = [
                    dict(f, relativePath=str(out / f["relativePath"]))
                    for f in reply_record["files"]
                ]
                feed.append(render_message(reply, rfiles, f"#### {rcreated} UTC — {sender(reply)}", out))
        feed.append("\n---\n")

    (out / "feed.md").write_text("\n".join(feed), encoding="utf-8")
    manifest = {
        "user": me.get("userPrincipalName"),
        "team": team,
        "channel": channel,
        "cutoff": cutoff.isoformat(),
        "rootMessages": len(records),
        "replies": reply_count,
        "files": file_count,
        "errors": errors,
        "exportedAt": datetime.now(timezone.utc).isoformat(),
    }
    (out / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    graph.close()
    print(f"DONE roots={len(records)} replies={reply_count} files={file_count} errors={len(errors)}", flush=True)


if __name__ == "__main__":
    main()
