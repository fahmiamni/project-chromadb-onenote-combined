#!/usr/bin/env python3
"""Extract all page content from a specific OneNote notebook into a JSON file.

Reuses the auth (MSAL token cache + refresh) from the existing OneNote MCP server
(looked up via the ONENOTE_MCP_DIR environment variable, defaulting to
~/onenote-mcp-server), so you do not need to re-authenticate.
Uses its own httpx client with retry/backoff on rate limits (429) and a short
delay between requests so we stay within Microsoft Graph API limits.

Re-running resumes from the last saved JSON: already-downloaded pages are
skipped, and pages that were skipped due to errors are retried.
"""

import argparse
import asyncio
import json
import logging
import os
import sys
from pathlib import Path

import httpx

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import NOTEBOOKS, RAW_DIR, slugify

logging.getLogger("httpx").setLevel(logging.WARNING)
logging.getLogger("onenote_mcp_server").setLevel(logging.WARNING)

REPO_ROOT = Path(__file__).resolve().parent.parent

ONENOTE_MCP_DIR = Path(os.environ.get("ONENOTE_MCP_DIR") or Path.home() / "onenote-mcp-server")
GRAPH_BASE = "https://graph.microsoft.com/v1.0"
TIMEOUT = 60.0
MAX_RETRIES = 5
INITIAL_DELAY = 3.0  # seconds to wait before first request
REQUEST_DELAY = 0.6  # seconds between page content requests
MAX_REQUEST_DELAY = 8.0  # cap for adaptive throttling after 429s
SAVE_EVERY = 50  # save progress every N pages
COLLECTION_DELAY = 2.0  # seconds between top-level collection fetches

# Adaptive throttle: raised on 429/5xx, decayed back down on success.
_throttle = [REQUEST_DELAY]


def _throttle_up():
    _throttle[0] = min(_throttle[0] * 2, MAX_REQUEST_DELAY)


def _throttle_down():
    _throttle[0] = max(REQUEST_DELAY, _throttle[0] / 2)


class PageSkipped(Exception):
    pass


class SkippableStatusError(Exception):
    def __init__(self, status, url):
        self.status = status
        self.url = url
        super().__init__(f"{status} for {url}")


async def get_with_retry(client: httpx.AsyncClient, token: str, url: str) -> httpx.Response:
    """GET with retry/backoff on 429, 5xx and network errors, honoring Retry-After."""
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            r = await client.get(url, headers={"Authorization": f"Bearer {token}"})
        except httpx.HTTPError as e:
            print(f"    ! {type(e).__name__} on {url} - retry {attempt}/{MAX_RETRIES}")
            await asyncio.sleep(min(2 ** (attempt + 1), 60))
            continue
        if r.status_code == 404:
            # No longer exists -> skip permanently.
            raise SkippableStatusError(404, url)
        if r.status_code in (429,) or r.status_code >= 500:
            _throttle_up()
            retry_after = r.headers.get("Retry-After")
            wait = min(2 ** (attempt + 1), 60)
            if retry_after:
                try:
                    wait = float(retry_after)
                except ValueError:
                    pass
            print(f"    ! {r.status_code} on {url} - retry {attempt}/{MAX_RETRIES} in {wait:.0f}s")
            await asyncio.sleep(wait)
            continue
        if r.status_code >= 400:
            raise SkippableStatusError(r.status_code, url)
        return r
    raise SkippableStatusError(429, url)


async def fetch_all(client: httpx.AsyncClient, token: str, url: str, delay: float = 0.0) -> list:
    """Fetch a Graph collection, following @odata.nextLink pagination."""
    items = []
    while url:
        r = await get_with_retry(client, token, url)
        data = r.json()
        items.extend(data.get("value", []))
        url = data.get("@odata.nextLink")
        if url and delay:
            await asyncio.sleep(delay)
    return items


async def get_all_sections(
    client: httpx.AsyncClient, token: str, notebook_id: str
) -> list:
    """Recursively fetch all sections from a notebook, including those
    nested inside section groups."""
    sections = await fetch_all(
        client, token,
        f"{GRAPH_BASE}/me/onenote/notebooks/{notebook_id}/sections",
    )
    section_groups = await fetch_all(
        client, token,
        f"{GRAPH_BASE}/me/onenote/notebooks/{notebook_id}/sectionGroups",
    )
    for sg in section_groups:
        sections.extend(await get_all_sections_from_group(client, token, sg["id"]))
    return sections


async def get_all_sections_from_group(
    client: httpx.AsyncClient, token: str, group_id: str
) -> list:
    """Recursively fetch sections from a section group and its nested groups."""
    sections = await fetch_all(
        client, token,
        f"{GRAPH_BASE}/me/onenote/sectionGroups/{group_id}/sections",
    )
    sub_groups = await fetch_all(
        client, token,
        f"{GRAPH_BASE}/me/onenote/sectionGroups/{group_id}/sectionGroups",
    )
    for sg in sub_groups:
        sections.extend(await get_all_sections_from_group(client, token, sg["id"]))
    return sections


def load_existing(out_path: Path) -> dict:
    """Load previously extracted pages as {page_id: entry}, so a re-run resumes."""
    if not out_path.exists():
        return {}
    try:
        with open(out_path, "r", encoding="utf-8") as f:
            records = json.load(f)
    except (OSError, json.JSONDecodeError):
        return {}
    existing = {}
    for p in records:
        if p.get("page_id"):
            existing.setdefault(p["page_id"], p)
    return existing


def save_pages(out_path: Path, pages: list) -> None:
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(pages, f, ensure_ascii=False, indent=2)


async def extract(notebook_name: str, out_path: Path) -> list:
    if not (ONENOTE_MCP_DIR / "onenote_mcp_server.py").exists():
        sys.exit(
            f"onenote_mcp_server.py not found in ONENOTE_MCP_DIR: {ONENOTE_MCP_DIR}\n"
            "Fix: set it to your OneNote MCP server folder, e.g.\n"
            '  $env:ONENOTE_MCP_DIR = "C:\\Users\\<you>\\onenote-mcp-server"\n'
            "or remove the variable to use the default (~/onenote-mcp-server):\n"
            "  Remove-Item Env:ONENOTE_MCP_DIR"
        )
    sys.path.insert(0, str(ONENOTE_MCP_DIR))
    import onenote_mcp_server as one

    if not await one.ensure_valid_token():
        raise RuntimeError(
            "Not authenticated. Run OneNote MCP authentication first, "
            "or set AZURE_CLIENT_ID and complete device flow."
        )
    token = one.access_token

    existing = load_existing(out_path)
    # Pages with content are skipped on resume; skipped (empty) ones are retried.
    downloaded = {pid for pid, p in existing.items() if p.get("content_html")}
    if existing:
        print(f"  Resuming with {len(existing)} pages already in {out_path.name}")

    total_skipped = 0
    async with httpx.AsyncClient(timeout=TIMEOUT) as client:
        await asyncio.sleep(INITIAL_DELAY)
        notebooks = await fetch_all(client, token, f"{GRAPH_BASE}/me/onenote/notebooks")
        target = next((n for n in notebooks if n.get("displayName") == notebook_name), None)
        if not target:
            raise RuntimeError(
                f'Notebook "{notebook_name}" not found. '
                f"Available: {[n.get('displayName') for n in notebooks]}"
            )

        sections = await get_all_sections(client, token, target["id"])

        save_marker = len(existing)
        try:
            for section in sections:
                pages = await fetch_all(
                    client, token,
                    f"{GRAPH_BASE}/me/onenote/sections/{section['id']}/pages",
                    COLLECTION_DELAY,
                )
                new_in_section = 0
                for page in pages:
                    if page["id"] in downloaded:
                        continue
                    try:
                        r = await get_with_retry(
                            client,
                            token,
                            f"{GRAPH_BASE}/me/onenote/pages/{page['id']}/content",
                        )
                        content_html = r.text
                    except SkippableStatusError as e:
                        total_skipped += 1
                        print(f"    ! Skipped page {page.get('title', page['id'])}: {e}")
                        content_html = ""
                    existing[page["id"]] = {
                        "notebook": notebook_name,
                        "section": section.get("displayName", ""),
                        "page_title": page.get("title", ""),
                        "page_id": page["id"],
                        "content_html": content_html,
                    }
                    if content_html:
                        downloaded.add(page["id"])
                    new_in_section += 1
                    if len(existing) - save_marker >= SAVE_EVERY:
                        save_pages(out_path, list(existing.values()))
                        save_marker = len(existing)
                        print(f"  ... saved {len(existing)} pages so far")
                    _throttle_down()
                    await asyncio.sleep(_throttle[0])
                print(f"  [{section.get('displayName', '')}] {len(pages)} pages ({new_in_section} new)")
        except KeyboardInterrupt:
            print("\nInterrupted - saving progress...")
        finally:
            save_pages(out_path, list(existing.values()))

    print(f"\nSkipped {total_skipped} pages due to errors.")
    return list(existing.values())


async def main(argv=None):
    args = parse_args(argv)
    names = args.notebook or NOTEBOOKS
    if not names:
        sys.exit(
            "No notebooks configured. Copy .env.example to .env and set "
            "ONENOTE_NOTEBOOKS (comma-separated OneNote notebook names), "
            "or pass --notebook to run a single notebook."
        )
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    for name in names:
        out_path = RAW_DIR / f"{slugify(name)}.json"
        print(f"Extracting notebook: {name}")
        try:
            pages = await extract(name, out_path)
        except SkippableStatusError as e:
            print(f"\nAborted: rate limited or server error on {e.url}")
            print(f"Partial progress kept in {out_path} - re-run to resume.")
            continue
        print(f"\nTotal pages extracted: {len(pages)}")
        save_pages(out_path, pages)
        print(f"Saved to {out_path}")


def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        description="Extract OneNote notebook pages into per-notebook JSON files"
    )
    parser.add_argument(
        "--notebook",
        action="append",
        default=None,
        metavar="NAME",
        help="Notebook name to extract (repeatable; default: all in NOTEBOOKS)",
    )
    return parser.parse_args(argv)


if __name__ == "__main__":
    asyncio.run(main())