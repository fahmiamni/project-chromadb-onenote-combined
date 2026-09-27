#!/usr/bin/env python3
"""Extract all page content from a specific OneNote notebook into a JSON file.

Reuses the auth (MSAL token cache + refresh) from the existing OneNote MCP server
at C:\\Users\\ASUS\\onenote-mcp-server, so you do not need to re-authenticate.
Uses its own httpx client with retry/backoff on rate limits (429) and a short
delay between requests so we stay within Microsoft Graph API limits.
"""

import argparse
import asyncio
import json
import logging
import sys
from pathlib import Path

import httpx

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import NOTEBOOKS, RAW_DIR, slugify

logging.getLogger("httpx").setLevel(logging.WARNING)
logging.getLogger("onenote_mcp_server").setLevel(logging.WARNING)

REPO_ROOT = Path(__file__).resolve().parent.parent

ONENOTE_MCP_DIR = r"C:\Users\ASUS\onenote-mcp-server"
GRAPH_BASE = "https://graph.microsoft.com/v1.0"
TIMEOUT = 60.0
MAX_RETRIES = 10
INITIAL_DELAY = 3.0  # seconds to wait before first request
REQUEST_DELAY = 0.6  # seconds between page content requests
SAVE_EVERY = 50  # save progress every N pages
COLLECTION_DELAY = 2.0  # seconds between top-level collection fetches


class PageSkipped(Exception):
    pass


class SkippableStatusError(Exception):
    def __init__(self, status, url):
        self.status = status
        self.url = url
        super().__init__(f"{status} for {url}")


async def get_with_retry(client: httpx.AsyncClient, token: str, url: str) -> httpx.Response:
    """GET with retry/backoff on 429 and 5xx, honoring Retry-After."""
    for attempt in range(1, MAX_RETRIES + 1):
        r = await client.get(url, headers={"Authorization": f"Bearer {token}"})
        if r.status_code == 404:
            # No longer exists -> skip permanently.
            raise SkippableStatusError(404, url)
        if r.status_code in (429,) or r.status_code >= 500:
            retry_after = r.headers.get("Retry-After")
            wait = float(retry_after) if retry_after else min(2 ** (attempt + 1), 60)
            print(f"    ! {r.status_code} on {url} - retry {attempt}/{MAX_RETRIES} in {wait}s")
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


async def extract(notebook_name: str, out_path: Path) -> list:
    sys.path.insert(0, ONENOTE_MCP_DIR)
    import onenote_mcp_server as one

    if not await one.ensure_valid_token():
        raise RuntimeError(
            "Not authenticated. Run OneNote MCP authentication first, "
            "or set AZURE_CLIENT_ID and complete device flow."
        )
    token = one.access_token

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

        total_skipped = 0
        all_pages = []
        for section in sections:
            pages = await fetch_all(
                client, token, f"{GRAPH_BASE}/me/onenote/sections/{section['id']}/pages"
            )
            for page in pages:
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
                all_pages.append(
                    {
                        "notebook": notebook_name,
                        "section": section.get("displayName", ""),
                        "page_title": page.get("title", ""),
                        "page_id": page["id"],
                        "content_html": content_html,
                    }
                )
                if len(all_pages) % SAVE_EVERY == 0:
                    with open(out_path, "w", encoding="utf-8") as f:
                        json.dump(all_pages, f, ensure_ascii=False, indent=2)
                    print(f"  ... saved {len(all_pages)} pages so far")
                await asyncio.sleep(REQUEST_DELAY)
            print(f"  [{section.get('displayName', '')}] {len(pages)} pages")

    print(f"\nSkipped {total_skipped} pages due to errors.")
    return all_pages


async def main(argv=None):
    args = parse_args(argv)
    names = args.notebook or NOTEBOOKS
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    for name in names:
        out_path = RAW_DIR / f"{slugify(name)}.json"
        print(f"Extracting notebook: {name}")
        pages = await extract(name, out_path)
        print(f"\nTotal pages extracted: {len(pages)}")

        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(pages, f, ensure_ascii=False, indent=2)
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
