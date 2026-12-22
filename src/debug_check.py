#!/usr/bin/env python3
"""Diagnostic: verifies auth and prints notebooks/sections/page counts."""
import asyncio, json, sys
from pathlib import Path

import httpx

sys.path.insert(0, str(Path(__file__).resolve().parent))
from auth import get_valid_token

async def check():
    token = await get_valid_token()
    if not token:
        sys.exit("Not authenticated. Run: python src\\auth.py")

    async with httpx.AsyncClient(timeout=30) as client:
        r = await client.get("https://graph.microsoft.com/v1.0/me/onenote/notebooks",
                             headers={"Authorization": f"Bearer {token}"})
        notebooks = r.json()
        print("Notebooks:", json.dumps([n.get("displayName") for n in notebooks.get("value", [])], indent=2))

        for target in notebooks.get("value", []):
            name = target.get("displayName", "")
            r2 = await client.get(f"https://graph.microsoft.com/v1.0/me/onenote/notebooks/{target['id']}/sections",
                                  headers={"Authorization": f"Bearer {token}"})
            sections = r2.json()
            print(f"\nNotebook: {name} - Sections ({len(sections.get('value', []))}):")
            for s in sections.get("value", []):
                r3 = await client.get(f"https://graph.microsoft.com/v1.0/me/onenote/sections/{s['id']}/pages",
                                      headers={"Authorization": f"Bearer {token}"})
                pages = r3.json()
                print(f"  - {s['displayName']}: {len(pages.get('value', []))} pages")
                if pages.get("value"):
                    for p in pages["value"][:2]:
                        print(f"      {p.get('title', 'no title')} (id: {p['id'][:20]}...)")

asyncio.run(check())