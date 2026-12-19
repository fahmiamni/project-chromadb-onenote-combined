#!/usr/bin/env python3
import asyncio, os, sys, httpx, json
sys.path.insert(0, os.environ.get('ONENOTE_MCP_DIR') or os.path.expanduser(r'~\onenote-mcp-server'))
import onenote_mcp_server as one

async def check():
    await one.ensure_valid_token()
    token = one.access_token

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