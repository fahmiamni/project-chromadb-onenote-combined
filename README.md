# chromadb-onenote-combined

Semantic search over your OneNote notebooks. Extracts all pages from OneNote
(via Microsoft Graph), embeds them locally, and indexes them into ChromaDB for
offline natural-language search.

## Pipeline order

Run the scripts in `src/` in this order:

```
1. extract.py   OneNote  ->  data/raw/<notebook>.json
2. index.py     data/raw/*.json  ->  ChromaDB index (data/)
3. query.py     search the index
```

```powershell
# 1. Extract all notebooks (slow, rate-limited; resumes if interrupted)
#    requires .env — see Setup below
python src\extract.py
#    or a single notebook:
python src\extract.py --notebook "Onenote Work"

# 2. Build/update the index
python src\index.py            # incremental upsert
python src\index.py --reset    # wipe collection and rebuild from scratch

# 3. Search
python src\query.py            # interactive REPL
python src\query.py "docker volumes" -n 8
python src\query.py "deploy" --notebook "Onenote Work" --section "DevOps"
```

> If `data/raw/` and `data/chroma.sqlite3` already exist,
> you can skip straight to `query.py`. Only re-run 1 + 2 to refresh.

## Setup

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt

# Required: create your local config (gitignored, never committed)
Copy-Item .env.example .env
```

Then set `AZURE_CLIENT_ID` in `.env` and sign in once — see
[Authentication](#authentication).

## Configure your notebooks

Copy `.env.example` to `.env` and edit it:

```ini
ONENOTE_NOTEBOOKS=Onenote Home,Onenote Coding
```

Names must match the exact display names in OneNote (case-sensitive), and
multiple names are comma-separated. The `.env` file is gitignored, so your
config survives updates pulled from this repo. `extract.py` won't run until
you set it (unless you pass `--notebook` for a single run).

Then extract all of them:

```powershell
python src\extract.py
```

Or point a run at a single notebook without editing anything:

```powershell
python src\extract.py --notebook "My Notes"
```

## Authentication

`extract.py` reads your notes through the Microsoft Graph API using a
Microsoft identity app registered under your own account (one-time setup):

1. Sign in to the [Azure Portal](https://portal.azure.com) →
   **Microsoft Entra ID** → **App registrations** → **New registration**.
   - Name: anything (e.g. `onenote-search`)
   - Supported account types: **Personal Microsoft accounts only** (or the
     default *any organizational directory and personal Microsoft accounts*)
   - No redirect URI needed (device-code flow)
2. **API permissions** → Add a permission → **Microsoft Graph** →
   **Delegated**: `Notes.Read`, `Notes.ReadWrite`, `User.Read`,
   `offline_access`.
3. Copy the **Application (client) ID** into `.env`:

   ```ini
   AZURE_CLIENT_ID=00000000-0000-0000-0000-000000000000
   ```

4. Sign in once:

   ```powershell
   python src\auth.py
   ```

   It prints a URL and a code — open the URL in a browser and sign in.
   Tokens are cached to `~/.onenote_mcp_tokens.json` and refreshed
   automatically from then on.

The app registration is yours alone: only your account can authorize it, and
your notes are only ever read by your own machine.

## Requirements

- **Authentication**: a free Azure app registration and a one-time
  device-code sign-in (see [Authentication](#authentication)).
- **Notebook names** (required): list them in `.env` as `ONENOTE_NOTEBOOKS`
  (see [Configure your notebooks](#configure-your-notebooks)).
- **Index location**: set `ONENOTE_DB_PATH` to relocate the index
  (default: `data/` in this repo).

## Other files

- `src/auth.py` — Microsoft Graph authentication (device flow + token
  cache). Run it directly to (re-)authenticate.
- `src/debug_check.py` — diagnostic: verifies auth and prints
  notebooks/sections/page counts.
- `src/common.py` — shared helpers (chunking, HTML cleaning, embedding
  function, config constants).
