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

## Requirements

- **Authentication**: `extract.py` reuses the MSAL token cache from the
  OneNote MCP server at `~/onenote-mcp-server` (override with the
  `ONENOTE_MCP_DIR` env var). Authenticate there first.
- **Notebook names** (required): list them in `.env` as `ONENOTE_NOTEBOOKS`
  (see [Configure your notebooks](#configure-your-notebooks)).
- **Index location**: set `ONENOTE_DB_PATH` to relocate the index
  (default: `data/` in this repo).

## Other files

- `src/debug_check.py` — diagnostic: verifies auth and prints
  notebooks/sections/page counts.
- `src/common.py` — shared helpers (chunking, HTML cleaning, embedding
  function, config constants).
