#!/usr/bin/env python3
"""Build the ChromaDB index from the raw extracted notes in data/raw/."""

import argparse
import json
import sys
from pathlib import Path

from chromadb import PersistentClient

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (
    COLLECTION_NAME,
    DB_PATH,
    RAW_DIR,
    LocalEmbeddingFunction,
    chunk_text,
    html_to_text,
    slugify,
    stable_id,
)

def load_raw(path: Path) -> list:
    if not path.exists():
        sys.exit(f"Not found: {path}. Run extract.py first.")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def index() -> None:
    parser = argparse.ArgumentParser(description="Index OneNote notes into ChromaDB")
    parser.add_argument(
        "--reset", action="store_true", help="Delete the collection and rebuild from scratch"
    )
    parser.add_argument(
        "--notebook",
        default=None,
        metavar="NAME",
        help="Index only this notebook's raw file (default: all raw files in data/raw)",
    )
    args = parser.parse_args()

    if args.notebook:
        paths = [RAW_DIR / f"{slugify(args.notebook)}.json"]
        if not paths[0].exists():
            sys.exit(f"Not found: {paths[0]}. Run extract.py --notebook '{args.notebook}' first.")
    else:
        paths = sorted(RAW_DIR.glob("*.json"))
        if not paths:
            sys.exit(f"No raw files in {RAW_DIR}. Run extract.py first.")

    raw = []
    for path in paths:
        pages = load_raw(path)
        print(f"Loaded {len(pages)} pages from {path.name}")
        raw.extend(pages)

    DB_PATH.mkdir(parents=True, exist_ok=True)
    client = PersistentClient(path=str(DB_PATH))

    emb = LocalEmbeddingFunction()
    collection = client.get_or_create_collection(
        name=COLLECTION_NAME, embedding_function=emb
    )

    if args.reset:
        client.delete_collection(COLLECTION_NAME)
        collection = client.get_or_create_collection(
            name=COLLECTION_NAME, embedding_function=emb
        )
        print("Collection reset.")

    # Build chunk records.
    ids = []
    docs = []
    metas = []
    for page in raw:
        title = page.get("page_title", "")
        text = html_to_text(page.get("content_html", ""))
        if not text.strip():
            continue
        chunks = chunk_text(text, title)
        for i, chunk in enumerate(chunks):
            ids.append(stable_id(page["page_id"], i))
            docs.append(f"{title}\n\n{chunk}" if title else chunk)
            metas.append(
                {
                    "notebook": page.get("notebook", ""),
                    "section": page.get("section", ""),
                    "page_title": title,
                    "page_id": page["page_id"],
                }
            )

    print(f"Chunks to index: {len(ids)}")
    if not ids:
        print("Nothing to index.")
        return

    # Batch upsert to avoid huge single requests.
    BATCH = 256
    for start in range(0, len(ids), BATCH):
        end = min(start + BATCH, len(ids))
        collection.upsert(
            ids=ids[start:end],
            documents=docs[start:end],
            metadatas=metas[start:end],
        )
    print(f"Indexed {len(ids)} chunks into '{COLLECTION_NAME}'.")
    print(f"Collection count: {collection.count()}")


if __name__ == "__main__":
    index()
