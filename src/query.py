#!/usr/bin/env python3
"""Interactive semantic search over indexed OneNote notes."""

import sys
from pathlib import Path

from chromadb import PersistentClient

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import COLLECTION_NAME, DB_PATH, LocalEmbeddingFunction


def make_client():
    client = PersistentClient(path=str(DB_PATH))
    return client


def print_results(results, n_results: int) -> None:
    if not results or not results.get("ids") or not results["ids"][0]:
        print("No results.")
        return

    ids = results["ids"][0]
    docs = results["documents"][0]
    metas = results["metadatas"][0]
    dists = results.get("distances", [None] * len(ids))[0]

    for i in range(len(ids)):
        meta = metas[i] or {}
        dist = dists[i] if dists and i < len(dists) else None
        sim = f" (similarity {1 - dist:.3f})" if dist is not None else ""

        print("=" * 70)
        print(
            f"[{i+1}] {meta.get('notebook', '?')} / {meta.get('section', '?')} "
            f"/ {meta.get('page_title', '?')}{sim}"
        )
        print("-" * 70)
        doc = docs[i] if docs and i < len(docs) else ""
        print(doc[:1200])
        print()


def main() -> None:
    import argparse

    parser = argparse.ArgumentParser(
        description="Semantic search over indexed OneNote notes"
    )
    parser.add_argument("query", nargs="?", help="Search query (omit for interactive mode)")
    parser.add_argument("-n", "--n", type=int, default=5, help="Number of results (default 5)")
    parser.add_argument(
        "--notebook", default=None, help="Filter results to a notebook name (exact match)"
    )
    parser.add_argument(
        "--section", default=None, help="Filter results to a section name (exact match)"
    )
    args = parser.parse_args()

    client = make_client()
    collection = client.get_collection(
        name=COLLECTION_NAME, embedding_function=LocalEmbeddingFunction()
    )

    where = build_where(args)

    # Interactive REPL if no query given.
    if not args.query:
        print("Interactive search. Type your query, or 'quit'/'exit' to leave.")
        while True:
            try:
                q = input("\n> ").strip()
            except (EOFError, KeyboardInterrupt):
                print()
                break
            if not q:
                continue
            if q.lower() in ("quit", "exit", "q"):
                break
            results = collection.query(
                query_texts=[q],
                n_results=args.n,
                where=where,
            )
            print_results(results, args.n)
    else:
        results = collection.query(
            query_texts=[args.query],
            n_results=args.n,
            where=where,
        )
        print_results(results, args.n)


def build_where(args) -> dict | None:
    conds = []
    if args.notebook:
        conds.append({"notebook": args.notebook})
    if args.section:
        conds.append({"section": args.section})
    if not conds:
        return None
    return conds[0] if len(conds) == 1 else {"$and": conds}


if __name__ == "__main__":
    main()
