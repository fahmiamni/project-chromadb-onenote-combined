#!/usr/bin/env python3
"""Shared helpers: HTML -> text cleaning, chunking, and embedding function."""

import hashlib
import os
import re
from pathlib import Path

from bs4 import BeautifulSoup
from dotenv import load_dotenv

from chromadb import Documents, EmbeddingFunction, Embeddings
from sentence_transformers import SentenceTransformer

REPO_ROOT = Path(__file__).resolve().parent.parent
# Optional user config from .env in the repo root (gitignored).
load_dotenv(REPO_ROOT / ".env")

# Allow relocating the index (e.g. a synced copy on another machine).
DB_PATH = Path(os.environ.get("ONENOTE_DB_PATH") or REPO_ROOT / "data")
RAW_DIR = REPO_ROOT / "data" / "raw"
COLLECTION_NAME = "onenote_notes"
EMBEDDING_MODEL = "all-MiniLM-L6-v2"

# Notebook names come from ONENOTE_NOTEBOOKS (comma-separated) in .env or the
# environment; names must match OneNote display names exactly (case-sensitive).
# No defaults here: extract.py refuses to run until the user configures them.
NOTEBOOKS = [
    s.strip()
    for s in os.environ.get("ONENOTE_NOTEBOOKS", "").split(",")
    if s.strip()
]


def slugify(name: str) -> str:
    """Filename-safe slug for a notebook name (e.g. 'Onenote Work' -> 'onenote-work')."""
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")

# Rough ~500 token target: ~750 chars for MiniLM's whitespace tokenizer.
CHUNK_CHARS = 750
CHUNK_OVERLAP = 100


def html_to_text(html: str) -> str:
    """Convert OneNote page HTML into clean plain text."""
    if not html:
        return ""
    soup = BeautifulSoup(html, "lxml")
    # OneNote puts real content in <div data-tag="..."> paragraphs; grab all text.
    for tag in soup(["style", "script", "head", "meta", "link"]):
        tag.decompose()

    # Preserve paragraph/heading breaks so chunk boundaries are sensible.
    for br in soup.find_all("br"):
        br.replace_with("\n")
    for p in soup.find_all(["p", "div", "h1", "h2", "h3", "h4", "li"]):
        p.append("\n")

    text = soup.get_text("\n")
    # Collapse whitespace runs but keep single newlines between lines.
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.split("\n")]
    lines = [ln for ln in lines if ln]

    # Re-join so paragraph breaks become blank lines (visual separation).
    joined = "\n".join(lines)
    # Remove excessive blank lines.
    joined = re.sub(r"\n{3,}", "\n\n", joined)
    return joined.strip()


def chunk_text(text: str, page_title: str) -> list[str]:
    """Split text into overlapping chunks of ~CHUNK_CHARS characters."""
    # Prefer splitting on existing double newlines first.
    blocks = re.split(r"\n\s*\n", text)
    blocks = [b.strip() for b in blocks if b.strip()]

    chunks: list[str] = []
    current = ""
    for block in blocks:
        if len(block) > CHUNK_CHARS:
            # A single over-long block: hard split it.
            if current:
                chunks.append(current)
                current = ""
            chunks.extend(_hard_split(block))
        elif len(current) + len(block) + 2 <= CHUNK_CHARS:
            current = (current + "\n\n" + block).strip() if current else block
        else:
            chunks.append(current)
            current = block

    if current:
        chunks.append(current)

    return chunks or [page_title]


def _hard_split(text: str) -> list[str]:
    parts = []
    while len(text) > CHUNK_CHARS:
        split_at = text.rfind("\n", 0, CHUNK_CHARS)
        if split_at == -1:
            split_at = CHUNK_CHARS
        parts.append(text[:split_at].strip())
        text = text[split_at:].strip()
    if text:
        parts.append(text)
    return parts


def stable_id(page_id: str, index: int) -> str:
    """Deterministic ID for a chunk (so re-indexing overwrites cleanly)."""
    raw = f"{page_id}::{index}"
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:32]


class LocalEmbeddingFunction(EmbeddingFunction[Documents]):
    """Embedding function backed by sentence-transformers (all-MiniLM-L6-v2)."""

    def __init__(self):
        self._model = None

    def _get_model(self) -> SentenceTransformer:
        if self._model is None:
            self._model = SentenceTransformer(EMBEDDING_MODEL)
        return self._model

    def __call__(self, input: Documents) -> Embeddings:
        model = self._get_model()
        return model.encode(
            list(input), batch_size=64, show_progress_bar=False
        ).tolist()
