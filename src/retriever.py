"""Local Dense Vector and Hybrid (BM25 + Dense RRF) retrieval engine."""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
import shutil
import subprocess
import time
from typing import Iterable, List

import numpy as np
import requests
from rank_bm25 import BM25Okapi


def ensure_ollama_ready(
    ollama_url: str = "http://127.0.0.1:11434",
    required_models: Iterable[str] = (),
) -> None:
    """Ensure local Ollama daemon is listening and required models are pulled."""
    base = ollama_url.rstrip("/")
    tags_data = None
    try:
        r = requests.get(f"{base}/api/tags", timeout=2)
        if r.ok:
            tags_data = r.json()
    except requests.RequestException:
        pass

    if tags_data is None:
        ollama_bin = shutil.which("ollama")
        if not ollama_bin:
            raise RuntimeError(
                "Ollama binary not found on PATH. Install Ollama from https://ollama.com first."
            )
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(
            subprocess, "DETACHED_PROCESS", 0
        )
        subprocess.Popen(
            [ollama_bin, "serve"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            stdin=subprocess.DEVNULL,
            creationflags=creationflags,
        )
        for _ in range(30):
            time.sleep(0.5)
            try:
                r = requests.get(f"{base}/api/tags", timeout=2)
                if r.ok:
                    tags_data = r.json()
                    break
            except requests.RequestException:
                continue
        if tags_data is None:
            raise RuntimeError(f"Could not connect to local Ollama server at {base}.")

    installed = {m.get("name", "") for m in tags_data.get("models", [])}
    installed_bases = {name.split(":")[0] for name in installed}
    for req in required_models:
        if not req:
            continue
        if req not in installed and f"{req}:latest" not in installed and req not in installed_bases:
            print(f"Pulling missing local Ollama model '{req}'...")
            subprocess.run(["ollama", "pull", req], check=True)

from src.ingest import (
    Chunk,
    doc_fingerprint,
    load_and_chunk_pdf,
    load_chunks_json,
    save_chunks_json,
)

STOPWORDS = {
    "the", "and", "for", "are", "was", "were", "with", "from", "into", "that",
    "this", "these", "those", "what", "which", "where", "when", "whose", "whom",
    "how", "many", "much", "does", "have", "has", "had", "will", "would", "could",
    "should", "about", "under", "their", "there", "than", "then", "them", "they",
    "also", "such", "some", "according", "specified", "mentioned", "listed",
}


@dataclass
class RetrievedPassage:
    chunk: Chunk
    score: float
    dense_score: float
    bm25_score: float
    rank: int


def _tokenize(text: str) -> List[str]:
    raw_tokens = re.findall(r"[a-z0-9]+(?:-[a-z0-9]+)?", text.lower())
    expanded: List[str] = []
    for tok in raw_tokens:
        if len(tok) <= 1:
            continue
        if tok not in STOPWORDS:
            expanded.append(tok)
        # Split alphanumeric course codes like 'pc208' or 'mt-102' so both 'pc208' and 'pc'/'208' match
        clean = tok.replace("-", "")
        if clean != tok:
            expanded.append(clean)
        m = re.fullmatch(r"([a-z]{2,4})(\d{3})", clean)
        if m:
            expanded.append(f"{m.group(1)}-{m.group(2)}")
            expanded.append(clean)
    return expanded


class LocalIndex:
    """Self-contained on-device index supporting Dense-Only and Hybrid BM25+Dense retrieval."""

    def __init__(
        self,
        pdf_path: str | Path,
        cache_dir: str | Path = "data/index_cache",
        embed_model: str = "nomic-embed-text",
        ollama_url: str = "http://127.0.0.1:11434",
        chunk_size: int = 3600,
        chunk_overlap: int = 300,
    ) -> None:
        self.pdf_path = Path(pdf_path)
        self.cache_dir = Path(cache_dir)
        self.embed_model = embed_model
        self.ollama_url = ollama_url.rstrip("/")
        self.chunk_size = chunk_size
        self.chunk_overlap = chunk_overlap

        ensure_ollama_ready(self.ollama_url, required_models=[self.embed_model])

        fp = doc_fingerprint(self.pdf_path, chunk_size, chunk_overlap, embed_model)
        chunks_file = self.cache_dir / f"chunks_{fp}.json"
        emb_file = self.cache_dir / f"embeddings_{fp}.npy"

        if chunks_file.exists() and emb_file.exists():
            self.chunks = load_chunks_json(chunks_file)
            self.embeddings = np.load(str(emb_file))
        else:
            self.chunks = load_and_chunk_pdf(
                self.pdf_path, chunk_size=chunk_size, chunk_overlap=chunk_overlap
            )
            self.embeddings = self._embed_texts([c.text for c in self.chunks])
            save_chunks_json(self.chunks, chunks_file)
            self.cache_dir.mkdir(parents=True, exist_ok=True)
            np.save(str(emb_file), self.embeddings)

        tokenized_corpus = [_tokenize(c.text) for c in self.chunks]
        self.bm25 = BM25Okapi(tokenized_corpus)

    def _embed_texts(self, texts: List[str], batch_size: int = 32) -> np.ndarray:
        vectors: List[List[float]] = []
        for i in range(0, len(texts), batch_size):
            batch = texts[i : i + batch_size]
            resp = requests.post(
                f"{self.ollama_url}/api/embed",
                json={"model": self.embed_model, "input": batch},
                timeout=120,
            )
            resp.raise_for_status()
            embs = resp.json()["embeddings"]
            vectors.extend(embs)
        arr = np.asarray(vectors, dtype=np.float32)
        norms = np.linalg.norm(arr, axis=1, keepdims=True) + 1e-12
        return arr / norms

    def retrieve(
        self,
        query: str,
        top_k: int = 5,
        mode: str = "hybrid",
    ) -> List[RetrievedPassage]:
        """Retrieve top_k passages using either 'dense' (vector cosine) or 'hybrid' (BM25 + Dense RRF)."""
        q_vec = self._embed_texts([query])[0]
        dense_scores = (self.embeddings @ q_vec).astype(float)

        q_tokens = _tokenize(query)
        bm25_scores = (
            np.asarray(self.bm25.get_scores(q_tokens), dtype=float)
            if q_tokens
            else np.zeros(len(self.chunks), dtype=float)
        )

        if mode == "dense":
            order = np.argsort(-dense_scores)[:top_k]
            return [
                RetrievedPassage(
                    chunk=self.chunks[idx],
                    score=float(dense_scores[idx]),
                    dense_score=float(dense_scores[idx]),
                    bm25_score=float(bm25_scores[idx]),
                    rank=rank + 1,
                )
                for rank, idx in enumerate(order)
            ]

        if mode != "hybrid":
            raise ValueError(f"Unsupported retrieval mode: {mode}")

        # Reciprocal Rank Fusion (RRF) + exact course-code match boost across tables & syllabus cards
        dense_ranks = np.argsort(np.argsort(-dense_scores)) + 1
        bm25_ranks = np.argsort(np.argsort(-bm25_scores)) + 1
        rrf_k = 35.0
        combined = (1.0 / (rrf_k + dense_ranks)) + (1.25 / (rrf_k + bm25_ranks))

        # Exact alphanumeric code boost (e.g., HS202, EEC402, BS201, PC208, AU202)
        code_matches = re.findall(r"\b(?:[A-Za-z]{2,4}\s*-?\s*\d{3}|\d{6,10})\b", query)
        if code_matches:
            for idx, ch in enumerate(self.chunks):
                low = re.sub(r"[\s\-]", "", ch.text.lower())
                for cm in code_matches:
                    norm_cm = re.sub(r"[\s\-]", "", cm.lower())
                    if norm_cm in low:
                        combined[idx] += 0.055

        # Deduplicate by pdf_page so top_k always covers distinct pages (pairing summary tables & syllabus cards)
        sorted_indices = np.argsort(-combined)
        selected_indices: List[int] = []
        seen_pages = set()
        for idx in sorted_indices:
            pg = self.chunks[idx].pdf_page
            if pg not in seen_pages:
                seen_pages.add(pg)
                selected_indices.append(int(idx))
            if len(selected_indices) >= top_k:
                break

        return [
            RetrievedPassage(
                chunk=self.chunks[idx],
                score=float(combined[idx]),
                dense_score=float(dense_scores[idx]),
                bm25_score=float(bm25_scores[idx]),
                rank=rank + 1,
            )
            for rank, idx in enumerate(selected_indices)
        ]
