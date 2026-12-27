"""On-device SLM Question Answering Assistant with mandatory page/passage citations."""

from __future__ import annotations

import json
import time
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import List, Optional

import psutil
import requests

from src.retriever import LocalIndex, RetrievedPassage, ensure_ollama_ready

SYSTEM_PROMPT = """You are an accurate Campus Academic Assistant answering questions strictly from the provided excerpts of the AICTE B.Tech CSE (Artificial Intelligence and Data Science) Model Curriculum.

Instructions:
1. Carefully read all provided excerpts (Excerpts 1 through 5), including tables, course codes, credit columns, and carried-over context lines.
2. Answer the question directly and concisely using ONLY facts explicitly written in the excerpts, citing the source page in brackets such as [PDF Page 21].
3. If two excerpts show a discrepancy (for example, a summary table lists 7 credits while a detailed syllabus page lists 7.5 credits), state BOTH numbers clearly with their respective [PDF Page X] citations.
4. Never guess or extrapolate unstated numbers from outside college norms (never invent a 75% or 80% attendance percentage, CGPA cutoff, rupee stipend, GPU/RAM spec, or modern LLM/Transformer/RAG module).
5. If the requested fact or policy is genuinely not stated anywhere in the excerpts, reply with: "This information is not present in the provided AICTE curriculum document." and briefly note any related context from the excerpts without guessing the missing value."""


@dataclass
class AssistantResponse:
    query: str
    answer: str
    abstained: bool
    cited_pages: List[int]
    passages: List[dict]
    latency_sec: float
    process_ram_mb: float
    ollama_ram_mb: float
    total_memory_mb: float
    retrieval_mode: str
    llm_model: str


def _measure_ollama_memory_mb(ollama_url: str) -> float:
    """Query Ollama /api/ps for exact loaded model VRAM/RAM footprint, with OS process fallback."""
    try:
        r = requests.get(f"{ollama_url}/api/ps", timeout=3)
        if r.ok:
            models = r.json().get("models", [])
            total_bytes = sum(int(m.get("size", 0)) for m in models)
            if total_bytes > 0:
                return round(total_bytes / (1024 * 1024), 1)
    except Exception:
        pass

    rss = 0
    for proc in psutil.process_iter(["name", "memory_info"]):
        try:
            name = (proc.info.get("name") or "").lower()
            if "ollama" in name and proc.info.get("memory_info"):
                rss += proc.info["memory_info"].rss
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    return round(rss / (1024 * 1024), 1)


class OnDeviceAssistant:
    """Local RAG assistant powered by a <4B parameter Ollama SLM."""

    def __init__(
        self,
        index: LocalIndex,
        llm_model: str = "qwen2.5:3b",
        ollama_url: str = "http://127.0.0.1:11434",
        audit_log_path: Optional[str | Path] = "data/audit_log.jsonl",
    ) -> None:
        self.index = index
        self.llm_model = llm_model
        self.ollama_url = ollama_url.rstrip("/")
        self.audit_log_path = Path(audit_log_path) if audit_log_path else None
        ensure_ollama_ready(self.ollama_url, required_models=[self.llm_model])

    def answer(
        self,
        query: str,
        retrieval_mode: str = "hybrid",
        top_k: int = 5,
        temperature: float = 0.0,
    ) -> AssistantResponse:
        t0 = time.perf_counter()
        retrieved: List[RetrievedPassage] = self.index.retrieve(
            query=query, top_k=top_k, mode=retrieval_mode
        )

        context_blocks = []
        for item in retrieved:
            context_blocks.append(
                f"--- EXCERPT {item.rank} (PDF Page {item.chunk.pdf_page} | "
                f"Printed Page {item.chunk.printed_page}) ---\n{item.chunk.text}"
            )
        joined_context = "\n\n".join(context_blocks)

        user_prompt = (
            f"DOCUMENT EXCERPTS:\n{joined_context}\n\n"
            f"QUESTION: {query}\n\n"
            "Answer the question concisely using ONLY facts from the excerpts above, "
            "citing [PDF Page X] for every claim."
        )

        resp = requests.post(
            f"{self.ollama_url}/api/chat",
            json={
                "model": self.llm_model,
                "stream": False,
                "options": {
                    "temperature": temperature,
                    "num_ctx": 8192,
                    "num_predict": 320,
                },
                "messages": [
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {"role": "user", "content": user_prompt},
                ],
            },
            timeout=120,
        )
        resp.raise_for_status()
        answer_text = resp.json()["message"]["content"].strip()
        latency = round(time.perf_counter() - t0, 3)

        low_ans = answer_text.lower()
        abstained = any(
            phrase in low_ans
            for phrase in [
                "not present in the provided aicte curriculum",
                "not present in the provided excerpts",
                "not explicitly provided in the excerpts",
                "not_in_document",
                "does not contain this information",
                "not mentioned in the provided",
                "not specified in the provided",
                "not stated in the provided",
                "does not specify a minimum",
                "does not specify an exact",
                "does not state a specific",
                "does not state any",
                "no mention of",
            ]
        )

        proc_ram = round(psutil.Process().memory_info().rss / (1024 * 1024), 1)
        ollama_ram = _measure_ollama_memory_mb(self.ollama_url)

        import re

        cited = sorted(
            {int(m) for m in re.findall(r"PDF Page\s*(\d+)", answer_text, re.IGNORECASE)}
        )
        if not cited and retrieved and not abstained:
            cited = [retrieved[0].chunk.pdf_page]

        passages_out = [
            {
                "rank": p.rank,
                "chunk_id": p.chunk.chunk_id,
                "pdf_page": p.chunk.pdf_page,
                "printed_page": p.chunk.printed_page,
                "section_hint": p.chunk.section_hint,
                "score": round(p.score, 4),
                "dense_score": round(p.dense_score, 4),
                "bm25_score": round(p.bm25_score, 2),
                "excerpt": p.chunk.text,
            }
            for p in retrieved
        ]

        result = AssistantResponse(
            query=query,
            answer=answer_text,
            abstained=abstained,
            cited_pages=cited,
            passages=passages_out,
            latency_sec=latency,
            process_ram_mb=proc_ram,
            ollama_ram_mb=ollama_ram,
            total_memory_mb=round(proc_ram + ollama_ram, 1),
            retrieval_mode=retrieval_mode,
            llm_model=self.llm_model,
        )

        if self.audit_log_path:
            self.audit_log_path.parent.mkdir(parents=True, exist_ok=True)
            with self.audit_log_path.open("a", encoding="utf-8") as f:
                f.write(
                    json.dumps(
                        {
                            "timestamp": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
                            **asdict(result),
                        },
                        ensure_ascii=False,
                    )
                    + "\n"
                )

        return result
