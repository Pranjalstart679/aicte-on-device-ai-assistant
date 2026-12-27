"""Command-line interface for the on-device AICTE Curriculum AI Assistant."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from src.assistant import OnDeviceAssistant
from src.retriever import LocalIndex


def _print_response(res) -> None:
    print("\n" + "=" * 78)
    print(f"QUESTION : {res.query}")
    print("-" * 78)
    print(f"ANSWER   :\n{res.answer}")
    print("-" * 78)
    status = "ABSTAINED (Unanswerable from document)" if res.abstained else "GROUNDED"
    print(
        f"STATUS   : {status} | MODE: {res.retrieval_mode} | MODEL: {res.llm_model}\n"
        f"LATENCY  : {res.latency_sec:.2f}s | MEMORY: {res.total_memory_mb:.1f} MB "
        f"(Python {res.process_ram_mb:.1f} MB + Ollama {res.ollama_ram_mb:.1f} MB)"
    )
    print("-" * 78)
    print("RETRIEVED SOURCE PASSAGES:")
    for p in res.passages:
        preview = p["excerpt"].replace("\n", " ")
        if len(preview) > 260:
            preview = preview[:257] + "..."
        print(
            f"  [{p['rank']}] PDF Page {p['pdf_page']} (Printed p. {p['printed_page']}) "
            f"| score={p['score']:.4f} (dense={p['dense_score']:.3f}, bm25={p['bm25_score']:.1f})\n"
            f"      {preview}"
        )
    print("=" * 78 + "\n")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="On-Device Academic Q&A Assistant (<4B SLM via Ollama)"
    )
    parser.add_argument(
        "--pdf",
        default="data/AICTE_BTech_AI_DS_Curriculum.pdf",
        help="Path to public PDF syllabus (at least 40 pages)",
    )
    parser.add_argument("--model", default="qwen2.5:3b", help="Local Ollama <4B model tag")
    parser.add_argument(
        "--embed-model", default="nomic-embed-text", help="Local Ollama embedding model"
    )
    parser.add_argument(
        "--mode",
        choices=["hybrid", "dense"],
        default="hybrid",
        help="Retrieval method: hybrid (BM25 + Dense RRF) or dense (vector only)",
    )
    parser.add_argument("--top-k", type=int, default=4, help="Number of passages to retrieve")
    parser.add_argument("--query", type=str, default=None, help="Single question to run and exit")
    args = parser.parse_args()

    pdf_path = Path(args.pdf)
    if not pdf_path.exists():
        print(f"Error: PDF file not found at {pdf_path}", file=sys.stderr)
        sys.exit(1)

    print(f"Loading local index for {pdf_path.name} (embed={args.embed_model})...")
    index = LocalIndex(pdf_path=pdf_path, embed_model=args.embed_model)
    print(f"Indexed {len(index.chunks)} page-attributed passages across {pdf_path.name}.")

    assistant = OnDeviceAssistant(index=index, llm_model=args.model)

    if args.query:
        res = assistant.answer(query=args.query, retrieval_mode=args.mode, top_k=args.top_k)
        _print_response(res)
        return

    print("Interactive On-Device Q&A Ready. Type 'exit' or 'quit' to stop.\n")
    while True:
        try:
            q = input("Ask syllabus question > ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\nExiting.")
            break
        if not q:
            continue
        if q.lower() in {"exit", "quit", "q"}:
            break
        res = assistant.answer(query=q, retrieval_mode=args.mode, top_k=args.top_k)
        _print_response(res)


if __name__ == "__main__":
    main()
