"""Streamlit Web Interface for the On-Device Campus Syllabus Assistant."""

from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
import streamlit as st

from src.assistant import OnDeviceAssistant
from src.retriever import LocalIndex

st.set_page_config(
    page_title="Campus AI Copilot | On-Device Academic Q&A",
    layout="wide",
)


@st.cache_resource(show_spinner="Indexing syllabus locally via Ollama embeddings...")
def get_index(pdf_path_str: str, embed_model: str, chunk_size: int) -> LocalIndex:
    return LocalIndex(
        pdf_path=pdf_path_str,
        embed_model=embed_model,
        chunk_size=chunk_size,
    )


def main() -> None:
    st.title("On-Device Campus Academic Copilot")
    st.caption(
        "100% Local Inference (<4B Parameters) | Zero Per-Query Cloud Cost | "
        "Deterministic Page & Passage Citations | Local Audit Trail"
    )

    with st.sidebar:
        st.header("Runtime Configuration")
        llm_model = st.text_input("Local SLM (<4B via Ollama)", value="qwen2.5:3b")
        embed_model = st.text_input("Local Embedding Model", value="nomic-embed-text")
        retrieval_mode = st.selectbox(
            "Retrieval Method",
            options=["hybrid", "dense"],
            index=0,
            help="Hybrid fuses BM25 lexical search + Dense vectors (RRF) with course-code matching.",
        )
        top_k = st.slider("Passages Retrieved (top-k)", min_value=2, max_value=8, value=4)

        st.divider()
        st.subheader("Document Source")
        default_pdf = Path("data/AICTE_BTech_AI_DS_Curriculum.pdf")
        uploaded = st.file_uploader("Optional: Upload another 40+ page syllabus PDF", type=["pdf"])
        if uploaded is not None:
            upload_dest = Path("data") / uploaded.name
            upload_dest.parent.mkdir(parents=True, exist_ok=True)
            upload_dest.write_bytes(uploaded.getvalue())
            active_pdf = upload_dest
        else:
            active_pdf = default_pdf

        st.info(
            f"Active Document:\n**{active_pdf.name}**\n\n"
            "All embeddings, retrieval, and generation execute locally on device."
        )

    if not active_pdf.exists():
        st.error(f"Document not found at {active_pdf}.")
        return

    index = get_index(str(active_pdf), embed_model, 3600)
    assistant = OnDeviceAssistant(index=index, llm_model=llm_model)

    tab_qa, tab_eval, tab_audit = st.tabs(
        ["Syllabus Q&A", "Benchmark Explorer (Before vs After)", "Local Governance Audit Log"]
    )

    with tab_qa:
        st.subheader("Ask any question over the curriculum")
        sample_queries = [
            "How many total credits are there in the 4-year B.Tech AI and Data Science degree?",
            "What is the NPTEL course ID, instructor name, and host IIT mapped to AU202 Environmental Science?",
            "Which four specific CNN architectures are taught in the 'Neural Networks Architectures for Data Analysis' elective?",
            "Is 75% the minimum attendance required before getting an FR grade, or is it 80%?",
        ]
        cols = st.columns(2)
        selected_sample = None
        for idx, sq in enumerate(sample_queries):
            if cols[idx % 2].button(sq, key=f"sample_{idx}", use_container_width=True):
                selected_sample = sq

        query = st.text_input(
            "Enter question:",
            value=selected_sample or "",
            placeholder="e.g., Which CNN architectures are covered in Neural Networks Architectures for Data Analysis?",
        )

        if query:
            with st.spinner(f"Running local {llm_model} ({retrieval_mode} retrieval)..."):
                res = assistant.answer(query=query, retrieval_mode=retrieval_mode, top_k=top_k)

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Response Time", f"{res.latency_sec:.2f} s")
            m2.metric("Total Memory", f"{res.total_memory_mb:.0f} MB")
            m3.metric(
                "Grounding Status",
                "Abstained (Not in Doc)" if res.abstained else "Cited & Grounded",
            )
            m4.metric(
                "Cited PDF Pages",
                ", ".join(str(p) for p in res.cited_pages) if res.cited_pages else "None",
            )

            st.markdown("### Assistant Answer")
            if res.abstained:
                st.warning(res.answer)
            else:
                st.success(res.answer)

            st.markdown("### Exact Pages and Passages Used")
            for p in res.passages:
                header = (
                    f"Rank #{p['rank']} | PDF Page {p['pdf_page']} "
                    f"(Printed Page {p['printed_page']}) | Section: {p['section_hint']} "
                    f"| Score: {p['score']:.4f} (Dense: {p['dense_score']:.3f}, BM25: {p['bm25_score']:.1f})"
                )
                with st.expander(header, expanded=(p["rank"] <= 2)):
                    st.code(p["excerpt"], language="text")

    with tab_eval:
        st.subheader("25-Question Evaluation Results (Before vs After)")
        csv_path = Path("evaluation/AICTE_RAG_Evaluation_25Q.csv")
        if csv_path.exists():
            df = pd.read_csv(csv_path)
            st.dataframe(df, use_container_width=True)
        else:
            st.info("Run `python -m evaluation.run_benchmark` to populate the evaluation table.")

    with tab_audit:
        st.subheader("Local On-Device Query Audit Log")
        st.caption(
            "Every query, cited page, latency, and abstention decision is logged locally to disk "
            "without external telemetry."
        )
        log_path = Path("data/audit_log.jsonl")
        if log_path.exists():
            rows = [
                json.loads(line)
                for line in log_path.read_text(encoding="utf-8").splitlines()
                if line.strip()
            ]
            if rows:
                audit_df = pd.DataFrame(rows)[
                    [
                        "timestamp",
                        "retrieval_mode",
                        "llm_model",
                        "latency_sec",
                        "total_memory_mb",
                        "abstained",
                        "cited_pages",
                        "query",
                    ]
                ].iloc[::-1]
                st.dataframe(audit_df, use_container_width=True)
        else:
            st.info("No queries logged yet.")


if __name__ == "__main__":
    main()
