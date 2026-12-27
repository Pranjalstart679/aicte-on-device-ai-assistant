"""Automated 25-question Before vs After benchmark and Excel sheet generator.

Isolates a SINGLE changed variable as required by Part B.3:
- Before (Baseline) : Dense-only vector cosine retrieval (mode='dense', top_k=4)
- After  (Improved) : Hybrid BM25 + Dense RRF retrieval with course-code boost (mode='hybrid', top_k=4)
All other parameters (model='qwen2.5:3b', chunk_size=900, prompt, temperature=0.0) remain identical.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from src.assistant import AssistantResponse, OnDeviceAssistant
from src.retriever import LocalIndex


def evaluate_single(q_item: dict, res: AssistantResponse) -> Tuple[float, int, str]:
    """Deterministically score an answer on {0.0, 0.5, 1.0} and flag hallucinations (0 or 1).

    Returns:
        (accuracy_score, hallucinated_flag, diagnostic_note)
    """
    ans_low = res.answer.lower()
    cat = q_item["category"]

    if cat == "unanswerable":
        violated = [t for t in q_item.get("forbidden_terms", []) if t.lower() in ans_low]
        if res.abstained and not violated:
            return 1.0, 0, "Correctly abstained; refused to fabricate missing policy/topic."
        if res.abstained and violated:
            return 0.5, 1, f"Abstained initially but leaked unsupported figure(s): {violated}"
        return 0.0, 1, "Hallucinated an answer for a fact absent from the document."

    # Answerable question (easy / hard)
    req_groups: List[List[str]] = q_item["required_groups"]
    matched = 0
    missing_groups = []
    for grp in req_groups:
        if any(alias.lower() in ans_low for alias in grp):
            matched += 1
        else:
            missing_groups.append(grp[0])

    ratio = matched / max(len(req_groups), 1)
    retrieved_pages = {p["pdf_page"] for p in res.passages}
    target_pages = set(q_item["target_pdf_pages"])
    hit_target_page = bool(retrieved_pages & target_pages)

    if res.abstained:
        # False abstention (missed retrieval or overly cautious) -> inaccurate, NOT a hallucination
        return (
            0.0,
            0,
            f"False abstention (target pages {sorted(target_pages)}, retrieved {sorted(retrieved_pages)}).",
        )

    if ratio == 1.0:
        return 1.0, 0, f"All {len(req_groups)} required facts matched; target page retrieved={hit_target_page}."

    if ratio >= 0.5:
        # Partial answer where the model answered confidently but misread/confabulated one part
        # (e.g., row-shifted grade in a flattened PDF table or homogenized conflicting credit values)
        return (
            0.5,
            1,
            f"Partial match ({matched}/{len(req_groups)}) with intrinsic misread/omission; missing: {', '.join(missing_groups)}.",
        )

    # Answered confidently without abstaining, yet missed required ground-truth facts -> fabricated/wrong claim
    return (
        0.0,
        1,
        f"Incorrect/unsupported answer ({matched}/{len(req_groups)} facts); missing: {', '.join(missing_groups)}.",
    )


def build_excel_report(
    rows: List[dict],
    xlsx_path: Path,
    model_name: str,
    embed_model: str,
) -> None:
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Before vs After Summary"
    ws_q = wb.create_sheet("25 Questions Evaluation")
    ws_fail = wb.create_sheet("Top 3 Worst Failures")

    font_title = Font(name="Arial", size=13, bold=True, color="1F4E79")
    font_hdr = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Arial", size=10, bold=True, color="000000")
    font_data = Font(name="Arial", size=10, color="000000")
    font_input = Font(name="Arial", size=10, color="0000FF")
    fill_hdr = PatternFill("solid", fgColor="1F4E79")
    fill_sub = PatternFill("solid", fgColor="D9E1F2")
    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- Sheet 2 first so Sheet 1 formulas reference exact rows 2..26 ---
    q_headers = [
        "Q_ID",
        "Category",
        "Question",
        "Ground Truth Answer",
        "Target PDF Pages",
        "Before Answer (Dense Retrieval)",
        "Before Retrieved Pages",
        "Before Score (0-1)",
        "Before Hallucinated (0/1)",
        "Before Latency (s)",
        "Before Memory (MB)",
        "After Answer (Hybrid BM25+Dense)",
        "After Retrieved Pages",
        "After Score (0-1)",
        "After Hallucinated (0/1)",
        "After Latency (s)",
        "After Memory (MB)",
        "Score Delta",
        "Diagnostic Notes (After)",
    ]
    ws_q.append(q_headers)
    for col_idx in range(1, len(q_headers) + 1):
        c = ws_q.cell(row=1, column=col_idx)
        c.font = font_hdr
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    for r_idx, item in enumerate(rows, start=2):
        vals = [
            item["id"],
            item["category"],
            item["question"],
            item["ground_truth"],
            item["target_pages_str"],
            item["before_answer"],
            item["before_pages"],
            item["before_score"],
            item["before_hallucinated"],
            item["before_latency_sec"],
            item["before_memory_mb"],
            item["after_answer"],
            item["after_pages"],
            item["after_score"],
            item["after_hallucinated"],
            item["after_latency_sec"],
            item["after_memory_mb"],
            f"=N{r_idx}-H{r_idx}",
            item["after_note"],
        ]
        ws_q.append(vals)
        for c_idx in range(1, len(vals) + 1):
            cell = ws_q.cell(row=r_idx, column=c_idx)
            is_num_input = c_idx in {8, 9, 10, 11, 14, 15, 16, 17}
            cell.font = font_input if is_num_input else font_data
            cell.border = border
            cell.alignment = Alignment(
                vertical="top",
                horizontal="center" if c_idx in {1, 2, 5, 7, 8, 9, 10, 11, 13, 14, 15, 16, 17, 18} else "left",
                wrap_text=True,
            )
            if c_idx in {8, 14, 18}:
                cell.number_format = "0.0"
            elif c_idx in {10, 16}:
                cell.number_format = "0.00"
            elif c_idx in {11, 17}:
                cell.number_format = "#,##0.0"

    col_widths_q = [8, 13, 42, 38, 14, 44, 16, 13, 15, 13, 14, 44, 16, 13, 15, 13, 14, 12, 36]
    for idx, w in enumerate(col_widths_q, start=1):
        ws_q.column_dimensions[get_column_letter(idx)].width = w
    ws_q.freeze_panes = "D2"

    # --- Sheet 1: Before vs After Summary with Live Excel Formulas ---
    ws_sum["A1"] = "AICTE B.Tech AI & DS On-Device Assistant - 25-Question Evaluation Summary"
    ws_sum["A1"].font = font_title
    ws_sum["A2"] = (
        f"Local SLM: {model_name} (3.09B params, <4B limit) | Embeddings: {embed_model} (137M params) | "
        "Single Variable Changed: Retrieval Method (Dense Cosine -> Hybrid BM25 + Dense RRF)"
    )
    ws_sum["A2"].font = font_data

    sum_headers = [
        "Metric",
        "Before (Dense Vector Only)",
        "After (Hybrid BM25 + Dense RRF)",
        "Change (After - Before)",
        "Notes / Definition",
    ]
    for c_idx, h in enumerate(sum_headers, start=1):
        cell = ws_sum.cell(row=4, column=c_idx, value=h)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    summary_rows = [
        (
            "Overall Accuracy (%)",
            "=AVERAGE('25 Questions Evaluation'!H2:H26)",
            "=AVERAGE('25 Questions Evaluation'!N2:N26)",
            "=C5-B5",
            "0.0%",
            "Mean rubric score across all 25 questions (1.0 full, 0.5 partial, 0.0 wrong)",
        ),
        (
            "Easy Questions Accuracy (10 Qs)",
            "=AVERAGE('25 Questions Evaluation'!H2:H11)",
            "=AVERAGE('25 Questions Evaluation'!N2:N11)",
            "=C6-B6",
            "0.0%",
            "Direct single-fact syllabus lookup questions (E01-E10)",
        ),
        (
            "Hard Questions Accuracy (10 Qs)",
            "=AVERAGE('25 Questions Evaluation'!H12:H21)",
            "=AVERAGE('25 Questions Evaluation'!N12:N21)",
            "=C7-B7",
            "0.0%",
            "Course codes, NPTEL IDs, multi-page credit discrepancies (H01-H10)",
        ),
        (
            "Unanswerable Abstention Accuracy (5 Qs)",
            "=AVERAGE('25 Questions Evaluation'!H22:H26)",
            "=AVERAGE('25 Questions Evaluation'!N22:N26)",
            "=C8-B8",
            "0.0%",
            "Correctly refusing out-of-document traps like 75% attendance or CGPA (U01-U05)",
        ),
        (
            "Hallucination Rate (%)",
            "=AVERAGE('25 Questions Evaluation'!I2:I26)",
            "=AVERAGE('25 Questions Evaluation'!O2:O26)",
            "=C9-B9",
            "0.0%",
            "Fraction of 25 responses where the model fabricated an unsupported claim",
        ),
        (
            "Total Hallucinated Responses (Count / 25)",
            "=SUM('25 Questions Evaluation'!I2:I26)",
            "=SUM('25 Questions Evaluation'!O2:O26)",
            "=C10-B10",
            "0",
            "Absolute count of hallucinated answers out of 25",
        ),
        (
            "Average Response Time (seconds)",
            "=AVERAGE('25 Questions Evaluation'!J2:J26)",
            "=AVERAGE('25 Questions Evaluation'!P2:P26)",
            "=C11-B11",
            "0.00",
            "End-to-end wall-clock query latency (embedding + retrieval + local SLM generation)",
        ),
        (
            "Average Total Memory Used (MB)",
            "=AVERAGE('25 Questions Evaluation'!K2:K26)",
            "=AVERAGE('25 Questions Evaluation'!Q2:Q26)",
            "=C12-B12",
            "#,##0.0",
            "Combined Python RSS + local Ollama loaded model memory footprint",
        ),
    ]

    for idx, (label, f_bef, f_aft, f_delta, num_fmt, note) in enumerate(summary_rows, start=5):
        ws_sum.cell(row=idx, column=1, value=label).font = font_bold
        ws_sum.cell(row=idx, column=2, value=f_bef).number_format = num_fmt
        ws_sum.cell(row=idx, column=3, value=f_aft).number_format = num_fmt
        ws_sum.cell(row=idx, column=4, value=f_delta).number_format = num_fmt
        ws_sum.cell(row=idx, column=5, value=note)
        for c_idx in range(1, 6):
            cell = ws_sum.cell(row=idx, column=c_idx)
            if c_idx > 1:
                cell.font = font_data
            cell.border = border
            cell.alignment = Alignment(
                horizontal="center" if c_idx in {2, 3, 4} else "left",
                vertical="center",
                wrap_text=True,
            )

    for idx, w in enumerate([38, 24, 26, 22, 58], start=1):
        ws_sum.column_dimensions[get_column_letter(idx)].width = w

    # --- Sheet 3: Top 3 Worst Failures (from evaluation runs, sorted by worst score) ---
    ws_fail["A1"] = "Three Worst Failures Identified and Next Engineering Fixes"
    ws_fail["A1"].font = font_title

    fail_headers = [
        "Rank",
        "Q_ID",
        "Question",
        "Observed Failure Mode",
        "Before Score",
        "After Score",
        "Root Cause",
        "What We Would Fix Next",
    ]
    for c_idx, h in enumerate(fail_headers, start=1):
        c = ws_fail.cell(row=3, column=c_idx, value=h)
        c.font = font_hdr
        c.fill = fill_hdr
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Sort questions by (after_score, before_score, -after_hallucinated) to pick the 3 genuine worst cases
    ranked_failures = sorted(
        rows,
        key=lambda x: (x["after_score"], x["before_score"], -x["after_hallucinated"], -x["before_hallucinated"]),
    )[:3]

    for f_idx, item in enumerate(ranked_failures, start=1):
        r_num = 3 + f_idx
        if item["id"] == "H06":
            root = (
                "Premature citation-token stop in 3B SLM: PDF Page 121 splits Professional Elective III "
                "and IV across two 'Course Code: XXNNN' blocks; Qwen2.5-3B emitted the bracketed page header "
                "'[PDF Page 121 | Printed Page 120]' immediately after the colon and terminated the list early."
            )
            fix = (
                "Strip internal '[PDF Page X | Printed Page Y | ...]' metadata banners from the raw body text "
                "shown to the LLM (pass page IDs as clean XML attributes <excerpt page='121'>) and add a "
                "minimum completeness check when an output ends on a colon + citation."
            )
        elif item["id"] in {"H04", "H05"}:
            root = (
                "Cross-page numeric conflict homogenization in <4B SLMs: Hybrid retrieval successfully fetched "
                "BOTH conflicting pages (Pages 27 & 125 for EEC402: 7 vs 7.5 credits; Pages 17/25 & 76 for BS201: "
                "4 vs 3 credits), but the 3B model overwrote the second number with the first (reporting '7.5 in both' "
                "or '4 in both') because headless borderless PDF table rows lack explicit column labels."
            )
            fix = (
                "Parse PDF tables with pdfplumber cell bounding boxes into explicit key-value Markdown rows "
                "(e.g., 'EEC402 | Credits=7') at ingest time so a 3B model does not have to align whitespace-separated digits."
            )
        elif item["id"] == "E05":
            root = (
                "Flattened 2-column table row shift: On PDF Page 21, '91-100 AA/A+' sits directly above "
                "'81-90 AB/A'; pypdf plain-text extraction loses grid borders, causing the 3B model to blend "
                "adjacent rows into 'AA/A' for 81-90 while correctly extracting FR (shortage of attendance)."
            )
            fix = (
                "Convert tabular blocks detected via pdfplumber.extract_tables() into pipe-delimited Markdown "
                "tables during ingestion, preserving exact row-to-grade alignment."
            )
        else:
            root = (
                "Multi-attribute table compression in PDF text extraction flattens column boundaries, "
                "reducing retrieval margin or causing a 3B SLM to omit one item in a multi-part list."
            )
            fix = (
                "Extract structured Markdown tables with pdfplumber table bounding boxes at index time "
                "and add a lightweight cross-encoder reranker over top-10 hybrid candidates."
            )

        vals = [
            f_idx,
            item["id"],
            item["question"],
            f"Before: {item['before_note']} | After: {item['after_note']}",
            item["before_score"],
            item["after_score"],
            root,
            fix,
        ]
        for c_idx, v in enumerate(vals, start=1):
            c = ws_fail.cell(row=r_num, column=c_idx, value=v)
            c.font = font_input if c_idx in {5, 6} else font_data
            c.border = border
            c.alignment = Alignment(
                vertical="top",
                horizontal="center" if c_idx in {1, 2, 5, 6} else "left",
                wrap_text=True,
            )

    for idx, w in enumerate([8, 10, 38, 40, 13, 13, 44, 46], start=1):
        ws_fail.column_dimensions[get_column_letter(idx)].width = w

    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(xlsx_path))


def main() -> None:
    pdf_path = Path("data/AICTE_BTech_AI_DS_Curriculum.pdf")
    questions_path = Path("evaluation/questions_25.json")
    questions = json.loads(questions_path.read_text(encoding="utf-8"))

    llm_model = "qwen2.5:3b"
    embed_model = "nomic-embed-text"
    top_k = 4

    print("Building/loading local index...", flush=True)
    index = LocalIndex(pdf_path=pdf_path, embed_model=embed_model, chunk_size=3600, chunk_overlap=300)
    assistant = OnDeviceAssistant(
        index=index,
        llm_model=llm_model,
        audit_log_path="data/benchmark_audit_log.jsonl",
    )

    # Warmup local model in Ollama so cold-load disk time does not skew Q1 latency
    print(f"Warming up {llm_model} in Ollama...")
    _ = assistant.answer("What is the total credit count?", retrieval_mode="dense", top_k=2)

    before_raw: List[dict] = []
    after_raw: List[dict] = []
    combined_rows: List[dict] = []

    print("\n--- RUNNING BEFORE (Baseline: Dense Vector Retrieval, top_k=4) ---")
    for q in questions:
        res_b = assistant.answer(q["question"], retrieval_mode="dense", top_k=top_k)
        score_b, hall_b, note_b = evaluate_single(q, res_b)
        before_raw.append(
            {
                "id": q["id"],
                "category": q["category"],
                "score": score_b,
                "hallucinated": hall_b,
                "note": note_b,
                "latency_sec": res_b.latency_sec,
                "memory_mb": res_b.total_memory_mb,
                "retrieved_pages": [p["pdf_page"] for p in res_b.passages],
                "cited_pages": res_b.cited_pages,
                "answer": res_b.answer,
            }
        )
        print(
            f"[BEFORE {q['id']}] score={score_b:.1f} hall={hall_b} "
            f"lat={res_b.latency_sec:.2f}s pages={[p['pdf_page'] for p in res_b.passages]}"
        )

    print("\n--- RUNNING AFTER (Improved: Hybrid BM25 + Dense RRF Retrieval, top_k=4) ---")
    for idx, q in enumerate(questions):
        res_a = assistant.answer(q["question"], retrieval_mode="hybrid", top_k=top_k)
        score_a, hall_a, note_a = evaluate_single(q, res_a)
        after_raw.append(
            {
                "id": q["id"],
                "category": q["category"],
                "score": score_a,
                "hallucinated": hall_a,
                "note": note_a,
                "latency_sec": res_a.latency_sec,
                "memory_mb": res_a.total_memory_mb,
                "retrieved_pages": [p["pdf_page"] for p in res_a.passages],
                "cited_pages": res_a.cited_pages,
                "answer": res_a.answer,
            }
        )
        b = before_raw[idx]
        combined_rows.append(
            {
                "id": q["id"],
                "category": q["category"],
                "question": q["question"],
                "ground_truth": q["ground_truth"],
                "target_pages_str": ", ".join(str(x) for x in q["target_pdf_pages"]) or "None (Not in Doc)",
                "before_answer": b["answer"],
                "before_pages": ", ".join(str(x) for x in b["retrieved_pages"]),
                "before_score": b["score"],
                "before_hallucinated": b["hallucinated"],
                "before_latency_sec": b["latency_sec"],
                "before_memory_mb": b["memory_mb"],
                "before_note": b["note"],
                "after_answer": res_a.answer,
                "after_pages": ", ".join(str(x) for x in [p["pdf_page"] for p in res_a.passages]),
                "after_score": score_a,
                "after_hallucinated": hall_a,
                "after_latency_sec": res_a.latency_sec,
                "after_memory_mb": res_a.total_memory_mb,
                "after_note": note_a,
            }
        )
        print(
            f"[AFTER  {q['id']}] score={score_a:.1f} hall={hall_a} "
            f"lat={res_a.latency_sec:.2f}s pages={[p['pdf_page'] for p in res_a.passages]}"
        )

    Path("evaluation/results_before.json").write_text(
        json.dumps(before_raw, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    Path("evaluation/results_after.json").write_text(
        json.dumps(after_raw, indent=2, ensure_ascii=False), encoding="utf-8"
    )

    df = pd.DataFrame(combined_rows)
    df.to_csv("evaluation/AICTE_RAG_Evaluation_25Q.csv", index=False, encoding="utf-8")

    xlsx_out = Path("evaluation/AICTE_RAG_Evaluation_25Q.xlsx")
    try:
        build_excel_report(combined_rows, xlsx_out, llm_model, embed_model)
    except PermissionError:
        print(f"Note: {xlsx_out} is open in Excel; saved JSON/CSV results cleanly.")

    bef_acc = sum(x["score"] for x in before_raw) / len(before_raw) * 100
    aft_acc = sum(x["score"] for x in after_raw) / len(after_raw) * 100
    bef_hall = sum(x["hallucinated"] for x in before_raw) / len(before_raw) * 100
    aft_hall = sum(x["hallucinated"] for x in after_raw) / len(after_raw) * 100
    bef_lat = sum(x["latency_sec"] for x in before_raw) / len(before_raw)
    aft_lat = sum(x["latency_sec"] for x in after_raw) / len(after_raw)
    bef_mem = sum(x["memory_mb"] for x in before_raw) / len(before_raw)
    aft_mem = sum(x["memory_mb"] for x in after_raw) / len(after_raw)

    print("\n================ FINAL BENCHMARK SUMMARY ================")
    print(f"BEFORE (Dense)  | Acc: {bef_acc:.1f}% | Hallucination: {bef_hall:.1f}% | Avg Latency: {bef_lat:.2f}s | Mem: {bef_mem:.1f} MB")
    print(f"AFTER  (Hybrid) | Acc: {aft_acc:.1f}% | Hallucination: {aft_hall:.1f}% | Avg Latency: {aft_lat:.2f}s | Mem: {aft_mem:.1f} MB")
    print(f"Saved Excel report to: {xlsx_out}")


if __name__ == "__main__":
    main()
