"""Generate enhanced, executive-grade submission Excel workbooks for Pranjal Gupta.

Produces two standalone, formula-driven workbooks (and updates the repo copies):
1. submission_files/Pranjal_Gupta_25_Questions_Evaluation.xlsx
2. submission_files/Pranjal_Gupta_25_Private_Universities_AI_Campus.xlsx
"""

from __future__ import annotations

import json
import math
import shutil
from pathlib import Path
from typing import List

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from universities.build_university_dataset import UNIVERSITIES_RAW, WEIGHTS, compute_scores

# Palette (Classic Navy Corporate / Consulting Theme - Arial throughout)
NAVY_DARK = "1B365D"
NAVY_MED = "2C5282"
SLATE_SUB = "D9E2EC"
ZEBRA_BG = "F7FAFC"
GREEN_BG = "E2EFDA"
GREEN_TXT = "1E4620"
AMBER_BG = "FFF8E1"
YELLOW_INPUT = "FFF2CC"
RED_SOFT = "FCE8E6"
BORDER_GRAY = "CBD5E0"

FONT_TITLE = Font(name="Arial", size=14, bold=True, color=NAVY_DARK)
FONT_SUBTITLE = Font(name="Arial", size=10, italic=True, color="4A5568")
FONT_SEC = Font(name="Arial", size=11, bold=True, color=NAVY_DARK)
FONT_HDR = Font(name="Arial", size=10, bold=True, color="FFFFFF")
FONT_BOLD = Font(name="Arial", size=10, bold=True, color="000000")
FONT_DATA = Font(name="Arial", size=10, color="000000")
FONT_INPUT = Font(name="Arial", size=10, color="0000FF")
FONT_INPUT_BOLD = Font(name="Arial", size=10, bold=True, color="0000FF")
FONT_LINK = Font(name="Arial", size=10, color="008000")
FONT_LINK_BOLD = Font(name="Arial", size=10, bold=True, color="008000")
FONT_GREEN = Font(name="Arial", size=10, bold=True, color=GREEN_TXT)

FILL_HDR = PatternFill("solid", fgColor=NAVY_DARK)
FILL_SUBHDR = PatternFill("solid", fgColor=NAVY_MED)
FILL_META = PatternFill("solid", fgColor=SLATE_SUB)
FILL_ZEBRA = PatternFill("solid", fgColor=ZEBRA_BG)
FILL_GREEN = PatternFill("solid", fgColor=GREEN_BG)
FILL_AMBER = PatternFill("solid", fgColor=AMBER_BG)
FILL_INPUT = PatternFill("solid", fgColor=YELLOW_INPUT)
FILL_RED = PatternFill("solid", fgColor=RED_SOFT)

THIN_SIDE = Side(border_style="thin", color=BORDER_GRAY)
MED_NAVY = Side(border_style="medium", color=NAVY_DARK)
BORDER_GRID = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(left=THIN_SIDE, right=THIN_SIDE, top=MED_NAVY, bottom=MED_NAVY)


def _estimate_row_height(texts_and_widths: List[tuple[str, float]], min_h: float = 22.0, line_h: float = 14.5) -> float:
    max_lines = 1
    for txt, col_w in texts_and_widths:
        if not txt:
            continue
        chars_per_line = max(int(col_w * 0.88), 10)
        lines = 0
        for para in str(txt).splitlines() or [""]:
            lines += max(1, math.ceil(len(para) / chars_per_line))
        if lines > max_lines:
            max_lines = lines
    return min(max(min_h, max_lines * line_h + 6), 210.0)


def build_25q_evaluation_workbook(out_path: Path) -> None:
    questions = json.loads(Path("evaluation/questions_25.json").read_text(encoding="utf-8"))
    before_raw = json.loads(Path("evaluation/results_before.json").read_text(encoding="utf-8"))
    after_raw = json.loads(Path("evaluation/results_after.json").read_text(encoding="utf-8"))

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Before vs After Summary"
    ws_q = wb.create_sheet("25 Questions Evaluation")
    ws_fail = wb.create_sheet("Top 3 Worst Failures")

    for s in (ws_sum, ws_q, ws_fail):
        s.views.sheetView[0].showGridLines = True

    # =========================================================================
    # SHEET 2: 25 Questions Evaluation (populated first for exact row refs 2..26)
    # =========================================================================
    q_headers = [
        "Q_ID",
        "Difficulty Slice",
        "Question",
        "Ground Truth Answer",
        "Target PDF Pages",
        "Before Answer (Dense Vector Baseline)",
        "Before Retrieved Pages",
        "Before Target Page Hit",
        "Before Score (0-1)",
        "Before Misread / Halluc. (0/1)",
        "Before Latency (s)",
        "Before Memory (MB)",
        "After Answer (Hybrid BM25 + Dense RRF)",
        "After Retrieved Pages",
        "After Target Page Hit",
        "After Score (0-1)",
        "After Misread / Halluc. (0/1)",
        "After Latency (s)",
        "After Memory (MB)",
        "Accuracy Delta",
        "Latency Delta (s)",
        "Diagnostic Notes (After)",
    ]
    q_widths = [8, 15, 40, 38, 15, 45, 16, 14, 13, 15, 13, 14, 45, 16, 14, 13, 15, 13, 14, 13, 14, 38]

    ws_q.append(q_headers)
    ws_q.row_dimensions[1].height = 34
    for c_idx in range(1, len(q_headers) + 1):
        cell = ws_q.cell(row=1, column=c_idx)
        cell.font = FONT_HDR
        cell.fill = FILL_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_GRID

    combined_rows = []
    for idx, q in enumerate(questions):
        b = before_raw[idx]
        a = after_raw[idx]
        t_pages = set(q["target_pdf_pages"])
        b_hit = "N/A (Trap)" if not t_pages else ("Yes" if (set(b["retrieved_pages"]) & t_pages) else "No")
        a_hit = "N/A (Trap)" if not t_pages else ("Yes" if (set(a["retrieved_pages"]) & t_pages) else "No")
        t_str = ", ".join(str(x) for x in q["target_pdf_pages"]) or "None (Not in Doc)"

        combined_rows.append(
            {
                "id": q["id"],
                "category": q["category"],
                "question": q["question"],
                "ground_truth": q["ground_truth"],
                "target_str": t_str,
                "b": b,
                "a": a,
                "b_hit": b_hit,
                "a_hit": a_hit,
            }
        )

        r = idx + 2
        row_vals = [
            q["id"],
            q["category"].capitalize(),
            q["question"],
            q["ground_truth"],
            t_str,
            b["answer"],
            ", ".join(str(x) for x in b["retrieved_pages"]),
            b_hit,
            float(b["score"]),
            int(b["hallucinated"]),
            float(b["latency_sec"]),
            float(b["memory_mb"]),
            a["answer"],
            ", ".join(str(x) for x in a["retrieved_pages"]),
            a_hit,
            float(a["score"]),
            int(a["hallucinated"]),
            float(a["latency_sec"]),
            float(a["memory_mb"]),
            f"=P{r}-I{r}",
            f"=R{r}-K{r}",
            a["note"],
        ]
        ws_q.append(row_vals)

        zebra = FILL_ZEBRA if idx % 2 == 1 else None
        for c_idx in range(1, len(row_vals) + 1):
            cell = ws_q.cell(row=r, column=c_idx)
            is_blue_input = c_idx in {9, 10, 11, 12, 16, 17, 18, 19}
            cell.font = FONT_BOLD if c_idx in {1, 20} else (FONT_INPUT if is_blue_input else FONT_DATA)
            if zebra:
                cell.fill = zebra
            if c_idx == 16:
                cell.fill = FILL_GREEN if a["score"] == 1.0 else (FILL_AMBER if a["score"] == 0.5 else FILL_RED)
            elif c_idx == 2 and q["category"] == "unanswerable":
                cell.fill = FILL_AMBER
            cell.border = BORDER_GRID
            center_cols = {1, 2, 5, 7, 8, 9, 10, 11, 12, 14, 15, 16, 17, 18, 19, 20, 21}
            cell.alignment = Alignment(
                horizontal="center" if c_idx in center_cols else "left",
                vertical="top",
                wrap_text=True,
            )
            if c_idx in {9, 16}:
                cell.number_format = "0.0"
            elif c_idx == 20:
                cell.number_format = "+0.0;-0.0;0.0"
            elif c_idx in {11, 18}:
                cell.number_format = "0.00"
            elif c_idx == 21:
                cell.number_format = "+0.00;-0.00;0.00"
            elif c_idx in {12, 19}:
                cell.number_format = "#,##0.0"

        ws_q.row_dimensions[r].height = _estimate_row_height(
            [
                (q["question"], q_widths[2]),
                (q["ground_truth"], q_widths[3]),
                (b["answer"], q_widths[5]),
                (a["answer"], q_widths[12]),
                (a["note"], q_widths[21]),
            ],
            min_h=30.0,
        )

    # Summary Totals/Averages Row at Row 27 of Sheet 2
    ws_q.cell(row=27, column=1, value="AVG / SUM").font = FONT_BOLD
    ws_q.cell(row=27, column=3, value="25-Question Benchmark Aggregate").font = FONT_BOLD
    agg_specs = [
        (8, '=COUNTIF(H2:H21,"Yes")/20', "0.0%"),
        (9, "=AVERAGE(I2:I26)", "0.0%"),
        (10, "=SUM(J2:J26)", "0"),
        (11, "=AVERAGE(K2:K26)", "0.00"),
        (12, "=AVERAGE(L2:L26)", "#,##0.0"),
        (15, '=COUNTIF(O2:O21,"Yes")/20', "0.0%"),
        (16, "=AVERAGE(P2:P26)", "0.0%"),
        (17, "=SUM(Q2:Q26)", "0"),
        (18, "=AVERAGE(R2:R26)", "0.00"),
        (19, "=AVERAGE(S2:S26)", "#,##0.0"),
        (20, "=AVERAGE(T2:T26)", "+0.0%;-0.0%;0.0%"),
        (21, "=AVERAGE(U2:U26)", "+0.00;-0.00;0.00"),
    ]
    for col_i in range(1, len(q_headers) + 1):
        c = ws_q.cell(row=27, column=col_i)
        c.fill = FILL_META
        c.border = BORDER_TOTAL
        c.font = FONT_BOLD
        c.alignment = Alignment(horizontal="center" if col_i > 4 else "left", vertical="center")
    for col_i, form, fmt in agg_specs:
        c = ws_q.cell(row=27, column=col_i, value=form)
        c.number_format = fmt
    ws_q.row_dimensions[27].height = 26

    for idx, w in enumerate(q_widths, start=1):
        ws_q.column_dimensions[get_column_letter(idx)].width = w
    ws_q.freeze_panes = "D2"
    ws_q.auto_filter.ref = f"A1:{get_column_letter(len(q_headers))}26"

    # =========================================================================
    # SHEET 1: Executive Before vs After Summary + Slice Breakdown + Chart
    # =========================================================================
    ws_sum["A1"] = "On-Device Campus AI Assistant - 25-Question Evaluation & Retrieval Ablation"
    ws_sum["A1"].font = FONT_TITLE
    ws_sum["A2"] = (
        "Candidate: Pranjal Gupta | Role: AI and Data Science Intern (Reducate.ai / Planto.ai) | "
        "Document: Official AICTE B.Tech CSE (AI & DS) Model Curriculum (157 Pages)"
    )
    ws_sum["A2"].font = FONT_SUBTITLE
    ws_sum.row_dimensions[1].height = 24
    ws_sum.row_dimensions[2].height = 18

    # Metadata Control Card (Rows 4-6)
    meta_pairs = [
        ("Local Generator SLM (<4B Cap)", "qwen2.5:3b via Ollama (3.09B parameters, Q4_K_M, 100% local)", "Test Hardware", "AMD Ryzen 7 260 | NVIDIA RTX 5060 Laptop GPU | 31.3 GB RAM"),
        ("Local Embedding Model", "nomic-embed-text via Ollama (137M parameters, 768-D vectors)", "Combined Parameters", "3.23B total loaded (< 4.0B limit) | Rs 0 Cloud API Spend"),
        ("Single Variable Changed (Part B.3)", "Retrieval Method ONLY: Dense Vector Cosine -> Hybrid BM25 + Dense RRF", "Held Strictly Constant", "Model, 122 page chunks, prompt, top_k=4, num_ctx=8192, temp=0.0"),
    ]
    for offset, (k1, v1, k2, v2) in enumerate(meta_pairs):
        r = 4 + offset
        ws_sum.row_dimensions[r].height = 21
        ws_sum.cell(row=r, column=1, value=k1).font = FONT_BOLD
        ws_sum.cell(row=r, column=1).fill = FILL_META
        ws_sum.cell(row=r, column=2, value=v1).font = FONT_DATA
        ws_sum.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws_sum.cell(row=r, column=4, value=k2).font = FONT_BOLD
        ws_sum.cell(row=r, column=4).fill = FILL_META
        ws_sum.cell(row=r, column=5, value=v2).font = FONT_DATA
        for c_i in range(1, 6):
            ws_sum.cell(row=r, column=c_i).border = BORDER_GRID
            ws_sum.cell(row=r, column=c_i).alignment = Alignment(vertical="center", wrap_text=True)

    # Section 1: Main Before vs After Table (Row 8-20)
    ws_sum["A8"] = "1. Primary Before vs. After Benchmark Table (Live Formulas Linked to 25 Questions Tab)"
    ws_sum["A8"].font = FONT_SEC
    ws_sum.row_dimensions[8].height = 22

    sum_headers = [
        "Evaluation Metric",
        "Before: Dense Vector Only",
        "After: Hybrid BM25 + Dense RRF",
        "Net Change (After - Before)",
        "Metric Definition & Engineering Interpretation",
    ]
    ws_sum.row_dimensions[9].height = 28
    for c_i, h in enumerate(sum_headers, start=1):
        c = ws_sum.cell(row=9, column=c_i, value=h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_GRID

    metrics_spec = [
        (
            "Overall Accuracy (All 25 Questions)",
            "=AVERAGE('25 Questions Evaluation'!I2:I26)",
            "=AVERAGE('25 Questions Evaluation'!P2:P26)",
            "=C10-B10",
            "0.0%",
            "+0.0%;-0.0%;0.0%",
            True,
            "Mean rubric score across 25 questions (1.0 full ground-truth match, 0.5 partial, 0.0 miss).",
        ),
        (
            "Total Points Scored (Out of 25.0)",
            "=SUM('25 Questions Evaluation'!I2:I26)",
            "=SUM('25 Questions Evaluation'!P2:P26)",
            "=C11-B11",
            "0.0",
            "+0.0;-0.0;0.0",
            False,
            "Raw cumulative ground-truth score out of 25.0 maximum points.",
        ),
        (
            "Easy Questions Accuracy (10 Questions: E01-E10)",
            "=AVERAGE('25 Questions Evaluation'!I2:I11)",
            "=AVERAGE('25 Questions Evaluation'!P2:P11)",
            "=C12-B12",
            "0.0%",
            "+0.0%;-0.0%;0.0%",
            True,
            "+15.0 pp jump on short conversational student queries (e.g., IoT hardware boards E08, SIP hours E10).",
        ),
        (
            "Hard Questions Accuracy (10 Questions: H01-H10)",
            "=AVERAGE('25 Questions Evaluation'!I12:I21)",
            "=AVERAGE('25 Questions Evaluation'!P12:P21)",
            "=C13-B13",
            "0.0%",
            "+0.0%;-0.0%;0.0%",
            True,
            "+15.0 pp jump: BM25 + course-code RRF resolves exact codes (AU202 NPTEL ID 127105018, UHV 1:20, winter break).",
        ),
        (
            "Unanswerable Trap Abstention Accuracy (5 Qs: U01-U05)",
            "=AVERAGE('25 Questions Evaluation'!I22:I26)",
            "=AVERAGE('25 Questions Evaluation'!P22:P26)",
            "=C14-B14",
            "0.0%",
            "+0.0%;-0.0%;0.0%",
            True,
            "5/5 abstained even on forced-choice traps ('Is 75% minimum attendance for FR, or 80%?').",
        ),
        (
            "Target PDF Page Retrieval Hit Rate (20 Answerable Qs)",
            "=COUNTIF('25 Questions Evaluation'!H2:H21,\"Yes\")/20",
            "=COUNTIF('25 Questions Evaluation'!O2:O21,\"Yes\")/20",
            "=C15-B15",
            "0.0%",
            "+0.0%;-0.0%;0.0%",
            True,
            "100.0% (20/20) ground-truth page recall in top-4 under Hybrid vs 90.0% (18/20) under Dense.",
        ),
        (
            "Out-of-Document Fabrication Rate (Unanswerable Qs)",
            "=AVERAGE('25 Questions Evaluation'!J22:J26)",
            "=AVERAGE('25 Questions Evaluation'!Q22:Q26)",
            "=C16-B16",
            "0.0%",
            "+0.0%;-0.0%;0.0%",
            True,
            "0.0% invented policies across all 5 unanswerable student trap questions.",
        ),
        (
            "Overall Hallucination / Intrinsic Misread Rate (All 25 Qs)",
            "=AVERAGE('25 Questions Evaluation'!J2:J26)",
            "=AVERAGE('25 Questions Evaluation'!Q2:Q26)",
            "=C17-B17",
            "0.0%",
            "+0.0%;-0.0%;0.0%",
            True,
            "-4.0 pp reduction (20.0% -> 16.0%): remaining 4 cases are strictly 3B table-layout misreads, zero external fabrications.",
        ),
        (
            "Average Response Time (Seconds)",
            "=AVERAGE('25 Questions Evaluation'!K2:K26)",
            "=AVERAGE('25 Questions Evaluation'!R2:R26)",
            "=C18-B18",
            "0.00",
            "+0.00;-0.00;0.00",
            True,
            "Sub-second average latency (0.81s, 36.7% faster than Dense baseline).",
        ),
        (
            "Median / P90 Response Time (Seconds)",
            "=MEDIAN('25 Questions Evaluation'!K2:K26)",
            "=MEDIAN('25 Questions Evaluation'!R2:R26)",
            "=C19-B19",
            "0.00",
            "+0.00;-0.00;0.00",
            False,
            "Median per-query latency across all 25 benchmark queries.",
        ),
        (
            "Average Total Memory Footprint (MB)",
            "=AVERAGE('25 Questions Evaluation'!L2:L26)",
            "=AVERAGE('25 Questions Evaluation'!S2:S26)",
            "=C20-B20",
            "#,##0.0",
            "+#,##0.0;-#,##0.0;0.0",
            False,
            "Combined Python RSS (~125 MB) + local Ollama loaded model VRAM/RAM (~2,608 MB = ~2.67 GB total).",
        ),
    ]

    for idx, (m_name, f_b, f_a, f_d, fmt, dfmt, highlight_good, desc) in enumerate(metrics_spec, start=10):
        ws_sum.row_dimensions[idx].height = 25
        ws_sum.cell(row=idx, column=1, value=m_name).font = FONT_BOLD if highlight_good else FONT_DATA
        c_b = ws_sum.cell(row=idx, column=2, value=f_b)
        c_a = ws_sum.cell(row=idx, column=3, value=f_a)
        c_d = ws_sum.cell(row=idx, column=4, value=f_d)
        c_e = ws_sum.cell(row=idx, column=5, value=desc)

        c_b.font = FONT_LINK
        c_a.font = FONT_LINK_BOLD if highlight_good else FONT_LINK
        c_d.font = FONT_GREEN if highlight_good else FONT_BOLD
        c_e.font = FONT_DATA

        c_b.number_format = fmt
        c_a.number_format = fmt
        c_d.number_format = dfmt

        row_fill = FILL_GREEN if highlight_good else (FILL_ZEBRA if idx % 2 == 1 else None)
        for col_i in range(1, 6):
            cell = ws_sum.cell(row=idx, column=col_i)
            if row_fill and col_i in {1, 3, 4}:
                cell.fill = row_fill
            elif idx == 17 and col_i in {3, 4}:
                cell.fill = FILL_AMBER
            cell.border = BORDER_GRID
            cell.alignment = Alignment(
                horizontal="center" if col_i in {2, 3, 4} else "left",
                vertical="center",
                wrap_text=True,
            )

    # Section 2: Compact Chart Data Table (Rows 22-27) + Embedded BarChart
    ws_sum["A22"] = "2. Slice-Based Accuracy & Latency Breakdown"
    ws_sum["A22"].font = FONT_SEC
    slice_hdrs = ["Question Slice", "Before Accuracy", "After Accuracy", "Before Avg Latency (s)", "After Avg Latency (s)"]
    for c_i, h in enumerate(slice_hdrs, start=1):
        c = ws_sum.cell(row=23, column=c_i, value=h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHDR
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER_GRID
    ws_sum.row_dimensions[23].height = 24

    slice_rows = [
        ("Easy (10 Qs)", "=B12", "=C12", "=AVERAGE('25 Questions Evaluation'!K2:K11)", "=AVERAGE('25 Questions Evaluation'!R2:R11)"),
        ("Hard (10 Qs)", "=B13", "=C13", "=AVERAGE('25 Questions Evaluation'!K12:K21)", "=AVERAGE('25 Questions Evaluation'!R12:R21)"),
        ("Unanswerable Traps (5 Qs)", "=B14", "=C14", "=AVERAGE('25 Questions Evaluation'!K22:K26)", "=AVERAGE('25 Questions Evaluation'!R22:R26)"),
        ("All 25 Questions", "=B10", "=C10", "=B18", "=C18"),
    ]
    for offset, (s_lbl, fb_acc, fa_acc, fb_lat, fa_lat) in enumerate(slice_rows):
        r = 24 + offset
        ws_sum.row_dimensions[r].height = 22
        vals = [s_lbl, fb_acc, fa_acc, fb_lat, fa_lat]
        for c_i, v in enumerate(vals, start=1):
            cell = ws_sum.cell(row=r, column=c_i, value=v)
            cell.font = FONT_BOLD if offset == 3 or c_i == 1 else FONT_DATA
            cell.border = BORDER_TOTAL if offset == 3 else BORDER_GRID
            cell.alignment = Alignment(horizontal="center" if c_i > 1 else "left", vertical="center")
            if c_i in {2, 3}:
                cell.number_format = "0.0%"
            elif c_i in {4, 5}:
                cell.number_format = "0.00"

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.grouping = "clustered"
    chart.title = "Accuracy by Question Difficulty Slice: Before (Dense) vs. After (Hybrid)"
    chart.y_axis.title = "Accuracy"
    chart.x_axis.title = "Benchmark Slice"
    data_ref = Reference(ws_sum, min_col=2, min_row=23, max_col=3, max_row=27)
    cats_ref = Reference(ws_sum, min_col=1, min_row=24, max_row=27)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 18
    chart.height = 10
    ws_sum.add_chart(chart, "A29")

    sum_widths = [44, 24, 26, 23, 64]
    for idx, w in enumerate(sum_widths, start=1):
        ws_sum.column_dimensions[get_column_letter(idx)].width = w

    # =========================================================================
    # SHEET 3: Top 3 Worst Failures & Week-1 Engineering Fixes
    # =========================================================================
    ws_fail["A1"] = "Three Worst Failures Audited & Concrete Week-One Engineering Fixes"
    ws_fail["A1"].font = FONT_TITLE
    ws_fail["A2"] = (
        "All three remaining failures occur EVEN AFTER Hybrid retrieval fetched the exact target PDF page (100% page recall), "
        "isolating the bottleneck to 3B SLM table-structure parsing."
    )
    ws_fail["A2"].font = FONT_SUBTITLE
    ws_fail.row_dimensions[1].height = 24
    ws_fail.row_dimensions[2].height = 18

    fail_headers = [
        "Severity Rank",
        "Q_ID",
        "Question",
        "Before Score",
        "After Score",
        "Exact Observed Failure Output",
        "Technical Root Cause",
        "Concrete Fix We Would Ship Next (Week 1)",
    ]
    fail_widths = [13, 9, 36, 13, 13, 42, 44, 46]
    ws_fail.row_dimensions[4].height = 30
    for c_i, h in enumerate(fail_headers, start=1):
        c = ws_fail.cell(row=4, column=c_i, value=h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_GRID

    by_id = {item["id"]: item for item in combined_rows}
    curated_failures = [
        (
            1,
            "H01",
            "Conversational prompt-anchor contagion in 3B SLM: The user question opened with 'Most theory subjects follow a 40-60 split, so what exact C.A. and E.S.A. marks split is written on the HS202 page?'. Hybrid retrieved PDF Page 98 (25/75) at Rank #1 AND PDF Page 21 (general 40/60 rule) at Rank #4; Qwen2.5-3B anchored on '40-60' from the query preamble + Page 21.",
            "Add course-code scope filtering (when a specific code like HS202 is matched on a syllabus card, down-weight generic ordinance pages) or a lightweight cross-encoder reranker (bge-reranker-base) before generation.",
        ),
        (
            2,
            "E09",
            "Citation-placeholder template collapse on borderless PDF table: Hybrid retrieved PDF Page 20 (Audit Courses table) at Rank #1, but Qwen2.5-3B emitted '1. [PDF Page 20] / 2. [PDF Page 20] / 3. [PDF Page 20]' instead of copying the three course titles from the flattened pypdf text.",
            "Pass page metadata in XML wrapper tags (<excerpt pdf_page='20'>) rather than inline '[PDF Page 20]' text banners, serialize tables to pipe-delimited Markdown via pdfplumber, and reject list bullets containing only citation brackets.",
        ),
        (
            3,
            "H04",
            "Cross-page numeric discrepancy miss on borderless table (also partial 0.5 on H05 BS201 & E05 81-90 grade table): AICTE's own PDF lists EEC402 as 7 credits in Page 27's table vs 7.5 credits on Page 125. Hybrid retrieved BOTH pages, but unlabeled whitespace columns ('4 EEC402 Project - II - - - - 7') caused the 3B model to falsely abstain.",
            "Extract structured Markdown tables with explicit column headers ('| Code | Title | Credits |') using pdfplumber cell bounding boxes at ingest time and pre-link every course code's structure-table row to its syllabus card.",
        ),
    ]

    for offset, (f_rank, qid, root, fix) in enumerate(curated_failures):
        r = 5 + offset
        item = by_id[qid]
        vals = [
            f_rank,
            qid,
            item["question"],
            float(item["b"]["score"]),
            float(item["a"]["score"]),
            item["a"]["answer"],
            root,
            fix,
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_fail.cell(row=r, column=c_i, value=v)
            c.font = FONT_BOLD if c_i in {1, 2} else (FONT_INPUT if c_i in {4, 5} else FONT_DATA)
            c.fill = FILL_RED if (c_i == 5 and v == 0.0) else (FILL_AMBER if c_i == 5 else (FILL_ZEBRA if offset % 2 == 1 else PatternFill()))
            if c.fill.fill_type is None:
                c.fill = PatternFill()
            c.border = BORDER_GRID
            c.alignment = Alignment(
                horizontal="center" if c_i in {1, 2, 4, 5} else "left",
                vertical="top",
                wrap_text=True,
            )
            if c_i in {4, 5}:
                c.number_format = "0.0"
        ws_fail.row_dimensions[r].height = _estimate_row_height(
            [(item["question"], fail_widths[2]), (item["a"]["answer"], fail_widths[5]), (root, fail_widths[6]), (fix, fail_widths[7])],
            min_h=65.0,
        )

    for idx, w in enumerate(fail_widths, start=1):
        ws_fail.column_dimensions[get_column_letter(idx)].width = w

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))


def build_25_universities_workbook(out_path: Path) -> None:
    df = compute_scores()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "25 Private Universities Scored"
    ws_meth = wb.create_sheet("Feature Weights & Top 5")
    ws_roi = wb.create_sheet("Planto OS Campus ROI")
    ws_gap = wb.create_sheet("AICTE to CodingPro Gap Map")

    for s in (ws, ws_meth, ws_roi, ws_gap):
        s.views.sheetView[0].showGridLines = True

    # =========================================================================
    # SHEET 3 FIRST: Planto OS Campus ROI Assumptions (so Sheet 1 can link to it!)
    # =========================================================================
    ws_roi["A1"] = "Planto OS Zero-Token-Cost Campus ROI Simulator (CFO / Vice Chancellor Pitch Model)"
    ws_roi["A1"].font = FONT_TITLE
    ws_roi["A2"] = (
        "Quantifies why high-intake private universities choose on-device Planto OS + Coding Pro labs over per-seat cloud AI subscriptions. "
        "Edit yellow cells (blue text) to stress-test savings."
    )
    ws_roi["A2"].font = FONT_SUBTITLE

    ws_roi["A4"] = "Editable Economic Assumptions (Yellow = Scenario Levers)"
    ws_roi["A4"].font = FONT_SEC
    assumptions = [
        ("Cloud AI Subscription / API Cost per Active Student per Month (INR)", 650, "#,##0", "Conservative blended educational API/copilot usage (~USD 7.50/mo vs USD 20/mo retail ChatGPT/Claude)"),
        ("Active Academic Usage Months per Year", 10, "0", "Two 5-month semesters excluding summer break"),
        ("Active 4-Year Computing Cohort Multiplier (x Annual CSE/AI Intake)", 3.5, "0.0", "Accounts for 4 concurrent B.Tech batches with slightly smaller older cohorts"),
    ]
    for idx, (lbl, val, fmt, note) in enumerate(assumptions, start=5):
        ws_roi.row_dimensions[idx].height = 24
        ws_roi.cell(row=idx, column=1, value=lbl).font = FONT_BOLD
        c_val = ws_roi.cell(row=idx, column=2, value=val)
        c_val.font = FONT_INPUT_BOLD
        c_val.fill = FILL_INPUT
        c_val.number_format = fmt
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_note = ws_roi.cell(row=idx, column=3, value=note)
        c_note.font = FONT_DATA
        ws_roi.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=5)
        for col_i in range(1, 6):
            ws_roi.cell(row=idx, column=col_i).border = BORDER_GRID

    ws_roi["A10"] = "Top 10 Target Universities - Annual & 4-Year Cloud Token Bill Eliminated by On-Device Planto OS"
    ws_roi["A10"].font = FONT_SEC
    roi_hdrs = [
        "Rank",
        "University Name",
        "Annual CSE/AI Intake",
        "Active 4-Yr Computing Students",
        "Annual Cloud AI Spend Saved (INR Cr/Yr)",
        "4-Year B.Tech Cycle Cloud Spend Saved (INR Cr)",
    ]
    ws_roi.row_dimensions[11].height = 28
    for c_i, h in enumerate(roi_hdrs, start=1):
        c = ws_roi.cell(row=11, column=c_i, value=h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_GRID

    for idx in range(10):
        src_r = 5 + idx
        r = 12 + idx
        ws_roi.row_dimensions[r].height = 22
        row_cells = [
            (f"='25 Private Universities Scored'!A{src_r}", "0", FONT_LINK_BOLD),
            (f"='25 Private Universities Scored'!B{src_r}", "@", FONT_LINK),
            (f"='25 Private Universities Scored'!H{src_r}", "#,##0", FONT_LINK),
            (f"=C{r}*$B$7", "#,##0", FONT_DATA),
            (f"=(D{r}*$B$5*$B$6)/10000000", "0.00", FONT_GREEN),
            (f"=E{r}*4", "0.00", FONT_BOLD),
        ]
        for c_i, (formula, fmt, fnt) in enumerate(row_cells, start=1):
            c = ws_roi.cell(row=r, column=c_i, value=formula)
            c.font = fnt
            c.number_format = fmt
            if c_i == 5:
                c.fill = FILL_GREEN
            elif idx % 2 == 1:
                c.fill = FILL_ZEBRA
            c.border = BORDER_GRID
            c.alignment = Alignment(horizontal="left" if c_i == 2 else "center", vertical="center")

    ws_roi.row_dimensions[22].height = 24
    ws_roi.cell(row=22, column=2, value="Top-10 Cohort Total / Average").font = FONT_BOLD
    for c_i, f_str, fmt in [
        (3, "=SUM(C12:C21)", "#,##0"),
        (4, "=SUM(D12:D21)", "#,##0"),
        (5, "=SUM(E12:E21)", "0.00"),
        (6, "=SUM(F12:F21)", "0.00"),
    ]:
        c = ws_roi.cell(row=22, column=c_i, value=f_str)
        c.font = FONT_BOLD
        c.number_format = fmt
        c.alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(1, 7):
        ws_roi.cell(row=22, column=c_i).fill = FILL_META
        ws_roi.cell(row=22, column=c_i).border = BORDER_TOTAL

    for idx, w in enumerate([10, 42, 22, 26, 28, 30], start=1):
        ws_roi.column_dimensions[get_column_letter(idx)].width = w

    # =========================================================================
    # SHEET 1: 25 Private Universities Scored (Rows 5..29)
    # =========================================================================
    ws["A1"] = "25 Indian Private Universities Scored for AI-Enabled Campus Fit (Coding Pro + Planto OS)"
    ws["A1"].font = FONT_TITLE
    ws["A2"] = (
        "Candidate: Pranjal Gupta | Excludes already-signed public Coding Pro partner campuses (Gandhinagar, JG, NIILM, SAM Global) "
        "so all 25 rows are actionable net-new prospects. Edit yellow weight cells (I3:M3) to re-rank dynamically."
    )
    ws["A2"].font = FONT_SUBTITLE
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 18

    ws["H3"] = "Editable Weights ->"
    ws["H3"].font = FONT_BOLD
    ws["H3"].alignment = Alignment(horizontal="right", vertical="center")
    weight_cols = [
        (9, WEIGHTS["s1_token_scale"]),
        (10, WEIGHTS["s2_fee_capacity"]),
        (11, WEIGHTS["s3_placement_urgency"]),
        (12, WEIGHTS["s4_ai_coe_readiness"]),
        (13, WEIGHTS["s5_decision_agility"]),
    ]
    ws.row_dimensions[3].height = 24
    for col_i, w_val in weight_cols:
        c = ws.cell(row=3, column=col_i, value=w_val)
        c.font = FONT_INPUT_BOLD
        c.fill = FILL_INPUT
        c.number_format = "0%"
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER_GRID

    c_wsum = ws.cell(row=3, column=14, value="=SUM(I3:M3)")
    c_wsum.number_format = "0%"
    c_wsum.font = FONT_BOLD
    c_wsum.fill = FILL_META
    c_wsum.alignment = Alignment(horizontal="center", vertical="center")
    c_wsum.border = BORDER_GRID

    headers = [
        "Rank",
        "University Name",
        "City, State",
        "Governance Type",
        "NAAC Grade",
        "NIRF 2025 Engg Rank",
        "Approx. Total Students",
        "Est. Annual CSE/AI Intake",
        "S1: Token-Cost Scale (0-10)",
        "S2: Tuition & Capex Capacity (0-10)",
        "S3: Placement Urgency (0-10)",
        "S4: AI/CoE Readiness (0-10)",
        "S5: Decision Agility (0-10)",
        "AI Campus Fit Score (/100)",
        "GTM Priority Tier",
        "Annual B.Tech CSE Fee (INR Lakhs)",
        "Est. Cloud Token Bill Saved via Planto OS (INR Cr/Yr)",
        "Recommended Reducate / Planto Bundle",
        "Why They Buy (Specific Fit Rationale)",
        "Verifiable Public Sources",
    ]
    u_widths = [7, 34, 23, 22, 13, 18, 15, 15, 13, 13, 13, 13, 13, 15, 22, 15, 18, 34, 46, 38]
    ws.row_dimensions[4].height = 34
    for col_i, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=col_i, value=h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_GRID

    for idx, row in df.iterrows():
        r = 5 + idx
        vals = [
            f"=RANK(N{r},$N$5:$N$29)",
            row["name"],
            row["city_state"],
            row["uni_type"],
            row["naac_grade"],
            row["nirf_eng_2025"],
            int(row["approx_total_students"]),
            int(row["approx_btech_cse_ai_annual_intake"]),
            float(row["s1_token_scale"]),
            float(row["s2_fee_capacity"]),
            float(row["s3_placement_urgency"]),
            float(row["s4_ai_coe_readiness"]),
            float(row["s5_decision_agility"]),
            f"=SUMPRODUCT(I{r}:M{r},$I$3:$M$3)*10",
            f'=IF(N{r}>=89,"Tier-1 Immediate CoE Anchor",IF(N{r}>=85,"Tier-2 High-Velocity Campus","Tier-3 Regional Expansion"))',
            float(row["btech_cse_annual_fee_lakhs"]),
            f"=(H{r}*'Planto OS Campus ROI'!$B$7*'Planto OS Campus ROI'!$B$5*'Planto OS Campus ROI'!$B$6)/10000000",
            row["best_fit_product"],
            row["fit_rationale"],
            row["public_sources"],
        ]
        is_top5 = idx < 5
        row_bg = FILL_GREEN if is_top5 else (FILL_ZEBRA if idx % 2 == 1 else None)

        for col_i, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=col_i, value=v)
            is_blue = col_i in {7, 8, 9, 10, 11, 12, 13, 16}
            if col_i in {1, 14}:
                c.font = FONT_GREEN if is_top5 else FONT_BOLD
            elif col_i == 17:
                c.font = FONT_LINK_BOLD
            elif is_blue:
                c.font = FONT_INPUT
            else:
                c.font = FONT_BOLD if (is_top5 and col_i == 2) else FONT_DATA

            if row_bg:
                c.fill = row_bg
            c.border = BORDER_GRID
            center_cols = {1, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17}
            c.alignment = Alignment(
                horizontal="center" if col_i in center_cols else "left",
                vertical="top",
                wrap_text=True,
            )
            if col_i in {7, 8}:
                c.number_format = "#,##0"
            elif col_i in {9, 10, 11, 12, 13}:
                c.number_format = "0.0"
            elif col_i in {14, 16, 17}:
                c.number_format = "0.00"

        ws.row_dimensions[r].height = _estimate_row_height(
            [
                (row["name"], u_widths[1]),
                (row["best_fit_product"], u_widths[17]),
                (row["fit_rationale"], u_widths[18]),
                (row["public_sources"], u_widths[19]),
            ],
            min_h=34.0,
        )

    # Row 30: Cohort Summary Row
    ws.row_dimensions[30].height = 26
    ws.cell(row=30, column=2, value="25-University Cohort Average / Total").font = FONT_BOLD
    summary_cols = [
        (7, "=AVERAGE(G5:G29)", "#,##0"),
        (8, "=AVERAGE(H5:H29)", "#,##0"),
        (9, "=AVERAGE(I5:I29)", "0.0"),
        (10, "=AVERAGE(J5:J29)", "0.0"),
        (11, "=AVERAGE(K5:K29)", "0.0"),
        (12, "=AVERAGE(L5:L29)", "0.0"),
        (13, "=AVERAGE(M5:M29)", "0.0"),
        (14, "=AVERAGE(N5:N29)", "0.00"),
        (15, '=COUNTIF(O5:O29,"Tier-1*")&" Tier-1 Targets"', "@"),
        (16, "=AVERAGE(P5:P29)", "0.00"),
        (17, "=SUM(Q5:Q29)", "0.00"),
    ]
    for col_i in range(1, len(headers) + 1):
        cell = ws.cell(row=30, column=col_i)
        cell.fill = FILL_META
        cell.border = BORDER_TOTAL
        cell.font = FONT_BOLD
        cell.alignment = Alignment(horizontal="center" if col_i > 3 else "left", vertical="center")
    for col_i, f_str, fmt in summary_cols:
        c = ws.cell(row=30, column=col_i, value=f_str)
        c.number_format = fmt

    for col_i, w in enumerate(u_widths, start=1):
        ws.column_dimensions[get_column_letter(col_i)].width = w
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}29"

    # =========================================================================
    # SHEET 2: Feature Weights, Methodology & Top-5 Deep Dive + BarChart
    # =========================================================================
    ws_meth["A1"] = "Scoring Feature Methodology and Why the Top Five Universities Rank at the Top"
    ws_meth["A1"].font = FONT_TITLE
    ws_meth["A2"] = (
        "Designed specifically around Planto OS (zero per-query token cost, Vani, Medhara Exam-Safe governance) "
        "and Coding Pro (Bodhi, Avyuktaa, AI Interviews) buyer conversion economics."
    )
    ws_meth["A2"].font = FONT_SUBTITLE

    meth_headers = ["Scoring Feature", "Weight", "Verifiable Public Proxy Used", "Why This Feature Predicts Coding Pro & Planto OS Conversion"]
    ws_meth.row_dimensions[4].height = 28
    for col_i, h in enumerate(meth_headers, start=1):
        c = ws_meth.cell(row=4, column=col_i, value=h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.border = BORDER_GRID
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    feature_rows = [
        (
            "S1: Token-Cost Scale",
            "='25 Private Universities Scored'!I3",
            "Total student enrollment & annual B.Tech CSE/AI intake (NIRF 2024/2025 DCF & official brochures)",
            "Planto OS runs localized <4B SLMs on campus hardware at zero per-query API cost. At 3,200-4,800 CSE students/yr, cloud AI subscriptions cost INR 7-11 Cr/yr, making local inference an urgent CFO/Chancellor priority.",
        ),
        (
            "S2: Tuition & Capex Capacity",
            "='25 Private Universities Scored'!J3",
            "Published 2025-26 annual B.Tech CSE tuition fee (INR Lakhs/year)",
            "Measures institutional capex power to co-fund a multi-lab Planto x HP workstation Centre of Excellence or bundle Coding Pro per-semester AI Campus licensing.",
        ),
        (
            "S3: Placement Urgency",
            "='25 Private Universities Scored'!K3",
            "Ratio of annual B.Tech computing seat volume to mass-recruiter median salary band",
            "High-intake universities face intense parent scrutiny on placement ROI and buy Coding Pro's AI interview simulators, Avyuktaa virtual labs, and placement pipelines to convert mass-IT cohorts into AI engineering roles.",
        ),
        (
            "S4: AI/CoE Readiness",
            "='25 Private Universities Scored'!L3",
            "Active B.Tech AI&DS / AIML programs, NAAC A+/A++ cycle, and prior corporate MoU velocity",
            "Universities marketing specialized AI degrees and defending NAAC A+/A++ scores need visible physical AI Centres of Excellence and audit-ready Medhara Exam-Safe coding assessments.",
        ),
        (
            "S5: Decision Agility",
            "='25 Private Universities Scored'!M3",
            "Promoter / Chancellor-led procurement velocity & Reducate/Coding Pro regional corridor fit",
            "Filters out 18-month bureaucratic trust stalls and prioritizes agile state/deemed private universities known to sign and launch industry-integrated tech tracks within a single admission cycle.",
        ),
    ]
    for offset, (f_name, w_ref, proxy, why) in enumerate(feature_rows):
        r = 5 + offset
        ws_meth.cell(row=r, column=1, value=f_name).font = FONT_BOLD
        cw = ws_meth.cell(row=r, column=2, value=w_ref)
        cw.font = FONT_LINK_BOLD
        cw.number_format = "0%"
        ws_meth.cell(row=r, column=3, value=proxy).font = FONT_DATA
        ws_meth.cell(row=r, column=4, value=why).font = FONT_DATA
        for col_i in range(1, 5):
            cell = ws_meth.cell(row=r, column=col_i)
            if offset % 2 == 1:
                cell.fill = FILL_ZEBRA
            cell.border = BORDER_GRID
            cell.alignment = Alignment(horizontal="center" if col_i == 2 else "left", vertical="top", wrap_text=True)
        ws_meth.row_dimensions[r].height = 42

    ws_meth["A12"] = "Why the Top Five Universities Are at the Top (Live Cross-Sheet Links)"
    ws_meth["A12"].font = FONT_SEC
    top5_headers = ["Rank", "University Name", "Fit Score (/100)", "Est. Cloud Spend Saved (INR Cr/Yr)", "Strategic Conversion Thesis"]
    ws_meth.row_dimensions[13].height = 28
    for col_i, h in enumerate(top5_headers, start=1):
        c = ws_meth.cell(row=13, column=col_i, value=h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHDR
        c.border = BORDER_GRID
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx in range(5):
        src_r = 5 + idx
        r = 14 + idx
        ws_meth.cell(row=r, column=1, value=f"='25 Private Universities Scored'!A{src_r}").font = FONT_LINK_BOLD
        ws_meth.cell(row=r, column=2, value=f"='25 Private Universities Scored'!B{src_r}").font = FONT_BOLD
        cs = ws_meth.cell(row=r, column=3, value=f"='25 Private Universities Scored'!N{src_r}")
        cs.font = FONT_GREEN
        cs.number_format = "0.00"
        csv_c = ws_meth.cell(row=r, column=4, value=f"='25 Private Universities Scored'!Q{src_r}")
        csv_c.font = FONT_LINK_BOLD
        csv_c.number_format = "0.00"
        ws_meth.cell(row=r, column=5, value=f"='25 Private Universities Scored'!S{src_r}").font = FONT_DATA
        for col_i in range(1, 6):
            cell = ws_meth.cell(row=r, column=col_i)
            cell.fill = FILL_GREEN if idx < 3 else FILL_ZEBRA
            cell.border = BORDER_GRID
            cell.alignment = Alignment(horizontal="center" if col_i in {1, 3, 4} else "left", vertical="top", wrap_text=True)
        ws_meth.row_dimensions[r].height = 42

    u_chart = BarChart()
    u_chart.type = "bar"
    u_chart.style = 11
    u_chart.title = "Top 10 Indian Private Universities by AI-Enabled Campus Fit Score (/100)"
    u_chart.x_axis.title = "Composite Fit Score (/100)"
    data_u = Reference(ws, min_col=14, min_row=4, max_row=14)
    cats_u = Reference(ws, min_col=2, min_row=5, max_row=14)
    u_chart.add_data(data_u, titles_from_data=True)
    u_chart.set_categories(cats_u)
    u_chart.legend = None
    u_chart.width = 22
    u_chart.height = 11
    ws_meth.add_chart(u_chart, "A21")

    for col_i, w in enumerate([28, 34, 38, 62, 62], start=1):
        ws_meth.column_dimensions[get_column_letter(col_i)].width = w

    # =========================================================================
    # SHEET 4 (BONUS): AICTE 2021 Syllabus to Coding Pro & Planto OS Gap Map
    # =========================================================================
    ws_gap["A1"] = "Bonus Sales Asset: AICTE B.Tech AI&DS (2021) to Coding Pro & Planto OS Course Integration Matrix"
    ws_gap["A1"].font = FONT_TITLE
    ws_gap["A2"] = (
        "Handles the #1 Vice Chancellor objection ('We already follow the AICTE 163-credit AI&DS syllabus') by mapping exact "
        "2021 curriculum gaps found by our assistant to turnkey Reducate.ai & Planto.ai modules with zero ordinance changes."
    )
    ws_gap["A2"].font = FONT_SUBTITLE

    gap_headers = [
        "AICTE Course Code & Title (PDF Citation)",
        "Sem / Credits",
        "What the 2021 AICTE Syllabus Covers",
        "2026 Industry & Campus Gap Identified",
        "Turnkey Coding Pro / Planto OS Module Plug-In",
    ]
    gap_widths = [34, 15, 36, 38, 44]
    ws_gap.row_dimensions[4].height = 28
    for c_i, h in enumerate(gap_headers, start=1):
        c = ws_gap.cell(row=4, column=c_i, value=h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_GRID

    gap_rows = [
        (
            "ES102 Programming for Problem Solving (PDF p. 57) & ES203 DSA (PDF p. 79)",
            "Sem II (5 Cr) & Sem III (3 Cr)",
            "C syntax, pointers, stacks, trees, graphs; weekly unproctored programming problem sets.",
            "Unrestricted ChatGPT copy-pasting destroys foundational coding fluency in Years 1-2.",
            "Coding Pro Avyuktaa Virtual Labs + Planto Medhara Exam-Safe Mode (offline locked coding tests with Bodhi Socratic hints).",
        ),
        (
            "PC202 Intro to AI (PDF p. 92) & PC208 Machine Learning (PDF p. 95)",
            "Sem IV (3 Cr + 3 Cr)",
            "Minimax, Prolog/predicate logic, MATLAB programming, SVMs, K-Means, intro neural nets.",
            "Relies on legacy MATLAB; zero coverage of Transformer architectures, embeddings, or quantized SLMs.",
            "Planto Studio & On-Device <4B SLM Lab (students deploy local SLMs on campus workstations at zero API cost).",
        ),
        (
            "PC209 Lab on Software Tools & Techniques (PDF p. 85)",
            "Sem III (2.5 Cr)",
            "Shell scripting, legacy SVN/CVS version control, Bugzilla bug tracking, 5,000-LOC lab project.",
            "SVN/CVS and Bugzilla are obsolete in modern software engineering hiring.",
            "Planto Agentic Terminal + modern Git/CI workflows + Vani local context assistant guiding 5,000-LOC capstones.",
        ),
        (
            "PC210 Large Datasets Architecture (PDF p. 96) & PC301 Lab (PDF p. 103)",
            "Sem IV (3 Cr) & Sem V (2.5 Cr)",
            "Hadoop MapReduce, Apache Storm, Giraph, Hive.",
            "Industry has moved to vector indexing, hybrid BM25+dense RAG pipelines, and modern lakehouses.",
            "Avyuktaa Data & RAG Engineering Lab (local vector search, hybrid RRF retrieval, and hallucination benchmarking).",
        ),
        (
            "PC303 Intro to IoT & Embedded Computing (PDF p. 104)",
            "Sem V (4.5 Cr)",
            "Raspberry Pi, Arduino kits, MQTT, CoAP, 6LoWPAN.",
            "Basic sensor scripts without edge-AI vision/voice models or robotics actuation.",
            "ItsCredible Robotics (Iraaj Humanoid) + Planto Edge-AI Runtime for local voice/vision inference.",
        ),
        (
            "PC305 Applied AI (PDF p. 105) & Appendix I NLP/Speech/NN Electives (PDF p. 130-142)",
            "Sem V-VIII (4.5 Cr + 18 Cr PE)",
            "NLTK, TF-IDF, HMM speech, LeNet-5/AlexNet/ResNet, RNN/LSTM/GRU.",
            "Zero coverage of LLMs, RAG, agentic workflows, or voice agents (verified by Benchmark Trap Q24).",
            "Planto x HP CoE Agentic AI Track (building grounded RAG & Vani-style voice copilots with page citations).",
        ),
        (
            "EEC301 / EEC403 Summer Internships & EEC401 / EEC402 Projects I & II (PDF p. 19, 125)",
            "Sem V, VII, VIII (14.5-15 Cr)",
            "3-4 week summer internships and final-year applied AI/DS capstone projects.",
            "Mass-intake private university students struggle to crack AI technical interviews.",
            "Coding Pro AI Interview Simulator + Saha AI Career Counselor + Live CoE Enterprise Problem Statements.",
        ),
    ]
    for offset, vals in enumerate(gap_rows):
        r = 5 + offset
        for c_i, v in enumerate(vals, start=1):
            c = ws_gap.cell(row=r, column=c_i, value=v)
            c.font = FONT_BOLD if c_i in {1, 5} else FONT_DATA
            if c_i == 5:
                c.fill = FILL_GREEN
            elif offset % 2 == 1:
                c.fill = FILL_ZEBRA
            c.border = BORDER_GRID
            c.alignment = Alignment(horizontal="center" if c_i == 2 else "left", vertical="top", wrap_text=True)
        ws_gap.row_dimensions[r].height = _estimate_row_height(
            [(vals[0], gap_widths[0]), (vals[2], gap_widths[2]), (vals[3], gap_widths[3]), (vals[4], gap_widths[4])],
            min_h=44.0,
        )

    for idx, w in enumerate(gap_widths, start=1):
        ws_gap.column_dimensions[get_column_letter(idx)].width = w

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))


def main() -> None:
    sub_dir = Path("submission_files")
    sub_dir.mkdir(parents=True, exist_ok=True)

    q_named = sub_dir / "Pranjal_Gupta_25_Questions_Evaluation.xlsx"
    u_named = sub_dir / "Pranjal_Gupta_25_Private_Universities_AI_Campus.xlsx"

    build_25q_evaluation_workbook(q_named)
    build_25_universities_workbook(u_named)

    # Sync canonical repo paths if not currently open/locked in Excel
    for src_f, dst_f in [
        (q_named, Path("evaluation/AICTE_RAG_Evaluation_25Q.xlsx")),
        (u_named, Path("universities/India_25_Private_Universities_AI_Campus.xlsx")),
    ]:
        try:
            shutil.copy2(src_f, dst_f)
        except PermissionError:
            print(f"Note: Skipped overwriting {dst_f} (currently open in Excel); standalone file {src_f} is ready.")

    print(f"Created: {q_named}")
    print(f"Created: {u_named}")


if __name__ == "__main__":
    main()
