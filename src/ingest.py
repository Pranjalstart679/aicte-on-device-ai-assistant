"""PDF ingestion and page-preserving chunking for on-device RAG."""

from __future__ import annotations

import hashlib
import json
import re
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import List

from pypdf import PdfReader


@dataclass
class Chunk:
    chunk_id: str
    pdf_page: int
    printed_page: str
    section_hint: str
    text: str


HEADER_PREFIX = (
    "AICTE Model Curriculum for UG Degree Course in Computer Science and "
    "Engineering (Artificial Intelligence and Data Science (AI&DS))"
)


def _clean_page_text(raw_text: str, pdf_page: int) -> tuple[str, str, str]:
    """Strip repeating header banner, extract printed page number and section heading."""
    lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
    printed_page = str(pdf_page - 1) if pdf_page > 1 else "Cover"

    cleaned_lines: List[str] = []
    for idx, ln in enumerate(lines):
        if idx == 0 and HEADER_PREFIX.lower() in ln.lower():
            continue
        if idx <= 2 and re.fullmatch(r"\d{1,3}", ln):
            printed_page = ln
            continue
        cleaned_lines.append(ln)

    section_hint = ""
    for ln in cleaned_lines[:6]:
        if re.search(
            r"(SEMESTER|Course Code|Course Title|Appendix|GENERAL COURSE|PROGRAM CORE|"
            r"HUMANITIES|BASIC SCIENCE|ENGINEERING SCIENCE|PROFESSIONAL ELECTIVE|"
            r"OPEN ELECTIVE|AUDIT COURSES|INDUCTION PROGRAM|Table of Contents)",
            ln,
            re.IGNORECASE,
        ):
            section_hint = ln[:100]
            break
    if not section_hint and cleaned_lines:
        section_hint = cleaned_lines[0][:100]

    body = "\n".join(cleaned_lines).strip()
    return body, printed_page, section_hint


def load_and_chunk_pdf(
    pdf_path: str | Path,
    chunk_size: int = 3600,
    chunk_overlap: int = 300,
) -> List[Chunk]:
    """Extract PDF pages into page-attributed chunks with active course & heading tracking.

    Blank separator pages are skipped automatically. Multi-page course descriptions inherit
    their active Course Code and Course Title header until a '*****' delimiter closes the course.
    """
    pdf_path = Path(pdf_path)
    reader = PdfReader(str(pdf_path))
    chunks: List[Chunk] = []
    prev_tail = ""
    prev_pdf_page = 0
    active_course = ""

    for idx, page in enumerate(reader.pages):
        pdf_page = idx + 1
        raw = page.extract_text() or ""
        body, printed_page, section_hint = _clean_page_text(raw, pdf_page)
        if len(body) < 25:
            continue

        code_m = re.search(r"Course\s*Code\s*[:\-]?\s*([A-Za-z0-9\-\(\) ]{3,25})", body, re.IGNORECASE)
        title_m = re.search(r"Course\s*Title\s*[:\-]?\s*([^\n]{3,90})", body, re.IGNORECASE)
        if code_m and title_m:
            active_course = f"{code_m.group(1).strip()} - {title_m.group(1).strip()}"

        course_banner = f" | Active Course: {active_course}" if active_course else ""

        body_lines = body.splitlines()
        full_body = (
            f"[Preceding page tail (PDF Page {prev_pdf_page}): {prev_tail}]\n{body}"
            if prev_tail
            else body
        )
        prev_tail = " | ".join(body_lines[-3:])[:220]
        prev_pdf_page = pdf_page

        if "*****" in body and not (code_m and body.rfind("Course Code") > body.rfind("*****")):
            # If the page closes a course at the end without starting a new one after it, clear for next page
            tail_after_stars = body.split("*****")[-1]
            c2 = re.search(r"Course\s*Code\s*[:\-]?\s*([A-Za-z0-9\-\(\) ]{3,25})", tail_after_stars, re.IGNORECASE)
            t2 = re.search(r"Course\s*Title\s*[:\-]?\s*([^\n]{3,90})", tail_after_stars, re.IGNORECASE)
            if c2 and t2:
                active_course = f"{c2.group(1).strip()} - {t2.group(1).strip()}"
            else:
                active_course = ""

        if len(full_body) <= chunk_size:
            segments = [full_body]
        else:
            segments = []
            start = 0
            step = max(chunk_size - chunk_overlap, 400)
            while start < len(full_body):
                end = min(start + chunk_size, len(full_body))
                if end < len(full_body):
                    nl = full_body.rfind("\n", start + int(chunk_size * 0.5), end)
                    sp = full_body.rfind(" ", start + int(chunk_size * 0.5), end)
                    split_at = nl if nl != -1 else (sp if sp != -1 else end)
                else:
                    split_at = end
                seg = full_body[start:split_at].strip()
                if len(seg) >= 25:
                    segments.append(seg)
                if split_at >= len(full_body):
                    break
                start = max(split_at - chunk_overlap, start + step // 2)

        for seg_idx, seg in enumerate(segments):
            contextual_text = (
                f"[PDF Page {pdf_page} | Printed Page {printed_page} | {section_hint}{course_banner}]\n{seg}"
            )
            chunks.append(
                Chunk(
                    chunk_id=f"p{pdf_page:03d}_c{seg_idx:02d}",
                    pdf_page=pdf_page,
                    printed_page=printed_page,
                    section_hint=f"{section_hint}{course_banner}"[:140],
                    text=contextual_text,
                )
            )
    return chunks


def doc_fingerprint(pdf_path: str | Path, chunk_size: int, chunk_overlap: int, embed_model: str) -> str:
    p = Path(pdf_path)
    stat = p.stat()
    key = f"{p.name}:{stat.st_size}:{chunk_size}:{chunk_overlap}:{embed_model}"
    return hashlib.sha256(key.encode("utf-8")).hexdigest()[:16]


def save_chunks_json(chunks: List[Chunk], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps([asdict(c) for c in chunks], indent=2, ensure_ascii=False),
        encoding="utf-8",
    )


def load_chunks_json(path: Path) -> List[Chunk]:
    data = json.loads(path.read_text(encoding="utf-8"))
    return [Chunk(**item) for item in data]
