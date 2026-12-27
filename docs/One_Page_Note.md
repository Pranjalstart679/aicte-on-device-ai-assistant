# One-Page Note: Tools Used, Time Spent, and Week-One Build Plan

## 1. Tools Used and Exact AI Tool Disclosure (Rule 5 Compliance)

### Local On-Device Runtime & Open-Source Stack (Zero Paid APIs / Zero Cloud Models in Assistant)
* **Small Language Model (<4B Parameters)**: `Qwen2.5-3B-Instruct` (`qwen2.5:3b` via Ollama, **3.09B parameters**, Q4_K_M quantization) running 100% locally on an NVIDIA RTX 5060 Laptop GPU.
* **Local Embedding Model**: `nomic-embed-text` via Ollama (**137M parameters**, 768-dim dense embeddings). Combined loaded model parameter count is **3.23B parameters** (strictly under the 4B cap).
* **Retrieval & Ingestion Libraries**: `pypdf` (page-preserving PDF extraction over the 157-page official AICTE B.Tech CSE AI&DS Model Curriculum), `rank-bm25` (`BM25Okapi` lexical scoring), `numpy` (normalized cosine similarity and Reciprocal Rank Fusion), `psutil` + Ollama `/api/ps` (live RAM/VRAM profiling).
* **Interfaces & Reporting**: `streamlit` (local interactive web UI with passage inspector and JSONL audit viewer), `openpyxl` & `pandas` (formula-driven `.xlsx` evaluation and university scoring workbooks).

### AI Tools Used During Development (Where and How)
* **Antigravity (AI Coding & Research Assistant)**: Used to scaffold the modular Python RAG repository (`src/`, `cli.py`, `app.py`), automate the `openpyxl` workbook formatting scripts, and cross-check public NIRF 2024/2025 rankings, NAAC grades, and B.Tech CSE fee disclosures across the 25 private universities.
* **Human Judgment & Verification**: Every one of the 25 test questions (including the multi-page credit discrepancy questions `H04`/`H05` and the 5 unanswerable academic traps `U01`-`U05`), the experimental isolation of a single variable (`dense` vs `hybrid` retrieval), the 5-feature buyer-conversion weighting tailored to Planto OS and Coding Pro, and every line of retrieval/scoring code were verified against the raw 157-page AICTE PDF and real local benchmark outputs.

---

## 2. Time Spent Breakdown

| Phase | Activity | Time Spent |
| :--- | :--- | :---: |
| **Product & Syllabus Study** | Studied `reducate.ai`, `planto.ai` (`Planto OS`, `Vani`, `Medhara`), `codingpro.online` (`Bodhi`, `Avyuktaa`, partner campuses), and audited the 157-page AICTE AI&DS PDF. | **1.5 hrs** |
| **Part A: Build** | Built page-aware PDF chunker, local Ollama embedding cache, Dense vs Hybrid (BM25 + Dense RRF + course-code boost) retriever, citation-enforced SLM runner, CLI, and Streamlit UI. | **2.5 hrs** |
| **Part B: Measure** | Authored 25 ground-truth questions (10 Easy, 10 Hard, 5 Unanswerable), ran automated Before/After benchmarks, profiled latency & memory, and diagnosed top 3 failure modes. | **2.0 hrs** |
| **Part C: Data & Bonus** | Researched public NIRF/NAAC/fee data for 25 net-new private universities, built formula-driven scoring `.xlsx`, and created the bonus AICTE-to-CodingPro course integration matrix. | **2.0 hrs** |
| **Part D: Pitch & Packaging** | Prepared clean setup `README.md`, verified fresh-run execution, recorded the 3-min VC demo pitch and 1-2 min video interview, and organized the public Drive submission. | **1.5 hrs** |
| **Total** | **End-to-End Execution** | **9.5 hrs** |

---

## 3. What I Would Build in Week One at Reducate.ai / Planto.ai

Rather than proposing a multi-month research roadmap, I would ship **one production-usable module in 5 days** that directly improves **Planto OS / Coding Pro university pilots**:

### Project: Deterministic Citation & Numeric Claim Guard + Multi-Ordinance Benchmark Harness for Campus `Vani` / `Bodhi`

* **Why Week One Needs This**: Our Part B benchmark exposed the exact failure modes that break trust with a Vice Chancellor or Dean during a campus pilot: (1) cross-page table-vs-syllabus discrepancies (`EEC402` 7 vs 7.5 credits), and (2) `<4B` SLMs occasionally extrapolating numbers or missing tabular rows when PDF tables flatten cleanly.
* **Days 1-2 (Table-Aware Ingestion + Entity Linking)**: Upgrade PDF ingestion with `pdfplumber` bounding-box table extraction to Markdown tables and automatic course-code entity linking (so querying `BS201` or `EEC402` always links its Semester Structure row with its detailed syllabus card).
* **Days 3-4 (Zero-Latency Numeric & Citation Verifier for `<4B` SLMs)**: Build a lightweight post-generation verification filter (<15 ms CPU overhead, zero extra LLM calls) aligned with Planto's **Medhara** governance philosophy—every number, percentage, credit value, and `[PDF Page X]` citation emitted by a `<4B` model is verified against the retrieved source spans, automatically triggering safe abstention if unverified.
* **Day 5 (1-Click University Pilot Onboarding CLI)**: Package a 5-minute pilot script where the BD/Academic team drops *any* prospective university's B.Tech ordinance + NAAC SSR PDF into a folder and auto-generates: (a) a live local Q&A demo index, (b) a 20-question grounding scorecard, and (c) an automated **Syllabus-to-CodingPro Gap Report** ready for the VC pitch deck.
