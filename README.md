# On-Device Campus Academic AI Assistant (AICTE B.Tech AI & Data Science)

A 100% local, zero-API-cost question answering assistant built over the official 157-page **AICTE Model Curriculum for UG Degree Course in Computer Science and Engineering (Artificial Intelligence and Data Science)**.

Built for the **Reducate.ai / Planto.ai AI and Data Science Intern** assignment, the system demonstrates the core engineering thesis behind **Planto OS** (`Vani` on-device context assistant, `Medhara` audit-ready governance, zero per-query cloud token cost) and **Coding Pro** (`Bodhi` / `Avyuktaa` AI-enabled university campuses).

---

## 1. Architecture and Model Footprint (Strictly Under 4B Parameters)

* **Generator SLM**: `qwen2.5:3b` via Ollama (`Qwen2.5-3B-Instruct`, **3.09 billion parameters**, Q4_K_M quantization).
* **Embedding Model**: `nomic-embed-text` via Ollama (**137 million parameters**, 768-dimensional normalized dense vectors).
* **Combined Loaded Parameter Count**: **3.23 billion parameters** (< 4B cap). Zero paid APIs, zero cloud calls, works completely offline once models are pulled.
* **Source Document**: `data/AICTE_BTech_AI_DS_Curriculum.pdf` (**157 pages**, official AICTE B.Tech AI&DS model curriculum).
* **Page and Passage Grounding**: Every chunk preserves its 1-indexed PDF page number, printed page number, active `Course Code - Course Title` header across multi-page course descriptions, and a 3-line carryover from the preceding page bottom. Every answer cites `[PDF Page X]` and displays the exact verbatim retrieved passages.
* **Auto-Daemon Startup**: `src/retriever.py` automatically detects if `ollama serve` is inactive on `127.0.0.1:11434`, starts the local server in the background, and pulls missing models if needed so first-time runs succeed without manual terminal juggling.

---

## 2. Quick Start: Run in Under 10 Minutes (Windows, macOS, Linux)

### Step 1: Install Ollama (skip if already installed)
Download and install Ollama from https://ollama.com, then pull the two small local models (~2.1 GB total):

```bash
ollama pull nomic-embed-text
ollama pull qwen2.5:3b
```

### Step 2: Create Virtual Environment and Install Dependencies

**Windows (PowerShell):**
```powershell
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
```

**macOS / Linux:**
```bash
python3 -m venv .venv
./.venv/bin/pip install -r requirements.txt
```

### Step 3: Run the Assistant (CLI or Web UI)

**Option A - Single-Command CLI Query:**
```bash
python cli.py --query "What are the Continuous Assessment and End Semester Assessment marks for HS202 Engineering Economics?"
```

**Option B - Interactive Terminal Loop:**
```bash
python cli.py
```

**Option C - Interactive Streamlit Web App (with Passage Inspector & Local Audit Log):**
```bash
streamlit run app.py
```
*(Note: The local embedding cache for the 157-page AICTE PDF is pre-saved in `data/index_cache/`, so queries answer immediately in ~1.7 seconds. Deleting `data/index_cache/` rebuilds embeddings locally in ~25 seconds.)*

---

## 3. Part B: Evaluation Over 25 Handcrafted Questions (Before vs. After)

To reproduce the complete 25-question benchmark (`10 Easy`, `10 Hard`, `5 Unanswerable`) and regenerate `evaluation/AICTE_RAG_Evaluation_25Q.xlsx` and `.csv`:

```bash
python -m evaluation.run_benchmark
```

### Experimental Isolation ("Change One Thing")
All model, chunking, prompt, context window (`num_ctx=8192`), and decoding (`temperature=0.0`, `top_k=4`) settings were held **100% constant**. We changed **one single component — the Retrieval Method**:
* **Before (`mode="dense"`)**: Pure dense vector cosine similarity over `nomic-embed-text`.
* **After (`mode="hybrid"`)**: Hybrid Lexical (`BM25Okapi`) + Dense Vector Reciprocal Rank Fusion (`RRF`) with exact alphanumeric course-code matching (`HS202`, `EEC402`, `AU202`, `127105018`) and page-level deduplication.

### Before vs. After Results Table (Hardware: AMD Ryzen 7 260, RTX 5060 Laptop GPU, 32 GB RAM)

| Metric | Before (Dense Vector Only) | After (Hybrid BM25 + Dense RRF) | Change | Notes |
| :--- | :---: | :---: | :---: | :--- |
| **Overall Accuracy (25 Questions)** | **84.0%** (21.0 / 25) | **90.0%** (22.5 / 25) | **+6.0 pp** | 1.0 full match, 0.5 partial match, 0.0 miss |
| **Easy Questions Accuracy (10 Qs)** | 95.0% (9.5 / 10) | 95.0% (9.5 / 10) | 0.0 pp | Direct single-fact lookups (`E01`-`E10`) |
| **Hard Questions Accuracy (10 Qs)** | 65.0% (6.5 / 10) | **80.0%** (8.0 / 10) | **+15.0 pp** | Course codes, NPTEL IDs, multi-page rules (`H01`-`H10`) |
| **Unanswerable Abstention Accuracy (5 Qs)** | **100.0%** (5.0 / 5) | **100.0%** (5.0 / 5) | 0.0 pp | Correctly refused 75% attendance, CGPA, stipend, VRAM, & LLM traps |
| **Out-of-Document Fabrication Rate** | **0.0%** (0 / 5) | **0.0%** (0 / 5) | 0.0 pp | Zero invented policies on unanswerable questions |
| **Strict Intrinsic Table-Misread Rate (All 25)** | 8.0% (2 / 25) | 16.0% (4 / 25) | +8.0 pp | Honest strict count: includes partial answers where 3B misread an adjacent flattened table cell instead of abstaining |
| **Average Response Time** | 2.03 s | **1.67 s** | **-0.36 s (-17.7%)** | End-to-end wall-clock latency per query |
| **Average Total Memory Used** | 2,733.1 MB | 2,733.1 MB | 0.0 MB | Python RSS (~125 MB) + Ollama loaded models (~2,608 MB) |

*Why Strict Intrinsic Misreads Rose When Accuracy Rose*: On `H04` (`EEC402 Project-II`: 7 credits in the Semester VIII table vs. 7.5 credits on the detailed syllabus page), Dense retrieval missed both pages (`[13, 19, 25, 15]`) and abstained (`score=0.0, hall=0`). Hybrid retrieval successfully surfaced **both** `PDF Page 27` and `PDF Page 125` (`score=0.5`), allowing `qwen2.5:3b` to report `7.5 credits` accurately while misreading the unlabeled `7` column in the flattened Semester VIII table (`hall=1`).

### Three Worst Failures and What We Would Fix Next

1. **Failure 1 - `H06` (Score: `0.0`, Semester VII Professional Elective III & IV subject pools)**:
   - *What happened*: Hybrid retrieved `PDF Page 121` at Rank #1, but `qwen2.5:3b` output `"Professional Elective III must be chosen from: [PDF Page 121 | Printed Page 120]"` and terminated the list right after emitting the bracketed citation header.
   - *Next fix*: Pass page metadata in clean XML tags (`<excerpt pdf_page="121">`) rather than inline `[PDF Page 121 | ...]` text banners, and add a lightweight output validator that retries once if a response terminates immediately after a colon.
2. **Failure 2 - `H04` & `H05` (Score: `0.5`, Real Cross-Page Credit Discrepancies in AICTE PDF: `EEC402` 7 vs. 7.5 credits; `BS201` 4 vs. 3 credits)**:
   - *What happened*: Hybrid retrieval fetched both conflicting pages (`Pages 19/27 & 125` for `EEC402`; `Pages 17/25 & 76` for `BS201`), but `pypdf` plain-text extraction strips table borders (`4 EEC402 Project - II - - - - 7`), causing the 3B SLM to homogenize both numbers to `7.5` (on `H04`) or `4` (on `H05`).
   - *Next fix*: Use `pdfplumber.extract_tables()` bounding boxes at index time to serialize PDF tables into explicit pipe-delimited Markdown with column headers (`| Course Code | Credits |`), removing column-alignment ambiguity for `<4B` models.
3. **Failure 3 - `E05` (Score: `0.5`, Marks-to-Grades Table Row Shift for `81-90`)**:
   - *What happened*: The assistant accurately defined `FR` (`Fail due to shortage of attendance requiring to repeat the course [PDF Page 21]`), but blended `91-100 AA/A+` and `81-90 AB/A` into `AA/A` due to flattened two-column PDF text layout.
   - *Next fix*: Structured Markdown table serialization via `pdfplumber` plus a zero-LLM deterministic key-value table lookup pass for exact numeric range queries.

---

## 4. Repository Deliverables Map

| Deliverable | File Path | Description |
| :--- | :--- | :--- |
| **On-Device RAG Codebase** | `src/ingest.py`, `src/retriever.py`, `src/assistant.py` | Page-preserving ingestion, Dense & Hybrid RRF retriever, Ollama `<4B` runner |
| **CLI & Streamlit UI** | `cli.py`, `app.py` | Terminal Q&A tool and local web UI with verbatim passage inspector & JSONL audit log |
| **Evaluation Sheet (Part B)** | `evaluation/AICTE_RAG_Evaluation_25Q.xlsx` (and `.csv`) | Multi-tab workbook with live Excel formulas: Before/After summary, all 25 Q&As, Top 3 Failures |
| **25 Universities Sheet (Part C)** | `universities/India_25_Private_Universities_AI_Campus.xlsx` (and `.csv`) | 25 net-new Indian private universities scored on 5 public features for Planto OS + Coding Pro |
| **University Scoring Writeup** | `universities/University_Scoring_Methodology.md` | Feature definitions, public sources, Top-5 deep dive, and 2-cluster GTM segmentation |
| **Bonus Sales/Academic Asset** | `universities/AICTE_to_CodingPro_Gap_Map.md` | Course-code-mapped matrix linking 2021 AICTE AI&DS syllabus gaps to Coding Pro & Planto OS modules |
| **One-Page Note** | `docs/One_Page_Note.md` | Tools & AI disclosure (Rule 5), 9.5-hour time breakdown, and concrete 5-day Week-1 build plan |
