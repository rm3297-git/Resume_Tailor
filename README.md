# Resume Tailor Agent

An AI-powered command-line tool that takes your base resume (a PDF) and a job description (raw text or a URL), then produces a tailored Microsoft Word resume optimized for that specific role. The agent uses an Applicant Tracking System (ATS) scoring loop to self-correct: if the tailored resume scores below 80%, it regenerates with explicit feedback about which keywords were missing and tries again, up to three times.

The output is a clean, Harvard-style `.docx` saved to `output/`, ready to submit.

---

## Table of contents

1. [What the agent does](#what-the-agent-does)
2. [Project layout](#project-layout)
3. [Setup](#setup)
4. [Usage](#usage)
5. [How the pipeline works](#how-the-pipeline-works)
6. [Configuration and models](#configuration-and-models)
7. [The ATS scoring engine](#the-ats-scoring-engine)
8. [Reference data files](#reference-data-files)
9. [Troubleshooting](#troubleshooting)
10. [License](#license)

---

## What the agent does

Given:

- A base resume saved as `resume.pdf` in the project root.
- A job description: either pasted text or a job-posting URL.

The agent will:

1. Parse the PDF into a structured JSON resume (sections, bullets, dates, links).
2. Fetch the job description (if a URL was given) using a stealth web fetcher with a Playwright fallback for ATS-protected sites such as Workday and iCIMS.
3. Run the JD through GPT to strip navigation, cookie banners, EEO statements, and other boilerplate while preserving exact technology names.
4. Extract the role's required skills and run a deep match analysis between the resume and the JD.
5. Generate a tailored resume using a five-stage blueprint (archetype detection, gap analysis, keyword injection, content personalization, audit).
6. Score the tailored output with a multi-signal ATS engine (keyword match, phrase match, BM25, semantic similarity, readability, keyword stuffing).
7. If the ATS score is below 80%, automatically regenerate with explicit feedback about missing keywords. Repeat up to three times.
8. Show a preview and ask for your approval. Optionally accept free-form feedback ("make the summary shorter", "emphasize Python more") and regenerate.
9. Build a Harvard-layout DOCX using `python-docx` and save it under `output/`.

The whole loop is interactive: you stay in the driver's seat while the agent handles parsing, scoring, and rewriting.

---

## Project layout

```
Resume-Tailor-Agent/
├── resume_tailor_agent.py        # Entry point. Orchestrates the full pipeline.
├── src/
│   ├── resume_tailor.py          # ResumeAITailor: PDF parsing, JD analysis, tailoring.
│   ├── ats_scorer.py             # ATS scoring engine (BM25 + semantic + keyword + readability).
│   └── docx_generator.py         # Harvard-layout DOCX builder.
├── data/                         # Reference data consumed by ats_scorer at runtime.
│   ├── keywords_general.json
│   ├── keywords_technology.json
│   ├── keywords_clinical.json
│   ├── keywords_healthcare.json
│   ├── keywords_finance.json
│   ├── keywords_consulting.json
│   ├── acronyms.json
│   ├── action_verbs.json
│   ├── skill_taxonomy.json
│   ├── onet_skills.json
│   ├── company_prestige.json
│   └── university_rankings.json
├── taxonomy/                     # O*NET taxonomy loader and skill validation tables.
├── requirements.txt
├── .env.example                  # Copy to .env and fill in OPENAI_API_KEY.
├── .gitignore
└── LICENSE
```

The entry script adds `src/` to `sys.path` at startup so the bundled modules import as flat names (`from resume_tailor import ResumeAITailor`, etc.). No package install step is required.

---

## Setup

### 1. Python environment

Python 3.10 or newer is recommended.

```bash
python3 -m venv .venv
source .venv/bin/activate          # On Windows: .venv\Scripts\activate
pip install --upgrade pip
pip install -r requirements.txt
```

### 2. Browser engine for Playwright

The fallback scraper uses Playwright to drive a headless Chromium browser. Install the browser binary once:

```bash
playwright install chromium
```

### 3. API key

Copy `.env.example` to `.env` and add your OpenAI API key:

```bash
cp .env.example .env
# then edit .env and replace the placeholder with your real key
```

The `.env` file is loaded at startup by `python-dotenv`. The agent reads `OPENAI_API_KEY` only.

### 4. Place your base resume

Save your existing resume as `resume.pdf` in the project root. The PDF should contain selectable text (not a scanned image). Hyperlinks for LinkedIn and GitHub embedded in the PDF will be detected and preserved.

---

## Usage

From the project root:

```bash
python resume_tailor_agent.py
```

The agent prints a banner, then prompts you for input. You can either:

- **Paste a job description as text.** Type or paste the JD line by line, then enter `END` on its own line to submit.
- **Paste a job posting URL.** If your first line starts with `http`, the agent treats it as a URL and fetches the JD automatically.

To exit, type `quit`, `exit`, `q`, or `bye` at the prompt.

The agent runs the pipeline, prints progress, shows the ATS report, displays a preview of the top sections, and asks for approval. Press Enter to accept, or type a free-form instruction to regenerate.

The final DOCX is written to `output/<CandidateName>_<CompanyShortcut>.docx`. If a file with that name already exists, the agent appends a numeric suffix.

---

## How the pipeline works

The full pipeline lives in `resume_tailor_agent.py:main()`. Here is what happens at each step.

### Step 1: Parse the base resume

`ResumeAITailor.extract_text(pdf_path)` extracts plain text from the PDF using PyMuPDF. `extract_hyperlinks(pdf_path)` collects embedded URI annotations. `parse_resume_to_json(text)` sends the text to the LLM with a structured prompt that returns sections (`personalInfo`, `summary`, `experience`, `education`, `projects`, `skillSets`, `certifications`).

### Step 2: Fetch and clean the job description

If you pasted a URL, `fetch_job_description_text(url)` runs:

1. `StealthyFetcher.fetch(url, headless=True, network_idle=True)` from the Scrapling library. This uses a stealth browser profile to bypass naive bot detection.
2. The fetched HTML is parsed with BeautifulSoup and converted to plain text.
3. If the result is shorter than 100 characters, control falls through to a Playwright-based fallback that loads the page, traverses every iframe, and extracts visible text from each frame body. This is necessary for sites such as Workday and iCIMS that hide the JD inside cross-origin iframes.

After the raw text is obtained (whether from URL or paste), it is sent to GPT-4o-mini with a system prompt that:

- Extracts only the job title, company, location, responsibilities, requirements, and qualifications.
- Preserves exact technology names (`C++`, `AWS`, `CI/CD`).
- Removes navigation menus, cookie banners, EEO/diversity statements, benefits boilerplate, and footer links.

### Step 3: Skill extraction and match analysis

`tailor.extract_skills_from_jd(jd_text)` returns a JSON object enumerating required skills, preferred skills, the role title, and the company name.

`tailor.analyze_resume_match(parsed_resume, jd_skills)` computes which JD skills are present in the resume, which are missing, and which are partial matches. `generate_skills_report(...)` prints a human-readable summary.

### Step 4: Strategy plan and tailored rewrite

Before the rewrite, GPT-4o is asked to produce a brief strategy plan covering:

- The JD archetype (e.g., Solutions Architect, Platform Engineer, AI Product Manager).
- The largest gaps and how the candidate's existing experience can bridge them.
- The top 15 keywords to inject.

This plan is fed into the rewriting prompt as overt instructions. The full DeepWiki five-stage blueprint then drives the rewrite:

1. **Archetype detection.** Frame the resume through the identified archetype.
2. **CV/JD matching and gap analysis.** Map JD requirements to specific resume lines, distinguish hard requirements from nice-to-haves, reprioritize proof points.
3. **Keyword extraction and injection.** Extract the top 15 to 20 keywords. Rephrase existing accomplishments using employer vocabulary, with a strict zero-hallucination rule against fabricating data, metrics, or skills.
4. **Content personalization.** Rewrite the summary, filter projects to the most relevant three or four, reorder experience bullets so the most relevant ones come first, build a six- to eight-item competency grid.
5. **Final audit.** Strip AI tells, generic-press-release tone, vague authority claims, and present-participle filler phrases.

### Step 5: ATS auto-evaluation loop

The tailored JSON is flattened into a plain text blob and scored by `calculate_ats_score(resume_text, jd_text)`. The score combines keyword match, phrase match, BM25 ranking, semantic similarity, readability, and a keyword-stuffing check.

If the total score is at least 80%, the loop exits and the agent shows the preview. Otherwise, the loop appends explicit feedback to the rewrite instructions:

- The exact list of missing keywords and phrases.
- The list of already-matched keywords that must not be removed.
- A directive to add brand-new bullets under the most recent role rather than modifying existing bullets.
- A directive to use exact JD names (e.g., `AWS`, not `Amazon Web Services`) and to never fabricate companies, dates, or degrees.

The loop runs up to three times. If the score is still below 80% after three attempts, the agent presents the best result for manual review.

### Step 6: Human approval gate

The summary and the most recent role are previewed. Pressing Enter accepts the current draft. Typing free-form feedback (for example, `Make the summary shorter` or `Emphasize Python more`) appends the instruction and triggers another rewrite. The auto-retry counter resets after a user-directed regeneration.

### Step 7: DOCX generation

`docx_generator.create_ats_resume(...)` builds the final document using `python-docx` with a Harvard academic layout: name and contact line at the top, summary, core competencies, experience with right-aligned dates, education, projects with technologies on the title line, and certifications.

The output filename is `output/<CandidateSlug>_<CompanyShortcut>.docx`. The shortcut is the first five letters of a single-word company or the initials of a multi-word company name.

---

## Configuration and models

| Component             | Model         | Purpose                                                  |
| --------------------- | ------------- | -------------------------------------------------------- |
| `ResumeAITailor`      | `gpt-4o-mini` | Resume parsing, JD skill extraction, match analysis, tailoring rewrite |
| JD purifier           | `gpt-4o-mini` | Strip boilerplate from raw JD text                       |
| Strategy planner      | `gpt-4o`      | Archetype detection, gap analysis, top-keyword extraction |
| ATS scorer (semantic) | local         | Sentence-transformer embeddings cached on disk           |

To change models, edit the relevant `ChatOpenAI(model=...)` or `ResumeAITailor(model=...)` calls in `resume_tailor_agent.py`.

The maximum number of automatic ATS-correction retries is controlled by `MAX_AUTO_RETRIES` inside `main()` (default `3`).

---

## The ATS scoring engine

`src/ats_scorer.py` is a self-contained scoring engine. Given a resume text blob and a JD text blob, `calculate_ats_score(resume, jd)` returns a dictionary with:

- `total_score` — overall percentage.
- `keyword_score`, `phrase_score`, `semantic_score`, `bm25_score`, `weighted_score` — individual sub-signals.
- `matched_keywords`, `missing_keywords` — single-token coverage.
- `matched_phrases`, `missing_phrases` — multi-token phrase coverage.
- `readability` — Flesch-style grade and percentage.
- `stuffing_analysis` — flag and score for keyword stuffing.
- `domain` — detected domain (technology, healthcare, finance, etc.) and confidence.

The scorer normalizes acronyms (so `AWS` matches `Amazon Web Services`), uses the O*NET taxonomy to filter out junk tokens, and applies domain-specific weights based on the JD's detected domain.

---

## Reference data files

Everything in `data/` is loaded by `ats_scorer.py` at import time. None of it contains code — these are JSON lookup tables.

- **Keyword corpora** (`keywords_*.json`). Curated keyword lists for each major domain. Used for keyword and phrase coverage scoring, weighted by the detected domain.
- **`acronyms.json`**. Bidirectional acronym mapping (`AWS` ↔ `Amazon Web Services`). Lets the scorer match either form.
- **`action_verbs.json`**. Strong-verb list used to score bullet quality.
- **`skill_taxonomy.json`**. Synonym and related-term graph for semantic matching beyond exact keywords.
- **`onet_skills.json`**. Official O*NET skill names. Acts as a whitelist that filters out non-skills from raw token extraction.
- **`company_prestige.json`** and **`university_rankings.json`**. Optional signal weights for prestige bonuses.

If you delete a file from `data/`, the corresponding feature in `ats_scorer.py` will degrade or fail.

---

## Troubleshooting

**`Error: OPENAI_API_KEY is not set in your .env file.`**
Make sure `.env` exists in the project root and contains `OPENAI_API_KEY=sk-...`. The agent calls `load_dotenv` against the project root, not your shell environment.

**`'resume.pdf' not found in this directory.`**
The PDF must be named exactly `resume.pdf` and placed in the project root.

**Scrapling fails or extracts fewer than 100 characters.**
This is expected for ATS-protected job boards. The agent automatically falls back to Playwright iframe traversal. If both fail, paste the JD as text instead.

**Playwright errors about missing browser.**
Run `playwright install chromium` once after installing requirements.

**ATS score stays low even after three retries.**
The candidate genuinely lacks keywords the JD requires. The agent will not fabricate experience. Either accept the best result, give it manual feedback, or pick a closer-matched role.

**Imports fail with `ModuleNotFoundError: ats_scorer`.**
The entry script inserts `src/` into `sys.path` at the top. If you moved files around, restore the layout described in [Project layout](#project-layout), or update the `sys.path.insert` line in `resume_tailor_agent.py`.

---

## License

MIT. See [LICENSE](LICENSE).
