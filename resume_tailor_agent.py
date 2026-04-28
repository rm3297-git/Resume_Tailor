"""
Resume Tailor Agent (Powered by ResumeAITailor)

An AI agent that takes a job listing URL and a user's base PDF resume,
extracts the explicit skills, and perfectly tailors the resume to match the JD 
using the highly advanced ResumeAITailor generation engine.

Usage:
    python resume_tailor_agent.py
"""

import os
import sys
import json
import re
from datetime import datetime
from dotenv import load_dotenv

# Import Scrapling for ultra-stealth AST bypass fetching
from scrapling import StealthyFetcher
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright

# Add local src/ to Python path so bundled modules resolve
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "src"))
try:
    from resume_tailor import ResumeAITailor
except ImportError as e:
    print(f"Error: Could not import ResumeAITailor from src/. Detail: {e}")
    exit(1)

# Load .env from project root
load_dotenv(os.path.join(os.path.dirname(__file__), ".env"))
api_key = os.getenv("OPENAI_API_KEY")

if not api_key:
    print("Error: OPENAI_API_KEY is not set in your .env file.")
    exit(1)


def _flatten_strings(value):
    """Yield nested string values from lists/dicts/objects."""
    if isinstance(value, str):
        yield value
    elif isinstance(value, dict):
        for nested in value.values():
            yield from _flatten_strings(nested)
    elif isinstance(value, (list, tuple, set)):
        for item in value:
            yield from _flatten_strings(item)


def _extract_social_links_from_strings(values):
    """Extract LinkedIn/GitHub URLs from arbitrary strings."""
    links = {}
    for raw in values:
        for match in re.findall(r'https?://[^\s)>\]]+', raw):
            lowered = match.lower().rstrip('.,;')
            clean = match.rstrip('.,;')
            if 'linkedin.com/in/' in lowered:
                links['linkedin'] = clean
            elif 'github.com/' in lowered:
                links['github'] = clean
        lowered = raw.lower()
        if 'linkedin.com/in/' in lowered:
            match = re.search(r'(?:https?://)?(?:www\.)?linkedin\.com/in/[A-Za-z0-9\-_/%]+/?', raw, re.IGNORECASE)
            if match:
                url = match.group(0)
                if not url.lower().startswith('http'):
                    url = f'https://{url}'
                links['linkedin'] = url
        if 'github.com/' in lowered:
            match = re.search(r'(?:https?://)?(?:www\.)?github\.com/[A-Za-z0-9\-_./%]+/?', raw, re.IGNORECASE)
            if match:
                url = match.group(0)
                if not url.lower().startswith('http'):
                    url = f'https://{url}'
                links['github'] = url
    return links


def extract_links_from_pdf(pdf_path: str) -> dict:
    """Extract LinkedIn/GitHub hyperlinks embedded in a PDF."""
    links = {}

    try:
        from pypdf import PdfReader

        reader = PdfReader(pdf_path)
        for page in reader.pages:
            for annot_ref in page.get("/Annots", []) or []:
                try:
                    annot = annot_ref.get_object()
                    action = annot.get("/A")
                    if not action:
                        continue
                    uri = action.get("/URI")
                    if not uri:
                        continue
                    links.update(_extract_social_links_from_strings([str(uri)]))
                except Exception:
                    continue
    except Exception:
        pass

    if links:
        return links

    # Fallback: scan raw PDF bytes for URI actions.
    try:
        raw_pdf = open(pdf_path, "rb").read().decode("latin-1", errors="ignore")
        uri_hits = re.findall(r'/URI\s*\((https?://[^)]+)\)', raw_pdf, re.IGNORECASE)
        links.update(_extract_social_links_from_strings(uri_hits))
    except Exception:
        pass

    return links


def merge_pdf_links(personal_info: dict, hyperlinks, pdf_path: str) -> dict:
    """Merge embedded PDF links into personal info, preferring PDF-extracted values."""
    merged = dict(personal_info or {})
    merged_links = {}
    merged_links.update(_extract_social_links_from_strings(_flatten_strings(hyperlinks)))
    merged_links.update(extract_links_from_pdf(pdf_path))
    if merged_links.get('linkedin'):
        merged['linkedin'] = merged_links['linkedin']
    if merged_links.get('github'):
        merged['github'] = merged_links['github']
    return merged


def resolve_dates(entry: dict) -> str:
    """Coalesce common experience/education date fields into one display string."""
    if not isinstance(entry, dict):
        return ""

    for key in ("dates", "dateRange", "date_range", "duration", "period", "timeline"):
        value = entry.get(key)
        if isinstance(value, str) and value.strip():
            return value.strip()

    start = (
        entry.get("startDate") or entry.get("start_date") or entry.get("start")
        or entry.get("from") or entry.get("begin")
    )
    end = (
        entry.get("endDate") or entry.get("end_date") or entry.get("end")
        or entry.get("to") or entry.get("finish")
    )
    if start or end:
        start_text = str(start).strip() if start else ""
        end_text = str(end).strip() if end else "Present"
        if start_text and end_text:
            return f"{start_text} - {end_text}"
        return start_text or end_text

    return ""


def lookup_source_dates(tailored_entry: dict, source_entries: list, index: int) -> str:
    """Recover dates from the parsed source resume when the tailored JSON drops them."""
    if not isinstance(source_entries, list):
        return ""

    title = (tailored_entry.get("position") or tailored_entry.get("title") or "").strip().lower()
    company = (tailored_entry.get("company") or "").strip().lower()

    for source in source_entries:
        source_title = (source.get("position") or source.get("title") or "").strip().lower()
        source_company = (source.get("company") or "").strip().lower()
        if title and company and title == source_title and company == source_company:
            return resolve_dates(source)

    if 0 <= index < len(source_entries):
        return resolve_dates(source_entries[index])

    return ""


def fetch_job_description_text(url: str) -> str:
    """Uses Scrapling's persistent Fetcher context to securely extract job text natively."""
    print(f"\nNavigating to {url} using Scrapling StealthyFetcher...")
    
    page_text = ""
    try:
        page = StealthyFetcher.fetch(
            url,
            headless=True,
            network_idle=True
        )
        
        if not page or page.status >= 400:
            print(f"Warning: Scrapling loaded page with status {page.status if page else 'None'}")
            
        # We process the exact DOM structure delivered by Scrapling
        raw_html = getattr(page, 'text', '') or getattr(page, 'content', '')
        soup = BeautifulSoup(str(raw_html), 'html.parser')
        page_text = soup.get_text(separator='\n', strip=True)
            
        if len(page_text) > 40000:
            page_text = page_text[:40000]
            
        if len(page_text) > 100:
            print(f"Extracted {len(page_text)} chars of raw job description text via Scrapling!")
            return page_text
            
        print("Warning: Scrapling struggled to penetrate the ATS architecture (extracted <100 chars).")
        print("Activating deep Playwright Iframe-Traversal fallback...")

    except Exception as e:
        print(f"Scrapling fetch error: {e}")
        print("Activating deep Playwright Iframe-Traversal fallback...")

    # --- FALLBACK: Playwright Deep Iframe Traversal ---
    # Workday and iCIMS completely hide the JD inside dynamic cross-domain iframes that one-shot Scrapling closes too fast structure
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
            )
            pw_page = context.new_page()
            pw_page.goto(url, wait_until="networkidle", timeout=30000)
            pw_page.wait_for_timeout(2500)
            
            texts = []
            for frame in pw_page.frames:
                try:
                    body = frame.locator("body")
                    if body.count() > 0:
                        text = body.inner_text().strip()
                        if text:
                            texts.append(text)
                except Exception:
                    pass
            
            fallback_text = "\n\n--- FRAME BOUNDARY ---\n\n".join(texts)
            if not fallback_text.strip():
                fallback_text = pw_page.content()
                soup = BeautifulSoup(fallback_text, 'html.parser')
                fallback_text = soup.get_text(separator='\n', strip=True)
                
            browser.close()
            
            if len(fallback_text) > 40000:
                fallback_text = fallback_text[:40000]
                
            print(f"Extracted {len(fallback_text)} chars of job description text via Playwright Fallback!")
            return fallback_text
            
    except Exception as e:
        print(f"Playwright fallback error: {e}")
        return page_text if page_text else ""


def print_banner():
    print(
        "\n"
        "==============================================================\n"
        "  Resume Tailor Agent (PDF Engine)\n"
        "==============================================================\n"
        "  1. Extract text and links from 'resume.pdf'.\n"
        "  2. Paste a job description or URL; GPT cleans it automatically.\n"
        "  3. Compare resume to JD and rewrite for ATS keywords.\n"
        "  4. Auto-evaluate ATS score and self-correct up to 3 times.\n"
        "  5. Generate a Harvard-style ATS-friendly DOCX.\n"
        "\n"
        "  Type 'quit' or 'exit' to stop.\n"
        "==============================================================\n"
    )


def main():
    print_banner()

    if not os.path.exists("resume.pdf"):
        print("Warning: 'resume.pdf' not found in this directory.")
        print("Please place your exact PDF resume named 'resume.pdf' here.")
        return

    # Initialize the heavily optimized tailoring engine using OpenAI gpt-4o-mini
    print("Initializing AI Tailoring Engine (OpenAI gpt-4o-mini)...")
    tailor = ResumeAITailor(api_key=api_key, model="gpt-4o-mini", provider="openai")

    while True:
        try:
            print("\nPaste the Job Description text OR a Job URL below (type END on a new line when done, or 'quit' to exit):")
            jd_lines = []
            jd_url = None
            
            while True:
                line = input().strip()
                if not line:
                    continue
                if line.upper() == "END":
                    break
                if line.lower() in ("quit", "exit", "q", "bye"):
                    print("\nGoodbye!")
                    return
                
                # If first input is a URL, fetch it directly
                if len(jd_lines) == 0 and line.startswith("http"):
                    jd_url = line
                    break
                    
                jd_lines.append(line)
                
            if jd_url:
                jd_raw_text = fetch_job_description_text(jd_url)
            else:
                jd_raw_text = "\n".join(jd_lines).strip()
                
        except (KeyboardInterrupt, EOFError):
            print("\n\nGoodbye!")
            break

        if not jd_raw_text:
            print("No text pasted. Please try again.")
            continue

        try:
            # Step 1: Extract Base Resume Text & Links
            print("\nStep 1: Parsing base resume.pdf...")
            base_resume_text = tailor.extract_text("resume.pdf")
            hyperlinks = tailor.extract_hyperlinks("resume.pdf")
            
            print("Converting your base resume into structured JSON matrix...")
            parsed_resume_json = tailor.parse_resume_to_json(base_resume_text)
            print("Resume parsed and understood!")

            # Step 2: GPT JD Purification
            print("\nStep 2: Passing JD to GPT for purification...")
            try:
                from langchain_openai import ChatOpenAI
                from langchain_core.messages import SystemMessage as SysMsg, HumanMessage as HumMsg
                
                if not api_key:
                    raise ValueError("OPENAI_API_KEY not found in environment")
                
                gpt_purifier = ChatOpenAI(model="gpt-4o-mini", api_key=api_key, temperature=0)
                
                clean_response = gpt_purifier.invoke([
                    SysMsg(content=(
                        "You are a Job Description purifier. You will receive a job posting that may contain "
                        "website navigation, cookie banners, footer links, Equal Employment Opportunity (EEO) "
                        "statements, and other irrelevant text.\n\n"
                        "YOUR TASK:\n"
                        "- Extract ONLY the pure job description: job title, company name, location, "
                        "responsibilities, requirements, qualifications, and preferred skills.\n"
                        "- PRESERVE the exact naming of all technologies, tools, frameworks, and programming languages "
                        "(e.g., keep 'C++' as 'C++', keep 'AWS' as 'AWS', keep 'CI/CD' as 'CI/CD').\n"
                        "- REMOVE all navigation menus, cookie consent text, EEO/diversity statements, "
                        "benefits boilerplate, and website footer links.\n"
                        "- Output clean, well-structured plain text. Do NOT add any commentary or notes."
                    )),
                    HumMsg(content=f"Here is the job description text:\n\n{jd_raw_text}")
                ])
                
                cleaned_jd = clean_response.content.strip()
                if len(cleaned_jd) > 100:
                    jd_raw_text = cleaned_jd
                    print(f"GPT purified the JD! ({len(jd_raw_text)} chars)")
                else:
                    print("GPT output too short, using original pasted text.")
                    
            except Exception as e:
                print(f"GPT JD cleaning failed (using original pasted text): {e}")
            
            # Print the cleaned JD
            print("\n=======================================================")
            print("CLEANED JOB DESCRIPTION (Used for ATS Scoring)")
            print("=======================================================\n")
            print(jd_raw_text.strip())
            print("\n=======================================================\n")
            
            print("Analyzing JD constraints and extracting required skills...")
            jd_requirements_json = tailor.extract_skills_from_jd(jd_raw_text)

            # Step 3: Match Analysis
            print("\nStep 3: Performing Deep Match Analysis...")
            match_analysis = tailor.analyze_resume_match(parsed_resume_json, jd_requirements_json)
            print(tailor.generate_skills_report(jd_requirements_json, match_analysis))

            # Step 4: Resume Tailoring & Rewrite (Agentic Self-Correction Loop)
            print("\nStep 4: Tailoring resume with ATS auto-evaluation engine...")
            
            # --- OVERT STAGE 1 & 2 BLUEPRINT EVALUATION ---
            print("\nExecuting DeepWiki Blueprint Stage 1 & 2 (Archetype & Gap Analysis)...")
            strategy_plan = ""
            try:
                from langchain_openai import ChatOpenAI
                from langchain_core.messages import SystemMessage as SysMsg, HumanMessage as HumMsg
                if api_key:
                    gpt_strat = ChatOpenAI(model="gpt-4o", api_key=api_key, temperature=0.3)
                    strategy_prompt = (
                        f"Analyze the following JD and Candidate Profile.\n"
                        f"1. ARCHETYPE: Classify the JD into a core archetype (e.g., Solutions Architect, Platform Engineer, AI Product Manager).\n"
                        f"2. GAP ANALYSIS: Identify the biggest gaps and state how the candidate's experience can bridge them.\n"
                        f"3. KEYWORDS: List the top 15 exact keywords to inject.\n\n"
                        f"Respond with a brief, readable plan.\n\nJD: {jd_raw_text[:2000]}\nCand: {str(parsed_resume_json)[:2000]}"
                    )
                    strategy_response = gpt_strat.invoke([HumMsg(content=strategy_prompt)])
                    strategy_plan = strategy_response.content.strip()
                    
                    ANSI_CYAN = "\033[96m"
                    ANSI_GREEN = "\033[92m"
                    ANSI_RESET = "\033[0m"
                    
                    print(f"\n{ANSI_CYAN}================ ARCHETYPE & STRATEGY ================={ANSI_RESET}")
                    print(f"{ANSI_GREEN}{strategy_plan}{ANSI_RESET}")
                    print(f"{ANSI_CYAN}======================================================={ANSI_RESET}\n")
            except Exception as e:
                print(f"Strategy generation failed to print overtly: {e}")
            
            # The DeepWiki 5-Stage Blueprint (Stages 1-4)
            advanced_instructions = (
                "DEEPWIKI 5-STAGE BLUEPRINT INSTRUCTIONS:\n"
                f"FOLLOW THIS OVERT STRATEGY PLAN EXTRACTED FROM STAGE 1 & 2:\n{strategy_plan}\n\n"
                "STAGE 1 (Archetype Detection): Frame the entire resume through the specific Archetype identified above.\n"
                "STAGE 2 (CV-JD Matching & Gap Analysis - A-F Evaluation Block):\n"
                " - Block A: Extract seniority, team size, remote status, and a 1-sentence TL;DR from the JD.\n"
                " - Block B: Map the JD requirements directly to specific lines in the source JSON matrix.\n"
                " - Block C: Identify hard requirements vs. nice-to-haves and mitigate gaps intelligently.\n"
                " - Block D: Re-prioritize proof points based on the Stage 1 Archetype.\n"
                "STAGE 3 (Keyword Extraction & Injection):\n"
                " - Extract the top 15-20 crucial keywords directly requested by the employer.\n"
                " - ZERO-HALLUCINATION RULE: Rephrase existing accomplishments using the exact employer vocabulary. NEVER fabricate data, metrics, or skills you do not possess.\n"
                "STAGE 4 (Content Personalization Pipeline):\n"
                " - Professional Summary: Completely rewrite the summary by injecting the top JD keywords and bridging to the specific role archetype.\n"
                " - Projects: Filter down to ONLY the top 3-4 most relevant projects.\n"
                " - Bullets: Reorder the work experience bullet points so the most relevant achievements sit at the top.\n"
                " - Competency Grid: Construct a localized array (in the skillSets node) of 6-8 keyword phrases for the skills section directly requested by the employer.\n"
                "\n"
                "GENERAL OPTIMIZATION INSTRUCTIONS:\n"
                "1. Emphasize agentic AI architectures and deeply integrate the core tech stack naturally.\n"
                "2. NEW RULE: ALL bullet points under Experience sections MUST be real-time production deployment centric (e.g., CI/CD, scalable architecture, live traffic, latency optimization).\n"
                "3. CRITICAL: You MUST include EACH AND EVERY section, education, certification, "
                "and experience block that exists in the original resume. DO NOT drop ANY experience sections from the source JSON. The output JSON must have every role the original had.\n"
                "4. ANTI-SIGNIFICANCE: Rewrite bullet points without inflating importance. Remove phrases like 'marks a pivotal moment', 'reflects broader trends', or 'testament to'. Just say what happened, plainly.\n"
                "5. ADD SOUL: Give the tone a pulse. Vary the sentence rhythm. Stop sounding like a generic corporate press release.\n"
                "6. THE -ING PHRASE KILLER: Cut EVERY sentence-ending present participle phrase (e.g., 'highlighting...', 'showcasing...'). State the idea directly or delete them entirely.\n"
                "7. VAGUE AUTHORITY BUSTER: Replace vague attributions with specific metrics, or delete the claim entirely.\n"
                "8. KEYWORD STUFFING PREVENTION: If you add a missing skill to the 'skillSets' or core competencies, you MUST also organically weave that exact skill into a new, impactful bullet point under the CURRENT or MOST RECENT job experience.\n"
                "9. FINAL AI AUDIT: Mentally ask yourself 'What makes this perfectly formatted but obviously AI-generated?' and strip away those remaining tells before you return the output."
            )
            
            # ATS Scorer (bundled in src/)
            from ats_scorer import calculate_ats_score
            
            # ANSI color codes
            GREEN = "\033[92m"
            RED = "\033[91m"
            YELLOW = "\033[93m"
            CYAN = "\033[96m"
            BOLD = "\033[1m"
            RESET = "\033[0m"
            
            MAX_AUTO_RETRIES = 3
            auto_attempt = 0
            
            while True:
                auto_attempt += 1
                print(f"\n{'='*50}")
                print(f"GENERATION ATTEMPT #{auto_attempt}")
                print(f"{'='*50}")
                
                tailored_resume_json = tailor.tailor_parsed_resume(
                    parsed_resume_json, 
                    jd_requirements_json, 
                    match_analysis, 
                    extra_instructions=advanced_instructions
                )
                
                # --- Build resume text blob for ATS scoring ---
                resume_text_blob = ""
                resume_text_blob += tailored_resume_json.get("summary", "") + "\n"
                for exp in tailored_resume_json.get("experience", []):
                    resume_text_blob += f"{exp.get('position', '')} at {exp.get('company', '')}\n"
                    for bullet in exp.get("responsibilities", []):
                        resume_text_blob += f"- {bullet}\n"
                for proj in tailored_resume_json.get("projects", []):
                    resume_text_blob += f"Project: {proj.get('name', '')} - {proj.get('description', '')}\n"
                    for tech in proj.get("technologies", []):
                        resume_text_blob += f"{tech} "
                    resume_text_blob += "\n"
                for sk in tailored_resume_json.get("skillSets", []):
                    resume_text_blob += f"Skills: {sk.get('skills', '')}\n"
                
                print(f"\nRunning ATS Score Engine (BM25 + Semantic + Keyword)...")
                
                try:
                    ats_result = calculate_ats_score(resume_text_blob, jd_raw_text)
                    
                    ats_score = ats_result.get("total_score", 0)
                    keyword_score = ats_result.get("keyword_score", 0)
                    phrase_score = ats_result.get("phrase_score", 0)
                    semantic_score = ats_result.get("semantic_score", 0)
                    bm25_score = ats_result.get("bm25_score", 0)
                    weighted_score = ats_result.get("weighted_score", 0)
                    matched_kw = ats_result.get("matched_keywords", [])
                    missing_kw = ats_result.get("missing_keywords", [])
                    matched_phrases = ats_result.get("matched_phrases", [])
                    missing_phrases = ats_result.get("missing_phrases", [])
                    readability = ats_result.get("readability", {})
                    stuffing = ats_result.get("stuffing_analysis", {})
                    domain_info = ats_result.get("domain", {})
                    
                except Exception as e:
                    print(f"{YELLOW} ATS Scorer error: {e}{RESET}")
                    ats_score = 0
                    keyword_score = 0
                    phrase_score = 0
                    semantic_score = 0
                    bm25_score = 0
                    weighted_score = 0
                    matched_kw = []
                    missing_kw = []
                    matched_phrases = []
                    missing_phrases = []
                    readability = {}
                    stuffing = {}
                    domain_info = {}
                
                # Combine missing keywords and phrases for feedback
                all_missing = list(missing_kw) + list(missing_phrases)
                
                # Print ATS Score Report
                print(f"\n{BOLD}{'='*60}")
                print(f"ATS SCORE REPORT (Attempt #{auto_attempt})")
                print(f"{'='*60}{RESET}")
                print(f"{CYAN} Overall ATS Score:{RESET}     {BOLD}{ats_score}%{RESET}")
                print(f"{CYAN} Keyword Match:{RESET}         {keyword_score}%")
                print(f"{CYAN} Phrase Match:{RESET}          {phrase_score}%")
                print(f"{CYAN} Semantic Similarity:{RESET}   {semantic_score}%")
                print(f"{CYAN} BM25 Score:{RESET}            {bm25_score}%")
                print(f"{CYAN}  Weighted Industry:{RESET}     {weighted_score}%")
                if domain_info:
                    print(f"{CYAN}  Domain Detected:{RESET}      {domain_info.get('detected', 'N/A')} ({domain_info.get('confidence', 'N/A')})")
                if readability:
                    print(f"{CYAN} Readability:{RESET}           {readability.get('score', 'N/A')}% ({readability.get('grade', 'N/A')})")
                if stuffing and stuffing.get('is_stuffed'):
                    print(f"{RED} Keyword Stuffing:{RESET}      DETECTED (score: {stuffing.get('score', 0)})")
                print(f"{BOLD}{'='*60}{RESET}")
                
                if matched_kw:
                    print(f"\n{GREEN} Matched Keywords ({len(matched_kw)}):{RESET}")
                    print(f"{', '.join(matched_kw[:20])}")
                    if len(matched_kw) > 20:
                        print(f"... and {len(matched_kw) - 20} more")
                
                if matched_phrases:
                    print(f"\n{GREEN} Matched Phrases ({len(matched_phrases)}):{RESET}")
                    for phrase in matched_phrases[:10]:
                        print(f"{GREEN}• {phrase}{RESET}")
                
                if all_missing:
                    print(f"\n{RED}  Missing Keywords/Phrases ({len(all_missing)}):{RESET}")
                    for item in all_missing[:15]:
                        print(f"{RED}- {item}{RESET}")
                    if len(all_missing) > 15:
                        print(f"{RED}... and {len(all_missing) - 15} more{RESET}")
                
                print(f"\n{BOLD}{'='*60}{RESET}")
                if ats_score >= 80:
                    print(f"{GREEN} STRONG MATCH — Interview likely!{RESET}")
                elif ats_score >= 60:
                    print(f"{YELLOW}  MODERATE MATCH — Could use improvement.{RESET}")
                elif ats_score >= 40:
                    print(f"{YELLOW}  WEAK MATCH — Missing important keywords.{RESET}")
                else:
                    print(f"{RED}  POOR MATCH — Major rework needed.{RESET}")
                print(f"{BOLD}{'='*60}{RESET}")
                
                # --- Auto-Correction Decision ---
                if ats_score < 80 and auto_attempt < MAX_AUTO_RETRIES and all_missing:
                    missing_list = ', '.join(all_missing[:20])
                    matched_list = ', '.join(matched_kw[:10] + matched_phrases[:5])
                    auto_feedback = (
                        f"\n\nATS AUTO-EVALUATOR FEEDBACK (Attempt #{auto_attempt}):\n"
                        f"Your resume scored {ats_score}% ATS Match.\n"
                        f"This is BELOW the 80% threshold needed for ATS acceptance.\n"
                        f"MISSING CRITICAL KEYWORDS/PHRASES: {missing_list}\n"
                        f"ALREADY MATCHED (DO NOT REMOVE THESE): {matched_list}\n"
                        f"INSTRUCTIONS:\n"
                        f"- You MUST inject the MISSING keywords by ADDING BRAND NEW bullet points.\n"
                        f"- NO SKILL STUFFING: If you add a missing keyword to the skillSets list, you MUST simultaneously add it to a new bullet point under the MOST RECENT/CURRENT job, describing how it was used in production.\n"
                        f"- CRITICAL: DO NOT modify, rewrite, or delete ANY existing bullet points. Leave them completely untouched.\n"
                        f"- CRITICAL: DO NOT drop or change any of the ALREADY MATCHED keywords/phrases.\n"
                        f"- Use the EXACT names from the JD (e.g., 'AWS' not 'Amazon Web Services').\n"
                        f"- Mention core technologies by ADDING them to existing projects or as NEW bullet points under experience.\n"
                        f"- Do NOT fabricate new companies or degrees. Weave these terms into new bullets under existing jobs.\n"
                        f"- Do NOT change the candidate's name, dates, or company names."
                    )
                    advanced_instructions += auto_feedback
                    print(f"\n{YELLOW} Score below 80%. Auto-regenerating with missing keywords...{RESET}")
                    print(f"{YELLOW}   Missing: {missing_list}{RESET}")
                    continue
                
                # --- Human Approval Gate ---
                if auto_attempt >= MAX_AUTO_RETRIES and ats_score < 80:
                    print(f"\n{YELLOW}  Max auto-retries ({MAX_AUTO_RETRIES}) reached. Presenting best result for manual review.{RESET}")
                
                # Show preview
                print("\n=======================================================")
                print("RESUME PREVIEW (Top Sections)")
                print("=======================================================\n")
                
                summary_text = tailored_resume_json.get('summary', 'N/A')
                print(f"SUMMARY:\n{summary_text}\n")
                
                exp = tailored_resume_json.get("experience", [])
                if exp:
                    first_exp = exp[0]
                    print(f"MOST RECENT ROLE: {first_exp.get('position')} at {first_exp.get('company')}")
                    for b in first_exp.get('responsibilities', []):
                        print(f"- {b}")
                
                print("\n=======================================================")
                print("APPROVAL REQUIRED")
                print("-> Press [ENTER] if this looks good to generate the DOCX.")
                print("-> OR type instructions to fix it (e.g., 'Make the summary shorter').")
                
                feedback = input("\n Feedback: ").strip()
                
                if not feedback:
                    print("Approved! Proceeding to DOCX generation...")
                    break
                else:
                    advanced_instructions += f"\n\nUSER FEEDBACK FOR REWRITE: {feedback}"
                    print(f"\nSending feedback to AI: '{feedback}'")
                    print("Regenerating resume with your feedback...")
                    auto_attempt = 0  # Reset auto-retry counter for the new user-directed attempt

            # Step 5: DOCX Generation (Classic Harvard Layout)
            print("\nStep 5: Generating final DOCX resume (Harvard Academic layout)...")
            os.makedirs("output", exist_ok=True)
            
            # Import classic DOCX generator
            from docx_generator import create_ats_resume
            
            # Extract candidate info
            personal_info = merge_pdf_links(
                parsed_resume_json.get("personalInfo", {}),
                hyperlinks,
                "resume.pdf",
            )
            candidate_name = personal_info.get("name", "Candidate")
            
            # Build contact_info dict
            contact_info = {
                "city": personal_info.get("city", ""),
                "state": personal_info.get("state", ""),
                "phone": personal_info.get("phone", ""),
                "email": personal_info.get("email", ""),
                "linkedin": "https://www.linkedin.com/in/revanth-meenugu-a05821205/",
                "github": "https://github.com/rm3297-git/",
            }
            
            # Extract summary
            summary = tailored_resume_json.get("summary", "")
            
            # Build experience list
            experience_list = []
            source_experience = parsed_resume_json.get("experience", [])
            for idx, exp in enumerate(tailored_resume_json.get("experience", [])):
                exp_dates = resolve_dates(exp) or lookup_source_dates(exp, source_experience, idx)
                experience_list.append({
                    "title": exp.get("position", ""),
                    "company": exp.get("company", ""),
                    "location": exp.get("location", ""),
                    "dates": exp_dates,
                    "bullets": exp.get("responsibilities", []),
                })
            
            # Build education list
            education_list = []
            for edu in tailored_resume_json.get("education", []):
                education_list.append({
                    "degree": edu.get("degree", ""),
                    "school": edu.get("institution", ""),
                    "location": edu.get("location", ""),
                    "dates": resolve_dates(edu),
                    "gpa": edu.get("gpa", ""),
                })
            
            # Build skills_dict (category mapping for Harvard layout)
            skill_sets = tailored_resume_json.get("skillSets", [])
            skills_dict = {}
            for group in skill_sets:
                category = group.get("category", "Technical Skills")
                skills_list = group.get("skills", [])
                if skills_list:
                    skills_dict[category] = skills_list
            
            # Build projects list with technologies on the title line
            projects_list = []
            for proj in tailored_resume_json.get("projects", []):
                proj_bullets = []
                if proj.get("description"):
                    proj_bullets.append(proj["description"])
                techs = proj.get("technologies", [])
                projects_list.append({
                    "title": proj.get("name", ""),
                    "technologies": techs if isinstance(techs, list) else [],
                    "dates": resolve_dates(proj),
                    "bullets": proj_bullets,
                })
            
            # Build certifications list
            certifications = tailored_resume_json.get("certifications", [])
            if isinstance(certifications, list) and certifications:
                cert_list = []
                for c in certifications:
                    if isinstance(c, str):
                        cert_list.append(c)
                    elif isinstance(c, dict):
                        # Extract the string representation if it's a dict
                        cert_str = c.get("name", "")
                        if c.get("issuer"):
                            cert_str += f" - {c.get('issuer')}"
                        cert_list.append(cert_str)
                certifications = cert_list
            
            # Build filename
            import re
            candidate_slug = re.sub(r'[^a-zA-Z0-9]', '', candidate_name)
            
            company = (jd_requirements_json.get("company", "") or "").strip()
            if not company or company.lower() in ["unknown", "n/a", "none"]:
                company = "Company"
            
            clean_company = re.sub(r'[^a-zA-Z\s]', '', company).strip()
            words = clean_company.split()
            if len(words) == 1:
                shortcut_slug = words[0][:5].capitalize()
            elif len(words) > 1:
                shortcut_slug = ''.join(word[0].upper() for word in words if word)
            else:
                shortcut_slug = "Co"
            
            job_title = (jd_requirements_json.get("job_title", "") or "").strip()
            if not job_title or job_title.lower() in ["unknown", "n/a", "none"]:
                job_title = "Role"
                
            print(f"File Name Info -> Candidate: '{candidate_name}', Company: '{company}', Role: '{job_title}'")
            
            base_out = f"output/{candidate_slug}_{shortcut_slug}"
            out_docx = f"{base_out}.docx"
            
            counter = 1
            while os.path.exists(out_docx):
                out_docx = f"{base_out}_{counter}.docx"
                counter += 1
            
            # Generate DOCX with ATS classic layout
            
            # Build Core Competencies from the LLM's intelligent AI synthesis
            core_comps = []
            ai_core_comps = tailored_resume_json.get("core_competencies", [])
            
            if isinstance(ai_core_comps, list):
                for sk in ai_core_comps:
                    clean_sk = str(sk).strip()
                    if clean_sk and len(clean_sk) < 40 and clean_sk not in core_comps:
                        core_comps.append(clean_sk)
            elif isinstance(ai_core_comps, str):
                for sk in ai_core_comps.split(","):
                    clean_sk = sk.strip()
                    # Ensure it's not a generic massive sentence length phrase
                    if clean_sk and len(clean_sk) < 40 and clean_sk not in core_comps:
                        core_comps.append(clean_sk)
            
            # Fallback if the AI fails to generate it correctly, map from skills_dict
            if not core_comps and skills_dict:
                for category, sk_list in skills_dict.items():
                    for sk in sk_list:
                        clean_sk = str(sk).strip()
                        if clean_sk and clean_sk not in core_comps:
                            core_comps.append(clean_sk)
                        if len(core_comps) >= 12:
                            break
                    if len(core_comps) >= 12:
                        break
                        
            core_comps = core_comps[:12]

            create_ats_resume(
                output_path=out_docx,
                name=candidate_name,
                contact_info=contact_info,
                summary=summary,
                core_competencies=core_comps,
                experience=experience_list,
                education=education_list,
                certifications=certifications if certifications else None,
                projects=projects_list if projects_list else None,
                skills=skills_dict if skills_dict else None,
            )
            
            print(f"\nBOOM! Finished smoothly.")
            print(f"Final Humanized ATS Compatibility Score: {ats_score}%")
            print(f"Your DOCX resume (classic PDF layout) is saved at: {out_docx}")

        except Exception as e:
            import traceback
            print(f"Error during tailoring process: {e}")
            print(traceback.format_exc())

if __name__ == "__main__":
    main()
