# resume_tailor.py

from openai import OpenAI
import fitz  # PyMuPDF
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib import colors
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import json


class ResumeAITailor:

    # -------------------------------------------------------------------------
    # Initialization
    # -------------------------------------------------------------------------

    def __init__(self, api_key, model="gpt-4o-mini", provider="openai"):
        self.model = model
        self.provider = provider.lower()

        if self.provider == "openai":
            self.client = OpenAI(api_key=api_key)
        elif self.provider == "groq":
            self.client = OpenAI(api_key=api_key, base_url="https://api.groq.com/openai/v1")
        elif self.provider == "gemini":
            import google.generativeai as genai
            genai.configure(api_key=api_key)
            self.genai = genai
        else:
            raise ValueError(f"Unsupported provider: {provider}")

    # -------------------------------------------------------------------------
    # Internal Helpers
    # -------------------------------------------------------------------------

    def _sanitize_text(self, text):
        """Strip problematic Unicode characters before sending to the API."""
        if not text:
            return text
        replacements = {
            '\u2028': ' ', '\u2029': ' ', '\u00a0': ' ',
            '\u200b': '',  '\u200c': '',  '\u200d': '',  '\ufeff': '',
            '\u2013': '-', '\u2014': '-',
            '\u2018': "'", '\u2019': "'", '\u201c': '"', '\u201d': '"',
            '\u2022': '*', '\u2026': '...',
        }
        for old, new in replacements.items():
            text = text.replace(old, new)
        return text.encode('ascii', 'ignore').decode('ascii')

    def _chat(self, prompt):
        """Send a prompt to the configured AI provider and return the response text."""
        prompt = self._sanitize_text(prompt)
        if self.provider == "gemini":
            model = self.genai.GenerativeModel(self.model)
            return model.generate_content(prompt).text
        response = self.client.chat.completions.create(
            model=self.model,
            messages=[{"role": "user", "content": prompt}],
            temperature=0.7,
        )
        return response.choices[0].message.content

    def _parse_json_response(self, content):
        """Extract and parse JSON from a raw AI response string."""
        if "```json" in content:
            json_str = content.split("```json")[1].split("```")[0].strip()
        elif "```" in content:
            json_str = content.split("```")[1].split("```")[0].strip()
        else:
            json_str = content
        return json.loads(json_str)

    def _get_value(self, data, possible_keys, default=''):
        """Case-insensitive key lookup that returns the first matching value."""
        if not isinstance(data, dict):
            return default
        for key in possible_keys:
            if key in data:
                return data[key]
            for k in data:
                if k.lower() == key.lower():
                    return data[k]
        return default

    def _get_dict(self, data, possible_keys):
        """Case-insensitive key lookup that returns the first matching dict value."""
        if not isinstance(data, dict):
            return {}
        for key in possible_keys:
            if key in data and isinstance(data[key], dict):
                return data[key]
            for k in data:
                if k.lower() == key.lower() and isinstance(data[k], dict):
                    return data[k]
        return {}

    def _get_list(self, data, possible_keys):
        """Case-insensitive key lookup that returns the first matching list value."""
        if not isinstance(data, dict):
            return []
        for key in possible_keys:
            if key in data and isinstance(data[key], list):
                return data[key]
            for k in data:
                if k.lower() == key.lower() and isinstance(data[k], list):
                    return data[k]
        return []

    # -------------------------------------------------------------------------
    # File Parsing — Text
    # -------------------------------------------------------------------------

    def extract_text_from_pdf(self, pdf_path):
        """Extract plain text from a PDF resume."""
        doc = fitz.open(pdf_path)
        text = "".join(page.get_text() for page in doc)
        doc.close()
        return text

    def extract_text_from_docx(self, docx_path):
        """Extract plain text from a Word resume, including tables."""
        doc = Document(docx_path)
        lines = [para.text for para in doc.paragraphs]
        for table in doc.tables:
            for row in table.rows:
                lines.append(" ".join(cell.text for cell in row.cells))
        return "\n".join(lines)

    def extract_text(self, file_path):
        """Dispatch to the correct text extractor based on file extension."""
        if file_path.lower().endswith('.pdf'):
            return self.extract_text_from_pdf(file_path)
        if file_path.lower().endswith(('.docx', '.doc')):
            return self.extract_text_from_docx(file_path)
        raise ValueError(f"Unsupported file format: {file_path}")

    # -------------------------------------------------------------------------
    # File Parsing — Hyperlinks
    # -------------------------------------------------------------------------

    def extract_hyperlinks_from_pdf(self, pdf_path):
        """Return a {display_text: url} mapping for all links in a PDF."""
        hyperlinks = {}
        doc = fitz.open(pdf_path)
        for page in doc:
            for link in page.get_links():
                if 'uri' in link:
                    url = link['uri']
                    text = ' '.join(page.get_text("text", clip=fitz.Rect(link['from'])).split())
                    if text and url:
                        hyperlinks[text] = url
                        hyperlinks.setdefault(url, url)
        doc.close()
        return hyperlinks

    def extract_hyperlinks_from_docx(self, docx_path):
        """Return a {display_text: url} mapping for all links in a Word document."""
        import zipfile
        from xml.etree import ElementTree as ET

        hyperlinks = {}
        with zipfile.ZipFile(docx_path, 'r') as z:
            rels = {}
            try:
                rels_tree = ET.fromstring(z.read('word/_rels/document.xml.rels'))
                for rel in rels_tree:
                    rel_id = rel.get('{http://schemas.openxmlformats.org/package/2006/relationships}Id') or rel.get('Id')
                    target = rel.get('{http://schemas.openxmlformats.org/package/2006/relationships}Target') or rel.get('Target')
                    if rel_id and target:
                        rels[rel_id] = target
            except Exception:
                pass

            try:
                tree = ET.fromstring(z.read('word/document.xml'))
                W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
                R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
                for hyperlink in tree.iter(f'{{{W}}}hyperlink'):
                    rel_id = hyperlink.get(f'{{{R}}}id')
                    if rel_id and rel_id in rels:
                        url = rels[rel_id]
                        text = ''.join(t.text for t in hyperlink.iter(f'{{{W}}}t') if t.text).strip()
                        if text and url:
                            hyperlinks[text] = url
                            hyperlinks.setdefault(url, url)
            except Exception:
                pass

        return hyperlinks

    def extract_hyperlinks(self, file_path):
        """Dispatch to the correct hyperlink extractor based on file extension."""
        if file_path.lower().endswith('.pdf'):
            return self.extract_hyperlinks_from_pdf(file_path)
        if file_path.lower().endswith(('.docx', '.doc')):
            return self.extract_hyperlinks_from_docx(file_path)
        return {}

    # -------------------------------------------------------------------------
    # AI Processing
    # -------------------------------------------------------------------------

    def parse_resume_to_json(self, resume_text):
        """Parse raw resume text into a structured JSON object."""
        prompt = f"""Parse this resume into a structured JSON format. Extract ALL information accurately.

Resume Text:
{resume_text}

Return this EXACT JSON structure:

{{
    "personalInfo": {{
        "name": "",
        "headline": "",
        "email": "",
        "phone": "",
        "linkedin": "",
        "github": "",
        "website": "",
        "location": ""
    }},
    "summary": "",
    "experience": [
        {{
            "company": "",
            "position": "",
            "location": "",
            "startDate": "",
            "endDate": "",
            "responsibilities": ["bullet1", "bullet2", "bullet3"]
        }}
    ],
    "education": [
        {{
            "institution": "",
            "degree": "",
            "startDate": "",
            "endDate": "",
            "location": "",
            "gpa": "",
            "honors": "",
            "relevantCourses": []
        }}
    ],
    "skillSets": [
        {{
            "name": "Category Name",
            "skills": "skill1, skill2, skill3"
        }}
    ],
    "certifications": [
        {{
            "name": "",
            "issuingOrganization": "",
            "issueDate": ""
        }}
    ],
    "projects": [
        {{
            "name": "",
            "description": "",
            "technologies": [],
            "role": "",
            "startDate": "",
            "endDate": ""
        }}
    ]
}}

IMPORTANT:
- Extract ALL work experience bullet points as a LIST in responsibilities
- Keep all dates in original format (use "Present" for current positions)
- Group skills by categories found in the resume using skillSets array
- Keep the same category names used in the original resume
- Include any additional sections present in the resume
- Extract GPA/CGPA if present (format as "3.8/4.0" or "8.5/10")
- Extract education start and end dates separately
- Return ONLY valid JSON, no markdown or explanation
"""
        return self._parse_json_response(self._chat(prompt))

    def extract_skills_from_jd(self, job_description):
        """Extract skills and requirements from a job description."""
        prompt = f"""You are a technical recruiter analyzing a job description. Your task is to extract EVERY specific technology, tool, framework, library, programming language, platform, and certification mentioned or strongly implied by the JD.

Job Description:
{job_description}

## EXTRACTION RULES:

### company — The name of the hiring company:
- Extract the exact company name from the JD.
- If it's a staffing agency posting for a client, extract the client name if visible, otherwise the agency name.

### job_title — The exact job title for the role

### required_skills — Technologies/tools EXPLICITLY listed as required or must-have:
- Extract EXACT technology names: "Python", "PyTorch", "AWS", "Docker", "Kubernetes", "TensorFlow", "React", "PostgreSQL"
- If the JD says "experience with cloud platforms" and mentions AWS elsewhere, include "AWS"
- If the JD says "ML frameworks", extract specific ones mentioned (PyTorch, TensorFlow, JAX, etc.)
- Include version-specific mentions: "Python 3.x", "Java 11+", "C++17"
- GOOD examples: ["Python", "PyTorch", "CUDA", "Docker", "Kubernetes", "AWS SageMaker", "Spark", "SQL"]
- BAD examples: ["machine learning", "software engineering", "problem solving", "distributed systems"]

### preferred_skills — Technologies/tools listed as nice-to-have, preferred, or bonus:
- Same rules as required_skills but for the "preferred" or "nice to have" section
- Also include tools that are mentioned in context but not explicitly required

### soft_skills — Non-technical competencies:
- Communication, leadership, teamwork, mentoring, cross-functional collaboration, etc.
- This is the ONLY place for non-technology skills

### experience_years — Required years of experience as a string (e.g., "3-5 years", "5+ years")

### key_responsibilities — Main job duties (keep each to one sentence)

### keywords — ALL technical terms, methodologies, and domain concepts from the JD that should appear on a resume:
- Include BOTH specific tools AND domain concepts here
- Examples: ["LLM", "RAG", "fine-tuning", "distributed training", "CI/CD", "microservices", "REST API", "GraphQL", "ETL"]
- This list should be comprehensive — capture everything technical mentioned in the JD

### certifications — Any certifications mentioned (AWS Solutions Architect, etc.)

## CRITICAL:
1. required_skills and preferred_skills must contain ONLY installable tools, libraries, frameworks, platforms, or programming languages — NOT concepts or methodologies
2. Domain concepts like "machine learning", "NLP", "computer vision" go in keywords, NOT in required_skills
3. Read the ENTIRE JD carefully. Do not miss skills buried in bullet points or paragraphs
4. If unsure whether something is required vs preferred, put it in required_skills
5. Return ONLY valid JSON, no markdown or explanation

Return JSON with these keys:
- company (string — the company name hiring for this role, e.g. "Google", "BlackRock", "Netflix")
- job_title (string — the exact job title, e.g. "AI/ML Engineer", "Senior Data Scientist")
- required_skills (list of strings)
- preferred_skills (list of strings)  
- soft_skills (list of strings)
- experience_years (string)
- key_responsibilities (list of strings)
- keywords (list of strings)
- certifications (list of strings)
"""
        return self._parse_json_response(self._chat(prompt))

    def analyze_resume_match(self, parsed_resume, jd_requirements):
        """Score how well the resume matches the JD and identify gaps."""
        prompt = f"""Analyze this parsed resume against the job requirements.

Parsed Resume:
{json.dumps(parsed_resume, indent=2)}

Job Requirements:
{json.dumps(jd_requirements, indent=2)}

Return JSON with:
- matching_skills (list)
- missing_skills (list)
- emphasize_skills (list)
- suggestions (list)
- match_score (number 0-100)
"""
        return self._parse_json_response(self._chat(prompt))

    def tailor_parsed_resume(self, parsed_resume, jd_requirements, match_analysis, extra_instructions=None):
        """Rewrite the resume JSON to better match the JD while keeping it human-sounding."""
        required_skills = jd_requirements.get('required_skills', [])
        preferred_skills = jd_requirements.get('preferred_skills', [])
        keywords = jd_requirements.get('keywords', [])
        responsibilities = jd_requirements.get('key_responsibilities', [])
        missing_skills = match_analysis.get('missing_skills', [])

        prompt = f"""You are an experienced hiring manager who writes authentic, human resumes that pass ATS systems and feel genuine.

Your task is to tailor this resume for the job while keeping it NATURAL and HUMAN-WRITTEN.

## JOB REQUIREMENTS:
Required Skills: {json.dumps(required_skills, indent=2)}
Preferred Skills: {json.dumps(preferred_skills, indent=2)}
Key Responsibilities: {json.dumps(responsibilities, indent=2)}
Keywords: {json.dumps(keywords, indent=2)}

## ORIGINAL RESUME:
{json.dumps(parsed_resume, indent=2)}

## INSTRUCTIONS:

### 1. PROFESSIONAL SUMMARY (3-4 sentences)
Write a compelling summary that sounds like a real person wrote it. Natural, direct, and confident.

GOOD EXAMPLE: "Backend engineer with 6 years building high-throughput data systems. Most recently at FinCo I cut payment processing latency by 40% by migrating a monolith to microservices. Strong with Python, Kafka, and distributed systems that hold up under load."

BAD (AI-sounding): "Results-driven software engineer with expertise in leveraging cutting-edge technologies to deliver impactful solutions that drive business value."

RULES:
- DURATION & TITLE: You MUST use the candidate's ACTUAL total years of experience and ACTUAL current/most recent job title as derived from their ORIGINAL RESUME below. Do NOT hallucinate years of experience or blindly copy the target job title.
- Open with who they are and what they are known for. Use a simple sentence, not a clause separated by a dash.
- Second sentence: one specific achievement with a real number. Keep it plain and factual.
- Third sentence: core technical strengths most relevant to the JD.
- Use contractions naturally (I've, I'm, that's) where they fit.
- Write short, varied sentences. Do NOT connect clauses with em-dashes or en-dashes.
- NO buzzwords: leverage, utilize, synergy, spearhead, drive, passionate, innovative, dynamic, results-driven
- Do NOT start with "I" as the first word.
- NEVER use em-dashes (—) or en-dashes (–) anywhere in the summary.

### 2. WORK EXPERIENCE BULLETS - GROUND-UP REWRITE
You MUST completely rewrite EVERY single bullet point from scratch. Do NOT perform light edits or simple synonym swaps.
Fundamentally reframe the candidate's achievements using the Archetype and Deep Match strategy instructions provided in the EXTRA INSTRUCTIONS.

RULES FOR REWRITING FROM SCRATCH:
- Discard the exact phrasing of the original bullets. Build entirely new sentences that describe the original events, framed exactly for the JD requirements and the Target Archetype.
- Weave in required technologies seamlessly into the new syntax: {json.dumps(required_skills[:12], indent=2)}
- Reframe the existing accomplishments to hit these JD responsibilities without making up fake experience: {json.dumps(responsibilities[:6], indent=2)}
- Keep the narrative authentic. Do NOT fabricate numbers, metrics, or core skills that the original resume lacks entirely. But change the functional focus of the achievements to match the requested archetype.

Target Keywords to inject organically: {json.dumps(keywords[:10], indent=2)}

- TECHNICAL DENSITY: You MUST heavily inject the target technologies, frameworks, and technical jargon directly into the experience bullets. Do not write generic business bullets. The bullets MUST showcase deep technical competence in the required tools.

### 3. SKILLS
Reorder skills to put JD-relevant ones first.
You MUST add ALL of these technologies to the skills section if they are not already present: {required_skills}
Also add these preferred technologies if not present: {preferred_skills[:10]}
The match analysis identified these as MISSING from the resume — you MUST add them: {missing_skills}
Also weave these domain keywords naturally into bullet points and the summary: {keywords[:15]}
CRITICAL: The skills section must contain ONLY tool/technology/language names (e.g. "Python, React, AWS"). NEVER put education, certifications, job titles, company names, or descriptions in the skills section.
CRITICAL JSON STRUCTURE 1: You MUST specifically return a "skillSets" key in your JSON, which MUST be an array of objects formatted as {{"category": "Category Name", "skills": ["Skill1", "Skill2"]}}. DO NOT return a flat "skills" array.

### 3A. CORE COMPETENCIES (INTELLIGENT SYNTHESIS)
CRITICAL JSON STRUCTURE 2: You MUST generate a new top-level JSON array called "core_competencies".
This array must contain exactly 9 to 12 individual skill strings. 
These skills MUST represent the highest-priority intersection between the candidate's ACTUAL historical experience and the target JD's requirements. 
Do NOT blindly copy a JD requirement if the candidate has absolutely zero background in it.

## ATS & ANTI-AI-DETECTION RULES:
1. NEVER use em-dashes (—) or en-dashes (–) anywhere. Use a comma, period, or rewrite the sentence instead.
2. NEVER use extra spaces before or after punctuation, or double spaces between words.
3. Vary sentence structure. Do not start every bullet with a verb.
4. Use some passive voice occasionally (real people mix active/passive).
5. Avoid repetitive patterns (do not use "Implemented X, resulting in Y" for every bullet).
6. Use industry-specific terms correctly, not generic business speak.
7. Numbers should feel real: "reduced costs by $12K/month" not "reduced costs by 50%".
8. Keep the candidate's voice. If the original is casual, stay casual.

## PRESERVE EXACTLY:
- All contact info (name, email, phone, linkedin, github, location)
- Company names, job titles, dates
- JSON structure and field names

## OUTPUT:
Return ONLY valid JSON with the same structure. No markdown, no explanation.
"""
        if extra_instructions:
            prompt += f"\n## CRITICAL OVERRIDE INSTRUCTIONS (Takes Precedence over all above rules):\n{extra_instructions}\n"

        tailored = self._parse_json_response(self._chat(prompt))
        tailored = self._strip_ai_punctuation(tailored)
        tailored = self._ensure_skills_added(tailored, jd_requirements)

        # Humanizer layer removed based on user request to keep technical density pristine.
        return tailored

    def _convert_skills_to_technologies(self, skills_list):
        """Use the LLM to convert conceptual JD skills into actual tool/library names."""
        if not skills_list:
            return []

        prompt = f"""Convert these job description skills/requirements into ACTUAL technologies, tools, frameworks, and libraries.

Skills from JD:
{", ".join(skills_list[:20])}

RULES:
1. ONLY return actual installable tools, libraries, frameworks, or programming languages
2. Do NOT include conceptual terms like "distributed systems", "machine learning", "software engineering"
3. Do NOT include methodologies like "RLHF", "instruction tuning", "post-training"
4. Return ONLY the technology names, nothing else
5. Each item should be a single tool/library name (e.g., "PyTorch" not "PyTorch framework")

Return a JSON array of technology names only. Example: ["PyTorch", "DeepSpeed", "CUDA", "Horovod"]
Return ONLY the JSON array, nothing else.
"""
        try:
            content = self._chat(prompt)
            if "[" in content:
                start, end = content.find("["), content.rfind("]") + 1
                content = content[start:end]
            technologies = json.loads(content)
            return [t.strip() for t in technologies if isinstance(t, str) and 2 <= len(t.strip()) <= 30][:15]
        except Exception as e:
            print(f"Error converting skills to technologies: {e}")
            return []

    def _ensure_skills_added(self, tailored_resume, jd_requirements):
        """Add missing JD skills to the resume's skills section."""
        required_skills = jd_requirements.get('required_skills', [])
        preferred_skills = jd_requirements.get('preferred_skills', [])
        jd_keywords = jd_requirements.get('keywords', [])
        all_jd_skills = required_skills + preferred_skills + jd_keywords

        if not all_jd_skills:
            return tailored_resume

        missing_skills = self._convert_skills_to_technologies(all_jd_skills)
        if not missing_skills:
            return tailored_resume

        def find_key(data, possible_keys):
            for key in possible_keys:
                if key in data:
                    return key
                for k in data:
                    if k.lower() == key.lower():
                        return k
            return None

        def skill_exists(skill, text):
            return bool(text and skill and skill.lower().strip() in text.lower())

        def get_all_existing_skills(skill_sets):
            parts = []
            for ss in skill_sets:
                if isinstance(ss, dict):
                    val = ss.get('skills', '') or ss.get('Skills', '')
                    parts.append(', '.join(val) if isinstance(val, list) else str(val))
            return ', '.join(parts)

        def is_valid_skill_entry(ss):
            if not isinstance(ss, dict):
                return False
            edu_exp_keys = {
                'company', 'employer', 'institution', 'school', 'university',
                'degree', 'position', 'title', 'jobtitle', 'gpa', 'duration',
                'startdate', 'enddate', 'responsibilities', 'description', 'bullets',
            }
            if any(k.lower() in edu_exp_keys for k in ss.keys()):
                return False
            val = ss.get('skills', '') or ss.get('Skills', '')
            if isinstance(val, list) and val and isinstance(val[0], dict):
                return False
            if isinstance(val, str) and len(val) > 300:
                return False
            return True

        skill_sets_key = find_key(tailored_resume, ['skillSets', 'SkillSets', 'skill_sets'])
        if skill_sets_key and isinstance(tailored_resume.get(skill_sets_key), list):
            # Filter out any non-skill entries the LLM may have hallucinated in
            skill_sets = [ss for ss in tailored_resume[skill_sets_key] if is_valid_skill_entry(ss)]
            tailored_resume[skill_sets_key] = skill_sets

            existing_text = get_all_existing_skills(skill_sets)
            skills_to_add = [s for s in missing_skills if s and len(s) <= 50 and not skill_exists(s, existing_text)]

            if skills_to_add:
                buckets = {'Languages': [], 'Frameworks & Tools': [], 'Cloud & DevOps': [], 'Databases': [], 'Other Skills': []}
                for skill in skills_to_add[:15]:
                    sl = skill.lower()
                    if any(kw in sl for kw in ['python', 'java', 'javascript', 'typescript', 'sql', 'scala', 'rust', 'c++', 'c#']):
                        buckets['Languages'].append(skill)
                    elif any(kw in sl for kw in ['aws', 'azure', 'gcp', 'docker', 'kubernetes', 'terraform', 'jenkins', 'cloud']):
                        buckets['Cloud & DevOps'].append(skill)
                    elif any(kw in sl for kw in ['postgres', 'mysql', 'mongodb', 'redis', 'snowflake', 'databricks', 'sql server']):
                        buckets['Databases'].append(skill)
                    elif any(kw in sl for kw in ['react', 'angular', 'vue', 'tensorflow', 'pytorch', 'spark', 'airflow', 'kafka', 'flask', 'fastapi', 'django', 'pandas', 'numpy']):
                        buckets['Frameworks & Tools'].append(skill)
                    else:
                        buckets['Other Skills'].append(skill)

                for category_name, new_skills in buckets.items():
                    if not new_skills:
                        continue
                    matched = False
                    for ss in skill_sets:
                        if not isinstance(ss, dict):
                            continue
                        existing_name = (ss.get('name', '') or ss.get('Name', '')).lower()
                        if (category_name.lower() in existing_name or existing_name in category_name.lower() or
                                (category_name == 'Languages' and 'language' in existing_name) or
                                (category_name == 'Frameworks & Tools' and any(k in existing_name for k in ['framework', 'tool', 'librar'])) or
                                (category_name == 'Cloud & DevOps' and any(k in existing_name for k in ['cloud', 'devops', 'platform'])) or
                                (category_name == 'Databases' and 'database' in existing_name)):
                            existing = ss.get('skills', '') or ss.get('Skills', '')
                            if isinstance(existing, str):
                                ss['skills'] = f"{existing}, {', '.join(new_skills)}" if existing else ', '.join(new_skills)
                            elif isinstance(existing, list):
                                existing.extend(new_skills)
                            matched = True
                            break

                    if not matched:
                        if category_name == 'Other Skills':
                            for ss in skill_sets:
                                if isinstance(ss, dict) and any(k in (ss.get('name', '') or '').lower() for k in ('additional', 'other')):
                                    existing = ss.get('skills', '') or ss.get('Skills', '')
                                    ss['skills'] = f"{existing}, {', '.join(new_skills)}" if existing else ', '.join(new_skills)
                                    matched = True
                                    break
                        if not matched:
                            skill_sets.append({'name': category_name, 'skills': ', '.join(new_skills)})

            tailored_resume[skill_sets_key] = skill_sets

        else:
            tech_key = find_key(tailored_resume, ['TechnicalSkills', 'technical_skills', 'technicalSkills', 'tools', 'technologies'])
            if tech_key and isinstance(tailored_resume.get(tech_key), dict):
                tech_skills = tailored_resume[tech_key]
                existing_text = ' '.join(str(v) for v in tech_skills.values())
                skills_to_add = [s for s in missing_skills if s and len(s) <= 50 and not skill_exists(s, existing_text)]
                if skills_to_add:
                    existing = tech_skills.get('AdditionalSkills', '')
                    tech_skills['AdditionalSkills'] = f"{existing}, {', '.join(skills_to_add[:10])}" if existing else ', '.join(skills_to_add[:10])
                tailored_resume[tech_key] = tech_skills
            else:
                tailored_resume['skillSets'] = [{'name': 'Additional Skills', 'skills': ', '.join(missing_skills[:15])}]

        return tailored_resume

    def _strip_ai_punctuation(self, data):
        """Recursively replace em-dashes, en-dashes, and double spaces in all string values."""
        import re
        if isinstance(data, dict):
            return {k: self._strip_ai_punctuation(v) for k, v in data.items()}
        if isinstance(data, list):
            return [self._strip_ai_punctuation(item) for item in data]
        if isinstance(data, str):
            # Replace em-dash and en-dash with a comma-space (reads naturally in most contexts)
            data = data.replace('\u2014', ',').replace('\u2013', ',')
            # Also catch literal "--" used as a dash
            data = re.sub(r'\s*--\s*', ', ', data)
            # Collapse multiple spaces into one
            data = re.sub(r'  +', ' ', data)
            # Remove space before punctuation (e.g. "word ." -> "word.")
            data = re.sub(r' ([.,;:])', r'\1', data)
            return data.strip()
        return data

    # -------------------------------------------------------------------------
    # Output Generation
    # -------------------------------------------------------------------------

    def create_pdf_from_json(self, resume_json, output_path, hyperlinks=None, max_pages=1):
        """Generate an ATS-friendly PDF that auto-fits to max_pages via dynamic font sizing."""
        if hyperlinks is None:
            hyperlinks = {}

        from io import BytesIO
        page_width, _ = letter

        def build_story(font_size, name_font_size, section_font_size, margin_size, space_between, leading_ratio):
            styles = getSampleStyleSheet()
            available_width = page_width - 2 * margin_size * inch
            col1_w = available_width * 0.69
            col2_w = available_width * 0.31

            def style(name, **kwargs):
                return ParagraphStyle(name, parent=styles['Normal'], textColor=colors.black, **kwargs)

            name_s     = style('Name',     fontSize=name_font_size,    fontName='Times-Bold',    spaceAfter=6,             spaceBefore=0,            alignment=TA_CENTER)
            contact_s  = style('Contact',  fontSize=max(7,font_size-1.5), fontName='Times-Roman', spaceAfter=space_between, spaceBefore=2,            alignment=TA_CENTER)
            section_s  = style('Section',  fontSize=section_font_size, fontName='Times-Bold',    spaceBefore=space_between, spaceAfter=0)
            company_s  = style('Company',  fontSize=font_size,         fontName='Times-Bold',    spaceBefore=1,            spaceAfter=0)
            title_s    = style('Title',    fontSize=font_size,         fontName='Times-Italic',  spaceAfter=0,             spaceBefore=0)
            date_s     = style('Date',     fontSize=font_size,         fontName='Times-Bold',    alignment=2)
            location_s = style('Location', fontSize=font_size,         fontName='Times-Italic',  alignment=2)
            body_s     = style('Body',     fontSize=font_size,         fontName='Times-Roman',   spaceAfter=0, spaceBefore=0, alignment=TA_JUSTIFY, leading=font_size*leading_ratio)
            bullet_s   = style('Bullet',   fontSize=font_size,         fontName='Times-Roman',   leftIndent=8, spaceAfter=0, spaceBefore=0, leading=font_size*leading_ratio, bulletIndent=0)
            project_s  = style('Project',  fontSize=font_size,         fontName='Times-Bold',    spaceBefore=1, spaceAfter=0)
            skills_s   = style('Skills',   fontSize=font_size,         fontName='Times-Roman',   spaceAfter=0, spaceBefore=0, leading=font_size*leading_ratio)

            gv = self._get_value
            gd = self._get_dict
            gl = self._get_list

            def two_col_table(left, right):
                t = Table([[left, right]], colWidths=[col1_w, col2_w])
                t.setStyle(TableStyle([
                    ('ALIGN',        (0,0), (0,0), 'LEFT'),
                    ('ALIGN',        (1,0), (1,0), 'RIGHT'),
                    ('VALIGN',       (0,0), (-1,-1), 'TOP'),
                    ('LEFTPADDING',  (0,0), (-1,-1), 0),
                    ('RIGHTPADDING', (0,0), (-1,-1), 0),
                    ('TOPPADDING',   (0,0), (-1,-1), 0),
                    ('BOTTOMPADDING',(0,0), (-1,-1), 0),
                ]))
                return t

            def hr():
                return HRFlowable(width="100%", thickness=0.5, color=colors.black, spaceAfter=1)

            def resolve_url(text, fallback_prefix="https://"):
                url = hyperlinks.get(text, text)
                if text.startswith('http'):
                    return text
                if not url.startswith('http'):
                    url = f"{fallback_prefix}{text}" if text else ""
                return url

            story = []

            # --- Header ---
            contact = gd(resume_json, ['personalInfo', 'ContactInformation', 'contact', 'personal_info'])
            name = gv(contact, ['name', 'CandidateName', 'Name', 'full_name', 'fullName'])
            story.append(Paragraph(name, name_s))

            parts = []
            location = gv(contact, ['location', 'Location']) or \
                f"{gv(contact, ['City','city'])}, {gv(contact, ['State','state'])}".strip(', ')
            if location:
                parts.append(location)
            phone = gv(contact, ['phone', 'Telephone', 'Phone', 'mobile', 'PhoneNumber'])
            if phone:
                parts.append(phone)
            email = gv(contact, ['email', 'Email', 'EmailAddress'])
            if email:
                parts.append(f'<a href="mailto:{email}" color="blue"><u>{email}</u></a>')
            linkedin = gv(contact, ['linkedin', 'LinkedIn', 'linkedIn', 'LinkedInURL'])
            if linkedin:
                url = resolve_url(linkedin)
                if url:
                    parts.append(f'<a href="{url}" color="blue"><u>LinkedIn</u></a>')
            github = gv(contact, ['github', 'GitHub', 'gitHub', 'GithubURL'])
            if github:
                url = resolve_url(github)
                if url:
                    parts.append(f'<a href="{url}" color="blue"><u>GitHub</u></a>')
            website = gv(contact, ['website', 'Website', 'portfolio', 'Portfolio'])
            if website:
                url = resolve_url(website)
                if url:
                    parts.append(f'<a href="{url}" color="blue"><u>{website}</u></a>')
            if parts:
                story.append(Paragraph(' | '.join(parts), contact_s))

            # --- Summary ---
            summary = gv(resume_json, ['summary', 'ProfessionalSummary', 'professional_summary', 'Summary', 'Profile', 'Objective', 'About'])
            if summary:
                story.append(Paragraph("<b>Summary</b>", section_s))
                story.append(hr())
                story.append(Paragraph(summary, body_s))

            # --- Education ---
            education = gl(resume_json, ['education', 'EducationDetails', 'Education', 'educationHistory'])
            if education:
                story.append(Paragraph("<b>Education</b>", section_s))
                story.append(hr())
                for edu in education:
                    school     = gv(edu, ['institution', 'SchoolName', 'school', 'university', 'college'])
                    degree     = gv(edu, ['degree', 'DegreeName', 'Degree', 'qualification'])
                    area       = gv(edu, ['AreaOfStudy', 'area', 'major', 'field', 'fieldOfStudy'])
                    start_date = gv(edu, ['startDate', 'StartDate', 'start_date', 'start'])
                    end_date   = gv(edu, ['endDate', 'GraduationDate', 'graduation_date', 'year', 'EndDate'])
                    gpa        = gv(edu, ['gpa', 'GPA', 'cgpa', 'CGPA', 'grade'])
                    date_range = f"{start_date} - {end_date}" if start_date and end_date else end_date

                    if school:
                        story.append(two_col_table(
                            Paragraph(f"<b>{school}</b>", company_s),
                            Paragraph(f"<b>{date_range}</b>", date_s),
                        ))
                        degree_text = f"{degree}, {area}" if degree and area else degree or area
                        gpa_text = f"GPA: {gpa}" if gpa else ""
                        if degree_text or gpa_text:
                            story.append(two_col_table(
                                Paragraph(f"<i>{degree_text}</i>" if degree_text else "", title_s),
                                Paragraph(f"<i>{gpa_text}</i>", location_s),
                            ))

            # --- Experience ---
            work_history = gl(resume_json, ['experience', 'WorkHistoryPositions', 'work_history', 'WorkHistory', 'Experience', 'workExperience', 'employment', 'jobs', 'positions'])
            if work_history:
                story.append(Spacer(1, space_between))
                story.append(Paragraph("<b>Experience</b>", section_s))
                story.append(hr())
                for job in work_history:
                    company      = gv(job, ['company', 'EmployerName', 'employer', 'Company', 'organization', 'companyName'])
                    title        = gv(job, ['position', 'JobTitle', 'job_title', 'title', 'Position', 'role', 'positionTitle'])
                    start        = gv(job, ['startDate', 'StartDate', 'start_date', 'start', 'from'])
                    end          = gv(job, ['endDate', 'EndDate', 'end_date', 'end', 'to', 'Present'])
                    job_location = gv(job, ['location', 'Location', 'city'])
                    dates        = f"{start} - {end}" if start else ""

                    if company:
                        story.append(two_col_table(
                            Paragraph(f"<b>{company}</b>", company_s),
                            Paragraph(f"<b>{dates}</b>", date_s),
                        ))
                    if title:
                        story.append(two_col_table(
                            Paragraph(f"<i>{title}</i>", title_s),
                            Paragraph(f"<i>{job_location}</i>" if job_location else "", location_s),
                        ))

                    desc = gv(job, ['responsibilities', 'PositionDescription', 'description', 'Responsibilities', 'duties', 'bullets'], [])
                    if isinstance(desc, str):
                        desc = [b.strip() for b in desc.replace('\n', '.').split('.') if b.strip()]
                    for bullet in desc:
                        if len(str(bullet)) > 10:
                            story.append(Paragraph(f"• {bullet}", bullet_s))

                    for acc in gl(job, ['Accomplishments', 'accomplishments', 'achievements', 'highlights']):
                        if acc:
                            story.append(Paragraph(f"• {acc}", bullet_s))

            # --- Projects ---
            projects = gl(resume_json, ['projects', 'Projects', 'project_list', 'personalProjects'])
            if projects:
                story.append(Spacer(1, space_between))
                story.append(Paragraph("<b>Projects</b>", section_s))
                story.append(hr())
                for proj in projects:
                    proj_name  = gv(proj, ['name', 'ProjectName', 'project_name', 'title'])
                    desc       = gv(proj, ['description', 'ProjectDescription', 'Description', 'summary', 'details'], [])
                    techs      = gl(proj, ['technologies', 'Technologies', 'tech', 'stack'])
                    if proj_name:
                        tech_text = f" ({', '.join(str(t) for t in techs if t)})" if techs else ""
                        story.append(Paragraph(f"<b>{proj_name}{tech_text}</b>", project_s))
                    if isinstance(desc, list):
                        for d in desc:
                            if d:
                                story.append(Paragraph(f"• {d}", bullet_s))
                    elif desc:
                        story.append(Paragraph(f"• {desc}", bullet_s))

            # --- Skills ---
            skill_sets = gl(resume_json, ['skillSets', 'SkillSets', 'skill_sets', 'skillCategories'])
            tech_skills = gd(resume_json, ['TechnicalSkills', 'technical_skills', 'technicalSkills', 'tools', 'technologies'])
            skills_flat = gl(resume_json, ['Skills', 'skills', 'skill_list', 'coreSkills'])

            if skill_sets or tech_skills or skills_flat:
                story.append(Spacer(1, space_between))
                story.append(Paragraph("<b>Technical Skills</b>", section_s))
                story.append(hr())

                if skill_sets:
                    for ss in skill_sets:
                        if isinstance(ss, dict):
                            cat  = gv(ss, ['name', 'Name', 'category'])
                            vals = gv(ss, ['skills', 'Skills', 'items'])
                            if cat and vals:
                                text = ', '.join(str(s) for s in vals if s) if isinstance(vals, list) else str(vals)
                                story.append(Paragraph(f"• <b>{cat}</b>: {text}", skills_s))
                elif tech_skills:
                    for k, v in tech_skills.items():
                        if v:
                            label = k.replace('_', ' ').title()
                            text  = ', '.join(str(s) for s in v if s) if isinstance(v, list) else str(v)
                            if text:
                                story.append(Paragraph(f"• <b>{label}</b>: {text}", skills_s))
                else:
                    story.append(Paragraph(', '.join(str(s) for s in skills_flat if s), skills_s))

            # --- Certifications ---
            certs = gl(resume_json, ['certifications', 'Certifications', 'certificates', 'certification_list'])
            if certs:
                story.append(Spacer(1, space_between))
                story.append(Paragraph("<b>Certifications</b>", section_s))
                story.append(hr())
                for cert in certs:
                    if isinstance(cert, dict):
                        cert_name   = gv(cert, ['name', 'Name', 'title', 'certificationName'])
                        cert_issuer = gv(cert, ['issuingOrganization', 'issuer', 'organization', 'issuedBy'])
                        cert_date   = gv(cert, ['issueDate', 'date', 'IssueDate', 'year'])
                        text = f"<b>{cert_name}</b>"
                        if cert_issuer:
                            text += f" - {cert_issuer}"
                        if cert_date:
                            text += f" ({cert_date})"
                        story.append(Paragraph(f"• {text}", bullet_s))
                    elif cert:
                        story.append(Paragraph(f"• {cert}", bullet_s))

            return story, margin_size

        def build_to_buffer(story, margin):
            buf = BytesIO()
            doc = SimpleDocTemplate(buf, pagesize=letter,
                                    rightMargin=margin*inch, leftMargin=margin*inch,
                                    topMargin=0.2*inch, bottomMargin=0.2*inch)
            doc.build(story)
            buf.seek(0)
            pdf = fitz.open(stream=buf, filetype="pdf")
            pages = pdf.page_count
            pdf.close()
            return pages

        # Progressively tighter configs: (font, name_font, section_font, margin, spacing, leading)
        size_configs = [
            (10.0, 16, 11, 0.45, 3,   1.25),
            (9.5,  15, 10.5, 0.42, 2.5, 1.22),
            (9.0,  14, 10,  0.40, 2,   1.20),
            (8.5,  13, 9.5, 0.38, 1.5, 1.18),
            (8.0,  12, 9,   0.35, 1.2, 1.15),
            (7.5,  11, 8.5, 0.32, 1,   1.12),
            (7.0,  10, 8,   0.30, 0.8, 1.10),
            (6.5,  9,  7.5, 0.28, 0.5, 1.08),
            (6.0,  8,  7,   0.25, 0.3, 1.05),
        ]

        best_config = size_configs[-1]
        for config in size_configs:
            story, margin = build_story(*config)
            if build_to_buffer(story, margin) <= max_pages:
                best_config = config
                break

        # Rebuild fresh (ReportLab flowables are stateful after build)
        final_story, final_margin = build_story(*best_config)
        doc = SimpleDocTemplate(output_path, pagesize=letter,
                                rightMargin=final_margin*inch, leftMargin=final_margin*inch,
                                topMargin=0.2*inch, bottomMargin=0.2*inch)
        doc.build(final_story)
        print(f"PDF saved to: {output_path}")

    def create_docx_from_json(self, resume_json, output_path, hyperlinks=None, max_pages=1):
        """Generate an ATS-friendly Word document from the resume JSON."""
        if hyperlinks is None:
            hyperlinks = {}

        doc = Document()
        style = doc.styles['Normal']
        style.font.name = 'Calibri'
        style.font.size = Pt(11)

        gv = self._get_value
        gd = self._get_dict
        gl = self._get_list

        # --- Helpers ---
        def add_hyperlink(paragraph, text, url):
            from docx.oxml.ns import qn
            from docx.oxml import OxmlElement
            r_id = paragraph.part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
            hyperlink = OxmlElement('w:hyperlink')
            hyperlink.set(qn('r:id'), r_id)
            run = OxmlElement('w:r')
            rPr = OxmlElement('w:rPr')
            color = OxmlElement('w:color')
            color.set(qn('w:val'), '0000FF')
            rPr.append(color)
            u = OxmlElement('w:u')
            u.set(qn('w:val'), 'single')
            rPr.append(u)
            run.append(rPr)
            t = OxmlElement('w:t')
            t.text = text
            run.append(t)
            hyperlink.append(run)
            paragraph._p.append(hyperlink)

        def add_section_header(title):
            p = doc.add_paragraph()
            r = p.add_run(title)
            r.bold = True
            r.font.size = Pt(12)
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            sep = doc.add_paragraph()
            sep.paragraph_format.space_after = Pt(6)
            sep.add_run('_' * 80)

        def resolve_url(text, prefix="https://"):
            url = hyperlinks.get(text, text)
            if text.startswith('http'):
                return text
            return url if url.startswith('http') else (f"{prefix}{text}" if text else "")

        # --- Header ---
        contact = gd(resume_json, ['personalInfo', 'ContactInformation', 'contact', 'personal_info'])
        name = gv(contact, ['name', 'CandidateName', 'Name', 'full_name', 'fullName'])

        name_para = doc.add_paragraph()
        name_run = name_para.add_run(name)
        name_run.bold = True
        name_run.font.size = Pt(16)
        name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        contact_para = doc.add_paragraph()
        contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        items = []
        phone = gv(contact, ['phone', 'Telephone', 'Phone', 'mobile', 'PhoneNumber'])
        if phone:
            items.append(('text', phone))
        email = gv(contact, ['email', 'Email', 'EmailAddress'])
        if email:
            items.append(('link', email, f'mailto:{email}'))
        linkedin = gv(contact, ['linkedin', 'LinkedIn', 'linkedIn', 'LinkedInURL'])
        if linkedin:
            url = resolve_url(linkedin)
            if url:
                items.append(('link', linkedin, url))
        github = gv(contact, ['github', 'GitHub', 'gitHub', 'GithubURL'])
        if github:
            url = resolve_url(github)
            if url:
                items.append(('link', github, url))
        website = gv(contact, ['website', 'Website', 'portfolio', 'Portfolio'])
        if website:
            url = resolve_url(website)
            if url:
                items.append(('link', website, url))
        location = gv(contact, ['location', 'Location']) or \
            f"{gv(contact, ['City','city'])}, {gv(contact, ['State','state'])}".strip(', ')
        if location:
            items.append(('text', location))

        for i, item in enumerate(items):
            if i > 0:
                contact_para.add_run(' | ')
            if item[0] == 'text':
                contact_para.add_run(item[1])
            else:
                add_hyperlink(contact_para, item[1], item[2])
        contact_para.paragraph_format.space_after = Pt(12)

        # --- Summary ---
        summary = gv(resume_json, ['summary', 'ProfessionalSummary', 'professional_summary', 'Summary', 'Profile', 'Objective', 'About'])
        if summary:
            add_section_header('PROFESSIONAL SUMMARY')
            doc.add_paragraph(summary)

        # --- Education ---
        education = gl(resume_json, ['education', 'EducationDetails', 'Education', 'educationHistory'])
        if education:
            add_section_header('EDUCATION')
            for edu in education:
                school     = gv(edu, ['institution', 'SchoolName', 'school', 'university', 'college'])
                degree     = gv(edu, ['degree', 'DegreeName', 'Degree', 'qualification'])
                area       = gv(edu, ['AreaOfStudy', 'area', 'major', 'field', 'fieldOfStudy'])
                start_date = gv(edu, ['startDate', 'StartDate', 'start_date', 'start'])
                end_date   = gv(edu, ['endDate', 'GraduationDate', 'graduation_date', 'year', 'EndDate'])
                edu_loc    = gv(edu, ['location', 'Location', 'city'])
                gpa        = gv(edu, ['gpa', 'GPA', 'cgpa', 'CGPA', 'grade'])
                date_range = f"{start_date} - {end_date}" if start_date and end_date else end_date

                if school:
                    p = doc.add_paragraph()
                    r = p.add_run(f"{school}{f', {edu_loc}' if edu_loc else ''}")
                    r.bold = True
                    if date_range:
                        p.add_run(f"\t\t{date_range}")
                    degree_text = f"{degree} in {area}" if degree and area else degree or area
                    if degree_text:
                        p2 = doc.add_paragraph()
                        p2.add_run(degree_text).italic = True
                        if gpa:
                            p2.add_run(f"  |  CGPA: {gpa}")

        # --- Experience ---
        work_history = gl(resume_json, ['experience', 'WorkHistoryPositions', 'work_history', 'WorkHistory', 'Experience', 'workExperience', 'employment', 'jobs', 'positions'])
        if work_history:
            add_section_header('PROFESSIONAL EXPERIENCE')
            for job in work_history:
                company      = gv(job, ['company', 'EmployerName', 'employer', 'Company', 'organization', 'companyName'])
                title        = gv(job, ['position', 'JobTitle', 'job_title', 'title', 'Position', 'role', 'positionTitle'])
                start        = gv(job, ['startDate', 'StartDate', 'start_date', 'start', 'from'])
                end          = gv(job, ['endDate', 'EndDate', 'end_date', 'end', 'to', 'Present'])
                job_loc      = gv(job, ['location', 'Location', 'city'])
                dates        = f"{start} - {end}" if start else ""

                if company:
                    p = doc.add_paragraph()
                    p.add_run(f"{company}{f' - {job_loc}' if job_loc else ''}").bold = True
                    if dates:
                        p.add_run(f"\t\t{dates}")
                if title:
                    doc.add_paragraph().add_run(title).italic = True

                desc = gv(job, ['responsibilities', 'PositionDescription', 'description', 'Responsibilities', 'duties', 'bullets'], [])
                if isinstance(desc, str):
                    desc = [b.strip() for b in desc.replace('\n', '.').split('.') if b.strip()]
                for bullet in desc:
                    if len(str(bullet)) > 10:
                        doc.add_paragraph(f"• {bullet}")

        # --- Skills ---
        skill_sets  = gl(resume_json, ['skillSets', 'SkillSets', 'skill_sets', 'skillCategories'])
        tech_skills = gd(resume_json, ['TechnicalSkills', 'technical_skills', 'technicalSkills', 'tools', 'technologies'])
        skills_flat = gl(resume_json, ['Skills', 'skills', 'skill_list', 'coreSkills'])

        if skill_sets or tech_skills or skills_flat:
            add_section_header('SKILLS')
            if skill_sets:
                for ss in skill_sets:
                    if isinstance(ss, dict):
                        cat  = gv(ss, ['name', 'Name', 'category'])
                        vals = gv(ss, ['skills', 'Skills', 'items'])
                        if cat and vals:
                            text = ', '.join(str(s) for s in vals if s) if isinstance(vals, list) else str(vals)
                            p = doc.add_paragraph()
                            p.add_run(f"{cat}: ").bold = True
                            p.add_run(text)
            elif tech_skills:
                for k, v in tech_skills.items():
                    if v:
                        label = k.replace('_', ' ').title()
                        text  = ', '.join(str(s) for s in v if s) if isinstance(v, list) else str(v)
                        if text:
                            p = doc.add_paragraph()
                            p.add_run(f"{label}: ").bold = True
                            p.add_run(text)
            else:
                doc.add_paragraph(', '.join(str(s) for s in skills_flat if s))

        # --- Projects ---
        projects = gl(resume_json, ['projects', 'Projects', 'project_list', 'personalProjects'])
        if projects:
            add_section_header('PROJECTS')
            for proj in projects:
                proj_name = gv(proj, ['name', 'ProjectName', 'project_name', 'title'])
                desc      = gv(proj, ['description', 'ProjectDescription', 'Description', 'summary', 'details'])
                techs     = gl(proj, ['technologies', 'Technologies', 'tech', 'stack'])
                if proj_name:
                    doc.add_paragraph().add_run(proj_name).bold = True
                if desc:
                    doc.add_paragraph(', '.join(str(d) for d in desc if d) if isinstance(desc, list) else str(desc))
                if techs:
                    p = doc.add_paragraph()
                    p.add_run(f"Technologies: {', '.join(str(t) for t in techs if t)}").italic = True

        # --- Certifications ---
        certs = gl(resume_json, ['certifications', 'Certifications', 'certificates', 'certification_list'])
        if certs:
            add_section_header('CERTIFICATIONS')
            for cert in certs:
                if isinstance(cert, dict):
                    cert_name   = gv(cert, ['name', 'Name', 'title', 'certificationName'])
                    cert_issuer = gv(cert, ['issuingOrganization', 'issuer', 'organization', 'issuedBy'])
                    cert_date   = gv(cert, ['issueDate', 'date', 'IssueDate', 'year'])
                    text = cert_name
                    if cert_issuer:
                        text += f" - {cert_issuer}"
                    if cert_date:
                        text += f" ({cert_date})"
                    doc.add_paragraph(f"• {text}")
                elif cert:
                    doc.add_paragraph(f"• {cert}")

        doc.save(output_path)
        print(f"DOCX saved to: {output_path}")

    def generate_skills_report(self, jd_requirements, match_analysis):
        """Return a formatted text report of the skills match analysis."""
        lines = [
            "=" * 60,
            "RESUME ANALYSIS REPORT",
            "=" * 60,
            f"\nMatch Score: {match_analysis.get('match_score', 'N/A')}%",
            "\nMatching Skills:",
            *[f"    {s}" for s in match_analysis.get('matching_skills', [])[:10]],
            "\nMissing Skills:",
            *[f"    {s}" for s in match_analysis.get('missing_skills', [])[:10]],
            "\n" + "=" * 60,
        ]
        return "\n".join(lines)
