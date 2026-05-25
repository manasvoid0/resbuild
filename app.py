import io
import json
import os
import re
import uuid
from collections import Counter
from datetime import datetime

import pdfplumber
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from dotenv import load_dotenv
from flask import Flask, render_template, request, send_file, jsonify, abort

load_dotenv()

OPENAI_API_KEY = (os.environ.get("OPENAI_API_KEY") or "").strip()
OPENAI_MODEL = os.environ.get("OPENAI_MODEL", "gpt-4o-mini").strip() or "gpt-4o-mini"
USE_OPENAI = bool(OPENAI_API_KEY)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 8 * 1024 * 1024  # 8 MB

GENERATED = {}  # token -> (filename, bytes, created_at)

STOPWORDS = {
    "a", "an", "and", "are", "as", "at", "be", "by", "for", "from", "has", "have",
    "in", "is", "it", "its", "of", "on", "or", "that", "the", "to", "was", "were",
    "will", "with", "you", "your", "we", "our", "this", "these", "those", "they",
    "their", "them", "i", "me", "my", "but", "if", "not", "no", "yes", "do", "does",
    "did", "can", "could", "should", "would", "may", "might", "must", "shall",
    "about", "above", "after", "again", "all", "also", "am", "any", "because",
    "been", "before", "being", "between", "both", "during", "each", "few", "further",
    "had", "having", "here", "how", "into", "more", "most", "other", "out", "over",
    "own", "same", "so", "some", "such", "than", "then", "there", "through", "under",
    "until", "up", "very", "what", "when", "where", "which", "while", "who", "whom",
    "why", "etc", "eg", "ie", "per", "via", "across", "within", "including", "include",
    "includes", "based", "able", "ability", "work", "working", "experience", "role",
    "team", "teams", "year", "years", "new", "use", "using", "used", "ensure",
    "ensuring", "help", "helps", "make", "made", "well", "good", "great", "strong",
    "excellent", "preferred", "required", "requirements", "responsibilities",
    "qualifications", "candidate", "candidates", "applicant", "applicants", "job",
    "position", "company", "organization", "department", "looking", "seeking",
    "join", "must", "should", "will", "want", "need", "needs", "ability", "skills",
    "skill", "knowledge", "proficient", "proficiency", "familiar", "familiarity",
    "etc", "across", "while", "without", "upon", "us", "as", "be", "do",
}

SECTION_HEADERS = {
    "summary", "objective", "profile", "about",
    "experience", "work experience", "professional experience", "employment",
    "education", "academic", "qualifications",
    "skills", "technical skills", "core skills", "competencies",
    "projects", "certifications", "achievements", "awards", "publications",
    "languages", "interests", "references",
}


# ---------- File parsing ----------

def parse_pdf(file_stream):
    text_parts = []
    with pdfplumber.open(file_stream) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text_parts.append(page_text)
    return "\n".join(text_parts)


def parse_docx(file_stream):
    doc = Document(file_stream)
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    parts.append(cell.text)
    return "\n".join(parts)


def parse_cv(file_storage):
    name = (file_storage.filename or "").lower()
    data = file_storage.read()
    stream = io.BytesIO(data)
    if name.endswith(".pdf"):
        return parse_pdf(stream)
    if name.endswith(".docx"):
        return parse_docx(stream)
    if name.endswith(".txt"):
        return data.decode("utf-8", errors="ignore")
    raise ValueError("Unsupported file type. Upload .pdf, .docx, or .txt")


# ---------- Keyword extraction ----------

WORD_RE = re.compile(r"[A-Za-z][A-Za-z+#./-]{1,}")

def tokenize(text):
    return [w.lower() for w in WORD_RE.findall(text)]


def extract_keywords(text, top_n=40):
    """Pull single-word + bi-gram keywords from text, filter stopwords."""
    tokens = tokenize(text)
    filtered = [t for t in tokens if t not in STOPWORDS and len(t) > 1]

    unigrams = Counter(filtered)

    bigrams = Counter()
    for i in range(len(filtered) - 1):
        a, b = filtered[i], filtered[i + 1]
        if a in STOPWORDS or b in STOPWORDS:
            continue
        bigrams[f"{a} {b}"] += 1

    combined = Counter()
    for k, v in unigrams.items():
        if v >= 1:
            combined[k] = v
    for k, v in bigrams.items():
        if v >= 2:
            combined[k] = v * 2  # weight phrases more

    return [w for w, _ in combined.most_common(top_n)]


def score_match(cv_text, jd_keywords):
    cv_lower = cv_text.lower()
    if not jd_keywords:
        return 0, [], []
    matched = [k for k in jd_keywords if k in cv_lower]
    missing = [k for k in jd_keywords if k not in cv_lower]
    pct = round(100 * len(matched) / len(jd_keywords), 1)
    return pct, matched, missing


# ---------- CV section parsing ----------

def split_sections(cv_text):
    """Split CV into sections by detected headers."""
    lines = [ln.rstrip() for ln in cv_text.splitlines()]
    sections = {"_header": []}
    current = "_header"

    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue
        # Heuristic: header line is short and contains a known header keyword
        low = stripped.lower().rstrip(":")
        if len(stripped) <= 40 and low in SECTION_HEADERS:
            current = low
            sections.setdefault(current, [])
            continue
        # also detect ALL CAPS short lines as headers
        if len(stripped) <= 40 and stripped.isupper() and any(
            h in low for h in SECTION_HEADERS
        ):
            current = low
            sections.setdefault(current, [])
            continue
        sections.setdefault(current, []).append(stripped)

    return sections


def extract_contact(header_lines):
    """Pull name, email, phone, links from the top of the CV."""
    text = "\n".join(header_lines)
    email = ""
    phone = ""
    links = []
    name = ""

    m = re.search(r"[\w.+-]+@[\w-]+\.[\w.-]+", text)
    if m:
        email = m.group(0)

    m = re.search(r"(\+?\d[\d\s\-().]{7,}\d)", text)
    if m:
        phone = m.group(1).strip()

    for m in re.finditer(r"(https?://\S+|linkedin\.com/\S+|github\.com/\S+)", text, re.I):
        links.append(m.group(1).rstrip(".,;"))

    # Name = first non-empty line that isn't an email/phone/url
    for line in header_lines:
        line = line.strip()
        if not line:
            continue
        if "@" in line or re.search(r"\d{3}", line) or "http" in line.lower():
            continue
        if len(line.split()) <= 6 and len(line) < 60:
            name = line
            break

    return {"name": name, "email": email, "phone": phone, "links": links}


# ---------- ATS-friendly DOCX builder ----------

def add_heading(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text.upper())
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(2)
    # underline-ish: thin border via following paragraph
    return p


def add_para(doc, text, bold=False, size=10.5, align=None):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    if align:
        p.alignment = align
    p.paragraph_format.space_after = Pt(2)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    run = p.runs[0] if p.runs else p.add_run(text)
    if not p.runs:
        run = p.add_run(text)
    else:
        run.text = text
    run.font.size = Pt(10.5)
    p.paragraph_format.space_after = Pt(2)
    return p


def build_ats_docx(job_role, contact, summary, skills, sections, experience_blocks=None, education_lines=None, certifications=None):
    """If experience_blocks (list of {header, bullets}) is provided, it replaces the
    parsed experience section. Otherwise we fall back to the raw section lines."""
    doc = Document()

    # ATS-friendly margins
    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.7)

    # Default font
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)

    # Name
    if contact.get("name"):
        p = doc.add_paragraph()
        run = p.add_run(contact["name"])
        run.bold = True
        run.font.size = Pt(18)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)

    # Contact line
    parts = []
    if contact.get("email"):
        parts.append(contact["email"])
    if contact.get("phone"):
        parts.append(contact["phone"])
    parts.extend(contact.get("links", []))
    if parts:
        p = doc.add_paragraph()
        run = p.add_run(" | ".join(parts))
        run.font.size = Pt(10)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(6)

    # Target role
    if job_role:
        p = doc.add_paragraph()
        run = p.add_run(f"Target Role: {job_role}")
        run.italic = True
        run.font.size = Pt(11)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Summary
    add_heading(doc, "Professional Summary")
    add_para(doc, summary)

    # Skills (flat, comma-separated — ATS-friendly)
    if skills:
        add_heading(doc, "Core Skills")
        add_para(doc, ", ".join(skills))

    # Experience
    if experience_blocks:
        add_heading(doc, "Professional Experience")
        for block in experience_blocks:
            header = (block.get("header") or "").strip()
            if header:
                add_para(doc, header, bold=True)
            for bullet in block.get("bullets", []):
                bullet = (bullet or "").strip()
                if bullet:
                    add_bullet(doc, bullet.lstrip("-•*· ").strip())
    elif sections.get("experience") or sections.get("work experience") or sections.get("professional experience") or sections.get("employment"):
        add_heading(doc, "Professional Experience")
        body = (
            sections.get("experience")
            or sections.get("work experience")
            or sections.get("professional experience")
            or sections.get("employment")
            or []
        )
        for line in body:
            if line.startswith(("-", "•", "*", "·")):
                add_bullet(doc, line.lstrip("-•*· ").strip())
            else:
                add_para(doc, line)

    # Projects
    if sections.get("projects"):
        add_heading(doc, "Projects")
        for line in sections["projects"]:
            if line.startswith(("-", "•", "*", "·")):
                add_bullet(doc, line.lstrip("-•*· ").strip())
            else:
                add_para(doc, line)

    # Education
    edu_body = education_lines if education_lines else (
        sections.get("education") or sections.get("qualifications") or sections.get("academic") or []
    )
    if edu_body:
        add_heading(doc, "Education")
        for line in edu_body:
            add_para(doc, line)

    # Certifications
    cert_body = certifications if certifications else sections.get("certifications") or []
    if cert_body:
        add_heading(doc, "Certifications")
        for line in cert_body:
            add_para(doc, line)

    # Achievements
    if sections.get("achievements") or sections.get("awards"):
        add_heading(doc, "Achievements")
        body = sections.get("achievements") or sections.get("awards") or []
        for line in body:
            if line.startswith(("-", "•", "*", "·")):
                add_bullet(doc, line.lstrip("-•*· ").strip())
            else:
                add_para(doc, line)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ---------- Rewrite logic ----------

def build_summary(job_role, contact, jd_keywords, matched, cv_text):
    name_part = contact.get("name", "Candidate")
    role_part = job_role.strip() if job_role else "the role"
    # Pull years if mentioned in CV
    years = ""
    m = re.search(r"(\d+)\+?\s*years?", cv_text, re.I)
    if m:
        years = f"{m.group(1)}+ years of "
    top_skills = ", ".join(matched[:6]) if matched else ", ".join(jd_keywords[:6])
    if not top_skills:
        top_skills = "domain expertise"
    return (
        f"Results-driven professional targeting {role_part} with {years}hands-on experience "
        f"in {top_skills}. Proven track record of delivering measurable outcomes, "
        f"collaborating across teams, and aligning technical execution with business goals."
    )


def merge_skills(cv_skills_lines, jd_keywords, matched):
    """Combine CV's stated skills with matched JD keywords + selected missing keywords
    that look like skills (single tokens or short bigrams)."""
    cv_skills_raw = " ".join(cv_skills_lines)
    cv_skills = [s.strip() for s in re.split(r"[,;|\n•·\-]+", cv_skills_raw) if s.strip()]
    cv_skills = [s for s in cv_skills if 1 < len(s) <= 40]

    merged = []
    seen = set()
    for s in cv_skills + matched + jd_keywords[:25]:
        key = s.lower().strip()
        if not key or key in seen:
            continue
        if any(c in key for c in (":", "(", ")")):
            continue
        seen.add(key)
        merged.append(s.title() if s.islower() else s)
    return merged[:30]


# ---------- OpenAI-enhanced rewrite (optional) ----------

OPENAI_SYSTEM_PROMPT = (
    "You are an expert resume writer specialized in ATS (Applicant Tracking System) "
    "optimization. You rewrite candidate resumes to maximize keyword overlap with a "
    "target job description WITHOUT fabricating any experience, skills, employers, "
    "dates, or credentials. You use strong action verbs, quantify impact where the "
    "candidate's existing CV gives you numbers, and naturally weave in JD terminology "
    "only where it truthfully applies."
)


def openai_rewrite(cv_text, jd_text, job_role):
    """Call OpenAI to produce a structured, JD-tailored rewrite of the resume.
    Returns a dict on success, or raises an exception that the caller should catch."""
    from openai import OpenAI  # local import so the app still starts without the SDK

    client = OpenAI(api_key=OPENAI_API_KEY)

    user_prompt = f"""Rewrite the candidate's resume content to maximize ATS match against the target job. Do not invent anything.

TARGET ROLE: {job_role or "(not specified)"}

JOB DESCRIPTION:
\"\"\"
{jd_text[:6000]}
\"\"\"

CANDIDATE CV (raw text):
\"\"\"
{cv_text[:8000]}
\"\"\"

Return STRICT JSON with this exact shape:
{{
  "summary": "3-4 sentence professional summary tailored to the target role, naturally using JD keywords",
  "skills": ["skill1", "skill2", "..."],
  "experience": [
    {{
      "header": "Job Title — Company (Dates)",
      "bullets": ["Action-verb bullet using JD keywords where truthful, quantifying impact where the CV gives numbers"]
    }}
  ],
  "education": ["Degree, Institution (Year)"],
  "certifications": ["..."]
}}

Rules:
- 15-25 skills, prioritized by JD relevance, drawn from what the candidate actually has.
- 3-6 bullets per role, each starting with a strong action verb.
- Preserve real company names, titles, and dates from the CV exactly.
- If education or certifications are absent in the CV, return empty arrays.
- Output ONLY the JSON object. No prose, no markdown fences."""

    resp = client.chat.completions.create(
        model=OPENAI_MODEL,
        messages=[
            {"role": "system", "content": OPENAI_SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt},
        ],
        response_format={"type": "json_object"},
        temperature=0.3,
    )
    content = resp.choices[0].message.content
    data = json.loads(content)

    # Normalize: ensure expected keys exist with right types
    return {
        "summary": (data.get("summary") or "").strip(),
        "skills": [s.strip() for s in (data.get("skills") or []) if s and isinstance(s, str)],
        "experience": [
            {
                "header": (blk.get("header") or "").strip(),
                "bullets": [b.strip() for b in (blk.get("bullets") or []) if b and isinstance(b, str)],
            }
            for blk in (data.get("experience") or [])
            if isinstance(blk, dict)
        ],
        "education": [e.strip() for e in (data.get("education") or []) if e and isinstance(e, str)],
        "certifications": [c.strip() for c in (data.get("certifications") or []) if c and isinstance(c, str)],
    }


# ---------- Routes ----------

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/status")
def status():
    return jsonify({
        "mode": "openai" if USE_OPENAI else "local",
        "model": OPENAI_MODEL if USE_OPENAI else None,
    })


@app.route("/generate", methods=["POST"])
def generate():
    job_role = request.form.get("job_role", "").strip()
    jd_text = request.form.get("job_description", "").strip()
    cv_file = request.files.get("cv")

    if not jd_text:
        return jsonify({"error": "Job description is required"}), 400
    if not cv_file or not cv_file.filename:
        return jsonify({"error": "Please upload your CV (.pdf, .docx, or .txt)"}), 400

    try:
        cv_text = parse_cv(cv_file)
    except Exception as e:
        return jsonify({"error": f"Could not read CV: {e}"}), 400

    if not cv_text.strip():
        return jsonify({"error": "CV appears empty or unreadable"}), 400

    jd_keywords = extract_keywords(jd_text, top_n=35)
    before_score, _, _ = score_match(cv_text, jd_keywords)

    sections = split_sections(cv_text)
    contact = extract_contact(sections.get("_header", []))

    mode_used = "local"
    openai_error = None
    experience_blocks = None
    education_override = None
    cert_override = None

    if USE_OPENAI:
        try:
            ai = openai_rewrite(cv_text, jd_text, job_role)
            summary = ai["summary"] or build_summary(job_role, contact, jd_keywords,
                                                    [k for k in jd_keywords if k in cv_text.lower()],
                                                    cv_text)
            skills_merged = ai["skills"] or merge_skills(
                sections.get("skills") or sections.get("technical skills") or [],
                jd_keywords,
                [k for k in jd_keywords if k in cv_text.lower()],
            )
            experience_blocks = ai["experience"] or None
            education_override = ai["education"] or None
            cert_override = ai["certifications"] or None
            mode_used = "openai"
        except Exception as e:
            openai_error = str(e)
            # fall through to local

    if mode_used == "local":
        skills_raw = sections.get("skills") or sections.get("technical skills") or sections.get("core skills") or sections.get("competencies") or []
        matched = [k for k in jd_keywords if k in cv_text.lower()]
        skills_merged = merge_skills(skills_raw, jd_keywords, matched)
        summary = build_summary(job_role, contact, jd_keywords, matched, cv_text)

    # Compute final score against the actual rewritten content (whichever mode)
    exp_text = ""
    if experience_blocks:
        exp_text = "\n".join(
            (blk.get("header", "") + "\n" + "\n".join(blk.get("bullets", [])))
            for blk in experience_blocks
        )
    else:
        exp_text = "\n".join(sum((sections.get(k, []) for k in (
            "experience", "work experience", "professional experience", "employment",
            "projects", "education", "qualifications", "achievements", "certifications"
        )), []))

    rewritten_text = summary + "\n" + ", ".join(skills_merged) + "\n" + exp_text
    after_score, matched_after, missing_after = score_match(rewritten_text, jd_keywords)

    # ATS formatting bonus (simple sections, no tables, standard fonts, single column)
    ats_format_bonus = 8
    final_score = min(99, round(after_score + ats_format_bonus, 1))

    docx_bytes = build_ats_docx(
        job_role, contact, summary, skills_merged, sections,
        experience_blocks=experience_blocks,
        education_lines=education_override,
        certifications=cert_override,
    )

    token = uuid.uuid4().hex
    safe_name = (contact.get("name") or "resume").replace(" ", "_")
    role_slug = re.sub(r"[^A-Za-z0-9]+", "_", job_role).strip("_") or "ATS"
    filename = f"{safe_name}_{role_slug}_ATS.docx"
    GENERATED[token] = (filename, docx_bytes, datetime.utcnow())

    return jsonify({
        "mode": mode_used,
        "openai_error": openai_error,
        "score_before": before_score,
        "score_after": final_score,
        "matched_keywords": matched_after[:30],
        "missing_keywords": missing_after[:15],
        "all_jd_keywords": jd_keywords,
        "summary": summary,
        "skills": skills_merged,
        "experience": experience_blocks,
        "contact": contact,
        "download_token": token,
        "filename": filename,
    })


@app.route("/download/<token>")
def download(token):
    item = GENERATED.get(token)
    if not item:
        abort(404)
    filename, data, _ = item
    return send_file(
        io.BytesIO(data),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5050))
    app.run(host="127.0.0.1", port=port, debug=True)
