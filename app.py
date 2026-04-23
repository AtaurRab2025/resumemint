import io
import json
import os
import re
import tempfile
from base64 import b64encode
from datetime import UTC, datetime
from pathlib import Path

import pdfplumber
import requests
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from dotenv import load_dotenv
from flask import (
    Flask,
    flash,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from openai import OpenAI
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename


BASE_DIR = Path(__file__).resolve().parent
USERS_PATH = BASE_DIR / "users.json"
RESUME_TEMPLATE_PATH = BASE_DIR / "resume_master_template.docx"
UPLOAD_EXTENSIONS = {".pdf", ".docx", ".doc", ".png", ".jpg", ".jpeg", ".webp"}
MAX_UPLOAD_SIZE = 10 * 1024 * 1024

load_dotenv()

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("FLASK_SECRET_KEY", "change-me-in-production")
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_SIZE


def init_user_store():
    if not USERS_PATH.exists():
        USERS_PATH.write_text("[]", encoding="utf-8")


def load_users():
    init_user_store()
    return json.loads(USERS_PATH.read_text(encoding="utf-8"))


def save_users(users):
    USERS_PATH.write_text(json.dumps(users, indent=2), encoding="utf-8")


def find_user_by_email(email):
    for user in load_users():
        if user["email"] == email:
            return user
    return None


def get_openai_client():
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        return None
    return OpenAI(api_key=api_key)


def get_ai_provider():
    return os.getenv("AI_PROVIDER", "openai").strip().lower()


def ask_ollama(system_prompt, user_prompt):
    model = os.getenv("OLLAMA_MODEL", "llama3.2")
    base_url = os.getenv("OLLAMA_BASE_URL", "http://127.0.0.1:11434").rstrip("/")
    response = requests.post(
        f"{base_url}/api/chat",
        json={
            "model": model,
            "stream": False,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
        },
        timeout=180,
    )
    response.raise_for_status()
    data = response.json()
    return clean_text(data.get("message", {}).get("content", ""))


def allowed_file(filename):
    return Path(filename).suffix.lower() in UPLOAD_EXTENSIONS


def clean_text(value):
    value = re.sub(r"\r\n?", "\n", value or "")
    # Strip XML-invalid control characters that sometimes appear in PDF extraction.
    value = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]", "", value)
    value = re.sub(r"\n{3,}", "\n\n", value)
    return value.strip()


def xml_safe_text(value):
    return clean_text(value).replace("\uFFFE", "").replace("\uFEFF", "")


def extract_text_from_docx(file_path):
    doc = Document(file_path)
    paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    return "\n".join(paragraphs)


def rebuild_pdf_lines(words, y_tolerance=3):
    if not words:
        return []

    rows = []
    current = []
    current_top = None

    for word in sorted(words, key=lambda item: (item["top"], item["x0"])):
        if current_top is None or abs(word["top"] - current_top) <= y_tolerance:
            current.append(word)
            current_top = word["top"] if current_top is None else min(current_top, word["top"])
        else:
            rows.append(current)
            current = [word]
            current_top = word["top"]

    if current:
        rows.append(current)

    lines = []
    for row in rows:
        row = sorted(row, key=lambda item: item["x0"])
        parts = [clean_text(word["text"]) for word in row if clean_text(word["text"])]
        if parts:
            lines.append(" ".join(parts))
    return lines


def extract_text_from_pdf_page(page):
    words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
    if not words:
        return ""

    rounded_x = sorted(set(round(word["x0"] / 10) * 10 for word in words))
    gaps = [(rounded_x[i + 1] - rounded_x[i], rounded_x[i], rounded_x[i + 1]) for i in range(len(rounded_x) - 1)]
    large_gap = max(gaps, default=(0, 0, 0), key=lambda item: item[0])

    if large_gap[0] >= 60:
        split_x = (large_gap[1] + large_gap[2]) / 2
        left_words = [word for word in words if word["x0"] < split_x]
        right_words = [word for word in words if word["x0"] >= split_x]
        if left_words and right_words:
            left_lines = rebuild_pdf_lines(left_words)
            right_lines = rebuild_pdf_lines(right_words)
            return "\n".join(left_lines + [""] + right_lines)

    return "\n".join(rebuild_pdf_lines(words))


def extract_text_from_pdf(file_path):
    content = []
    with pdfplumber.open(file_path) as pdf:
        for page in pdf.pages:
            text = extract_text_from_pdf_page(page)
            if text.strip():
                content.append(text.strip())
    return "\n".join(content)


def read_upload_bytes(upload):
    upload.stream.seek(0)
    data = upload.read()
    upload.stream.seek(0)
    return data


def extract_text_with_ai(filename, file_bytes, purpose):
    if get_ai_provider() == "ollama":
        raise RuntimeError(
            "Image and scanned-file extraction is not available in local Ollama mode yet. "
            "Please upload a text PDF or .docx file."
        )

    client = get_openai_client()
    if not client:
        raise RuntimeError("OPENAI_API_KEY is not configured.")

    prompt = (
        f"Extract all readable resume or job description text from this file for {purpose}. "
        "Return plain text only. Preserve headings, bullet structure, dates, company names, "
        "education, certifications, contact details, and measurable achievements when present. "
        "Do not summarize."
    )

    response = client.responses.create(
        model=os.getenv("OPENAI_MODEL", "gpt-4.1-mini"),
        input=[
            {
                "role": "user",
                "content": [
                    {"type": "input_text", "text": prompt},
                    {
                        "type": "input_file",
                        "filename": filename,
                        "file_data": b64encode(file_bytes).decode("utf-8"),
                    },
                ],
            }
        ],
    )
    return clean_text(response.output_text)


def extract_text_from_upload(upload, purpose):
    filename = secure_filename(upload.filename or "")
    suffix = Path(filename).suffix.lower()
    if not filename or not allowed_file(filename):
        raise ValueError("Please upload a supported file: PDF, Word, or image.")

    file_bytes = read_upload_bytes(upload)

    if suffix == ".pdf":
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
            tmp.write(file_bytes)
            tmp_path = Path(tmp.name)
        try:
            text = extract_text_from_pdf(tmp_path)
        finally:
            tmp_path.unlink(missing_ok=True)
        if text.strip():
            return clean_text(text)

    if suffix in {".docx", ".doc"} and suffix == ".docx":
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
            tmp.write(file_bytes)
            tmp_path = Path(tmp.name)
        try:
            text = extract_text_from_docx(tmp_path)
        finally:
            tmp_path.unlink(missing_ok=True)
        if text.strip():
            return clean_text(text)

    return extract_text_with_ai(filename, file_bytes, purpose)


def ask_ai(system_prompt, user_prompt):
    if get_ai_provider() == "ollama":
        return ask_ollama(system_prompt, user_prompt)

    client = get_openai_client()
    if not client:
        raise RuntimeError("OPENAI_API_KEY is not configured.")

    response = client.responses.create(
        model=os.getenv("OPENAI_MODEL", "gpt-4.1"),
        input=[
            {"role": "system", "content": [{"type": "input_text", "text": system_prompt}]},
            {"role": "user", "content": [{"type": "input_text", "text": user_prompt}]},
        ],
    )
    return clean_text(response.output_text)


def parse_sections_from_ats_text(text):
    section_names = [
        "Full Name",
        "Contact Information",
        "Professional Summary",
        "Core Skills",
        "Professional Experience",
        "Education",
        "Certifications",
        "Projects",
        "Awards",
        "Additional Information",
    ]
    sections = []
    for name in section_names:
        pattern = rf"{re.escape(name)}\s*:\s*(.*?)(?=\n[A-Z][A-Za-z /&]+:|\Z)"
        match = re.search(pattern, text, re.S)
        if match and match.group(1).strip():
            sections.append((name, clean_text(match.group(1))))
    if not sections:
        sections.append(("Resume Content", text))
    return sections


def build_ats_resume_prompt(resume_text):
    return f"""
Convert the following messy resume into a premium ATS-friendly resume.

Rules:
- Keep the candidate factually accurate. Do not invent employers, dates, degrees, or achievements.
- Reorganize into this structure when information exists:
  Full Name
  Contact Information
  Professional Summary
  Core Skills
  Professional Experience
  Education
  Certifications
  Projects
  Awards
  Additional Information
- Use concise achievement-driven bullets.
- Keep formatting ATS-safe and plain.
- Return in this exact plain-text shape:
  Full Name: ...
  Contact Information: ...
  Professional Summary: ...
  Core Skills: ...
  Professional Experience: ...
  Education: ...
  Certifications: ...
  Projects: ...
  Awards: ...
  Additional Information: ...
- If a section is unavailable, write "Not provided".

Resume:
{resume_text}
""".strip()


def build_master_template_prompt(resume_text, job_description=""):
    jd_block = f"\nJob Description:\n{job_description}\n" if job_description.strip() else ""
    return f"""
Convert the resume below into structured JSON for a fixed premium resume template.

Return JSON only. No markdown. No code fences.

Use this schema exactly:
{{
  "full_name": "string",
  "location": "string",
  "professional_summary": ["bullet 1", "bullet 2", "bullet 3"],
  "core_competencies": ["skill 1", "skill 2"],
  "experiences": [
    {{
      "company_line": "Company, Location (Dates)",
      "role_line": "Job Title",
      "bullets": ["achievement 1", "achievement 2", "achievement 3"]
    }}
  ],
  "technical_summary": [
    {{"label": "Languages", "value": "Java, Python"}}
  ],
  "education_certifications": [
    "Degree or certification line 1",
    "Line 2"
  ]
}}

Rules:
- Keep all facts accurate to the resume.
- Do not invent employers, dates, degrees, or certifications.
- Rewrite wording professionally when needed.
- Keep the same candidate identity and career history.
- If some data is missing, use empty arrays or an empty string.
- `full_name` should be the candidate's real name from the resume.
- `location` should be short, like city/state or city/country when available.
- `professional_summary` should usually have 3 bullet points.
- `experiences` should be listed newest to oldest.
- `technical_summary` should group tools and skills into labeled lines when possible.
- If a job description is provided, tailor the professional summary and experience bullets toward that role while staying truthful to the resume.
- Emphasize the strongest matching skills, domain knowledge, tools, and business impact for the target job.

Resume:
{resume_text}
{jd_block}
""".strip()


def split_name_and_location(header_text):
    lines = [line.strip() for line in header_text.splitlines() if line.strip()]
    if not lines:
        return "Candidate Name", ""
    if len(lines) == 1:
        return lines[0], ""
    return lines[0], lines[1]


def collect_section_lines(resume_text):
    lines = [line.strip() for line in resume_text.splitlines()]
    sections = {"header": []}
    current = "header"
    section_names = {
        "professional summary": "professional_summary",
        "summary professional": "professional_summary",
        "professional experience": "professional_experience",
        "work experience": "professional_experience",
        "experience": "professional_experience",
        "technical summary": "technical_summary",
        "technical skills": "technical_summary",
        "tools and technologies": "technical_summary",
        "tools & technologies": "technical_summary",
        "education, coursework and certification": "education_certifications",
        "education & certification": "education_certifications",
        "education details": "education_certifications",
        "education": "education_certifications",
        "certifications": "education_certifications",
    }

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            continue
        normalized = re.sub(r"\s+", " ", line.lower()).strip(": ")
        if normalized in section_names:
            current = section_names[normalized]
            sections.setdefault(current, [])
            continue
        sections.setdefault(current, []).append(line)
    return sections


def looks_like_contact_line(text):
    lowered = text.lower()
    return (
        "@" in text
        or "|" in text
        or "linkedin" in lowered
        or "portfolio" in lowered
        or "medium" in lowered
        or re.search(r"\(\d{3}\)", text) is not None
    )


def sentence_bullets(text_lines, limit=None):
    text = " ".join(line.strip() for line in text_lines if line.strip())
    parts = [part.strip() for part in re.split(r"(?<=[.!?])\s+", text) if part.strip()]
    bullets = []
    for part in parts:
        cleaned = part.lstrip("- ").strip()
        if cleaned:
            bullets.append(cleaned)
        if limit is not None and len(bullets) >= limit:
            break
    return bullets


def lines_before_heading(text, heading):
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    collected = []
    for line in lines:
        if line.lower() == heading.lower():
            break
        collected.append(line)
    return collected


def extract_fallback_summary_lines(resume_text):
    lines = lines_before_heading(resume_text, "Work experience")
    if not lines:
        return []

    stop_headings = {
        "education",
        "software",
        "skills",
        "certifications",
        "news & editorial experience",
    }
    cleaned = []
    for line in lines:
        lowered = line.lower().strip(":")
        if lowered in stop_headings:
            break
        if "@" in line or "http" in lowered or re.search(r"\d{5,}", line):
            continue
        if any("\ue000" <= ch <= "\uf8ff" for ch in line):
            continue
        if lowered in {"harsh v singh", "brand managercustomer success", "managersenior digital marketer"}:
            continue
        if lowered in {"ahmedabad", "vadodara"}:
            continue
        cleaned.append(line)
    return cleaned


def extract_fallback_education_lines(resume_text):
    lines = [line.strip() for line in resume_text.splitlines() if line.strip()]
    collected = []
    in_education = False
    for line in lines:
        lowered = line.lower().strip(":")
        if lowered == "education":
            in_education = True
            continue
        if in_education and lowered in {"software", "skills", "work experience"}:
            break
        if in_education:
            collected.append(line)
    return collected


def extract_fallback_technical_lines(resume_text):
    lines = [line.strip() for line in resume_text.splitlines() if line.strip()]
    collected = []
    current = None
    for line in lines:
        lowered = line.lower().strip(":")
        if lowered in {"skills", "software"}:
            current = lowered
            continue
        if current and lowered in {"certifications", "work experience", "news & editorial experience"}:
            current = None
        if current:
            collected.append(line)
    return collected


def extract_header_summary_and_expertise(header_lines):
    summary_lines = []
    expertise_lines = []
    mode = None
    for line in header_lines:
        clean = line.strip()
        lowered = clean.lower().rstrip(":")
        if looks_like_contact_line(clean):
            continue
        if lowered == "summary":
            mode = "summary"
            continue
        if lowered == "expertise":
            mode = "expertise"
            continue
        if mode == "summary":
            summary_lines.append(clean)
        elif mode == "expertise":
            expertise_lines.append(clean)
    return summary_lines, expertise_lines


def infer_location_from_experience_line(company_line):
    if not company_line:
        return ""
    if "remote" in company_line.lower():
        return "Remote"
    if "(" in company_line and ")" in company_line:
        without_dates = re.sub(r"\s*\([^)]*\)\s*$", "", company_line).strip()
        if without_dates.lower().endswith("(remote)"):
            return "Remote"
        if "," in without_dates:
            parts = [part.strip() for part in without_dates.split(",")]
            if len(parts) >= 2:
                return ", ".join(parts[1:]).strip()
    match = re.search(r"-\s*(.+?)\s+(?:[A-Z][a-z]{2,9}\s+\d{4}\s*[–-]\s*(?:Present|[A-Z][a-z]{2,9}\s+\d{4}))$", company_line)
    if match:
        return match.group(1).strip(" ,\t")
    match = re.search(r"-\s*([^()]+?)(?:\(|$)", company_line)
    if match:
        return match.group(1).strip(" ,\t")
    if "," in company_line:
        parts = [part.strip() for part in company_line.split(",")]
        if len(parts) >= 2:
            return ", ".join(parts[1:3]).strip()
    return ""


def expand_month_names(text):
    replacements = {
        "Jan": "January",
        "Feb": "February",
        "Mar": "March",
        "Apr": "April",
        "Jun": "June",
        "Jul": "July",
        "Aug": "August",
        "Sep": "September",
        "Sept": "September",
        "Oct": "October",
        "Nov": "November",
        "Dec": "December",
    }
    for short, full in replacements.items():
        text = re.sub(rf"\b{short}\b", full, text)
    text = re.sub(
        r"\b(January|February|March|April|May|June|July|August|September|October|November|December)(\d{4})\b",
        r"\1 \2",
        text,
    )
    return text


def normalize_location_text(text):
    text = text.replace("\t", " ")
    text = text.replace("?", ", ")
    text = text.replace("–", ", ").replace("—", ", ").replace(" - ", ", ")
    text = re.sub(r"\s+\?\s+", ", ", text)
    text = re.sub(r"\s*,\s*", ", ", text)
    text = re.sub(r"\s{2,}", " ", text)
    return text.strip(" ,\t")


def normalize_date_range_text(text):
    text = text.replace("\t", " ")
    text = text.replace("?", " to ")
    text = text.replace("–", " to ").replace("—", " to ").replace("-", " to ")
    text = re.sub(r"\s+\?\s+", " to ", text)
    text = re.sub(r"\s+to\s+", " to ", text)
    text = re.sub(r"\bto\s+to\b", "to", text)
    text = re.sub(r"([A-Za-z])(\d{4})", r"\1 \2", text)
    text = re.sub(r"(\d{4})([A-Za-z])", r"\1 \2", text)
    text = expand_month_names(text)
    return text.strip()


def normalize_experience_entry(experience):
    company_line = (experience.get("company_line") or "").strip()
    role_line = (experience.get("role_line") or "").strip()
    bullets = [bullet.strip() for bullet in experience.get("bullets", []) if bullet.strip()]

    company_line, role_line = split_role_company_date_pattern(company_line, role_line)

    match = re.match(
        r"^(?P<title>.+?)\s*-\s*(?P<company>.+?)\s+(?P<dates>(?:(?:[A-Z][a-z]{2,9}\s*)?\d{4}\s*[–-]\s*(?:Present|Current|(?:[A-Z][a-z]{2,9}\s*)?\d{4})))$",
        company_line,
    )
    if match:
        title = match.group("title").strip()
        company = normalize_location_text(match.group("company").strip())
        dates = normalize_date_range_text(match.group("dates").strip())
        company_line = f"{company} ({dates})"
        if role_line:
            bullets.insert(0, role_line)
        role_line = title

    generic_match = re.match(r"^(?P<company>.+?)\s*\((?P<dates>[^)]+)\)$", company_line)
    if generic_match:
        company = normalize_location_text(generic_match.group("company").strip())
        dates = normalize_date_range_text(generic_match.group("dates").strip())
        company_line = f"{company} ({dates})"

    trailing_date_match = re.match(
        r"^(?P<company>.+?)\s+(?P<dates>(?:(?:[A-Z][a-z]{2,9}\s*)?\d{4}\s+to\s+(?:Present|(?:[A-Z][a-z]{2,9}\s*)?\d{4})))$",
        normalize_date_range_text(company_line),
    )
    if trailing_date_match:
        company = normalize_location_text(trailing_date_match.group("company").strip())
        dates = normalize_date_range_text(trailing_date_match.group("dates").strip())
        company_line = f"{company} ({dates})"

    title_keywords = r"\b(?:engineer|developer|architect|analyst|consultant|manager|lead|administrator|specialist|intern|owner|writer|recruiter|director|executive|architect)\b"

    if role_line and not re.search(title_keywords, role_line, re.I):
        if bullets and re.search(title_keywords, bullets[0], re.I):
            bullets.insert(0, f"Client: {role_line}")
            role_line = bullets.pop(1) if len(bullets) > 1 else bullets.pop(0)
        elif re.search(title_keywords, company_line, re.I):
            company_line, role_line = role_line, company_line

    if role_line and len(role_line) > 140:
        bullets.insert(0, role_line)
        role_line = ""

    if not role_line and bullets:
        role_line = "Professional Experience"

    return {
        "company_line": company_line,
        "role_line": role_line,
        "bullets": bullets,
    }


def limit_experiences_for_belesti(experiences, max_entries=4):
    trimmed = []
    for experience in experiences[:max_entries]:
        bullets = []
        for bullet in experience.get("bullets", []):
            clean = bullet.strip()
            if not clean:
                continue
            bullets.append(clean)
        trimmed.append(
            {
                "company_line": experience.get("company_line", "").strip(),
                "role_line": experience.get("role_line", "").strip(),
                "bullets": bullets,
            }
        )
    return trimmed


def parse_experiences(experience_lines):
    experiences = []
    current = None
    for line in experience_lines:
        if not line:
            continue
        lowered = line.lower().strip(":")
        if lowered.startswith("project"):
            if current:
                current["bullets"].append(line)
            continue
        if lowered.startswith("roles and responsibilities"):
            continue
        if lowered == "responsibilities":
            continue
        if lowered in {"education/qualification", "education/qualification:", "education details", "education details:"}:
            if current:
                experiences.append(current)
                current = None
            break
        looks_like_company_line = (
            re.search(r"\b(?:present|\d{4})\b", line, re.I)
            or re.search(r"\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec|january|february|march|april|june|july|august|september|october|november|december)\b", line, re.I)
        ) and not line.startswith("-")
        if looks_like_company_line:
            if current:
                experiences.append(current)
            current = {"company_line": line, "role_line": "", "bullets": []}
            continue
        if current and not current["role_line"] and not line.startswith("-"):
            current["role_line"] = line
            continue
        if current:
            bullet = line[2:].strip() if line.startswith("- ") else line
            current["bullets"].append(bullet)
    if current:
        experiences.append(current)
    return experiences[:6]


def split_role_company_date_pattern(company_line, role_line):
    company_line = company_line.replace("\t", " ").strip()
    role_line = role_line.replace("\t", " ").strip()

    if role_line and ("," in role_line or "remote" in role_line.lower()) and re.search(r"\b(?:since|from)\b", company_line, re.I):
        role_match = re.match(
            r"^(?P<role>.+?)\s+(?:Since|From)\s+(?P<dates>.+)$",
            company_line,
            re.I,
        )
        if role_match:
            role = role_match.group("role").strip()
            start = role_match.group("dates").strip()
            if re.search(r"\bto\b|[–-]", start, re.I):
                dates = normalize_date_range_text(start)
            else:
                dates = normalize_date_range_text(f"{start} to Present")
            company = normalize_location_text(role_line)
            return f"{company} ({dates})", role

    match = re.match(
        r"^(?P<role>.+?)\s+(?P<dates>(?:(?:[A-Z][a-z]{2,9}\s*)?\d{4}\s*[–-]\s*(?:Current|Present|(?:[A-Z][a-z]{2,9}\s*)?\d{4})))$",
        company_line,
    )
    if match and role_line:
        role = match.group("role").strip()
        dates = normalize_date_range_text(match.group("dates").strip().replace("Current", "Present"))
        company = normalize_location_text(role_line)
        return f"{company} ({dates})", role

    sanitized = re.sub(r"[^A-Za-z0-9]+", " ", company_line).strip()
    match = re.match(
        r"^(?P<role>.+?)\s+(?P<start_month>[A-Za-z]+)?\s*(?P<start_year>\d{4})\s+(?P<end_month>[A-Za-z]+)?\s*(?P<end_year>\d{4}|Current|Present)$",
        sanitized,
    )
    if match and role_line:
        role = match.group("role").strip()
        start_month = (match.group("start_month") or "").strip()
        start_year = match.group("start_year").strip()
        end_month = (match.group("end_month") or "").strip()
        end_year = match.group("end_year").strip().replace("Current", "Present")
        start = f"{start_month} {start_year}".strip()
        end = end_year if end_year == "Present" and not end_month else f"{end_month} {end_year}".strip()
        dates = normalize_date_range_text(f"{start} to {end}")
        company = normalize_location_text(role_line)
        return f"{company} ({dates})", role

    return company_line, role_line


def parse_technical_summary(lines):
    items = []
    for line in lines:
        lowered = line.strip().lower().rstrip(":")
        if lowered in {"responsibilities", "professional experience", "education details"}:
            continue
        if ":" in line:
            label, value = line.split(":", 1)
            items.append({"label": label.strip(), "value": value.strip()})
        elif line.strip():
            items.append({"label": "Details", "value": line.strip()})
    return items[:12]


def build_template_resume_data_from_text(resume_text, source_filename=""):
    sections = collect_section_lines(resume_text)
    header_lines = [line for line in sections.get("header", []) if line.strip()]
    full_name = header_lines[0] if header_lines else infer_name_from_filename(source_filename)
    location = ""
    if len(header_lines) > 1 and not looks_like_contact_line(header_lines[1]):
        location = header_lines[1]

    header_summary_lines, header_expertise_lines = extract_header_summary_and_expertise(header_lines)

    summary_lines = sections.get("professional_summary", [])
    if not summary_lines and header_summary_lines:
        summary_lines = header_summary_lines
    professional_summary_source = []
    core_competencies = []
    in_area_of_expertise = False
    for line in summary_lines:
        lowered = line.lower().strip()
        if lowered.startswith("core competencies:"):
            skills = line.split(":", 1)[1]
            core_competencies = [item.strip() for item in re.split(r",|;", skills) if item.strip()]
        elif lowered in {"area of expertise", "area of expertise:"}:
            in_area_of_expertise = True
            continue
        elif line.strip().upper() in {"TOOLS AND TECHNOLOGIES", "TECHNICAL SKILLS"}:
            continue
        elif in_area_of_expertise:
            core_competencies.append(line[2:].strip() if line.startswith("- ") else line.strip())
        else:
            professional_summary_source.append(line[2:].strip() if line.startswith("- ") else line)

    if not professional_summary_source:
        professional_summary_source = extract_fallback_summary_lines(resume_text)

    if not core_competencies and header_expertise_lines:
        core_competencies = header_expertise_lines[:]

    experience_lines = sections.get("professional_experience", [])
    education_lines = []
    for i, line in enumerate(experience_lines):
        lowered = line.lower().strip(":")
        if lowered in {"education/qualification", "education/qualification:", "education details", "education details:"}:
            education_lines = [item for item in experience_lines[i + 1 :] if item.strip()]
            experience_lines = experience_lines[:i]
            break

    experiences = parse_experiences(experience_lines)
    if not location and experiences:
        location = infer_location_from_experience_line(experiences[0].get("company_line", ""))

    technical_summary = parse_technical_summary(sections.get("technical_summary", []))
    if not technical_summary:
        technical_summary = parse_technical_summary(extract_fallback_technical_lines(resume_text))
    if not technical_summary and header_expertise_lines:
        technical_summary = [{"label": "Details", "value": line} for line in header_expertise_lines]
    if not core_competencies:
        for item in technical_summary[:4]:
            value = item.get("value", "")
            core_competencies.extend([part.strip() for part in re.split(r",|;", value) if part.strip()])

    return {
        "full_name": full_name,
        "location": location,
        "professional_summary": sentence_bullets(professional_summary_source),
        "core_competencies": core_competencies[:20],
        "experiences": experiences,
        "technical_summary": technical_summary,
        "education_certifications": (sections.get("education_certifications", []) + education_lines + extract_fallback_education_lines(resume_text))[:12],
    }


def build_resume_data(resume_text, job_description="", source_filename=""):
    if not job_description.strip():
        return build_template_resume_data_from_text(resume_text, source_filename=source_filename)

    try:
        ai_text = ask_ai(
            "You are an elite recruiter and resume writer who tailors resumes to job descriptions while staying truthful to the candidate's background.",
            build_master_template_prompt(resume_text, job_description),
        )
        return extract_json_object(ai_text)
    except Exception:
        return build_template_resume_data_from_text(resume_text, source_filename=source_filename)


def normalize_resume_data_for_fixed_layout(resume_data):
    technical_skills = []
    for item in resume_data.get("technical_summary", []):
        label = (item.get("label") or "").strip()
        value = (item.get("value") or "").strip()
        if label and value:
            technical_skills.append(f"{label}: {value}")
        elif value:
            technical_skills.append(value)

    education_stop_words = {
        "software",
        "skills",
        "certifications",
        "zoom",
        "ms teams",
        "ms outlook",
        "ms office",
        "slack",
        "google meet",
        "google chat",
        "jira",
        "clickup",
        "basecamp",
        "awareness",
    }

    normalized_experiences = [normalize_experience_entry(item) for item in resume_data.get("experiences", [])[:8]]

    return {
        "full_name": (resume_data.get("full_name") or "Candidate Name").strip(),
        "location": infer_location_from_experience_line(normalized_experiences[0]["company_line"]) if normalized_experiences else (resume_data.get("location") or "").strip(),
        "professional_summary": [
            line.strip()
            for line in resume_data.get("professional_summary", [])
            if line and line.strip()
        ],
        "experiences": normalized_experiences,
        "technical_skills": technical_skills[:12],
        "education_certifications": [
            line.strip()
            for line in resume_data.get("education_certifications", [])
            if line and line.strip() and line.strip().lower() not in education_stop_words
        ][:12],
    }


def build_summary_prompt(resume_text, job_description):
    return f"""
You are a senior recruiter and resume strategist.

Review the resume and job description below. Explain why this candidate is a strong fit.

Return:
- Exactly 6 bullet points
- Each bullet starts with "- "
- Each bullet must be professional, specific, and persuasive
- Focus on role match, measurable strengths, relevant skills, experience alignment, and business value
- Do not mention missing information unless critical
- Do not add a heading

Resume:
{resume_text}

Job Description:
{job_description}
""".strip()


def build_cover_letter_prompt(resume_text, job_description):
    return f"""
Write a tailored US-style professional cover letter based on the resume and job description below.

Requirements:
- Sound polished and human
- 250 to 350 words
- Show why the candidate is a strong fit for the job
- Reference relevant skills, experience, and likely business impact
- Do not invent facts that are not supported by the resume or job description
- Use a standard US cover letter structure with greeting, body paragraphs, and professional closing
- Return plain text only

Resume:
{resume_text}

Job Description:
{job_description}
""".strip()


def build_job_posting_prompt(job_description):
    return f"""
You are an expert recruiter and LinkedIn hiring copywriter.

Rewrite the following job description into a clean LinkedIn job post.

Requirements:
- Sound professional, concise, and attractive to candidates
- Remove any client name or identifying client references
- Remove pay rate, billing rate, compensation numbers, and salary details
- Keep role title, responsibilities, required skills, and location/work setup when present
- Add a short call to action at the end encouraging candidates to apply
- Do not mention that information was removed
- Return plain text only

Job Description:
{job_description}
""".strip()


def sanitize_filename(name):
    return re.sub(r"[^A-Za-z0-9_-]+", "-", name).strip("-").lower() or "document"


def infer_name_from_filename(filename):
    stem = Path(filename or "").stem
    cleaned = re.sub(r"[_()\-]+", " ", stem)
    tokens = [token for token in cleaned.split() if token]
    stop_words = {
        "resume",
        "us",
        "it",
        "recruiter",
        "yrs",
        "yr",
        "year",
        "years",
        "technical",
        "engineer",
        "developer",
        "architect",
        "analyst",
        "iam",
        "sr",
        "senior",
    }
    name_tokens = []
    for token in tokens:
        if token.lower().strip(".") in stop_words and name_tokens:
            break
        if token.lower().strip(".") in stop_words and not name_tokens:
            continue
        if re.search(r"\d", token):
            break
        name_tokens.append(token.strip("."))
        if len(name_tokens) >= 3:
            break
    return " ".join(name_tokens) if name_tokens else "Candidate Name"


def extract_json_object(text):
    text = text.strip()
    if text.startswith("```"):
        lines = text.splitlines()
        text = "\n".join(line for line in lines if not line.strip().startswith("```")).strip()
    start = text.find("{")
    end = text.rfind("}")
    if start == -1 or end == -1 or end < start:
        raise ValueError("The AI response did not return valid structured data.")
    return json.loads(text[start : end + 1])


def save_docx_upload_to_temp(upload):
    filename = secure_filename(upload.filename or "")
    if Path(filename).suffix.lower() != ".docx":
        raise ValueError("Client format template must be a .docx file.")
    file_bytes = read_upload_bytes(upload)
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
        tmp.write(file_bytes)
        return Path(tmp.name)


def extract_template_profile(template_path):
    doc = Document(template_path)
    profile = {
        "header_style": "Normal",
        "heading_style": "Normal",
        "bullet_style": "List Paragraph",
        "body_style": "Normal",
        "font_name": "Calibri",
        "name_size": 14,
        "body_size": 12,
    }

    non_empty = [p for p in doc.paragraphs if p.text.strip()]
    if non_empty:
        profile["header_style"] = non_empty[0].style.name
        first_runs = [run for run in non_empty[0].runs if run.text.strip()]
        if first_runs:
            first_run = first_runs[0]
            if first_run.font.name:
                profile["font_name"] = first_run.font.name
            if first_run.font.size:
                profile["name_size"] = int(first_run.font.size.pt)

    for para in non_empty:
        text = para.text.strip().lower().rstrip(":")
        if text in {"professional summary", "professional experience", "technical summary", "technical skills", "education, coursework and certification", "education & certification"}:
            profile["heading_style"] = para.style.name
            runs = [run for run in para.runs if run.text.strip()]
            if runs and runs[0].font.size:
                profile["body_size"] = int(runs[0].font.size.pt)
            if runs and runs[0].font.name:
                profile["font_name"] = runs[0].font.name
            break

    for para in non_empty:
        if para.style.name.lower().startswith("list"):
            profile["bullet_style"] = para.style.name
            break

    for para in non_empty[1:]:
        text = para.text.strip().lower().rstrip(":")
        if text not in {"professional summary", "professional experience", "technical summary", "technical skills", "education, coursework and certification", "education & certification"}:
            profile["body_style"] = para.style.name
            runs = [run for run in para.runs if run.text.strip()]
            if runs and runs[0].font.size:
                profile["body_size"] = int(runs[0].font.size.pt)
            if runs and runs[0].font.name:
                profile["font_name"] = runs[0].font.name
            break

    return profile


def clear_document_body(doc):
    body = doc.element.body
    for child in list(body):
        if child.tag.endswith("sectPr"):
            continue
        body.remove(child)


def add_styled_paragraph(doc, text="", style="Normal"):
    paragraph = doc.add_paragraph(style=style)
    if text:
        paragraph.add_run(text)
    return paragraph


def format_run(run, *, font_name="Calibri", font_size=12, bold=False):
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.bold = bold


def build_formatted_paragraph(
    doc,
    text="",
    *,
    style="Normal",
    font_name="Calibri",
    font_size=12,
    bold=False,
    alignment=None,
):
    paragraph = doc.add_paragraph(style=style)
    if alignment is not None:
        paragraph.alignment = alignment
    if text:
        run = paragraph.add_run(text)
        format_run(run, font_name=font_name, font_size=font_size, bold=bold)
    return paragraph


def build_bullet_paragraph(
    doc,
    text,
    *,
    font_name="Calibri",
    font_size=12,
):
    style_name = "List Paragraph" if "List Paragraph" in doc.styles else "Normal"
    paragraph = doc.add_paragraph(style=style_name)
    paragraph.paragraph_format.left_indent = Inches(0.18)
    paragraph.paragraph_format.first_line_indent = Inches(-0.18)
    run = paragraph.add_run(f"•\t{text}")
    format_run(run, font_name=font_name, font_size=font_size, bold=False)
    return paragraph


def build_company_line_paragraph(doc, company_line, *, style="Normal", font_name="Calibri", font_size=12):
    paragraph = doc.add_paragraph(style=style)
    if not company_line:
        return paragraph

    if "," in company_line:
        company_name, remainder = company_line.split(",", 1)
        run = paragraph.add_run(company_name)
        format_run(run, font_name=font_name, font_size=font_size, bold=True)
        run = paragraph.add_run("," + remainder)
        format_run(run, font_name=font_name, font_size=font_size, bold=False)
    else:
        run = paragraph.add_run(company_line)
        format_run(run, font_name=font_name, font_size=font_size, bold=True)
    return paragraph


def build_template_resume_docx(resume_data, template_path=None):
    template_path = template_path or RESUME_TEMPLATE_PATH
    if not Path(template_path).exists():
        raise FileNotFoundError("Resume template file is missing.")

    profile = extract_template_profile(template_path)
    doc = Document(template_path)
    clear_document_body(doc)
    if "Normal" in doc.styles:
        doc.styles["Normal"].font.name = profile["font_name"]
        doc.styles["Normal"].font.size = Pt(profile["body_size"])
    if profile["heading_style"] in doc.styles:
        doc.styles[profile["heading_style"]].font.name = profile["font_name"]
        doc.styles[profile["heading_style"]].font.size = Pt(profile["body_size"])
    if profile["bullet_style"] in doc.styles:
        doc.styles[profile["bullet_style"]].font.name = profile["font_name"]
        doc.styles[profile["bullet_style"]].font.size = Pt(profile["body_size"])

    fixed = normalize_resume_data_for_fixed_layout(resume_data)
    fixed["experiences"] = limit_experiences_for_belesti(fixed["experiences"], max_entries=len(fixed["experiences"]) or 0)
    name_line = xml_safe_text(fixed["full_name"])
    location_line = xml_safe_text(fixed["location"])
    header = build_formatted_paragraph(
        doc,
        style=profile["header_style"],
        font_name=profile["font_name"],
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
    )
    name_run = header.add_run(name_line)
    format_run(name_run, font_name=profile["font_name"], font_size=profile["name_size"], bold=True)
    if location_line:
        location_run = header.add_run("\n" + location_line)
        format_run(location_run, font_name=profile["font_name"], font_size=profile["body_size"], bold=False)

    build_formatted_paragraph(doc, style=profile["body_style"], font_name=profile["font_name"], font_size=profile["body_size"])
    build_formatted_paragraph(
        doc,
        "Professional Summary",
        style="No Spacing" if "No Spacing" in doc.styles else profile["heading_style"],
        font_name=profile["font_name"],
        font_size=profile["body_size"],
        bold=True,
    )
    for bullet in fixed["professional_summary"]:
        build_bullet_paragraph(
            doc,
            xml_safe_text(bullet.strip()),
            font_name=profile["font_name"],
            font_size=profile["body_size"],
        )
    if resume_data.get("core_competencies"):
        build_bullet_paragraph(
            doc,
            xml_safe_text("Core Competencies: " + ", ".join(resume_data.get("core_competencies", [])[:16])),
            font_name=profile["font_name"],
            font_size=profile["body_size"],
        )

    build_formatted_paragraph(doc, style=profile["body_style"], font_name=profile["font_name"], font_size=profile["body_size"])
    build_formatted_paragraph(
        doc,
        "Professional Experience",
        style="Normal",
        font_name=profile["font_name"],
        font_size=profile["body_size"],
        bold=True,
    )
    build_formatted_paragraph(doc, style=profile["body_style"], font_name=profile["font_name"], font_size=profile["body_size"])

    for experience in fixed["experiences"]:
        company_line = (experience.get("company_line") or "").strip()
        role_line = (experience.get("role_line") or "").strip()
        if company_line:
            build_company_line_paragraph(
                doc,
                xml_safe_text(company_line),
                style="Normal",
                font_name=profile["font_name"],
                font_size=profile["body_size"],
            )
        if role_line:
            build_formatted_paragraph(
                doc,
                xml_safe_text(role_line),
                style="Normal",
                font_name=profile["font_name"],
                font_size=profile["body_size"],
                bold=False,
            )
        build_formatted_paragraph(doc, style=profile["body_style"], font_name=profile["font_name"], font_size=profile["body_size"])
        for bullet in experience.get("bullets", []):
            if bullet.strip():
                build_bullet_paragraph(
                    doc,
                    xml_safe_text(bullet.strip()),
                    font_name=profile["font_name"],
                    font_size=profile["body_size"],
                )
        build_formatted_paragraph(doc, style=profile["body_style"], font_name=profile["font_name"], font_size=profile["body_size"])

    build_formatted_paragraph(
        doc,
        "Technical Summary",
        style="Normal",
        font_name=profile["font_name"],
        font_size=profile["body_size"],
        bold=True,
    )
    for line in fixed["technical_skills"]:
        build_formatted_paragraph(
            doc,
            xml_safe_text(line),
            style="Normal",
            font_name=profile["font_name"],
            font_size=profile["body_size"],
            bold=False,
        )

    build_formatted_paragraph(doc, style=profile["body_style"], font_name=profile["font_name"], font_size=profile["body_size"])
    build_formatted_paragraph(
        doc,
        "Education, Coursework and Certification",
        style="Normal",
        font_name=profile["font_name"],
        font_size=profile["body_size"],
        bold=True,
    )
    for line in fixed["education_certifications"]:
        clean_line = line.strip()
        if clean_line:
            build_formatted_paragraph(
                doc,
                xml_safe_text(clean_line),
                style="Normal",
                font_name=profile["font_name"],
                font_size=profile["body_size"],
                bold=False,
            )

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def format_candidate_resume_filename(full_name):
    words = re.findall(r"[A-Za-z]+", full_name or "")
    if not words:
        return "Candidate_Resume"
    if len(words) == 1:
        return f"{words[0]}_Resume"
    return f"{words[0]}_{words[-1]}_Resume"


def render_belesti_resume_text(resume_data):
    fixed = normalize_resume_data_for_fixed_layout(resume_data)
    fixed["experiences"] = limit_experiences_for_belesti(fixed["experiences"], max_entries=len(fixed["experiences"]) or 0)
    lines = [fixed["full_name"]]
    if fixed["location"]:
        lines.append(fixed["location"])
    lines.extend(["", "Professional Summary"])
    for bullet in fixed["professional_summary"]:
        lines.append(f"- {bullet}")
    if resume_data.get("core_competencies"):
        lines.append("- Core Competencies: " + ", ".join(resume_data.get("core_competencies", [])[:16]))

    lines.extend(["", "Professional Experience"])
    for experience in fixed["experiences"]:
        if experience.get("company_line"):
            lines.append(experience["company_line"])
        if experience.get("role_line"):
            lines.append(experience["role_line"])
        for bullet in experience.get("bullets", []):
            lines.append(f"- {bullet}")
        lines.append("")

    lines.append("Technical Summary")
    for item in fixed["technical_skills"]:
        lines.append(item)

    lines.extend(["", "Education, Coursework and Certification"])
    for item in fixed["education_certifications"]:
        lines.append(item)

    return clean_text("\n".join(lines))


def estimate_resume_pages(resume_data):
    text = render_belesti_resume_text(resume_data)
    words = len(re.findall(r"\S+", text))
    lines = len([line for line in text.splitlines() if line.strip()])
    # Conservative heuristic for a dense 12pt Word resume.
    return max((words + 449) // 450, (lines + 44) // 45)


def trim_resume_to_four_pages_data(resume_data):
    trimmed = json.loads(json.dumps(resume_data))
    experiences = trimmed.get("experiences", [])
    if len(experiences) <= 1:
        return trimmed

    if estimate_resume_pages(trimmed) <= 4:
        return trimmed

    # Keep the most recent role intact, strip responsibilities from older roles.
    for experience in experiences[1:]:
        experience["bullets"] = []

    return trimmed


def build_simple_pdf(title, body_text):
    lines = []
    for raw_line in body_text.splitlines():
        line = raw_line.strip()
        if not line:
            lines.append(" ")
            continue
        while len(line) > 90:
            split_at = line.rfind(" ", 0, 90)
            if split_at == -1:
                split_at = 90
            lines.append(line[:split_at])
            line = line[split_at:].strip()
        lines.append(line)

    escaped_lines = []
    for line in lines[:42]:
        safe = line.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        escaped_lines.append(f"({safe}) Tj")

    content = ["BT", "/F1 11 Tf", "50 810 Td", f"({title}) Tj"]
    for item in escaped_lines:
        content.extend(["0 -16 Td", item])
    content.append("ET")
    stream = "\n".join(content).encode("latin-1", errors="replace")

    objects = []
    objects.append(b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj")
    objects.append(b"2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj")
    objects.append(
        b"3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 842] "
        b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >> endobj"
    )
    objects.append(b"4 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj")
    objects.append(
        f"5 0 obj << /Length {len(stream)} >> stream\n".encode("latin-1")
        + stream
        + b"\nendstream endobj"
    )

    pdf = io.BytesIO()
    pdf.write(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objects:
        offsets.append(pdf.tell())
        pdf.write(obj + b"\n")
    xref_start = pdf.tell()
    pdf.write(f"xref\n0 {len(objects) + 1}\n".encode("latin-1"))
    pdf.write(b"0000000000 65535 f \n")
    for offset in offsets[1:]:
        pdf.write(f"{offset:010d} 00000 n \n".encode("latin-1"))
    pdf.write(
        f"trailer << /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_start}\n%%EOF".encode(
            "latin-1"
        )
    )
    pdf.seek(0)
    return pdf


def build_docx(title, body_text):
    doc = Document()
    heading = doc.add_heading(title, level=0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for line in body_text.splitlines():
        clean_line = line.strip()
        if not clean_line:
            doc.add_paragraph("")
            continue
        if clean_line.startswith("- "):
            doc.add_paragraph(clean_line[2:], style="List Bullet")
        elif clean_line.endswith(":") and len(clean_line) < 60:
            doc.add_heading(clean_line[:-1], level=1)
        else:
            doc.add_paragraph(clean_line)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def build_ats_docx(ats_text):
    doc = Document()
    for title, content in parse_sections_from_ats_text(ats_text):
        if title == "Full Name":
            name_p = doc.add_heading(content, level=0)
            name_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            continue
        if title == "Contact Information":
            p = doc.add_paragraph(content)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            continue

        doc.add_heading(title, level=1)
        if title == "Core Skills":
            items = [item.strip(" -") for item in re.split(r"[,;\n]+", content) if item.strip()]
            doc.add_paragraph(" | ".join(items) if items else content)
            continue

        lines = [line.strip() for line in content.splitlines() if line.strip()]
        for line in lines or ["Not provided"]:
            if line.startswith("- "):
                doc.add_paragraph(line[2:], style="List Bullet")
            else:
                doc.add_paragraph(line)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def login_required():
    if "user_id" not in session:
        flash("Please sign in to continue.", "error")
        return False
    return True


init_user_store()


@app.route("/")
def index():
    if session.get("user_id"):
        return redirect(url_for("dashboard"))
    return redirect(url_for("auth"))


@app.route("/auth", methods=["GET", "POST"])
def auth():
    if request.method == "POST":
        action = request.form.get("action")
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if action == "signup":
            name = request.form.get("name", "").strip()
            if not name or not email or not password:
                flash("Name, email, and password are required.", "error")
                return redirect(url_for("auth"))

            if find_user_by_email(email):
                flash("An account with that email already exists.", "error")
                return redirect(url_for("auth"))

            users = load_users()
            next_id = max((user["id"] for user in users), default=0) + 1
            users.append(
                {
                    "id": next_id,
                    "name": name,
                    "email": email,
                    "password_hash": generate_password_hash(password),
                    "created_at": datetime.now(UTC).isoformat(),
                }
            )
            save_users(users)
            flash("Account created. Please sign in.", "success")
            return redirect(url_for("auth"))

        if action == "login":
            user = find_user_by_email(email)
            if not user or not check_password_hash(user["password_hash"], password):
                flash("Invalid email or password.", "error")
                return redirect(url_for("auth"))

            session["user_id"] = user["id"]
            session["user_name"] = user["name"]
            flash(f"Welcome back, {user['name']}.", "success")
            return redirect(url_for("dashboard"))

    return render_template("auth.html")


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    flash("You have been signed out.", "success")
    return redirect(url_for("auth"))


@app.route("/dashboard")
def dashboard():
    if not login_required():
        return redirect(url_for("auth"))
    return render_template("dashboard.html", user_name=session.get("user_name", "there"))


def get_download_format():
    fmt = request.form.get("download_format", "docx").lower()
    return fmt if fmt in {"docx", "pdf"} else "docx"


def send_generated_file(title, body_text, filename_base, ats=False):
    fmt = get_download_format()
    if fmt == "pdf":
        file_data = build_simple_pdf(title, body_text)
        mimetype = "application/pdf"
    else:
        file_data = build_ats_docx(body_text) if ats else build_docx(title, body_text)
        mimetype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    return send_file(
        file_data,
        as_attachment=True,
        download_name=f"{filename_base}.{fmt}",
        mimetype=mimetype,
    )


@app.route("/tools/ats-resume", methods=["POST"])
def ats_resume():
    if not login_required():
        return redirect(url_for("auth"))

    resume = request.files.get("resume")
    if not resume or not resume.filename:
        flash("Please upload the raw resume file.", "error")
        return redirect(url_for("dashboard"))

    try:
        resume_text = extract_text_from_upload(resume, "resume formatting")
        structured_resume = build_resume_data(resume_text, source_filename=resume.filename or "")
        filename = format_candidate_resume_filename(structured_resume.get("full_name"))
        fmt = get_download_format()
        if fmt == "pdf":
            file_data = build_simple_pdf("Belesti Resume", render_belesti_resume_text(structured_resume))
            mimetype = "application/pdf"
        else:
            file_data = build_template_resume_docx(structured_resume, template_path=RESUME_TEMPLATE_PATH)
            mimetype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        return send_file(
            file_data,
            as_attachment=True,
            download_name=f"{filename}.{fmt}",
            mimetype=mimetype,
        )
    except Exception as exc:
        flash(f"Unable to format the resume right now: {exc}", "error")
        return redirect(url_for("dashboard"))


@app.route("/tools/professional-summary", methods=["POST"])
def professional_summary():
    if not login_required():
        return redirect(url_for("auth"))

    resume = request.files.get("resume")
    job_description = request.files.get("job_description")
    if not resume or not job_description or not resume.filename or not job_description.filename:
        flash("Please upload both a resume and a job description.", "error")
        return redirect(url_for("dashboard"))

    try:
        resume_text = extract_text_from_upload(resume, "resume-job-fit analysis")
        jd_text = extract_text_from_upload(job_description, "job description analysis")
        summary_text = ask_ai(
            "You are a senior recruiter who writes compelling job-matched resume positioning bullet points.",
            build_summary_prompt(resume_text, jd_text),
        )
        return send_generated_file(
            "Professional Summary",
            summary_text,
            f"{sanitize_filename(session.get('user_name', 'candidate'))}-professional-summary",
        )
    except Exception as exc:
        flash(f"Unable to generate the professional summary right now: {exc}", "error")
        return redirect(url_for("dashboard"))


@app.route("/tools/cover-letter", methods=["POST"])
def cover_letter():
    if not login_required():
        return redirect(url_for("auth"))

    resume = request.files.get("resume")
    job_description = request.files.get("job_description")
    if not resume or not job_description or not resume.filename or not job_description.filename:
        flash("Please upload both a resume and a job description.", "error")
        return redirect(url_for("dashboard"))

    try:
        resume_text = extract_text_from_upload(resume, "cover letter tailoring")
        jd_text = extract_text_from_upload(job_description, "cover letter tailoring")
        cover_letter_text = ask_ai(
            "You are an elite career strategist who writes persuasive US-style tailored cover letters.",
            build_cover_letter_prompt(resume_text, jd_text),
        )
        return send_generated_file(
            "Cover Letter",
            cover_letter_text,
            f"{sanitize_filename(session.get('user_name', 'candidate'))}-cover-letter",
        )
    except Exception as exc:
        flash(f"Unable to generate the cover letter right now: {exc}", "error")
        return redirect(url_for("dashboard"))


@app.route("/tools/converter", methods=["POST"])
def converter():
    if not login_required():
        return redirect(url_for("auth"))

    source = request.files.get("source_file")
    target_format = request.form.get("target_format", "docx").lower()
    if not source or not source.filename:
        flash("Please upload a file to convert.", "error")
        return redirect(url_for("dashboard"))

    try:
        source_text = extract_text_from_upload(source, "document conversion")
        base_name = sanitize_filename(Path(source.filename).stem)
        if target_format == "pdf":
            file_data = build_simple_pdf("Converted Document", source_text)
            mimetype = "application/pdf"
        else:
            file_data = build_docx("Converted Document", source_text)
            mimetype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        return send_file(
            file_data,
            as_attachment=True,
            download_name=f"{base_name}-converted.{target_format}",
            mimetype=mimetype,
        )
    except Exception as exc:
        flash(f"Unable to convert the file right now: {exc}", "error")
        return redirect(url_for("dashboard"))


@app.route("/tools/job-posting", methods=["POST"])
def job_posting():
    if not login_required():
        return redirect(url_for("auth"))

    job_description = request.files.get("job_description")
    if not job_description or not job_description.filename:
        flash("Please upload a job description.", "error")
        return redirect(url_for("dashboard"))

    try:
        jd_text = extract_text_from_upload(job_description, "job posting creation")
        posting_text = ask_ai(
            "You are a recruiter who converts job descriptions into clean LinkedIn-ready hiring posts.",
            build_job_posting_prompt(jd_text),
        )
        return send_generated_file(
            "LinkedIn Job Post",
            posting_text,
            "linkedin-job-post",
        )
    except Exception as exc:
        flash(f"Unable to generate the job post right now: {exc}", "error")
        return redirect(url_for("dashboard"))


@app.route("/tools/trim-resume", methods=["POST"])
def trim_resume():
    if not login_required():
        return redirect(url_for("auth"))

    resume = request.files.get("resume")
    if not resume or not resume.filename:
        flash("Please upload a formatted resume.", "error")
        return redirect(url_for("dashboard"))

    try:
        resume_text = extract_text_from_upload(resume, "resume trimming")
        structured_resume = build_template_resume_data_from_text(
            resume_text,
            source_filename=resume.filename or "",
        )
        trimmed_resume = trim_resume_to_four_pages_data(structured_resume)
        filename = format_candidate_resume_filename(trimmed_resume.get("full_name"))
        fmt = get_download_format()
        if fmt == "pdf":
            file_data = build_simple_pdf("Trimmed Resume", render_belesti_resume_text(trimmed_resume))
            mimetype = "application/pdf"
        else:
            file_data = build_template_resume_docx(trimmed_resume, template_path=RESUME_TEMPLATE_PATH)
            mimetype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        return send_file(
            file_data,
            as_attachment=True,
            download_name=f"{filename}_4_page.{fmt}",
            mimetype=mimetype,
        )
    except Exception as exc:
        flash(f"Unable to trim the resume right now: {exc}", "error")
        return redirect(url_for("dashboard"))


if __name__ == "__main__":
    app.run(debug=True)
