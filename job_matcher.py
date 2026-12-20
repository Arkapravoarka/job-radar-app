import os
import re
import smtplib
import time
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

import pandas as pd
from docx import Document
from docx.shared import Pt
from google import genai
from google.genai import types
from jobspy import scrape_jobs
from pydantic import BaseModel, Field

# 1. DEFAULT PROFILE SETTINGS (Overridden dynamically by Streamlit app.py)
SEARCH_TERMS = ["Operations Analyst", "Supply Chain Analyst"]
COUNTRY_INDEED = "India"
RESULTS_PER_TERM = 5
MIN_SCORE = 7
MODEL_NAME = "gemini-3.5-flash-lite"

SEARCH_TARGETS = [
    {"location": "Bengaluru, Karnataka, India", "is_remote": False, "label": "Bengaluru"},
    {"location": "India", "is_remote": True, "label": "Remote"},
]

MY_CV = ""
LAST_RATE_LIMIT_HIT = False


# 2. OUTPUT SCHEMAS
class JobMatch(BaseModel):
    score: int = Field(description="Fit score from 1 to 10 based strictly on CV match.")
    reason: str = Field(description="One concise sentence explaining why it fits.")
    missing_skills: list[str] = Field(description="Key requirements missing from the CV.")


class ExperienceItem(BaseModel):
    role: str
    company: str
    dates: str
    bullets: list[str]


class TailoredResume(BaseModel):
    name: str = Field(
        description="Candidate's full name extracted from the CV. Return an empty string if not present."
    )
    contact_info: str = Field(
        description="Single-line contact info (location, email, phone, LinkedIn) extracted from the CV, separated by ' | '. Return an empty string if not present."
    )
    summary: str = Field(description="2-3 sentence tailored professional summary matching the JD.")
    skills: list[str] = Field(description="Top 10-14 relevant skills from the CV prioritized for this JD.")
    experience_bullets: list[ExperienceItem] = Field(
        description="List of roles with 3-5 tailored bullet strings each."
    )
    education: list[str] = Field(description="Education entries from the CV.")


# 3. FETCH LAST 24 HOURS JOBS
def fetch_recent_jobs(include_linkedin_desc: bool = False, hours_old: int = 24):
    all_jobs = []
    sites = ["indeed", "linkedin", "google", "naukri"]

    for term in SEARCH_TERMS:
        for target in SEARCH_TARGETS:
            print(f"Scraping '{term}' ({target['label']})...", flush=True)
            for site in sites:
                try:
                    df = scrape_jobs(
                        site_name=[site],
                        search_term=term,
                        location=target["location"],
                        is_remote=target["is_remote"],
                        country_indeed=COUNTRY_INDEED,
                        results_wanted=RESULTS_PER_TERM,
                        hours_old=hours_old,
                        linkedin_fetch_description=include_linkedin_desc,
                    )
                    if df is not None and not df.empty:
                        all_jobs.append(df)
                except Exception as e:
                    print(f"Skipping {site} for '{term}' ({target['label']}): {e}", flush=True)

    if not all_jobs:
        return pd.DataFrame()
    combined = pd.concat(all_jobs, ignore_index=True)
    return combined.drop_duplicates(subset=["job_url"])


# 4. EVALUATE JOBS AGAINST CV
def evaluate_jobs(jobs_df):
    global LAST_RATE_LIMIT_HIT
    LAST_RATE_LIMIT_HIT = False

    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
    matches = []

    for idx, (_, row) in enumerate(jobs_df.iterrows(), start=1):
        if idx % 25 == 0:
            print(f"Evaluated {idx}/{len(jobs_df)} jobs...", flush=True)

        description = str(row.get("description", ""))
        if len(description) < 100:
            continue

        prompt = f"""
        Evaluate this job against the candidate's CV. Score 1-10 strictly on required experience,
        domain alignment, and skills. Penalize roles requiring mandatory skills the candidate lacks.

        CANDIDATE CV:
        {MY_CV}

        JOB TITLE: {row.get('title')}
        COMPANY: {row.get('company')}
        LOCATION: {row.get('location')}
        DESCRIPTION:
        {description[:4000]}
        """

        response = None
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=MODEL_NAME,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=JobMatch,
                        temperature=0.1,
                    ),
                )
                break
            except Exception as e:
                err_msg = str(e).lower()
                if "429" in err_msg or "resource_exhausted" in err_msg or "quota" in err_msg:
                    if attempt == 0:
                        print(f"Rate limit hit on {row.get('title')} — pausing 15s...", flush=True)
                        time.sleep(15)
                        continue
                    print("Rate limit still active — returning partial results.", flush=True)
                    LAST_RATE_LIMIT_HIT = True
                    break
                else:
                    print(f"Scoring error on {row.get('title')}: {e}", flush=True)
                    response = None
                    break

        if LAST_RATE_LIMIT_HIT:
            break

        if response is None:
            continue

        try:
            result = JobMatch.model_validate_json(response.text)
            if result.score >= MIN_SCORE:
                matches.append({
                    "score": result.score,
                    "title": row.get("title"),
                    "company": row.get("company"),
                    "location": row.get("location"),
                    "url": row.get("job_url"),
                    "reason": result.reason,
                    "gaps": ", ".join(result.missing_skills) or "None",
                    "description": description,
                })
        except Exception as e:
            print(f"JSON parse error on {row.get('title')}: {e}", flush=True)

        time.sleep(4)

    return sorted(matches, key=lambda x: x["score"], reverse=True)


# 5. GENERATE TAILORED .DOCX RESUME
def generate_tailored_docx(job, my_cv, client):
    prompt = f"""
    Tailor the candidate's CV strictly for the job below.
    RULES:
- Do NOT invent skills, tools, metrics, or experiences not present in the CV.
- Reorder and rephrase existing bullet points to mirror keywords from the JD.
- Keep tone crisp, action-oriented, and ATS-friendly.

    CANDIDATE CV:
    {my_cv}

    JOB TITLE: {job['title']}
    COMPANY: {job['company']}
    DESCRIPTION:
    {job['description'][:4000]}
    """
    response = client.models.generate_content(
        model=MODEL_NAME,
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=TailoredResume,
            temperature=0.2,
        ),
    )
    data = TailoredResume.model_validate_json(response.text)

    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10.5)

    doc.add_heading(data.name.strip() or "Candidate Name", level=0)
    if data.contact_info.strip():
        doc.add_paragraph(data.contact_info.strip())

    doc.add_heading("Professional Summary", level=1)
    doc.add_paragraph(data.summary)

    doc.add_heading("Key Skills", level=1)
    doc.add_paragraph(" • ".join(data.skills))

    doc.add_heading("Experience", level=1)
    for exp in data.experience_bullets:
        p = doc.add_paragraph()
        runner = p.add_run(f"{exp.role} — {exp.company} ({exp.dates})")
        runner.bold = True
        for b in exp.bullets:
            doc.add_paragraph(b, style="List Bullet")

    doc.add_heading("Education", level=1)
    for edu in data.education:
        doc.add_paragraph(edu, style="List Bullet")

    safe_company = re.sub(r"[^a-zA-Z0-9]+", "_", str(job["company"]))[:25]
    safe_title = re.sub(r"[^a-zA-Z0-9]+", "_", str(job["title"]))[:25]
    filename = f"CV_{safe_company}_{safe_title}.docx"
    doc.save(filename)
    return filename


# 6. SEND EMAIL (Used only for CLI / GitHub Actions runs)
def send_email(matches):
    if not matches:
        print("No high-scoring matches today.", flush=True)
        return

    sender = os.environ["EMAIL_USER"]
    password = os.environ["EMAIL_PASS"]

    html_items = ""
    for m in matches:
        html_items += f"""
        <div style="margin-bottom:20px; padding:12px; border:1px solid #ddd; border-radius:6px;">
            <h3 style="margin:0;">[{m['score']}/10] {m['title']} — {m['company']}</h3>
            <p style="margin:4px 0; color:#555;">Location: {m['location']}</p>
            <p style="margin:6px 0;"><strong>Why it fits:</strong> {m['reason']}</p>
            <p style="margin:6px 0;"><strong>Gaps to note:</strong> {m['gaps']}</p>
            <a href="{m['url']}" style="display:inline-block; margin-top:6px; padding:8px 12px; background:#1a73e8; color:#fff; text-decoration:none; border-radius:4px;">Apply Now</a>
        </div>
        """

    msg = MIMEMultipart("mixed")
    msg["Subject"] = f"Daily Job Matches: {len(matches)} Strong Fits"
    msg["From"] = sender
    msg["To"] = sender
    msg.attach(MIMEText(f"<h2>Your Top CV Matches (Last 24h)</h2>{html_items}", "html"))

    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
    for m in matches[:3]:
        try:
            filepath = generate_tailored_docx(m, MY_CV, client)
            with open(filepath, "rb") as f:
                part = MIMEBase(
                    "application",
                    "vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
                part.set_payload(f.read())
            encoders.encode_base64(part)
            part.add_header("Content-Disposition", f'attachment; filename="{filepath}"')
            msg.attach(part)
            time.sleep(3)
        except Exception as e:
            print(f"Resume generation error for {m['company']}: {e}", flush=True)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(sender, password)
        server.sendmail(sender, sender, msg.as_string())
    print(f"Emailed {len(matches)} matches.", flush=True)


if __name__ == "__main__":
    print("Starting job matcher...", flush=True)
    jobs_df = fetch_recent_jobs()
    print(f"Total unique jobs fetched: {len(jobs_df)}", flush=True)
    matches = evaluate_jobs(jobs_df) if not jobs_df.empty else []
    print(f"Matches >= MIN_SCORE: {len(matches)}", flush=True)
    send_email(matches)
