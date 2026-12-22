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
PROXIES = []  # e.g., ["user:pass@host:port"] (used for Naukri & LinkedIn)

SEARCH_TARGETS = [
    {"location": "Bengaluru, Karnataka, India", "is_remote": False, "label": "Bengaluru"},
    {"location": "India", "is_remote": True, "label": "Remote"},
]

MY_CV = ""
LAST_RATE_LIMIT_HIT = False


# 2. OUTPUT SCHEMAS
class BatchJobMatchItem(BaseModel):
    job_index: int = Field(description="The integer JOB_INDEX provided for this job.")
    score: int = Field(description="Fit score from 1 to 10 based strictly on CV match.")
    reason: str = Field(description="One concise sentence explaining why it fits.")
    missing_skills: list[str] = Field(description="Key requirements missing from the CV.")


class BatchJobMatchResponse(BaseModel):
    results: list[BatchJobMatchItem] = Field(description="Evaluation results for each job in the batch.")


class ExperienceItem(BaseModel):
    role: str
    company: str
    dates: str
    bullets: list[str]


class ProjectItem(BaseModel):
    title: str = Field(description="Project name and context/organization if present.")
    dates: str = Field(description="Project dates or duration. Return an empty string if not present.")
    bullets: list[str] = Field(description="2-4 tailored bullet points highlighting relevant tools and outcomes.")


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
    projects: list[ProjectItem] = Field(
        default_factory=list,
        description="Key projects from the CV, tailored to highlight relevant skills and metrics. Return an empty list if the CV has no projects.",
    )
    education: list[str] = Field(description="Education entries from the CV.")


# 3. FETCH RECENT JOBS
def fetch_recent_jobs(
    include_linkedin_desc: bool = False,
    include_naukri: bool = False,
    hours_old: int = 24,
):
    all_jobs = []
    sites = ["indeed", "linkedin"]
    if include_naukri:
        sites.append("naukri")

    for term in SEARCH_TERMS:
        for target in SEARCH_TARGETS:
            print(f"Scraping '{term}' ({target['label']})...", flush=True)
            for site in sites:
                try:
                    site_proxies = PROXIES if (site in ("naukri", "linkedin") and PROXIES) else None
                    df = scrape_jobs(
                        site_name=[site],
                        search_term=term,
                        location=target["location"],
                        is_remote=target["is_remote"],
                        country_indeed=COUNTRY_INDEED,
                        results_wanted=RESULTS_PER_TERM,
                        hours_old=hours_old,
                        linkedin_fetch_description=include_linkedin_desc,
                        proxies=site_proxies,
                    )
                    if df is not None and not df.empty:
                        all_jobs.append(df)
                    elif df is not None and df.attrs.get("errors"):
                        print(f"{site} error: {df.attrs['errors']}", flush=True)
                except Exception as e:
                    print(f"Skipping {site} for '{term}' ({target['label']}): {e}", flush=True)

    if not all_jobs:
        return pd.DataFrame()
    combined = pd.concat(all_jobs, ignore_index=True)
    return combined.drop_duplicates(subset=["job_url"])


# 3B. NEGATIVE KEYWORD FILTER (Applied before scoring to save tokens)
def filter_negative_keywords(jobs_df: pd.DataFrame, negative_keywords: list[str]) -> pd.DataFrame:
    if jobs_df is None or jobs_df.empty or not negative_keywords:
        return jobs_df
    cleaned = [kw.strip().lower() for kw in negative_keywords if kw.strip()]
    if not cleaned:
        return jobs_df

    pattern = "|".join(re.escape(kw) for kw in cleaned)
    titles = jobs_df["title"].fillna("").astype(str).str.lower()
    return jobs_df[~titles.str.contains(pattern, regex=True)].reset_index(drop=True)


def _prepare_valid_rows(jobs_df: pd.DataFrame) -> list:
    valid_rows = []
    for _, row in jobs_df.iterrows():
        raw_desc = row.get("description", "")
        description = "" if pd.isna(raw_desc) else str(raw_desc).strip()
        if len(description) < 100:
            title = str(row.get("title", "")).strip()
            company = str(row.get("company", "")).strip()
            loc = str(row.get("location", "")).strip()
            if not title:
                continue
            row = row.copy()
            row["description"] = f"Role: {title} at {company} ({loc}). Full description not fetched."
        valid_rows.append(row)
    return valid_rows


# 4A. EVALUATE JOBS AGAINST CV (GEMINI BATCH SCORING — 5 JOBS/CALL)
def evaluate_jobs(jobs_df: pd.DataFrame, batch_size: int = 5):
    global LAST_RATE_LIMIT_HIT
    LAST_RATE_LIMIT_HIT = False

    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
    matches = []

    valid_rows = _prepare_valid_rows(jobs_df)
    if not valid_rows:
        return []

    for start in range(0, len(valid_rows), batch_size):
        batch = valid_rows[start : start + batch_size]
        print(f"Scoring batch {start + 1}-{start + len(batch)} of {len(valid_rows)}...", flush=True)

        jobs_block = ""
        for local_idx, row in enumerate(batch):
            desc = str(row.get("description", ""))[:2500]
            jobs_block += f"""
---
JOB_INDEX: {local_idx}
JOB TITLE: {row.get('title')}
COMPANY: {row.get('company')}
LOCATION: {row.get('location')}
DESCRIPTION:
{desc}
"""

        prompt = f"""
Evaluate each job below against the candidate's CV.
Score each job from 1-10 strictly on required experience, domain alignment, and skills.
Penalize roles requiring mandatory skills the candidate lacks.
Return one result per JOB_INDEX.

CANDIDATE CV:
{MY_CV[:4500]}

JOBS TO EVALUATE:
{jobs_block}
"""

        response = None
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=MODEL_NAME,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=BatchJobMatchResponse,
                        temperature=0.1,
                    ),
                )
                break
            except Exception as e:
                err_msg = str(e).lower()
                if "429" in err_msg or "resource_exhausted" in err_msg or "quota" in err_msg:
                    if attempt == 0:
                        print("Rate limit hit — pausing 15s before retry...", flush=True)
                        time.sleep(15)
                        continue
                    print("Rate limit still active — returning partial results.", flush=True)
                    LAST_RATE_LIMIT_HIT = True
                    break
                else:
                    print(f"Batch scoring error: {e}", flush=True)
                    response = None
                    break

        if LAST_RATE_LIMIT_HIT:
            break

        if response is None:
            continue

        try:
            batch_result = BatchJobMatchResponse.model_validate_json(response.text)
            for item in batch_result.results:
                if 0 <= item.job_index < len(batch) and item.score >= MIN_SCORE:
                    row = batch[item.job_index]
                    matches.append({
                        "score": item.score,
                        "title": row.get("title"),
                        "company": row.get("company"),
                        "location": row.get("location"),
                        "url": row.get("job_url"),
                        "reason": item.reason,
                        "gaps": ", ".join(item.missing_skills) or "None",
                        "description": str(row.get("description", "")),
                    })
        except Exception as e:
            print(f"Batch JSON parse error: {e}", flush=True)

        if start + batch_size < len(valid_rows):
            time.sleep(4)

    return sorted(matches, key=lambda x: x["score"], reverse=True)


# 4B. EVALUATE JOBS WITHOUT API KEY (LITE MODE — TF-IDF + COSINE SIMILARITY)
def evaluate_jobs_tfidf(jobs_df: pd.DataFrame, my_cv: str, min_score: int = None):
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.metrics.pairwise import cosine_similarity

    threshold = MIN_SCORE if min_score is None else min_score
    valid_rows = _prepare_valid_rows(jobs_df)
    descriptions = [str(row.get("description", "")) for row in valid_rows]

    if not valid_rows or not my_cv.strip():
        return []

    vectorizer = TfidfVectorizer(
        stop_words="english",
        ngram_range=(1, 2),
        max_features=3000,
        token_pattern=r"(?u)\b[a-zA-Z][a-zA-Z0-9+#.-]{1,}\b",
    )
    corpus = [my_cv] + descriptions
    tfidf_matrix = vectorizer.fit_transform(corpus)
    feature_names = vectorizer.get_feature_names_out()

    cv_vec = tfidf_matrix[0]
    jd_vecs = tfidf_matrix[1:]
    similarities = cosine_similarity(cv_vec, jd_vecs).flatten()
    cv_nonzero = set(cv_vec.nonzero()[1])

    matches = []
    for idx, row in enumerate(valid_rows):
        sim = float(similarities[idx])
        # Typical CV-to-JD TF-IDF cosine similarity ranges from 0.05 to 0.45
        score = min(10, max(1, round(1 + min(sim / 0.40, 1.0) * 9)))
        if score < threshold:
            continue

        jd_row = jd_vecs[idx]
        jd_indices = jd_row.nonzero()[1]
        jd_weights = jd_row.data

        matched_terms = []
        missing_terms = []
        for col_idx, weight in sorted(zip(jd_indices, jd_weights), key=lambda x: x[1], reverse=True):
            term = feature_names[col_idx]
            if col_idx in cv_nonzero:
                if len(matched_terms) < 4:
                    matched_terms.append(term)
            else:
                if len(missing_terms) < 5:
                    missing_terms.append(term)
            if len(matched_terms) >= 4 and len(missing_terms) >= 5:
                break

        overlap_pct = round(sim * 100)
        matched_str = ", ".join(matched_terms) if matched_terms else "general keywords"
        reason = f"Lite Mode (TF-IDF): {overlap_pct}% text similarity — matched on {matched_str}."

        matches.append({
            "score": score,
            "title": row.get("title"),
            "company": row.get("company"),
            "location": row.get("location"),
            "url": row.get("job_url"),
            "reason": reason,
            "gaps": ", ".join(missing_terms) or "None",
            "description": descriptions[idx],
        })

    return sorted(matches, key=lambda x: x["score"], reverse=True)


# 5. GENERATE TAILORED .DOCX RESUME
def generate_tailored_docx(job, my_cv, client):
    prompt = f"""
    Tailor the candidate's CV strictly for the job below.
    RULES:
- Do NOT invent skills, tools, metrics, or experiences not present in the CV.
- Reorder and rephrase existing bullet points to mirror keywords from the JD.
- Include all relevant projects from the CV in the `projects` field (keep real metrics and tools intact).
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

    if data.projects:
        doc.add_heading("Key Projects", level=1)
        for proj in data.projects:
            p = doc.add_paragraph()
            header_text = f"{proj.title} ({proj.dates})" if proj.dates.strip() else proj.title
            runner = p.add_run(header_text)
            runner.bold = True
            for b in proj.bullets:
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
