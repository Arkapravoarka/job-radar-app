import io
import os
import tempfile
import zipfile

import pandas as pd
import streamlit as st
from docx import Document
from google import genai
from pypdf import PdfReader

import job_matcher as jm

# --- PAGE CONFIG ---
st.set_page_config(
    page_title="Job Radar | Arka's CV Matcher",
    layout="wide",
    initial_sidebar_state="expanded",
)

# --- MINIMALIST CSS ---
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
    }
    .block-container {
        padding-top: 4.5rem;
        padding-bottom: 3rem;
        max-width: 1080px;
    }
    .app-header {
        padding-bottom: 1.25rem;
        margin-bottom: 1.75rem;
        border-bottom: 1px solid #27272A;
    }
    .app-title {
        font-size: 2.75rem !important;
        font-weight: 700 !important;
        letter-spacing: -0.03em;
        line-height: 1.15 !important;
        color: #FAFAFA;
        margin: 0 !important;
    }
    .app-subtitle {
        font-size: 0.95rem;
        color: #A1A1AA;
        margin-top: 0.35rem;
        margin-bottom: 0;
    }
    .section-label {
        font-size: 0.8rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        color: #A1A1AA;
        margin-bottom: 0.75rem;
    }
    .job-card {
        background-color: #141417;
        border: 1px solid #27272A;
        border-radius: 10px;
        padding: 1.25rem 1.4rem;
        margin-bottom: 0.75rem;
    }
    .job-header {
        display: flex;
        justify-content: space-between;
        align-items: flex-start;
        gap: 1rem;
        flex-wrap: wrap;
    }
    .job-title {
        font-size: 1.05rem;
        font-weight: 600;
        color: #FAFAFA;
        margin: 0;
    }
    .job-meta {
        font-size: 0.85rem;
        color: #A1A1AA;
        margin-top: 0.2rem;
    }
    .score-pill {
        font-variant-numeric: tabular-nums;
        padding: 0.2rem 0.6rem;
        border-radius: 6px;
        font-size: 0.8rem;
        font-weight: 600;
        white-space: nowrap;
    }
    .score-high { background: #052E16; color: #4ADE80; border: 1px solid #166534; }
    .score-mid  { background: #172554; color: #93C5FD; border: 1px solid #1E40AF; }
    .score-low  { background: #27272A; color: #D4D4D8; border: 1px solid #3F3F46; }
    .job-detail {
        margin-top: 0.7rem;
        font-size: 0.9rem;
        color: #D4D4D8;
        line-height: 1.55;
    }
    .job-detail strong {
        color: #FAFAFA;
        font-weight: 500;
    }
    button[kind="primary"] {
        background-color: #FAFAFA !important;
        color: #09090B !important;
        border: none !important;
        font-weight: 600 !important;
    }
    button[kind="primary"]:hover {
        background-color: #E4E4E7 !important;
        color: #09090B !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- SESSION STATE ---
if "matches" not in st.session_state:
    st.session_state.matches = []
if "total_fetched" not in st.session_state:
    st.session_state.total_fetched = 0
if "docx_cache" not in st.session_state:
    st.session_state.docx_cache = {}
if "outreach_cache" not in st.session_state:
    st.session_state.outreach_cache = {}
if "gen_errors" not in st.session_state:
    st.session_state.gen_errors = []
if "is_demo" not in st.session_state:
    st.session_state.is_demo = False
if "is_lite_mode" not in st.session_state:
    st.session_state.is_lite_mode = False

POPULAR_LOCATIONS = [
    "Bengaluru, Karnataka, India",
    "Mumbai, Maharashtra, India",
    "Delhi, India",
    "Hyderabad, Telangana, India",
    "Pune, Maharashtra, India",
    "Chennai, Tamil Nadu, India",
    "Gurugram, Haryana, India",
    "Noida, Uttar Pradesh, India",
    "Kolkata, West Bengal, India",
    "Guwahati, Assam, India",
    "India",
    "Other (type custom)...",
]

DEMO_MATCHES = [
    {
        "score": 9,
        "title": "Operations & Supply Chain Analyst",
        "company": "Swiggy (Sample)",
        "location": "Bengaluru, Karnataka, India",
        "url": "https://www.linkedin.com/jobs/",
        "reason": "Strong match on Excel, Power BI, KPI reporting, and cross-functional logistics coordination.",
        "gaps": "SQL window functions",
        "description": "Sample job description for demo preview.",
    },
    {
        "score": 8,
        "title": "Business Analyst – Inventory & Fulfillment",
        "company": "Lenskart (Sample)",
        "location": "Gurugram / Remote, India",
        "url": "https://www.linkedin.com/jobs/",
        "reason": "Direct overlap with inventory reconciliation, process automation, and Python-based reporting.",
        "gaps": "Warehouse Management System (WMS) implementation",
        "description": "Sample job description for demo preview.",
    },
    {
        "score": 7,
        "title": "Product Operations Associate",
        "company": "Razorpay (Sample)",
        "location": "Bengaluru, Karnataka, India",
        "url": "https://www.linkedin.com/jobs/",
        "reason": "Good fit for UAT testing, workflow optimization, and stakeholder alignment across ops teams.",
        "gaps": "Jira admin workflows, SQL",
        "description": "Sample job description for demo preview.",
    },
]


def get_naukri_proxies() -> list[str]:
    try:
        raw = str(st.secrets.get("NAUKRI_PROXY", "")).strip()
        return [p.strip() for p in raw.split(",") if p.strip()]
    except Exception:
        return []


def extract_cv_text(uploaded_file) -> str:
    try:
        name = uploaded_file.name.lower()
        if name.endswith(".pdf"):
            reader = PdfReader(uploaded_file)
            return "\n".join(page.extract_text() or "" for page in reader.pages).strip()
        if name.endswith(".docx"):
            doc = Document(uploaded_file)
            return "\n".join(p.text for p in doc.paragraphs if p.text.strip())
        return uploaded_file.read().decode("utf-8", errors="ignore")
    except Exception as e:
        st.warning(f"Could not read uploaded file ({type(e).__name__}). Please paste your CV text directly.")
        return ""


def build_docx_bytes(job_payload: dict, cv_text: str, api_key: str) -> tuple[str, bytes]:
    client = genai.Client(api_key=api_key.strip())
    with tempfile.TemporaryDirectory() as tmpdir:
        orig_cwd = os.getcwd()
        try:
            os.chdir(tmpdir)
            path = jm.generate_tailored_docx(job_payload, cv_text, client)
            with open(path, "rb") as f:
                return os.path.basename(path), f.read()
        finally:
            os.chdir(orig_cwd)


def build_matches_csv(matches: list[dict]) -> bytes:
    rows = [
        {
            "Title": m.get("title", ""),
            "Company": m.get("company", ""),
            "Location": m.get("location", ""),
            "Score": m.get("score", ""),
            "Fit": m.get("reason", ""),
            "Gaps": m.get("gaps", ""),
            "Apply URL": m.get("url", ""),
        }
        for m in matches
    ]
    return pd.DataFrame(rows).to_csv(index=False).encode("utf-8-sig")


def build_cvs_zip(docx_cache: dict) -> bytes:
    buf = io.BytesIO()
    seen_names = set()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for key, (fname, fbytes) in docx_cache.items():
            if not key.startswith("job_"):
                continue
            unique_name = fname
            counter = 2
            while unique_name in seen_names:
                stem, ext = fname.rsplit(".", 1)
                unique_name = f"{stem}_{counter}.{ext}"
                counter += 1
            seen_names.add(unique_name)
            zf.writestr(unique_name, fbytes)
    return buf.getvalue()


def generate_outreach_note(job: dict, cv_text: str, api_key: str) -> str:
    client = genai.Client(api_key=api_key.strip())
    prompt = f"""Write a concise, natural 3-sentence LinkedIn / cold-email outreach message to a recruiter or hiring manager for this role.
- Sentence 1: Mention the exact role and company, plus 1 relevant strength from the CV.
- Sentence 2: Highlight 1 concrete achievement or skill from the CV that matches the job's needs.
- Sentence 3: Polite, low-friction call to action.
- No placeholders like [Your Name], no fluff, no emojis, under 300 characters if possible.

Role: {job.get('title', '')} at {job.get('company', '')}
Why it fits: {job.get('reason', '')}
Candidate CV:
{cv_text[:3000]}
"""
    resp = client.models.generate_content(
        model=jm.MODEL_NAME,
        contents=prompt,
    )
    return resp.text.strip()


def score_pill_html(score: int) -> str:
    cls = "score-high" if score >= 8 else ("score-mid" if score >= 6 else "score-low")
    return f'<span class="score-pill {cls}">{score}/10</span>'


# --- HEADER ---
st.markdown(
    """
    <div class="app-header">
        <p class="app-title">Job Radar by Arka</p>
        <p class="app-subtitle">Pull recent job postings, see how well they match your CV and export a tailored resume.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# --- SIDEBAR ---
with st.sidebar:
    st.markdown('<p class="section-label">Configuration</p>', unsafe_allow_html=True)
    api_key = st.text_input(
        "Gemini API Key (Optional for Lite Mode)",
        type="password",
        placeholder="AQ.Ab...",
        help="Leave blank to run live search in Lite Mode (TF-IDF). Required for AI scoring, tailored .docx resumes, and outreach notes.",
    )
    st.markdown(
        "[Get a free Gemini API key ->](https://aistudio.google.com/app/apikey)",
        unsafe_allow_html=False,
    )
    with st.expander("How to get a key (30 sec)"):
        st.markdown(
            """
1. Open [Google AI Studio](https://aistudio.google.com/app/apikey) and sign in with Google.
2. Click **Create API key** (select any project or create a new one).
3. Copy the key starting with `AQ.Ab...` and paste it above.

            *Free tier — no credit card required.*
            """
        )
    st.divider()
    min_score = st.slider("Minimum Match Score", 1, 10, 7)
    max_jobs = st.slider("Max Jobs to Evaluate", 10, 80, 30, step=10)
    include_linkedin_desc = st.toggle(
        "Fetch LinkedIn descriptions",
        value=False,
        help="Off by default to avoid LinkedIn 429 rate limits on shared cloud IPs.",
    )
    include_naukri = st.toggle(
        "Include Naukri",
        value=False,
        help="Off by default on Cloud since Naukri blocks shared datacenter IPs unless NAUKRI_PROXY is configured in Secrets.",
    )

    st.divider()
    st.caption("Privacy: Your API key and CV are never saved to disk or logged.")

# --- CV INPUT ---
st.markdown('<p class="section-label">1. Your Resume / CV</p>', unsafe_allow_html=True)
cv_col1, cv_col2 = st.columns([1, 2], gap="medium")
with cv_col1:
    uploaded_cv = st.file_uploader("Upload .pdf, .docx, or .txt", type=["pdf", "docx", "txt"])
extracted = extract_cv_text(uploaded_cv) if uploaded_cv else ""
with cv_col2:
    cv_text = st.text_area(
        "Or paste CV text directly (remove phone/address for privacy)",
        value=extracted,
        height=155,
        placeholder="Paste your experience, skills, and education here...",
    )

# --- MOBILE API KEY NOTICE + DEMO MODE ---
if not api_key.strip():
    notice_col, demo_col = st.columns([3.5, 1.5], gap="medium")
    with notice_col:
        st.info(
            "No Gemini key? You can still run a live search in **Lite Mode (TF-IDF)** or preview sample results. Add a free key in the **top-left `>` menu** for AI scoring & tailored `.docx` resumes."
        )
    with demo_col:
        st.write("")
        if st.button("Load Sample Results", use_container_width=True):
            st.session_state.matches = DEMO_MATCHES
            st.session_state.total_fetched = 42
            st.session_state.is_demo = True
            st.session_state.is_lite_mode = False
            st.session_state.gen_errors = []
            st.session_state.docx_cache = {
                k: v for k, v in st.session_state.docx_cache.items() if not k.startswith("job_")
            }
            st.session_state.outreach_cache = {}
            for k in list(st.session_state.keys()):
                if k.startswith("sel_"):
                    del st.session_state[k]
            st.rerun()
else:
    st.write("")

# --- TABS ---
tab_scrape, tab_paste = st.tabs(["Live Job Search", "Tailor From Pasted JD"])

# === TAB 1: LIVE JOB SEARCH ===
with tab_scrape:
    c1, c2, c3 = st.columns([2, 2, 1], gap="medium")
    with c1:
        terms_raw = st.text_input(
            "Target Roles (comma-separated)",
            "Operations Analyst, Supply Chain Analyst",
        )
    with c2:
        selected_loc = st.selectbox("Primary Location", options=POPULAR_LOCATIONS, index=0)
        if selected_loc == "Other (type custom)...":
            location = st.text_input(
                "Enter Custom Location",
                placeholder="e.g., Ahmedabad, Gujarat, India",
            )
        else:
            location = selected_loc
    with c3:
        st.write("")
        st.write("")
        run_clicked = st.button("Find Matches", type="primary", use_container_width=True)

    # --- FILTERS ---
    FRESHNESS_MAP = {
        "Last 24 hours": 24,
        "Last 3 days": 72,
        "Last 7 days": 168,
    }
    f1, f2, f3 = st.columns([1.3, 1.3, 2.4], gap="medium")
    with f1:
        freshness_label = st.selectbox("Posted Within", options=list(FRESHNESS_MAP.keys()), index=0)
        hours_old = FRESHNESS_MAP[freshness_label]
    with f2:
        work_mode = st.selectbox("Work Mode", options=["Both", "On-site / Hybrid", "Remote Only"], index=0)
    with f3:
        exclude_raw = st.text_input(
            "Exclude Titles (comma-separated)",
            placeholder="e.g., Intern, Senior, Sales, BPO",
            help="Filtered out before scoring to save time and API tokens.",
        )

    if run_clicked:
        if not cv_text.strip():
            st.error("Provide your CV above before running a search.")
        else:
            use_lite_mode = not bool(api_key.strip())
            jm.MY_CV = cv_text
            jm.MIN_SCORE = min_score
            jm.SEARCH_TERMS = [t.strip() for t in terms_raw.split(",") if t.strip()]
            jm.PROXIES = get_naukri_proxies()

            targets = []
            if work_mode in ("Both", "On-site / Hybrid"):
                targets.append({"location": location, "is_remote": False, "label": location})
            if work_mode in ("Both", "Remote Only"):
                targets.append({"location": "India", "is_remote": True, "label": "Remote"})
            jm.SEARCH_TARGETS = targets

            if not use_lite_mode:
                os.environ["GEMINI_API_KEY"] = api_key.strip()

            st.session_state.docx_cache = {
                k: v for k, v in st.session_state.docx_cache.items() if not k.startswith("job_")
            }
            st.session_state.outreach_cache = {}
            st.session_state.gen_errors = []
            st.session_state.is_demo = False
            st.session_state.is_lite_mode = use_lite_mode
            for k in list(st.session_state.keys()):
                if k.startswith("sel_"):
                    del st.session_state[k]

            boards_label = "Indeed, LinkedIn" + (", Naukri" if include_naukri else "")
            with st.status("Running Job Radar...", expanded=True) as status:
                st.write(f"Scraping listings from {boards_label}...")
                jobs_df = jm.fetch_recent_jobs(
                    include_linkedin_desc=include_linkedin_desc,
                    include_naukri=include_naukri,
                    hours_old=hours_old,
                )

                if jobs_df is None or jobs_df.empty:
                    status.update(label="No jobs found", state="error")
                    st.warning("No listings returned. Try broadening your search terms or use the Pasted JD tab.")
                    st.session_state.matches = []
                    st.session_state.total_fetched = 0
                else:
                    if "site" in jobs_df.columns:
                        counts = jobs_df["site"].value_counts().to_dict()
                        st.write(f"Board breakdown: {counts}")

                    total_raw = len(jobs_df)
                    exclude_terms = [t.strip() for t in exclude_raw.split(",") if t.strip()]
                    if exclude_terms:
                        jobs_df = jm.filter_negative_keywords(jobs_df, exclude_terms)
                        removed = total_raw - len(jobs_df)
                        if removed > 0:
                            st.write(f"Filtered out {removed} jobs matching excluded title keywords.")

                    st.session_state.total_fetched = len(jobs_df)
                    subset = jobs_df.head(max_jobs)

                    if subset.empty:
                        status.update(label="No jobs left after filtering", state="complete")
                        st.session_state.matches = []
                    elif use_lite_mode:
                        st.write(f"Fetched {len(jobs_df)} unique jobs. Scoring top {len(subset)} in Lite Mode (TF-IDF)...")
                        st.session_state.matches = jm.evaluate_jobs_tfidf(subset, cv_text, min_score=min_score)
                        status.update(
                            label=f"Done (Lite Mode) — {len(st.session_state.matches)} matches found",
                            state="complete",
                        )
                    else:
                        st.write(f"Fetched {len(jobs_df)} unique jobs. Batch-scoring top {len(subset)} with Gemini (5/call)...")
                        st.session_state.matches = jm.evaluate_jobs(subset, batch_size=5)
                        if getattr(jm, "LAST_RATE_LIMIT_HIT", False):
                            status.update(
                                label=f"Partial results — {len(st.session_state.matches)} matches found (rate limit hit)",
                                state="complete",
                            )
                            st.warning(
                                "Gemini free-tier rate limit reached mid-run. Showing all matches scored so far—wait ~60 seconds before running another batch."
                            )
                        else:
                            status.update(
                                label=f"Done — {len(st.session_state.matches)} matches found",
                                state="complete",
                            )

    if st.session_state.matches:
        matches = st.session_state.matches
        st.divider()

        if st.session_state.is_demo:
            demo_msg_col, demo_clear_col = st.columns([4, 1])
            with demo_msg_col:
                st.caption(
                    "Showing sample demo results. Upload your CV to run a live Lite Mode search, or add a Gemini API key for full AI mode."
                )
            with demo_clear_col:
                if st.button("Clear Demo", use_container_width=True):
                    st.session_state.matches = []
                    st.session_state.total_fetched = 0
                    st.session_state.is_demo = False
                    st.session_state.gen_errors = []
                    st.rerun()
        elif st.session_state.is_lite_mode:
            st.caption(
                "Scored in **Lite Mode (TF-IDF keyword similarity)** — no API key used. Add a free Gemini key in the sidebar to generate tailored `.docx` resumes or AI outreach notes."
            )

        m1, m2, m3 = st.columns(3)
        m1.metric("Unique Jobs Fetched", st.session_state.total_fetched)
        m2.metric(f"Matches (>= {min_score}/10)", len(matches))
        m3.metric("Top Fit Score", f"{matches[0]['score']}/10")

        # --- ACTION BAR: GENERATE / ZIP / CSV ---
        selected_indices = [
            i for i in range(len(matches)) if st.session_state.get(f"sel_{i}", False)
        ]
        ready_job_cvs = {
            k: v for k, v in st.session_state.docx_cache.items() if k.startswith("job_")
        }

        st.write("")
        bar_col1, bar_col2, bar_col3 = st.columns([2, 1.5, 1.5])

        with bar_col1:
            gen_selected = st.button(
                f"Generate CVs for Selected ({len(selected_indices)})",
                type="primary",
                disabled=len(selected_indices) == 0,
                use_container_width=True,
            )

        with bar_col2:
            if ready_job_cvs:
                st.download_button(
                    label=f"Download All ({len(ready_job_cvs)} .zip)",
                    data=build_cvs_zip(ready_job_cvs),
                    file_name="tailored_cvs.zip",
                    mime="application/zip",
                    use_container_width=True,
                )
            else:
                st.button(
                    "Download All (.zip)",
                    disabled=True,
                    use_container_width=True,
                    help="Generate at least one tailored CV to enable ZIP download.",
                )

        with bar_col3:
            st.download_button(
                label="Download Matches (.csv)",
                data=build_matches_csv(matches),
                file_name="job_radar_matches.csv",
                mime="text/csv",
                use_container_width=True,
            )

        if gen_selected:
            if not api_key.strip():
                st.error("Enter your Gemini API key in the sidebar first to generate tailored .docx resumes.")
            else:
                st.session_state.gen_errors = []
                progress = st.progress(0, text="Starting CV generation...")
                total = len(selected_indices)
                for step, idx in enumerate(selected_indices, start=1):
                    cache_key = f"job_{idx}"
                    if cache_key not in st.session_state.docx_cache:
                        job = matches[idx]
                        progress.progress(
                            (step - 1) / total,
                            text=f"Tailoring CV {step}/{total}: {job['title']} at {job['company']}...",
                        )
                        try:
                            fname, fbytes = build_docx_bytes(job, cv_text, api_key)
                            st.session_state.docx_cache[cache_key] = (fname, fbytes)
                        except Exception as e:
                            st.session_state.gen_errors.append(
                                f"{job['title']} at {job['company']} ({type(e).__name__})"
                            )
                    progress.progress(step / total, text=f"Done ({step}/{total})")
                st.rerun()

        if st.session_state.gen_errors:
            st.error(
                "Gemini temporarily failed for: "
                + "; ".join(st.session_state.gen_errors)
                + ". Wait a few seconds and try again."
            )

        st.write("")
        for i, m in enumerate(matches):
            st.markdown(
                f"""
                <div class="job-card">
                    <div class="job-header">
                        <div>
                            <p class="job-title">{m['title']} &middot; {m['company']}</p>
                            <p class="job-meta">{m['location']}</p>
                        </div>
                        {score_pill_html(m['score'])}
                    </div>
                    <div class="job-detail"><strong>Fit:</strong> {m['reason']}</div>
                    <div class="job-detail"><strong>Gaps:</strong> {m['gaps']}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            btn_col1, btn_col2, btn_col3, _ = st.columns([1.1, 1.4, 1.4, 2.1])
            with btn_col1:
                if m.get("url"):
                    st.link_button("View Posting", m["url"], use_container_width=True)

            cache_key = f"job_{i}"
            with btn_col2:
                if cache_key in st.session_state.docx_cache:
                    fname, fbytes = st.session_state.docx_cache[cache_key]
                    st.download_button(
                        label="Download .docx",
                        data=fbytes,
                        file_name=fname,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"dl_{i}",
                        type="primary",
                        use_container_width=True,
                    )
                else:
                    st.checkbox("Select for CV", key=f"sel_{i}")

            note_key = f"note_{i}"
            with btn_col3:
                if st.button("Outreach Note", key=f"btn_note_{i}", use_container_width=True):
                    if not api_key.strip():
                        st.error("Enter your Gemini API key in the sidebar first.")
                    elif note_key not in st.session_state.outreach_cache:
                        with st.spinner("Drafting note..."):
                            try:
                                st.session_state.outreach_cache[note_key] = generate_outreach_note(
                                    m, cv_text, api_key
                                )
                            except Exception as e:
                                st.error(f"Could not generate note ({type(e).__name__}). Try again in a few seconds.")

            if note_key in st.session_state.outreach_cache:
                st.caption("Recruiter / LinkedIn Outreach Note (click top-right icon to copy):")
                st.code(st.session_state.outreach_cache[note_key], language=None)

            st.write("")

# === TAB 2: TAILOR FROM PASTED JD ===
with tab_paste:
    p1, p2 = st.columns(2, gap="medium")
    with p1:
        jd_title = st.text_input("Job Title", "Operations Analyst")
    with p2:
        jd_company = st.text_input("Company", "Target Company")
    jd_text = st.text_area(
        "Job Description",
        height=220,
        placeholder="Paste the full job description here...",
    )

    if st.button("Generate Tailored .docx", type="primary"):
        if not api_key.strip() or not cv_text.strip() or not jd_text.strip():
            st.error("Provide your Gemini API key, CV text, and the job description.")
        else:
            with st.spinner("Tailoring your resume..."):
                try:
                    payload = {"title": jd_title, "company": jd_company, "description": jd_text}
                    fname, fbytes = build_docx_bytes(payload, cv_text, api_key)
                    st.session_state.docx_cache["pasted_jd"] = (fname, fbytes)
                except Exception as e:
                    st.error(
                        f"Gemini temporarily failed while tailoring your resume ({type(e).__name__}). Wait a few seconds and try again."
                    )

    if "pasted_jd" in st.session_state.docx_cache:
        fname, fbytes = st.session_state.docx_cache["pasted_jd"]
        st.download_button(
            label=f"Download {fname}",
            data=fbytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )
