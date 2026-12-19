import io
import os
import tempfile

import streamlit as st
from docx import Document
from google import genai

import job_matcher as jm

# --- PAGE CONFIG ---
st.set_page_config(
    page_title="Job Radar | Arka's AI CV Matcher",
    page_icon="🧛‍♂️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# --- CUSTOM CSS ---
st.markdown(
    """
    <style>
    .block-container { padding-top: 2rem; padding-bottom: 3rem; max-width: 1150px; }
    .hero-box {
        background: linear-gradient(135deg, #1E293B 0%, #312E81 100%);
        padding: 1.8rem 2rem;
        border-radius: 14px;
        border: 1px solid rgba(255,255,255,0.08);
        margin-bottom: 1.5rem;
    }
    .hero-title { font-size: 2rem; font-weight: 700; margin: 0; color: #F8FAFC; }
    .hero-sub { font-size: 1rem; color: #CBD5E1; margin-top: 0.4rem; margin-bottom: 0; }
    .job-card {
        background-color: #1E293B;
        border: 1px solid rgba(148, 163, 184, 0.2);
        border-radius: 12px;
        padding: 1.25rem 1.5rem;
        margin-bottom: 1rem;
    }
    .job-header { display: flex; justify-content: space-between; align-items: center; gap: 1rem; flex-wrap: wrap; }
    .job-title { font-size: 1.15rem; font-weight: 700; color: #F8FAFC; margin: 0; }
    .job-meta { font-size: 0.9rem; color: #94A3B8; margin-top: 0.2rem; }
    .badge {
        padding: 0.25rem 0.7rem;
        border-radius: 999px;
        font-size: 0.85rem;
        font-weight: 700;
        white-space: nowrap;
    }
    .badge-high { background: rgba(16, 185, 129, 0.18); color: #34D399; border: 1px solid #10B981; }
    .badge-mid  { background: rgba(59, 130, 246, 0.18); color: #60A5FA; border: 1px solid #3B82F6; }
    .badge-low  { background: rgba(245, 158, 11, 0.18); color: #FBBF24; border: 1px solid #F59E0B; }
    .card-section { margin-top: 0.75rem; font-size: 0.94rem; color: #E2E8F0; line-height: 1.5; }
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


def extract_cv_text(uploaded_file) -> str:
    if uploaded_file.name.lower().endswith(".docx"):
        doc = Document(uploaded_file)
        return "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    return uploaded_file.read().decode("utf-8", errors="ignore")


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


def score_badge_html(score: int) -> str:
    cls = "badge-high" if score >= 8 else ("badge-mid" if score >= 6 else "badge-low")
    return f'<span class="badge {cls}">{score} / 10 Match</span>'


# --- HERO HEADER ---
st.markdown(
    """
    <div class="hero-box">
        <p class="hero-title">🎯 Job Radar</p>
        <p class="hero-sub">Pull recent job postings, see how well they match your CV and export a tailored resume.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# --- SIDEBAR ---
with st.sidebar:
    st.header("⚙️ Configuration")
    api_key = st.text_input(
        "Gemini API Key",
        type="password",
        placeholder="AIza...",
        help="Stored only in your current browser session.",
    )
    st.divider()
    min_score = st.slider("Minimum Match Score", 1, 10, 7)
    max_jobs = st.slider("Max Jobs to Evaluate", 10, 80, 30, step=10)
    include_linkedin_desc = st.toggle(
        "Fetch LinkedIn descriptions",
        value=False,
        help="Off by default to avoid LinkedIn 429 rate limits on shared cloud IPs.",
    )
    st.divider()
    st.caption("Privacy: Your API key and CV are never saved to disk or logged.")

# --- CV INPUT SECTION ---
with st.container(border=True):
    st.subheader("1. Your Resume / CV")
    cv_col1, cv_col2 = st.columns([1, 2])
    with cv_col1:
        uploaded_cv = st.file_uploader("Upload .docx or .txt", type=["docx", "txt"])
    extracted = extract_cv_text(uploaded_cv) if uploaded_cv else ""
    with cv_col2:
        cv_text = st.text_area(
            "Or paste CV text directly (remove phone/address for privacy)",
            value=extracted,
            height=170,
            placeholder="Paste your experience, skills, and education here...",
        )

st.write("")

# --- MAIN TABS ---
tab_scrape, tab_paste = st.tabs(["🔍 Live Job Search", "✨ Tailor From Pasted JD"])

# === TAB 1: LIVE JOB SEARCH ===
with tab_scrape:
    with st.container(border=True):
        c1, c2, c3 = st.columns([2, 2, 1])
        with c1:
            terms_raw = st.text_input(
                "Target Roles (comma-separated)",
                "Operations Analyst, Supply Chain Analyst",
            )
        with c2:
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
            selected_loc = st.selectbox(
                "Primary Location",
                options=POPULAR_LOCATIONS,
                index=0,
            )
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
            run_clicked = st.button("🚀 Find Matches", type="primary", use_container_width=True)

    if run_clicked:
        if not api_key.strip() or not cv_text.strip():
            st.error("Please enter your Gemini API key in the sidebar and provide your CV above.")
        else:
            jm.MY_CV = cv_text
            jm.MIN_SCORE = min_score
            jm.SEARCH_TERMS = [t.strip() for t in terms_raw.split(",") if t.strip()]
            jm.SEARCH_TARGETS = [
                {"location": location, "is_remote": False, "label": location},
                {"location": "India", "is_remote": True, "label": "Remote"},
            ]
            os.environ["GEMINI_API_KEY"] = api_key.strip()
            st.session_state.docx_cache = {}

            with st.status("Running Job Radar pipeline...", expanded=True) as status:
                st.write("Scraping listings from Indeed, LinkedIn, Google, and Naukri...")
                jobs_df = jm.fetch_recent_jobs(include_linkedin_desc=include_linkedin_desc)

                if jobs_df is None or jobs_df.empty:
                    status.update(label="No jobs found.", state="error")
                    st.warning("No listings returned. Try broadening your search terms or use the Pasted JD tab.")
                    st.session_state.matches = []
                    st.session_state.total_fetched = 0
                else:
                    st.session_state.total_fetched = len(jobs_df)
                    subset = jobs_df.head(max_jobs)
                    st.write(f"Fetched {len(jobs_df)} unique jobs. Scoring top {len(subset)} with Gemini...")
                    st.session_state.matches = jm.evaluate_jobs(subset)
                    status.update(
                        label=f"Done! Found {len(st.session_state.matches)} strong matches.",
                        state="complete",
                    )

    # Render persisted results
    if st.session_state.matches:
        matches = st.session_state.matches
        m1, m2, m3 = st.columns(3)
        m1.metric("Unique Jobs Fetched", st.session_state.total_fetched)
        m2.metric(f"Matches (≥ {min_score}/10)", len(matches))
        m3.metric("Top Fit Score", f"{matches[0]['score']} / 10")

        st.write("")
        for i, m in enumerate(matches):
            st.markdown(
                f"""
                <div class="job-card">
                    <div class="job-header">
                        <div>
                            <p class="job-title">{m['title']} — {m['company']}</p>
                            <p class="job-meta">📍 {m['location']}</p>
                        </div>
                        {score_badge_html(m['score'])}
                    </div>
                    <div class="card-section"><strong>Why it fits:</strong> {m['reason']}</div>
                    <div class="card-section"><strong>Gaps to note:</strong> {m['gaps']}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            btn_col1, btn_col2, _ = st.columns([1.2, 1.8, 3])
            with btn_col1:
                if m.get("url"):
                    st.link_button("Apply Now ↗", m["url"], use_container_width=True)
            with btn_col2:
                cache_key = f"job_{i}"
                if cache_key not in st.session_state.docx_cache:
                    if st.button("📄 Tailor Resume (.docx)", key=f"gen_{i}", use_container_width=True):
                        if not api_key.strip():
                            st.error("Enter your Gemini API key in the sidebar first.")
                        else:
                            with st.spinner("Generating tailored .docx..."):
                                fname, fbytes = build_docx_bytes(m, cv_text, api_key)
                                st.session_state.docx_cache[cache_key] = (fname, fbytes)
                                st.rerun()
                else:
                    fname, fbytes = st.session_state.docx_cache[cache_key]
                    st.download_button(
                        label="⬇️ Download Tailored .docx",
                        data=fbytes,
                        file_name=fname,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"dl_{i}",
                        type="primary",
                        use_container_width=True,
                    )
            st.write("")

# === TAB 2: TAILOR FROM PASTED JD ===
with tab_paste:
    with st.container(border=True):
        p1, p2 = st.columns(2)
        with p1:
            jd_title = st.text_input("Job Title", "Operations Analyst")
        with p2:
            jd_company = st.text_input("Company", "Target Company")
        jd_text = st.text_area(
            "Paste Job Description",
            height=220,
            placeholder="Paste the full job description here...",
        )

        if st.button("✨ Generate Tailored Resume", type="primary"):
            if not api_key.strip() or not cv_text.strip() or not jd_text.strip():
                st.error("Please provide your Gemini API key, CV text, and the job description.")
            else:
                with st.spinner("Tailoring your resume with Gemini..."):
                    payload = {"title": jd_title, "company": jd_company, "description": jd_text}
                    fname, fbytes = build_docx_bytes(payload, cv_text, api_key)
                    st.session_state.docx_cache["pasted_jd"] = (fname, fbytes)

        if "pasted_jd" in st.session_state.docx_cache:
            fname, fbytes = st.session_state.docx_cache["pasted_jd"]
            st.success("Your tailored resume is ready!")
            st.download_button(
                label=f"⬇️ Download {fname}",
                data=fbytes,
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
            )
