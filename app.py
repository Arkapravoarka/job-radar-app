import io
import os
import tempfile
import streamlit as st
from google import genai
import job_matcher as jm

st.set_page_config(page_title="Job Radar", layout="wide")
st.title("Job Radar — CV Matcher & Tailored .docx")

with st.sidebar:
    api_key = st.text_input("Gemini API Key", type="password", help="Used only for your current session.")
    min_score = st.slider("Minimum fit score", 1, 10, 7)
    max_jobs = st.slider("Max jobs to score", 10, 100, 40, step=10)
    include_linkedin_desc = st.checkbox("Fetch LinkedIn descriptions (slower / 429 risk)", value=False)

cv_text = st.text_area("Paste your CV text (remove phone/address)", height=220)

tab_scrape, tab_paste = st.tabs(["Live Job Search", "Tailor From Pasted JD"])

with tab_scrape:
    col1, col2 = st.columns(2)
    with col1:
        terms_raw = st.text_input("Search terms (comma-separated)", "Operations Analyst, Supply Chain Analyst")
    with col2:
        location = st.text_input("Location", "Bengaluru, Karnataka, India")

    if st.button("Run Match", type="primary"):
        if not api_key.strip() or not cv_text.strip():
            st.error("Enter both a Gemini API key and your CV text.")
            st.stop()

        jm.MY_CV = cv_text
        jm.MIN_SCORE = min_score
        jm.SEARCH_TERMS = [t.strip() for t in terms_raw.split(",") if t.strip()]
        jm.SEARCH_TARGETS = [
            {"location": location, "is_remote": False, "label": location},
            {"location": "India", "is_remote": True, "label": "Remote"},
        ]

        # Temporarily set env only if your functions read os.environ
        os.environ["GEMINI_API_KEY"] = api_key.strip()

        with st.spinner("Scraping listings..."):
            jobs_df = jm.fetch_recent_jobs()

        if jobs_df is None or jobs_df.empty:
            st.warning("No jobs returned. Try the 'Tailor From Pasted JD' tab or adjust search terms.")
            st.stop()

        jobs_df = jobs_df.head(max_jobs)
        st.info(f"Scoring up to {len(jobs_df)} listings...")

        progress = st.progress(0.0)
        matches = jm.evaluate_jobs(jobs_df)
        progress.progress(1.0)

        st.success(f"Found {len(matches)} matches at or above {min_score}/10.")
        client = genai.Client(api_key=api_key.strip())

        for i, m in enumerate(matches[:5]):
            with st.expander(f"[{m['score']}/10] {m['title']} — {m['company']}", expanded=(i == 0)):
                st.write(f"**Location:** {m['location']}")
                st.write(f"**Why it fits:** {m['reason']}")
                st.write(f"**Gaps:** {m['gaps']}")
                if m.get("url"):
                    st.link_button("Open Job Posting", m["url"])

                if m.get("description"):
                    with tempfile.TemporaryDirectory() as tmpdir:
                        orig_cwd = os.getcwd()
                        try:
                            os.chdir(tmpdir)
                            path = jm.generate_tailored_docx(m, cv_text, client)
                            with open(path, "rb") as f:
                                buf = io.BytesIO(f.read())
                        finally:
                            os.chdir(orig_cwd)

                    st.download_button(
                        label=f"Download Tailored .docx ({m['company']})",
                        data=buf.getvalue(),
                        file_name=os.path.basename(path),
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"dl_{i}",
                    )

with tab_paste:
    jd_title = st.text_input("Job Title", "Operations Analyst")
    jd_company = st.text_input("Company", "Target Company")
    jd_text = st.text_area("Paste Job Description", height=200)

    if st.button("Generate Tailored .docx"):
        if not api_key.strip() or not cv_text.strip() or not jd_text.strip():
            st.error("Provide API key, CV text, and job description.")
            st.stop()

        client = genai.Client(api_key=api_key.strip())
        job_payload = {"title": jd_title, "company": jd_company, "description": jd_text}

        with tempfile.TemporaryDirectory() as tmpdir:
            orig_cwd = os.getcwd()
            try:
                os.chdir(tmpdir)
                path = jm.generate_tailored_docx(job_payload, cv_text, client)
                with open(path, "rb") as f:
                    buf = io.BytesIO(f.read())
            finally:
                os.chdir(orig_cwd)

        st.download_button(
            label="Download Tailored .docx",
            data=buf.getvalue(),
            file_name=os.path.basename(path),
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
