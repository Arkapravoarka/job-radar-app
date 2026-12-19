# Job Radar

Pull recent job postings, see how well they match your CV, and export a tailored `.docx` resume.

**Live App:** [jobradarcv.streamlit.app](https://jobradarcv.streamlit.app/)

## Features

- **Live Job Search:** Scrapes recent listings (last 24 hours) across Indeed, LinkedIn, Google, and Naukri using `python-jobspy`.
- **CV Fit Scoring:** Evaluates each role against your resume using Gemini (`gemini-3.5-flash-lite`) with a 1–10 fit score, rationale, and identified skill gaps.
- **Tailored `.docx` Export:** Generates role-specific, ATS-friendly Word resumes without fabricating experience or skills.
- **Direct JD Tailoring:** Paste any job description directly to generate a tailored `.docx` without running a live scrape.
- **Resume Upload:** Supports `.docx` and `.txt` uploads alongside plain text paste.

## Tech Stack

- **Frontend:** Streamlit
- **Job Scraping:** `python-jobspy`, `pandas`
- **LLM & Structured Outputs:** `google-genai`, `pydantic`
- **Document Generation:** `python-docx`

## Run Locally

1. Clone the repository:
   ```bash
   git clone [https://github.com/Arkapravoarka/job-radar-app.git](https://github.com/Arkapravoarka/job-radar-app.git)
   cd job-radar-app

## Configuration
- **Bring Your Own Key: Enter a Google AI Studio Gemini API key in the sidebar.

- **Shared Key (Optional): When deploying on Streamlit Community Cloud, you can add GEMINI_API_KEY = "your-key" under App Settings > Secrets.

## Notes & Privacy
- **Your API key and CV text are kept in session memory only and are never saved to disk or logged.

- **LinkedIn full-description fetching is disabled by default to avoid 429 rate-limiting on shared cloud IPs.
