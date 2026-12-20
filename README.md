# Job Radar

<img width="1470" height="757" alt="Screenshot 2026-12-20 at 07 12 26" src="https://github.com/user-attachments/assets/0ca7d398-6666-4ab9-a3c4-657a80f4d246" />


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

## Notes & Privacy
- **Your API key and CV text are kept in session memory only and are never saved to disk or logged.

- **LinkedIn full-description fetching is disabled by default to avoid 429 rate-limiting on shared cloud IPs.
