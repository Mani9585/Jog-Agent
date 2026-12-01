# Free Job Hunting Agent

Fetch jobs -> prefilter -> LLM match score -> tailored ATS resume (.docx) -> keyword check -> `output/jobs.csv`
with the apply link and resume file for each match. You review and submit yourself.

## Setup (5 minutes)
1. Install Python 3.10+, then: `pip install -r requirements.txt`
2. Get a free Gemini key at https://aistudio.google.com and set it:
   - Windows (PowerShell): `$env:GEMINI_API_KEY="your_key"`
   - Mac/Linux: `export GEMINI_API_KEY=your_key`
   (No key? Install Ollama, run `ollama pull llama3.1:8b`, then set `LLM_PROVIDER=ollama`.)
3. Edit `profile.json` with your REAL details. Everything in the resume comes only from this file.
   Also set `preferences` (target_titles, locations, min_score).
4. Edit `sources.json`: add Greenhouse board names / Lever company names you want to track.
   The name is in the careers URL, e.g. boards.greenhouse.io/<board>, jobs.lever.co/<company>.

## Run
- `python job_agent.py --fetch-only`   (test job fetching, no AI needed)
- `python job_agent.py --max 5`        (score + tailor up to 5 jobs)

Results: `output/jobs.csv` and `output/resumes/*.docx`.
Check the `flags` column: it lists any number or employer in the tailored resume that is not in your profile.
Fix or discard those resumes before applying.

## Notes
- LinkedIn is not scraped (against their ToS). Turn on LinkedIn/Naukri/Indeed job-alert emails; a Gmail reader can be added later.
- If the Gemini model name changes, set `GEMINI_MODEL` to a current free model.
- Run daily with Windows Task Scheduler or cron.
