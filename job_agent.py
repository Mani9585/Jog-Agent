#!/usr/bin/env python3
"""
Free job-hunting agent.
Pipeline: fetch jobs -> prefilter -> LLM score -> tailor resume (DOCX) -> keyword check -> jobs.csv

Usage:
  python job_agent.py                # full run
  python job_agent.py --max 5        # tailor at most 5 jobs this run
  python job_agent.py --fetch-only   # just list fetched jobs (no LLM needed)

LLM (free): set GEMINI_API_KEY (aistudio.google.com) or LLM_PROVIDER=ollama.
"""
import argparse, csv, html, json, os, re, sys, time
import xml.etree.ElementTree as ET
from pathlib import Path

import requests
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, Inches

BASE = Path(__file__).parent


def load_env():
    """Read KEY=VALUE lines from .env next to this script (no extra package needed)."""
    p = BASE / ".env"
    if not p.exists():
        alt = list(BASE.glob(".env*"))
        hint = f" Found instead: {[a.name for a in alt]} - rename it to exactly '.env'." if alt else ""
        print(f"[env] No .env file in {BASE}.{hint}")
        return
    for line in p.read_text(encoding="utf-8-sig").splitlines():   # utf-8-sig strips Notepad's BOM
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        if line.lower().startswith("export "):
            line = line[7:]
        k, v = line.split("=", 1)
        k, v = k.strip(), v.strip().strip('"').strip("'")
        if v and not os.environ.get(k):          # also overrides empty variables already in the shell
            os.environ[k] = v
    print(f"[env] Loaded {p} | GEMINI_API_KEY {'found' if os.environ.get('GEMINI_API_KEY') else 'MISSING'}")


load_env()
OUT = BASE / "output"
RESUMES = OUT / "resumes"
CSV_PATH = OUT / "jobs.csv"
SEEN_PATH = OUT / "seen.json"
UA = {"User-Agent": "Mozilla/5.0 (personal job-search script)"}

PROVIDER = os.getenv("LLM_PROVIDER", "gemini")           # gemini | ollama
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "auto")   # "auto" = discover a working Flash model
OLLAMA_MODEL = os.getenv("OLLAMA_MODEL", "llama3.1:8b")


# ----------------------------------------------------------------- helpers
def strip_html(s):
    s = re.sub(r"<[^>]+>", " ", s or "")
    return re.sub(r"\s+", " ", html.unescape(s)).strip()


def load_json(path, default=None):
    p = Path(path)
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else default


def slug(s):
    return re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-")[:50]


# ------------------------------------------------------------- job sources
def job(title, company, location, url, desc, source):
    return {"title": title.strip(), "company": company.strip(), "location": location.strip(),
            "url": url, "description": strip_html(desc)[:6000], "source": source}


def fetch_remoteok():
    r = requests.get("https://remoteok.com/api", headers=UA, timeout=30)
    r.raise_for_status()
    return [job(j.get("position", ""), j.get("company", ""), j.get("location") or "Remote",
                j.get("url", ""), j.get("description", ""), "remoteok")
            for j in r.json() if isinstance(j, dict) and j.get("position")]


def fetch_wwr(feed_url):
    r = requests.get(feed_url, headers=UA, timeout=30)
    r.raise_for_status()
    out = []
    for item in ET.fromstring(r.content).iter("item"):
        full = (item.findtext("title") or "")
        company, _, title = full.partition(":")
        if not title:
            company, title = "", full
        out.append(job(title, company, item.findtext("region") or "Remote",
                       item.findtext("link") or "", item.findtext("description") or "", "weworkremotely"))
    return out


def fetch_greenhouse(board):
    r = requests.get(f"https://boards-api.greenhouse.io/v1/boards/{board}/jobs?content=true",
                     headers=UA, timeout=30)
    r.raise_for_status()
    return [job(j["title"], board, (j.get("location") or {}).get("name", ""),
                j["absolute_url"], html.unescape(j.get("content", "")), "greenhouse")
            for j in r.json().get("jobs", [])]


def fetch_lever(company):
    r = requests.get(f"https://api.lever.co/v0/postings/{company}?mode=json", headers=UA, timeout=30)
    r.raise_for_status()
    return [job(j["text"], company, (j.get("categories") or {}).get("location", ""),
                j["hostedUrl"], j.get("descriptionPlain", ""), "lever")
            for j in r.json()]


def fetch_adzuna(cfg):
    app_id, app_key = os.getenv("ADZUNA_APP_ID"), os.getenv("ADZUNA_APP_KEY")
    if not (app_id and app_key):
        print("  adzuna: set ADZUNA_APP_ID / ADZUNA_APP_KEY in .env (free at developer.adzuna.com)")
        return []
    queries = cfg["what"] if isinstance(cfg["what"], list) else [cfg["what"]]
    out = []
    for q in queries:
        r = requests.get(f"https://api.adzuna.com/v1/api/jobs/{cfg['country']}/search/1",
                         params={"app_id": app_id, "app_key": app_key, "what": q,
                                 "where": cfg.get("where", ""), "results_per_page": 50},
                         headers=UA, timeout=30)
        r.raise_for_status()
        out += [job(j["title"], (j.get("company") or {}).get("display_name", ""),
                    (j.get("location") or {}).get("display_name", ""),
                    j["redirect_url"], j.get("description", ""), "adzuna")
                for j in r.json().get("results", [])]
    return out


def fetch_all(sources):
    jobs = []
    tasks = []
    if sources.get("remoteok"):
        tasks.append(("remoteok", fetch_remoteok))
    for f in sources.get("weworkremotely_feeds", []):
        tasks.append((f"wwr {f.split('/')[-1]}", lambda f=f: fetch_wwr(f)))
    for b in sources.get("greenhouse_boards", []):
        tasks.append((f"greenhouse:{b}", lambda b=b: fetch_greenhouse(b)))
    for c in sources.get("lever_companies", []):
        tasks.append((f"lever:{c}", lambda c=c: fetch_lever(c)))
    if sources.get("adzuna", {}).get("enabled"):
        tasks.append(("adzuna", lambda: fetch_adzuna(sources["adzuna"])))
    for name, fn in tasks:
        try:
            got = fn()
            print(f"  {name}: {len(got)} jobs")
            jobs += got
        except Exception as e:
            print(f"  {name}: FAILED ({e})")
    return jobs


def prefilter(jobs, prefs, seen):
    titles = [t.lower() for t in prefs.get("target_titles", [])]
    bad = [t.lower() for t in prefs.get("exclude_title_words", [])]
    locs = [l.lower() for l in prefs.get("locations", [])]
    keep, urls = [], set()
    drop = {"already seen/duplicate": 0, "title not matching": 0, "excluded word": 0, "location": 0}
    for j in jobs:
        t, loc = j["title"].lower(), j["location"].lower()
        if j["url"] in seen or j["url"] in urls or not j["url"]:
            drop["already seen/duplicate"] += 1
        elif titles and not any(w in t for w in titles):
            drop["title not matching"] += 1
        elif any(w in t for w in bad):
            drop["excluded word"] += 1
        elif locs and loc and not any(l in loc for l in locs):
            drop["location"] += 1
        else:
            urls.add(j["url"])
            keep.append(j)
    print("  filtered out: " + ", ".join(f"{k}={v}" for k, v in drop.items()))
    return keep


# --------------------------------------------------------------------- LLM

_MODEL_CACHE = {}
GEMINI_BASE = "https://generativelanguage.googleapis.com/v1beta"


def pick_model(key):
    """Google retires model names often, so ask the API which models this key can use."""
    if "m" in _MODEL_CACHE:
        return _MODEL_CACHE["m"]
    if GEMINI_MODEL != "auto":
        _MODEL_CACHE["m"] = GEMINI_MODEL
        return GEMINI_MODEL
    r = requests.get(f"{GEMINI_BASE}/models", params={"pageSize": 200},
                     headers={"x-goog-api-key": key}, timeout=30)
    r.raise_for_status()
    bad = re.compile(r"tts|image|embed|live|audio|omni|banana|robot|computer|decision|veo|imagen|learnlm|gemma|aqa")
    names = [m["name"].split("/")[-1] for m in r.json().get("models", [])
             if "generateContent" in m.get("supportedGenerationMethods", [])]
    names = [n for n in names if n.startswith("gemini") and not bad.search(n)]
    stable = [n for n in names if not re.search(r"preview|exp|latest", n)] or names
    lite = sorted([n for n in stable if "flash-lite" in n], reverse=True)
    flash = sorted([n for n in stable if "flash" in n and "lite" not in n], reverse=True)
    choice = (lite or flash or stable or [None])[0]
    if not choice:
        sys.exit("No usable Gemini model found for this key. Check the key in aistudio.google.com.")
    print(f"[llm] Using Gemini model: {choice}  (set GEMINI_MODEL in .env to override)")
    _MODEL_CACHE["m"] = choice
    return choice


def llm_json(prompt, retries=4):
    for attempt in range(retries):
        try:
            if PROVIDER == "ollama":
                r = requests.post("http://localhost:11434/api/chat", timeout=300, json={
                    "model": OLLAMA_MODEL, "stream": False, "format": "json",
                    "messages": [{"role": "user", "content": prompt}]})
                r.raise_for_status()
                text = r.json()["message"]["content"]
            else:
                key = os.environ["GEMINI_API_KEY"]
                model = pick_model(key)
                r = requests.post(f"{GEMINI_BASE}/models/{model}:generateContent",
                                  headers={"x-goog-api-key": key}, timeout=120,
                                  json={"contents": [{"parts": [{"text": prompt}]}],
                                        "generationConfig": {"responseMimeType": "application/json"}})
                if r.status_code == 429:
                    print("    rate limit hit, waiting...")
                    time.sleep(20 * (attempt + 1))
                    continue
                if r.status_code == 404:
                    global GEMINI_MODEL
                    print(f"    Model '{model}' no longer exists; auto-selecting a current one...")
                    GEMINI_MODEL = "auto"         # ignore the retired name from .env
                    _MODEL_CACHE.clear()
                    continue
                if not r.ok:
                    msg = r.text[:300].replace(key, "***")
                    print(f"    Gemini HTTP {r.status_code}: {msg}")
                    time.sleep(5)
                    continue
                text = r.json()["candidates"][0]["content"]["parts"][0]["text"]
            return json.loads(re.sub(r"^```(?:json)?|```$", "", text.strip(), flags=re.M).strip())
        except KeyError as e:
            sys.exit(f"Missing env var {e}. Set GEMINI_API_KEY or use LLM_PROVIDER=ollama.")
        except Exception as e:
            print(f"    LLM error ({type(e).__name__}); retrying...")
            time.sleep(5)
    return None


SCORE_PROMPT = """You are a strict recruiter. Compare the candidate to the job.
Return ONLY JSON: {{"score": 0-100, "reasons": "one sentence",
"missing_skills": ["..."], "keywords": ["10-20 important ATS keywords/skills/tools from the job description"]}}

CANDIDATE:
{profile}

JOB: {title} at {company} ({location})
{description}"""

TAILOR_PROMPT = """Tailor the candidate's resume for this job.
STRICT RULES:
- Use ONLY facts, employers, titles, dates, numbers and skills present in the candidate JSON. Never invent anything.
- You may reorder, trim, and reword bullets so they mirror the job's terminology (use these keywords where truthful: {keywords}).
- Put the most relevant skills, experience and projects first.
- Keep it to one page worth of content.
Return ONLY JSON with this shape:
{{"summary": "2-3 lines", "skills": ["..."],
"experience": [{{"company": "", "title": "", "dates": "", "bullets": ["..."]}}],
"projects": [{{"name": "", "bullets": ["..."]}}],
"education": [{{"school": "", "degree": "", "dates": ""}}],
"certifications": ["..."]}}

CANDIDATE:
{profile}

JOB: {title} at {company}
{description}"""


def score_job(j, profile):
    return llm_json(SCORE_PROMPT.format(profile=json.dumps(profile_core(profile)), title=j["title"],
                                        company=j["company"], location=j["location"],
                                        description=j["description"][:4500]))


def tailor_resume(j, profile, keywords):
    return llm_json(TAILOR_PROMPT.format(keywords=", ".join(keywords), profile=json.dumps(profile_core(profile)),
                                         title=j["title"], company=j["company"],
                                         description=j["description"][:4500]))


def profile_core(profile):
    return {k: v for k, v in profile.items() if k != "preferences"}


# ------------------------------------------------------ checks and export
def resume_text(r):
    parts = [r.get("summary", ""), " ".join(r.get("skills", []))]
    for e in r.get("experience", []):
        parts += [e.get("title", ""), e.get("company", "")] + e.get("bullets", [])
    for p in r.get("projects", []):
        parts += [p.get("name", "")] + p.get("bullets", [])
    parts += [e.get("degree", "") for e in r.get("education", [])] + r.get("certifications", [])
    return "\n".join(parts)


def keyword_coverage(text, keywords):
    low = text.lower()
    hit = [k for k in keywords if k.lower() in low]
    return (round(100 * len(hit) / len(keywords)) if keywords else 0), [k for k in keywords if k not in hit]


def unsupported_facts(resume, profile):
    """Flag numbers and employers in the tailored resume that are not in the master profile."""
    src = json.dumps(profile_core(profile)).lower()
    flags = []
    for n in set(re.findall(r"\d[\d,.]*%?", resume_text(resume))):
        if n.lower() not in src:
            flags.append(f"number '{n}'")
    for e in resume.get("experience", []):
        if e.get("company", "").lower() not in src:
            flags.append(f"company '{e.get('company')}'")
    return flags


def build_docx(profile, r, path):
    doc = Document()
    for s in doc.sections:
        s.left_margin = s.right_margin = Inches(0.8)
        s.top_margin = s.bottom_margin = Inches(0.7)
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Calibri", Pt(10.5)
    st.paragraph_format.space_after = Pt(2)

    def para(text="", bold=False, size=None, align=None, after=None):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.bold = bold
        if size:
            run.font.size = Pt(size)
        if align:
            p.alignment = align
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        return p

    def heading(text):
        p = para(text.upper(), bold=True, size=11.5, after=2)
        p.paragraph_format.space_before = Pt(8)

    def bullet(text):
        doc.add_paragraph(text, style="List Bullet").paragraph_format.space_after = Pt(1)

    para(profile["name"], bold=True, size=18, align=WD_ALIGN_PARAGRAPH.CENTER, after=0)
    contact = " | ".join(x for x in [profile.get("email"), profile.get("phone"), profile.get("location"),
                                      *profile.get("links", [])] if x)
    para(contact, align=WD_ALIGN_PARAGRAPH.CENTER)

    if r.get("summary"):
        heading("Summary")
        para(r["summary"])
    if r.get("skills"):
        heading("Skills")
        para(", ".join(r["skills"]))
    if r.get("experience"):
        heading("Experience")
        for e in r["experience"]:
            para(f"{e.get('title', '')} - {e.get('company', '')}  ({e.get('dates', '')})", bold=True, after=1)
            for b in e.get("bullets", []):
                bullet(b)
    if r.get("projects"):
        heading("Projects")
        for p in r["projects"]:
            para(p.get("name", ""), bold=True, after=1)
            for b in p.get("bullets", []):
                bullet(b)
    if r.get("education"):
        heading("Education")
        for e in r["education"]:
            para(f"{e.get('degree', '')} - {e.get('school', '')}  ({e.get('dates', '')})")
    if r.get("certifications"):
        heading("Certifications")
        para(", ".join(r["certifications"]))
    doc.save(path)


# -------------------------------------------------------------------- main
def process(j, profile, prefs, w, force=False, min_score=None):
    """Score one job; if it clears the bar (or force=True), tailor a resume and write a CSV row."""
    print(f"Scoring: {j['title']} @ {j['company']}")
    s = score_job(j, profile)
    time.sleep(4)  # stay under free-tier rate limits
    threshold = prefs.get("min_score", 70) if min_score is None else min_score
    if not s:
        print("  no LLM result")
        return False
    print(f"  score {s.get('score')} - {s.get('reason') or s.get('reasons', '')}")
    if not force and s.get("score", 0) < threshold:
        print(f"  skipped (below {threshold})")
        return False
    kws = s.get("keywords", [])
    r = tailor_resume(j, profile, kws)
    time.sleep(4)
    if not r:
        return False
    cov, missing = keyword_coverage(resume_text(r), kws)
    flags = unsupported_facts(r, profile)
    path = RESUMES / f"{slug(j['company'])}_{slug(j['title'])}.docx"
    build_docx(profile, r, path)
    w.writerow([s.get("score"), j["title"], j["company"], j["location"], j["url"], str(path),
                f"{cov}%", "; ".join(missing), "; ".join(flags), s.get("reasons", ""), "to_apply"])
    print(f"  RESUME -> {path.name} | keywords {cov}% | missing: {missing or 'none'} | flags: {flags or 'none'}")
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--max", type=int, default=10, help="max jobs to score+tailor per run")
    ap.add_argument("--min-score", type=int, help="override min_score from profile.json for this run")
    ap.add_argument("--fetch-only", action="store_true")
    ap.add_argument("--reset-seen", action="store_true", help="forget previously processed jobs")
    ap.add_argument("--jd", help="text file with a job description you copied (LinkedIn/Naukri/anywhere)")
    ap.add_argument("--title", default="Target Role")
    ap.add_argument("--company", default="Company")
    ap.add_argument("--url", default="", help="apply link, saved in the CSV")
    ap.add_argument("--profile", default=str(BASE / "profile.json"))
    args = ap.parse_args()

    profile = load_json(args.profile)
    sources = load_json(BASE / "sources.json", {})
    prefs = profile.get("preferences", {})
    RESUMES.mkdir(parents=True, exist_ok=True)
    if args.reset_seen and SEEN_PATH.exists():
        SEEN_PATH.unlink()
    seen = set(load_json(SEEN_PATH, []))
    new_file = not CSV_PATH.exists()

    def open_csv():
        f = open(CSV_PATH, "a", newline="", encoding="utf-8")
        w = csv.writer(f)
        if new_file:
            w.writerow(["score", "title", "company", "location", "apply_url", "resume_file",
                        "keyword_coverage", "missing_keywords", "flags", "reason", "status"])
        return f, w

    # Mode A: you paste a job description, always get a tailored resume
    if args.jd:
        text = Path(args.jd).read_text(encoding="utf-8-sig")
        j = job(args.title, args.company, "", args.url, text, "manual")
        f, w = open_csv()
        with f:
            process(j, profile, prefs, w, force=True)
        print(f"\nDone. See {RESUMES} and {CSV_PATH}")
        return

    # Mode B: automatic search
    print("Fetching jobs...")
    jobs = prefilter(fetch_all(sources), prefs, seen)
    print(f"{len(jobs)} new jobs after prefilter\n")
    if args.fetch_only:
        for j in jobs[:50]:
            print(f"- {j['title']} @ {j['company']} [{j['location']}] {j['url']}")
        return

    done = 0
    f, w = open_csv()
    with f:
        for j in jobs:
            if done >= args.max:
                break
            seen.add(j["url"])
            if process(j, profile, prefs, w, min_score=args.min_score):
                done += 1
            f.flush()
    SEEN_PATH.write_text(json.dumps(sorted(seen)))
    print(f"\nDone. {done} tailored resumes. Open {CSV_PATH}")


if __name__ == "__main__":
    main()
