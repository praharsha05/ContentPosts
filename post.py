"""Daily Instagram content bot for @analyst_shubhi - single-file Streamlit app (Gemini).

v3 - dynamic + reach-focused
  * Every Generate click is a fresh Gemini call (unique cache nonce) with per-run variety seeds.
  * Covers promise a countable outcome ("*40* Python programs for data jobs"); slides deliver worked depth.
  * Three locked visual templates mapped to content type.
  * Pack posts are built from structured items, so the cover count always matches the slides,
    and the same items become a lead-magnet .docx ("Comment PDF").
  * Reel scripts include big on-screen caption overlays (top/bottom).
  * Real fonts: drop TTFs into a ./fonts folder (see FONT_FILES). Falls back to DejaVu. Diagnostics panel in the UI.
  * Topic history is saved to a JSON file so topics do not repeat after a restart.
"""
import io, json, math, os, random, re, uuid, zipfile, datetime as dt
from functools import lru_cache
from pathlib import Path
from zoneinfo import ZoneInfo

import streamlit as st

PIP_NAMES = {"docx": "python-docx", "google": "google-genai", "PIL": "Pillow"}
try:
    from docx import Document
    from docx.shared import Pt
    from google import genai
    from google.genai import types
    from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont
except ModuleNotFoundError as e:  # Streamlit Cloud hides the real error, so show it here
    missing = (e.name or "").split(".")[0]
    st.error(f"Missing Python package: **{e.name}**  (pip name: `{PIP_NAMES.get(missing, missing)}`)")
    st.markdown(
        "Fix: make sure **`requirements.txt`** is in your GitHub repo, in the same folder as `app.py`, "
        "and contains:\n```\ngoogle-genai>=1.0.0\npython-docx>=1.1.0\nstreamlit>=1.50.0\nPillow>=10.1.0\n```\n"
        "Then open **Manage app -> Reboot app**."
    )
    st.stop()

st.set_page_config(page_title="Daily Content Bot", page_icon="📊", layout="centered")

IST = ZoneInfo("Asia/Kolkata")


def now_ist() -> dt.datetime:
    return dt.datetime.now(IST)


# ======================= EDIT THIS: your creator profile =======================
DEFAULT_PROFILE = """
Name: Shubhanshi | Handle: @analyst_shubhi | ~70k followers | Data Analyst based in Hyderabad
Mission: help people bridge the gap between learning and getting hired in data.
Audience: aspiring and junior data analysts / data engineers, career switchers, freshers, interview-preppers.
AUDIENCE LEVEL: Intermediate. Most followers are students, freshers and career switchers in their initial months. Topics must be basic, practical and everyday.
Topics she covers: SQL, Power BI/DAX, Excel, Python (pip/uv), statistics, data engineering (Spark, Airflow,
Kafka, dbt, Delta Lake, lakehouse), GenAI / LLMs / AI agents / Claude workflows for analysts, interview prep, roadmaps and what ever is needed to help people gain knowledge.

VOICE (learned from her real captions):
- Clean, simple English. Confident, encouraging, practical. No Hinglish, no slang.
- Line 1 is a hook: a bold claim, a contrast eg: ("pip is the past. uv is the future."), a challenge
  ("This query runs with no error... but gives NO output!") or a "Stop doing X" statement.
- Emojis as signposts: 📌 save, 📊 analytics, 🔥 energy, 👇 comments, ✅ lists, 💻 SQL. Not overloaded.
- Honest about AI: "always double-check the results".
- Philosophy: "Don't memorize, understand why and when"; "Build concepts, not just projects."

CAPTION PATTERNS SHE USES:
1. Hook line + what's inside + "📌 Save this and share it with a friend who is starting in data." + a
   question: "Which stage are you on right now? Tell me below 👇".
2. Lead magnet: 'Comment "PDF" / "GENAI" to get the guide/resource.'
3. Challenge post: broken SQL query -> "Can you find the bug?" 
4. Tool/cheat-sheet carousels: "Swipe for the cheat sheet 👉".
5. Short hashtag set (3-6) like #SQL #LearnSQL #dataengineering, or none.


CONTENT STRATEGY (important, this is what drives reach):
- The COVER stops the scroll. It promises a clear, COUNTABLE outcome tied to a job: "40 Python interview Questions",
  "Don't sit in a SQL interview without these 9 must concepts", "Excel vs Power BI", "Core Technical Topics" etc. Short, bold, specific.
- The INSIDE delivers worked depth: real questions, short code that runs, plain-word answers, what to say in
  an interview. The cover is broad and countable; every slide is concrete.
- Audience is mostly early careers and job switchers preparing for interviews. Everyday examples:
  food delivery orders, student marks, shop sales, cricket / IPL scores.
- Every post is reusable reference material people will SAVE and SEND to a friend.
- Slides are DENSE: concept cards per slide (name, everyday analogy, tiny code), so every swipe feels packed with value.

AVOID: invented statistics, salary numbers, "X% of interviews" claims, tool bashing, get-rich-quick tone.
Numbers are allowed only when they count what the post actually contains (items, days, slides).
"""

# Weekly plan. ctype drives the prompt structure and the default visual template.
#   pack    -> cover + one slide per item (built from structured items) + closing slide
#   versus  -> "X vs Y" comparison carousel
#   ai      -> AI-for-analysts walkthrough
#   plan    -> roadmap / N-day plan
# fmt is the default format; the UI can override it.
WEEKDAY_THEMES = {
    "Mon - SQL interview pack": dict(
        ctype="pack", fmt="Carousel",
        desc='Explain SQL Topics with visuals and diagrams if needed. Each card: the concept name, crisp explanation, an everyday analogy with a query snippet (if possible), and ensure it is clear and technical stuff is not left out ',
        patterns='"<N> SQL <things> that <outcome>" | "How I would explain this to a 6-year-old about these <N> <things>" |.'
                 '"Your course skipped this"'),
    "Tue - Excel & Power BI cheat sheet": dict(
        ctype="pack", fmt="Carousel",
        desc='A cheat-sheet pack of 12 or 18 cards: Excel formulas, shortcuts or basic DAX measures analysts use every week. Each card: the name, a one-line everyday analogy, and the exact formula as the code chip.',
        patterns='"<N> Excel formulas that <outcome>" | "<N> DAX measures every Power BI job uses" | '
                 '"Stop doing <slow thing>. Use these <N>"'),
    "Wed - Data Analyst vs ...": dict(
        ctype="versus", fmt="Carousel",
        desc="Data Analyst vs a related role (Business Analyst, Data Engineer, Data Scientist, BI Developer, "
             "Financial Analyst, MIS Executive, Product Analyst). Same company, different questions. "
             "No salary numbers.",
        patterns='"Data Analyst vs <Role>" | "Data Analyst vs <Role>: *which one* fits you?"'),
    "Thu - Python & pandas pack": dict(
        ctype="pack", fmt="Carousel",
        desc='A pack of 12 or 18 beginner pandas / Python cards (load a CSV, head, filter rows, groupby, missing values, merge, sort). Each card: the function name, an everyday analogy (class register, shop bills) and a 1-3 line code chip.',
        patterns='"<N> pandas lines you\'ll write in every analysis" | "Don\'t face a Python round without these <N> '
                 'programs" | "<N> Python programs to get into data jobs"'),
    "Fri - AI for analysts (face reel)": dict(
        ctype="ai", fmt="Reel",
        desc="One practical way an analyst uses AI (Claude / ChatGPT) for SQL, Excel formulas or cleaning data, with "
             "a check step and an honest limitation. Talking-head reel with big caption overlays.",
        patterns='"How I\'d explain <AI idea> to a 5-year-old" | "Stop <old habit>. Ask AI this instead" | '
                 '"If I had <time> for <task>..."'),
    "Sat - Interview Q&A pack": dict(
        ctype="pack", fmt="Carousel",
        desc='A pack of 12 or 18 common fresher interview questions on statistics, analytics basics, Excel or SQL concepts. Each card: the question in 3-6 words, a plain-word model answer, and a tiny example if useful.',
        patterns='"Don\'t sit in a data analyst interview without these <N> answers" | '
                 '"<N> interview questions that feel easy until you answer them"'),
    "Any day - Skills deck (reference style)": dict(
        ctype="deck", fmt="Carousel",
        desc="A deep-dive carousel in the premium reference look: poster cover, a why-it-matters slide, a skill-map "
             "diagram, then one full slide per skill (what it is, why you need it, a tested example, 3 things to learn, "
             "a common mistake, what to say in an interview, one thing to do today) and a closing plan. 10-13 slides.",
        patterns='"Don\'t just learn <tool>. These <N> skills matter too" | "<N> <tool> skills every fresher needs" | '
                 '"<N> things interviewers expect you to know about <topic>"'),
    "Sun - Roadmap / N-day plan": dict(
        ctype="plan", fmt="Carousel",
        desc="A realistic beginner roadmap or N-day plan (SQL in 30 days, Power BI in 30 days, Python for analysts "
             "in 21 days, Excel in 21 days). 5-7 phases; each says what to study, what to practice, and the small "
             "output to finish.",
        patterns='"<Tool> in <N> days, *job-ready*" | "Analyst to data scientist in <N> days. The exact order"'),
}
TEMPLATE_FOR_CTYPE = {"pack": "Interview Pack", "versus": "Explainer", "ai": "Explainer", "plan": "Plan", "deck": "Deep Dive"}

# Variety seeds: a few random directions are offered to the model on every run so topics keep changing.
SEEDS = {
    "Mon - SQL interview pack": ["joins", "GROUP BY and HAVING", "NULL handling", "window functions", "CASE WHEN",
        "subqueries vs CTEs", "string and date functions", "finding duplicates", "UNION vs JOIN", "top-N per group",
        "running totals", "self joins", "DISTINCT and COUNT", "WHERE vs HAVING"],
    "Tue - Excel & Power BI cheat sheet": ["lookup formulas", "text formulas", "date formulas", "pivot tables",
        "conditional formatting", "basic DAX measures", "time intelligence DAX", "data cleaning shortcuts",
        "choosing charts", "keyboard shortcuts", "logical formulas (IF, IFS)", "SUMIFS / COUNTIFS family"],
    "Wed - Data Analyst vs ...": ["Business Analyst", "Data Engineer", "Data Scientist", "BI Developer",
        "Financial Analyst", "MIS Executive", "Product Analyst", "Marketing Analyst", "Operations Analyst"],
    "Thu - Python & pandas pack": ["loading data", "filtering rows", "groupby", "missing values", "merge and join",
        "string cleaning", "datetime handling", "sorting and ranking", "pivot_table", "apply and lambda",
        "reading Excel and JSON", "basic Python for analysts"],
    "Fri - AI for analysts (face reel)": ["writing SQL with AI", "debugging a query with AI", "Excel formulas with AI",
        "cleaning messy data with AI", "explaining a dashboard to a manager", "interview prep with AI",
        "checking AI answers", "summarising a CSV with AI", "learning a new tool faster"],
    "Sat - Interview Q&A pack": ["statistics basics", "SQL concepts", "Excel scenarios", "KPIs and metrics",
        "data cleaning", "dashboard design", "behavioural questions", "case-study questions",
        "Power BI basics", "Python basics", "resume and project questions"],
    "Any day - Skills deck (reference style)": ["AI skills for SQL people", "SQL skills beyond SELECT", "Excel skills for analysts",
        "Power BI skills", "Python skills for analysts", "analytical thinking skills", "interview skills for analysts",
        "data cleaning skills", "dashboard design skills", "statistics skills for analysts"],
    "Sun - Roadmap / N-day plan": ["SQL in 30 days", "Power BI in 30 days", "Python for analysts in 21 days",
        "Excel in 21 days", "statistics in 14 days", "interview prep in 15 days", "first portfolio project in 14 days"],
}


@st.cache_resource
def seed_history() -> list:
    """Focus areas used recently in this server process (so the next pick is different)."""
    return []


def variety_block(theme_name, theme, custom=""):
    """Python picks the focus area (not the model), avoiding the recently used ones. Returns (prompt text, focus)."""
    pool = SEEDS.get(theme_name, [])
    used = seed_history()
    recent = used[-max(1, len(pool) // 2):]
    fresh = [x for x in pool if x not in recent] or pool
    pick = custom.strip() or (random.choice(fresh) if fresh else "")
    if pick and not custom.strip():
        used.append(pick)
    pats = [x.strip() for x in theme["patterns"].replace("*", "").split("|") if x.strip()]
    pat = random.choice(pats) if pats else ""
    text = ("\n\nMANDATORY FOCUS: today's post MUST be about: " + (pick or "any fresh angle") +
            ". Do NOT switch to a different topic area, even if another one seems more obvious. "
            + (f"Use this cover title pattern: {pat}. " if pat else "")
            + f"Variation code: {uuid.uuid4().hex[:8]}.\n")
    return text, pick


# ==============================================================================


# ---------------------------- Greeting banner ----------------------------
def greeting_banner():
    """Always-scrolling greeting strip that changes with the time of day (IST)."""
    hour = now_ist().hour
    if 5 <= hour < 12:
        msg, icons = "Good Morning, Sunshine!", "☀️ ☕ 💖 🌞 💕 🧡 💗"
        bg, fg = "linear-gradient(90deg,#fde68a,#fbcfe8,#fde68a)", "#7c2d12"
    elif 12 <= hour < 17:
        msg, icons = "Good Afternoon Indu !", "🌸 🌼 🌻 🌷 🌺 🦋"
        bg, fg = "linear-gradient(90deg,#bbf7d0,#fef9c3,#fbcfe8)", "#14532d"
    elif 17 <= hour < 20:
        msg, icons = "Good Evening Indu !", "🌅 🧡 🍃 ✨ ☕ 🌇"
        bg, fg = "linear-gradient(90deg,#fdba74,#f9a8d4,#c4b5fd)", "#4a044e"
    else:
        msg, icons = "Good Night to my Brightest star Indu & Sweet Dreams !", "🌙 ⭐ 🧸 🕯️ ☕ 🛏️ 😴"
        bg, fg = "linear-gradient(90deg,#1e1b4b,#312e81,#1e1b4b)", "#e0e7ff"

    item = f"{icons} &nbsp; <b>{msg}</b> &nbsp;&nbsp;&nbsp;"
    track = item * 3
    # keep the HTML flush-left, otherwise Markdown treats indented lines as a code block
    html = f"""<style>
.greet-bar {{ position:fixed; top:0; left:0; right:0; z-index:1000001; height:64px;
  display:flex; align-items:center; overflow:hidden; white-space:nowrap;
  background:{bg}; color:{fg}; font-size:1.7rem; box-shadow:0 2px 10px rgba(0,0,0,.25); }}
.greet-track {{ display:flex; width:max-content; animation:greet-scroll 28s linear infinite; }}
.greet-track span {{ white-space:pre; }}
.greet-bar:hover .greet-track {{ animation-play-state:paused; }}
header[data-testid="stHeader"] {{ top:64px; }}
[data-testid="stAppViewContainer"] .main .block-container,
[data-testid="stMainBlockContainer"] {{ padding-top:7.5rem !important; }}
@keyframes greet-scroll {{ from {{ transform:translateX(0); }} to {{ transform:translateX(-50%); }} }}
</style>
<div class="greet-bar"><div class="greet-track"><span>{track}</span><span>{track}</span></div></div>"""
    st.markdown(html, unsafe_allow_html=True)


# ---------------------------- LLM helpers ----------------------------
def get_secret(name, default=""):
    """Streamlit secrets first (secrets.toml or the Cloud Secrets box), then an environment variable."""
    try:
        val = st.secrets.get(name)
    except Exception:  # no secrets.toml at all (e.g. running locally)
        val = None
    return val or os.environ.get(name, default)


def model_chain():
    """Models come from Secrets or environment variables. Order = priority (first is tried first).
    Accepts a comma-separated string or a TOML list, under GEMINI_MODELS (or GEMINI_MODEL)."""
    raw = get_secret("GEMINI_MODELS") or get_secret("GEMINI_MODEL") or ""
    if isinstance(raw, str):
        raw = raw.split(",")
    chain = []
    for m in raw:
        m = str(m).strip()
        if m and m not in chain:
            chain.append(m)
    if not chain:
        raise RuntimeError(
            'No Gemini model configured. Add GEMINI_MODELS = "gemini-2.5-flash" to .streamlit/secrets.toml '
            'or run: export GEMINI_MODELS="gemini-2.5-flash"'
        )
    return chain


def _retryable(e: Exception) -> bool:
    t = str(e)
    return any(k in t for k in ("429", "RESOURCE_EXHAUSTED", "404", "NOT_FOUND", "503", "UNAVAILABLE",
                                "500 ", "INTERNAL"))


def _is_timeout(e: Exception) -> bool:
    t = (type(e).__name__ + " " + str(e)).lower()
    return any(k in t for k in ("timeout", "timed out", "deadline_exceeded", "504"))


def llm_json(system: str, user: str):
    api_key = get_secret("GEMINI_API_KEY")
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY not found. Add it to .streamlit/secrets.toml (next to app.py) "
                           "or run: export GEMINI_API_KEY=\"your-key\" before starting Streamlit.")
    try:  # 100 s limit per request so the page can never spin forever
        client = genai.Client(api_key=api_key, http_options=types.HttpOptions(timeout=100_000))
    except (AttributeError, TypeError):
        client = genai.Client(api_key=api_key)
    cfg = types.GenerateContentConfig(
        system_instruction=system, response_mime_type="application/json",
        temperature=1.0, max_output_tokens=24000,  # headroom: thinking tokens count toward this limit
    )
    last = None
    for model in model_chain():
        for attempt in range(2):  # one retry on malformed JSON, same model
            try:
                resp = client.models.generate_content(model=model, contents=user, config=cfg)
            except Exception as e:  # quota / unknown model / overloaded -> try the next model
                last = e
                if _is_timeout(e):  # slow response: stop here instead of waiting through every model
                    raise RuntimeError("TIMEOUT: Gemini took too long to answer.")
                if _retryable(e):
                    break
                raise
            text = re.sub(r"^```(?:json)?|```$", "", (resp.text or "").strip(), flags=re.M).strip()
            try:
                st.session_state["model_used"] = model
                return json.loads(text)
            except json.JSONDecodeError as e:
                last = e
        # fall through to the next model
    raise RuntimeError(f"All Gemini models failed. Last error: {last}")


# ---------------------------- Prompts ----------------------------
LEVEL_BLOCK = """DIFFICULTY: __LEVEL__
- Beginner = absolute beginners and freshers in their first months. Everything must be something a fresher meets in
  the first 3 months of learning: SELECT/WHERE/GROUP BY, INNER vs LEFT JOIN, COUNT vs COUNT(DISTINCT), NULLs,
  duplicates, VLOOKUP vs XLOOKUP, pivot tables, choosing a chart, average vs median, what a KPI is, basic DAX
  (SUM, CALCULATE), loading and filtering a CSV in pandas, common fresher interview questions.
- Beginner+ = a bit further: CASE WHEN, subqueries, simple window functions (ROW_NUMBER, RANK), pandas groupby,
  DAX basics, simple dashboards.
- Intermediate = CTEs, window functions in depth, DAX filter context, query optimisation basics.
- NEVER choose advanced or niche theory for Beginner or Beginner+: no Simpson's paradox, no p-values or A/B-test
  statistics, no query internals, no architecture or system design, no machine-learning maths.
- Use everyday, relatable data (food delivery orders, student marks, shop sales, cricket scores), not finance jargon."""

DIAGRAM_SPEC = """VISUAL RULE: whenever an idea is a flow, a relationship, a structure, a comparison of numbers, a trend or a
before -> after change, SHOW it with a diagram instead of describing it in words. Pick the type from this guide:
  SQL joins, UNION / INTERSECT / EXCEPT ........... venn
  query order, pipeline / ETL, workflow, steps ..... flow
  GROUP BY, filter, pivot, window / PARTITION BY ... tables (colour the row groups with "groups")
  keys, relationships, star schema ................. er
  data stack, lakehouse, bronze-silver-gold ........ layers
  mean vs median, comparing values, outliers ....... bar
  trend over time, running total ................... line
  correlation, regression .......................... scatter
  distribution, skew, spread ....................... hist
  share of a whole, categories ..................... pie
  conversion, drop-off ............................. funnel
  confusion matrix, correlation matrix ............. matrix
DIAGRAM SPEC (every number and row must come from the tiny sample data you show; never invent statistics). Every diagram
also takes "title" (max 6 words) and "caption" (one line, max 14 words, what to notice).
  {"type": "venn", "join": "inner"|"left"|"right"|"full"|"left_anti"|"right_anti"|"union"|"intersect"|"except", "left": str, "right": str}
  {"type": "flow", "steps": [{"label": str, "sub": str}]}                       3-6 steps; label max 3 words, sub max 8 words
  {"type": "tables", "tables": [{"title": str, "columns": [str], "rows": [[str]], "highlight": [row numbers from 0],
                                 "groups": [group number per row]}]}               1-3 tables, max 4 columns, 5 rows, cells max 10 chars
  {"type": "er", "entities": [{"name": str, "columns": ["id (PK)", "customer_id (FK)", "amount"]}], "links": [{"label": "1 : many"}]}
                                                                                   2-5 entities (the first is the centre/fact table when 4-5)
  {"type": "layers", "layers": [{"label": str, "sub": str}]}                    2-6 layers listed bottom-up (first = foundation)
  {"type": "bar", "labels": [str], "values": [number], "highlight": int}        3-6 bars
  {"type": "line", "labels": [str], "values": [number], "highlight": int}       3-8 points over time or order
  {"type": "scatter", "points": [[x, y]], "x_label": str, "y_label": str, "trend": true}   5-15 points
  {"type": "hist", "bins": [str], "counts": [number], "marks": [{"label": "mean", "at": 3.4}, {"label": "median", "at": 2.0}]}
                                                                                   4-8 bins; "at" is a bin position (0 = first bin)
  {"type": "pie", "labels": [str], "values": [number]}                           2-6 slices
  {"type": "funnel", "labels": [str], "values": [number]}                       3-6 stages, largest first
  {"type": "matrix", "row_title": str, "col_title": str, "row_labels": [str], "col_labels": [str], "cells": [[str]], "highlight": [[row, col]]}
                                                                                   up to 4 x 4, e.g. a confusion matrix"""

SLIDE_SCHEMA = ('{"layout": "points"|"code"|"compare"|"diagram", "kicker": str, "title": str, "points": [str], "code": str, '
                '"notes": [str], "left_label": str, "right_label": str, "before": str, "after": str, "diagram": object, "callout": str}')

SLIDE_RULES = """SLIDE FIELD RULES
- kicker: 2-4 words above the title, e.g. "THE SITUATION", "STEP 1", "DAY-TO-DAY".
- title: max 8 words, punchy. You may wrap 1-2 words in *asterisks* to highlight them.
- points (layout points): 3-4 strings, each "Bold lead (2-4 words): one crisp explanation (max 14 words)". No emojis.
- code (layout code): real code, formula, prompt or small data table. Max 12 lines, each max 38 characters, real line breaks.
- notes (layout code): 2-3 annotations, each max 9 words ("KEYWORD: what it does / why").
- compare layout: left_label and right_label (max 18 characters, ALL CAPS; default BEFORE / AFTER), then before and after
  (= left text and right text), each max 28 words, specific to a work task.
- diagram layout: put a diagram object (see DIAGRAM SPEC) in "diagram"; points/code are not used. Use it whenever the idea
  is easier to SEE than to read (max 2 diagram slides per post).
- callout: the one-line takeaway, max 12 words (every slide should have one).
- Do NOT return a cover slide or a closing slide. The app adds both."""

STRUCT = {
    "pack": """STRUCTURE (Carousel pack of concept CARDS). The app builds the slides from "items": cover + one dense slide per
6 cards + a closing slide. Do NOT return "slides".
- "item_label": one word: CONCEPT, FORMULA, FUNCTION, QUESTION or PROGRAM.
- "deck_title": the heading of the card slides, max 4 words, with ONE word in *asterisks* (it gets a yellow marker),
  e.g. "*pandas* for beginners" or "*SQL joins* made simple". The app adds "(1/2)" itself.
- "hero_icon": ONE emoji that represents the topic (shown in a sticker top-right).
- "items": exactly item_count cards (from the topic plan), easiest first, each a DIFFERENT idea. The number on the cover
  MUST equal the number of items.
  Each item: {"name": str, "analogy": str, "code": str, "icon": str, "tip": str}
    name: the term, function or short question, max 5 words ("INNER JOIN", "df.head()", "Mean vs median").
    analogy: ONE everyday comparison or plain-word explanation, max 22 words, using school / cricket / shop / food
             situations ("The class register. Each row is one kid, each column is one detail."). It must not be misleading.
             For interview-question cards, this is the model answer in plain words.
    code: a tiny snippet or formula, max 3 lines, each max 26 characters, real line breaks, runs as written. "" if none.
    icon: ONE emoji that matches the card (use a different one per card).
    tip: one line (max 12 words) with the common mistake. It is NOT drawn on the slide; it goes into the PDF resource.
- "diagrams": 1 or 2 diagrams that explain the key ideas of the whole post (they become slides 2 and 3). Choose the
  types with the VISUAL RULE in DIAGRAM SPEC below. Each diagram may also carry "takeaway": one line, max 12 words.
- A fresher must understand each card in about 8 seconds. No paragraphs.""",
    "versus": """STRUCTURE (Carousel, "X vs Y" comparison). Return "slides": exactly 6 slides in this order:
 1 points, kicker THE SHORT ANSWER: one line per role on what each is paid to figure out, plus when to pick which.
 2 compare, kicker DAY-TO-DAY: left_label and right_label = the two role names; a typical day for each.
 3 compare, kicker TOOLS: the tools each role uses most.
 4 compare, kicker A TYPICAL REQUEST: the same manager request handled by each role.
 5 points, kicker WHO FITS WHAT: 3 points on which kind of person suits which role.
 6 points, kicker INTERVIEW ANGLE: how interviewers tell them apart and what a fresher should say.
No salary or demand numbers.""",
    "ai": """STRUCTURE (Carousel, AI for analysts). Return "slides": exactly 6 slides in this order:
 1 points, kicker THE SITUATION: the analyst task and where people waste time.
 2 code, kicker THE PROMPT: code = the exact prompt to paste (max 12 lines), notes explain why it works.
 3 code OR diagram (type tables), kicker THE OUTPUT: a realistic sample output on tiny sample data; for code, notes explain how to read it.
 4 points, kicker CHECK IT: 3 ways to verify the AI answer before you trust it.
 5 compare, kicker WEAK vs STRONG PROMPT: left_label WEAK PROMPT, right_label STRONG PROMPT.
 6 points, kicker HONEST LIMITS: what AI gets wrong here.""",
    "plan": """STRUCTURE (Carousel, N-day plan). Return "slides": one slide per phase (item_count phases, 5 to 7), layout points.
- kicker = the time window, e.g. "DAYS 1-7" or "WEEK 1". The windows must add up to the total days on the cover.
- title = the goal of the phase, max 8 words.
- points = exactly 3 strings: "Learn: ...", "Practice: ...", "Finish: ..." (the small output to complete).
- callout = the mini deliverable, max 12 words.
- The plan must be realistic for 1-2 hours a day. No job or salary guarantees.""",
    "deck": """STRUCTURE (Carousel DEEP-DIVE DECK). The app lays out every slide itself; you return ONE "deck" object. Do NOT
return "slides", "items" or "diagrams". "skills" = exactly item_count entries, easiest first, each a DIFFERENT idea a fresher
can learn and mention in an interview. Fields (limits in brackets):
 "label": header text, ALL CAPS, max 5 words (e.g. "AI SKILLS FOR SQL PEOPLE"),
 "unit": ALL CAPS, 1-2 words, used as "<UNIT> 3 OF 9" (e.g. "AI SKILL", "SQL TOPIC", "EXCEL TRICK"),
 "intro": {"kicker": 3-5 words CAPS, "title": max 9 words, 1-2 words in *asterisks* (shown as blue italics),
           "cards": [3 x {"title": max 4 words, "text": max 18 words}],
           "left_label": 2-3 words CAPS (e.g. "YESTERDAY'S FRESHER"), "left_points": [3 x max 6 words],
           "right_label": 2-3 words CAPS, "right_points": [3 x max 6 words],
           "shift_tag": 2 words CAPS ("THE SHIFT"), "shift": max 22 words},
 "hub": {"kicker": 3-5 words CAPS, "title": max 9 words (*asterisks* allowed), "center": 1-2 words,
         "spokes": [one label per skill, max 2 words, same order as skills], "caption": max 20 words},
 "skills": [{"name": max 3 words, "tag": 2-4 words CAPS (e.g. "LEARN IN 1 DAY"), "what": max 18 words,
             "why_label": 3-5 words CAPS, "why": max 26 words,
             "panels": [1 to 3 x {"label": 2-5 words CAPS, "tone": "weak"|"good"|"info"|"neutral",
                                  "code": max 6 lines, each max 32 characters, real line breaks,
                                  "result": optional output, max 4 lines, each max 30 characters,
                                  "note": optional, max 12 words}],
             "visual": a diagram object from the DIAGRAM SPEC below (REQUIRED for every skill; venn with the right "join" for
                       joins and set operations, flow for steps/order, bar/line/hist/pie for stats, er for keys; its caption is ignored),
             "tables": [1 or 2 x sample INPUT tables {"title": table name, "columns": max 3, "rows": max 4 rows,
                        cells max 7 characters, "highlight": [row numbers that appear in the output]}],
             "query": {"label": 2-4 words CAPS, "code": max 5 lines, each max 28 characters, "note": optional max 10 words},
             "output": {"columns": max 3, "rows": max 4 rows, cells max 7 characters} = EXACTLY what the query returns on the tables,
             "learn": [3 x max 7 words], "mistake": max 14 words,
             "interview": first-person line to say in an interview, max 20 words,
             "today": one action to do today, max 18 words, "tool": max 8 words}],
 "closing": {"kicker": e.g. "YOUR 14-DAY PLAN", "title": max 8 words (*asterisks* allowed),
             "cards": [3 x {"title": max 4 words (e.g. "Days 1-5"), "text": max 18 words}],
             "shift_tag": "NEXT STEP", "shift": max 20 words}
DATA MODE (REQUIRED for every SQL, Excel, DAX, Python or pandas skill): give visual + tables + query + output and
leave "panels" out. The tables are tiny everyday data (orders, customers, student marks, cricket scores), the query must run
on exactly those tables, and the output table must be exactly its result (use NULL for missing values).
PANEL MODE (only for non-code concepts such as prompting or communication): give "panels" and leave tables/query/output out.
PANELS: the first two panels are shown side by side (usually weak/before, then good/after); a third panel is full width
(usually the output). Code and results must be correct and runnable on tiny everyday sample data. No invented statistics.
COVER OVERRIDE (replaces the COVER RULES above for this deck): cover.lines = 4 to 6 lines, max 12 words in total.
Styles: "big" (huge dark, ALL CAPS, 1-2 words), "hero" (the ONE keyword in huge blue, ALL CAPS, may end with a full stop),
"small" (normal sentence-case line), "pill" (white text on a dark bar, 2 words). Example:
[{"t":"DON'T","s":"big"},{"t":"JUST LEARN","s":"big"},{"t":"SQL.","s":"hero"},{"t":"These","s":"small"},
 {"t":"AI skills","s":"pill"},{"t":"are equally important.","s":"small"}]
cover.subtitle: max 8 words, drawn on the cover, e.g. "9 skills \u00b7 tested examples \u00b7 14-day plan"; any number must match
the deck. cover.badge: "".""",
    "reel": """STRUCTURE (talking-head Reel, 30-45 seconds). Return "reel_script": 6-8 beats.
Each beat: {"time": "0-3s", "visual": str, "voiceover": str, "overlay_top": str, "overlay_bottom": str}
- voiceover: the full spoken line, simple words.
- overlay_top / overlay_bottom: the BIG caption shown on screen, max 5 words each ("" if none). Beat 1 is the hook.
- Hook styles that work: "If I had <time> for <task>...", "When the JD says <skill>...", "Stop doing X.", "Everyone talks about X. No one tells you Y."
- Last beat: save/share line plus the lead-magnet keyword if there is one.
- "diagrams": 1 or 2 diagrams shown as cutaway images while you speak (see DIAGRAM SPEC below). Mention in a beat's "visual"
  when to cut to diagram 1 or 2.
Return "slides": [].""",
}

CONTENT_FIELDS = {
    "pack": '"item_label": str, "deck_title": str, "hero_icon": str,\n "items": [{"name": str, "analogy": str, "code": str, "icon": str, "tip": str}],\n "diagrams": [object],',
    "deck": '"deck": object (see STRUCTURE),',
    "reel": '"reel_script": [{"time": str, "visual": str, "voiceover": str, "overlay_top": str, "overlay_bottom": str}],\n "diagrams": [object],',
}


def count_rule(theme, fmt):
    if fmt == "Reel":
        return "0"
    return {"pack": "12 or 18 (default 12): the number of concept cards, 6 per slide; the cover will promise exactly this number",
            "plan": "an integer from 5 to 7: the number of phases",
            "deck": "6 or 9 (default 6): the number of skills; the cover and the skill map must match", }.get(theme["ctype"], "0")


def build_topic_prompt(profile, used, theme_name, theme, level, fmt):
    user = """
CREATOR PROFILE:
__PROFILE__

Today: __TODAY__.
Today's theme: __THEME__ -> __DESC__
Format (fixed): __FORMAT__
Topics already used (do NOT repeat or closely resemble): __USED__

Pick ONE topic for today's post that fits the theme.

__LEVEL_BLOCK__

TOPIC RULES
- Pick a topic people want to SAVE and send to a friend: an interview-ready, job-linked promise, not a vague overview.
- Cover title patterns available (the writer will use one): __PATTERNS__
- ONE theme per post, but the cover may promise a countable set (a pack, a comparison, an N-day plan).

JSON schema:
{"topic": str, "pillar": str, "format": "__FORMAT__", "angle": str, "why_today": str,
 "target_pain_point": str, "item_count": int}
item_count: __COUNT__
"""
    return user.replace("__PROFILE__", profile).replace("__TODAY__", f"{now_ist():%A, %d %B %Y}") \
        .replace("__THEME__", theme_name).replace("__DESC__", theme["desc"]).replace("__FORMAT__", fmt) \
        .replace("__USED__", json.dumps(used[-40:])).replace("__LEVEL_BLOCK__", LEVEL_BLOCK) \
        .replace("__LEVEL__", level).replace("__PATTERNS__", theme["patterns"].replace("*", "")).replace("__COUNT__", count_rule(theme, fmt))


def build_content_prompt(profile, theme, level, fmt):
    key = "reel" if fmt == "Reel" else theme["ctype"]
    fields = CONTENT_FIELDS.get(key, '"slides": [' + SLIDE_SCHEMA + '],')
    struct = STRUCT[key] + ("\n\n" + SLIDE_RULES if key in ("versus", "ai", "plan") else "")
    struct += "\n\n" + DIAGRAM_SPEC
    user = """
CREATOR PROFILE:
__PROFILE__

TOPIC PLAN: the topic you chose in PART 1 (use its item_count where it applies).
FORMAT: __FORMAT__    CONTENT TYPE: __CTYPE__

Create the content pack. STRATEGY: the COVER promises a clear, countable outcome (that is what stops the scroll).
The INSIDE delivers worked, accurate depth a fresher can use tonight.

LANGUAGE AND LEVEL: __LEVEL__ audience.
- Short, simple words and short sentences. Explain every technical term in plain words the first time
  ("NULL (a missing value)").
- Relatable sample data (food orders, student marks, shop sales, cricket scores). Tables: 3-5 rows, 3 columns.
- Leave advanced ideas out instead of explaining them.
- All code, formulas and outputs must be correct and run as written. State the SQL dialect when it matters.
- NO invented statistics, interview percentages, salaries or company claims. The only numbers allowed are counts of what
  the post actually contains (items, days, slides) or values from the sample data shown.

COVER RULES (the cover is a text-only POSTER; huge words fill the whole frame)
- cover.lines: 3 to 5 lines, TOTAL max 8 words, ALL CAPS, each line 1-3 words. Every line is auto-scaled to the full
  width of the slide, so short lines come out giant. Long phrases make a weak cover.
- Line styles: "big" = giant black words; "pill" = white words on a red rounded bar (use for the outcome or keyword, max 2);
  "num" = a number in a red rounded box (ONLY when the post delivers that many items, and it MUST equal that count).
- Map the chosen title pattern onto lines. Examples:
  [{"t":"40","s":"num"},{"t":"PYTHON","s":"big"},{"t":"PROGRAMS","s":"pill"},{"t":"FOR DATA JOBS","s":"big"}]
  [{"t":"DON'T FACE A","s":"big"},{"t":"SQL ROUND","s":"pill"},{"t":"WITHOUT THESE 9","s":"big"}]
  [{"t":"SQL","s":"big"},{"t":"WINDOW","s":"pill"},{"t":"FUNCTIONS","s":"big"}]
- cover.subtitle: max 10 words (used in the docx only, it is not drawn on the cover).
- cover.badge: "" unless it is an N-day plan; then only the number of days, e.g. "30" (the app adds a "30 DAYS" box).

TITLE RULES (post_title, the Instagram title)
- Max 9 words, names the exact outcome, simple words. Good: "9 SQL Joins Questions Freshers Get Asked",
  "Why Your NOT IN Query Returns Nothing", "VLOOKUP vs XLOOKUP: Which One to Use".

CAPTION RULES (crisp, max 70 words, hashtags excluded)
- Line 1: the hook, max 12 words, with one emoji.
- Then 2-3 very short lines saying exactly what the swipe or reel gives ("Swipe for: ...").
- Then one line "📌 Save this and share it with a friend who is learning data." (vary the wording).
- Last line: one question ending with "Tell me below 👇", or a comment keyword when there is a lead magnet.
- Short lines (max 60 characters each), blank line between blocks, 3-5 emojis total. No paragraphs.
- LEAD MAGNET: for a pack or a plan, ALWAYS set lead_magnet_keyword (e.g. "SQL", "PDF") and end the caption with
  'Comment "<KEYWORD>" to get the full PDF.' Otherwise use "" unless natural.

__STRUCT__

JSON schema (return exactly these keys):
{
 "hooks": [3 alternative first lines],
 "work_scenario": str,                 // 2-3 concrete sentences: who asks what, why it matters
 "cover": {"lines": [{"t": str, "s": "big"|"pill"|"num"}], "subtitle": str, "badge": str},
 __FIELDS__
 "gotchas": [3 strings, each: mistake -> how to avoid],
 "interview_angle": str,               // how this shows up in an interview + the follow-up to expect
 "post_title": str,
 "alt_titles": [2 alternative titles],
 "caption": str,
 "cta": str,
 "lead_magnet_keyword": str,
 "hashtags": [4-6 strings starting with #],
 "story_ideas": [3 short ideas],
 "best_time_to_post": str
}
"""
    return user.replace("__PROFILE__", profile).replace("__FORMAT__", fmt).replace("__CTYPE__", theme["ctype"]) \
        .replace("__LEVEL__", level).replace("__PATTERNS__", theme["patterns"].replace("*", "")) \
        .replace("__STRUCT__", struct).replace("__FIELDS__", fields)


def generate_pack(profile, used_topics, theme_name, theme, level, custom=""):
    """ONE Gemini request that returns both the topic and the full content pack."""
    fmt = theme["fmt"]
    u1 = build_topic_prompt(profile, used_topics, theme_name, theme, level, fmt)
    vtext, focus = variety_block(theme_name, theme, custom)
    u1 += vtext
    u2 = build_content_prompt(profile, theme, level, fmt)
    system = ("You are a senior content strategist and writer for a data-analytics Instagram creator. "
              "Your covers stop the scroll; your insides are accurate, worked and beginner-friendly. "
              "You never invent statistics. Return ONLY valid JSON.")
    user = ("Do TWO PARTS in a single response.\n\n=== PART 1: PICK THE TOPIC ===\n" + u1 +
            "\n\n=== PART 2: WRITE THE CONTENT PACK for the topic you chose in PART 1 ===\n" + u2 +
            "\n\n=== OUTPUT FORMAT (overrides the individual output instructions above) ===\n"
            'Return ONE JSON object and nothing else: {"topic": <the PART 1 JSON object>, '
            '"content": <the PART 2 JSON object>}')
    data = llm_json(system, user)
    if not isinstance(data, dict) or "topic" not in data or "content" not in data:
        raise ValueError("Gemini response was missing 'topic' or 'content'. Click Try again.")
    topic = data["topic"]
    if isinstance(topic, dict):  # debug stamp: proves whether this result came from a fresh Gemini call
        topic["_stamp"] = f"{now_ist():%d %b %H:%M:%S} IST"
        topic["_model"] = st.session_state.get("model_used", "?")
        topic["_focus"] = focus
    return topic, data["content"]


# ===== SLIDE LOGIC START (pure functions: slide building + PNG/PDF rendering) =====
W, H, M = 1080, 1350, 90
HANDLE = "@analyst_shubhi"


def plain(s) -> str:
    """Strip *highlight* markers."""
    return str(s or "").replace("*", "")


def normalize_slide(sl, i=1):
    """Accept the new schema and the old (type/body) one."""
    sl = dict(sl or {})
    layout = sl.get("layout")
    if not layout:
        layout = "code" if sl.get("type") == "code" else ("cover" if i == 1 else "points")
    if layout == "cards":
        layout = "points"
    if layout not in ("cover", "points", "code", "compare", "qa", "grid", "diagram", "dd_cover", "dd_cards", "dd_hub", "dd_skill"):
        layout = "points"
    points = [str(p) for p in (sl.get("points") or []) if str(p).strip()]
    code = sl.get("code") or (sl.get("body") if layout == "code" else "") or ""
    if not points and layout in ("points", "cover") and sl.get("body"):
        points = [str(sl["body"])]
    return dict(layout=layout, kicker=str(sl.get("kicker", "") or ""), title=str(sl.get("title", "") or ""),
                subtitle=str(sl.get("subtitle", "") or ""), points=points, code=str(code),
                notes=[str(n) for n in (sl.get("notes") or [])],
                before=str(sl.get("before", "") or ""), after=str(sl.get("after", "") or ""),
                left_label=str(sl.get("left_label") or "BEFORE"), right_label=str(sl.get("right_label") or "AFTER"),
                callout=str(sl.get("callout", "") or ""), badge=str(sl.get("badge", "") or ""),
                lines=[dict(t=str(x.get("t", "")), s=str(x.get("s", "big"))) for x in (sl.get("lines") or []) if isinstance(x, dict)],
                hero=str(sl.get("hero", "") or "").strip(),
                diagram=sl.get("diagram") if isinstance(sl.get("diagram"), dict) else {},
                cards=[dict(name=str(x.get("name") or x.get("q") or ""), analogy=str(x.get("analogy") or ""),
                            code=str(x.get("code") or ""), icon=str(x.get("icon") or "").strip())
                       for x in (sl.get("cards") or []) if isinstance(x, dict)],
                dd=sl.get("dd") if isinstance(sl.get("dd"), dict) else {},
                slide=sl.get("slide", i))


def build_pack_slides(c):
    items = [it for it in (c.get("items") or []) if isinstance(it, dict) and (it.get("q") or it.get("name"))]
    if items and all(it.get("analogy") for it in items):  # dense concept-card slides, 6 cards each
        n = len(items)
        g = max(1, math.ceil(n / 6))
        base, extra = divmod(n, g)
        deck = str(c.get("deck_title") or c.get("post_title") or "Cheat sheet")
        out, k = [], 0
        for gi in range(g):
            m = base + (1 if gi < extra else 0)
            chunk, k = items[k:k + m], k + m
            title = deck + (f" ({gi + 1}/{g})" if g > 1 else "")
            out.append(normalize_slide(dict(layout="grid", title=title, hero=c.get("hero_icon", ""), cards=chunk), gi + 2))
        return out
    label = re.sub(r"[^A-Za-z ]", "", str(c.get("item_label") or "QUESTION")).upper().strip() or "QUESTION"
    n = len(items)
    out = []
    for i, it in enumerate(items, 1):
        ans = it.get("answer") or []
        if isinstance(ans, str):
            ans = [ans]
        out.append(normalize_slide(dict(layout="qa", kicker=f"{label} {i} OF {n}", title=it.get("q") or it.get("name", ""),
                                        code=it.get("code", ""), points=ans, callout=it.get("tip", "")), i + 1))
    return out


DIAGRAM_TYPES = ("venn", "flow", "tables", "er", "layers", "bar", "line", "scatter", "hist", "pie", "funnel", "matrix")


def _n(v):
    return len(v) if isinstance(v, (list, tuple)) else 0


def _numeric(v, minimum=2):
    """True when v is a list with at least `minimum` real numbers and some positive value."""
    good = []
    for x in (v if isinstance(v, (list, tuple)) else []):
        try:
            good.append(float(x))
        except (TypeError, ValueError):
            pass
    return len(good) >= minimum and max(good) > 0


def diagram_ok(spec) -> bool:
    if not isinstance(spec, dict):
        return False
    t = str(spec.get("type", "")).lower()
    if t == "venn":
        return True
    if t in ("flow", "layers"):
        key = "steps" if t == "flow" else "layers"
        return len([x for x in (spec.get(key) or []) if isinstance(x, dict) and x.get("label")]) >= 2
    if t == "tables":
        return any(isinstance(x, dict) and x.get("columns") for x in (spec.get("tables") or []))
    if t == "er":
        return len([x for x in (spec.get("entities") or []) if isinstance(x, dict) and x.get("name")]) >= 2
    if t in ("bar", "line", "pie", "funnel"):
        return (_n(spec.get("labels")) >= 2 and _n(spec.get("labels")) == _n(spec.get("values"))
                and _numeric(spec.get("values")))
    if t == "hist":
        return (_n(spec.get("bins")) >= 3 and _n(spec.get("bins")) == _n(spec.get("counts"))
                and _numeric(spec.get("counts"), 3))
    if t == "scatter":
        return _n(spec.get("points")) >= 3
    if t == "matrix":
        return _n(spec.get("cells")) >= 1
    return False


def collect_diagrams(c):
    """Up to two valid diagram slides from c['diagrams'] (and the older single c['diagram'])."""
    specs = [x for x in (c.get("diagrams") or []) if isinstance(x, dict)]
    if isinstance(c.get("diagram"), dict):
        specs.append(c["diagram"])
    out = []
    for sp in specs:
        ds = diagram_slide(sp, "THE VISUAL" if not out else "ANOTHER VIEW")
        if ds:
            out.append(ds)
        if len(out) == 2:
            break
    return out


def diagram_slide(spec, kicker="THE VISUAL"):
    if not diagram_ok(spec):
        return None
    return normalize_slide(dict(layout="diagram", kicker=kicker, title=spec.get("title") or "How it works",
                                diagram=spec, callout=spec.get("takeaway", "")), 2)


def closing_slide(c):
    kw = str(c.get("lead_magnet_keyword") or "").strip()
    call = f'Comment "{kw}" to get the full PDF' if kw else (plain(c.get("cta")) or "Which one was new to you? Tell me below")
    return normalize_slide(dict(
        layout="points", kicker="WHAT NEXT", title="Save it. Share it. *Practice* it.",
        points=["Save this: Come back to it before your interview",
                "Share it: Send it to a friend who is learning data",
                f"Follow: {HANDLE} posts new data content every day"],
        callout=call), 99)


def split_long_code(slides, per_line=46):
    """Code that cannot fit at a readable size is split over several slides instead of shrinking."""
    out = []
    for sl in slides:
        if sl["layout"] != "code" or not sl["code"].strip():
            out.append(sl)
            continue
        lines = sl["code"].strip("\n").split("\n")
        budget = 11 if sl["notes"] else 16
        chunks, cur, n = [], [], 0
        for l in lines:
            v = max(1, math.ceil(len(l) / per_line))
            if cur and n + v > budget:
                chunks.append(cur); cur, n = [], 0
            cur.append(l); n += v
        chunks.append(cur)
        if len(chunks) == 1:
            out.append(sl)
            continue
        for i, ch in enumerate(chunks):
            s2 = dict(sl)
            s2["code"] = "\n".join(ch)
            if i < len(chunks) - 1:
                s2["notes"], s2["callout"] = [], ""
            if i > 0:
                s2["title"] = sl["title"] + " (cont.)"
                s2["kicker"] = (sl["kicker"] + " CONT.").strip()
            out.append(s2)
    return out


def lines_from_title(title):
    """Fallback: turn an old-style title (with *highlight*) into poster lines."""
    out = []
    for part in re.findall(r"\*[^*]+\*|[^*]+", str(title or "")):
        if part.startswith("*"):
            out.append(dict(t=part.strip("*").strip(), s="pill"))
        else:
            words = part.split()
            while words:
                chunk = words[:3] if len(words) in (3, 5, 6) else words[:2]
                out.append(dict(t=" ".join(chunk), s="big")); words = words[len(chunk):]
    # never leave a tiny orphan line (it would be scaled huge): merge it into the previous line
    merged = []
    for l in out:
        if merged and l["s"] == "big" and merged[-1]["s"] == "big" and len(l["t"]) <= 3:
            merged[-1]["t"] += " " + l["t"]
        else:
            merged.append(l)
    out = merged
    if out and not any(l["s"] == "pill" for l in out) and len(out) > 1:
        out[1]["s"] = "pill"
    return out[:5]


def finalize_content(topic, c, theme, fmt):
    """Normalise the model output and build the full slide list (cover + body + closing)."""
    if not isinstance(c, dict):
        raise ValueError("Gemini returned an unexpected response. Click Try again.")
    cov = c.get("cover") if isinstance(c.get("cover"), dict) else {}
    lines = [dict(t=str(x.get("t", "")).strip(), s=(x.get("s") if x.get("s") in ("big", "pill", "num", "hero", "small") else "big"))
             for x in (cov.get("lines") or []) if isinstance(x, dict) and str(x.get("t", "")).strip()]
    if not lines:
        lines = lines_from_title(cov.get("title") or c.get("post_title") or topic.get("topic", ""))
    items = c.get("items") or []
    if theme["ctype"] == "pack" and items:  # the number on the cover must match what is inside
        for l in lines:
            nums = re.findall(r"\d+", l["t"]) if l["s"] == "num" else []
            if len(nums) == 1 and int(nums[0]) != len(items):
                l["t"] = l["t"].replace(nums[0], str(len(items)), 1)
    days = re.sub(r"\D", "", str(cov.get("badge", "")))
    if theme["ctype"] == "plan" and days and not any(l["s"] == "num" for l in lines):
        lines.insert(0, dict(t=f"{days} DAYS", s="num"))
    lines = lines[:6 if theme["ctype"] == "deck" else 5]
    title = " ".join(l["t"] for l in lines)
    c["cover"] = dict(lines=lines, title=title, subtitle=str(cov.get("subtitle", "")), badge=str(cov.get("badge", "")))
    c["cover_text"] = plain(title)
    slides = []
    if fmt == "Carousel" and theme["ctype"] == "deck":
        body = build_deck_slides(c)
        cover = normalize_slide(dict(layout="dd_cover", lines=lines, title=title, subtitle=str(cov.get("subtitle", ""))), 1)
        slides = [cover] + body
    elif fmt == "Carousel":
        body = build_pack_slides(c) if items else [normalize_slide(s, i + 2) for i, s in enumerate(c.get("slides") or [])]
        if not body:
            raise ValueError("Gemini returned no slides. Click Try again.")
        for k, ds in enumerate(collect_diagrams(c)):
            body.insert(k, ds)
        if theme["ctype"] == "plan" and not any(b_["layout"] == "diagram" for b_ in body):
            steps = [dict(label=plain(b_["kicker"]), sub=plain(b_["title"])) for b_ in body if b_["kicker"]]
            dsl = diagram_slide(dict(type="flow", title="The roadmap at a glance", steps=steps[:6],
                                     caption="One phase at a time. Finish the small output before you move on."), "THE ROADMAP")
            if dsl:
                body.insert(0, dsl)
        cover = normalize_slide(dict(layout="cover", lines=lines, title=title, kicker=topic.get("pillar", "")), 1)
        slides = [cover] + split_long_code(body) + [closing_slide(c)]
    elif fmt == "Reel":
        if not c.get("reel_script"):
            raise ValueError("Gemini returned no reel script. Click Try again.")
        cover = normalize_slide(dict(layout="cover", lines=lines, title=title, kicker=topic.get("pillar", "")), 1)
        slides = [cover] + collect_diagrams(c)  # cover thumbnail + cutaway diagrams for the reel
    c["carousel_slides"] = slides
    return c


# ---------------------------- Templates (3 locked looks) ----------------------------
TEMPLATES = {
    # white, condensed black caps, one red keyword - for interview / cheat-sheet packs
    "Interview Pack": dict(
        bg=((255, 255, 255), (244, 244, 241)), text=(10, 10, 10), muted=(100, 100, 100),
        accent=(220, 38, 38), hl=(220, 38, 38), title_color=(10, 10, 10),
        title_font="display", cover_caps=True, cover_max=190, cover_lh=1.06,
        code_bg=(17, 17, 17), code_text=(235, 235, 235), kw=(250, 204, 21), st=(134, 239, 172),
        num=(147, 197, 253), cm=(140, 140, 140)),
    # cream paper, deep-red serif title - for explainers and "X vs Y"
    "Explainer": dict(
        bg=((250, 246, 238), (242, 235, 222)), text=(41, 37, 36), muted=(120, 113, 108),
        accent=(153, 27, 27), hl=(41, 37, 36), title_color=(153, 27, 27),
        title_font="serif", cover_caps=False, cover_max=150, cover_lh=1.14,
        code_bg=(41, 37, 36), code_text=(245, 245, 244), kw=(251, 146, 60), st=(134, 239, 172),
        num=(253, 224, 71), cm=(150, 143, 138)),
    # premium reference look (poster cover, skill-map, one full slide per skill) - for skills decks
    "Deep Dive": dict(
        bg=((250, 249, 246), (243, 244, 250)), text=(17, 20, 38), muted=(98, 102, 118),
        accent=(59, 91, 245), hl=(59, 91, 245), title_color=(17, 20, 38),
        title_font="serif", cover_caps=False, cover_max=190, cover_lh=1.06,
        code_bg=(242, 241, 237), code_text=(40, 44, 60), kw=(59, 91, 245), st=(28, 105, 66),
        num=(184, 72, 30), cm=(140, 140, 140)),
    # dark card, orange day badge - for roadmaps / N-day plans
    "Plan": dict(
        bg=((24, 24, 27), (39, 39, 42)), text=(250, 250, 250), muted=(161, 161, 170),
        accent=(234, 88, 12), hl=(251, 146, 60), title_color=(250, 250, 250),
        title_font="bold", cover_caps=False, cover_max=132, cover_lh=1.14,
        code_bg=(9, 9, 11), code_text=(228, 228, 231), kw=(251, 146, 60), st=(74, 222, 128),
        num=(96, 165, 250), cm=(113, 113, 122)),
}

SQL_KW = set("""SELECT FROM WHERE GROUP BY ORDER HAVING JOIN LEFT RIGHT INNER OUTER FULL ON AS WITH OVER PARTITION
AND OR NOT IN IS NULL LIMIT DISTINCT CASE WHEN THEN ELSE END UNION ALL INSERT INTO UPDATE DELETE CREATE TABLE
ASC DESC BETWEEN LIKE EXISTS COUNT SUM AVG MIN MAX ROW_NUMBER RANK DENSE_RANK LAG LEAD DEF IMPORT RETURN FOR
IF ELIF PRINT LAMBDA""".split())

# ---------------------------- Fonts ----------------------------
# Put these TTFs (all free on Google Fonts) in a "fonts" folder next to app.py. Anything missing falls back to DejaVu.
FONT_FILES = {
    "display": ["Anton-Regular.ttf", "LeagueGothic-Regular.ttf", "BebasNeue-Regular.ttf", "Oswald-Bold.ttf"],
    "serif": ["PlayfairDisplay-Bold.ttf", "PlayfairDisplay-SemiBold.ttf", "Fraunces-Bold.ttf",
              "PlayfairDisplay-VariableFont_wght.ttf"],
    "bold": ["Poppins-Bold.ttf", "Poppins-SemiBold.ttf", "Montserrat-Bold.ttf"],
    "reg": ["Poppins-Regular.ttf", "Montserrat-Regular.ttf"],
    "mono": ["JetBrainsMono-Regular.ttf", "RobotoMono-Regular.ttf"],
    "monob": ["JetBrainsMono-Bold.ttf", "RobotoMono-Bold.ttf"],
    "hand": ["Kalam-Regular.ttf", "PatrickHand-Regular.ttf", "Caveat-Regular.ttf"],
    # Deep Dive template (reference look). Missing files fall back to the kinds in KIND_FALLBACK.
    "ui": ["Inter-Regular.ttf", "Inter_18pt-Regular.ttf", "Inter_24pt-Regular.ttf"],
    "uib": ["Inter-SemiBold.ttf", "Inter-Bold.ttf", "Inter_18pt-SemiBold.ttf", "Inter_24pt-SemiBold.ttf"],
    "heavy": ["Inter-Black.ttf", "Inter-ExtraBold.ttf", "Inter_18pt-Black.ttf", "Inter_24pt-Black.ttf"],
    "serif2": ["InstrumentSerif-Regular.ttf"],
    "serif2i": ["InstrumentSerif-Italic.ttf"],
}
KIND_FALLBACK = {"ui": "reg", "uib": "bold", "heavy": "bold", "serif2": "serif", "serif2i": "serif"}
BASE_KINDS = ("display", "serif", "bold", "reg", "mono", "monob", "hand")
FALLBACK_FONT = {"display": "DejaVuSans-Bold.ttf", "serif": "DejaVuSerif-Bold.ttf", "bold": "DejaVuSans-Bold.ttf",
                 "reg": "DejaVuSans.ttf", "mono": "DejaVuSansMono.ttf", "monob": "DejaVuSansMono-Bold.ttf",
                 "hand": "DejaVuSans.ttf"}


def _font_dirs():
    dirs = []
    try:
        dirs.append(Path(__file__).resolve().parent / "fonts")
    except NameError:
        pass
    dirs += [Path("fonts"), Path("/usr/share/fonts/truetype/dejavu"), Path("/usr/share/fonts/dejavu"), Path(".")]
    return dirs


@lru_cache(maxsize=None)
def _font_path(kind: str):
    """(path, is_fallback) for a font kind."""
    dirs = _font_dirs()
    for name in FONT_FILES[kind]:
        for d in dirs:
            p = d / name
            if p.exists():
                return str(p), False
    if kind in KIND_FALLBACK:
        return _font_path(KIND_FALLBACK[kind])[0], True
    for d in dirs:
        p = d / FALLBACK_FONT[kind]
        if p.exists():
            return str(p), True
    return FALLBACK_FONT[kind], True


def fonts_missing():
    """Font kinds that fell back to DejaVu (so the UI can warn once)."""
    return [k for k in BASE_KINDS if _font_path(k)[1]]


@lru_cache(maxsize=None)
def font(kind: str, size: int):
    try:
        return ImageFont.truetype(_font_path(kind)[0], size)
    except OSError:
        return ImageFont.load_default(size)  # Pillow >= 10.1 scalable fallback


def _emoji_candidates():
    c = []
    for d in _font_dirs():
        c += [(d / "NotoColorEmoji.ttf", 109), (d / "NotoColorEmoji-Regular.ttf", 109)]
    c += [(Path("/usr/share/fonts/truetype/noto/NotoColorEmoji.ttf"), 109),
          (Path("/usr/share/fonts/noto/NotoColorEmoji.ttf"), 109),
          (Path("/usr/share/fonts/truetype/noto-color-emoji/NotoColorEmoji.ttf"), 109),
          (Path("/System/Library/Fonts/Apple Color Emoji.ttc"), 160)]  # macOS
    return c


@lru_cache(maxsize=None)
def _emoji_font():
    for path, size in _emoji_candidates():
        if path.exists():
            try:
                return ImageFont.truetype(str(path), size)
            except OSError:
                continue
    return None


def emoji_available() -> bool:
    return _emoji_font() is not None


@lru_cache(maxsize=512)
def emoji_image(ch, px):
    """Colour emoji as an RGBA image about px pixels wide, or None when no emoji font is installed."""
    f = _emoji_font()
    ch = (str(ch or "").strip().split() or [""])[0]
    if f is None or not ch:
        return None
    try:
        tmp = Image.new("RGBA", (300, 300), (0, 0, 0, 0))
        ImageDraw.Draw(tmp).text((20, 20), ch, font=f, embedded_color=True)
        box = tmp.getbbox()
        if not box:
            return None
        im = tmp.crop(box)
        im.thumbnail((px, px), Image.LANCZOS)
        return im
    except Exception:
        return None


def clean(text: str) -> str:
    """Fonts have no emoji glyphs, so convert/remove them (keeps check/cross marks)."""
    text = str(text).replace("\u27a1\ufe0f", "->").replace("\u27a1", "->").replace("\u2192", "->")
    text = re.sub(r"(\d)\ufe0f?\u20e3", r"\1.", text)
    text = re.sub(r"[\U0001F000-\U0001FFFF\u2600-\u2712\u2719-\u27BF\u2B00-\u2BFF\uFE0F\u200d]", "", text)
    return re.sub(r"[ \t]+", " ", text).strip()


def gradient(top, bottom):
    img = Image.new("RGB", (W, H), top)
    px = ImageDraw.Draw(img)
    for y in range(H):
        t = y / (H - 1)
        px.line([(0, y), (W, y)], fill=tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3)))
    return img


def wrap(draw, text, fnt, max_w):
    lines = []
    for pi, para in enumerate(text.split("\n")):
        if pi and para.strip():
            lines.append("")  # paragraph gap
        words, cur = para.split(), ""
        for w in words:
            trial = (cur + " " + w).strip()
            if draw.textlength(trial, font=fnt) <= max_w:
                cur = trial
            else:
                if cur:
                    lines.append(cur)
                cur = w
        lines.append(cur)
    return lines


def fit_text(draw, text, kind, max_w, max_h, start, minimum, spacing=1.3):
    for size in range(start, minimum - 1, -2):
        f = font(kind, size)
        lines = wrap(draw, text, f, max_w)
        if len(lines) * size * spacing <= max_h:
            return f, lines, size
    f = font(kind, minimum)
    return f, wrap(draw, text, f, max_w), minimum


# ----- rich text: *word* gets the highlight colour -----
def rich_chunks(text):
    text = re.sub(r"\*([^*]+)\*", lambda m: " ".join(f"*{w}*" for w in m.group(1).split()), str(text))
    out = []
    for ch in text.split():
        parts = [(p.strip("*") if p.startswith("*") else p, p.startswith("*"))
                 for p in re.findall(r"\*[^*]+\*|[^*]+", ch)]
        out.append(parts)
    return out


def _chunk_w(draw, parts, f):
    return sum(draw.textlength(t, font=f) for t, _ in parts)


def wrap_rich(draw, text, f, max_w, upper=False):
    chunks = rich_chunks(text.upper() if upper else text)
    sp = draw.textlength(" ", font=f)
    lines, cur, cur_w = [], [], 0
    for ch in chunks:
        w = _chunk_w(draw, ch, f)
        add = w if not cur else sp + w
        if cur and cur_w + add > max_w:
            lines.append(cur); cur, cur_w = [ch], w
        else:
            cur.append(ch); cur_w += add
    if cur:
        lines.append(cur)
    return lines


def fit_rich(draw, text, kind, max_w, max_h, start, minimum, spacing=1.15, upper=False):
    text = clean(text)
    for size in range(start, minimum - 1, -2):
        f = font(kind, size)
        lines = wrap_rich(draw, text, f, max_w, upper)
        widest = max((sum(_chunk_w(draw, c, f) for c in ln) for ln in lines), default=0)
        if len(lines) * size * spacing <= max_h and widest <= max_w * 1.02:
            return f, lines, size
    f = font(kind, minimum)
    return f, wrap_rich(draw, text, f, max_w, upper), minimum


def draw_rich(d, lines, f, x, y, line_h, color, hl):
    sp = d.textlength(" ", font=f)
    for ln in lines:
        cx = x
        for ch in ln:
            for t, is_hl in ch:
                d.text((cx, y), t, font=f, fill=hl if is_hl else color)
                cx += d.textlength(t, font=f)
            cx += sp
        y += line_h
    return y


def draw_code(draw, code, th, x, y, w, h, start=40, min_size=28):
    code = code.replace("\t", "    ").strip("\n")
    pad = 30
    ix, iw, ih = x + pad, w - 2 * pad, h - 66 - pad
    lines = code.split("\n") or [""]
    size = start
    while size > min_size:
        f = font("mono", size)
        cw = draw.textlength("M", font=f)
        if max(len(l) for l in lines) * cw <= iw and len(lines) * size * 1.32 <= ih:
            break
        size -= 2
    f = font("mono", size)
    cw = draw.textlength("M", font=f)
    maxch = max(10, int(iw // cw))
    flat = []
    for l in lines:  # hard-wrap anything still too long
        indent = len(l) - len(l.lstrip())
        if indent > maxch // 2:
            l, indent = l.lstrip(), 0
        while len(l) > maxch:
            cut = l.rfind(" ", indent + 1, maxch)
            if cut < indent + 6:
                cut = maxch
            flat.append(l[:cut].rstrip()); l = " " * (indent + 2) + l[cut:].lstrip()
        flat.append(l)
    panel_h = int(66 + len(flat) * size * 1.32 + pad)
    draw.rounded_rectangle([x, y, x + w, y + panel_h], radius=28, fill=th["code_bg"])
    for i, col in enumerate([(248, 113, 113), (251, 191, 36), (74, 222, 128)]):
        draw.ellipse([x + 30 + i * 34, y + 26, x + 46 + i * 34, y + 42], fill=col)
    tok = re.compile(r"(--.*|#.*)|('(?:[^']|'')*'|\"[^\"]*\")|(\b\d+(?:\.\d+)?\b)|(\b[A-Za-z_][A-Za-z_0-9]*\b)|(\s+)|(.)")
    ly = y + 66
    for l in flat:
        cx = ix
        for m in tok.finditer(l):
            t = m.group(0)
            if m.group(1): col = th["cm"]
            elif m.group(2): col = th["st"]
            elif m.group(3): col = th["num"]
            elif m.group(4) and t.upper() in SQL_KW: col = th["kw"]
            else: col = th["code_text"]
            draw.text((cx, ly), t, font=f, fill=col)
            cx += draw.textlength(t, font=f)
        ly += size * 1.32
    return panel_h


def blend(c1, c2, t):
    return tuple(int(c1[i] + (c2[i] - c1[i]) * t) for i in range(3))


def lum(c):
    return 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2]


def mid_bg(th):
    return blend(th["bg"][0], th["bg"][1], 0.5)


def split_lead(p):
    p = clean(plain(p))
    if ":" in p[:70]:
        lead, rest = p.split(":", 1)
        return lead.strip(), rest.strip()
    return "", p


def draw_points(d, pts, th, x, y, w, h, max_size=48, badge_kind="num", compact=False, split=True, min_size=28):
    """Cards with a numbered badge, bold lead and a short explanation. Fills the area."""
    pts = [p for p in pts if p and str(p).strip()][:5]
    if not pts or h < 60:
        return y
    parts = [split_lead(p) if split else ("", clean(plain(p))) for p in pts]
    pad = 16 if compact else 26
    gap = 12 if compact else 20
    card = blend(mid_bg(th), th["text"], 0.09)
    fg = (20, 20, 30) if lum(th["accent"]) > 140 else (255, 255, 255)
    blocks, total, size = [], 0, max_size
    for size in range(max_size, min_size - 1, -2):
        badge = int(size * (1.05 if compact else 1.3))
        tw = w - (pad + badge + 22) - pad
        fl, fr = font("bold", size), font("reg", size - 4)
        blocks, total = [], 0
        for lead, rest in parts:
            ll = wrap(d, lead, fl, tw) if lead else []
            if lead:
                rl, fr_use = (wrap(d, rest, fr, tw) if rest else []), fr
            else:  # no lead: show the sentence at the larger size
                rl, fr_use = wrap(d, rest, fl, tw), fl
            body_h = len(ll) * size * 1.25 + len(rl) * fr_use.size * 1.32 + (6 if ll and rl else 0)
            blocks.append((ll, rl, max(body_h, badge) + 2 * pad, fr_use))
            total += blocks[-1][2]
        total += gap * (len(pts) - 1)
        if total <= h:
            break
    while total > h and len(blocks) > 1:  # last resort: never overlap the takeaway box
        total -= blocks.pop()[2] + gap
    leftover = max(0, h - total)
    extra = min(26, leftover / max(1, len(pts) - 1)) if len(pts) > 1 else 0
    cy = y + min(50, max(0, leftover - extra * (len(pts) - 1)) / 2)
    badge = int(size * (1.05 if compact else 1.3))
    for i, (ll, rl, ch, fr_use) in enumerate(blocks):
        d.rounded_rectangle([x, cy, x + w, cy + ch], radius=22, fill=card)
        by = cy + (ch - badge) / 2
        d.ellipse([x + pad, by, x + pad + badge, by + badge], fill=th["accent"])
        glyph = "\u2713" if badge_kind == "check" else str(i + 1)
        d.text((x + pad + badge / 2, by + badge / 2), glyph, font=font("bold", int(badge * 0.5)), fill=fg, anchor="mm")
        ty = cy + (ch - (len(ll) * size * 1.25 + len(rl) * fr_use.size * 1.32 + (6 if ll and rl else 0))) / 2
        tx = x + pad + badge + 22
        for l in ll:
            d.text((tx, ty), l, font=font("bold", size), fill=th["text"]); ty += size * 1.25
        if ll and rl:
            ty += 6
        for l in rl:
            d.text((tx, ty), l, font=fr_use, fill=th["muted"] if ll else th["text"]); ty += fr_use.size * 1.32
        cy += ch + gap + extra
    return cy


def callout_box(d, text, th, w):
    text = clean(plain(text))
    pad = 26
    f, lines, size = fit_text(d, text, "bold", w - 2 * pad - 14, 150, 40, 28, 1.25)
    return f, lines, size, int(26 + len(lines) * size * 1.25 + 2 * pad)


def draw_callout(d, th, x, bottom, w, f, lines, size, h):
    top = bottom - h
    tint = blend(mid_bg(th), th["accent"], 0.22)
    d.rounded_rectangle([x, top, x + w, bottom], radius=22, fill=tint)
    d.rounded_rectangle([x, top, x + 12, bottom], radius=6, fill=th["accent"])
    d.text((x + 38, top + 22), "KEY TAKEAWAY", font=font("bold", 22), fill=th["accent"])
    ty = top + 22 + 36
    for l in lines:
        d.text((x + 38, ty), l, font=f, fill=th["text"]); ty += size * 1.25
    return top


def draw_compare(d, sl, th, x, y, w, h):
    gap = 22
    ch = (h - gap) / 2
    card = blend(mid_bg(th), th["text"], 0.09)
    rows = ((clean(plain(sl["left_label"])).upper()[:22], sl["before"], (248, 113, 113)),
            (clean(plain(sl["right_label"])).upper()[:22], sl["after"], (74, 222, 128)))
    for i, (label, txt, col) in enumerate(rows):
        cy = y + i * (ch + gap)
        d.rounded_rectangle([x, cy, x + w, cy + ch], radius=24, fill=card)
        d.rounded_rectangle([x, cy, x + 12, cy + ch], radius=6, fill=col)
        d.text((x + 40, cy + 28), label, font=font("bold", 30), fill=col)
        f, lines, size = fit_text(d, clean(plain(txt)), "reg", w - 80, ch - 100, 46, 28, 1.35)
        ty = cy + 78
        for l in lines:
            if l == "":
                ty += size * 0.3
                continue
            d.text((x + 40, ty), l, font=f, fill=th["text"]); ty += size * 1.35
    return y + h


def _ink(d, text, f, sw=0):
    l, t, r, b = d.textbbox((0, 0), text, font=f, anchor="la", stroke_width=sw)
    return l, t, r - l, b - t


def _fit_size(d, text, kind, target_w, max_h, fallback):
    """Font size at which this line fills target_w (capped by max_h)."""
    _, _, w, h = _ink(d, text, font(kind, 100), 2 if fallback else 0)
    if w <= 0 or h <= 0:
        return 40
    return max(24, int(100 * min(target_w / w, max_h / h)))


def render_cover(d, sl, th, cw):
    """Poster cover: 3-5 stacked lines, each scaled to fill the width. 'pill' = white on a rounded bar."""
    lines = sl.get("lines") or lines_from_title(sl.get("title", ""))
    rows = [(clean(plain(l["t"])).upper(), l.get("s", "big")) for l in lines if str(l.get("t", "")).strip()][:5]
    if not rows:
        return
    kind = "display"
    fallback = _font_path(kind)[1]  # no condensed font installed -> embolden the fallback with a stroke
    pill_col = th["accent"]
    pill_fg = (20, 20, 30) if lum(pill_col) > 150 else (255, 255, 255)
    top, budget, gap = 150, H - 300, 28
    gaps = gap * (len(rows) - 1)

    def layout(scale):
        items, total = [], gaps
        for text, style in rows:
            if style == "pill":
                size = _fit_size(d, text, kind, (cw - 90) * 0.98, 190, fallback)
            elif style == "num":
                size = _fit_size(d, text, kind, 400, 250, fallback)
            else:
                size = _fit_size(d, text, kind, cw * 0.98, 330 if len(text) > 3 else 230, fallback)
            size = max(24, int(size * scale))
            sw = max(1, size // 40) if fallback else 0
            f = font(kind, size)
            l, t, w, h = _ink(d, text, f, sw)
            bh = h + int(size * 0.42) if style == "pill" else (h + int(size * 0.34) if style == "num" else h)
            items.append((text, style, f, sw, l, t, w, h, bh, size))
            total += bh
        return items, total

    items, total = layout(1.0)
    if total > budget:
        items, total = layout((budget - gaps) / (total - gaps))
    y = top + max(0, (budget - total) / 2)
    for text, style, f, sw, l, t, w, h, bh, size in items:
        if style in ("pill", "num"):
            bw = cw if style == "pill" else w + int(size * 0.7)
            x0 = M if style == "pill" else (W - bw) / 2
            d.rounded_rectangle([x0, y, x0 + bw, y + bh], radius=int(bh * 0.28), fill=pill_col)
            d.text(((W - w) / 2 - l, y + (bh - h) / 2 - t), text, font=f, fill=pill_fg,
                   stroke_width=sw, stroke_fill=pill_fg)
        else:
            d.text(((W - w) / 2 - l, y - t), text, font=f, fill=th["text"], stroke_width=sw, stroke_fill=th["text"])
        y += bh + gap


def draw_arrow(d, x_right, y_mid, color):
    d.line([(x_right - 42, y_mid), (x_right - 6, y_mid)], fill=color, width=4)
    d.polygon([(x_right, y_mid), (x_right - 15, y_mid - 12), (x_right - 15, y_mid + 12)], fill=color)


def render_slide(sl, idx, total, th):
    if sl["layout"] in DD_LAYOUTS:
        return render_dd(sl, idx, total)
    img = gradient(*th["bg"])
    d = ImageDraw.Draw(img)
    cw = W - 2 * M
    # header / footer
    d.text((M, 64), HANDLE, font=font("bold", 30), fill=th["accent"])
    pg = f"{idx}/{total}"
    d.text((W - M - d.textlength(pg, font=font("reg", 30)), 64), pg, font=font("reg", 30), fill=th["muted"])
    foot = "Swipe" if idx < total else "Save  |  Share  |  Follow"
    ff = font("bold", 30)
    d.text((W - M - d.textlength(foot, font=ff) - (58 if idx < total else 0), H - 88), foot, font=ff, fill=th["muted"])
    if idx < total:
        draw_arrow(d, W - M, H - 88 + 22, th["muted"])
    d.text((M, H - 86), "DATA ANALYTICS", font=font("reg", 26), fill=th["muted"])

    if sl["layout"] == "cover":
        render_cover(d, sl, th, cw)
        return img
    if sl["layout"] == "grid":
        render_grid(img, d, sl, th, cw)
        return img

    bottom = H - 125
    if sl["callout"]:
        cf, cl, cs, chh = callout_box(d, sl["callout"], th, cw)
        content_bottom = draw_callout(d, th, M, bottom, cw, cf, cl, cs, chh) - 28
    else:
        content_bottom = bottom

    kick = clean(plain(sl["kicker"])).upper()
    d.rounded_rectangle([M, 140, M + 100, 150], radius=5, fill=th["accent"])
    if kick:
        d.text((M, 168), kick, font=font("bold", 28), fill=th["accent"])
    f, lines, size = fit_rich(d, sl["title"], th["title_font"], cw, 170, 66, 42, 1.12)
    y = 212
    y = draw_rich(d, lines, f, M, y, size * 1.12, th["title_color"], th["hl"])
    y = int(y + 26)
    area = content_bottom - y

    if sl["layout"] == "code":
        has_notes = bool(sl["notes"])
        ph = draw_code(d, sl["code"], th, M, y, cw, int(area * (0.56 if has_notes else 1.0)))
        y = int(y + ph + 24)
        if has_notes:
            draw_points(d, sl["notes"], th, M, y, cw, int(content_bottom - y), 36, "num", compact=True,
                        split=False, min_size=26)
    elif sl["layout"] == "compare":
        draw_compare(d, sl, th, M, y, cw, area)
    elif sl["layout"] == "diagram":
        render_diagram(img, d, sl["diagram"], th, M, y, cw, area)
    elif sl["layout"] == "qa":
        has_code = bool(sl["code"].strip())
        if has_code:
            ph = draw_code(d, sl["code"], th, M, y, cw, int(area * 0.5), start=36, min_size=26)
            y = int(y + ph + 22)
        draw_points(d, sl["points"], th, M, y, cw, int(content_bottom - y), 44, "num", compact=has_code)
    else:
        draw_points(d, sl["points"], th, M, y, cw, area, 50, "num")
    return img


CARD_COLORS = [(253, 226, 190), (200, 235, 208), (214, 224, 252), (250, 205, 224), (252, 243, 170), (226, 212, 247)]
INK = (28, 28, 32)


def draw_marker_title(d, lines, f, x, y, line_h, size, color):
    """Title where *highlighted* words sit on a yellow marker strip."""
    sp = d.textlength(" ", font=f)
    for ln in lines:
        cx = x
        for i, ch in enumerate(ln):
            w = sum(d.textlength(t, font=f) for t, _ in ch)
            hl = any(h for _, h in ch)
            if hl:
                nxt = i + 1 < len(ln) and any(h for _, h in ln[i + 1])
                d.rounded_rectangle([cx - 12, y + size * 0.14, cx + w + 12 + (sp if nxt else 0), y + size * 1.04],
                                    radius=12, fill=(253, 214, 99))
            sx = cx
            for t, h in ch:
                d.text((sx, y), t, font=f, fill=INK if h else color)
                sx += d.textlength(t, font=f)
            cx += w + sp
        y += line_h
    return y


def _wrap_code(code, maxch):
    out = []
    for l in code.replace("\t", "    ").strip("\n").split("\n"):
        indent = len(l) - len(l.lstrip())
        if indent > maxch // 2:
            l, indent = l.lstrip(), 0
        while len(l) > maxch:
            cut = l.rfind(" ", indent + 1, maxch)
            if cut < indent + 4:
                cut = maxch
            out.append(l[:cut].rstrip()); l = " " * (indent + 2) + l[cut:].lstrip()
        out.append(l)
    return out


def _card_fit(d, card, w, h, force=None):
    """Pick analogy / code font sizes that fit this card (or use forced sizes). Returns the layout pieces."""
    pad, hh = 20, 68
    bw = w - 2 * pad
    avail = (h - 14) - (hh + 14)
    ana = clean(plain(card["analogy"]))
    code = (card.get("code") or "").strip("\n")

    def build(asz, csz):
        al = wrap(d, ana, font("hand", asz), bw)
        ah = len(al) * asz * 1.2
        cl = _wrap_code(code, max(8, int((bw - 28) / (csz * 0.6)))) if code else []
        chh = len(cl) * csz * 1.3 + 22 if cl else 0
        return al, ah, cl, chh

    if force:
        asz, csz = force
        al, ah, cl, chh = build(asz, csz)
        return asz, csz, al, ah, cl, chh
    for asz in range(30, 21, -2):
        for csz in (24, 22, 20):
            al, ah, cl, chh = build(asz, csz)
            if ah + (12 if cl else 0) + chh <= avail:
                return asz, csz, al, ah, cl, chh
    asz, csz = 22, 20  # tightest fit: smallest sizes, trim code lines that do not fit
    al, ah, cl, chh = build(asz, csz)
    while cl and ah + 12 + len(cl) * csz * 1.3 + 22 > avail:
        cl.pop()
    chh = len(cl) * csz * 1.3 + 22 if cl else 0
    return asz, csz, al, ah, cl, chh


def draw_card(img, d, card, color, x, y, w, h, force=None, big_icons=False):
    x, y, w, h = int(x), int(y), int(w), int(h)
    d.rounded_rectangle([x + 7, y + 7, x + w + 7, y + h + 7], radius=26, fill=INK)  # hard shadow
    d.rounded_rectangle([x, y, x + w, y + h], radius=26, fill=(251, 249, 243))
    hh = 68
    try:
        d.rounded_rectangle([x, y, x + w, y + hh], radius=26, fill=color, corners=(True, True, False, False))
    except TypeError:
        d.rectangle([x, y, x + w, y + hh], fill=color)
    d.line([(x, y + hh), (x + w, y + hh)], fill=INK, width=4)
    d.rounded_rectangle([x, y, x + w, y + h], radius=26, outline=INK, width=5)
    pad = 20
    ico = emoji_image(card.get("icon"), 46)
    name_w = w - 2 * pad - (58 if ico else 0)
    fn, nl, ns = fit_text(d, clean(plain(card["name"])), "bold", name_w, hh - 16, 36, 22, 1.1)
    ty = y + (hh - len(nl) * ns * 1.1) / 2 - 2
    for l in nl:
        d.text((x + pad, ty), l, font=fn, fill=INK); ty += ns * 1.1
    if ico:
        img.paste(ico, (x + w - pad - ico.width, y + (hh - ico.height) // 2), ico)

    bw = w - 2 * pad
    top, bottom = y + hh + 14, y + h - 14
    asz, csz, al, ah, cl, chh = _card_fit(d, card, w, h, force)
    fa = font("hand", asz)
    cy = top
    for l in al:
        d.text((x + pad, cy), l, font=fa, fill=INK); cy += asz * 1.2
    if cl:
        cy += 12
        fm = font("mono", csz)
        cwid = max(d.textlength(l, font=fm) for l in cl) + 28
        d.rounded_rectangle([x + pad, cy, x + pad + min(bw, cwid), cy + chh], radius=12, fill=(214, 226, 246))
        ly = cy + 11
        for l in cl:
            d.text((x + pad + 14, ly), l, font=fm, fill=(35, 55, 100)); ly += csz * 1.3
        cy += chh
    big = emoji_image(card.get("icon"), 84)
    if big and big_icons and bottom - cy >= 92:  # spare room on every card: larger icon bottom-right, like a sticker
        img.paste(big, (x + w - pad - big.width, bottom - big.height), big)


def render_grid(img, d, sl, th, cw):
    cards = [c for c in sl["cards"] if c.get("name")][:6]
    if not cards:
        return
    hero = emoji_image(sl.get("hero"), 130)
    tw = cw - (200 if hero else 0)
    f, lines, size = fit_rich(d, sl["title"], th["title_font"], tw, 170, 88, 44, 1.08)
    y = 112
    y = draw_marker_title(d, lines, f, M, y, size * 1.08, size, th["title_color"])
    d.text((M, y + 4), f"by {HANDLE}", font=font("reg", 28), fill=th["muted"])
    y += 50
    if hero:
        hx, hy = W - M - 176, 112
        d.rounded_rectangle([hx + 6, hy + 6, hx + 176 + 6, hy + 176 + 6], radius=28, fill=(205, 205, 205))
        d.rounded_rectangle([hx, hy, hx + 176, hy + 176], radius=28, fill=(255, 255, 255), outline=(225, 225, 225), width=3)
        img.paste(hero, (hx + (176 - hero.width) // 2, hy + (176 - hero.height) // 2), hero)
    top = max(y + 20, 300)
    bottom = H - 130
    rows = math.ceil(len(cards) / 2)
    gap = 24
    cwid = (cw - gap) / 2
    chgt = (bottom - top - gap * (rows - 1)) / rows
    # one analogy size and one code size for the whole slide, so every card looks consistent
    fits = [_card_fit(d, card, cw if (i == len(cards) - 1 and len(cards) % 2 == 1) else cwid, chgt)
            for i, card in enumerate(cards)]
    force = (min(f[0] for f in fits), min(f[1] for f in fits))
    big_icons = True
    for i, card in enumerate(cards):  # large icons only if EVERY card has spare room, so the slide stays consistent
        w_i = cw if (i == len(cards) - 1 and len(cards) % 2 == 1) else cwid
        _, _, _, ah_i, cl_i, chh_i = _card_fit(d, card, w_i, chgt, force)
        if (chgt - 28 - 68 - 14) - ah_i - (12 if cl_i else 0) - chh_i < 92:
            big_icons = False
    for i, card in enumerate(cards):
        r, col = divmod(i, 2)
        full = i == len(cards) - 1 and len(cards) % 2 == 1
        draw_card(img, d, card, CARD_COLORS[i % len(CARD_COLORS)], M + col * (cwid + gap), top + r * (chgt + gap),
                  cw if full else cwid, chgt, force, big_icons)


# ---------------------------- Diagrams ----------------------------
JOIN_SQL = {"inner": "INNER JOIN", "left": "LEFT JOIN", "right": "RIGHT JOIN", "full": "FULL OUTER JOIN",
            "union": "UNION", "intersect": "INTERSECT", "except": "EXCEPT",
            "left_anti": "LEFT JOIN ... WHERE B IS NULL", "right_anti": "RIGHT JOIN ... WHERE A IS NULL"}


def _arrow_down(d, cx, y0, y1, color):
    d.line([(cx, y0), (cx, y1 - 10)], fill=color, width=5)
    d.polygon([(cx - 15, y1 - 16), (cx + 15, y1 - 16), (cx, y1 + 2)], fill=color)


def _arrow_right(d, x0, x1, cy, color):
    d.line([(x0, cy), (x1 - 10, cy)], fill=color, width=5)
    d.polygon([(x1 - 16, cy - 15), (x1 - 16, cy + 15), (x1 + 2, cy)], fill=color)


def _diag_venn(img, d, spec, th, x, y, w, h):
    join = str(spec.get("join", "inner")).lower()
    left = clean(plain(spec.get("left") or "A"))[:12]
    right = clean(plain(spec.get("right") or "B"))[:12]
    r = int(min(w * 0.27, h * 0.34))
    off = int(r * 0.62)
    cx, cy = x + w // 2, y + int(h * 0.46)
    ca, cb = (cx - off, cy), (cx + off, cy)

    def circ(c):
        m = Image.new("L", (W, H), 0)
        ImageDraw.Draw(m).ellipse([c[0] - r, c[1] - r, c[0] + r, c[1] + r], fill=255)
        return m
    A, B = circ(ca), circ(cb)
    regions = {"inner": ImageChops.multiply(A, B), "left": A, "right": B, "full": ImageChops.lighter(A, B),
               "left_anti": ImageChops.subtract(A, B), "right_anti": ImageChops.subtract(B, A)}
    regions.update({"intersect": regions["inner"], "union": regions["full"], "except": regions["left_anti"]})
    sel = regions.get(join, regions["inner"])
    base = blend(mid_bg(th), th["text"], 0.10)
    img.paste(Image.new("RGB", (W, H), base), (0, 0), ImageChops.lighter(A, B))
    img.paste(Image.new("RGB", (W, H), th["accent"]), (0, 0), sel)
    for c_ in (ca, cb):
        d.ellipse([c_[0] - r, c_[1] - r, c_[0] + r, c_[1] + r], outline=th["text"], width=6)
    fn = font("bold", 38)
    for c_, name in ((ca, left), (cb, right)):
        tw = d.textlength(name, font=fn)
        d.text((c_[0] - tw / 2, cy - r - 58), name, font=fn, fill=th["text"])
    label = JOIN_SQL.get(join, "INNER JOIN")
    fm = font("monob", 34 if len(label) < 20 else 26)
    tw = d.textlength(label, font=fm)
    ty = cy + r + 40
    d.rounded_rectangle([cx - tw / 2 - 28, ty, cx + tw / 2 + 28, ty + 70], radius=18, fill=th["code_bg"])
    d.text((cx - tw / 2, ty + 14), label, font=fm, fill=th["code_text"])


def _diag_flow(img, d, spec, th, x, y, w, h):
    steps = [st_ for st_ in (spec.get("steps") or []) if isinstance(st_, dict) and st_.get("label")][:6]
    n = len(steps)
    gap = 34 if n <= 4 else 24
    bh = min(150, (h - gap * (n - 1)) / n)
    card = blend(mid_bg(th), th["text"], 0.09)
    fg = (20, 20, 30) if lum(th["accent"]) > 140 else (255, 255, 255)
    total = n * bh + gap * (n - 1)
    y0 = y + max(0, (h - total) / 2)
    for i, st_ in enumerate(steps):
        by = y0 + i * (bh + gap)
        d.rounded_rectangle([x, by, x + w, by + bh], radius=22, fill=card)
        bd = min(76, int(bh * 0.6))
        d.ellipse([x + 24, by + (bh - bd) / 2, x + 24 + bd, by + (bh + bd) / 2], fill=th["accent"])
        d.text((x + 24 + bd / 2, by + bh / 2), str(i + 1), font=font("bold", int(bd * 0.5)), fill=fg, anchor="mm")
        tx, tw = x + 24 + bd + 26, w - (24 + bd + 26) - 24
        sub_ = clean(plain(st_.get("sub", "")))
        fl, ll, ls = fit_text(d, clean(plain(st_["label"])), "bold", tw, bh * (0.5 if sub_ else 0.8), 40, 26, 1.1)
        fs, sl_, ss = fit_text(d, sub_, "reg", tw, bh * 0.42, 30, 22, 1.2) if sub_ else (None, [], 0)
        blk = len(ll) * ls * 1.1 + (len(sl_) * ss * 1.2 + 4 if sub_ else 0)
        ty = by + (bh - blk) / 2
        for l in ll:
            d.text((tx, ty), l, font=fl, fill=th["text"]); ty += ls * 1.1
        ty += 4
        for l in sl_:
            d.text((tx, ty), l, font=fs, fill=th["muted"]); ty += ss * 1.2
        if i < n - 1:
            _arrow_down(d, x + w // 2, by + bh + 3, by + bh + gap - 1, th["accent"])


def _draw_table(d, t, th, x, y, w, h, rh=None):
    cols = [clean(plain(c_)) for c_ in (t.get("columns") or [])][:4]
    rows = [[clean(plain(v)) for v in r][:len(cols)] for r in (t.get("rows") or []) if isinstance(r, (list, tuple))][:5]
    hl = set(int(i) for i in (t.get("highlight") or []) if str(i).lstrip("-").isdigit())
    title = clean(plain(t.get("title", "")))
    ty = y
    if title:
        d.text((x, ty), title, font=font("bold", 30), fill=th["text"]); ty += 46
    nrow = len(rows) + 1
    rh = rh or min(64, (h - (ty - y)) / nrow)
    size = max(18, min(34, int(rh / 1.7)))
    f, fb = font("reg", size), font("bold", size)
    cw_ = w / max(1, len(cols))
    fg = (20, 20, 30) if lum(th["accent"]) > 140 else (255, 255, 255)
    card = blend(mid_bg(th), th["text"], 0.07)
    tint = blend(mid_bg(th), th["accent"], 0.30)
    groups = [int(g) if str(g).lstrip("-").isdigit() else 0 for g in (t.get("groups") or [])]
    for ri in range(nrow):
        ry = ty + ri * rh
        if ri == 0:
            d.rounded_rectangle([x, ry, x + w, ry + rh], radius=10, fill=th["accent"])
        else:
            gi = ri - 1
            if groups and gi < len(groups):
                d.rectangle([x, ry, x + w, ry + rh], fill=blend(CARD_COLORS[groups[gi] % len(CARD_COLORS)], (255, 255, 255), 0.25))
            else:
                d.rectangle([x, ry, x + w, ry + rh], fill=tint if gi in hl else (card if ri % 2 else mid_bg(th)))
        vals = cols if ri == 0 else (rows[ri - 1] + [""] * len(cols))[:len(cols)]
        for ci, v in enumerate(vals):
            fnt = fb if (ri == 0 or (ri - 1) in hl) else f
            while d.textlength(v, font=fnt) > cw_ - 14 and len(v) > 2:
                v = v[:-2] + "…" if not v.endswith("…") else v[:-2] + "…"
            d.text((x + ci * cw_ + 10, ry + (rh - size) / 2 - 2), v, font=fnt,
                   fill=fg if ri == 0 else (INK if (groups and ri - 1 < len(groups)) else th["text"]))
    d.rounded_rectangle([x, ty, x + w, ty + nrow * rh], radius=10, outline=blend(mid_bg(th), th["text"], 0.35), width=2)


def _diag_tables(img, d, spec, th, x, y, w, h):
    tabs = [t for t in (spec.get("tables") or []) if isinstance(t, dict) and t.get("columns")][:3]
    n = len(tabs)
    if n == 0:
        return
    horizontal = n == 2 and sum(len(t["columns"]) for t in tabs) <= 6
    if n == 1 or horizontal:
        maxrows = max(len([r for r in (t.get("rows") or []) if isinstance(r, (list, tuple))][:5]) for t in tabs)
        rh = min(78, (h - 46) / (maxrows + 1))
        need = 46 + (maxrows + 1) * rh
        y_c = y + max(0, (h - need) / 2 - 20)
        if n == 1:
            _draw_table(d, tabs[0], th, x, y_c, w, h, rh)
        else:
            aw = (w - 90) / 2
            _draw_table(d, tabs[0], th, x, y_c, aw, h, rh)
            _draw_table(d, tabs[1], th, x + aw + 90, y_c, aw, h, rh)
            _arrow_right(d, x + aw + 14, x + aw + 76, y_c + 46 + (maxrows + 1) * rh / 2, th["accent"])
    else:
        ah = (h - 56 * (n - 1)) / n
        for i, t in enumerate(tabs):
            ty = y + i * (ah + 56)
            _draw_table(d, t, th, x, ty, w, ah)
            if i < n - 1:
                _arrow_down(d, x + w // 2, ty + ah + 6, ty + ah + 52, th["accent"])


def _diag_bar(img, d, spec, th, x, y, w, h):
    labels = [clean(plain(v)) for v in (spec.get("labels") or [])][:6]
    vals = []
    for v in (spec.get("values") or [])[:len(labels)]:
        try:
            vals.append(max(0.0, float(v)))
        except (TypeError, ValueError):
            vals.append(0.0)
    n = len(vals)
    if n < 2:
        return
    vmax = max(vals) or 1.0
    hi = spec.get("highlight")
    hi = int(hi) if str(hi).lstrip("-").isdigit() else -1
    base_y = y + h - 76
    chart_h = (h - 76 - 60)
    slot = w / n
    bw = slot * 0.62
    grey = blend(mid_bg(th), th["text"], 0.30)
    for i, (lab, v) in enumerate(zip(labels, vals)):
        bh = max(8, chart_h * v / vmax)
        bx = x + slot * i + (slot - bw) / 2
        d.rounded_rectangle([bx, base_y - bh, bx + bw, base_y], radius=14, fill=th["accent"] if i == hi else grey)
        vt = f"{v:g}"
        fv = font("bold", 32)
        d.text((bx + bw / 2, base_y - bh - 12), vt, font=fv, fill=th["text"], anchor="ms")
        fl, ll, ls = fit_text(d, lab, "reg", slot - 8, 64, 28, 20, 1.1)
        ty = base_y + 14
        for l in ll[:2]:
            d.text((x + slot * i + slot / 2 - d.textlength(l, font=fl) / 2, ty), l, font=fl, fill=th["muted"]); ty += ls * 1.1
    d.line([(x, base_y), (x + w, base_y)], fill=th["text"], width=4)


PALETTE = [(220, 38, 38), (37, 99, 235), (22, 163, 74), (234, 179, 8), (147, 51, 234), (100, 116, 139)]


def _nums(vals, n=None):
    out = []
    for v in vals or []:
        try:
            out.append(float(v))
        except (TypeError, ValueError):
            out.append(0.0)
    return out[:n] if n else out


def _hi(spec, n):
    h_ = spec.get("highlight")
    return int(h_) if str(h_).lstrip("-").isdigit() and 0 <= int(h_) < n else -1


def _on(col):
    """Readable text colour on a filled shape."""
    return (20, 20, 30) if lum(col) > 150 else (255, 255, 255)


def _diag_line(img, d, spec, th, x, y, w, h):
    labels = [clean(plain(v)) for v in (spec.get("labels") or [])][:8]
    vals = _nums(spec.get("values"), len(labels))
    n = len(vals)
    if n < 2:
        return
    hi = _hi(spec, n)
    left, right, top, bot = x + 40, x + w - 40, y + 60, y + h - 70
    vmax = max(vals) or 1.0
    gridc = blend(mid_bg(th), th["text"], 0.15)
    for k in range(5):
        gy = bot - (bot - top) * k / 4
        d.line([(left - 10, gy), (right + 10, gy)], fill=gridc, width=2)
    pts = [(left + (right - left) * i / (n - 1), bot - (bot - top) * v / vmax) for i, v in enumerate(vals)]
    d.line(pts, fill=th["accent"], width=7, joint="curve")
    for i, ((px_, py_), v, lab) in enumerate(zip(pts, vals, labels)):
        r_ = 15 if i == hi else 9
        d.ellipse([px_ - r_, py_ - r_, px_ + r_, py_ + r_], fill=th["accent"] if i == hi else th["text"],
                  outline=mid_bg(th), width=3)
        d.text((px_, py_ - r_ - 8), f"{v:g}", font=font("bold", 28), fill=th["text"], anchor="ms")
        d.text((px_, bot + 16), lab[:9], font=font("reg", 24), fill=th["muted"], anchor="mt")
    d.line([(left - 10, bot), (right + 10, bot)], fill=th["text"], width=4)


def _diag_scatter(img, d, spec, th, x, y, w, h):
    pts = []
    for p_ in spec.get("points") or []:
        try:
            pts.append((float(p_[0]), float(p_[1])))
        except (TypeError, ValueError, IndexError):
            continue
    pts = pts[:30]
    if len(pts) < 3:
        return
    xs, ys = [q[0] for q in pts], [q[1] for q in pts]
    xmin, xmax, ymin, ymax = min(xs), max(xs), min(ys), max(ys)
    xmax = xmax if xmax != xmin else xmin + 1
    ymax = ymax if ymax != ymin else ymin + 1
    left, right, top, bot = x + 70, x + w - 30, y + 50, y + h - 90
    sx = lambda v: left + (right - left) * (v - xmin) / (xmax - xmin)
    sy = lambda v: bot - (bot - top) * (v - ymin) / (ymax - ymin)
    gridc = blend(mid_bg(th), th["text"], 0.15)
    for k in range(1, 5):
        gy = bot - (bot - top) * k / 4
        d.line([(left, gy), (right, gy)], fill=gridc, width=2)
    d.line([(left, top - 10), (left, bot)], fill=th["text"], width=4)
    d.line([(left, bot), (right + 10, bot)], fill=th["text"], width=4)
    if spec.get("trend", True):
        n = len(pts)
        mx, my = sum(xs) / n, sum(ys) / n
        sxx = sum((a_ - mx) ** 2 for a_ in xs)
        if sxx > 0:
            b_ = sum((a_ - mx) * (c_ - my) for a_, c_ in pts) / sxx
            a0 = my - b_ * mx
            clamp = lambda v: min(max(v, top), bot)
            d.line([(sx(xmin), clamp(sy(a0 + b_ * xmin))), (sx(xmax), clamp(sy(a0 + b_ * xmax)))],
                   fill=th["text"], width=5)
    for a_, c_ in pts:
        d.ellipse([sx(a_) - 12, sy(c_) - 12, sx(a_) + 12, sy(c_) + 12], fill=th["accent"], outline=mid_bg(th), width=3)
    fs = font("reg", 24)
    d.text((left, bot + 10), f"{xmin:g}", font=fs, fill=th["muted"], anchor="mt")
    d.text((right, bot + 10), f"{xmax:g}", font=fs, fill=th["muted"], anchor="mt")
    d.text((left - 10, bot), f"{ymin:g}", font=fs, fill=th["muted"], anchor="rs")
    d.text((left - 10, top + 6), f"{ymax:g}", font=fs, fill=th["muted"], anchor="rs")
    xl = clean(plain(spec.get("x_label", "")))
    yl = clean(plain(spec.get("y_label", "")))
    if xl:
        d.text(((left + right) / 2, bot + 46), xl, font=font("bold", 28), fill=th["text"], anchor="mt")
    if yl:
        d.text((left, y + 6), yl, font=font("bold", 28), fill=th["text"], anchor="lt")


def _diag_hist(img, d, spec, th, x, y, w, h):
    bins = [clean(plain(v)) for v in (spec.get("bins") or [])][:8]
    counts = _nums(spec.get("counts"), len(bins))
    n = len(counts)
    if n < 3:
        return
    base_y, top = y + h - 70, y + 80
    slot = w / n
    vmax = max(counts) or 1.0
    grey = blend(mid_bg(th), th["text"], 0.30)
    for i, (lab, v) in enumerate(zip(bins, counts)):
        bh = max(6, (base_y - top) * v / vmax)
        d.rectangle([x + slot * i + 3, base_y - bh, x + slot * (i + 1) - 3, base_y], fill=grey)
        d.text((x + slot * i + slot / 2, base_y + 14), lab[:8], font=font("reg", 24), fill=th["muted"], anchor="mt")
    d.line([(x, base_y), (x + w, base_y)], fill=th["text"], width=4)
    for mi, m in enumerate((spec.get("marks") or [])[:3]):
        try:
            at = float(m.get("at"))
        except (TypeError, ValueError, AttributeError):
            continue
        xm = x + slot * (at + 0.5)
        col = PALETTE[mi % len(PALETTE)]
        yy = top - 10
        while yy < base_y:  # dashed vertical marker
            d.line([(xm, yy), (xm, min(yy + 16, base_y))], fill=col, width=6)
            yy += 28
        lab = clean(plain(m.get("label", "")))
        fb = font("bold", 28)
        tw = d.textlength(lab, font=fb)
        ty = y + (mi % 2) * 40
        d.rounded_rectangle([xm - tw / 2 - 14, ty, xm + tw / 2 + 14, ty + 40], radius=12, fill=col)
        d.text((xm, ty + 20), lab, font=fb, fill=_on(col), anchor="mm")


def _diag_pie(img, d, spec, th, x, y, w, h):
    labels = [clean(plain(v)) for v in (spec.get("labels") or [])][:6]
    vals = _nums(spec.get("values"), len(labels))
    total = sum(vals)
    if len(vals) < 2 or total <= 0:
        return
    r = int(min(h * 0.42, w * 0.27))
    cx, cy = x + r + 10, y + h // 2
    start = -90.0
    for i, v in enumerate(vals):
        ext = 360.0 * v / total
        d.pieslice([cx - r, cy - r, cx + r, cy + r], start, start + ext, fill=PALETTE[i % 6], outline=mid_bg(th), width=4)
        start += ext
    hole = int(r * 0.42)
    d.ellipse([cx - hole, cy - hole, cx + hole, cy + hole], fill=mid_bg(th))
    lx = cx + r + 50
    row_h = min(78, (h - 20) / len(vals))
    ly = y + (h - row_h * len(vals)) / 2
    for i, (lab, v) in enumerate(zip(labels, vals)):
        d.rounded_rectangle([lx, ly + row_h / 2 - 15, lx + 30, ly + row_h / 2 + 15], radius=8, fill=PALETTE[i % 6])
        txt = f"{lab}  {round(100 * v / total)}%"
        f_, ls_, sz_ = fit_text(d, txt, "bold", x + w - (lx + 46), row_h, 32, 22, 1.1)
        d.text((lx + 46, ly + row_h / 2 - sz_ * 0.6), ls_[0], font=f_, fill=th["text"])
        ly += row_h


def _diag_funnel(img, d, spec, th, x, y, w, h):
    labels = [clean(plain(v)) for v in (spec.get("labels") or [])][:6]
    vals = _nums(spec.get("values"), len(labels))
    n = len(vals)
    if n < 2 or max(vals) <= 0:
        return
    top_v = vals[0] if vals[0] > 0 else max(vals)
    gap = 14
    bh = min(110, (h - gap * (n - 1)) / n)
    y0 = y + max(0, (h - (bh * n + gap * (n - 1))) / 2)
    for i, (lab, v) in enumerate(zip(labels, vals)):
        bw = max(w * 0.30, w * v / top_v)
        by = y0 + i * (bh + gap)
        col = blend(th["accent"], mid_bg(th), min(0.7, i * 0.14))
        d.rounded_rectangle([x + (w - bw) / 2, by, x + (w + bw) / 2, by + bh], radius=16, fill=col)
        pct = f"  ({round(100 * v / top_v)}%)" if i else ""
        txt = f"{lab}: {v:g}{pct}"
        f_, ls_, sz_ = fit_text(d, txt, "bold", bw - 24, bh - 10, 32, 20, 1.05)
        d.text((x + w / 2, by + bh / 2), ls_[0], font=f_, fill=_on(col), anchor="mm")


def _diag_matrix(img, d, spec, th, x, y, w, h):
    rl = [clean(plain(v)) for v in (spec.get("row_labels") or [])][:4]
    cl = [clean(plain(v)) for v in (spec.get("col_labels") or [])][:4]
    cells = [[clean(plain(v)) for v in r][:4] for r in (spec.get("cells") or []) if isinstance(r, (list, tuple))][:4]
    nr = len(cells)
    nc = max((len(r) for r in cells), default=0)
    if not nr or not nc:
        return
    hl = set()
    for pr in spec.get("highlight") or []:
        try:
            hl.add((int(pr[0]), int(pr[1])))
        except (TypeError, ValueError, IndexError):
            pass
    ct = clean(plain(spec.get("col_title", "")))
    rt = clean(plain(spec.get("row_title", "")))
    lw = 230 if (rl or rt) else 0
    hdr = 64
    title_h = 52 if ct else 0
    cwid = (w - lw) / nc
    chgt = min(150, (h - title_h - hdr) / nr)
    block = title_h + hdr + nr * chgt
    y0 = y + max(0, (h - block) / 2 - 10)
    card = blend(mid_bg(th), th["text"], 0.09)
    tint = blend(mid_bg(th), th["accent"], 0.40)
    if ct:
        d.text((x + lw + (w - lw) / 2, y0 + 8), ct, font=font("bold", 28), fill=th["accent"], anchor="mt")
    if rt:
        d.text((x, y0 + title_h + hdr / 2), rt, font=font("bold", 28), fill=th["accent"], anchor="lm")
    for ci in range(nc):
        lab = cl[ci] if ci < len(cl) else ""
        d.text((x + lw + cwid * ci + cwid / 2, y0 + title_h + hdr / 2), lab, font=font("bold", 28), fill=th["text"], anchor="mm")
    for ri in range(nr):
        ry = y0 + title_h + hdr + ri * chgt
        if lw:
            d.text((x + lw - 16, ry + chgt / 2), rl[ri] if ri < len(rl) else "", font=font("bold", 28), fill=th["text"], anchor="rm")
        for ci in range(nc):
            v = cells[ri][ci] if ci < len(cells[ri]) else ""
            cx0 = x + lw + cwid * ci
            d.rounded_rectangle([cx0 + 5, ry + 5, cx0 + cwid - 5, ry + chgt - 5], radius=16, fill=tint if (ri, ci) in hl else card)
            f_, ls_, sz_ = fit_text(d, v, "bold", cwid - 36, chgt - 24, 40, 22, 1.1)
            d.text((cx0 + cwid / 2, ry + chgt / 2), ls_[0] if ls_ else "", font=f_, fill=th["text"], anchor="mm")


def _er_box(d, ent, th, x, y, w, fs):
    cols = [clean(plain(c_)) for c_ in (ent.get("columns") or [])][:5]
    name = clean(plain(ent.get("name", "")))
    hh, rh = fs * 2.0, fs * 1.75
    hgt = hh + len(cols) * rh + 10
    d.rounded_rectangle([x, y, x + w, y + hgt], radius=14, fill=blend(mid_bg(th), (255, 255, 255), 0.55), outline=th["text"], width=3)
    try:
        d.rounded_rectangle([x, y, x + w, y + hh], radius=14, fill=th["accent"], corners=(True, True, False, False))
    except TypeError:
        d.rectangle([x, y, x + w, y + hh], fill=th["accent"])
    fh = font("bold", fs + 4)
    d.text((x + w / 2, y + hh / 2), name[:18], font=fh, fill=_on(th["accent"]), anchor="mm")
    for i, c_ in enumerate(cols):
        ry = y + hh + 5 + i * rh
        key = c_.upper()
        if "(FK)" in key:
            d.rectangle([x + 3, ry, x + w - 3, ry + rh], fill=blend(mid_bg(th), th["accent"], 0.22))
        fnt = font("bold" if "(PK)" in key else "reg", fs)
        while d.textlength(c_, font=fnt) > w - 24 and len(c_) > 3:
            c_ = c_[:-2] + "\u2026" if not c_.endswith("\u2026") else c_[:-2] + "\u2026"
        d.text((x + 14, ry + (rh - fs) / 2 - 2), c_, font=fnt, fill=INK)
    return hgt


def _diag_er(img, d, spec, th, x, y, w, h):
    ents = [e for e in (spec.get("entities") or []) if isinstance(e, dict) and e.get("name")][:5]
    n = len(ents)
    if n < 2:
        return
    labels = [clean(plain(l.get("label", ""))) if isinstance(l, dict) else "" for l in (spec.get("links") or [])]
    lab = lambda i: labels[i] if i < len(labels) and labels[i] else "1 : many"
    fs = 30 if n == 2 else (23 if n == 3 else 19)
    boxes = []
    if n <= 3:
        gap = 190 if n == 2 else 90
        bw = (w - gap * (n - 1)) / n
        hts = [fs * 2.0 + min(5, len(e.get("columns") or [])) * fs * 1.75 + 10 for e in ents]
        y0 = y + max(0, (h - max(hts)) / 2 - 20)
        for i in range(n):
            boxes.append((x + i * (bw + gap), y0, bw, hts[i]))
        links = [(i, i + 1) for i in range(n - 1)]
    else:
        bw = (w - 60) / 3
        hts = [fs * 2.0 + min(5, len(e.get("columns") or [])) * fs * 1.75 + 10 for e in ents]
        rows_h = max(hts)
        gy = (h - 3 * rows_h) / 2
        ys = [y + max(0, gy * 0.5), y + max(0, gy * 0.5) + rows_h + max(10, gy), y + max(0, gy * 0.5) + 2 * (rows_h + max(10, gy))]
        pos = [(1, 1), (0, 0), (2, 0), (0, 2), (2, 2)]
        for i in range(n):
            cx_, ry_ = pos[i]
            boxes.append((x + cx_ * (bw + 30), ys[ry_], bw, hts[i]))
        links = [(0, i) for i in range(1, n)]
    for k, (a_, b_) in enumerate(links):  # links first, boxes drawn over their ends
        ax, ay, aw, ah = boxes[a_]
        bx, by, bw_, bh_ = boxes[b_]
        p1 = (ax + aw / 2, ay + ah / 2)
        p2 = (bx + bw_ / 2, by + bh_ / 2)
        d.line([p1, p2], fill=th["accent"], width=6)
        mx, my = (p1[0] + p2[0]) / 2, (p1[1] + p2[1]) / 2
        t_ = lab(k)
        fl = font("bold", 24)
        tw = d.textlength(t_, font=fl)
        d.rounded_rectangle([mx - tw / 2 - 10, my - 18, mx + tw / 2 + 10, my + 18], radius=10, fill=mid_bg(th), outline=th["accent"], width=2)
        d.text((mx, my), t_, font=fl, fill=th["text"], anchor="mm")
    for e, (bx, by, bw_, bh_) in zip(ents, boxes):
        _er_box(d, e, th, bx, by, bw_, fs)


def _diag_layers(img, d, spec, th, x, y, w, h):
    layers = [l for l in (spec.get("layers") or []) if isinstance(l, dict) and l.get("label")][:6]
    n = len(layers)
    if n < 2:
        return
    gap = 14
    bh = min(120, (h - gap * (n - 1)) / n)
    y0 = y + max(0, (h - (bh * n + gap * (n - 1))) / 2)
    for i, l in enumerate(layers):  # first item = foundation = bottom
        by = y0 + (n - 1 - i) * (bh + gap)
        col = blend(mid_bg(th), th["accent"], 0.30 + 0.65 * (1 - i / max(1, n - 1)))
        d.rounded_rectangle([x, by, x + w, by + bh], radius=20, fill=col)
        fg = _on(col)
        sub_ = clean(plain(l.get("sub", "")))
        fl, ll, ls = fit_text(d, clean(plain(l["label"])), "bold", w - 60, bh * (0.5 if sub_ else 0.8), 38, 24, 1.05)
        fs_, sl_, ss = fit_text(d, sub_, "reg", w - 60, bh * 0.38, 28, 20, 1.1) if sub_ else (None, [], 0)
        blk = ls * 1.05 + (ss * 1.1 + 4 if sub_ else 0)
        ty = by + (bh - blk) / 2
        d.text((x + 30, ty), ll[0], font=fl, fill=fg)
        if sub_:
            d.text((x + 30, ty + ls * 1.05 + 4), sl_[0], font=fs_, fill=fg)


def render_diagram(img, d, spec, th, x, y, w, h):
    kind = str(spec.get("type", "")).lower()
    cap = clean(plain(spec.get("caption", "")))
    hd = h
    cl, cs, fc = [], 0, None
    if cap:
        fc, cl, cs = fit_text(d, cap, "reg", w, 90, 30, 24, 1.3)
        hd = h - len(cl) * cs * 1.3 - 24
    draw = {"venn": _diag_venn, "flow": _diag_flow, "tables": _diag_tables, "bar": _diag_bar, "line": _diag_line,
            "scatter": _diag_scatter, "hist": _diag_hist, "pie": _diag_pie, "funnel": _diag_funnel,
            "matrix": _diag_matrix, "er": _diag_er, "layers": _diag_layers}.get(kind)
    if draw:
        try:
            draw(img, d, spec, th, x, y, w, hd)
        except Exception:  # a malformed diagram must never break the whole slide set
            pass
    ty = y + hd + 24
    for l in cl:
        d.text((x + w / 2 - d.textlength(l, font=fc) / 2, ty), l, font=fc, fill=th["muted"]); ty += cs * 1.3


def make_images(topic, c, template_name):
    th = TEMPLATES[template_name]
    slides = c.get("carousel_slides") or []
    out = []
    if slides:
        n = len(slides)
        for i, sl in enumerate(slides, 1):
            out.append((f"slide_{i:02d}.png", render_slide(sl, i, n, th)))
    else:  # Reel / single image -> cover thumbnail
        cov = c.get("cover") or {}
        cover = normalize_slide(dict(layout="cover", lines=cov.get("lines"),
                                     title=cov.get("title") or c.get("cover_text") or topic.get("topic", "")), 1)
        out.append(("cover.png", render_slide(cover, 1, 1, th)))
    files = []
    for name, im in out:
        b = io.BytesIO(); im.save(b, "PNG"); files.append((name, b.getvalue()))
    return files


def zip_files(files):
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in files:
            z.writestr(n, data)
    return b.getvalue()


def pdf_from_pngs(files, title="Instagram carousel"):
    """All slide PNGs -> one PDF, one slide per page, high quality so code text stays sharp."""
    pages = [Image.open(io.BytesIO(data)).convert("RGB") for _, data in files]
    buf = io.BytesIO()
    kw = dict(save_all=True, append_images=pages[1:], resolution=150.0)  # 1080x1350 px -> 7.2 x 9 in pages
    try:
        pages[0].save(buf, "PDF", quality=95, subsampling=0, title=title, author=HANDLE, **kw)
    except (TypeError, ValueError):  # older Pillow without these options
        buf = io.BytesIO()
        pages[0].save(buf, "PDF", **kw)
    return buf.getvalue()
# ---------------------------- Deep Dive template (reference-style decks) ----------------------------
# Layouts: dd_cover (poster), dd_cards (3 bar cards + compare + banner), dd_hub (skill-map diagram),
# dd_skill (what / why / tested example / learn 3 / mistake / interview / start today).
DD_LAYOUTS = ("dd_cover", "dd_cards", "dd_hub", "dd_skill")
DD = dict(
    ink=(17, 20, 38), muted=(98, 102, 118), blue=(59, 91, 245), teal=(40, 120, 108), orange=(184, 72, 30),
    line=(222, 223, 230), code=(242, 241, 237), dark=(16, 20, 40),
    red=((252, 231, 231), (160, 35, 35)), green=((222, 244, 232), (28, 105, 66)),
    info=((226, 232, 255), (44, 76, 196)), neutral=((236, 236, 240), (90, 94, 110)),
    solid=((59, 91, 245), (255, 255, 255)))
DD_ACCENTS = [DD["blue"], DD["teal"], DD["orange"]]
DD_TONE = {"weak": "red", "bad": "red", "red": "red", "good": "green", "ok": "green", "green": "green",
           "info": "info", "blue": "info", "neutral": "neutral", "solid": "solid"}
DD_RESULT_BG = {"red": (252, 234, 234), "green": (228, 244, 236), "info": (230, 237, 255),
                "neutral": (242, 241, 237), "solid": (230, 237, 255)}


def _dd_bg():
    img = Image.new("RGB", (W, H), (250, 249, 246))
    mask = Image.new("L", (W, H), 0)
    ImageDraw.Draw(mask).ellipse([W - 640, -520, W + 520, 460], fill=130)
    mask = mask.filter(ImageFilter.GaussianBlur(130))
    img.paste(Image.new("RGB", (W, H), (233, 236, 252)), (0, 0), mask)
    return img


def _dd_card(d, x, y, w, h, fill=(255, 255, 255), radius=22, outline=(232, 232, 238)):
    x, y, w, h = int(x), int(y), int(w), int(h)
    for off, col in ((7, (241, 241, 245)), (4, (235, 235, 240)), (2, (228, 228, 235))):
        d.rounded_rectangle([x, y + off, x + w, y + h + off], radius=radius, fill=col)
    d.rounded_rectangle([x, y, x + w, y + h], radius=radius, fill=fill, outline=outline, width=2)


def _dd_text(d, text, kind, size, x, y, w, color, lh=1.3, draw=True):
    text = clean(plain(text))
    if not text.strip():
        return 0
    f = font(kind, max(10, int(size)))
    lines = wrap(d, text, f, w)
    if draw:
        ty = y
        for l in lines:
            d.text((x, ty), l, font=f, fill=color)
            ty += size * lh
    return len(lines) * size * lh


def _dd_label(d, text, x, y, size, color, draw=True, track=1.6):
    f = font("uib", max(10, int(size)))
    t = clean(plain(text)).upper()
    if draw:
        cx = x
        for ch in t:
            d.text((cx, y), ch, font=f, fill=color)
            cx += d.textlength(ch, font=f) + track
    return size * 1.35


def _dd_chip(d, text, x, y, size, tone, draw=True):
    bg, fg = DD[DD_TONE.get(str(tone).lower(), "neutral")]
    f = font("uib", max(10, int(size)))
    t = clean(plain(text)).upper()
    tw = sum(d.textlength(ch, font=f) + 1.2 for ch in t)
    pw, ph = tw + size * 1.1, size * 1.9
    if draw:
        d.rounded_rectangle([x, y, x + pw, y + ph], radius=8, fill=bg)
        cx = x + size * 0.55
        for ch in t:
            d.text((cx, y + (ph - size) / 2 - 2), ch, font=f, fill=fg)
            cx += d.textlength(ch, font=f) + 1.2
    return pw, ph


def _dd_title(d, text, x, y, w, max_h, start, minimum, draw=True, color=None, hl=None):
    """Serif title; *words* in asterisks become blue italics. Returns (height, size)."""
    color, hl = color or DD["ink"], hl or DD["blue"]
    toks = []
    for part in re.findall(r"\*[^*]+\*|[^*]+", clean(str(text))):
        is_hl = part.startswith("*")
        for k_, wd in enumerate(part.strip("*").split()):
            glue = (not is_hl) and k_ == 0 and bool(toks) and wd[:1] in ",.;:!?)"
            toks.append((wd, is_hl, glue))
    start = max(int(start), minimum)
    lines, hgt, size, fr, fi, sp = [], 0, start, None, None, 0
    for size in range(start, minimum - 1, -2):
        fr, fi = font("serif2", size), font("serif2i", size)
        sp = d.textlength(" ", font=fr)
        lines, cur, cw = [], [], 0
        for wd, h_, gl in toks:
            ww = d.textlength(wd, font=fi if h_ else fr)
            add = ww if (not cur or gl) else sp + ww
            if cur and cw + add > w and not gl:
                lines.append(cur)
                cur, cw = [(wd, h_, ww, gl)], ww
            else:
                cur.append((wd, h_, ww, gl))
                cw += add
        if cur:
            lines.append(cur)
        hgt = len(lines) * size * 1.08
        if hgt <= max_h:
            break
    if draw:
        ty = y
        for ln in lines:
            cx = x
            for k_, (wd, h_, ww, gl) in enumerate(ln):
                d.text((cx, ty), wd, font=fi if h_ else fr, fill=hl if h_ else color)
                nxt_glue = k_ + 1 < len(ln) and ln[k_ + 1][3]
                cx += ww + (0 if nxt_glue else sp)
            ty += size * 1.08
    return hgt, size


def _dd_frame(d, idx, total, label):
    f = font("uib", 22)
    d.text((M, 54), HANDLE.upper(), font=f, fill=DD["muted"])
    d.text((W / 2, 54), clean(plain(label)).upper()[:34], font=f, fill=DD["muted"], anchor="ma")
    d.text((W - M, 54), f"{idx:02d} / {total}", font=f, fill=DD["blue"], anchor="ra")
    d.line([(M, 96), (W - M, 96)], fill=DD["line"], width=2)
    y, x0, x1 = H - 62, M, W - M - 170
    step = (x1 - x0) / max(1, total - 1)
    d.line([(x0, y), (x1, y)], fill=(228, 228, 234), width=3)
    d.line([(x0, y), (x0 + step * (idx - 1), y)], fill=DD["blue"], width=3)
    for i in range(total):
        cx = x0 + step * i
        d.ellipse([cx - 7, y - 7, cx + 7, y + 7], fill=DD["blue"] if i < idx else (214, 214, 222))
    ff = font("uib", 20)
    if idx < total:
        d.text((W - M - 52, y), "SWIPE", font=ff, fill=DD["muted"], anchor="rm")
        draw_arrow(d, W - M, y, DD["muted"])
    else:
        d.text((W - M, y), "SAVE  |  SHARE", font=ff, fill=DD["muted"], anchor="rm")


def _dd_banner(d, tag, text, sub, x, y, w, s, draw=True):
    pad = int(22 * s)
    cwid, chh = _dd_chip(d, tag, x + pad, y + pad, 16 * s, "solid", False)
    tw = w - 2 * pad - cwid - 24
    h1 = _dd_text(d, text, "uib", 29 * s, 0, 0, tw, (255, 255, 255), 1.25, False)
    h2 = _dd_text(d, sub, "ui", 20 * s, 0, 0, tw, (176, 181, 205), 1.3, False) if sub else 0
    hh = 2 * pad + max(chh, h1 + (6 * s + h2 if sub else 0))
    if draw:
        d.rounded_rectangle([x, y, x + w, y + hh], radius=22, fill=DD["dark"])
        _dd_chip(d, tag, x + pad, y + hh / 2 - chh / 2, 16 * s, "solid", True)
        ty = y + (hh - (h1 + (6 * s + h2 if sub else 0))) / 2
        _dd_text(d, text, "uib", 29 * s, x + pad + cwid + 24, ty, tw, (255, 255, 255), 1.25, True)
        if sub:
            _dd_text(d, sub, "ui", 20 * s, x + pad + cwid + 24, ty + h1 + 6 * s, tw, (176, 181, 205), 1.3, True)
    return hh


def _dd_side(d, label, pts, tone, x, y, w, s, draw):
    pad = int(20 * s)
    _, chh = _dd_chip(d, label, x + pad, y + pad, 15 * s, tone, draw)
    cy = y + pad + chh + 12 * s
    for p_ in pts:
        cy += _dd_text(d, p_, "ui", 25 * s, x + pad, cy, w - 2 * pad, DD["ink"], 1.25, draw) + 7 * s
    return cy - y + pad * 0.5


def _dd_cards_pass(d, dd, x, y, w, s, draw):
    y0, gap = y, 16 * s
    if dd.get("kicker"):
        _dd_label(d, dd["kicker"], x, y, 22 * s, DD["blue"], draw)
        y += 36 * s
    th_, _ = _dd_title(d, dd.get("title", ""), x, y, w, 250 * s, int(86 * s), 40, draw)
    y += th_ + 20 * s
    for k, c_ in enumerate([c_ for c_ in (dd.get("cards") or []) if isinstance(c_, dict)][:3]):
        pad = int(22 * s)
        tw = w - 2 * pad - 26
        h1 = _dd_text(d, c_.get("title", ""), "uib", 34 * s, 0, 0, tw, DD["ink"], 1.2, False)
        h2 = _dd_text(d, c_.get("text", ""), "ui", 26 * s, 0, 0, tw, DD["muted"], 1.3, False)
        hh = 2 * pad + h1 + 6 * s + h2
        if draw:
            _dd_card(d, x, y, w, hh)
            d.rounded_rectangle([x + 22, y + pad * 0.8, x + 32, y + hh - pad * 0.8], radius=5, fill=DD_ACCENTS[k % 3])
            _dd_text(d, c_.get("title", ""), "uib", 34 * s, x + pad + 26, y + pad, tw, DD["ink"], 1.2, True)
            _dd_text(d, c_.get("text", ""), "ui", 26 * s, x + pad + 26, y + pad + h1 + 6 * s, tw, DD["muted"], 1.3, True)
        y += hh + gap
    lp = [str(t) for t in (dd.get("left_points") or [])][:4]
    rp = [str(t) for t in (dd.get("right_points") or [])][:4]
    if lp or rp:
        cw2 = (w - 16) / 2
        hl_ = _dd_side(d, dd.get("left_label") or "Before", lp, "red", 0, 0, cw2, s, False)
        hr_ = _dd_side(d, dd.get("right_label") or "After", rp, "green", 0, 0, cw2, s, False)
        hh = max(hl_, hr_)
        if draw:
            _dd_card(d, x, y, cw2, hh)
            _dd_side(d, dd.get("left_label") or "Before", lp, "red", x, y, cw2, s, True)
            _dd_card(d, x + cw2 + 16, y, cw2, hh)
            _dd_side(d, dd.get("right_label") or "After", rp, "green", x + cw2 + 16, y, cw2, s, True)
        y += hh + gap
    if dd.get("shift"):
        y += _dd_banner(d, dd.get("shift_tag") or "The shift", dd["shift"], "", x, y, w, s, draw) + gap
    return y - y0


def _dd_fit(fn, avail):
    for s in (1.3, 1.25, 1.2, 1.15, 1.1, 1.05, 1.0, .95, .9, .85, .8, .75, .7, .65, .6):
        if fn(s, False) <= avail:
            return s
    return .6


def dd_cards(d, dd):
    x, w, y = M, W - 2 * M, 124
    s = _dd_fit(lambda sc, dr: _dd_cards_pass(d, dd, x, y, w, sc, dr), H - 110 - y)
    _dd_cards_pass(d, dd, x, y, w, s, True)


def _dd_panel(d, p, x, y, w, s, draw):
    pad = int(20 * s)
    iw = w - 2 * pad
    tk = DD_TONE.get(str(p.get("tone", "neutral")).lower(), "neutral")
    _, chh = _dd_chip(d, p.get("label", ""), x + pad, y + pad, 15 * s, tk, draw)
    cy = y + pad + chh + 12 * s
    csz = max(14, int(21 * s))
    mono = font("mono", csz)
    maxch = max(8, int((iw - 28 * s) / d.textlength("M", font=mono)))

    def box(code, bg, cy):
        lines = _wrap_code(str(code), maxch)
        bh = len(lines) * csz * 1.32 + 24 * s
        if draw:
            d.rounded_rectangle([x + pad, cy, x + pad + iw, cy + bh], radius=10, fill=bg)
            ly = cy + 12 * s
            for l in lines:
                d.text((x + pad + 14 * s, ly), l, font=mono, fill=(40, 44, 60))
                ly += csz * 1.32
        return bh
    code = str(p.get("code") or "").strip("\n")
    if code:
        cy += box(code, DD["code"], cy) + 10 * s
    res = str(p.get("result") or "").strip("\n")
    if res:
        cy += box(res, DD_RESULT_BG.get(tk, DD["code"]), cy) + 10 * s
    if p.get("note"):
        cy += _dd_text(d, p["note"], "ui", 21 * s, x + pad, cy, iw, DD["muted"], 1.3, draw)
    return cy - y + pad * 0.5


def _dd_table(d, t, x, y, w, s, draw, with_title=True):
    """Compact sample-data table: header row, up to 5 rows, highlighted rows in green, NULL in grey."""
    cols = [clean(plain(c_)) for c_ in (t.get("columns") or [])][:4]
    if not cols:
        return 0
    rows = [[("NULL" if v is None else clean(plain(v))) for v in r][:len(cols)]
            for r in (t.get("rows") or []) if isinstance(r, (list, tuple))][:5]
    hl = {int(i) for i in (t.get("highlight") or []) if str(i).lstrip("-").isdigit()}
    title = clean(plain(t.get("title", ""))) if with_title else ""
    fs, rh = max(11, int(19 * s)), int(34 * s)
    f, fb = font("ui", fs), font("uib", fs)
    ty = y
    if title:
        if draw:
            d.text((x, ty), title, font=font("monob", max(11, int(18 * s))), fill=DD["ink"])
        ty += int(28 * s)
    cw_ = w / len(cols)
    if draw:
        d.rounded_rectangle([x, ty, x + w, ty + rh * (len(rows) + 1)], radius=8, fill=(255, 255, 255),
                            outline=(214, 216, 228), width=2)
        d.rounded_rectangle([x, ty, x + w, ty + rh], radius=8, fill=(224, 230, 255))
        for ri, r in enumerate(rows):
            ry = ty + rh * (ri + 1)
            if ri in hl:
                d.rectangle([x + 2, ry, x + w - 2, ry + rh], fill=(222, 244, 232))
            elif ri % 2 == 1:
                d.rectangle([x + 2, ry, x + w - 2, ry + rh], fill=(248, 248, 251))
        for ci in range(len(cols)):
            for ri in range(len(rows) + 1):
                v = cols[ci] if ri == 0 else (rows[ri - 1][ci] if ci < len(rows[ri - 1]) else "")
                fnt = fb if ri == 0 else f
                while d.textlength(v, font=fnt) > cw_ - 14 and len(v) > 2:
                    v = v[:-2].rstrip() + "\u2026"
                col = DD["ink"] if ri == 0 else (DD["muted"] if v == "NULL" else DD["ink"])
                d.text((x + ci * cw_ + 9, ty + ri * rh + (rh - fs) / 2 - 2), v, font=fnt, fill=col)
    return (ty - y) + rh * (len(rows) + 1)


def _dd_venn(img, d, spec, x, y, w, h):
    join = str(spec.get("join", "inner")).lower()
    left = clean(plain(spec.get("left") or "A"))[:14]
    right = clean(plain(spec.get("right") or "B"))[:14]
    r = max(40, int(min(w * 0.27, (h - 112) / 2)))
    off = int(r * 0.62)
    cx, cy = int(x + w // 2), int(y + 12 + 30 + r)
    ca, cb = (cx - off, cy), (cx + off, cy)

    def circ(c):
        m = Image.new("L", (W, H), 0)
        ImageDraw.Draw(m).ellipse([c[0] - r, c[1] - r, c[0] + r, c[1] + r], fill=255)
        return m
    A, B = circ(ca), circ(cb)
    regions = {"inner": ImageChops.multiply(A, B), "left": A, "right": B, "full": ImageChops.lighter(A, B),
               "left_anti": ImageChops.subtract(A, B), "right_anti": ImageChops.subtract(B, A)}
    regions.update({"intersect": regions["inner"], "union": regions["full"], "except": regions["left_anti"]})
    img.paste(Image.new("RGB", (W, H), (226, 229, 242)), (0, 0), ImageChops.lighter(A, B))
    img.paste(Image.new("RGB", (W, H), DD["blue"]), (0, 0), regions.get(join, regions["inner"]))
    for c_ in (ca, cb):
        d.ellipse([c_[0] - r, c_[1] - r, c_[0] + r, c_[1] + r], outline=DD["ink"], width=4)
    fn = font("uib", 21)
    d.text((ca[0] - r * 0.5, y + 12), left, font=fn, fill=DD["ink"], anchor="ma")
    d.text((cb[0] + r * 0.5, y + 12), right, font=fn, fill=DD["ink"], anchor="ma")
    label = JOIN_SQL.get(join, "INNER JOIN")
    fm = font("monob", 22)
    while d.textlength(label, font=fm) > w - 44 and fm.size > 12:
        fm = font("monob", fm.size - 1)
    tw = d.textlength(label, font=fm)
    ty = cy + r + 14
    d.rounded_rectangle([cx - tw / 2 - 14, ty, cx + tw / 2 + 14, ty + fm.size + 18], radius=10, fill=DD["dark"])
    d.text((cx, ty + 9), label, font=fm, fill=(240, 240, 245), anchor="ma")


def _dd_flow(d, spec, x, y, w, h):
    steps = [s_ for s_ in (spec.get("steps") or []) if isinstance(s_, dict) and s_.get("label")][:5]
    n = len(steps)
    if n < 1:
        return
    gap = 10
    bh = min(56, (h - 24 - gap * (n - 1)) / n)
    y0 = y + 12 + max(0, (h - 24 - (bh * n + gap * (n - 1))) / 2)
    for i, st_ in enumerate(steps):
        by = y0 + i * (bh + gap)
        d.rounded_rectangle([x + 12, by, x + w - 12, by + bh], radius=12, fill=(244, 245, 251))
        bd = int(bh * 0.66)
        d.ellipse([x + 20, by + (bh - bd) / 2, x + 20 + bd, by + (bh + bd) / 2], fill=DD_ACCENTS[i % 3])
        d.text((x + 20 + bd / 2, by + bh / 2), str(i + 1), font=font("heavy", int(bd * 0.55)), fill=(255, 255, 255), anchor="mm")
        sub_ = clean(plain(st_.get("sub", "")))
        tx, tw = x + 20 + bd + 12, w - 24 - bd - 32
        fl, ll, ls = fit_text(d, clean(plain(st_["label"])), "uib", tw, bh * (0.5 if (sub_ and bh >= 50) else 0.8), 24, 14, 1.05)
        show_sub = bool(sub_) and bh >= 50
        blk = ls * 1.05 + (16 * 1.2 if show_sub else 0)
        ty = by + (bh - blk) / 2
        d.text((tx, ty), ll[0], font=fl, fill=DD["ink"])
        if show_sub:
            fs_, sl_, ss = fit_text(d, sub_, "ui", tw, 20, 16, 12, 1.1)
            d.text((tx, ty + ls * 1.05), sl_[0], font=fs_, fill=DD["muted"])


def _dd_visual(img, d, spec, x, y, w, h):
    t = str(spec.get("type", "")).lower()
    if t == "venn":
        _dd_venn(img, d, spec, x, y, w, h)
    elif t == "flow":
        _dd_flow(d, spec, x, y, w, h)
    else:
        render_diagram(img, d, dict(spec, caption=""), TEMPLATES["Deep Dive"], x + 14, y + 14, w - 28, h - 28)


def _dd_output(d, out, x, y, w, s, draw):
    pad = int(20 * s)
    _, chh = _dd_chip(d, "Output", x + pad, y + pad, 15 * s, "green", draw)
    cy = y + pad + chh + 12 * s
    if isinstance(out, dict):
        cy += _dd_table(d, out, x + pad, cy, w - 2 * pad, s, draw, with_title=False)
    else:
        return _dd_panel(d, {"label": "Output", "tone": "green", "code": str(out)}, x, y, w, s, draw)
    return cy - y + pad * 0.7


def _dd_data_rows(img, d, dd, x, y, w, s, draw, gap):
    """Visual + sample tables, then the query next to its real output table."""
    y0 = y
    vis = dd.get("visual") if diagram_ok(dd.get("visual")) else None
    tabs = [t for t in (dd.get("tables") or []) if isinstance(t, dict) and t.get("columns")][:2]
    if vis or tabs:
        rowh, gx = int(272 * s), 14
        vw = int(w * 0.40) if (vis and tabs) else (w if vis else 0)
        tw = (w - vw - gx) if (vis and tabs) else (w if tabs else 0)
        if draw:
            if vis:
                _dd_card(d, x, y, vw, rowh)
                _dd_visual(img, d, vis, x, y, vw, rowh)
            if tabs:
                tx0 = x + vw + (gx if vis else 0)
                _dd_card(d, tx0, y, tw, rowh)
                pad, k = int(16 * s), len(tabs)
                each = (tw - 2 * pad - (k - 1) * 14) / k
                for j, t in enumerate(tabs):
                    _dd_table(d, t, tx0 + pad + j * (each + 14), y + pad, each, s, True)
        y += rowh + gap
    q = dd.get("query") if isinstance(dd.get("query"), dict) else None
    out = dd.get("output")
    if q or out:
        qw = int(w * 0.52) if (q and out) else w
        ow = (w - qw - 14) if (q and out) else w
        qp = dict(label=(q or {}).get("label") or "Query", tone="info", code=(q or {}).get("code", ""),
                  note=(q or {}).get("note", "")) if q else None
        hs = []
        if qp:
            hs.append(_dd_panel(d, qp, 0, 0, qw, s, False))
        if out:
            hs.append(_dd_output(d, out, 0, 0, ow, s, False))
        hr = max(hs)
        if draw:
            ox = x
            if qp:
                _dd_card(d, x, y, qw, hr)
                _dd_panel(d, qp, x, y, qw, s, True)
                ox = x + qw + 14
            if out:
                _dd_card(d, ox, y, ow, hr)
                _dd_output(d, out, ox, y, ow, s, True)
        y += hr + gap
    return y - y0


def _dd_skill_pass(img, d, dd, x, y, w, s, draw):
    data_mode = bool(dd.get("visual") or dd.get("tables") or dd.get("query"))
    if data_mode:
        s = s * 0.9  # denser layout: visual + tables + query + output
    y0, gap = y, 16 * s
    i, n = int(dd.get("i", 1)), int(dd.get("n", 1))
    acc = DD_ACCENTS[(i - 1) % 3]
    cd = int(112 * s)
    if draw:
        d.ellipse([x - 8, y - 2, x + cd + 8, y + cd + 14], fill=blend((250, 249, 246), acc, 0.18))
        d.ellipse([x, y, x + cd, y + cd], fill=acc)
        d.text((x + cd / 2, y + cd / 2), str(i), font=font("heavy", int(cd * 0.5)), fill=(255, 255, 255), anchor="mm")
    tx = x + cd + 26
    tag = f"{dd.get('unit') or 'SKILL'} {i} OF {n}" + (f" \u00b7 {dd['tag']}" if dd.get("tag") else "")
    _dd_label(d, tag, tx, y + 2, 20 * s, DD["blue"], draw)
    _dd_title(d, dd.get("name", ""), tx, y + 30 * s, w - cd - 26, cd - 24 * s, int(84 * s), 40, draw)
    y += cd + 14 + gap
    # what / why
    pad = int(24 * s)
    iw = w - 2 * pad
    lab = 17 * s
    t1 = _dd_text(d, dd.get("what", ""), "ui", 28 * s, 0, 0, iw, DD["ink"], 1.28, False)
    t2 = _dd_text(d, dd.get("why", ""), "ui", 28 * s, 0, 0, iw, DD["ink"], 1.28, False)
    hh = 2 * pad + (lab * 1.4 + 6 + t1) + (14 + lab * 1.4 + 6 + t2 if t2 else 0)
    if draw:
        _dd_card(d, x, y, w, hh)
        cy = y + pad
        _dd_label(d, "What it is", x + pad, cy, lab, DD["muted"])
        cy += lab * 1.4 + 6
        _dd_text(d, dd.get("what", ""), "ui", 28 * s, x + pad, cy, iw, DD["ink"], 1.28, True)
        cy += t1 + 14
        if t2:
            _dd_label(d, dd.get("why_label") or "Why it matters", x + pad, cy, lab, DD["muted"])
            _dd_text(d, dd.get("why", ""), "ui", 28 * s, x + pad, cy + lab * 1.4 + 6, iw, DD["ink"], 1.28, True)
    y += hh + gap
    # tested example: visual + sample tables + query + output table (data mode), or text panels
    if data_mode:
        y += _dd_data_rows(img, d, dd, x, y, w, s, draw, gap)
    panels = [p for p in (dd.get("panels") or []) if isinstance(p, dict)][:3]
    panels = [] if data_mode else panels
    rows = [panels[:2]] + [[p] for p in panels[2:]] if len(panels) >= 2 else ([panels] if panels else [])
    for row in rows:
        k = len(row)
        pw = (w - 16 * (k - 1)) / k
        hr = max(_dd_panel(d, p, 0, 0, pw, s, False) for p in row)
        if draw:
            for j, p in enumerate(row):
                px = x + j * (pw + 16)
                _dd_card(d, px, y, pw, hr)
                _dd_panel(d, p, px, y, pw, s, True)
        y += hr + gap
    # learn 3 things + common mistake
    learn = [str(t) for t in (dd.get("learn") or [])][:3]
    lw = int(w * 0.58)
    mw = w - lw - 16
    pad = int(22 * s)

    def learn_h(dr, px, py):
        cy = py + pad
        _dd_label(d, "Learn these 3 things", px + pad, cy, 16 * s, DD["muted"], dr)
        cy += 16 * s * 1.4 + 8
        for k, t in enumerate(learn):
            if dr:
                d.text((px + pad, cy), f"{k + 1}.", font=font("uib", int(24 * s)), fill=acc)
            cy += _dd_text(d, t, "ui", 24 * s, px + pad + 30 * s, cy, lw - 2 * pad - 30 * s, DD["ink"], 1.25, dr) + 6 * s
        return cy - py + pad * 0.6

    def mistake_h(dr, px, py):
        cy = py + pad
        _dd_label(d, "Common mistake", px + pad, cy, 16 * s, DD["red"][1], dr)
        cy += 16 * s * 1.4 + 8
        cy += _dd_text(d, dd.get("mistake", ""), "ui", 24 * s, px + pad, cy, mw - 2 * pad, DD["ink"], 1.25, dr)
        return cy - py + pad * 0.6
    if learn or dd.get("mistake"):
        hr = max(learn_h(False, 0, 0), mistake_h(False, 0, 0))
        if draw:
            _dd_card(d, x, y, lw, hr)
            learn_h(True, x, y)
            _dd_card(d, x + lw + 16, y, mw, hr, fill=(253, 240, 240), outline=(244, 222, 222))
            mistake_h(True, x + lw + 16, y)
        y += hr + gap
    # interview line
    if dd.get("interview"):
        q = "\u201c" + clean(plain(dd["interview"])).strip("\"\u201c\u201d") + "\u201d"
        pad = int(22 * s)
        qh = _dd_text(d, q, "serif2i", 30 * s, 0, 0, w - 2 * pad - 14, DD["ink"], 1.15, False)
        hh = 2 * pad + 16 * s * 1.4 + 6 + qh
        if draw:
            _dd_card(d, x, y, w, hh)
            d.rounded_rectangle([x, y + 6, x + 9, y + hh - 6], radius=4, fill=acc)
            _dd_label(d, "In your interview, say", x + pad + 10, y + pad, 16 * s, DD["muted"])
            _dd_text(d, q, "serif2i", 30 * s, x + pad + 10, y + pad + 16 * s * 1.4 + 6, w - 2 * pad - 14, DD["ink"], 1.15, True)
        y += hh + gap
    # start today
    if dd.get("today"):
        y += _dd_banner(d, "Start today", dd["today"], (("Tool: " + str(dd["tool"])) if dd.get("tool") else ""),
                        x, y, w, s, draw) + gap
    return y - y0


def dd_skill(img, d, dd):
    x, w, y = M, W - 2 * M, 118
    s = _dd_fit(lambda sc, dr: _dd_skill_pass(img, d, dd, x, y, w, sc, dr), H - 100 - y)
    _dd_skill_pass(img, d, dd, x, y, w, s, True)


def dd_hub(d, dd):
    x, w, y = M, W - 2 * M, 124
    if dd.get("kicker"):
        _dd_label(d, dd["kicker"], x, y, 22, DD["blue"])
        y += 36
    th_, _ = _dd_title(d, dd.get("title", ""), x, y, w, 250, 86, 40)
    y += th_ + 20
    cap = dd.get("caption", "")
    caph = _dd_text(d, cap, "ui", 30, 0, 0, w, DD["muted"], 1.35, False) if cap else 0
    card_h = max(420, min((H - 110) - y - (caph + 26 if cap else 0), 800))
    _dd_card(d, x, y, w, card_h, radius=24)
    cx, cy = x + w / 2, y + card_h / 2
    spokes = [clean(plain(t)) for t in (dd.get("spokes") or [])][:9]
    n = len(spokes)
    Rx, Ry, nr, cr = w * 0.25, card_h * 0.31, 44, 82
    pts = []
    for i in range(n):
        a = math.radians(-90 + 360 * i / max(1, n))
        pts.append((cx + Rx * math.cos(a), cy + Ry * math.sin(a), math.cos(a), math.sin(a)))
    for px, py, _, _ in pts:
        d.line([(cx, cy), (px, py)], fill=(212, 212, 206), width=3)
    d.ellipse([cx - cr, cy - cr, cx + cr, cy + cr], fill=(255, 255, 255), outline=DD["ink"], width=4)
    fc, lc, sc = fit_text(d, clean(plain(dd.get("center", ""))), "heavy", 2 * cr - 26, 2 * cr - 34, 44, 22, 1.05)
    ty = cy - len(lc) * sc * 1.05 / 2
    for l in lc:
        d.text((cx, ty), l, font=fc, fill=DD["ink"], anchor="ma")
        ty += sc * 1.05
    fl = font("uib", 25)
    for i, (px, py, co, si) in enumerate(pts):
        col = DD_ACCENTS[i % 3]
        d.ellipse([px - nr - 3, py - nr + 4, px + nr + 3, py + nr + 10], fill=blend((255, 255, 255), col, 0.18))
        d.ellipse([px - nr, py - nr, px + nr, py + nr], fill=col)
        d.text((px, py), str(i + 1), font=font("heavy", 36), fill=(255, 255, 255), anchor="mm")
        if co > 0.3:
            side, lx, avail = "r", px + nr + 14, (x + w - 22) - (px + nr + 14)
        elif co < -0.3:
            side, lx, avail = "l", px - nr - 14, (px - nr - 14) - (x + 22)
        else:
            side, lx, avail = "c", px, 300
        lines = wrap(d, spokes[i], fl, max(80, avail))
        bh = len(lines) * 25 * 1.2
        if side == "c":
            ly = py - nr - 10 - bh if si < 0 else py + nr + 10
        else:
            ly = py - bh / 2
        for l in lines:
            ax = {"r": "la", "l": "ra", "c": "ma"}[side]
            d.text((lx, ly), l, font=fl, fill=DD["ink"], anchor=ax)
            ly += 25 * 1.2
    if cap:
        _dd_text(d, cap, "ui", 30, x, y + card_h + 26, w, DD["muted"], 1.35, True)


def dd_cover(d, sl):
    cw = W - 2 * M
    rows = [(str(l["t"]).strip(), l.get("s", "big")) for l in sl["lines"] if str(l.get("t", "")).strip()][:6]
    if not rows:
        rows = [(clean(plain(sl.get("title", ""))), "big")]
    kind = "heavy"
    fb = _font_path(kind)[1]
    top, bottom, gap = 128, H - 250, 16
    gaps = gap * (len(rows) - 1)

    def layout(scale):
        items, total = [], gaps
        for text, st_ in rows:
            t = clean(plain(text))
            t = t.upper() if st_ in ("big", "hero") else t
            if st_ == "hero":
                size = _fit_size(d, t, kind, cw * 0.88, 330, fb)
            elif st_ == "big":
                size = min(210, _fit_size(d, t, kind, cw * 0.92, 210, fb))
            elif st_ == "pill":
                size = min(104, _fit_size(d, t, kind, cw * 0.78, 120, fb))
            else:
                size = min(104, _fit_size(d, t, kind, cw, 120, fb))
            size = max(28, int(size * scale))
            sw = max(1, size // 45) if fb else 0
            f = font(kind, size)
            l, tt, ww, hh = _ink(d, t, f, sw)
            bh = hh + int(size * 0.42) if st_ == "pill" else hh
            items.append((t, st_, f, sw, l, tt, ww, hh, bh))
            total += bh
        return items, total
    items, total = layout(1.0)
    if total > bottom - top:
        items, total = layout((bottom - top - gaps) / max(1, total - gaps))
    y = top
    for t, st_, f, sw, l, tt, ww, hh, bh in items:
        if st_ == "pill":
            pw = ww + int(f.size * 0.7)
            d.rounded_rectangle([M, y, M + pw, y + bh], radius=int(bh * 0.24), fill=DD["dark"])
            d.text((M + (pw - ww) / 2 - l, y + (bh - hh) / 2 - tt), t, font=f, fill=(255, 255, 255),
                   stroke_width=sw, stroke_fill=(255, 255, 255))
        else:
            col = DD["blue"] if st_ == "hero" else DD["ink"]
            d.text((M - l, y - tt), t, font=f, fill=col, stroke_width=sw, stroke_fill=col)
        y += bh + gap
    d.line([(M, H - 200), (W - M, H - 200)], fill=DD["ink"], width=3)
    sub = clean(plain(sl.get("subtitle") or ""))
    if sub:
        fs = font("uib", 38)
        while d.textlength(sub, font=fs) > cw - 180 and fs.size > 24:
            fs = font("uib", fs.size - 2)
        d.text((M, H - 172), sub, font=fs, fill=DD["ink"])
    d.text((W - M - 52, H - 150), "swipe", font=font("uib", 34), fill=DD["blue"], anchor="rm")
    draw_arrow(d, W - M, H - 150, DD["blue"])


def render_dd(sl, idx, total):
    img = _dd_bg()
    d = ImageDraw.Draw(img)
    dd = sl.get("dd") or {}
    lay = sl["layout"]
    label = f"Save this \u00b7 {total} pages" if lay == "dd_cover" else dd.get("label", "")
    _dd_frame(d, idx, total, label)
    if lay == "dd_cover":
        dd_cover(d, sl)
    elif lay == "dd_cards":
        dd_cards(d, dd)
    elif lay == "dd_hub":
        dd_hub(d, dd)
    else:
        dd_skill(img, d, dd)
    return img


def build_deck_slides(c):
    """Turn the model's "deck" object into Deep Dive slides (everything after the cover)."""
    dk = c.get("deck") if isinstance(c.get("deck"), dict) else {}
    skills = [s_ for s_ in (dk.get("skills") or []) if isinstance(s_, dict) and s_.get("name")]
    if not skills:
        raise ValueError("Gemini returned no skills for the deck. Click Try again.")
    n, label = len(skills), str(dk.get("label") or "")
    unit = str(dk.get("unit") or "SKILL")

    def mk(layout, dd, title="", kicker=""):
        dd = dict(dd)
        dd["label"] = label
        return normalize_slide(dict(layout=layout, title=title, kicker=kicker, dd=dd), 2)
    out = []
    intro = dk.get("intro")
    if isinstance(intro, dict) and (intro.get("cards") or intro.get("title")):
        out.append(mk("dd_cards", intro, plain(intro.get("title", "")), str(intro.get("kicker", ""))))
    hub = dk.get("hub") if isinstance(dk.get("hub"), dict) else {}
    spokes = [str(x) for x in (hub.get("spokes") or [])]
    if len(spokes) != n:
        spokes = [" ".join(str(s_["name"]).split()[:2]) for s_ in skills]
    hub = dict(hub, spokes=spokes, center=hub.get("center") or "Core")
    out.append(mk("dd_hub", hub, plain(hub.get("title", "")), str(hub.get("kicker", ""))))
    for i, s_ in enumerate(skills, 1):
        dd = dict(s_, i=i, n=n, unit=unit)
        out.append(mk("dd_skill", dd, plain(s_.get("name", "")), f"{unit} {i} OF {n}"))
    closing = dk.get("closing")
    if isinstance(closing, dict) and (closing.get("cards") or closing.get("title")):
        out.append(mk("dd_cards", closing, plain(closing.get("title", "")), str(closing.get("kicker", ""))))
    return out
# ===== SLIDE LOGIC END =====


# ---------------------------- Word docs ----------------------------
def _mono(par):
    for r in par.runs:
        r.font.name = "Consolas"


def build_docx(topic, c) -> bytes:
    """Full content plan for the creator (not for followers)."""
    d = Document()
    d.styles["Normal"].font.size = Pt(11)
    d.add_heading(f"Content Plan - {now_ist():%d %b %Y}", 0)

    d.add_heading("Post title", 1)
    d.add_paragraph(c.get("post_title") or topic.get("topic", "")).runs[0].bold = True
    d.add_heading("Cover (slide 1)", 1)
    cov = c.get("cover") or {}
    for l in cov.get("lines", []):
        p = d.add_paragraph(); p.add_run(l.get("s", "big").upper() + ": ").bold = True; p.add_run(plain(l.get("t", "")))
    if cov.get("subtitle"):
        p = d.add_paragraph(); p.add_run("Subtitle: ").bold = True; p.add_run(plain(cov["subtitle"]))
    d.add_heading("Topic", 1)
    d.add_paragraph(topic.get("topic", "")).runs[0].bold = True
    for k in ("pillar", "format", "angle", "why_today", "target_pain_point"):
        p = d.add_paragraph(); p.add_run(k.replace("_", " ").title() + ": ").bold = True; p.add_run(str(topic.get(k, "")))
    d.add_heading("Work scenario", 1)
    d.add_paragraph(c.get("work_scenario", ""))
    d.add_heading("Hook options", 1)
    for h in c.get("hooks", []):
        d.add_paragraph(str(h), style="List Number")

    if c.get("reel_script"):
        d.add_heading("Reel script", 1)
        t = d.add_table(rows=1, cols=5)
        t.style = "Light Grid Accent 1"
        for i, h in enumerate(("Time", "Visual", "Voiceover", "Overlay top", "Overlay bottom")):
            t.rows[0].cells[i].text = h
        for r in c["reel_script"]:
            cells = t.add_row().cells
            for i, k in enumerate(("time", "visual", "voiceover", "overlay_top", "overlay_bottom")):
                cells[i].text = str(r.get(k, ""))

    if c.get("carousel_slides"):
        d.add_heading("Carousel slides", 1)
        for i, sl in enumerate(c["carousel_slides"], 1):
            head = f"Slide {i}: {plain(sl['title'])}" + (f"  [{sl['kicker']}]" if sl["kicker"] else "")
            d.add_paragraph().add_run(head).bold = True
            if sl["subtitle"]:
                d.add_paragraph(sl["subtitle"])
            for p_ in sl["points"]:
                d.add_paragraph(plain(p_), style="List Bullet")
            if sl["code"]:
                _mono(d.add_paragraph(sl["code"]))
            if sl.get("diagram"):
                dg = sl["diagram"]
                d.add_paragraph(f"Diagram ({dg.get('type', '')}): " + json.dumps(dg, ensure_ascii=False)[:600])
            for cd in sl.get("cards", []):
                d.add_paragraph(f"{cd['name']}: {cd['analogy']}" + (f"   [{cd['code']}]" if cd["code"] else ""),
                                style="List Bullet")
            for n_ in sl["notes"]:
                d.add_paragraph(n_, style="List Bullet")
            if sl["before"] or sl["after"]:
                d.add_paragraph(f"{sl['left_label']}: {sl['before']}")
                d.add_paragraph(f"{sl['right_label']}: {sl['after']}")
            if sl["callout"]:
                p_ = d.add_paragraph(); p_.add_run("Takeaway: ").bold = True; p_.add_run(plain(sl["callout"]))

    d.add_heading("Caption", 1)
    d.add_paragraph(c.get("caption", ""))
    p = d.add_paragraph(); p.add_run("CTA: ").bold = True; p.add_run(str(c.get("cta", "")))
    d.add_paragraph(" ".join(c.get("hashtags", [])))
    if c.get("lead_magnet_keyword"):
        p = d.add_paragraph(); p.add_run("Lead magnet keyword: ").bold = True; p.add_run(c["lead_magnet_keyword"])
    if c.get("gotchas"):
        d.add_heading("Gotchas", 1)
        for g in c["gotchas"]:
            d.add_paragraph(str(g), style="List Bullet")
    if c.get("interview_angle"):
        d.add_heading("Interview angle", 1)
        d.add_paragraph(c["interview_angle"])
    d.add_heading("Verify before posting", 1)
    for chk in ("Run every query / formula / program on the sample data and confirm the output matches.",
                "The number on the cover equals what the post actually contains.",
                "Remove any number you cannot source.",
                "Check the SQL dialect (PostgreSQL / MySQL / SQL Server) matches what you say."):
        d.add_paragraph(chk, style="List Bullet")
    d.add_heading("Story ideas", 1)
    for s in c.get("story_ideas", []):
        d.add_paragraph(str(s), style="List Bullet")
    p = d.add_paragraph(); p.add_run("Best time to post: ").bold = True; p.add_run(str(c.get("best_time_to_post", "")))

    buf = io.BytesIO(); d.save(buf)
    return buf.getvalue()


def build_resource_docx(topic, c) -> bytes:
    """Follower-facing lead magnet built from the pack items ("Comment PDF to get it")."""
    d = Document()
    d.styles["Normal"].font.size = Pt(11)
    d.add_heading(plain((c.get("cover") or {}).get("title")) or topic.get("topic", ""), 0)
    d.add_paragraph(f"By {HANDLE} - save it, practise it, share it with a friend who is learning data.")
    label = str(c.get("item_label") or "Concept").title()
    for i, it in enumerate(c.get("items") or [], 1):
        d.add_heading(f"{label} {i}: {it.get('name') or it.get('q', '')}", 2)
        if it.get("analogy"):
            d.add_paragraph(str(it["analogy"]))
        if it.get("code"):
            _mono(d.add_paragraph(str(it["code"])))
        ans = it.get("answer") or []
        for a_ in ([ans] if isinstance(ans, str) else ans):
            d.add_paragraph(plain(a_), style="List Bullet")
        if it.get("tip"):
            p = d.add_paragraph(); p.add_run("Remember: ").bold = True; p.add_run(plain(it["tip"]))
    d.add_paragraph()
    d.add_paragraph(f"Follow {HANDLE} for daily data content.")
    buf = io.BytesIO(); d.save(buf)
    return buf.getvalue()


# ---------------------------- State & caching ----------------------------
HIST_FILE = None
try:
    HIST_FILE = Path(__file__).resolve().with_name("topic_history.json")
except NameError:
    pass


def _load_history() -> list:
    for p in (HIST_FILE, Path("/tmp/topic_history.json")):
        try:
            if p and p.exists():
                return [str(x) for x in json.loads(p.read_text(encoding="utf-8"))][-200:]
        except Exception:
            continue
    return []


def _save_history(hist: list):
    for p in (HIST_FILE, Path("/tmp/topic_history.json")):
        try:
            if p:
                p.write_text(json.dumps(hist[-200:], ensure_ascii=False), encoding="utf-8")
                return
        except Exception:
            continue


@st.cache_resource
def topic_history() -> list:
    """Shared topic list, persisted to topic_history.json so restarts do not repeat topics."""
    return _load_history()


_STOP = {"the", "a", "an", "for", "to", "of", "in", "and", "you", "your", "with", "vs", "how", "why", "what"}


def _words(t):
    return set(re.findall(r"[a-z0-9]+", str(t).lower())) - _STOP


def too_similar(text, hist):
    a = _words(text)
    for h in hist[-40:]:
        b = _words(h)
        if a and b and len(a & b) / len(a | b) >= 0.5:
            return True
    return False


@st.cache_data(show_spinner=False, max_entries=20)
def plan_for(day: str, nonce: str, profile: str, theme_name: str, level: str, fmt_pick: str, custom: str = ""):
    """Cached per click: 'nonce' is unique for every Generate / Different topic click, so a new click always calls
    Gemini, while reruns caused by download buttons reuse the same result."""
    theme = dict(WEEKDAY_THEMES[theme_name])
    if fmt_pick != "Auto":
        theme["fmt"] = fmt_pick
    hist = topic_history()
    topic, content = generate_pack(profile, hist, theme_name, theme, level, custom)
    if not custom.strip() and too_similar(topic.get("topic", ""), hist):  # same idea again: ask once more, new focus
        topic, content = generate_pack(profile, hist + [topic.get("topic", "")], theme_name, theme, level, custom)
    content = finalize_content(topic, content, theme, theme["fmt"])
    hist.append(topic.get("topic", ""))
    _save_history(hist)
    resource = build_resource_docx(topic, content) if content.get("items") else b""
    return topic, content, build_docx(topic, content), resource


@st.cache_data(show_spinner=False)
def render_exports(topic: dict, c: dict, template_name: str, title: str):
    """Cached so PNGs / ZIP / PDF are not rebuilt on every rerun (e.g. after a download click)."""
    files = make_images(topic, c, template_name)
    return files, zip_files(files), pdf_from_pngs(files, title)


# ---------------------------- UI ----------------------------
greeting_banner()
st.title("📊 Daily Content Bot - @analyst_shubhi")

if "version" not in st.session_state:
    st.session_state.version = 0
if "nonce" not in st.session_state:
    st.session_state.nonce = ""
if "applied" not in st.session_state:
    st.session_state.applied = None


def friendly_error(e: Exception) -> str:
    t = str(e)
    if "RESOURCE_EXHAUSTED" in t or "429" in t:
        m = re.search(r"retry in ([0-9hms\.]+)", t)
        wait = f" Google says retry in about {m.group(1)}." if m else ""
        return ("**Gemini free-tier limit reached** (about 20 requests per day per model)." + wait +
                "\n\nOptions: wait and click **Try again**; add more models in Secrets, e.g. "
                '`GEMINI_MODELS = "gemini-2.5-flash,gemini-2.5-flash-lite"` (each has its own free quota); '
                "or enable billing in Google AI Studio (a post costs a fraction of a cent).")
    if "TIMEOUT" in t:
        return ("**Gemini took too long to answer** (over 100 seconds). This is usually temporary. "
                "Click **Try again**. If it keeps happening, switch to a faster model in Secrets, e.g. "
                '`GEMINI_MODELS = "gemini-2.5-flash,gemini-2.5-flash-lite"`.')
    return f"Generation failed: {t}"


with st.expander("Creator profile (applies to this session; edit DEFAULT_PROFILE in code to make permanent)"):
    profile = st.text_area("Profile", DEFAULT_PROFILE, height=350)

today_date = now_ist().date()
today = today_date.isoformat()
theme_names = list(WEEKDAY_THEMES)
theme_pick = st.selectbox("Content theme", theme_names, index=today_date.weekday(),
                          help="Defaults to today's weekday theme; change it to explore other content types.")
st.caption(WEEKDAY_THEMES[theme_pick]["desc"])
c1, c2 = st.columns(2)
with c1:
    level = st.radio("Difficulty", ["Beginner", "Beginner+", "Intermediate"], horizontal=True,
                     help="Keep it on Beginner for your audience.")
with c2:
    fmt_pick = st.radio("Format", ["Auto", "Carousel", "Reel"], horizontal=True,
                        help="Auto = the theme's default (Friday is a face reel, the rest are carousels).")

custom_topic = st.text_input("Your own topic (optional)", "", placeholder="Leave blank = a new topic is picked every time",
                             help="Type e.g. 'RANK vs DENSE_RANK' to force that topic.")
current = (profile, theme_pick, level, fmt_pick, custom_topic)
if st.session_state.applied is None:  # nothing generated yet: wait for the button (no auto-generation)
    st.info("Nothing is generated automatically. Click the button to create today's content (uses 1 Gemini request).")
    if st.button("✨ Generate", type="primary", width="stretch"):
        st.session_state.applied = current
        st.session_state.version += 1
        st.session_state.nonce = uuid.uuid4().hex
        st.rerun()
    st.stop()
if current != st.session_state.applied:
    st.warning("Settings changed. Click below to apply (uses 1 Gemini request).")
    if st.button("Generate with new settings", type="primary"):
        st.session_state.applied = current
        st.session_state.version += 1
        st.session_state.nonce = uuid.uuid4().hex
        st.rerun()

p_, t_, l_, f_, cu_ = st.session_state.applied
key = (today, st.session_state.nonce, p_, t_, l_, f_, cu_)

if st.session_state.get("err_key") == key:  # failed earlier: do NOT auto-retry (saves quota)
    st.error(st.session_state.get("err_msg", "Generation failed."))
    if st.button("Try again"):
        st.session_state.err_key = None
        st.session_state.nonce = uuid.uuid4().hex  # new nonce, otherwise the cache could replay the failure
        st.rerun()
    st.stop()

try:
    with st.spinner("Picking today's topic and writing your content (1 Gemini request, usually 30-90 seconds)..."):
        topic, c, docx_bytes, resource_bytes = plan_for(*key)
except Exception as e:
    st.session_state.err_key = key
    st.session_state.err_msg = friendly_error(e)
    st.error(st.session_state.err_msg)
    if st.button("Try again"):
        st.session_state.err_key = None
        st.session_state.nonce = uuid.uuid4().hex
        st.rerun()
    st.stop()


def copy_box(text):
    try:
        st.code(text, language=None, wrap_lines=True)  # has a copy button
    except TypeError:  # older Streamlit without wrap_lines
        st.code(text, language=None)


post_title = c.get("post_title") or topic.get("topic", "")
caption_full = (c.get("caption", "").strip() + "\n\n" + " ".join(c.get("hashtags", []))).strip()
applied_theme = WEEKDAY_THEMES[t_]

st.caption(f"{topic.get('format', '')} · {topic.get('pillar', '')} · best time: {c.get('best_time_to_post', '')}")
st.caption(f"🔎 Generated at {topic.get('_stamp', '?')} · model: {topic.get('_model', '?')} · forced focus: {topic.get('_focus', '?')}")
st.markdown("### 📝 Post title")
copy_box(post_title)
if c.get("alt_titles"):
    st.caption("Other options: " + "  |  ".join(str(a) for a in c["alt_titles"]))
st.markdown("### ✍️ Caption")
copy_box(caption_full)

b1, b2 = st.columns(2)
b1.download_button(
    "⬇️ Content plan (.docx)", docx_bytes, file_name=f"content_plan_{today}.docx",
    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    width="stretch")
if b2.button("🔄 Different topic", width="stretch"):
    st.session_state.applied = current
    st.session_state.version += 1
    st.session_state.nonce = uuid.uuid4().hex
    st.rerun()
if resource_bytes:
    kw = c.get("lead_magnet_keyword") or "PDF"
    st.download_button(f'⬇️ Lead-magnet resource (.docx) - for "Comment {kw}"', resource_bytes,
                       file_name=f"resource_{today}.docx",
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                       width="stretch")

# ---- Reel overlays
if c.get("reel_script"):
    st.markdown("### 🎬 Reel script + on-screen captions")
    st.table([{"Time": r.get("time", ""), "Say": r.get("voiceover", ""), "Top caption": r.get("overlay_top", ""),
               "Bottom caption": r.get("overlay_bottom", ""), "Show": r.get("visual", "")} for r in c["reel_script"]])

# ---- PNG export
st.markdown("### 🎨 Cover + visuals (PNG)" if c.get("reel_script") else "### 🎨 Slides (PNG)")
tpl_default = TEMPLATE_FOR_CTYPE[applied_theme["ctype"]]
tpl_pick = st.selectbox("Template", ["Auto"] + list(TEMPLATES), key="tpl",
                        help=f"Auto uses '{tpl_default}' for this content type. Keep templates consistent so followers "
                             "recognise your posts.")
template_name = tpl_default if tpl_pick == "Auto" else tpl_pick
missing_fonts = fonts_missing()
if missing_fonts:
    st.warning("Using the plain DejaVu fallback font. For the real look, add these free Google Fonts to a **fonts/** "
               "folder next to app.py: Anton-Regular.ttf, PlayfairDisplay-Bold.ttf, Poppins-Bold.ttf, "
               "Poppins-Regular.ttf, Kalam-Regular.ttf (handwriting), JetBrainsMono-Regular.ttf, JetBrainsMono-Bold.ttf.")
if template_name == "Deep Dive" and any(_font_path(k_)[1] for k_ in KIND_FALLBACK):
    st.info("For the exact reference look add Inter-Regular.ttf, Inter-SemiBold.ttf, Inter-Black.ttf, "
            "InstrumentSerif-Regular.ttf and InstrumentSerif-Italic.ttf (free on Google Fonts) to the fonts/ folder. "
            "Until then Poppins / Playfair are used instead.")
if not emoji_available():
    st.info("Card icons need a colour emoji font. Streamlit Cloud: add a file named packages.txt containing "
            "fonts-noto-color-emoji to your repo. Mac: works automatically. Elsewhere: put NotoColorEmoji.ttf in fonts/. "
            "Until then the cards are drawn without icons.")
with st.expander("🔤 Font diagnostics"):
    for d_ in _font_dirs():
        st.write(f"`{d_}` exists: {d_.exists()}" + (f" -> {sorted(q.name for q in d_.glob('*.ttf'))}" if d_.exists() else ""))
    for k_ in FONT_FILES:
        fp_, fb_ = _font_path(k_)
        st.write(f"**{k_}** -> `{fp_}` ({'FALLBACK' if fb_ else 'OK'})")
    st.write(f"Colour emoji font: {'OK' if emoji_available() else 'NOT FOUND'}")
files, zip_bytes, pdf_bytes = render_exports(topic, c, template_name, post_title)
slug = template_name.lower().replace(" ", "_")
dl_zip, dl_pdf = st.columns(2)
dl_zip.download_button(f"⬇️ All {len(files)} PNG(s) (.zip)", zip_bytes, file_name=f"{today}_{slug}_slides.zip",
                       mime="application/zip", width="stretch")
dl_pdf.download_button(f"⬇️ Download PDF ({len(files)} pages)", pdf_bytes, file_name=f"{today}_{slug}_slides.pdf",
                       mime="application/pdf", type="primary", width="stretch")
cols = st.columns(3)
for i, (name, data) in enumerate(files):
    with cols[i % 3]:
        st.image(data, width="stretch")
        st.download_button("PNG", data, file_name=name, mime="image/png", key=f"png_{i}_{template_name}",
                           width="stretch")

# ---- everything else, collapsed
with st.expander("Full content pack (scenario, slide text, gotchas...)"):
    st.markdown(f"**Topic:** {topic.get('topic', '')}")
    st.write(f"**Angle:** {topic.get('angle', '')}")
    st.write(f"**Why today:** {topic.get('why_today', '')}")
    st.write(f"**Work scenario:** {c.get('work_scenario', '')}")
    cov = c.get("cover") or {}
    st.write(f"**Cover:** {plain(cov.get('title'))}  ·  _{cov.get('subtitle', '')}_")
    st.markdown("**Hooks**")
    for h in c.get("hooks", []):
        st.write("- " + str(h))
    if c.get("carousel_slides"):
        st.markdown("**Carousel slides (text)**")
        for i, sl in enumerate(c["carousel_slides"], 1):
            st.markdown(f"**Slide {i}: {plain(sl['title'])}**" + (f"  ·  _{sl['kicker']}_" if sl["kicker"] else ""))
            for p_x in sl["points"]:
                st.write("- " + plain(p_x))
            if sl["code"]:
                st.code(sl["code"])
            for n_ in sl["notes"]:
                st.write("- " + n_)
            if sl["before"] or sl["after"]:
                st.write(f"**{sl['left_label']}:** {sl['before']}  \n**{sl['right_label']}:** {sl['after']}")
            if sl["callout"]:
                st.info(plain(sl["callout"]))
    if c.get("gotchas"):
        st.markdown("**Gotchas**")
        for g in c["gotchas"]:
            st.write("- " + str(g))
    if c.get("interview_angle"):
        st.write(f"**Interview angle:** {c['interview_angle']}")
    if c.get("lead_magnet_keyword"):
        st.write(f"**Lead magnet keyword:** {c['lead_magnet_keyword']}")
    st.markdown("**Story ideas**")
    for s_ in c.get("story_ideas", []):
        st.write("- " + str(s_))
