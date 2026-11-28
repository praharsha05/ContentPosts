"""Daily Instagram content bot for @analyst_shubhi - single-file Streamlit app (Gemini).

v2 - reach-focused rewrite
  * Covers promise a countable outcome ("*40* Python programs for data jobs"); slides deliver worked depth.
  * Three locked visual templates mapped to content type (no more 12 random themes).
  * Weekly plan reweighted: 4 pack days, 1 X-vs-Y, 1 AI reel day, 1 roadmap day.
  * Pack posts are built from structured items, so the cover count always matches the slides,
    and the same items become a lead-magnet .docx ("Comment PDF").
  * Reel scripts include big on-screen caption overlays (top/bottom).
  * Real fonts: drop TTFs into a ./fonts folder (see FONT_FILES). Falls back to DejaVu.
  * Topic history is saved to a JSON file so topics do not repeat after a restart.
"""
import io, json, math, os, re, zipfile, datetime as dt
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
    from PIL import Image, ImageDraw, ImageFont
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
AUDIENCE LEVEL: BEGINNER. Most followers are students, freshers and career switchers in their first months of
learning. Topics must be basic, practical and everyday. Never advanced theory.
Topics she covers: SQL, Power BI/DAX, Excel, Python (pip/uv), statistics, data engineering (Spark, Airflow,
Kafka, dbt, Delta Lake, lakehouse), GenAI / LLMs / AI agents / Claude workflows for analysts, interview prep, roadmaps.

VOICE (learned from her real captions):
- Clean, simple English. Confident, encouraging, practical. No Hinglish, no slang.
- Line 1 is a hook: a bold claim, a contrast ("pip is the past. uv is the future."), a challenge
  ("This query runs with no error... but gives NO output!") or a "Stop doing X" statement.
- Then 1-3 short lines saying exactly what the swipe contains ("Swipe for 7 stages with what to study,
  the tools, a mini project for each stage...").
- Emojis as signposts: 📌 save, 📊 analytics, 🔥 energy, 👇 comments, ✅ lists, 💻 SQL. Not overloaded.
- Honest about AI: "always double-check the results".
- Philosophy: "Don't memorize, understand why and when"; "Build concepts, not just projects."

CAPTION PATTERNS SHE USES:
1. Hook line + what's inside + "📌 Save this and share it with a friend who is starting in data." + a
   question: "Which stage are you on right now? Tell me below 👇".
2. Lead magnet: 'Comment "PDF" / "GENAI" to get the guide/resource.'
3. Challenge post: broken SQL query -> "Can you find the bug?" -> first correct answer gets a pin + shoutout.
4. Tool/cheat-sheet carousels: "Swipe for the cheat sheet 👉".
5. Short hashtag set (3-6) like #SQL #LearnSQL #dataengineering, or none.

HER REAL CAPTIONS (study the structure, density and tone):
---
Stop copy-pasting data into chat. 🚀 Connect Claude to the tools you already use: Excel, Chrome, Drive,
BigQuery, Snowflake, Databricks, Amplitude, Slack. Which one are you connecting first? 👇
Save 🔖 and follow @analyst_shubhi for more data + AI tips.
---
This query runs with no error... but gives NO output! 😳 Can you find the bug? 🔍 Comment your answer below 👇
First correct answer gets a pin and a shoutout in my next video! 🔥 Follow for daily SQL tips for beginners 💻
#SQL #LearnSQL #SQLForBeginners #Freshers #CodingChallenge
---
The Data Engineering Stack: 5 layers, 19 tools, explained simply! Swipe to see what each tool does, a beginner
stack you can start with, and 8 terms to say in an interview. 📌 Save this and share it with a friend learning
data engineering. Which layer do you want me to explain deeper? Tell me below 👇
---
Want to become a Data Engineer? Here is your roadmap! Swipe for 7 stages with what to study, the tools, a mini
project for each stage, and how long it takes (about 10 to 13 months at 12 hours a week).
📌 Save this and share it with a friend who is starting in data. Which stage are you on right now? Tell me below 👇
---
Working with Delta Lake in production? These 10 real-world scenarios are a must-know! 🔥 From duplicate records,
slow MERGE operations, schema evolution, and concurrent writes to CDC, Time Travel, OPTIMIZE vs VACUUM, and more.
This PDF covers practical troubleshooting scenarios that can help you strengthen your Data Engineering skills
and prepare for technical interviews. 📌 Comment "PDF" to get the resource.
---
Top 10 DAX functions behind every Power BI report 📊 Swipe for simple examples you can copy. Save this for your
next project 📌 Which DAX function confused you the most? Tell me below 👇
---
How does AI like Claude actually work? 🤖 It's not magic! 🧠 LLMs predict the next word, use tools, and follow
loops to complete tasks. Brain + Tools + Loop = AI Agent ✨ As a data analyst, I use AI for data cleaning, SQL,
and insights - but always double-check the results! 💡
---
Knowing how to use GenAI isn't the same as understanding how it works! 🚀 I've put together a 15-part GenAI
Interview & Revision Guide covering LLMs, RAG, embeddings, chunking, token optimization, and GenAI architecture.
📌 Build concepts, not just projects. Prepare smarter for your next GenAI interview! Comment "GENAI" to get the guide. 🔥
---
pip is the past. uv is the future. ⚡ pip: waiting. ⏳ uv: done. ⚡ One tool replaces pip, venv, pyenv and pipx.
Swipe for the cheat sheet 👉
---
Statistics is one of the most important foundations for anyone learning Data Analytics, Data Science or Machine
Learning. 📈 I'm sharing these notes to help you build your statistics fundamentals step by step - from descriptive
statistics, mean, median, variance and standard deviation to probability, distributions, confidence intervals,
hypothesis testing, ANOVA, correlation and regression. Don't just memorize formulas. Focus on understanding why
and when to use each concept.
---
AI Agent interviews aren't about memorizing definitions - they're about understanding how the system works. 🤖
From fundamentals -> tools -> multi-agent systems -> memory -> reliability -> production.
---
SQL interviews aren't about memorizing syntax. They're about practicing real problems. 💻
Master these: Joins, GROUP BY, Subqueries, CASE WHEN, Window Functions. Practice more. Fear SQL less. 🔥
---
From Python & SQL to Spark, Airflow, Kafka, Cloud, dbt, Lakehouse, System Design & AI pipelines - this roadmap
covers the complete Data Engineering journey. Perfect for beginners, career switchers, and professionals
preparing for Data Engineering roles. 📌 Save this roadmap & check the link in bio 🖇️

CONTENT STRATEGY (important, this is what drives reach):
- The COVER stops the scroll. It promises a clear, COUNTABLE outcome tied to a job: "40 Python programs",
  "Don't sit in a SQL interview without these 9", "Excel vs Power BI". Short, bold, specific.
- The INSIDE delivers worked depth: real questions, short code that runs, plain-word answers, what to say in
  an interview. The cover is broad and countable; every slide is concrete.
- Audience is mostly Indian freshers and career switchers preparing for interviews. Everyday examples:
  food delivery orders, student marks, shop sales, cricket / IPL scores.
- Every post is reusable reference material people will SAVE and SEND to a friend.
- Slides are DENSE: 6 concept cards per slide (name, everyday analogy, tiny code), so every swipe feels packed with value.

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
        desc='A pack of 12 or 18 SQL concept cards for freshers (SELECT/WHERE, GROUP BY, INNER vs LEFT JOIN, NULLs, duplicates, CASE WHEN, simple window functions). Each card: the concept name, an everyday analogy (class register, cricket scores, food orders) and a tiny code chip that runs.',
        patterns='"<N> SQL <things> that <outcome>" | "Don\'t sit in a SQL interview without these <N> <things>" | '
                 '"Your SQL course skipped this"'),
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
    "Sun - Roadmap / N-day plan": dict(
        ctype="plan", fmt="Carousel",
        desc="A realistic beginner roadmap or N-day plan (SQL in 30 days, Power BI in 30 days, Python for analysts "
             "in 21 days, Excel in 21 days). 5-7 phases; each says what to study, what to practice, and the small "
             "output to finish.",
        patterns='"<Tool> in <N> days, *job-ready*" | "Analyst to data scientist in <N> days. The exact order"'),
}
TEMPLATE_FOR_CTYPE = {"pack": "Interview Pack", "versus": "Interview Pack", "ai": "Interview Pack", "plan": "Interview Pack"}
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
        msg, icons = "Good Night Indu, Sweet Dreams !", "🌙 ⭐ 🧸 🕯️ ☕ 🛏️ 😴"
        bg, fg = "linear-gradient(90deg,#1e1b4b,#312e81,#1e1b4b)", "#e0e7ff"

    item = f"{icons} &nbsp; <b>{msg}</b> &nbsp; {icons} &nbsp;&nbsp;&nbsp;&nbsp;"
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
        temperature=0.8, max_output_tokens=24000,  # headroom: thinking tokens count toward this limit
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

SLIDE_SCHEMA = ('{"layout": "points"|"code"|"compare", "kicker": str, "title": str, "points": [str], "code": str, '
                '"notes": [str], "left_label": str, "right_label": str, "before": str, "after": str, "callout": str}')

SLIDE_RULES = """SLIDE FIELD RULES
- kicker: 2-4 words above the title, e.g. "THE SITUATION", "STEP 1", "DAY-TO-DAY".
- title: max 8 words, punchy. You may wrap 1-2 words in *asterisks* to highlight them.
- points (layout points): 3-4 strings, each "Bold lead (2-4 words): one crisp explanation (max 14 words)". No emojis.
- code (layout code): real code, formula, prompt or small data table. Max 12 lines, each max 38 characters, real line breaks.
- notes (layout code): 2-3 annotations, each max 9 words ("KEYWORD: what it does / why").
- compare layout: left_label and right_label (max 18 characters, ALL CAPS; default BEFORE / AFTER), then before and after
  (= left text and right text), each max 28 words, specific to a work task.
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
 3 code, kicker THE OUTPUT: code = a realistic sample output on tiny sample data, notes explain how to read it.
 4 points, kicker CHECK IT: 3 ways to verify the AI answer before you trust it.
 5 compare, kicker WEAK vs STRONG PROMPT: left_label WEAK PROMPT, right_label STRONG PROMPT.
 6 points, kicker HONEST LIMITS: what AI gets wrong here.""",
    "plan": """STRUCTURE (Carousel, N-day plan). Return "slides": one slide per phase (item_count phases, 5 to 7), layout points.
- kicker = the time window, e.g. "DAYS 1-7" or "WEEK 1". The windows must add up to the total days on the cover.
- title = the goal of the phase, max 8 words.
- points = exactly 3 strings: "Learn: ...", "Practice: ...", "Finish: ..." (the small output to complete).
- callout = the mini deliverable, max 12 words.
- The plan must be realistic for 1-2 hours a day. No job or salary guarantees.""",
    "reel": """STRUCTURE (talking-head Reel, 30-45 seconds). Return "reel_script": 6-8 beats.
Each beat: {"time": "0-3s", "visual": str, "voiceover": str, "overlay_top": str, "overlay_bottom": str}
- voiceover: the full spoken line, simple words.
- overlay_top / overlay_bottom: the BIG caption shown on screen, max 5 words each ("" if none). Beat 1 is the hook.
- Hook styles that work: "If I had <time> for <task>...", "When the JD says <skill>...", "Stop doing X.", "Everyone talks about X. No one tells you Y."
- Last beat: save/share line plus the lead-magnet keyword if there is one.
Return "slides": [].""",
}

CONTENT_FIELDS = {
    "pack": '"item_label": str,\n "items": [{"q": str, "code": str, "answer": [str], "tip": str}],',
    "reel": '"reel_script": [{"time": str, "visual": str, "voiceover": str, "overlay_top": str, "overlay_bottom": str}],',
}


def count_rule(theme, fmt):
    if fmt == "Reel":
        return "0"
    return {"pack": "12 or 18 (default 12): the number of concept cards, 6 per slide; the cover will promise exactly this number",
            "plan": "an integer from 5 to 7: the number of phases", }.get(theme["ctype"], "0")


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


def generate_pack(profile, used_topics, theme_name, theme, level):
    """ONE Gemini request that returns both the topic and the full content pack."""
    fmt = theme["fmt"]
    u1 = build_topic_prompt(profile, used_topics, theme_name, theme, level, fmt)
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
    return data["topic"], data["content"]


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
    if layout not in ("cover", "points", "code", "compare", "qa", "grid"):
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
                cards=[dict(name=str(x.get("name") or x.get("q") or ""), analogy=str(x.get("analogy") or ""),
                            code=str(x.get("code") or ""), icon=str(x.get("icon") or "").strip())
                       for x in (sl.get("cards") or []) if isinstance(x, dict)],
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
    lines = [dict(t=str(x.get("t", "")).strip(), s=(x.get("s") if x.get("s") in ("big", "pill", "num") else "big"))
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
    lines = lines[:5]
    title = " ".join(l["t"] for l in lines)
    c["cover"] = dict(lines=lines, title=title, subtitle=str(cov.get("subtitle", "")), badge=str(cov.get("badge", "")))
    c["cover_text"] = plain(title)
    slides = []
    if fmt == "Carousel":
        body = build_pack_slides(c) if items else [normalize_slide(s, i + 2) for i, s in enumerate(c.get("slides") or [])]
        if not body:
            raise ValueError("Gemini returned no slides. Click Try again.")
        cover = normalize_slide(dict(layout="cover", lines=lines, title=title, kicker=topic.get("pillar", "")), 1)
        slides = [cover] + split_long_code(body) + [closing_slide(c)]
    elif fmt == "Reel" and not c.get("reel_script"):
        raise ValueError("Gemini returned no reel script. Click Try again.")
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
}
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
    for d in dirs:
        p = d / FALLBACK_FONT[kind]
        if p.exists():
            return str(p), True
    return FALLBACK_FONT[kind], True


def fonts_missing():
    """Font kinds that fell back to DejaVu (so the UI can warn once)."""
    return [k for k in FONT_FILES if _font_path(k)[1]]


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


@st.cache_data(show_spinner=False)
def plan_for(day: str, version: int, profile: str, theme_name: str, level: str, fmt_pick: str):
    """Cached per day: reopening the app today reuses the plan; 'version' forces a new one."""
    theme = dict(WEEKDAY_THEMES[theme_name])
    if fmt_pick != "Auto":
        theme["fmt"] = fmt_pick
    hist = topic_history()
    topic, content = generate_pack(profile, hist, theme_name, theme, level)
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
# greeting_banner()
st.title("📊 Daily Content Bot - @analyst_shubhi")

if "version" not in st.session_state:
    st.session_state.version = 0
if "applied" not in st.session_state:
    st.session_state.applied = None


def friendly_error(e: Exception) -> str:
    t = str(e)
    if "RESOURCE_EXHAUSTED" in t or "429" in t:
        m = re.search(r"retry in ([0-9hms\.]+)", t)
        wait = f" Google says retry in about {m.group(1)}." if m else ""
        return ("**Gemini free-tier limit reached** (about 20 requests per day per model)." + wait +
                "\n\nOptions: wait and click **Try again**; add more models in Secrets, e.g. "
                '`GEMINI_MODELS = "gemini-3.5-flash,gemini-3.7-flash,gemini-2.5-flash"` (each has its own free quota); '
                "or enable billing in Google AI Studio (a post costs a fraction of a cent).")
    if "TIMEOUT" in t:
        return ("**Gemini took too long to answer** (over 100 seconds). This is usually temporary. "
                "Click **Try again**. If it keeps happening, switch to a faster model in Secrets, e.g. "
                '`GEMINI_MODELS = "gemini-2.5-flash,gemini-3.5-flash"`.')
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

current = (profile, theme_pick, level, fmt_pick)
if st.session_state.applied is None:  # nothing generated yet: wait for the button (no auto-generation)
    st.info("Nothing is generated automatically. Click the button to create today's content (uses 1 Gemini request).")
    if st.button("✨ Generate", type="primary", width="stretch"):
        st.session_state.applied = current
        st.session_state.version += 1
        st.rerun()
    st.stop()
if current != st.session_state.applied:
    st.warning("Settings changed. Click below to apply (uses 1 Gemini request).")
    if st.button("Generate with new settings", type="primary"):
        st.session_state.applied = current
        st.session_state.version += 1
        st.rerun()

p_, t_, l_, f_ = st.session_state.applied
key = (today, st.session_state.version, p_, t_, l_, f_)

if st.session_state.get("err_key") == key:  # failed earlier: do NOT auto-retry (saves quota)
    st.error(st.session_state.get("err_msg", "Generation failed."))
    if st.button("Try again"):
        st.session_state.err_key = None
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
st.markdown("### 🎨 Slides (PNG)" if c.get("carousel_slides") else "### 🎨 Cover / thumbnail (PNG)")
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
if not emoji_available():
    st.info("Card icons need a colour emoji font. Streamlit Cloud: add a file named packages.txt containing "
            "fonts-noto-color-emoji to your repo. Mac: works automatically. Elsewhere: put NotoColorEmoji.ttf in fonts/. "
            "Until then the cards are drawn without icons.")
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
