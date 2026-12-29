"""
Writing Assistant - GENERATED APP VERSION 1 (patched + Tone & Progression + CORRECT ME on every tab + expanded languages)
One Streamlit page with tabs: Grammar, Readability, Paraphrase, Fact-Check, Draft, Reply Coach, Tone & Progression.

Required Streamlit Secrets (never put keys in this file or on GitHub):
    OPENAI_API_KEY    = "..."
    SERPAPI_API_KEY   = "..."
    APP_ACCESS_CODE   = "..."
Optional:
    OPENAI_MODEL      = "gpt-4o-mini"
"""

import copy
import hmac
import html
import io
import json
import re
import time
from urllib.parse import urlparse

import requests
import streamlit as st
from docx import Document
from openai import OpenAI
from pypdf import PdfReader
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer

# ----------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------
APP_TITLE = "Writing Assistant"
MAX_CHARS = 30_000
MAX_UPLOAD_MB = 5
MAX_PDF_PAGES = 50
MAX_SERP_PER_SESSION = 50
MAX_AI_CALLS_PER_10_MIN = 20
MIN_SECONDS_BETWEEN_AI_CALLS = 2
MAX_LOGIN_ATTEMPTS = 5
MAX_CLAIMS = 8
DEFAULT_MODEL = "gpt-4o-mini"

AUDIENCES = [
    "Students", "Teachers", "Professionals", "Small business owners", "Charity workers",
    "Social justice advocates", "Athletes", "Health care workers", "Government officials",
    "Bloggers", "Advocacy writers",
]
LANGUAGES = [
    "English",
    "Traditional Cantonese Chinese",
    "Simplified Cantonese Chinese",
    "Traditional Mandarin Chinese",
    "Simplified Mandarin Chinese",
    "Japanese",
    "Korean",
    "Vietnamese",
    "Thai",
    "Indonesian",
    "Hindi",
    "Bengali",
    "Tamil",
    "Malayalam",
    "Urdu",
    "Hebrew",
    "Arabic",
    "Farsi",
    "Filipino (Tagalog)",
    "French",
    "Italian",
    "Russian",
    "Portuguese",
    "Spanish (Latin America)",
    "Spanish (European Spain)",
    "Ukrainian",
]
GRAMMAR_CATS = ["spelling", "grammar", "punctuation", "clarity", "tone", "redundancy", "word choice"]

ARTICLE_TYPES = {
    "Full-length article": "about 1,200 to 1,500 words, with a headline, subheadings, and a closing section",
    "Blog entry": "about 600 to 900 words, with a clear headline and a personal, conversational voice",
    "Website bio (short description)": "50 to 80 words, third person, warm and specific",
    "About Us page": "250 to 350 words, with short sections on mission, story, and how the organization helps people",
    "Website content": "150 to 300 words, with clear headings and short paragraphs",
    "Tweets": "a numbered thread of 5 tweets, each 280 characters or fewer, using at most two hashtags per tweet",
}

PARAPHRASE_MODES = {
    "Creative": ("Fresh, vivid wording", "Rewrite with fresh, vivid wording and imagery while keeping every fact."),
    "Expand": ("Longer, clearer version", "Expand with clarifying explanations, examples, and transitions. Add no new facts."),
    "Fluency": ("Smoother flow", "Improve flow and rhythm. Smooth awkward phrasing without changing the meaning."),
    "Formal": ("Polished, professional tone", "Use polished, professional language. Avoid slang and contractions."),
    "Shorten": ("About half the length", "Condense the text to about half its length. Keep all key facts."),
    "Simple": ("Plain language, short sentences", "Use plain language and short sentences that a general reader can follow."),
    "Standard": ("Clear and balanced", "Rewrite clearly and accurately with a natural, balanced tone."),
}

PREFERRED_NEWS = {
    "reuters.com", "apnews.com", "bbc.com", "bbc.co.uk", "npr.org", "pbs.org", "nytimes.com",
    "washingtonpost.com", "wsj.com", "theguardian.com", "bloomberg.com", "economist.com",
    "ft.com", "cnn.com", "abc.net.au", "cbc.ca", "csmonitor.com", "afp.com", "c-span.org",
    "nature.com", "science.org", "who.int", "un.org",
}

ADV_EXCLUDE = {
    "family", "only", "early", "daily", "holy", "lonely", "likely", "ugly", "silly", "jelly",
    "reply", "supply", "apply", "rely", "belly", "assembly", "friendly", "lovely", "monthly",
    "weekly", "yearly", "italy", "july",
}

BLOCKLIST = [
    "idiot", "stupid", "moron", "shut up", "liar", "troll", "loser", "dumb", "pathetic",
    "hate you", "clown", "imbecile",
]

VERDICTS = ("Supported", "Mixed", "Unverified")
SCORE = {"Supported": 1.0, "Mixed": 0.5, "Unverified": 0.0}
VERDICT_ICON = {"Supported": "🟢", "Mixed": "🟡", "Unverified": "🔴"}

WORD_RE = re.compile(r"[A-Za-z][A-Za-z'’-]*")
ADV_RE = re.compile(r"\b([A-Za-z]+ly)\b", re.I)
PASSIVE_RE = re.compile(
    r"\b(?:am|is|are|was|were|be|been|being)\s+"
    r"((?:[A-Za-z]+ly\s+)?(?:[A-Za-z]+ed|born|built|bought|brought|chosen|done|drawn|driven|"
    r"eaten|felt|found|given|gone|grown|heard|held|hidden|kept|known|laid|led|left|lost|made|"
    r"meant|met|paid|read|run|said|seen|sent|set|shown|shut|sold|spent|taught|told|thought|"
    r"understood|won|written))\b",
    re.I,
)

TONE_FORMATS = [
    "Short Tweet / Thread",
    "Children's Story",
    "Community Article / Blog",
    "Personal Reflection",
    "Advocacy Piece",
]
CONNECTION_SCOPES = [
    "Family only",
    "Family → Neighborhood",
    "Family → Neighborhood → Community",
    "Family → Neighborhood → Community → Nation",
]
VIBES = [
    "Playful / Fun",
    "Warm / Nostalgic",
    "Grounded / Action-Oriented",
    "Quietly Hopeful",
    "Curious / Exploratory",
]

CSS = """
<style>
.meter {display:flex; gap:12px; flex-wrap:wrap; margin:8px 0 4px 0;}
.light {flex:1 1 140px; min-width:120px; padding:14px 10px; border-radius:12px; color:#fff;
        font-weight:700; text-align:center; transition:all .3s ease;}
.hl-vhard {background:#fecaca; border-radius:4px; padding:1px 2px;}
.hl-hard {background:#fed7aa; border-radius:4px; padding:1px 2px;}
.hl-adv {background:#bfdbfe; border-radius:3px;}
.hl-passive {text-decoration:underline wavy #7c3aed;}
</style>
"""

# ----------------------------------------------------------------------------
# Security helpers
# ----------------------------------------------------------------------------
def get_secret(name):
    try:
        return st.secrets[name]
    except Exception:
        return None

def require_login():
    if st.session_state.authed:
        return
    st.title(APP_TITLE)
    st.caption("Private access. Enter your access code to continue.")
    expected = get_secret("APP_ACCESS_CODE")
    if not expected:
        st.error("APP_ACCESS_CODE is not set in Streamlit Secrets.")
        st.stop()
    if st.session_state.login_attempts >= MAX_LOGIN_ATTEMPTS:
        st.error("Too many attempts in this session. Please try again later.")
        st.stop()
    with st.form("login"):
        code = st.text_input("Access code", type="password")
        submitted = st.form_submit_button("Unlock")
    if submitted:
        if hmac.compare_digest(code.encode("utf-8"), str(expected).encode("utf-8")):
            st.session_state.authed = True
            st.session_state.login_attempts = 0
            st.rerun()
        else:
            st.session_state.login_attempts += 1
            st.error("Incorrect access code.")
    st.stop()

def ai_rate_limit_ok():
    now = time.time()
    calls = [t for t in st.session_state.ai_times if now - t < 600]
    if calls and now - calls[-1] < MIN_SECONDS_BETWEEN_AI_CALLS:
        st.warning("Please wait a moment before the next request.")
        return False
    if len(calls) >= MAX_AI_CALLS_PER_10_MIN:
        st.warning("Rate limit reached: too many AI requests in 10 minutes. Please try again shortly.")
        return False
    calls.append(now)
    st.session_state.ai_times = calls
    return True

def serp_budget_ok(n):
    used = st.session_state.serp_used
    if used + n > MAX_SERP_PER_SESSION:
        st.warning(f"SerpAPI limit for this session is {MAX_SERP_PER_SESSION} searches. "
                   f"Used so far: {used}. Start a new session to continue.")
        return False
    return True

def clean_control(text):
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", text or "").strip()

def clean_text(text, limit=MAX_CHARS):
    text = clean_control(text)
    if not text:
        st.warning("Please enter some text first.")
        return None
    if len(text) > limit:
        st.error(f"Your text is {len(text):,} characters. The limit is {limit:,} per request.")
        return None
    return text

# ----------------------------------------------------------------------------
# AI and search services
# ----------------------------------------------------------------------------
@st.cache_resource
def openai_client():
    key = get_secret("OPENAI_API_KEY")
    return OpenAI(api_key=key) if key else None

def ai_chat(system, user, json_mode=False, max_tokens=2000, temperature=0.4):
    client = openai_client()
    if client is None:
        st.error("OPENAI_API_KEY is missing from Streamlit Secrets.")
        return None
    if not ai_rate_limit_ok():
        return None
    kwargs = {
        "model": get_secret("OPENAI_MODEL") or DEFAULT_MODEL,
        "messages": [{"role": "system", "content": system}, {"role": "user", "content": user}],
        "max_tokens": max_tokens,
        "temperature": temperature,
    }
    if json_mode:
        kwargs["response_format"] = {"type": "json_object"}
    try:
        resp = client.chat.completions.create(**kwargs)
        return resp.choices[0].message.content or ""
    except Exception:
        st.error("The AI service returned an error. Please try again in a moment.")
        return None

def ai_json(system, user, max_tokens=2000):
    raw = ai_chat(system, user, json_mode=True, max_tokens=max_tokens, temperature=0.2)
    if raw is None:
        return None
    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        st.error("The AI returned an unreadable response. Please try again.")
        return None
    return data if isinstance(data, dict) else {}

def source_tier(link):
    host = (urlparse(link).hostname or "").lower()
    if host.startswith("www."):
        host = host[4:]
    if host.endswith(".gov") or ".gov." in host or host.endswith(".edu") or ".edu." in host:
        return "Government or university", 1
    if any(host == d or host.endswith("." + d) for d in PREFERRED_NEWS):
        return "Reputable news or institution", 1
    return "Other source", 2

def serp_search(query, num=6):
    key = get_secret("SERPAPI_API_KEY")
    if not key:
        st.error("SERPAPI_API_KEY is missing from Streamlit Secrets.")
        return []
    try:
        r = requests.get(
            "https://serpapi.com/search.json",
            params={"engine": "google", "q": query, "num": num, "hl": "en", "api_key": key},
            timeout=20,
        )
        r.raise_for_status()
        data = r.json()
    except Exception:
        return []
    results = []
    for item in data.get("organic_results", [])[:num]:
        link = item.get("link")
        if not link:
            continue
        label, tier = source_tier(link)
        results.append({
            "title": str(item.get("title", ""))[:200],
            "link": link,
            "snippet": str(item.get("snippet", ""))[:500],
            "type": label,
            "tier": tier,
        })
    results.sort(key=lambda s: s["tier"])
    return results

# ----------------------------------------------------------------------------
# Fact-Checker
# ----------------------------------------------------------------------------
def extract_claims(text):
    system = (
        "You are a careful fact-checking editor. Extract up to 8 checkable factual claims from the "
        "user's text (names, dates, numbers, laws, events, statistics, quoted facts). Skip opinions "
        "and feelings. For each claim, write a short, neutral web search query that could confirm or "
        "refute it. Return JSON: {\"claims\": [{\"claim\": \"...\", \"search_query\": \"...\"}]}"
    )
    data = ai_json(system, text, max_tokens=1200)
    if not data:
        return []
    claims = []
    for c in data.get("claims", [])[:MAX_CLAIMS]:
        if isinstance(c, dict) and c.get("claim"):
            claims.append({
                "claim": str(c["claim"])[:500],
                "query": str(c.get("search_query") or c["claim"])[:200],
            })
    return claims

def classify_claims(claims, evidence):
    payload = []
    for i, (c, srcs) in enumerate(zip(claims, evidence)):
        payload.append({
            "index": i,
            "claim": c["claim"],
            "sources": [{"link": s["link"], "title": s["title"], "snippet": s["snippet"],
                         "type": s["type"]} for s in srcs],
        })
    system = (
        "You are a fact-checker. Judge each claim ONLY from the search snippets provided. "
        "Verdicts: \"Supported\" = at least one Government or university or reputable news source "
        "clearly states the claim. \"Mixed\" = sources partly support it, conflict with it, or only "
        "'Other source' results support it. \"Unverified\" = no snippet confirms it (for example, "
        "very recent breaking news). Copy supporting_links exactly from the provided sources and "
        "never invent links. Return JSON: {\"results\": [{\"index\": 0, \"verdict\": \"Supported|Mixed|Unverified\", "
        "\"reason\": \"one short sentence\", \"supporting_links\": [\"...\"]}]}"
    )
    data = ai_json(system, json.dumps(payload), max_tokens=2500)
    out = [None] * len(claims)
    for r in (data or {}).get("results", []):
        if not isinstance(r, dict):
            continue
        try:
            i = int(r.get("index"))
        except (TypeError, ValueError):
            continue
        if 0 <= i < len(claims):
            verdict = r.get("verdict") if r.get("verdict") in VERDICTS else "Unverified"
            if not evidence[i]:
                verdict = "Unverified"
            allowed = {s["link"] for s in evidence[i]}
            links = [l for l in r.get("supporting_links", []) if l in allowed]
            out[i] = {**claims[i], "verdict": verdict, "reason": str(r.get("reason", ""))[:300],
                      "links": links, "sources": evidence[i]}
    for i in range(len(claims)):
        if out[i] is None:
            out[i] = {**claims[i], "verdict": "Unverified",
                      "reason": "No clear evidence was returned for this claim.",
                      "links": [], "sources": evidence[i]}
    return out

def run_fact_check(text):
    claims = extract_claims(text)
    if not claims:
        st.info("No checkable factual claims were found in this text.")
        return []
    if not serp_budget_ok(len(claims)):
        return None
    evidence = []
    progress = st.progress(0.0, text="Searching sources...")
    for i, c in enumerate(claims):
        evidence.append(serp_search(c["query"]))
        st.session_state.serp_used += 1
        progress.progress((i + 1) / len(claims), text=f"Searched {i + 1} of {len(claims)} claims")
    progress.empty()
    return classify_claims(claims, evidence)

def overall_label(results):
    if not results:
        return None
    score = sum(SCORE[c["verdict"]] for c in results) / len(results)
    if score >= 0.75:
        return "Supported"
    if score >= 0.4:
        return "Mixed"
    return "Unverified"

def draft_claims(results):
    usable = []
    for i, c in enumerate(results or []):
        if c["verdict"] in ("Supported", "Mixed"):
            usable.append((c, "verified"))
        elif st.session_state.get(f"ovr_{i}"):
            usable.append((c, "user-approved, unverified"))
    return usable

def render_meter(label):
    lights = [("Supported", "#16a34a"), ("Mixed", "#ca8a04"), ("Unverified", "#dc2626")]
    cells = ""
    for name, color in lights:
        active = label == name
        opacity = "1" if active else "0.18"
        glow = f"0 0 18px {color}" if active else "none"
        cells += (f'<div class="light" style="background:{color};opacity:{opacity};'
                  f'box-shadow:{glow};">{VERDICT_ICON[name]} {name.upper()}</div>')
    st.markdown(f'<div class="meter">{cells}</div>', unsafe_allow_html=True)

def render_confidence(results):
    label = overall_label(results)
    st.markdown("**Confidence meter**")
    render_meter(label)
    if label is None:
        st.caption("Run Fact-Check to light the meter.")
    else:
        st.caption(f"Overall: {label}. Based on {len(results)} checked claim(s). "
                   "Only search snippets were checked, so verify important claims before publishing.")
    st.markdown("**Sources**")
    if not results:
        st.caption("No sources yet.")
        return
    for i, c in enumerate(results, 1):
        st.markdown(f"**{i}. {VERDICT_ICON[c['verdict']]} {c['claim']}**")
        if not c["sources"]:
            st.caption("No sources found for this claim.")
        for s in c["sources"][:5]:
            title = (s["title"] or s["link"]).replace("[", "(").replace("]", ")")
            st.markdown(f"- [{title}]({s['link']}) · {s['type']}")

# ----------------------------------------------------------------------------
# Readability
# ----------------------------------------------------------------------------
def count_syllables(word):
    w = re.sub(r"[^a-z]", "", word.lower())
    if not w:
        return 0
    if len(w) <= 3:
        return 1
    w = re.sub(r"(?:[^laeiouy]es|ed|[^laeiouy]e)$", "", w)
    w = re.sub(r"^y", "", w)
    return max(1, len(re.findall(r"[aeiouy]+", w)))

def split_sentences(text):
    parts = re.split(r"(?<=[.!?])\s+|\n+", text.strip())
    return [p.strip() for p in parts if re.search(r"[A-Za-z]", p)]

def readability_stats(text):
    rows = []
    total_words = total_syll = adverbs = passives = vhard = hard = 0
    for s in split_sentences(text):
        ws = WORD_RE.findall(s)
        if not ws:
            continue
        nw = len(ws)
        sy = sum(count_syllables(w) for w in ws)
        fre_s = 206.835 - 1.015 * nw - 84.6 * (sy / nw)
        if fre_s < 30:
            vhard += 1
        elif fre_s < 50:
            hard += 1
        adverbs += sum(1 for m in ADV_RE.findall(s) if m.lower() not in ADV_EXCLUDE and len(m) >= 5)
        passives += len(PASSIVE_RE.findall(s))
        total_words += nw
        total_syll += sy
        rows.append((s, fre_s))
    if not total_words:
        return None
    S, W = len(rows), total_words
    asl, asw = W / S, total_syll / W
    return {
        "words": W, "sentences": S,
        "fre": 206.835 - 1.015 * asl - 84.6 * asw,
        "fkg": 0.39 * asl + 11.8 * asw - 15.59,
        "asl": asl, "vhard": vhard, "hard": hard, "adverbs": adverbs,
        "passives": passives, "rows": rows,
    }

def interpret_fre(score):
    if score >= 90:
        return "Very easy (about 5th grade)"
    if score >= 70:
        return "Easy (about 7th grade)"
    if score >= 60:
        return "Plain English (8th to 9th grade)"
    if score >= 50:
        return "Fairly difficult (high school)"
    if score >= 30:
        return "Difficult (college level)"
    return "Very difficult (graduate level)"

def highlight_html(sentence):
    s = html.escape(sentence)
    s = PASSIVE_RE.sub(lambda m: '<span class="hl-passive">' + m.group(0) + '</span>', s)

    def adv(m):
        w = m.group(1)
        if w.lower() in ADV_EXCLUDE or len(w) < 5:
            return w
        return '<span class="hl-adv">' + w + '</span>'

    return ADV_RE.sub(adv, s)

# ----------------------------------------------------------------------------
# Paraphrase helpers
# ----------------------------------------------------------------------------
def overlap_percent(source, output, n=6):
    def grams(t):
        w = re.findall(r"[a-z0-9']+", t.lower())
        return {tuple(w[i:i + n]) for i in range(len(w) - n + 1)}
    og = grams(output)
    if not og:
        return 0.0
    return 100 * len(og & grams(source)) / len(og)

def replace_word(text, old, new):
    def repl(m):
        val = new.capitalize() if m.group(0)[:1].isupper() else new
        return val
    return re.sub(rf"\b{re.escape(old)}\b", repl, text, flags=re.I)

# ----------------------------------------------------------------------------
# Export and upload helpers
# ----------------------------------------------------------------------------
def make_docx(title, body):
    doc = Document()
    doc.add_heading(title, level=1)
    for para in body.split("\n"):
        doc.add_paragraph(para)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def make_pdf(title, body):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter,
                            rightMargin=0.75*inch, leftMargin=0.75*inch,
                            topMargin=0.75*inch, bottomMargin=0.75*inch)
    styles = getSampleStyleSheet()
    story = []
    story.append(Paragraph(html.escape(title), styles["Title"]))
    story.append(Spacer(1, 0.2*inch))
    for para in body.split("\n"):
        para = para.strip()
        if para:
            story.append(Paragraph(html.escape(para), styles["Normal"]))
            story.append(Spacer(1, 0.1*inch))
    doc.build(story)
    return buf.getvalue()

def extract_upload(f):
    data = f.getvalue()
    if len(data) > MAX_UPLOAD_MB * 1024 * 1024:
        raise ValueError(f"file is larger than {MAX_UPLOAD_MB} MB")
    name = f.name.lower()
    if name.endswith(".txt"):
        return data.decode("utf-8", errors="replace")
    if name.endswith(".docx"):
        doc = Document(io.BytesIO(data))
        return "\n".join(p.text for p in doc.paragraphs)
    if name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(data))
        if len(reader.pages) > MAX_PDF_PAGES:
            raise ValueError(f"PDF has more than {MAX_PDF_PAGES} pages")
        return "\n".join((p.extract_text() or "") for p in reader.pages)
    raise ValueError("unsupported file type")

# ----------------------------------------------------------------------------
# Prompts
# ----------------------------------------------------------------------------
def grammar_system(cats, remove_red, language):
    red = ("Also remove redundant words and repeated ideas without changing the meaning."
           if remove_red else "Do not remove content for redundancy.")
    return ("You are an expert editor. The text is written in " + language + ". Check ONLY these "
            "categories: " + ", ".join(cats) + ". " + red + " Keep the author's voice, meaning, and "
            "facts. Add no new facts. Return JSON in this form: {\"issues\": [{\"category\": \"one checked "
            "category\", \"original\": \"exact snippet from the text\", \"suggestion\": \"replacement\", "
            "\"explanation\": \"one short, plain-language reason\"}], \"corrected_text\": \"the full corrected text\"}")

def para_system(mode_instr, language, audience):
    return ("You are a professional paraphrasing editor writing in " + language + " for " + audience + ". "
            + mode_instr + " Keep names, numbers, dates, and facts unchanged. Preserve the author's meaning "
            "and human voice. Rephrase naturally rather than copying long passages. Remove redundancy. "
            "Return only the rewritten text.")

SYNONYM_SYSTEM = (
    "You are a vocabulary editor. From the text, pick up to 12 meaningful content words (nouns, verbs, "
    "adjectives) that could be swapped for synonyms without changing the meaning. For each, give up to "
    "5 synonyms in the same language as the text. Return JSON: {\"words\": [{\"word\": \"...\", "
    "\"options\": [\"...\", \"...\"]}]}"
)

def draft_system(kind, audience, language, socratic):
    s = ("You are a skilled human writer and editor writing in " + language + " for " + audience + ". "
         "Format: " + ARTICLE_TYPES[kind] + ".\n"
         "HUMANIZE (SUPER POWER #2): Write like a thoughtful person, not a template. Center the real people "
         "affected, using concrete details from the notes and their dignity. Vary sentence length. Use "
         "natural contractions where appropriate. Avoid clichés, filler phrases, and bullet-point overload.\n"
         "COMPASSIONATE LOGIC (SUPER POWER #3): Open with the reader's real concern, reason step by step, "
         "and acknowledge what is uncertain or hard.\n"
         "FACT ANCHORING (SUPER POWER #1): Treat only the verified claims provided as facts. Claims marked "
         "'user-approved, unverified' must be framed as the author's view or as an unconfirmed report, never "
         "as established fact. Do not invent facts, quotes, statistics, or sources. Name the source "
         "organization when you use a claim.\n"
         "ETHOS, LOGOS, PATHOS: Build credibility through transparency, logic through evidence, and emotion "
         "through honest human stories, never through manipulation.\n")
    if socratic:
        s += ("SOCRATIC INVITATION (SUPER POWER #4): Include 2 or 3 calm, genuine questions that invite the "
              "reader to examine the evidence and reason it through for themselves.\n")
    s += ("CIVILITY: Address the strongest version of opposing views fairly. Never insult, mock, or call "
          "critics, opponents, or readers liars, idiots, or bullies. Do not name or attack individual "
          "commenters.\n"
          "E.A.R. METHOD (SUPER POWER #5): Where you address disagreement, first state the concern in one "
          "clear sentence, then acknowledge any fair point, then reply with facts and one open question.\n"
          "Remove redundancy. Return only the finished piece, with no preface or commentary.")
    return s

def draft_user(notes, usable):
    lines = []
    for c, tag in usable:
        srcs = ", ".join(s["link"] for s in c["sources"][:3]) or "none"
        lines.append(f"- [{tag}] {c['claim']} (sources: {srcs})")
    claims_block = "\n".join(lines) if lines else "(none; add no factual assertions beyond the notes)"
    return "Author notes:\n" + notes + "\n\nVerified claims:\n" + claims_block

REPLY_SYSTEM_TMPL = (
    "You help a writer answer a critical or hostile comment in a calm, good-faith way that lowers "
    "defensiveness so quiet readers can judge the facts for themselves. Write in {language} for "
    "{audience}.\n"
    "RULES:\n"
    "- Never insult, mock, threaten, use sarcasm, use all caps, or call the commenter a troll, liar, or bully.\n"
    "- Never assume bad motives. Assume the commenter may be reacting to something real.\n"
    "- E.A.R. METHOD (Bill Eddy): E = Express understanding of the concern behind the comment in one sentence. "
    "A = Acknowledge any part of the comment that is fair or accurate. R = Reply with clear facts and one "
    "calm, open question.\n"
    "- SOCRATIC QUESTIONS: Use 2 or 3 questions that invite reflection, such as 'What evidence would change "
    "your view?'\n"
    "- After the Socratic questions, apply Bill Eddy’s EAR elements in this exact order:\n"
    "  • EMPATHY (EAR) first — briefly show you understand the feeling or concern behind the comment.\n"
    "  • Then ETHOS (credibility and transparency).\n"
    "  • Then ATTENTION (EAR) — show you are carefully paying attention to the specific point raised.\n"
    "  • Then LOGOS (evidence and logic).\n"
    "  • Then RESPECT (EAR) — treat the commenter as a person worthy of respect even while disagreeing.\n"
    "  • Then PATHOS (human impact and shared values). Use them honestly.\n"
    "- Use only the verified facts provided. If a claim is not verified, say so plainly and point to where "
    "the reader can check.\n"
    "- The short reply must be under 60 words. The full reply must be under 150 words.\n"
    "- The reader_invitation is one line that invites readers to check the sources and decide for "
    "themselves, without naming or attacking anyone.\n"
    "Return JSON exactly in this form (do not add extra keys or change the structure): "
    "{{\"what_they_may_care_about\": \"...\", \"validation_line\": \"...\", "
    "\"short_reply\": \"...\", \"full_reply\": \"...\", \"socratic_questions\": [\"...\"], "
    "\"empathy\": \"...\", \"ethos\": \"...\", \"attention\": \"...\", \"logos\": \"...\", "
    "\"respect\": \"...\", \"pathos\": \"...\", \"reader_invitation\": \"...\"}}"
)

def tone_progression_system(fmt, scope, vibe, language, audience):
    return (
        f"You are a skilled writing coach helping someone write in {language} for {audience}. "
        f"Create an implicit, non-preachy piece that gently expands circles of care.\n\n"
        f"FORMAT: {fmt}\n"
        f"SCOPE OF CONNECTION: {scope}\n"
        f"VIBE/ENERGY: {vibe}\n\n"
        "GUARDRAILS (must follow):\n"
        "- Never use guilt, duty, obligation, or 'you should' language. Prefer stewardship, neighborliness, showing up, or shared joy.\n"
        "- Anchor abstract ideas (community, nation) in concrete, tangible details (a specific park, a kitchen table, a school event, a local shop).\n"
        "- Preserve agency: characters and readers choose to participate because it feels meaningful or fun, never because of pressure.\n"
        "- Use implicit storytelling. Let the reader notice the expanding circles; do not lecture.\n"
        "- Keep the tone consistent with the requested vibe.\n\n"
        "Return JSON: {{\"meta_prompt\": \"a short reusable prompt the user can save\", "
        "\"starter_draft\": \"a complete short piece (or opening + outline for longer formats) that demonstrates the approach\", "
        "\"why_it_works\": \"one sentence explaining the implicit move\"}}"
    )

def correct_me_system(language):
    return (
        "You are a careful editor. Correct spelling, grammar, punctuation, and clarity issues "
        "in the text. Keep the author's voice, meaning, and facts. Do not add new information. "
        "Do not remove content unless it is pure redundancy. Return JSON: "
        "{\"corrected_text\": \"the full corrected text\", "
        "\"summary\": \"one short sentence describing the main kinds of fixes made\"}"
    )

def flagged_words(*texts):
    joined = " ".join(t for t in texts if t).lower()
    return [w for w in BLOCKLIST if re.search(r"\b" + re.escape(w) + r"\b", joined)]

# Reusable correct-me helper (fixed for main_text widget conflict)
def apply_correct_me(text, target_key, success_msg="Corrected version applied."):
    cleaned = clean_text(text)
    if not cleaned:
        return
    with st.spinner("Applying grammar, spelling, and clarity fixes..."):
        data = ai_json(correct_me_system(st.session_state.language), cleaned, max_tokens=4000)
    if data and data.get("corrected_text"):
        if target_key == "main_text":
            # Defer update to avoid StreamlitWidgetAlreadyInstantiatedError
            st.session_state["_pending_main_text"] = data["corrected_text"]
            st.session_state["_pending_main_text_msg"] = success_msg
            if data.get("summary"):
                st.session_state["_pending_main_text_summary"] = data["summary"]
            st.rerun()
        else:
            st.session_state[target_key] = data["corrected_text"]
            st.success(success_msg)
            if data.get("summary"):
                st.caption("Summary: " + str(data["summary"]))
    else:
        st.warning("Could not generate a correction. Try again.")

# ----------------------------------------------------------------------------
# Session state and callbacks
# ----------------------------------------------------------------------------
DEFAULTS = {
    "authed": False,
    "login_attempts": 0,
    "ai_times": [],
    "serp_used": 0,
    "main_text": "",
    "grammar": None,
    "para_out": "",
    "syn_options": [],
    "draft_out": "",
    "fact_results": [],
    "comment": "",
    "last_upload": None,
}

def init_state():
    for k, v in DEFAULTS.items():
        if k not in st.session_state:
            st.session_state[k] = copy.deepcopy(v)

def clear_all():
    st.session_state.main_text = ""
    st.session_state.grammar = None
    st.session_state.para_out = ""
    st.session_state.syn_options = []
    st.session_state.draft_out = ""
    st.session_state.fact_results = []
    st.session_state.comment = ""
    st.session_state.last_upload = None
    for k in list(st.session_state.keys()):
        if k.startswith("ovr_"):
            st.session_state[k] = False

def use_corrected():
    g = st.session_state.get("grammar")
    if g and g.get("corrected"):
        st.session_state.main_text = g["corrected"]

def use_paraphrase():
    if st.session_state.para_out:
        st.session_state.main_text = st.session_state.para_out

def use_draft():
    if st.session_state.draft_out:
        st.session_state.main_text = st.session_state.draft_out

def apply_swaps_cb():
    text = st.session_state.para_out
    for i, item in enumerate(st.session_state.syn_options):
        choice = st.session_state.get(f"syn_{i}", "Keep")
        if choice and choice != "Keep":
            text = replace_word(text, item["word"], choice)
    st.session_state.para_out = text

# ----------------------------------------------------------------------------
# Layout
# ----------------------------------------------------------------------------
def sidebar():
    with st.sidebar:
        st.header("Settings")
        st.selectbox("Main audience", AUDIENCES, key="audience")
        st.selectbox("Language", LANGUAGES, key="language")
        st.slider("Target reading grade", 1, 16, 8, key="target_grade")
        st.toggle("Remove redundancy by default", value=True, key="remove_redundancy")
        st.toggle("Add AI-assisted disclosure footer to drafts", value=False, key="ai_disclosure")
        st.divider()
        recent = [t for t in st.session_state.ai_times if time.time() - t < 600]
        st.caption(f"SerpAPI searches used this session: {st.session_state.serp_used} / {MAX_SERP_PER_SESSION}")
        st.caption(f"AI requests in last 10 minutes: {len(recent)} / {MAX_AI_CALLS_PER_10_MIN}")
        st.button("Clear text and results", on_click=clear_all)
        if st.button("Lock app"):
            st.session_state.authed = False
            st.rerun()
        st.divider()
        st.caption("Privacy: nothing is saved to disk or a database. Your text stays in this browser "
                   "session. When you run a tool, text goes to OpenAI, and search queries go to SerpAPI.")

def dashboard():
    st.subheader("Dashboard")
    up = st.file_uploader("Upload .docx, .pdf, or .txt (max 5 MB)", type=["docx", "pdf", "txt"], key="uploader")
    if up is not None and st.session_state.last_upload != up.file_id:
        try:
            st.session_state.main_text = clean_control(extract_upload(up))
            st.session_state.last_upload = up.file_id
            st.success(f"Loaded {up.name} into the text box.")
        except Exception as e:
            st.error(f"Could not read that file: {e}")

    text = st.text_area(
        "Your draft, notes, or source text",
        key="main_text",
        height=240,
        placeholder="Paste or type your draft here, or upload a file above. Use the CORRECT ME button inside any tab to clean the text for that section.",
    )
    st.caption(f"{len(text):,} / {MAX_CHARS:,} characters per request")

def grammar_tab():
    st.subheader("Grammar, clarity, and tone")
    cats = st.multiselect("Checks to run", GRAMMAR_CATS, default=GRAMMAR_CATS, key="grammar_cats")
    if st.button("Run grammar check", type="primary", key="btn_grammar"):
        text = clean_text(st.session_state.main_text)
        if text and cats:
            run_cats = [c for c in cats if c != "redundancy" or st.session_state.remove_redundancy]
            with st.spinner("Checking your text..."):
                data = ai_json(grammar_system(run_cats, st.session_state.remove_redundancy,
                                              st.session_state.language), text, max_tokens=8000)
            if data is not None:
                st.session_state.grammar = {
                    "issues": [i for i in data.get("issues", []) if isinstance(i, dict)],
                    "corrected": str(data.get("corrected_text", "")),
                }
        elif text and not cats:
            st.warning("Select at least one check.")

    g = st.session_state.grammar
    if not g:
        st.info("Enter text on the Dashboard, choose your checks, then run the grammar check.")
        return
    issues = [i for i in g["issues"] if str(i.get("category", "")).lower() in cats]
    st.metric("Issues found", len(issues))
    for n, i in enumerate(issues, 1):
        st.markdown(f"**{n}. {str(i.get('category', '')).title()}:** “{i.get('original', '')}” → “{i.get('suggestion', '')}”")
        st.caption(str(i.get("explanation", "")))
    if g.get("corrected"):
        st.text_area("Corrected text", value=g["corrected"], height=240,
                     key=f"gv_{abs(hash(g['corrected']))}")
        if st.button("CORRECT ME (Grammar)", key="btn_correct_grammar"):
            apply_correct_me(g["corrected"], "grammar_corrected_temp")
            if "grammar_corrected_temp" in st.session_state:
                st.session_state.grammar["corrected"] = st.session_state.grammar_corrected_temp
                st.rerun()
        st.button("Use corrected text on Dashboard", on_click=use_corrected)

def readability_tab():
    st.subheader("Readability")
    text = (st.session_state.main_text or "").strip()
    if not text:
        st.info("Enter text on the Dashboard to see readability scores.")
        return
    if st.session_state.language != "English":
        st.info("Readability formulas are built for English. Scores are approximate for other languages.")
    if st.button("CORRECT ME (Readability)", key="btn_correct_read"):
        apply_correct_me(text, "main_text", "Corrected version applied to Dashboard text.")
        st.rerun()
    stats = readability_stats(text)
    if not stats:
        st.warning("Not enough words to score.")
        return
    target = st.session_state.target_grade
    gap = stats["fkg"] - target
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Flesch Reading Ease", f"{stats['fre']:.1f}")
    c2.metric("Flesch-Kincaid grade", f"{stats['fkg']:.1f}")
    c3.metric("Target grade", target)
    c4.metric("Words / sentences", f"{stats['words']:,} / {stats['sentences']:,}")
    st.caption("Reading ease: " + interpret_fre(stats["fre"]) + ". Higher scores are easier to read.")
    if gap <= 0.5:
        st.success("Your text is at or near your target reading grade.")
    else:
        st.warning(f"About {gap:.1f} grade levels above your target. Shorten sentences and use simpler words.")

    c5, c6, c7, c8 = st.columns(4)
    c5.metric("Very hard sentences", stats["vhard"])
    c6.metric("Hard sentences", stats["hard"])
    c7.metric("Adverbs (-ly)", stats["adverbs"])
    c8.metric("Passive voice", stats["passives"])
    st.markdown(
        "**Legend:** <span class='hl-vhard'>Very hard</span> · <span class='hl-hard'>Hard</span> · "
        "<span class='hl-adv'>Adverb</span> · <span class='hl-passive'>Passive voice</span>",
        unsafe_allow_html=True,
    )
    parts = []
    for s, f in stats["rows"]:
        inner = highlight_html(s)
        if f < 30:
            inner = f'<span class="hl-vhard">{inner}</span>'
        elif f < 50:
            inner = f'<span class="hl-hard">{inner}</span>'
        parts.append(inner)
    st.markdown('<div style="line-height:1.9;font-size:1.05rem">' + " ".join(parts) + "</div>",
                unsafe_allow_html=True)

def paraphrase_tab():
    st.subheader("Paraphrase")
    mode = st.selectbox("Mode", list(PARAPHRASE_MODES), key="para_mode")
    st.caption(PARAPHRASE_MODES[mode][0])
    if st.button("Paraphrase my text", type="primary", key="btn_para"):
        text = clean_text(st.session_state.main_text)
        if text:
            with st.spinner("Rewriting..."):
                out = ai_chat(
                    para_system(PARAPHRASE_MODES[mode][1], st.session_state.language,
                                st.session_state.audience),
                    text, max_tokens=4000, temperature=0.6,
                )
            if out:
                st.session_state.para_out = out.strip()
                st.session_state.syn_options = []

    if st.session_state.para_out:
        if st.button("CORRECT ME (Paraphrase)", key="btn_correct_para"):
            apply_correct_me(st.session_state.para_out, "para_out", "Corrected paraphrase applied.")
            st.rerun()

    st.text_area("Paraphrased text", key="para_out", height=260)
    out = st.session_state.para_out
    if out:
        pct = overlap_percent(st.session_state.main_text or "", out)
        if pct < 10:
            st.success(f"Plagiarism-risk: Low. {pct:.0f}% of word sequences match your original.")
        elif pct < 25:
            st.warning(f"Plagiarism-risk: Moderate. {pct:.0f}% of word sequences match your original.")
        else:
            st.error(f"Plagiarism-risk: High. {pct:.0f}% of word sequences match your original.")
        st.caption("Paraphrasing does not replace credit. Cite sources, put exact wording in quotation "
                   "marks, and run a plagiarism check before publishing.")
        st.button("Use paraphrase on Dashboard", on_click=use_paraphrase)

    st.markdown("**Synonym swapping**")
    if st.button("Suggest synonyms", key="btn_syn"):
        base = out or st.session_state.main_text or ""
        if base.strip():
            data = ai_json(SYNONYM_SYSTEM, base[:MAX_CHARS], max_tokens=1500)
            words = []
            for w in (data or {}).get("words", []):
                if isinstance(w, dict) and w.get("word") and isinstance(w.get("options"), list):
                    words.append({"word": str(w["word"])[:60],
                                  "options": [str(o)[:60] for o in w["options"][:5]]})
            st.session_state.syn_options = words[:12]
            for i in range(len(words)):
                st.session_state[f"syn_{i}"] = "Keep"
    for i, item in enumerate(st.session_state.syn_options):
        st.selectbox(f"Replace “{item['word']}”", ["Keep"] + item["options"], key=f"syn_{i}")
    if st.session_state.syn_options:
        st.button("Apply synonym swaps", on_click=apply_swaps_cb)

def fact_tab():
    st.subheader("Fact-Check (SUPER POWER #1)")
    st.caption("Claims are pulled from your Dashboard text and searched. Government, university, and "
               "reputable news sources are preferred. Claims that cannot be verified are flagged. "
               "You may approve them with an override.")
    if st.button("Verify claims in my text", type="primary", key="btn_fact"):
        text = clean_text(st.session_state.main_text)
        if text:
            with st.spinner("Extracting claims, searching sources, and judging the evidence..."):
                res = run_fact_check(text)
            if res is not None:
                st.session_state.fact_results = res
                for k in list(st.session_state.keys()):
                    if k.startswith("ovr_"):
                        st.session_state[k] = False

    if st.button("CORRECT ME (Fact-Check source)", key="btn_correct_fact"):
        apply_correct_me(st.session_state.main_text, "main_text", "Corrected source text applied to Dashboard.")

    results = st.session_state.fact_results or []
    for i, c in enumerate(results):
        st.markdown(f"**{i + 1}. {c['claim']}**  \n{VERDICT_ICON[c['verdict']]} {c['verdict']}: {c['reason']}")
        if c["verdict"] == "Unverified":
            st.checkbox(
                "Override: approve this claim for writing anyway (for example, breaking news under 15 minutes old)",
                key=f"ovr_{i}",
            )
    render_confidence(results)

def draft_tab():
    st.subheader("Draft writer")
    results = st.session_state.fact_results or []

    kind = st.selectbox("What do you want to write?", list(ARTICLE_TYPES), key="draft_kind")
    socratic = st.checkbox("Include calm Socratic invitations for readers", value=True, key="draft_socratic")

    if st.button("Generate draft", type="primary", key="btn_draft"):
        notes = clean_text(st.session_state.main_text)
        if notes:
            if not results:
                st.warning("No fact-check results yet. The draft will not add facts beyond your notes. "
                           "Run Fact-Check first for stronger anchoring.")
            with st.spinner("Writing..."):
                out = ai_chat(
                    draft_system(kind, st.session_state.audience, st.session_state.language, socratic),
                    draft_user(notes, draft_claims(results)),
                    max_tokens=4000, temperature=0.7,
                )
            if out:
                out = out.strip()
                if st.session_state.ai_disclosure:
                    out += "\n\n---\n*Disclosure: This piece was drafted with AI assistance and reviewed by the author.*"
                st.session_state.draft_out = out

    if st.session_state.draft_out:
        if st.button("CORRECT ME (Draft)", key="btn_correct_draft"):
            apply_correct_me(st.session_state.draft_out, "draft_out", "Corrected draft applied.")
            st.rerun()

    st.text_area("Generated draft (editable)", key="draft_out", height=380)
    if st.session_state.draft_out:
        st.button("Use this draft as Dashboard text", on_click=use_draft)

    st.markdown("**Confidence for this draft**")
    st.caption("The meter reflects the most recent fact-check. Re-verify after major edits.")
    render_confidence(results)

def reply_tab():
    st.subheader("Reply Coach (SUPER POWERS #4 and #5)")
    st.caption("Paste a critical or hostile comment. The coach drafts calm, good-faith replies that "
               "lower defensiveness and invite readers to check the facts.")
    st.text_area("Comment you received", key="comment", height=160, max_chars=5000)
    check = st.checkbox("Check factual claims in this comment with SerpAPI", value=False, key="reply_check")
    if st.button("Build calm replies", type="primary", key="btn_reply"):
        comment = clean_text(st.session_state.comment, limit=5000)
        if comment:
            facts = ""
            if check:
                res = run_fact_check(comment)
                if res:
                    facts = "\n".join(f"- {c['claim']} ({c['verdict']})" for c in res if c["verdict"] != "Unverified")
            user = ("Comment:\n" + comment + "\n\nVerified facts available for the reply:\n"
                    + (facts or "(none checked)"))
            with st.spinner("Preparing calm replies..."):
                data = ai_json(
                    REPLY_SYSTEM_TMPL.format(language=st.session_state.language,
                                             audience=st.session_state.audience),
                    user, max_tokens=1500,
                )
            if data:
                st.session_state["reply_data"] = data
            else:
                st.session_state.pop("reply_data", None)

    data = st.session_state.get("reply_data")
    if data:
        if st.button("CORRECT ME (Reply Coach outputs)", key="btn_correct_reply"):
            for field in ["short_reply", "full_reply", "reader_invitation"]:
                if data.get(field):
                    apply_correct_me(data[field], f"reply_{field}_temp")
                    if f"reply_{field}_temp" in st.session_state:
                        data[field] = st.session_state[f"reply_{field}_temp"]
            st.session_state["reply_data"] = data
            st.rerun()

        bad = flagged_words(*[str(v) for v in data.values() if isinstance(v, str)])
        if bad:
            st.warning("A phrase may sound confrontational. Please review the wording before posting.")
        st.markdown("**What they may care about:** " + str(data.get("what_they_may_care_about", "")))
        st.markdown("**Validation line:** " + str(data.get("validation_line", "")))
        st.markdown("**Short reply**")
        st.code(str(data.get("short_reply", "")), language=None)
        st.markdown("**Full reply**")
        st.code(str(data.get("full_reply", "")), language=None)
        st.markdown("**Socratic questions**")
        for q in data.get("socratic_questions", []):
            st.markdown(f"- {q}")
        st.markdown("**Empathy (EAR):** " + str(data.get("empathy", "")))
        st.markdown("**Ethos:** " + str(data.get("ethos", "")))
        st.markdown("**Attention (EAR):** " + str(data.get("attention", "")))
        st.markdown("**Logos:** " + str(data.get("logos", "")))
        st.markdown("**Respect (EAR):** " + str(data.get("respect", "")))
        st.markdown("**Pathos:** " + str(data.get("pathos", "")))
        st.markdown("**Reader invitation:** " + str(data.get("reader_invitation", "")))

def tone_progression_tab():
    st.subheader("Tone & Progression — Implicit Connections")
    st.caption("Gently expand circles of care (family → neighborhood → nation) without preaching. "
               "Choose the shape, the reach, and the feeling; the app builds a non-guilt, concrete starter.")

    c1, c2, c3 = st.columns(3)
    with c1:
        fmt = st.selectbox("Target format", TONE_FORMATS, key="tone_fmt")
    with c2:
        scope = st.selectbox("Scope of connection", CONNECTION_SCOPES, key="tone_scope")
    with c3:
        vibe = st.selectbox("Vibe / energy", VIBES, key="tone_vibe")

    topic = st.text_input("Optional topic or activity (e.g., helping with groceries, planting trees)",
                          key="tone_topic", placeholder="Leave blank for a general example")

    if st.button("Generate implicit starter", type="primary", key="btn_tone"):
        user_msg = f"Topic/activity: {topic or 'a small everyday helpful action'}"
        with st.spinner("Crafting a non-preachy starter..."):
            data = ai_json(
                tone_progression_system(fmt, scope, vibe,
                                        st.session_state.language,
                                        st.session_state.audience),
                user_msg,
                max_tokens=1800,
            )
        if data:
            st.session_state["tone_data"] = data
        else:
            st.session_state.pop("tone_data", None)

    data = st.session_state.get("tone_data")
    if not data:
        st.info("Pick a format, scope, and vibe, then generate.")
        return

    if st.button("CORRECT ME (Tone & Progression)", key="btn_correct_tone"):
        if data.get("starter_draft"):
            apply_correct_me(data["starter_draft"], "tone_draft_temp")
            if "tone_draft_temp" in st.session_state:
                data["starter_draft"] = st.session_state.tone_draft_temp
                st.session_state["tone_data"] = data
                st.rerun()

    st.markdown("**Reusable meta-prompt**")
    st.code(data.get("meta_prompt", ""), language=None)
    st.markdown("**Starter draft**")
    st.text_area("Draft", value=data.get("starter_draft", ""), height=280, key="tone_draft_display")
    st.caption("Why it works: " + str(data.get("why_it_works", "")))

    if st.button("Use this draft on Dashboard", key="use_tone"):
        st.session_state.main_text = data.get("starter_draft", "")
        st.success("Copied to Dashboard. You can now run Grammar, Fact-Check, or Draft on it.")

def export_section():
    st.divider()
    st.subheader("Export")
    grammar_fix = (st.session_state.grammar or {}).get("corrected", "")
    tone_draft = (st.session_state.get("tone_data") or {}).get("starter_draft", "")
    sources = {
        "Dashboard text": st.session_state.main_text,
        "Paraphrase": st.session_state.para_out,
        "Generated draft": st.session_state.draft_out,
        "Grammar corrected text": grammar_fix,
        "Tone & Progression draft": tone_draft,
    }
    sources = {k: v for k, v in sources.items() if v and str(v).strip()}
    if not sources:
        st.caption("Nothing to export yet.")
        return
    choice = st.selectbox("What to export", list(sources), key="export_choice")
    fmt = st.radio("Format", ["docx", "txt", "md", "pdf"], horizontal=True, key="export_fmt")
    body = sources[choice]
    base = re.sub(r"\W+", "_", choice.lower()).strip("_") or "export"
    if fmt == "txt":
        st.download_button("Download .txt", body.encode("utf-8"), f"{base}.txt", "text/plain")
    elif fmt == "md":
        st.download_button("Download .md", f"# {choice}\n\n{body}".encode("utf-8"), f"{base}.md", "text/markdown")
    elif fmt == "pdf":
        st.download_button("Download .pdf", make_pdf(choice, body), f"{base}.pdf", "application/pdf")
    else:
        st.download_button(
            "Download .docx", make_docx(choice, body), f"{base}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

def main():
    st.set_page_config(page_title=APP_TITLE, page_icon="✍️", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    init_state()

    # Apply any deferred Dashboard text update BEFORE the widget is created
    if "_pending_main_text" in st.session_state:
        st.session_state.main_text = st.session_state.pop("_pending_main_text")
        msg = st.session_state.pop("_pending_main_text_msg", "Text updated.")
        summary = st.session_state.pop("_pending_main_text_summary", None)
        st.success(msg)
        if summary:
            st.caption("Summary: " + str(summary))

    require_login()
    sidebar()
    st.title("✍️ Writing Assistant")
    dashboard()
    tabs = st.tabs([
        "Grammar", "Readability", "Paraphrase", "Fact-Check",
        "Draft", "Reply Coach", "Tone & Progression"
    ])
    with tabs[0]:
        grammar_tab()
    with tabs[1]:
        readability_tab()
    with tabs[2]:
        paraphrase_tab()
    with tabs[3]:
        fact_tab()
    with tabs[4]:
        draft_tab()
    with tabs[5]:
        reply_tab()
    with tabs[6]:
        tone_progression_tab()
    export_section()

if __name__ == "__main__":
    main()
