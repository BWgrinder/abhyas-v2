import io
import re
import json
from collections import Counter
from difflib import SequenceMatcher
from urllib.parse import quote_plus

import streamlit as st
import pandas as pd
import fitz
from docx import Document

st.set_page_config(page_title="ABHYAS | Your Exams. Decoded.", page_icon="📘", layout="wide", initial_sidebar_state="expanded")

# -------------------- Brand system --------------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=Manrope:wght@500;600;700;800&display=swap');
:root { --ink:#eaf0ff; --muted:#aab8d2; --panel:#111d34; --panel2:#172642; --line:#293a58; --blue:#4f8cff; --cyan:#62d4e8; }
html, body, [class*="css"] { font-family:'DM Sans',sans-serif; }
.stApp { background: radial-gradient(ellipse at 10% 0%, #1a3156 0%, #0a1222 42%, #080e1a 100%); color:var(--ink); }
.block-container { max-width:1280px; padding-top:1.6rem; padding-bottom:3rem; }
[data-testid="stSidebar"] { background:#0c172a; border-right:1px solid #243552; }
[data-testid="stSidebar"] * { color:#eaf0ff; }
.hero { background:linear-gradient(120deg,#14294b 0%,#1c4275 58%,#126078 100%); border:1px solid #42638c; border-radius:24px; padding:30px 34px; margin-bottom:22px; box-shadow:0 18px 50px #0005; }
.kicker { color:#9bdcf2; font-size:11px; letter-spacing:2.4px; font-weight:800; text-transform:uppercase; }
.brand { font-family:Manrope,sans-serif; font-size:38px; line-height:1.15; font-weight:800; letter-spacing:1.5px; color:white; margin-top:7px; }
.tagline { color:#d1e4ff; font-size:15px; margin-top:4px; }
.hero-copy { color:#e4edff; font-size:14px; line-height:1.65; margin-top:18px; max-width:780px; }
.section-head { font-family:Manrope,sans-serif; font-size:21px; font-weight:800; color:#f1f5ff; margin:24px 0 10px; }
.subtle { color:#aab8d2; font-size:12px; }
.panel { background:linear-gradient(145deg,#13223b,#101b30); border:1px solid #293d5d; border-radius:17px; padding:17px 19px; }
.metric { background:linear-gradient(145deg,#172b4a,#12223a); border:1px solid #2a4265; border-radius:16px; padding:17px 18px; min-height:92px; }
.metric-label { color:#aebed8; font-size:12px; font-weight:600; }
.metric-value { color:#fff; font-family:Manrope,sans-serif; font-size:29px; font-weight:800; margin-top:4px; }
.note { background:#122744; border:1px solid #31547f; border-left:4px solid #4f8cff; padding:12px 15px; border-radius:10px; color:#d7e6ff; font-size:13px; }
div[data-testid="stFileUploader"] { background:#111f36; border:1px dashed #47658c; border-radius:14px; padding:10px; }
.stButton>button[kind="primary"] { background:linear-gradient(90deg,#3478ed,#1b9ac1); border:0; border-radius:11px; color:white; font-weight:800; min-height:44px; }
.stButton>button { border-radius:10px; }
.stTextInput input, .stTextArea textarea, .stSelectbox div[data-baseweb="select"] { background:#111f36 !important; color:#eef4ff !important; border-color:#334b6c !important; }
[data-testid="stDataFrame"] { border:1px solid #2b3e5e; border-radius:12px; overflow:hidden; }
hr { border-color:#293a58; }
[data-testid="stExpander"] { background:#111f36; border:1px solid #2a3d5d; border-radius:12px; }
footer {visibility:hidden;}
</style>
""", unsafe_allow_html=True)

STOPWORDS = set("""the a an and or but if then than this that these those is are was were be been being to of in on for from by with about into over under as at it its their his her they them we you your our i he she which who what when where why can could should would will may might must do does did have has had not no yes true false state explain describe give define mention name write answer choose select tick correct incorrect following each all any one two three marks question questions section part page figure table based using use find calculate show prove hence therefore thus""".split())
DIRECTIVES = {"state","explain","describe","give","define","mention","name","write","answer","choose","select","calculate","find","show","prove","compare","differentiate","justify","discuss","list","identify","complete","fill","match","true","false"}

# -------------------- Document processing --------------------
def clean_text(text):
    text = (text or "").replace("\r", "\n").replace("\u00a0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()

def extract_pdf(data):
    doc = fitz.open(stream=data, filetype="pdf")
    chunks = []
    for i, page in enumerate(doc):
        body = page.get_text("text") or ""
        if body.strip(): chunks.append(f"\n[Page {i+1}]\n{body}")
    return clean_text("\n".join(chunks)), len(doc)

def extract_docx(data):
    doc = Document(io.BytesIO(data))
    chunks = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            chunks.append(" | ".join(c.text.strip() for c in row.cells))
    return clean_text("\n".join(chunks))

def extract_uploads(files):
    texts, names, notes = [], [], []
    for f in files or []:
        try:
            raw = f.getvalue()
            low = f.name.lower()
            if low.endswith(".pdf"):
                txt, _ = extract_pdf(raw)
                if not txt:
                    notes.append(f"{f.name}: no selectable text found. This may be a scanned PDF; OCR is not enabled yet.")
            elif low.endswith(".docx"):
                txt = extract_docx(raw)
            else:
                txt = raw.decode("utf-8", errors="ignore")
            if txt.strip():
                texts.append(txt); names.append(f.name)
        except Exception as exc:
            notes.append(f"{f.name}: could not read this file ({type(exc).__name__}).")
    return texts, names, notes

def split_questions(text):
    lines = [re.sub(r"\s+", " ", x).strip() for x in (text or "").splitlines()]
    lines = [x for x in lines if x]
    starts = re.compile(r"^(?:(?:Q(?:uestion)?\s*)?\d{1,2}\s*[.)\]:-]|[a-h]\s*[.)])\s*", re.I)
    found, current = [], []
    for line in lines:
        is_start = bool(starts.match(line)) or bool(re.match(r"^\([a-h0-9ivx]+\)\s*", line, re.I))
        if is_start:
            if current:
                q = " ".join(current).strip()
                if len(q) > 22: found.append(q)
            current = [line]
        elif current:
            current.append(line)
        elif len(line) > 35 and (line.endswith("?") or re.search(r"\b(explain|describe|calculate|why|what|how|define|state|prove|compare)\b", line, re.I)):
            found.append(line)
    if current:
        q = " ".join(current).strip()
        if len(q) > 22: found.append(q)
    if len(found) < 2:
        for s in re.split(r"(?<=[?.])\s+(?=[A-Z(])", clean_text(text)):
            s = s.strip()
            if len(s) > 35 and ("?" in s or re.search(r"\b(explain|describe|calculate|why|what|how|define|state|prove|compare)\b", s, re.I)):
                found.append(s)
    unique, seen = [], set()
    for q in found:
        norm = re.sub(r"\W+", " ", q.lower()).strip()
        if norm and norm not in seen:
            unique.append(q); seen.add(norm)
    return unique[:250]

def tokens(text):
    return [w for w in re.findall(r"[A-Za-z][A-Za-z'-]{2,}", (text or "").lower()) if w not in STOPWORDS and w not in DIRECTIVES]

def infer_topics(portion, questions):
    topics, seen = [], set()
    for line in (portion or "").splitlines():
        h = line.strip(" \t-•*#0123456789.)\t")
        h = re.sub(r"^(chapter|unit|lesson)\s*\d*[:.-]?\s*", "", h, flags=re.I).strip()
        if 2 <= len(h) <= 100 and len(h.split()) <= 14 and not h.endswith("?"):
            k = h.casefold()
            if k not in seen and tokens(h): topics.append(h); seen.add(k)
    if not topics:
        counts = Counter(tokens(q) for q in [])
        flat = Counter(w for q in questions for w in tokens(q))
        topics = [w.title() for w, n in flat.most_common(15) if n >= 2]
    return topics[:40]

def topic_question_hits(topic, questions):
    tw = set(tokens(topic))
    if not tw: return []
    hits = []
    for q in questions:
        qw = set(tokens(q))
        overlap = len(tw & qw) / max(1, len(tw))
        if overlap >= (0.5 if len(tw) > 1 else 0.25): hits.append(q)
    return hits

def priority_rows(topics, questions, portion):
    raw = []
    for topic in topics:
        hits = topic_question_hits(topic, questions)
        # This is a relative evidence index, not an exam probability.
        heading_bonus = 1.0 if topic.lower() in (portion or "").lower() else 0.0
        evidence = len(hits) + heading_bonus
        raw.append({"Topic / chapter": topic, "Matched source questions": len(hits), "Evidence score": evidence, "Evidence examples": hits[:3]})
    maximum = max((x["Evidence score"] for x in raw), default=0)
    for row in raw:
        row["Priority score"] = round(100 * row["Evidence score"] / maximum) if maximum else None
        row["Evidence strength"] = "Strong" if row["Matched source questions"] >= 3 else "Some" if row["Matched source questions"] else "Syllabus only"
    raw.sort(key=lambda x: (x["Priority score"] if x["Priority score"] is not None else -1, x["Topic / chapter"]), reverse=True)
    return raw

def similarity(a, b):
    aa, bb = re.sub(r"\W+", " ", a.lower()).strip(), re.sub(r"\W+", " ", b.lower()).strip()
    ta, tb = set(tokens(a)), set(tokens(b))
    jaccard = len(ta & tb) / max(1, len(ta | tb))
    seq = SequenceMatcher(None, aa, bb).ratio()
    return 0.55 * seq + 0.45 * jaccard

def similar_pairs(questions, threshold=0.28):
    pairs = []
    for i in range(len(questions)):
        for j in range(i + 1, len(questions)):
            score = similarity(questions[i], questions[j])
            if score >= threshold:
                pairs.append((score, questions[i], questions[j]))
    return sorted(pairs, key=lambda x: x[0], reverse=True)[:20]

# -------------------- Optional AI + web research --------------------
def get_api_key():
    try:
        return st.secrets.get("OPENAI_API_KEY", "")
    except Exception:
        return ""

def ai_response(prompt, use_web=False, max_output=1800):
    key = get_api_key()
    if not key:
        return None, "AI is not configured. Add an API key in Streamlit Secrets to enable generated questions and in-app web research."
    try:
        from openai import OpenAI
        client = OpenAI(api_key=key)
        model = st.secrets.get("OPENAI_MODEL", "gpt-6-luna")
        kwargs = {"model": model, "input": prompt, "max_output_tokens": max_output}
        if use_web:
            kwargs["tools"] = [{"type": "web_search"}]
        response = client.responses.create(**kwargs)
        return response.output_text, None
    except Exception as exc:
        return None, f"AI request failed ({type(exc).__name__}). Check the API key, model access and usage limits in Streamlit Secrets."

def make_research_prompt(board, state, grade, subject, exam, topics):
    board_text = f"{board} {state}".strip()
    topic_text = ", ".join(topics[:15]) if topics else "the prescribed curriculum for this class and subject"
    return f"""Research the current official curriculum and assessment resources for {board_text}, {grade}, {subject}, exam type {exam}. Focus on these supplied syllabus topics: {topic_text}. Search the web. Prioritise official board websites, official curriculum/syllabus documents, official sample papers and marking schemes. Do not invent a syllabus or claim that any question will appear. Return: (1) verified curriculum/assessment findings with academic year if available, (2) topic-specific concepts and common assessment formats, (3) 5-8 high-value practice-question ideas aligned to the syllabus, (4) source titles and direct URLs. Clearly mark anything you cannot verify. Keep it concise and student-friendly."""

def make_question_prompt(board, state, grade, subject, exam, portion, questions, topics, count, mode):
    board_text = f"{board} ({state})" if state else board
    source_questions = "\n".join(f"- {q}" for q in questions[:25]) or "No source questions were uploaded. Use only the supplied portion and standard curriculum-level knowledge."
    return f"""You are the question setter for ABHYAS, a careful school-exam practice assistant. Create {count} {mode} for {board_text}, {grade}, subject {subject}, exam type {exam}. Syllabus/portion: {portion[:5000] or 'Not supplied'}. Topics: {', '.join(topics[:25])}. Source questions for style and concepts:\n{source_questions}\nRequirements: match the stated grade and board; stay strictly within supplied topics; use a varied mix of recall, understanding, application and higher-order reasoning; make every question self-contained and answerable; avoid duplicates; do not claim these are predicted exam questions. For each question include: Question, Topic, Skill tested, Difficulty (Easy/Moderate/Challenging), Why it is worth practising, and a concise answer outline or marking points. For similar-question practice, create new questions testing the same concept/skill as the source material, not mere paraphrases. If the source material is insufficient to create a valid question, say so rather than inventing facts."""

# -------------------- Layout --------------------
with st.sidebar:
    st.markdown("## 📘 ABHYAS")
    st.caption("YOUR EXAMS. DECODED. · BETA")
    st.markdown("---")
    board = st.selectbox("Education board", ["ICSE / CISCE", "CBSE", "State Board", "Other / International"])
    state_board = st.text_input("State / region", placeholder="e.g. Maharashtra") if board == "State Board" else ""
    grade = st.selectbox("Class / grade", [f"Class {i}" for i in range(5, 13)] + ["Other"])
    subject = st.text_input("Subject", placeholder="e.g. Mathematics")
    exam = st.selectbox("Assessment", ["Unit test", "Mid-term", "Final examination", "Pre-board", "Other"])
    st.markdown("---")
    st.caption("Files are processed for this session. This beta does not create student accounts or permanently store uploaded school documents.")

st.markdown("""
<div class="hero">
 <div class="kicker">A smarter way to prepare</div>
 <div class="brand">ABHYAS</div>
 <div class="tagline">Your Exams. Decoded.</div>
 <div class="hero-copy">Turn your examination portion, worksheets and question banks into an evidence-led revision plan. Get topic priorities, question-pattern insights and targeted practice — previous-year papers are optional.</div>
</div>
""", unsafe_allow_html=True)

st.markdown('<div class="section-head">01 · Build your study brief</div>', unsafe_allow_html=True)
st.markdown('<div class="note">Start with your exact syllabus or examination portion. You can add multiple PDFs, DOCX or TXT files. Text-based PDFs are supported; scanned/image-only PDFs need OCR, which is not included yet.</div>', unsafe_allow_html=True)
with st.container():
    portion = st.text_area("Examination portion / chapter list", height=125, placeholder="Paste the exact topics or chapters your teacher has assigned.\nExample:\n1. Linear equations\n2. Coordinate geometry\n3. Circles")
    uploads = st.file_uploader("Add school material (multiple files supported)", type=["pdf", "docx", "txt"], accept_multiple_files=True, help="Practice papers, worksheets, revision sheets, question banks and notes.")
    extra = st.text_area("Additional pasted questions or notes (optional)", height=90, placeholder="Paste material shared by your school...")
    analyse_clicked = st.button("Analyse my syllabus and material →", type="primary", use_container_width=True)

if analyse_clicked:
    if not subject.strip():
        st.error("Enter a subject in the sidebar first.")
        st.stop()
    if not portion.strip() and not uploads and not extra.strip():
        st.error("Add an examination portion, a document or pasted school material to analyse.")
        st.stop()
    with st.spinner("Reading your material and mapping topics…"):
        extracted, names, notes = extract_uploads(uploads)
        if extra.strip(): extracted.append(extra); names.append("Pasted extra material")
        all_text = "\n\n".join(extracted)
        questions = split_questions(all_text)
        topics = infer_topics(portion, questions)
        if not topics:
            st.session_state.pop("abhyas_result", None)
            st.warning("I couldn't identify topic headings. Add chapter/topic names to the portion box for reliable priorities.")
            st.stop()
        results = priority_rows(topics, questions, portion)
        st.session_state["abhyas_result"] = {"board":board,"state":state_board,"grade":grade,"subject":subject,"exam":exam,"portion":portion,"questions":questions,"topics":topics,"results":results,"sources":names,"notes":notes,"text":all_text}

if "abhyas_result" in st.session_state:
    r = st.session_state["abhyas_result"]
    st.markdown('<div class="section-head">02 · Your analysis</div>', unsafe_allow_html=True)
    st.caption(f"{r['board']} {('· ' + r['state']) if r['state'] else ''}  ·  {r['grade']}  ·  {r['subject']}  ·  {r['exam']}")
    c1,c2,c3 = st.columns(3)
    for col, label, value in [(c1,"Questions extracted",len(r['questions'])),(c2,"Topics mapped",len(r['topics'])),(c3,"Files / sources read",len(r['sources']))]:
        with col: st.markdown(f'<div class="metric"><div class="metric-label">{label}</div><div class="metric-value">{value}</div></div>',unsafe_allow_html=True)

    st.markdown('<div class="section-head">03 · Topic priority index</div>', unsafe_allow_html=True)
    st.markdown('<div class="note">Priority % is a relative evidence score based on how strongly each topic is represented in the material you supplied. It is NOT the probability that a topic will appear in your exam. If you upload more relevant material, the scores may change.</div>', unsafe_allow_html=True)
    for item in r["results"]:
        score = item["Priority score"]
        if score is None:
            st.write(f"**{item['Topic / chapter']}** — Not enough question evidence yet")
        else:
            st.markdown(f"**{item['Topic / chapter']}** · **{score}%** · {item['Evidence strength']} evidence")
            st.progress(score / 100)
            st.caption(f"Matched {item['Matched source questions']} source question(s).")
    with st.expander("How are these percentages calculated?"):
        st.write("For this beta, each topic gets one point for each matching extracted question plus a small syllabus-presence marker. Scores are scaled so the strongest-supported topic is 100. This is a comparison of evidence inside your uploaded material, not a statistical exam forecast.")

    st.markdown('<div class="section-head">04 · Similar questions to revisit</div>', unsafe_allow_html=True)
    pairs = similar_pairs(r["questions"], threshold=0.25)
    if pairs:
        for score,a,b in pairs[:10]:
            with st.expander(f"Text-pattern match · {round(score*100)}%"):
                st.markdown("**Question A**")
                st.write(a)
                st.markdown("**Question B**")
                st.write(b)
                st.caption("This score measures wording overlap, not proof that both questions test the same concept. Check the topic before treating them as duplicates.")
    else:
        st.info("No sufficiently similar question pairs were found in the material. Upload another worksheet or question paper to compare more questions.")

    st.markdown('<div class="section-head">05 · Generate targeted practice</div>', unsafe_allow_html=True)
    ai_ready = bool(get_api_key())
    if not ai_ready:
        st.warning("AI question generation and live web research need an API key. The app will not pretend that generic templates are board-specific questions. Configure OPENAI_API_KEY in Streamlit Secrets to enable these features.")
    tab1, tab2, tab3 = st.tabs(["Practice questions", "Similar questions to practise", "Research the syllabus online"])
    with tab1:
        count = st.slider("Number of practice questions", 5, 15, 8, key="practice_count")
        if st.button("Generate practice questions", type="primary", key="gen_practice", disabled=not ai_ready):
            prompt = make_question_prompt(r['board'],r['state'],r['grade'],r['subject'],r['exam'],r['portion'],r['questions'],r['topics'],count,"high-value syllabus-aligned practice questions")
            with st.spinner("Creating questions aligned to your syllabus…"):
                result, err = ai_response(prompt, use_web=False, max_output=3500)
            if err: st.error(err)
            else: st.session_state["abhyas_practice"] = result
        if st.session_state.get("abhyas_practice"):
            st.markdown(st.session_state["abhyas_practice"])
            st.download_button("Download practice set", st.session_state["abhyas_practice"], file_name="abhyas_practice_questions.md", mime="text/markdown")
    with tab2:
        count2 = st.slider("Number of similar practice questions", 3, 10, 5, key="similar_count")
        if not r["questions"]:
            st.info("Upload or paste at least one question so ABHYAS can create concept-preserving variations.")
        elif st.button("Generate similar questions", type="primary", key="gen_similar", disabled=not ai_ready):
            prompt = make_question_prompt(r['board'],r['state'],r['grade'],r['subject'],r['exam'],r['portion'],r['questions'],r['topics'],count2,"new similar questions that test the same underlying concepts and skills as the uploaded questions")
            with st.spinner("Building new questions from the concepts in your material…"):
                result, err = ai_response(prompt, use_web=False, max_output=3000)
            if err: st.error(err)
            else: st.session_state["abhyas_similar_practice"] = result
        if st.session_state.get("abhyas_similar_practice"):
            st.markdown(st.session_state["abhyas_similar_practice"])
            st.download_button("Download similar practice set", st.session_state["abhyas_similar_practice"], file_name="abhyas_similar_practice.md", mime="text/markdown")
    with tab3:
        st.write("Research official board syllabuses, sample papers and marking schemes. ABHYAS prioritises official sources and labels anything it cannot verify.")
        if st.button("Research my board, grade and topics", type="primary", key="web_research", disabled=not ai_ready):
            prompt = make_research_prompt(r['board'],r['state'],r['grade'],r['subject'],r['exam'],r['topics'])
            with st.spinner("Searching for curriculum and assessment sources…"):
                result, err = ai_response(prompt, use_web=True, max_output=3000)
            if err: st.error(err)
            else: st.session_state["abhyas_research"] = result
        if st.session_state.get("abhyas_research"):
            st.markdown(st.session_state["abhyas_research"])
            st.download_button("Download research notes", st.session_state["abhyas_research"], file_name="abhyas_curriculum_research.md", mime="text/markdown")
        search_query = f"{r['board']} {r['state']} {r['grade']} {r['subject']} official syllabus sample paper"
        st.markdown(f"[Open a web search for official syllabus resources ↗](https://www.google.com/search?q={quote_plus(search_query)})")

    st.markdown('<div class="section-head">06 · Extracted source questions</div>', unsafe_allow_html=True)
    if r["questions"]:
        with st.expander(f"Review extracted questions ({len(r['questions'])})"):
            for i,q in enumerate(r["questions"],1): st.markdown(f"**{i}.** {q}")
    else:
        st.info("No numbered questions were extracted. You can still use syllabus topics, but question-pattern analysis requires source questions.")
    if r["notes"]:
        st.warning("Some uploads need attention")
        for note in r["notes"]: st.write("- " + note)

    summary = ["ABHYAS — Your Exams. Decoded.", f"Board: {r['board']} {r['state']}", f"Grade: {r['grade']}", f"Subject: {r['subject']}", f"Assessment: {r['exam']}", "", "TOPIC PRIORITY INDEX"]
    summary += [f"- {x['Topic / chapter']}: {x['Priority score']}% relative evidence score; matched questions: {x['Matched source questions']}" for x in r['results']]
    summary += ["", "SOURCE QUESTIONS"] + [f"{i}. {q}" for i,q in enumerate(r['questions'],1)]
    st.download_button("Download analysis report (.txt)", "\n".join(summary), file_name="abhyas_analysis_report.txt", mime="text/plain")

st.markdown("---")
st.markdown('<div style="text-align:center;color:#8294b2;font-size:12px;">ABHYAS BETA · Your Exams. Decoded. · Verify all research against your school and official board instructions.</div>', unsafe_allow_html=True)
