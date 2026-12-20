import re
import io
import csv
from collections import Counter, defaultdict
from difflib import SequenceMatcher

import streamlit as st
import pandas as pd
import fitz
from docx import Document

st.set_page_config(page_title="ABHYAS | Your Exams. Decoded.", page_icon="📘", layout="wide")

# ---------- Styling ----------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=Manrope:wght@500;600;700;800&display=swap');
html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }
.stApp { background: #f6f8fc; }
.block-container { max-width: 1180px; padding-top: 2rem; padding-bottom: 3rem; }
.hero { background: linear-gradient(120deg,#101d3b,#233e73); color:white; padding:30px 34px; border-radius:22px; margin-bottom:22px; }
.brand { font-family:Manrope,sans-serif; font-size:34px; font-weight:800; letter-spacing:1px; }
.tagline { color:#cbd8f3; font-size:14px; margin-top:2px; }
.kicker { color:#91b7ff; font-weight:700; font-size:11px; letter-spacing:2px; text-transform:uppercase; }
.metric { background:white; border:1px solid #e7ebf3; border-radius:16px; padding:18px; }
.metric-label { color:#68748b; font-size:12px; font-weight:600; }
.metric-value { color:#172642; font-size:27px; font-weight:800; margin-top:3px; }
.section-title {font-family:Manrope,sans-serif;font-size:21px;font-weight:800;color:#172642;margin:22px 0 10px;}
.note {background:#eef4ff;border-left:4px solid #4779d0;padding:12px 15px;border-radius:8px;color:#31476c;font-size:13px;}
.small-muted {color:#718096;font-size:12px;}
div[data-testid="stFileUploader"] {background:white;border:1px dashed #b9c7dc;border-radius:14px;padding:10px;}
.stButton>button[kind="primary"] {background:#234b91;border:0;border-radius:10px;font-weight:700;}
</style>
""", unsafe_allow_html=True)

STOPWORDS = set("""the a an and or but if then than this that these those is are was were be been being to of in on for from by with about into over under as at it its their his her they them we you your our i he she which who what when where why how can could should would will may might must do does did have has had not no yes true false state explain describe give define mention name write answer choose select tick correct incorrect following each all any one two three marks question questions section part page figure table following based using use find calculate show prove hence therefore thus""".split())
DIRECTIVES = {"state","explain","describe","give","define","mention","name","write","answer","choose","select","calculate","find","show","prove","compare","differentiate","justify","discuss","list","identify","complete","fill","match","true","false"}


def extract_pdf(data):
    doc = fitz.open(stream=data, filetype="pdf")
    pages=[]
    for i, page in enumerate(doc):
        txt=page.get_text("text") or ""
        if txt.strip(): pages.append(f"\n[Page {i+1}]\n{txt}")
    return "\n".join(pages), len(doc)


def extract_docx(data):
    doc=Document(io.BytesIO(data))
    chunks=[p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            chunks.append(" | ".join(c.text.strip() for c in row.cells))
    return "\n".join(chunks)


def clean_text(text):
    text=text.replace("\r","\n").replace("\u00a0"," ")
    text=re.sub(r"[ \t]+"," ",text)
    text=re.sub(r"\n{3,}","\n\n",text)
    return text.strip()


def split_questions(text):
    lines=[re.sub(r"\s+"," ",x).strip() for x in text.splitlines()]
    lines=[x for x in lines if x]
    questions=[]
    current=[]
    starters=re.compile(r"^(?:(?:Q(?:uestion)?\s*)?\d{1,2}\s*[.)\]:-]|[a-h]\s*[.)])\s*", re.I)
    for line in lines:
        is_start=bool(starters.match(line)) or bool(re.match(r"^(?:\([a-h0-9ivx]+\))\s*",line,re.I))
        if is_start and current:
            q=" ".join(current).strip()
            if len(q)>18: questions.append(q)
            current=[line]
        elif is_start:
            current=[line]
        elif current:
            current.append(line)
        elif len(line)>35 and (line.endswith("?") or re.search(r"\b(explain|describe|calculate|why|what|how|define|state)\b",line,re.I)):
            questions.append(line)
    if current:
        q=" ".join(current).strip()
        if len(q)>18: questions.append(q)
    # If numbering did not work, use sentence-like units as a fallback.
    if len(questions)<3:
        fallback=re.split(r"(?<=[?.])\s+(?=[A-Z(])",clean_text(text))
        for s in fallback:
            s=s.strip()
            if len(s)>35 and ("?" in s or re.search(r"\b(explain|describe|calculate|why|what|how|define|state)\b",s,re.I)):
                questions.append(s)
    unique=[]; seen=set()
    for q in questions:
        norm=re.sub(r"\W+"," ",q.lower()).strip()
        if norm and norm not in seen:
            unique.append(q); seen.add(norm)
    return unique


def words(text):
    return re.findall(r"[A-Za-z][A-Za-z'-]{2,}",text.lower())


def make_topics(portion, questions):
    # User-provided portion headings are the primary topic source.
    headings=[]
    for line in portion.splitlines():
        s=line.strip(" \t-•*#0123456789.)")
        if 3 <= len(s) <= 90 and len(s.split()) <= 12:
            if s and not s.endswith(("?",",")):
                headings.append(s)
    # Keep unique headings in the order supplied.
    seen=set(); topics=[]
    for h in headings:
        k=h.lower()
        if k not in seen and len(words(h))>=1:
            topics.append(h); seen.add(k)
    # If no headings are given, infer recurring content words, not instruction verbs.
    if not topics:
        counts=Counter(w for q in questions for w in words(q) if w not in STOPWORDS and w not in DIRECTIVES and len(w)>3)
        topics=[w.title() for w,c in counts.most_common(12) if c>=2]
    return topics[:30]


def topic_match(topic, question):
    t=words(topic); q=words(question)
    if not t or not q: return 0
    qset=set(q); tset=set(t)
    direct=len(tset & qset)/max(1,len(tset))
    # Phrase match gives a little extra credit.
    phrase=1 if topic.lower() in question.lower() else 0
    return min(1, direct*.75 + phrase*.25)


def classify_directive(q):
    ql=q.lower()
    for d in sorted(DIRECTIVES,key=len,reverse=True):
        if re.search(r"\b"+re.escape(d)+r"\b",ql): return d.title()
    return "Short/structured response"


def similar_pairs(questions):
    pairs=[]
    for i in range(len(questions)):
        for j in range(i+1,len(questions)):
            a=re.sub(r"\W+"," ",questions[i].lower())
            b=re.sub(r"\W+"," ",questions[j].lower())
            score=SequenceMatcher(None,a,b).ratio()
            if score>=0.58:
                pairs.append((score,questions[i],questions[j]))
    return sorted(pairs,reverse=True)[:12]


def analyse(questions, topics, sources):
    rows=[]
    for topic in topics:
        hits=[q for q in questions if topic_match(topic,q)>=0.25]
        rows.append({"Topic / chapter":topic,"Matching questions":len(hits),"Priority":"High" if len(hits)>=4 else "Medium" if len(hits)>=2 else "Explore","Evidence":", ".join(sorted(set(sources))) if sources else "Pasted syllabus / extracted material"})
    rows.sort(key=lambda x:(x["Matching questions"],x["Topic / chapter"]),reverse=True)
    return rows


def generate_practice(topics, questions, count=10):
    output=[]
    templates=[
        "Define {topic} and explain its importance.",
        "Describe the main features or steps involved in {topic}.",
        "Explain {topic} with a suitable example.",
        "Differentiate between the key ideas related to {topic}.",
        "Answer a short application-based question on {topic}.",
    ]
    for idx,topic in enumerate(topics):
        output.append(templates[idx%len(templates)].format(topic=topic))
        if len(output)>=count: break
    # Reuse extracted question prompts as revision items after generated prompts.
    for q in questions:
        if len(output)>=count: break
        output.append("Revisit from uploaded material: "+q)
    return output

# ---------- Header ----------
st.markdown("""
<div class="hero">
  <div class="kicker">Your exam preparation workspace</div>
  <div class="brand">ABHYAS</div>
  <div class="tagline">Your Exams. Decoded.</div>
  <div style="margin-top:18px;max-width:720px;color:#e5edff;font-size:15px;line-height:1.6;">Turn your syllabus, worksheets and practice papers into a clearer revision plan. Start with what your school has shared — previous-year papers are optional.</div>
</div>
""",unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### 📘 ABHYAS")
    st.caption("Early access · Beta")
    board=st.selectbox("Board",["ICSE / CISCE","CBSE","State Board","Other / International"])
    state_board=st.text_input("State (if State Board)",placeholder="e.g. Maharashtra") if board=="State Board" else ""
    grade=st.selectbox("Class / Grade",[f"Class {i}" for i in range(6,13)]+["Other"])
    subject=st.text_input("Subject",placeholder="e.g. Mathematics")
    exam=st.selectbox("Exam type",["Unit test","Mid-term","Final examination","Pre-board","Other"])
    st.divider()
    st.caption("Your documents are processed for this session. This beta does not save uploaded files to a student account.")

st.markdown('<div class="section-title">1. Add your syllabus and study material</div>',unsafe_allow_html=True)
st.markdown('<div class="note">For the best results, paste your exact examination portion. You can also upload multiple text-based PDFs, DOCX or TXT files. Scanned/image-only PDFs are not supported in this first beta.</div>',unsafe_allow_html=True)
portion=st.text_area("Paste your examination portion / chapter list",height=130,placeholder="Example:\n1. Algebraic expressions\n2. Linear equations\n3. Coordinate geometry")
files=st.file_uploader("Upload school worksheets, practice papers, question banks or notes",type=["pdf","docx","txt"],accept_multiple_files=True)
extra=st.text_area("Optional: paste extra questions or notes",height=100,placeholder="Paste material shared by your school...")

run=st.button("Analyse my material",type="primary",use_container_width=True)

if run:
    if not subject.strip():
        st.error("Please enter a subject in the sidebar first.")
        st.stop()
    if not portion.strip() and not files and not extra.strip():
        st.error("Add at least your examination portion, a document, or some study material.")
        st.stop()
    extracted=[]; source_names=[]; extraction_notes=[]
    for f in files or []:
        try:
            raw=f.getvalue()
            if f.name.lower().endswith(".pdf"):
                txt,pages=extract_pdf(raw)
                if not txt.strip(): extraction_notes.append(f"{f.name}: no selectable text found. It may be scanned; OCR is not included in this beta.")
            elif f.name.lower().endswith(".docx"):
                txt=extract_docx(raw)
            else:
                txt=raw.decode("utf-8",errors="ignore")
            if txt.strip():
                extracted.append(txt); source_names.append(f.name)
        except Exception as e:
            extraction_notes.append(f"{f.name}: could not read this file ({e}).")
    if extra.strip(): extracted.append(extra); source_names.append("Pasted extra material")
    all_text="\n\n".join(extracted)
    questions=split_questions(all_text)
    topics=make_topics(portion,questions)
    if not topics:
        st.warning("I couldn't identify reliable topic headings. Add chapter names in the syllabus box for useful chapter priorities.")
        topics=["Topics need to be supplied in the examination portion"]
    results=analyse(questions,topics,source_names)
    st.session_state["abhyas_result"]={"board":board,"state":state_board,"grade":grade,"subject":subject,"exam":exam,"questions":questions,"topics":topics,"results":results,"sources":source_names,"notes":extraction_notes,"text":all_text}

if "abhyas_result" in st.session_state:
    r=st.session_state["abhyas_result"]
    st.markdown('<div class="section-title">2. Your analysis</div>',unsafe_allow_html=True)
    st.caption(f"{r['board']} {('· '+r['state']) if r['state'] else ''}  ·  {r['grade']}  ·  {r['subject']}  ·  {r['exam']}")
    c1,c2,c3=st.columns(3)
    with c1: st.markdown(f'<div class="metric"><div class="metric-label">Questions extracted</div><div class="metric-value">{len(r["questions"])}</div></div>',unsafe_allow_html=True)
    with c2: st.markdown(f'<div class="metric"><div class="metric-label">Topics identified</div><div class="metric-value">{len(r["topics"])}</div></div>',unsafe_allow_html=True)
    with c3: st.markdown(f'<div class="metric"><div class="metric-label">Sources read</div><div class="metric-value">{len(r["sources"])}</div></div>',unsafe_allow_html=True)

    st.markdown('<div class="section-title">Chapter and topic priorities</div>',unsafe_allow_html=True)
    st.dataframe(pd.DataFrame(r["results"]),use_container_width=True,hide_index=True)
    st.markdown('<div class="note">Priority is based on how often a topic matches the questions extracted from the material you supplied. It is not an exam probability, guarantee or prediction of what will appear.</div>',unsafe_allow_html=True)

    st.markdown('<div class="section-title">Question patterns</div>',unsafe_allow_html=True)
    if r["questions"]:
        qtypes=Counter(classify_directive(q) for q in r["questions"])
        st.write("**Question instructions detected**")
        st.dataframe(pd.DataFrame([{"Question instruction / type":k,"Count":v} for k,v in qtypes.most_common()]),use_container_width=True,hide_index=True)
        with st.expander(f"View extracted questions ({len(r['questions'])})"):
            for i,q in enumerate(r["questions"],1): st.markdown(f"**{i}.** {q}")
    else:
        st.info("No clearly numbered questions were extracted. Add a question paper or paste questions for question-level analysis.")

    st.markdown('<div class="section-title">Similar questions to revisit</div>',unsafe_allow_html=True)
    pairs=similar_pairs(r["questions"])
    if pairs:
        for score,a,b in pairs[:8]:
            with st.expander(f"Potentially similar · {round(score*100)}% text similarity"):
                st.write("**Question A:** "+a)
                st.write("**Question B:** "+b)
        st.caption("Text similarity is a rough matching signal. Different wording can hide the same concept, and similar wording can ask different things.")
    else: st.info("No strong text-similar pairs found in the uploaded questions.")

    st.markdown('<div class="section-title">Practice questions</div>',unsafe_allow_html=True)
    practice=generate_practice(r["topics"],r["questions"],10)
    st.caption("These are starter practice prompts based on the topics detected — not official or board-verified exam questions.")
    for i,q in enumerate(practice,1): st.markdown(f"**{i}.** {q}")

    report_lines=["ABHYAS — Your Exams. Decoded.",f"Board: {r['board']} {r['state']}",f"Grade: {r['grade']}",f"Subject: {r['subject']}",f"Exam: {r['exam']}","","TOPIC PRIORITIES"]
    report_lines += [f"- {x['Topic / chapter']}: {x['Priority']} (matched questions: {x['Matching questions']})" for x in r["results"]]
    report_lines += ["","PRACTICE QUESTIONS"]+[f"{i}. {q}" for i,q in enumerate(practice,1)]
    report="\n".join(report_lines)
    st.download_button("Download analysis summary (.txt)",data=report,file_name="abhyas_analysis.txt",mime="text/plain")
    if r["notes"]:
        st.warning("Some files need attention")
        for n in r["notes"]: st.write("- "+n)

st.divider()
st.markdown("<div style='text-align:center;color:#7b879b;font-size:12px;'>ABHYAS Beta · Your Exams. Decoded. · Analysis is based only on material supplied in this session.</div>",unsafe_allow_html=True)
