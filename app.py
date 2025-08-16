
import os
import re
import smtplib
from email.mime.text import MIMEText
from typing import List, Dict

import streamlit as st
from docx import Document  # NEW import for Word files
from io import BytesIO

# ----------------------
# Utility functions
# ----------------------
STOPWORDS = set(
    '''a about above after again against all am an and any are aren't as at be because been before
    being below between both but by can't cannot could couldn't did didn't do does doesn't doing don't
    down during each few for from further had hadn't has hasn't have haven't having he he'd he'll he's
    her here here's hers herself him himself his how how's i i'd i'll i'm i've if in into is isn't it it's
    its itself let's me more most mustn't my myself no nor not of off on once only or other ought our ours
    ourselves out over own same shan't she she'd she'll she's should shouldn't so some such than that that's
    the their theirs them themselves then there there's these they they'd they'll they're they've this those
    through to too under until up very was wasn't we we'd we'll we're we've were weren't what what's when when's
    where where's which while who who's whom why why's with won't would wouldn't you you'd you'll you're you've your yours yourself yourselves'''.split()
)

SENTENCE_SPLIT_RE = re.compile(r"(?<=[.!?])\s+")
WORD_RE = re.compile(r"[A-Za-z']+")


def split_sentences(text: str) -> List[str]:
    text = text.strip().replace("\n", " ")
    if not text:
        return []
    return [s.strip() for s in SENTENCE_SPLIT_RE.split(text) if s.strip()]


def word_frequencies(text: str) -> Dict[str, int]:
    freqs = {}
    for w in WORD_RE.findall(text.lower()):
        if w in STOPWORDS:
            continue
        freqs[w] = freqs.get(w, 0) + 1
    return freqs


def score_sentences(sentences: List[str], freqs: Dict[str, int]) -> List[float]:
    scores = []
    if not freqs:
        return [0.0] * len(sentences)
    max_freq = max(freqs.values())
    for s in sentences:
        words = [w for w in WORD_RE.findall(s.lower()) if w not in STOPWORDS]
        score = sum(freqs.get(w, 0) for w in words)
        # Normalize by sentence length and max word freq
        score = (score / (len(words) + 1e-9)) / (max_freq or 1)
        scores.append(score)
    return scores


def detect_action_items(sentences: List[str]) -> List[str]:
    patterns = [
        r"\bwill\b", r"\bshall\b", r"\bto\s+do\b", r"\bETA\b", r"\bdeadline\b",
        r"^(assign|create|prepare|send|review|update|schedule|follow|deploy|fix|investigate|draft|share)\b",
    ]
    compiled = [re.compile(p, flags=re.IGNORECASE) for p in patterns]
    items = []
    for s in sentences:
        if any(p.search(s.strip()) for p in compiled):
            items.append(s.strip())
    return items


def detect_decisions(sentences: List[str]) -> List[str]:
    patterns = [r"\bdecided\b", r"\bconcluded\b", r"\bagreed\b", r"\bapproved\b", r"\bchoice\b", r"\bopted\b"]
    compiled = [re.compile(p, flags=re.IGNORECASE) for p in patterns]
    return [s.strip() for s in sentences if any(p.search(s) for p in compiled)]


def detect_risks(sentences: List[str]) -> List[str]:
    patterns = [r"\brisks?\b", r"\bblockers?\b", r"\bconcern(s)?\b", r"\bdelay\b", r"\bissue\b", r"\bproblem\b"]
    compiled = [re.compile(p, flags=re.IGNORECASE) for p in patterns]
    return [s.strip() for s in sentences if any(p.search(s) for p in compiled)]


def structured_summarize(text: str, instruction: str, bullet_count: int = 6) -> Dict[str, List[str]]:
    sentences = split_sentences(text)
    freqs = word_frequencies(text)
    scores = score_sentences(sentences, freqs)

    # Top N sentences for main summary
    idx_sorted = sorted(range(len(sentences)), key=lambda i: scores[i], reverse=True)
    top_idx = sorted(idx_sorted[:bullet_count])  # keep original order
    bullets = [sentences[i] for i in top_idx]

    action_items = detect_action_items(sentences)
    decisions = detect_decisions(sentences)
    risks = detect_risks(sentences)

    # Lightweight prompt adherence: if instruction mentions "action", prefer action items
    if instruction and re.search(r"action|todo|to-do|tasks?", instruction, re.IGNORECASE):
        bullets = action_items[:bullet_count] or bullets

    return {
        "Key Points": bullets,
        "Action Items": action_items,
        "Decisions": decisions,
        "Risks/Blockers": risks,
    }


def make_markdown(summary: Dict[str, List[str]]) -> str:
    parts = ["# Meeting Summary\n"]
    for section, items in summary.items():
        parts.append(f"## {section}\n")
        if items:
            for s in items:
                parts.append(f"- {s}")
        else:
            parts.append("- (none)")
        parts.append("")
    return "\n".join(parts)


def send_email(smtp_host: str, smtp_port: int, username: str, password: str, use_tls: bool,
               sender: str, recipients: List[str], subject: str, body: str) -> str:
    msg = MIMEText(body, _charset="utf-8")
    msg['Subject'] = subject
    msg['From'] = sender
    msg['To'] = ", ".join(recipients)

    with smtplib.SMTP(smtp_host, smtp_port, timeout=20) as server:
        if use_tls:
            server.starttls()
        if username and password:
            server.login(username, password)
        server.sendmail(sender, recipients, msg.as_string())
    return "Email sent successfully."


# ----------------------
# Streamlit App
# ----------------------
st.set_page_config(page_title="AI Meeting Summarizer", page_icon="📝", layout="centered")
st.title("📝 AI Meeting Notes Summarizer & Sharer")

with st.sidebar:
    st.header("Options")
    default_bullets = st.slider("Bullet points", min_value=3, max_value=15, value=6, step=1)
    st.markdown("""
**Instructions**
- Upload a text transcript (TXT/MD/DOCX)
- Add a custom instruction (e.g., *Summarize for executives* or *Highlight only action items*)
- Click **Generate Summary**
- Edit the result and **Send Email** if needed
""")

# Input Area
uploaded = st.file_uploader("Upload transcript (TXT/MD/DOCX)", type=["txt", "md", "docx"]) 
text_input = st.text_area("Or paste transcript text here", height=160)
custom_instruction = st.text_input("Custom instruction/prompt", placeholder="e.g., Summarize in bullet points for executives")

raw_text = ""
if uploaded is not None:
    try:
        if uploaded.name.endswith(".docx"):   # If DOCX
            doc = Document(uploaded)
            raw_text = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
        else:  # TXT or MD
            raw_text = uploaded.read().decode("utf-8", errors="ignore")
    except Exception:
        st.error("Could not read the uploaded file. Ensure it's UTF-8 encoded or a valid DOCX file.")

if not raw_text and text_input:
    raw_text = text_input

if 'summary_md' not in st.session_state:
    st.session_state.summary_md = ""

col1, col2 = st.columns(2)
with col1:
    gen = st.button("Generate Summary", type="primary")
with col2:
    clear = st.button("Clear")

if clear:
    st.session_state.summary_md = ""

if gen:
    if not raw_text.strip():
        st.warning("Please provide a transcript via upload or paste.")
    else:
        with st.spinner("Summarizing..."):
            summary = structured_summarize(raw_text, custom_instruction, default_bullets)
            st.session_state.summary_md = make_markdown(summary)

st.subheader("Editable Summary")
summary_md = st.text_area("", value=st.session_state.summary_md, height=380)

# Download as Markdown
st.download_button(
    label="Download as .md",
    data=summary_md.encode('utf-8'),
    file_name="meeting_summary.md",
    mime="text/markdown",
    disabled=not bool(summary_md.strip()),
)

# Download as Word (DOCX)
if summary_md.strip():
    buffer = BytesIO()
    doc = Document()
    for line in summary_md.split("\n"):
        doc.add_paragraph(line)
    doc.save(buffer)
    buffer.seek(0)
    st.download_button(
        label="Download as .docx",
        data=buffer,
        file_name="meeting_summary.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )

# Email section
st.subheader("Share via Email")
with st.expander("SMTP Settings (required by your email provider)"):
    smtp_host = st.text_input("SMTP Host", value=os.getenv("SMTP_HOST", "smtp.gmail.com"))
    smtp_port = st.number_input("SMTP Port", value=int(os.getenv("SMTP_PORT", "587")))
    use_tls = st.checkbox("Use STARTTLS", value=True)
    username = st.text_input("SMTP Username (usually your email)", value=os.getenv("SMTP_USERNAME", ""))
    password = st.text_input("SMTP Password/App Password", type="password", value=os.getenv("SMTP_PASSWORD", ""))
    sender = st.text_input("From (email)", value=os.getenv("SMTP_FROM", username))

recipients_raw = st.text_input("To (comma-separated emails)")
email_subject = st.text_input("Subject", value="Meeting Summary")

send = st.button("Send Email")
if send:
    if not summary_md.strip():
        st.error("No summary to send. Generate or paste a summary first.")
    else:
        recips = [r.strip() for r in recipients_raw.split(',') if r.strip()]
        bad = [r for r in recips if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", r)]
        if not recips:
            st.error("Please enter at least one recipient email address.")
        elif bad:
            st.error(f"Invalid email(s): {', '.join(bad)}")
        elif not (smtp_host and smtp_port and sender):
            st.error("Please complete SMTP settings (host, port, and sender).")
        else:
            try:
                msg = send_email(
                    smtp_host=smtp_host,
                    smtp_port=int(smtp_port),
                    username=username,
                    password=password,
                    use_tls=use_tls,
                    sender=sender,
                    recipients=recips,
                    subject=email_subject,
                    body=summary_md,
                )
                st.success(msg)
            except Exception as e:
                st.error(f"Failed to send email: {e}")

# Footer help
st.caption(
    "Tip: If your provider blocks SMTP with passwords, create an App Password or use their recommended SMTP settings.")