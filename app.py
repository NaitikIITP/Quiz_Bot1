import json
import random
import re
from collections import Counter
from io import BytesIO

import streamlit as st
from pypdf import PdfReader
from pptx import Presentation

st.set_page_config(page_title="Slide-to-Quiz", page_icon="🧠", layout="wide")

st.markdown("""
<style>
:root { color-scheme: dark; }
.stApp {
  background: linear-gradient(115deg, rgba(7,12,22,.96), rgba(10,18,31,.91) 48%, rgba(7,12,22,.96)),
    url("https://images.unsplash.com/photo-1507842217343-583bb7270b66?auto=format&fit=crop&w=2200&q=85") center/cover fixed;
  color: #edf2f7;
}
[data-testid="stHeader"] { background: rgba(5,10,18,.35); }
[data-testid="stSidebar"] { background: rgba(9,16,28,.96); border-right: 1px solid rgba(148,163,184,.16); }
.block-container { padding-top: 2rem; max-width: 1180px; }
h1, h2, h3, p, label, [data-testid="stMarkdownContainer"] { color: #edf2f7; }
[data-testid="stFileUploader"], [data-testid="stExpander"], [data-testid="stForm"],
[data-testid="stMetric"], [data-testid="stAlert"] {
  background: rgba(15,25,42,.82); border: 1px solid rgba(148,163,184,.19);
  border-radius: 16px; backdrop-filter: blur(12px);
}
[data-testid="stFileUploader"] section { background: rgba(18,30,49,.72); border-radius: 12px; }
.stButton > button, .stDownloadButton > button, [data-testid="stFormSubmitButton"] button {
  border-radius: 12px; border: 1px solid rgba(96,165,250,.45);
  background: linear-gradient(120deg,#2563eb,#0f766e); color: white; font-weight: 650;
}
[data-baseweb="input"] input, [data-baseweb="select"] > div, textarea {
  background: rgba(9,18,32,.9) !important; color: #f8fafc !important;
}
.study-hero { padding: 28px 30px; margin: 8px 0 22px; border: 1px solid rgba(148,163,184,.24);
  border-radius: 22px; background: linear-gradient(90deg,rgba(7,13,24,.97),rgba(7,13,24,.78) 58%,rgba(7,13,24,.35)); }
.study-hero h1 { font-size: clamp(1.8rem,4vw,2.7rem); margin: 0 0 8px; }
.study-hero p { color: #cbd5e1; margin: 0; max-width: 700px; }
[data-testid="stCode"] pre {
  border: 1px solid rgba(96,165,250,.35);
  border-radius: 12px;
  padding: 1rem 1.15rem;
  line-height: 1.65;
  font-size: .96rem;
}
</style>
<div class="study-hero">
  <h1>🧠 Slide-to-Quiz</h1>
  <p>Turn lecture PDFs and PowerPoint slides into revision notes and practice questions — no API key required.</p>
</div>
""", unsafe_allow_html=True)

st.caption("This version uses local Python rules and templates. It analyses PYQ structure and complexity signals, but does not use an AI model or send documents to an AI provider.")

STOP_WORDS = set("""
a an the and or but if then than so of in on at to for from by with as is are was were be been being
it its this that these those into about over under between through during which who what when where why
how can could may might will would should have has had do does did not no we you they them their our
your i he she his her also such more most less very many much some any each other both all one two
""".split())

def clean_text(text):
    text = text.replace("\x00", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()

def extract_pdf(uploaded_file):
    reader = PdfReader(BytesIO(uploaded_file.getvalue()))
    chunks = []
    for page_no, page in enumerate(reader.pages, start=1):
        text = clean_text(page.extract_text() or "")
        if text:
            chunks.append({"text": text, "location": f"{uploaded_file.name}, page {page_no}"})
    return chunks



def extract_pyq_question_blocks(chunks):
    """Recover numbered PYQ question blocks from extracted page text."""
    blocks = []
    starters = re.compile(
        r"^\s*(?:(?:Q(?:uestion)?\.?\s*)?\d{1,3}\s*[\).:]|"
        r"\(?[a-hA-H]\)\s+|"
        r"(?:Assertion|Statement)\s*[-:])",
        re.I
    )
    question_lead = re.compile(
        r"(?=(?:^|\s)(?:Q(?:uestion)?\.?\s*)?\d{1,3}\s*[).:]\s*(?:Which|What|Why|How|When|Where|Consider|Calculate|Determine|Find|Explain|Compare|Select|Identify|State|A\s|An\s|The\s))",
        re.I
    )
    for chunk in chunks:
        # Some PDF extractors collapse an entire page into one line. Split inline
        # question numbering as well as line-start numbering.
        raw_parts = []
        for raw_line in chunk["text"].splitlines():
            line = re.sub(r"\s+", " ", raw_line).strip()
            if not line:
                continue
            pieces = [p.strip() for p in question_lead.split(line) if p.strip()]
            raw_parts.extend(pieces or [line])
        current = []
        for line in raw_parts:
            if starters.match(line) and current:
                value = " ".join(current).strip()
                if len(value.split()) >= 6:
                    blocks.append({"text": value, "location": chunk["location"]})
                current = [line]
            else:
                current.append(line)
        if current:
            value = " ".join(current).strip()
            if len(value.split()) >= 6:
                blocks.append({"text": value, "location": chunk["location"]})
    # Remove repeated headers / duplicate questions across pages.
    unique, seen = [], set()
    for block in blocks:
        key = re.sub(r"\W+", "", block["text"].lower())
        if key and key not in seen:
            seen.add(key)
            unique.append(block)
    return unique


def analyse_pyq_style(pyq_chunks):
    """Describe the exam's observable question formats and complexity signals."""
    if not pyq_chunks:
        return {
            "question_count": 0,
            "formats": [],
            "complexity": "No PYQ uploaded",
            "samples": [],
            "instruction": "Upload PYQs to let the generator inspect their structure."
        }

    text = "\n".join(c["text"] for c in pyq_chunks)
    blocks = extract_pyq_question_blocks(pyq_chunks)
    checks = [
        ("Numerical / calculation", r"\b(calculate|compute|determine the value|find the value|evaluate numerically)\b|(?:\d+\s*(?:V|A|ohm|Ω|W|Hz|m|cm|mm|kg|N|J|F|H)\b)"),
        ("Code / output prediction", r"#include|int\s+main\s*\(|printf\s*\(|scanf\s*\(|cout\s*<<|predict the output|output of the following"),
        ("Assertion–Reason", r"assertion\s*[:\-]|reason\s*[:\-]|both assertion and reason"),
        ("Multiple statements", r"consider the following statements|which of the statements|statement\s*\(?[iI1]"),
        ("Match the columns", r"match\s*(?:the following|column)|column\s*[iI1]\s*.*column\s*[iI1I2]"),
        ("Case / application based", r"\b(case study|scenario|in the given circuit|in the following situation|a system is|suppose that|consider a system)\b"),
        ("Compare / analyse", r"\b(compare|distinguish|analyse|analyze|justify|explain why|infer|conclude)\b"),
        ("Definition / concept", r"\b(define|what is|which of the following|identify|state the meaning)\b"),
        ("True / False", r"\b(true or false|state whether|correct or incorrect)\b"),
    ]
    formats = []
    for label, pattern in checks:
        if re.search(pattern, text, re.I):
            formats.append(label)

    complexity_hits = len(re.findall(
        r"\b(calculate|derive|justify|analyse|analyze|compare|infer|design|prove|"
        r"determine|multi.?step|using the given|with respect to|under the condition)\b",
        text, re.I
    ))
    numeric_hits = len(re.findall(r"\d+(?:\.\d+)?\s*(?:V|A|ohm|Ω|W|Hz|m|cm|mm|kg|N|J|F|H)\b", text, re.I))
    avg_words = (sum(len(b["text"].split()) for b in blocks) / len(blocks)) if blocks else 0
    if complexity_hits >= 8 or numeric_hits >= 5 or avg_words >= 35:
        complexity = "High-complexity signals detected"
    elif complexity_hits >= 3 or numeric_hits >= 2 or avg_words >= 22:
        complexity = "Moderate-complexity signals detected"
    else:
        complexity = "Mostly short/direct questions detected"

    return {
        "question_count": len(blocks),
        "formats": formats or ["General MCQ / short-answer format (pattern not confidently classified)"],
        "complexity": complexity,
        "samples": [b["text"][:260] for b in blocks[:3]],
        "instruction": (
            "Use these patterns as a style guide. PYQ wording is not copied as a new question, "
            "and unsupported numerical or diagram-based problems are not fabricated."
        )
    }


def source_topic(sentence):
    candidates = [w for w in re.findall(r"\b[A-Za-z][A-Za-z'-]{3,}\b", sentence)
                  if w.lower() not in STOP_WORDS]
    return candidates[0] if candidates else "the concept"


def source_complexity_score(sentence):
    """A transparent heuristic for selecting richer source statements."""
    score = min(len(sentence.split()) / 12, 4)
    score += 1.2 if re.search(r"\b(if|when|because|therefore|whereas|while|although|unless)\b", sentence, re.I) else 0
    score += 1.0 if re.search(r"\d|=|≤|≥|±|%|∝|→", sentence) else 0
    score += 0.8 if re.search(r",|;|:", sentence) else 0
    return score


def extract_pptx(uploaded_file):
    prs = Presentation(BytesIO(uploaded_file.getvalue()))
    chunks = []
    for slide_no, slide in enumerate(prs.slides, start=1):
        parts = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                value = shape.text.strip()
                if value:
                    parts.append(value)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    parts.append(" | ".join(cell.text.strip() for cell in row.cells))
        text = clean_text("\n".join(parts))
        if text:
            chunks.append({"text": text, "location": f"{uploaded_file.name}, slide {slide_no}"})
    return chunks

def split_sentences(text):
    # Keep reasonably complete sentences; bullets and headings are also retained.
    raw = re.split(r"(?<=[.!?])\s+|\n+", text)
    out = []
    for item in raw:
        item = re.sub(r"^[\s•\-–*#\d.)]+", "", item).strip()
        if 7 <= len(item.split()) <= 55 and len(item) >= 35:
            out.append(item)
    return out

def words(text):
    return re.findall(r"[A-Za-z][A-Za-z'-]{2,}", text.lower())

def keywords(text, limit=80):
    counts = Counter(w for w in words(text) if w not in STOP_WORDS and len(w) > 3)
    return [w for w, _ in counts.most_common(limit)]

def sentence_score(sentence, global_terms):
    ws = words(sentence)
    if not ws:
        return 0
    unique = set(w for w in ws if w not in STOP_WORDS)
    return sum(global_terms.get(w, 0) for w in unique) / (len(unique) ** 0.5)

def build_notes(chunks, length, focus):
    all_text = "\n".join(c["text"] for c in chunks)
    sentences = []
    for chunk in chunks:
        for sentence in split_sentences(chunk["text"]):
            sentences.append((sentence, chunk["location"]))
    if not sentences:
        return "No selectable text was found. If this is a scanned PDF, run OCR on it and upload the searchable PDF."
    freq = Counter(w for w in words(all_text) if w not in STOP_WORDS)
    focus_terms = set(words(focus)) if focus else set()
    ranked = sorted(
        sentences,
        key=lambda item: sentence_score(item[0], freq) + (2.0 if focus_terms.intersection(words(item[0])) else 0),
        reverse=True
    )
    limits = {"5-minute notes": 12, "15-minute notes": 28, "Full-length notes": 55}
    selected = ranked[:limits[length]]
    # Restore source order for readable notes.
    selected_ids = {id(x) for x in selected}
    ordered = [x for x in sentences if x in selected]
    lines = ["# Study Notes", "", "> Extractive notes created from the uploaded material. Review the cited source locations for context.", ""]
    for sentence, location in ordered:
        lines.append(f"- {sentence}  ")
        lines.append(f"  *Source: {location}*")
    return "\n".join(lines)

def make_distractors(answer, pool, count=3):
    candidates = []
    for item in pool:
        item = item.strip().rstrip(".")
        if item and item.lower() != answer.lower() and item.lower() not in [x.lower() for x in candidates]:
            candidates.append(item)
    random.shuffle(candidates)
    return candidates[:count]

def create_questions(chunks, count, difficulty, selected_types, focus, pyq_text="", pyq_profile=None):
    """
    Rule-based, source-grounded generator.
    PYQs influence question framing and the difficulty selection heuristic, not factual answers.
    """
    source_sentences = []
    for chunk in chunks:
        for sentence in split_sentences(chunk["text"]):
            source_sentences.append({"text": sentence, "location": chunk["location"]})

    if not source_sentences:
        return {"title": "Study Material Quiz", "source_summary": [], "questions": [],
                "limitations": "No readable text was extracted from the uploaded study material."}

    profile = pyq_profile or {}
    all_text = "\n".join(c["text"] for c in chunks)
    terms = keywords(all_text, 160)
    focus_terms = set(words(focus)) if focus else set()
    freq = Counter(words(all_text))

    # Rank by source relevance and requested cognitive complexity.
    ranked = sorted(
        source_sentences,
        key=lambda x: sentence_score(x["text"], freq)
        + (3.0 if focus_terms.intersection(words(x["text"])) else 0)
        + (source_complexity_score(x["text"]) * (
            0.15 if difficulty == "Easy" else 0.55 if difficulty == "Moderate" else 1.0
        )),
        reverse=True
    )

    unique, seen = [], set()
    for item in ranked:
        norm = re.sub(r"\W+", "", item["text"].lower())
        if norm and norm not in seen:
            seen.add(norm)
            unique.append(item)

    # Select an appropriate stem style from observed PYQs.
    formats = profile.get("formats", [])
    has_statement_style = any("Multiple statements" in f for f in formats)
    has_application_style = any("Case / application" in f or "Compare / analyse" in f for f in formats)
    has_assertion_reason = any("Assertion–Reason" in f for f in formats)
    has_numerical = any("Numerical" in f for f in formats)
    has_code = any("Code / output" in f for f in formats)

    questions, used = [], set()

    def add_question(q):
        signature = re.sub(r"\W+", "", q["question"].lower())
        if signature not in used:
            used.add(signature)
            questions.append(q)

    def sentence_options(answer_item, pool, n=3):
        candidates = []
        for other in pool:
            candidate = other["text"].strip().rstrip(".")
            if (candidate and candidate.lower() != answer_item["text"].strip().rstrip(".").lower()
                    and len(candidate.split()) >= 7
                    and candidate.lower() not in [x.lower() for x in candidates]):
                candidates.append(candidate)
        random.shuffle(candidates)
        return candidates[:n]

    for item in unique:
        if len(questions) >= count:
            break
        sentence = item["text"].strip().rstrip(".")
        loc = item["location"]
        if len(words(sentence)) < 7:
            continue
        topic = source_topic(sentence)
        options_from = [x for x in unique if x is not item]

        # Reproduce assertion–reason structure when the PYQs use it and the source
        # itself contains an explicit causal relationship.
        if has_assertion_reason and "Single-correct MCQ" in selected_types and len(questions) < count:
            causal = re.search(r"^(.+?)\s+(?:because|due to|since)\s+(.+)$", sentence, re.I)
            if causal:
                assertion = causal.group(1).strip().rstrip(" .")
                reason = causal.group(2).strip().rstrip(" .")
                ar_options = [
                    "Both A and R are true, and R is the correct explanation of A.",
                    "Both A and R are true, but R is not the correct explanation of A.",
                    "A is true, but R is false.",
                    "A is false, but R is true."
                ]
                add_question({
                    "type": "single",
                    "question": (
                        f"Assertion (A): {assertion}.\n"
                        f"Reason (R): {reason}.\n"
                        "Choose the correct option:"
                    ),
                    "options": ar_options,
                    "answer": [ar_options[0]],
                    "explanation": (
                        "The source explicitly connects the reason to the assertion using a causal "
                        f"relationship: “{sentence}.”"
                    ),
                    "source_location": loc,
                    "difficulty_frame": "assertion–reason"
                })

        # Avoid trivial blank questions as the default. Use them only when the PYQ style
        # itself is primarily direct completion / definition recognition.
        if "Single-correct MCQ" in selected_types and len(questions) < count:
            other_statements = sentence_options(item, options_from, 3)
            if len(other_statements) == 3:
                options = [sentence] + other_statements
                random.shuffle(options)
                if difficulty == "Easy":
                    stem = f"Which of the following statements correctly describes {topic}?"
                    frame = "direct concept recognition"
                elif difficulty == "Moderate":
                    stem = f"With respect to {topic}, identify the statement that is supported by the uploaded material."
                    frame = "concept discrimination"
                else:
                    if has_application_style:
                        stem = f"Consider the relevant principle involving {topic}. Which conclusion is best supported by the study material?"
                        frame = "application-style source interpretation"
                    elif has_statement_style:
                        stem = f"Consider the statements related to {topic}. Which option gives the statement that is consistent with the study material?"
                        frame = "statement-analysis style"
                    else:
                        stem = f"Analyse the concept of {topic}. Which statement most accurately captures the relationship or condition described in the source?"
                        frame = "higher-detail concept analysis"
                add_question({
                    "type": "single",
                    "question": stem,
                    "options": options,
                    "answer": [sentence],
                    "explanation": f"The uploaded study material states: “{sentence}.” The other options are different source statements and do not answer this particular question.",
                    "source_location": loc,
                    "difficulty_frame": frame
                })

        if len(questions) >= count:
            break

        if "True/False" in selected_types and len(questions) < count:
            # Keep statements faithful to the source; do not invent false technical claims.
            add_question({
                "type": "true_false",
                "question": f"Based on the uploaded study material, assess the following statement: {sentence}.",
                "options": ["True", "False"],
                "answer": ["True"],
                "explanation": f"This statement is taken from the source: “{sentence}.”",
                "source_location": loc,
                "difficulty_frame": "source verification"
            })

    # Multiple-select questions are grounded in explicit lists from the lecture material.
    if "Multiple-correct MCQ" in selected_types and len(questions) < count:
        for item in unique:
            if len(questions) >= count:
                break
            match = re.search(r"\b(?:include|includes|such as|consists of|composed of|are)\b(.+)", item["text"], re.I)
            if not match:
                continue
            parts = [p.strip(" .;,:") for p in re.split(r",| and ", match.group(1))
                     if 1 <= len(p.strip().split()) <= 5]
            if len(parts) < 2:
                continue
            correct = parts[:min(2, len(parts))]
            wrong_pool = [t for t in terms if t.lower() not in " ".join(correct).lower()]
            wrong = make_distractors(" ".join(correct), wrong_pool, 4-len(correct))
            opts = list(dict.fromkeys(correct + wrong))
            if len(opts) >= 4:
                opts = opts[:4]
                random.shuffle(opts)
                stem = ("Consider the listed components or properties. " if has_statement_style else
                        "According to the uploaded material, which of the following are included?")
                add_question({
                    "type": "multiple",
                    "question": stem + " Select all that apply.",
                    "options": opts,
                    "answer": correct,
                    "explanation": f"The source list is: {item['text']}",
                    "source_location": item["location"],
                    "difficulty_frame": "multiple-select list interpretation"
                })

    # Explicitly avoid fabricating formats that require information absent from text extraction.
    limitations = []
    if len(questions) < count:
        limitations.append(
            f"Only {len(questions)} reliable questions could be formed from the readable study text, "
            f"although {count} were requested. Add more text-rich lecture material or reduce the count."
        )
    unsupported = []
    if has_numerical:
        unsupported.append("numerical questions")
    if has_code:
        unsupported.append("code/output questions")
    if has_assertion_reason:
        unsupported.append("assertion–reason questions")
    if unsupported:
        limitations.append(
            "The PYQs contain " + ", ".join(unsupported) +
            ". The current no-AI text-only generator detects these formats but will not invent "
            "calculations, code, or assertion–reason logic unless the required source data is present."
        )

    questions = questions[:count]
    return {
        "title": "Study Material Quiz",
        "source_summary": [
            f"Key topics found in lecture material: {', '.join(terms[:15])}" if terms else
            "No reliable topic keywords found.",
            f"PYQ pattern detected: {', '.join(formats) if formats else 'No PYQ style information available.'}",
            f"PYQ complexity assessment: {profile.get('complexity', 'Not assessed')}"
        ],
        "pyq_analysis": profile,
        "questions": questions,
        "limitations": "\n\n".join(limitations)
    }

def render_notes(notes_text):
    st.markdown(notes_text)
    st.download_button("Download notes (.md)", data=notes_text, file_name="study_notes.md",
                       mime="text/markdown")

def normalise_answers(answer):
    if isinstance(answer, str):
        return [answer]
    return answer if isinstance(answer, list) else []

def show_question_feedback(question, selected, index):
    correct = normalise_answers(question.get("answer", []))
    is_correct = bool(correct) and set(selected) == set(correct)
    st.success("Correct!" if is_correct else "Not quite. Review the answer below.")
    st.write("**Correct answer:** " + ", ".join(correct))
    if question.get("explanation"):
        st.info(question["explanation"])
    if question.get("source_location"):
        st.caption("Source: " + str(question["source_location"]))
    st.session_state.setdefault("practice_checked", {})[str(index)] = True


def classify_question_frame(question):
    """Choose a visual layout from the wording and any embedded code."""
    prompt = str(question.get("question", ""))
    low = prompt.lower()
    if re.search(r"```|#include\s*<|int\s+main\s*\(|printf\s*\(|scanf\s*\(|cout\s*<<|for\s*\(", prompt):
        return "code"
    if question.get("type") == "true_false":
        return "true_false"
    if question.get("type") == "multiple":
        return "multi"
    if re.search(r"_{3,}|\bcomplete the statement\b|\bfill in the blank\b", low):
        return "fill"
    if re.search(r"\b(define|what is|which statement best describes|meaning of)\b", low):
        return "concept"
    if re.search(r"\b(consider|suppose|given|assume|predict|output of)\b", low):
        return "scenario"
    return "standard"


def render_question_prompt(prompt):
    """Render fenced or recognizable C/C++ snippets as separately highlighted code."""
    prompt = str(prompt)
    fenced = re.compile(r"```(?P<lang>[A-Za-z0-9_+-]*)\s*\n(?P<code>.*?)```", re.S)
    matches = list(fenced.finditer(prompt))
    if matches:
        cursor = 0
        for match in matches:
            before = prompt[cursor:match.start()].strip()
            if before:
                st.markdown(before)
            language = match.group("lang").lower() or "c"
            st.code(match.group("code").strip("\n"), language=language)
            cursor = match.end()
        after = prompt[cursor:].strip()
        if after:
            st.markdown(after)
        return

    lines = prompt.splitlines()
    code_start = None
    for i, line in enumerate(lines):
        stripped = line.strip()
        if (stripped.startswith("#include") or stripped.startswith("#define")
                or re.match(r"(int|void|char|float|double|long|short)\s+\w+\s*\(", stripped)
                or re.match(r"(if|else|for|while|switch)\s*\(", stripped)):
            code_start = i
            break
    if code_start is not None:
        before = "\n".join(lines[:code_start]).strip()
        code_lines = lines[code_start:]
        if before:
            st.markdown(before)
        st.code("\n".join(code_lines).strip(), language="cpp")
    else:
        st.markdown(prompt)


def render_one_question(questions):
    """Single-question quiz flow with immediate feedback and a final score."""
    total = len(questions)
    idx = st.session_state.get("quiz_index", 0)
    answers = st.session_state.setdefault("quiz_answers", {})
    submitted = st.session_state.get("quiz_question_submitted", False)

    if idx >= total:
        score = sum(
            set(normalise_answers(questions[i].get("answer", [])))
            == set(answers.get(str(i), []))
            for i in range(total)
        )
        st.markdown("## Quiz completed")
        st.success("You have completed all the questions!")
        st.metric("Your score", f"{score} / {total}",
                  f"{score / total * 100:.1f}%" if total else "0%")
        st.progress(1.0)
        with st.expander("Review all answers"):
            for i, q in enumerate(questions):
                selected = answers.get(str(i), [])
                correct = normalise_answers(q.get("answer", []))
                ok = set(selected) == set(correct)
                st.markdown(f"**Question {i + 1} — {'Correct' if ok else 'Incorrect'}**")
                render_question_prompt(q.get("question", ""))
                st.write("Your answer: " + (", ".join(selected) if selected else "Not answered"))
                st.write("Correct answer: " + ", ".join(correct))
                if q.get("explanation"):
                    st.info(q["explanation"])
        if st.button("Restart Quiz", type="primary", use_container_width=True):
            st.session_state["quiz_index"] = 0
            st.session_state["quiz_answers"] = {}
            st.session_state["quiz_question_submitted"] = False
            for i in range(total):
                st.session_state.pop(f"quiz_response_{i}", None)
            st.rerun()
        if st.button("Back to Study Material"):
            st.session_state["quiz_active"] = False
            st.rerun()
        return

    question = questions[idx]
    frame = classify_question_frame(question)
    labels = {
        "code": ("💻 Programming question", "C/C++ code is displayed separately with syntax highlighting."),
        "concept": ("📘 Concept check", "Focus on the definition or central idea."),
        "fill": ("✍️ Complete the statement", "Choose the term that correctly completes the statement."),
        "true_false": ("⚖️ True or false", "Decide whether the statement is correct."),
        "multi": ("☑️ Select all that apply", "More than one option may be correct."),
        "scenario": ("🧩 Apply your understanding", "Read the situation carefully before answering."),
        "standard": ("📝 Knowledge check", "Read the question and choose the best answer.")
    }
    label, hint = labels[frame]
    st.progress((idx) / total)
    st.caption(f"QUESTION {idx + 1} OF {total}  •  {round(idx / total * 100)}% completed")
    with st.container(border=True):
        st.markdown(f"### {label}")
        st.caption(hint)
        st.divider()
        render_question_prompt(question.get("question", ""))
        if question.get("difficulty_frame"):
            st.caption("Question pattern: " + str(question["difficulty_frame"]))
        options = question.get("options", [])
        key = f"quiz_response_{idx}"

        if not submitted:
            if question.get("type") == "multiple":
                selected = st.multiselect("Select all correct answers", options, key=key)
            else:
                chosen = st.radio("Choose your answer", options, key=key, index=None)
                selected = [chosen] if chosen else []
            if st.button("Submit Answer", type="primary", use_container_width=True,
                         key=f"submit_quiz_{idx}"):
                if not selected:
                    st.warning("Please select an answer first.")
                else:
                    answers[str(idx)] = selected
                    st.session_state["quiz_answers"] = answers
                    st.session_state["quiz_question_submitted"] = True
                    st.rerun()
        else:
            selected = answers.get(str(idx), [])
            correct = normalise_answers(question.get("answer", []))
            is_correct = set(selected) == set(correct)
            st.markdown("**Your answer**")
            st.write(", ".join(selected))
            if is_correct:
                st.success("Correct! Well done.")
            else:
                st.error("Not quite. Here's the correct answer.")
            st.markdown("**Correct answer**")
            st.write(", ".join(correct))
            if question.get("explanation"):
                st.info(question["explanation"])
            if question.get("source_location"):
                st.caption("Source: " + str(question["source_location"]))

            button_label = "Finish Quiz" if idx == total - 1 else "Next Question"
            if st.button(button_label, type="primary", use_container_width=True,
                         key=f"next_quiz_{idx}"):
                st.session_state["quiz_index"] = idx + 1
                st.session_state["quiz_question_submitted"] = False
                st.rerun()


def render_quiz_screen(quiz):
    st.markdown("## Your quiz")
    st.caption("One question at a time • Instant feedback • Track your progress")
    if quiz.get("limitations"):
        st.warning(quiz["limitations"])
    questions = quiz.get("questions", [])
    if not questions:
        st.warning("No suitable questions were generated from the uploaded material.")
        if st.button("Back"):
            st.session_state["quiz_active"] = False
            st.rerun()
        return
    render_one_question(questions)

if st.session_state.get("quiz_active") and st.session_state.get("generated_quiz"):
    render_quiz_screen(st.session_state["generated_quiz"])
    st.stop()

st.sidebar.header("About this version")
st.sidebar.success("No API key • No AI API charges")
st.sidebar.caption(
    "Question generation is rule-based. PYQs are analysed for format and complexity signals; "
    "generated answers remain grounded in readable lecture text."
)

st.subheader("1. Upload your study material")
material_kind = st.radio("What would you like to upload?",
                         ["PDFs only", "Slides only", "Both PDFs and slides"], horizontal=True)

pdf_files, slide_files = [], []
if material_kind in ("PDFs only", "Both PDFs and slides"):
    pdf_files = st.file_uploader("Upload study PDFs", type=["pdf"], accept_multiple_files=True,
                                 key="study_pdfs") or []
if material_kind in ("Slides only", "Both PDFs and slides"):
    slide_files = st.file_uploader("Upload lecture slides", type=["pptx"], accept_multiple_files=True,
                                   key="study_slides",
                                   help="Upload .pptx files. Convert older .ppt files to .pptx first.") or []

st.subheader("2. Upload previous-year questions (optional)")
pyq_files = st.file_uploader("Upload PYQ PDFs (optional)", type=["pdf"], accept_multiple_files=True,
                             key="pyq_pdfs") or []

st.subheader("3. Choose what you want to generate")
study_mode = st.radio("Select a study mode", ["Notes only", "Quiz only", "Notes + Quiz"], horizontal=True)
notes_length = None
quiz_count = None
difficulty = None
answer_mode = None
question_types = ["Single-correct MCQ"]
focus = st.text_input("Optional topic focus", placeholder="e.g. definitions, applications, formulas")

if study_mode in ("Notes only", "Notes + Quiz"):
    st.markdown("#### Notes format")
    notes_length = st.radio("How detailed should the notes be?",
                            ["5-minute notes", "15-minute notes", "Full-length notes"], horizontal=True)

if study_mode in ("Quiz only", "Notes + Quiz"):
    st.markdown("#### Quiz settings")
    difficulty = st.radio("Choose question difficulty",
                          ["Match PYQ level", "Easy", "Moderate", "Hard", "All difficulty levels"],
                          horizontal=True,
                          help="Match PYQ level uses the complexity signals detected in the uploaded previous-year papers.")
    quiz_count = st.number_input("Enter the number of questions", min_value=1, value=20, step=1)
    answer_mode = "After every question (practice mode)"
    question_types = st.multiselect("Question types",
                                    ["Single-correct MCQ", "Multiple-correct MCQ", "True/False"],
                                    default=["Single-correct MCQ"])

st.divider()

if st.button("Generate study material", type="primary", use_container_width=True):
    study_files = list(pdf_files) + list(slide_files)
    if not study_files:
        st.error("Please upload at least one study PDF or PowerPoint slide file.")
        st.stop()
    if study_mode in ("Quiz only", "Notes + Quiz") and not question_types:
        st.error("Select at least one question type.")
        st.stop()

    try:
        with st.spinner("Extracting text and preparing your study material..."):
            study_chunks = []
            for file in pdf_files:
                study_chunks.extend(extract_pdf(file))
            for file in slide_files:
                study_chunks.extend(extract_pptx(file))
            if not any(c["text"].strip() for c in study_chunks):
                st.error("No readable text was found. Scanned PDFs need OCR before upload.")
                st.stop()

            pyq_chunks = []
            for file in pyq_files:
                pyq_chunks.extend(extract_pdf(file))
            pyq_text = "\n".join(c["text"] for c in pyq_chunks)
            pyq_profile = analyse_pyq_style(pyq_chunks)

            generated_notes = None
            if study_mode in ("Notes only", "Notes + Quiz"):
                generated_notes = build_notes(study_chunks, notes_length, focus.strip())
                st.session_state["generated_notes"] = generated_notes

            generated_quiz = None
            if study_mode in ("Quiz only", "Notes + Quiz"):
                effective_difficulty = difficulty
                if difficulty == "Match PYQ level":
                    complexity = pyq_profile.get("complexity", "")
                    if "High-complexity" in complexity:
                        effective_difficulty = "Hard"
                    elif "Moderate-complexity" in complexity:
                        effective_difficulty = "Moderate"
                    else:
                        effective_difficulty = "Easy"
                generated_quiz = create_questions(
                    study_chunks, int(quiz_count), effective_difficulty,
                    question_types, focus.strip(), pyq_text, pyq_profile
                )
                st.session_state["generated_quiz"] = generated_quiz
                st.session_state["quiz_active"] = False
                st.session_state["quiz_index"] = 0
                st.session_state["quiz_answers"] = {}
                st.session_state["quiz_question_submitted"] = False
                for i in range(100):
                    st.session_state.pop(f"quiz_response_{i}", None)

            st.session_state["last_study_mode"] = study_mode
            st.session_state["last_answer_mode"] = answer_mode
            st.success("Your study content is ready!")
    except Exception as exc:
        st.error(f"Could not process your files: {exc}")
        st.stop()

if st.session_state.get("generated_notes") and st.session_state.get("last_study_mode") in ("Notes only", "Notes + Quiz"):
    st.divider()
    st.subheader("Your study notes")
    render_notes(st.session_state["generated_notes"])

if st.session_state.get("generated_quiz") and st.session_state.get("last_study_mode") in ("Quiz only", "Notes + Quiz"):
    quiz = st.session_state["generated_quiz"]
    st.divider()
    st.subheader("PYQ analysis")
    pyq_analysis = quiz.get("pyq_analysis", {})
    if pyq_analysis.get("question_count", 0):
        st.write(f"**Question blocks detected:** {pyq_analysis.get('question_count')}")
        st.write(f"**Observed formats:** {', '.join(pyq_analysis.get('formats', []))}")
        st.write(f"**Complexity signals:** {pyq_analysis.get('complexity')}")
        with st.expander("Examples detected in your PYQs"):
            for sample in pyq_analysis.get("samples", []):
                st.write("• " + sample)
    else:
        st.info("No PYQ was uploaded. The quiz will use the selected difficulty and lecture material only.")
    st.divider()
    st.subheader(quiz.get("title", "Your generated quiz"))
    if quiz.get("source_summary"):
        with st.expander("Important topics identified from your files", expanded=True):
            for point in quiz.get("source_summary", []):
                st.write("• " + str(point))
    if quiz.get("limitations"):
        st.warning(quiz["limitations"])
    questions = quiz.get("questions", [])
    if not questions:
        st.warning("The uploaded material did not support any reliable quiz questions.")
    else:
        st.write(f"**{len(questions)} questions generated**")
        st.caption("Your quiz will open in a separate, one-question-at-a-time interface.")
        if st.button("🚀 Start Quiz", type="primary", use_container_width=True):
            st.session_state["quiz_active"] = True
            st.session_state["quiz_index"] = 0
            st.session_state["quiz_answers"] = {}
            st.session_state["quiz_question_submitted"] = False
            for i in range(len(questions)):
                st.session_state.pop(f"quiz_response_{i}", None)
            st.rerun()
        st.download_button("Download quiz JSON", data=json.dumps(quiz, indent=2, ensure_ascii=False),
                           file_name="generated_quiz.json", mime="application/json")

st.divider()
st.caption("Privacy: files are processed in this app session for text extraction. No OpenAI API is used. "
           "Scanned PDFs require OCR; diagrams and images are not interpreted by this rule-based version.")
