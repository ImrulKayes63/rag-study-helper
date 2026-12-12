
import hashlib
import html
import io
import json
import random
import re
import time
import chromadb
import streamlit as st
from dotenv import load_dotenv
from groq import Groq
from pypdf import PdfReader
from sentence_transformers import SentenceTransformer
from pptx import Presentation

import db


# =========================================================
# CONFIGURATION
# =========================================================

load_dotenv()

try:
    client = Groq()
    GROQ_INIT_ERROR = None
except Exception as e:
    client = None
    GROQ_INIT_ERROR = str(e)

LLM_MODEL = "openai/gpt-oss-120b"
CHUNK_SIZE = 500
CHUNK_OVERLAP = 50
MAX_CONTEXT_CHUNKS = 15

st.set_page_config(
    page_title="StudyAI | RAG Study Helper",
    page_icon="📚",
    layout="wide",
    initial_sidebar_state="expanded",
)

# =========================================================
# VISUAL DESIGN SYSTEM
# =========================================================
st.markdown(
    """
    <style>
    :root {
        --study-accent: #7357E8;
        --study-accent-soft: rgba(115, 87, 232, 0.12);
        --study-border: rgba(128, 128, 128, 0.20);
        --study-panel: rgba(128, 128, 128, 0.07);
    }

    .stApp {
        font-family: Inter, ui-sans-serif, system-ui, -apple-system,
                     BlinkMacSystemFont, "Segoe UI", sans-serif;
    }
    [data-testid="stHeader"] { background: transparent; }
    .block-container {
        max-width: 1480px;
        padding-top: .65rem;
        padding-bottom: 2rem;
    }
    h1, h2, h3 { letter-spacing: -0.04em; font-weight: 720 !important; }
    h1 { font-size: clamp(2rem, 3vw, 2.8rem) !important; }
    h2 { font-size: 1.55rem !important; }
    h3 { font-size: 1.12rem !important; }

    [data-testid="stSidebar"] {
        border-right: 1px solid var(--study-border);
    }
    [data-testid="stSidebar"] > div:first-child {
        padding-top: 0 !important;
    }
    [data-testid="stSidebarUserContent"] {
        padding-top: 0 !important;
    }
    [data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
        gap: .55rem;
    }
    [data-testid="stSidebar"] h1 {
        font-size: 1.7rem !important;
        line-height: 1.2 !important;
        margin: .1rem 0 .25rem 0 !important;
        letter-spacing: -.035em;
    }
    /* Prevent accidental text highlighting while dragging to scroll. */
    body, button, [role="tab"], [role="radio"], [role="slider"],
    [data-testid="stWidgetLabel"], [data-testid="stSidebar"] button,
    [data-testid="stTabs"] button,
    [data-testid="stRadio"] label,
    [data-testid="stSlider"] label,
    [data-testid="stFileUploader"] label {
        -webkit-user-select: none;
        user-select: none;
    }
    /* Keep normal reading/copying available in actual content areas. */
    [data-testid="stMarkdownContainer"],
    [data-testid="stMarkdownContainer"] *,
    [data-testid="stChatMessage"] *,
    .study-question-title, .flashcard-copy,
    input, textarea, [contenteditable="true"] {
        -webkit-user-select: text;
        user-select: text;
    }
    [data-testid="stFileUploader"] {
        padding: 0 !important;
        border: 0 !important;
        background: transparent !important;
    }
    [data-testid="stFileUploader"] section {
        padding: .45rem .6rem !important;
        min-height: 0 !important;
        border: 1px dashed var(--study-accent) !important;
        border-radius: 11px !important;
        background: var(--study-panel) !important;
    }
    [data-testid="stFileUploader"] section > div {
        gap: .35rem !important;
    }
    [data-testid="stFileUploader"] small {
        display: none !important;
    }
    .flashcard-shell {
        min-height: 245px;
        border: 1px solid var(--study-border);
        border-radius: 18px;
        padding: 1.5rem;
        display: flex;
        flex-direction: column;
        justify-content: center;
        align-items: center;
        text-align: center;
        background: linear-gradient(145deg, var(--study-accent-soft), var(--study-panel));
        box-shadow: 0 12px 32px rgba(0,0,0,.10);
    }
    .flashcard-shell .flashcard-kicker {
        color: var(--study-accent);
        font-size: .72rem;
        font-weight: 800;
        letter-spacing: .14em;
        text-transform: uppercase;
        margin-bottom: 1rem;
    }
    .flashcard-shell .flashcard-copy {
        font-size: 1.18rem;
        line-height: 1.55;
        font-weight: 650;
        max-width: 42rem;
    }

    .study-app-title { font-size: 2rem; font-weight: 850; letter-spacing: -.04em; line-height: 1.1; }
    .study-app-subtitle { opacity: .68; font-size: .94rem; margin-top: .3rem; }
    [data-testid="stSlider"], [data-testid="stRadio"], [data-testid="stButton"],
    [data-testid="stSegmentedControl"], [data-testid="stSelectbox"] {
        user-select: none !important;
        -webkit-user-select: none !important;
    }
    @media (max-width: 700px) {
        .study-app-title { font-size: 1.65rem; }
        .study-app-subtitle { font-size: .82rem; }
    }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p {
        margin-bottom: .35rem;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] details summary {
        padding-top: .55rem;
        padding-bottom: .55rem;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] details [data-testid="stVerticalBlock"] {
        gap: .45rem;
    }
    .flash-modal-front, .flash-modal-back {
        border: 1px solid var(--study-border);
        border-radius: 20px;
        padding: 2.2rem 1.8rem;
        min-height: 230px;
        display: flex;
        flex-direction: column;
        justify-content: center;
        background: var(--study-accent-soft);
        text-align: center;
    }
    .flash-modal-front .eyebrow, .flash-modal-back .eyebrow {
        font-size: .72rem;
        font-weight: 800;
        letter-spacing: .12em;
        opacity: .65;
        margin-bottom: 1rem;
    }
    .flash-modal-front .flash-text, .flash-modal-back .flash-text {
        font-size: 1.3rem;
        font-weight: 700;
        line-height: 1.5;
    }
    .quiz-timer {
        border: 1px solid var(--study-accent);
        background: var(--study-accent-soft);
        border-radius: 12px;
        padding: .65rem .9rem;
        font-weight: 750;
        text-align: center;
        font-size: 1.15rem;
    }
    [data-testid="stSidebar"] [data-testid="stVerticalBlockBorderWrapper"] {
        border-radius: 13px;
        border-color: var(--study-border);
        background: var(--study-accent-soft);
        padding: .65rem .7rem;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] {
        border: 1px solid var(--study-border);
        border-radius: 13px;
        background: var(--study-accent-soft);
    }
    [data-testid="stSidebar"] .stButton > button {
        min-height: 2.15rem;
        padding: .35rem .55rem;
        font-size: .84rem;
        text-align: left;
    }
    [data-testid="stSidebar"] [data-testid="stHorizontalBlock"] {
        gap: .35rem;
    }
    [data-testid="stFileUploader"] {
        border: 1px dashed var(--study-accent);
        border-radius: 14px;
        padding: .35rem;
        background: var(--study-accent-soft);
    }
    [data-testid="stFileUploader"] section { border: 0; }

    .stButton > button {
        border-radius: 11px;
        min-height: 2.45rem;
        font-weight: 620;
        transition: all 150ms ease;
    }
    .stButton > button:hover {
        border-color: var(--study-accent);
        transform: translateY(-1px);
        box-shadow: 0 5px 16px rgba(80, 65, 180, .10);
    }
    .stButton > button[kind="primary"] {
        background: var(--study-accent);
        border-color: var(--study-accent);
        color: white;
    }

    [data-testid="stTabs"] [data-baseweb="tab-list"] {
        gap: .35rem;
        border-bottom: 1px solid var(--study-border);
    }
    [data-testid="stTabs"] button[role="tab"] {
        border-radius: 10px 10px 0 0;
        padding: .78rem 1.15rem;
        font-weight: 650;
    }
    [data-testid="stTabs"] button[aria-selected="true"] {
        color: var(--study-accent);
    }

    [data-testid="stChatMessage"] {
        border: 1px solid var(--study-border);
        border-radius: 16px;
        padding: 1rem 1.1rem;
        margin-bottom: .8rem;
    }
    [data-testid="stChatInput"] { border-radius: 16px; }
    [data-testid="stExpander"] {
        border: 1px solid var(--study-border);
        border-radius: 12px;
    }
    [data-testid="stMetric"] {
        border: 1px solid var(--study-border);
        border-radius: 14px;
        padding: 1rem;
        background: var(--study-accent-soft);
    }
    [data-testid="stRadio"] > div { gap: .55rem; }
    [data-testid="stRadio"] label {
        border: 1px solid var(--study-border);
        border-radius: 11px;
        padding: .55rem .8rem;
        transition: border-color 150ms ease, background 150ms ease;
    }
    [data-testid="stRadio"] label:hover {
        border-color: var(--study-accent);
        background: var(--study-accent-soft);
    }

    .study-eyebrow {
        color: var(--study-accent);
        font-size: .73rem;
        font-weight: 800;
        letter-spacing: .13em;
        text-transform: uppercase;
        margin-bottom: .45rem;
    }
    .study-subtitle {
        color: var(--text-color);
        opacity: .68;
        font-size: 1rem;
        margin-top: -.65rem;
        margin-bottom: 1.5rem;
    }
    .study-hero {
        padding: 1.55rem 1.7rem;
        border: 1px solid var(--study-border);
        border-radius: 20px;
        background: linear-gradient(120deg, var(--study-accent-soft), transparent 75%);
        margin-bottom: 1.25rem;
    }
    .study-card {
        border: 1px solid var(--study-border);
        border-radius: 16px;
        padding: 1.05rem 1.1rem;
        min-height: 125px;
        background: var(--study-accent-soft);
    }
    .study-card-icon { font-size: 1.35rem; margin-bottom: .55rem; }
    .study-card-title { font-weight: 700; font-size: 1rem; margin-bottom: .25rem; }
    .study-card-copy { font-size: .84rem; opacity: .72; line-height: 1.45; }
    .study-question-meta {
        opacity: .68;
        font-size: .75rem;
        font-weight: 750;
        letter-spacing: .09em;
        text-transform: uppercase;
        margin-bottom: .45rem;
    }
    .study-question-title {
        font-size: 1.06rem;
        line-height: 1.55;
        font-weight: 650;
        margin-bottom: .85rem;
    }
    @media (max-width: 768px) {
        .block-container { padding: 1rem 1rem 2rem; }
        [data-testid="stTabs"] [data-baseweb="tab-list"] { gap: .1rem; }
        [data-testid="stTabs"] button[role="tab"] { padding: .65rem .7rem; }
        .study-hero { padding: 1.1rem; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="study-eyebrow">YOUR PERSONAL LEARNING WORKSPACE</div>
    <h1 style="margin-top:0">StudyAI</h1>
    <p class="study-subtitle">
        Your documents, your questions, your learning — all in one place.
    </p>
    """,
    unsafe_allow_html=True,
)


# =========================================================
# LOAD MODELS AND DATABASE
# =========================================================

@st.cache_resource
def load_embedder():
    return SentenceTransformer("all-MiniLM-L6-v2")


@st.cache_resource
def get_collection():
    db = chromadb.PersistentClient(path="vector_db")
    return db.get_or_create_collection(name="study_notes")


embedder = load_embedder()
collection = get_collection()


# =========================================================
# TEXT PROCESSING
# =========================================================

def split_into_chunks(text, chunk_size=CHUNK_SIZE, overlap=CHUNK_OVERLAP):
    """Split text into overlapping chunks."""

    text = " ".join((text or "").split())

    if not text:
        return []

    chunks = []
    start = 0
    text_length = len(text)

    while start < text_length:

        end = min(start + chunk_size, text_length)

        if end < text_length:
            boundary = max(
                text.rfind(". ", start, end),
                text.rfind("; ", start, end),
                text.rfind(" ", start, end),
            )

            if boundary > start + int(chunk_size * 0.60):
                end = boundary + 1

        chunk = text[start:end].strip()

        if chunk:
            chunks.append(chunk)

        if end >= text_length:
            break

        start = max(end - overlap, start + 1)

    return chunks


def extract_pdf_pages(file_bytes):
    """Extract text from PDF pages."""

    reader = PdfReader(io.BytesIO(file_bytes))
    pages = []

    for page_num, page in enumerate(reader.pages, start=1):

        page_text = page.extract_text() or ""

        if page_text.strip():
            pages.append((page_text, f"Page {page_num}"))

    return pages


def extract_pptx_slides(file_bytes):
    """Extract text and tables from PowerPoint slides."""

    presentation = Presentation(io.BytesIO(file_bytes))
    slides = []

    for slide_num, slide in enumerate(presentation.slides, start=1):

        slide_parts = []

        for shape in slide.shapes:

            if getattr(shape, "has_text_frame", False):
                shape_text = shape.text.strip()

                if shape_text:
                    slide_parts.append(shape_text)

            if getattr(shape, "has_table", False):

                for row in shape.table.rows:
                    cells = [cell.text.strip() for cell in row.cells]

                    if any(cells):
                        slide_parts.append(" | ".join(cells))

        slide_text = "\n".join(slide_parts)

        if slide_text.strip():
            slides.append((slide_text, f"Slide {slide_num}"))

    return slides


# =========================================================
# ADD AND STORE DOCUMENTS
# =========================================================

def current_user_id():
    user = st.session_state.get("user")
    return user["id"] if user else None


def _owner_filter(extra=None):
    """Restrict a ChromaDB query to the signed-in user's chunks."""
    owner = {"owner": current_user_id()}
    if extra is None:
        return owner
    return {"$and": [owner, extra]}


def add_book(name, file_bytes):
    """Extract, chunk, embed and index a PDF or PPTX for the signed-in user."""
    user_id = current_user_id()

    file_hash = hashlib.sha256(file_bytes).hexdigest()
    lower_name = name.lower()

    try:

        if lower_name.endswith(".pdf"):
            source_sections = extract_pdf_pages(file_bytes)

        elif lower_name.endswith(".pptx"):
            source_sections = extract_pptx_slides(file_bytes)

        else:
            st.sidebar.error("Please upload a PDF or PPTX file.")
            return 0

    except Exception as e:
        st.sidebar.error(f"Could not read {name}: {e}")
        return 0

    docs = []
    metadatas = []
    ids = []

    for section_text, location in source_sections:

        section_chunks = split_into_chunks(section_text)
        safe_location = location.replace(" ", "_")

        for chunk_num, chunk in enumerate(section_chunks, start=1):

            docs.append(chunk)

            metadatas.append({
                "source": name,
                "location": location,
                "chunk_number": chunk_num,
                "file_hash": file_hash,
                "owner": user_id,
            })

            ids.append(
                f"u{user_id}_{name}_{file_hash[:12]}_{safe_location}_{chunk_num}"
            )

    if not docs:
        st.sidebar.error("No readable text found in this document.")
        return 0

    try:
        old_data = collection.get(
            where=_owner_filter({"source": name}),
            include=["metadatas"]
        )

        old_ids = old_data.get("ids", [])

    except Exception:
        old_ids = []

    progress = st.sidebar.progress(
        0.0,
        text="Creating embeddings and indexing..."
    )

    batch_size = 100

    try:

        for batch_start in range(0, len(docs), batch_size):

            batch_end = min(batch_start + batch_size, len(docs))

            embeddings = embedder.encode(
                docs[batch_start:batch_end],
                show_progress_bar=False
            ).tolist()

            collection.upsert(
                ids=ids[batch_start:batch_end],
                documents=docs[batch_start:batch_end],
                embeddings=embeddings,
                metadatas=metadatas[batch_start:batch_end],
            )

            progress.progress(
                batch_end / len(docs),
                text=f"Indexing... {int(batch_end / len(docs) * 100)}%",
            )

        stale_ids = [
            old_id for old_id in old_ids
            if old_id not in set(ids)
        ]

        if stale_ids:
            collection.delete(ids=stale_ids)

    except Exception as e:
        progress.empty()
        st.sidebar.error(f"Could not index document: {e}")
        return 0

    progress.empty()

    # Save the original file and record it in the user's library.
    db.save_document(user_id, name, file_bytes, file_hash, len(docs))

    return len(docs)


# =========================================================
# DOCUMENT LIBRARY
# =========================================================

def list_books():
    """The signed-in user's documents, from the SQLite library."""
    return [doc["name"] for doc in db.list_documents(current_user_id())]


STOPWORDS = {
    "what", "how", "why", "does", "the", "and", "happens",
    "explain", "which", "when", "about", "with", "from",
    "this", "that", "define", "describe", "are", "for",
    "can", "you", "tell", "between", "difference", "give",
    "all", "list", "show", "some", "example", "examples",
    "please", "is", "of", "in", "to", "a", "an", "it",
    "on", "be", "do",
}


def format_context_items(items):

    formatted = []

    for doc, metadata in items:

        location = metadata.get(
            "location",
            f"Page {metadata.get('page', '?')}"
        )

        source = metadata.get("source", "Unknown document")
        formatted.append(f"[{source} · {location}]\n{doc}")

    return "\n\n---\n\n".join(formatted)


# =========================================================
# HYBRID RETRIEVAL - RECIPROCAL RANK FUSION
# =========================================================

def _source_filter(books):
    """Build a ChromaDB filter for one or more selected source documents."""
    if isinstance(books, str):
        books = [books]
    books = [name for name in (books or []) if name]
    if not books:
        return None
    if len(books) == 1:
        return _owner_filter({"source": books[0]})
    return _owner_filter({"source": {"$in": books}})


def find_chunks(query, books, k=12, max_chunks=MAX_CONTEXT_CHUNKS):
    """Hybrid semantic + keyword retrieval across one or more documents."""
    if not query.strip():
        return ""

    source_filter = _source_filter(books)
    if source_filter is None:
        return ""
    if isinstance(books, str):
        books = [books]

    found, semantic_ranks, keyword_hits = {}, {}, {}
    query_embedding = embedder.encode(query).tolist()

    try:
        source_data = collection.get(where=source_filter, include=[])
        source_count = len(source_data.get("ids", []))
    except Exception:
        source_count = 0
    if source_count == 0:
        return ""

    semantic_results = collection.query(
        query_embeddings=[query_embedding],
        n_results=min(k * len(books), source_count),
        where=source_filter,
        include=["documents", "metadatas", "distances"],
    )
    result_ids = semantic_results.get("ids", [[]])[0]
    result_docs = semantic_results.get("documents", [[]])[0]
    result_metas = semantic_results.get("metadatas", [[]])[0]

    for rank, (chunk_id, doc, metadata) in enumerate(
        zip(result_ids, result_docs, result_metas), start=1
    ):
        found[chunk_id] = (doc, metadata)
        semantic_ranks[chunk_id] = rank

    query_words = []
    for word in query.split():
        cleaned = word.strip(" ?.,!:;()'[]{}")
        if len(cleaned) >= 3 and cleaned.lower() not in STOPWORDS:
            if cleaned.lower() not in {w.lower() for w in query_words}:
                query_words.append(cleaned)

    for word in query_words[:12]:
        matched_ids = set()
        for form in {word, word.lower(), word.upper()}:
            try:
                keyword_results = collection.get(
                    where=source_filter,
                    where_document={"$contains": form},
                    limit=max(5, max_chunks),
                    include=["documents", "metadatas"],
                )
            except Exception:
                continue
            for chunk_id, doc, metadata in zip(
                keyword_results.get("ids", []),
                keyword_results.get("documents", []),
                keyword_results.get("metadatas", []),
            ):
                found.setdefault(chunk_id, (doc, metadata))
                matched_ids.add(chunk_id)
        for chunk_id in matched_ids:
            keyword_hits[chunk_id] = keyword_hits.get(chunk_id, 0) + 1

    keyword_order = sorted(
        keyword_hits, key=lambda cid: keyword_hits[cid], reverse=True
    )
    keyword_ranks = {
        cid: rank for rank, cid in enumerate(keyword_order, start=1)
    }

    def rrf_score(cid):
        score = 0.0
        if cid in semantic_ranks:
            score += 1.0 / (60 + semantic_ranks[cid])
        if cid in keyword_ranks:
            score += 1.0 / (60 + keyword_ranks[cid])
        return score

    ranked_ids = sorted(found, key=rrf_score, reverse=True)
    selected_items = [found[cid] for cid in ranked_ids[:max_chunks]]
    return format_context_items(selected_items)


def random_chunks(books, k=15):
    """Sample chunks across all selected documents."""
    source_filter = _source_filter(books)
    if source_filter is None:
        return ""
    data = collection.get(
        where=source_filter,
        include=["documents", "metadatas"],
    )
    pairs = list(zip(data.get("documents", []), data.get("metadatas", [])))
    if not pairs:
        return ""
    picked = random.sample(pairs, min(k, len(pairs)))
    return format_context_items(picked)


# GROQ API
# =========================================================

def ask_llm(prompt):

    if client is None:
        return (
            f"⚠️ Groq client could not be initialized: "
            f"{GROQ_INIT_ERROR}"
        )

    try:

        response = client.chat.completions.create(
            model=LLM_MODEL,
            messages=[
                {"role": "user", "content": prompt}
            ],
            temperature=0.3,
        )

        content = response.choices[0].message.content

        return content or "The AI returned an empty response."

    except Exception as e:

        return f"⚠️ AI service error: {e}"


# =========================================================
# MATHEMATICAL FORMATTING
# =========================================================

def format_math_for_streamlit(text):

    if not isinstance(text, str) or not text:
        return text

    # Convert standard LaTeX delimiters.
    text = re.sub(
        r"\\\((.*?)\\\)",
        lambda m: "$" + m.group(1).strip() + "$",
        text,
        flags=re.DOTALL
    )

    text = re.sub(
        r"\\\[(.*?)\\\]",
        lambda m: "$$" + m.group(1).strip() + "$$",
        text,
        flags=re.DOTALL
    )

    # Remove backticks around mathematical expressions.
    text = re.sub(
        r"`([^`\n]*(?:\\(?:geq?|leq?|neq|times|cdot|approx|equiv)|_[A-Za-z0-9{][^`\n]*))`",
        lambda m: "$" + m.group(1).strip() + "$",
        text
    )

    # Convert parenthesized mathematical expressions.
    math_command = (
        r"\\(?:geq?|leq?|neq|times|cdot|approx|equiv|"
        r"in|notin|rightarrow|leftarrow)"
    )

    math_marker = (
        r"(?:_[A-Za-z0-9{]|\^|"
        + math_command
        + r"|[=<>≤≥≠∈∩])"
    )

    parenthesized_math = re.compile(
        r"\(([^()\n]*" + math_marker + r"[^()\n]*)\)"
    )

    text = parenthesized_math.sub(
        lambda m: "$" + m.group(1).strip() + "$",
        text
    )

    # Repair common plain-text subscripts.
    text = re.sub(
        r"(?<![A-Za-z0-9$])([sf])i(?![A-Za-z0-9])",
        r"$\1_i$",
        text
    )

    text = re.sub(
        r"(?<![A-Za-z0-9$])([sf])j(?![A-Za-z0-9])",
        r"$\1_j$",
        text
    )

    # Repair bare comparison expressions.
    text = re.sub(
        r"(?<![\w$])([sf]_[ij])\s*(\\(?:geq?|leq?)|[≤≥])\s*([sf]_[ij])(?=$|[\s.,;])",
        r"$\1 \2 \3$",
        text
    )

    # Repair an unmatched display delimiter.
    if text.count("$$") % 2:
        text = text.replace("$$", "$", 1)

    return text


# =========================================================
# SIDEBAR - DOCUMENT MANAGEMENT
# =========================================================


# Appearance palettes are selected from the main app header, not the document sidebar.
THEMES = {
    "Dark": {"accent": "#7357E8", "soft": "rgba(115,87,232,.13)", "panel": "#171923", "bg": "#0E1017", "text": "#F4F5FA", "border": "rgba(170,175,195,.22)"},
    "Light": {"accent": "#5B55C8", "soft": "rgba(91,85,200,.10)", "panel": "#FFFFFF", "bg": "#F5F6FA", "text": "#202333", "border": "rgba(50,55,75,.17)"},
    "Forest Green": {"accent": "#269B76", "soft": "rgba(38,155,118,.14)", "panel": "#14231F", "bg": "#0D1512", "text": "#F0F7F3", "border": "rgba(135,185,160,.23)"},
    "Ocean Blue": {"accent": "#2686E8", "soft": "rgba(38,134,232,.14)", "panel": "#14202D", "bg": "#0C131C", "text": "#F1F6FC", "border": "rgba(130,170,210,.24)"},
    "Rose Quartz": {"accent": "#D65F86", "soft": "rgba(214,95,134,.14)", "panel": "#281923", "bg": "#170F15", "text": "#FFF3F7", "border": "rgba(220,155,180,.23)"},
}
if "study_theme" not in st.session_state:
    st.session_state.study_theme = "Dark"
selected_theme = st.session_state.study_theme
palette = THEMES[selected_theme]
st.markdown(
    f"""<style>
    :root {{ --study-accent:{palette['accent']}; --study-accent-soft:{palette['soft']};
      --study-panel:{palette['panel']}; --study-border:{palette['border']}; }}
    .stApp {{ background:{palette['bg']}; color:{palette['text']}; }}
    [data-testid="stSidebar"] {{ background:{palette['panel']}; }}

    .stApp, .stApp [data-testid="stAppViewContainer"] {{
        color: {palette['text']} !important;
    }}
    .stApp p, .stApp li, .stApp label,
    .stApp [data-testid="stMarkdownContainer"],
    .stApp [data-testid="stWidgetLabel"],
    .stApp [data-testid="stCaptionContainer"],
    [data-testid="stSidebar"] p, [data-testid="stSidebar"] label {{
        color: {palette['text']};
    }}
    .stApp [data-baseweb="select"] > div,
    .stApp [data-baseweb="input"] > div,
    .stApp [data-baseweb="textarea"] > div,
    .stApp input, .stApp textarea {{
        background-color: {palette['panel']} !important;
        color: {palette['text']} !important;
        border-color: {palette['border']} !important;
    }}
    .stApp [data-testid="stExpander"],
    .stApp [data-testid="stVerticalBlockBorderWrapper"],
    .stApp [data-testid="stMetric"],
    .stApp [data-testid="stChatMessage"] {{
        border-color: {palette['border']} !important;
    }}
    .stApp [data-testid="stTabs"] button,
    .stApp [data-testid="stRadio"] label {{
        color: {palette['text']} !important;
    }}
    .stApp [data-testid="stFileUploader"] section {{
        background: {palette['panel']} !important;
        color: {palette['text']} !important;
        border-color: {palette['accent']} !important;
    }}
    .stApp .study-subtitle, .stApp .study-card-copy {{
        color: {palette['text']} !important;
        opacity: .78 !important;
    }}
    .stApp [data-testid="stSidebar"] .stButton > button {{
        color: {palette['text']} !important;
        border-color: {palette['border']} !important;
    }}
    .stApp .stButton > button[kind="primary"] {{
        background: {palette['accent']} !important;
        border-color: {palette['accent']} !important;
        color: #FFFFFF !important;
    }}
    </style>""",
    unsafe_allow_html=True,
)

if selected_theme == "Light":
    st.markdown(
        """
        <style>
        /* Consistent light palette: override Streamlit's dark widget defaults too. */
        .stApp, [data-testid="stAppViewContainer"],
        [data-testid="stMain"], [data-testid="stSidebar"] {
            background: #F5F6FA !important;
            color: #202333 !important;
            color-scheme: light !important;
        }
        [data-testid="stSidebar"] > div:first-child {
            background: #FFFFFF !important;
        }
        .stApp h1, .stApp h2, .stApp h3, .stApp h4,
        .stApp p, .stApp li, .stApp label,
        .stApp [data-testid="stMarkdownContainer"],
        .stApp [data-testid="stWidgetLabel"],
        .stApp [data-testid="stCaptionContainer"],
        .stApp [data-testid="stMetricLabel"],
        .stApp [data-testid="stMetricValue"],
        [data-testid="stSidebar"] * {
            color: #202333 !important;
        }
        /* Sidebar library/upload panels and their expander bars. */
        [data-testid="stSidebar"] [data-testid="stExpander"],
        [data-testid="stSidebar"] [data-testid="stVerticalBlockBorderWrapper"] {
            background: #FFFFFF !important;
            border: 1px solid #D9DCE7 !important;
            border-radius: 14px !important;
        }
        [data-testid="stSidebar"] [data-testid="stExpander"] details,
        [data-testid="stSidebar"] [data-testid="stExpander"] summary,
        [data-testid="stSidebar"] [data-testid="stExpander"] summary:hover {
            background: #EEF0F7 !important;
            color: #202333 !important;
        }
        /* Every regular sidebar control gets a light surface and dark text. */
        [data-testid="stSidebar"] .stButton > button,
        [data-testid="stSidebar"] [data-testid="stCheckbox"] > label,
        [data-testid="stSidebar"] [data-testid="stSegmentedControl"] button {
            background: #FFFFFF !important;
            color: #202333 !important;
            border: 1px solid #D5D8E4 !important;
        }
        [data-testid="stSidebar"] .stButton > button:hover,
        [data-testid="stSidebar"] [data-testid="stCheckbox"] > label:hover {
            background: #F0EEFF !important;
            border-color: #5B55C8 !important;
        }
        [data-testid="stSidebar"] .stButton > button[kind="primary"],
        [data-testid="stSidebar"] button[kind="primary"] {
            background: #5B55C8 !important;
            color: #FFFFFF !important;
            border-color: #5B55C8 !important;
        }
        [data-testid="stSidebar"] [data-testid="stCheckbox"] p,
        [data-testid="stSidebar"] [data-testid="stCheckbox"] span,
        [data-testid="stSidebar"] [data-testid="stCheckbox"] div {
            color: #202333 !important;
        }
        /* Inputs, select boxes, multi-select chips and dropdown menus. */
        .stApp input:not([type="checkbox"]):not([type="radio"]), .stApp textarea,
        .stApp [data-baseweb="select"] > div,
        .stApp [data-baseweb="input"] > div,
        .stApp [data-baseweb="textarea"] > div {
            background: #FFFFFF !important;
            color: #202333 !important;
            border-color: #D5D8E4 !important;
        }
        .stApp [data-baseweb="select"] *,
        .stApp [data-baseweb="popover"],
        .stApp [data-baseweb="menu"],
        .stApp [role="listbox"], .stApp [role="option"] {
            background-color: #FFFFFF !important;
            color: #202333 !important;
        }
        .stApp [data-baseweb="tag"] {
            background: #E9E6FF !important;
            color: #29234F !important;
        }
        /* Main cards, chat, metrics, upload zone and tabs. */
        .stApp [data-testid="stVerticalBlockBorderWrapper"],
        .stApp [data-testid="stExpander"],
        .stApp [data-testid="stChatMessage"],
        .stApp [data-testid="stMetric"] {
            background: #FFFFFF !important;
            border-color: #D9DCE7 !important;
        }
        .stApp [data-testid="stTabs"] button,
        .stApp [data-testid="stRadio"] label {
            color: #202333 !important;
        }
        .stApp [data-testid="stFileUploader"] section,
        .stApp [data-testid="stFileUploader"] section * {
            background: #FFFFFF !important;
            color: #202333 !important;
            border-color: #8B7DE8 !important;
        }
        .stApp .study-subtitle, .stApp .study-card-copy {
            color: #50566A !important;
            opacity: 1 !important;
        }
        .stApp .stButton > button[kind="primary"] {
            background: #5B55C8 !important;
            border-color: #5B55C8 !important;
            color: #FFFFFF !important;
        }
        [data-testid="stSidebar"] [data-testid="stSegmentedControl"] [aria-pressed="true"] {
            background: #E9E6FF !important;
            color: #29234F !important;
        }
        .stApp a { color: #5146B8 !important; }
        </style>
        """,
        unsafe_allow_html=True,
    )

# =========================================================
# ACCOUNTS - SIGN IN / CREATE ACCOUNT
# =========================================================

db.init_db()


def claim_legacy_chunks(user_id):
    """Give the first account the documents indexed before accounts existed."""
    try:
        data = collection.get(include=["metadatas"])
    except Exception:
        return 0
    legacy_ids, legacy_metas, legacy_docs = [], [], {}
    for chunk_id, meta in zip(data.get("ids", []), data.get("metadatas", [])):
        if meta and "owner" not in meta:
            new_meta = dict(meta)
            new_meta["owner"] = user_id
            legacy_ids.append(chunk_id)
            legacy_metas.append(new_meta)
            name = meta.get("source")
            if name:
                info = legacy_docs.setdefault(name, {"hash": meta.get("file_hash"), "chunks": 0})
                info["chunks"] += 1
    for start in range(0, len(legacy_ids), 500):
        collection.update(
            ids=legacy_ids[start:start + 500],
            metadatas=legacy_metas[start:start + 500],
        )
    for name, info in legacy_docs.items():
        db.record_existing_document(user_id, name, info["hash"], info["chunks"])
    return len(legacy_docs)


def sign_in(user):
    """Start a clean session for this user."""
    theme = st.session_state.get("study_theme", "Dark")
    for key in list(st.session_state.keys()):
        del st.session_state[key]
    st.session_state.study_theme = theme
    st.session_state.user = user


if "user" not in st.session_state:
    _, auth_col, _ = st.columns([1, 1.4, 1])
    with auth_col:
        st.markdown(
            '<div class="study-app-title">📚 StudyAI</div>'
            '<div class="study-app-subtitle">Sign in to your study space, or create a free account.</div>',
            unsafe_allow_html=True,
        )
        st.write("")
        login_tab, signup_tab = st.tabs(["Sign in", "Create account"])

        with login_tab:
            with st.form("login_form"):
                login_username = st.text_input("Username")
                login_password = st.text_input("Password", type="password")
                login_submit = st.form_submit_button(
                    "Sign in", type="primary", use_container_width=True
                )
            if login_submit:
                user = db.authenticate(login_username, login_password)
                if user:
                    sign_in(user)
                    st.rerun()
                else:
                    st.error("Wrong username or password.")

        with signup_tab:
            with st.form("signup_form"):
                new_full_name = st.text_input("Full name")
                new_email = st.text_input("Email (optional)")
                new_username = st.text_input("Username", help="3-30 characters: letters, numbers, _ . -")
                new_password = st.text_input("Password", type="password", help="At least 8 characters.")
                new_password2 = st.text_input("Confirm password", type="password")
                signup_submit = st.form_submit_button(
                    "Create account", type="primary", use_container_width=True
                )
            if signup_submit:
                if new_password != new_password2:
                    st.error("The two passwords don't match.")
                else:
                    first_account = db.count_users() == 0
                    user, error = db.create_user(
                        new_username, new_password, new_full_name, new_email
                    )
                    if error:
                        st.error(error)
                    else:
                        if first_account:
                            claim_legacy_chunks(user["id"])
                        sign_in(user)
                        st.rerun()
    st.stop()


current_user = st.session_state.user
st.sidebar.title("📚 My Documents")

with st.sidebar.expander(f"👤 {current_user['full_name'] or current_user['username']}", expanded=False):
    st.caption(f"Signed in as **{current_user['username']}**")
    used_mb = db.storage_used(current_user["id"]) / (1024 * 1024)
    st.caption(f"Storage used: {used_mb:.1f} MB")
    with st.form("change_password_form", clear_on_submit=True):
        old_pw = st.text_input("Current password", type="password")
        new_pw = st.text_input("New password", type="password")
        if st.form_submit_button("Change password", use_container_width=True):
            pw_error = db.change_password(current_user["id"], old_pw, new_pw)
            if pw_error:
                st.error(pw_error)
            else:
                st.success("Password changed.")
    if st.button("Log out", use_container_width=True, key="logout_button"):
        theme = st.session_state.get("study_theme", "Dark")
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.session_state.study_theme = theme
        st.rerun()


if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0


with st.sidebar.expander("⬆ Upload a document", expanded=False):
    uploaded = st.file_uploader(
        "PDF or PowerPoint",
        type=["pdf", "pptx"],
        key=f"uploader_{st.session_state.uploader_key}",
        help="Supported formats: PDF and PPTX.",
    )

books = list_books()


# =========================================================
# UPLOAD AND DUPLICATE DETECTION
# =========================================================

if uploaded is not None:

    uploaded_bytes = uploaded.getvalue()

    uploaded_hash = hashlib.sha256(
        uploaded_bytes
    ).hexdigest()

    same_name_exists = uploaded.name in books

    duplicate_names = db.find_documents_by_hash(
        current_user_id(), uploaded_hash
    )

    allow_duplicate = True

    if uploaded.name in duplicate_names:

        st.sidebar.info(
            "This exact version is already indexed."
        )

    elif duplicate_names:

        st.sidebar.warning(
            "Identical content already exists under: "
            + ", ".join(duplicate_names)
        )

        allow_duplicate = st.sidebar.checkbox(
            "Index under this filename too",
            value=False,
            key=f"allow_duplicate_{st.session_state.uploader_key}",
        )

    replace_existing = True

    if same_name_exists:

        replace_existing = st.sidebar.checkbox(
            "Replace existing version",
            value=True,
            key=f"replace_{st.session_state.uploader_key}",
        )

    can_process = (
        uploaded.name not in duplicate_names
        and (not duplicate_names or allow_duplicate)
        and (not same_name_exists or replace_existing)
    )

    if st.sidebar.button(
        "⬆️ Index document" if not same_name_exists
        else "🔄 Replace document",
        type="primary",
        use_container_width=True,
        disabled=not can_process,
    ):

        with st.spinner(
            f"Processing {uploaded.name}..."
        ):

            chunk_count = add_book(
                uploaded.name,
                uploaded_bytes
            )

        if chunk_count > 0:


            st.sidebar.success(
                f"Successfully indexed {uploaded.name}."
            )

            st.session_state.uploader_key += 1
            st.rerun()


# Refresh document list.
books = list_books()

if not books:
    st.sidebar.info("No documents indexed yet. Upload a PDF or PPTX above.")
    st.info("Upload a PDF or PowerPoint presentation in the sidebar to begin.")
    st.stop()

# Select one or several documents directly in the Library.
# Initialise the legacy single-document state BEFORE it is referenced.
# This also makes upgrades safe for users with an existing Streamlit session.
if "active_document_name" not in st.session_state or st.session_state.active_document_name not in books:
    st.session_state.active_document_name = books[0]

# Initialise session values used by the rest of the application.
st.session_state.setdefault("messages", [])
st.session_state.setdefault("submitted", False)
st.session_state.setdefault("uploader_key", 0)

# One checked item = single-document study; several checked items = combined study.
if "study_documents" not in st.session_state:
    st.session_state.study_documents = [st.session_state.active_document_name]
else:
    st.session_state.study_documents = [
        name for name in st.session_state.study_documents if name in books
    ]
    if not st.session_state.study_documents:
        st.session_state.study_documents = [st.session_state.active_document_name]


def _document_checkbox_key(document_name):
    return "study_doc_selected_" + hashlib.sha1(document_name.encode("utf-8")).hexdigest()[:12]


def _sync_document_selection(document_name, checkbox_key, available_books):
    selected_now = [
        name for name in available_books
        if st.session_state.get(_document_checkbox_key(name), False)
    ]
    # Keep at least one source selected so Ask AI and Quiz always have a source.
    if not selected_now:
        st.session_state[checkbox_key] = True
        selected_now = [document_name]
    st.session_state.study_documents = selected_now
    st.session_state.active_document_name = selected_now[0]


# Initialise checkbox state once; subsequent changes are handled by the callback.
for _name in books:
    _key = _document_checkbox_key(_name)
    if _key not in st.session_state:
        st.session_state[_key] = _name in st.session_state.study_documents

with st.sidebar.expander("📚 Library", expanded=True):
    view_col, count_col = st.columns([3, 1], vertical_alignment="center")
    with view_col:
        library_view = st.segmented_control(
            "Document display",
            ["List", "Cards"],
            default="List",
            key="library_view_mode",
            label_visibility="collapsed",
        )
    with count_col:
        st.caption(f"{len(books)} files")

    st.caption("Select one file, or tick several to study them together.")
    for document_name in books:
        file_type = document_name.rsplit(".", 1)[-1].upper() if "." in document_name else "FILE"
        file_icon = "📕" if file_type == "PDF" else "📊" if file_type == "PPTX" else "📄"
        short_name = document_name if len(document_name) <= 34 else document_name[:31] + "…"
        safe_key = hashlib.sha1(document_name.encode("utf-8")).hexdigest()[:12]
        checkbox_key = _document_checkbox_key(document_name)

        if library_view == "Cards":
            with st.container(border=True):
                select_col, delete_col = st.columns([5, 1], vertical_alignment="center")
                with select_col:
                    st.checkbox(
                        f"{file_icon}  {short_name}",
                        key=checkbox_key,
                        on_change=_sync_document_selection,
                        args=(document_name, checkbox_key, tuple(books)),
                    )
                with delete_col:
                    if st.button("🗑", key=f"delete_card_{safe_key}", help=f"Delete {document_name}", use_container_width=True):
                        st.session_state.confirm_delete_document = document_name
                        st.rerun()
        else:
            select_col, delete_col = st.columns([6, 1], vertical_alignment="center")
            with select_col:
                st.checkbox(
                    f"{file_icon}  {short_name}",
                    key=checkbox_key,
                    on_change=_sync_document_selection,
                    args=(document_name, checkbox_key, tuple(books)),
                )
            with delete_col:
                if st.button("🗑", key=f"delete_document_{safe_key}", help=f"Delete {document_name}", use_container_width=True):
                    st.session_state.confirm_delete_document = document_name
                    st.rerun()

    selected_count = len(st.session_state.study_documents)
    st.caption(f"{selected_count} selected · used by Ask AI and Quiz")

    pending_delete = st.session_state.get("confirm_delete_document")
    if pending_delete in books:
        st.warning(f"Delete **{pending_delete}** from your library? This cannot be undone.")
        confirm_col, cancel_col = st.columns(2)
        with confirm_col:
            if st.button("Delete", type="primary", use_container_width=True, key="confirm_document_delete"):
                collection.delete(where=_source_filter([pending_delete]))
                db.delete_document(current_user_id(), pending_delete)
                st.session_state.pop("confirm_delete_document", None)
                remaining = [name for name in books if name != pending_delete]
                st.session_state.study_documents = [name for name in st.session_state.study_documents if name != pending_delete]
                st.session_state.pop(_document_checkbox_key(pending_delete), None)
                if not st.session_state.study_documents and remaining:
                    st.session_state.study_documents = [remaining[0]]
                if st.session_state.get("active_document_name") == pending_delete:
                    st.session_state.active_document_name = (st.session_state.study_documents or remaining or [None])[0]
                st.session_state.messages = []
                st.session_state.pop("quiz", None)
                st.session_state.submitted = False
                st.session_state.pop("current_book", None)
                st.session_state.uploader_key += 1
                st.rerun()
        with cancel_col:
            if st.button("Cancel", use_container_width=True, key="cancel_document_delete"):
                st.session_state.pop("confirm_delete_document", None)
                st.rerun()

# Primary document remains available for legacy single-source state; retrieval uses all checked files.
study_books = list(st.session_state.get("study_documents", []))
if study_books:
    st.session_state.active_document_name = study_books[0]
book = st.session_state.active_document_name

# Reset chat and quiz when switching documents.
if st.session_state.get("current_book") != book:

    st.session_state.current_book = book
    st.session_state.messages = []
    for key in (
        "last_study_context", "last_study_question",
        "understanding_mcq", "understanding_mcq_submitted",
        "understanding_mcq_selected", "understanding_mcq_history",
    ):
        st.session_state.pop(key, None)

    st.session_state.pop("quiz", None)

    st.session_state.submitted = False

    for key in list(st.session_state.keys()):

        if key.startswith("answer_"):
            del st.session_state[key]


# Clear source-dependent study state when the selected document set changes.
selection_signature = tuple(sorted(study_books))
if st.session_state.get("current_study_selection") != selection_signature:
    st.session_state.current_study_selection = selection_signature
    st.session_state.messages = db.load_chat(
        current_user_id(), db.doc_set_key(study_books)
    )
    for key in (
        "last_study_context", "last_study_question",
        "understanding_mcq", "understanding_mcq_submitted",
        "understanding_mcq_selected", "understanding_mcq_history",
        "quiz",
    ):
        st.session_state.pop(key, None)
    st.session_state.submitted = False
    for key in list(st.session_state.keys()):
        if key.startswith("answer_"):
            del st.session_state[key]


# =========================================================
# MAIN APP HEADER + APPEARANCE
# =========================================================

header_title, header_theme = st.columns([5, 1.5], vertical_alignment="center")
with header_title:
    st.markdown(
        '<div class="study-app-title">📚 StudyAI</div>'
        '<div class="study-app-subtitle">Your documents, your questions, your learning — all in one place.</div>',
        unsafe_allow_html=True,
    )
with header_theme:
    selected_theme = st.selectbox(
        "Appearance",
        list(THEMES.keys()),
        index=list(THEMES.keys()).index(st.session_state.study_theme),
        key="main_appearance_picker",
    )
    if selected_theme != st.session_state.study_theme:
        st.session_state.study_theme = selected_theme
        st.rerun()

# =========================================================
# MAIN TABS
# =========================================================

tab_home, tab_ask, tab_quiz = st.tabs([
    "⌂  Home",
    "💬  Ask AI",
    "✎  Quiz"
])


# =========================================================
# HOME DASHBOARD
# =========================================================

with tab_home:
    total_docs = len(books)
    pdf_count = sum(1 for name in books if name.lower().endswith(".pdf"))
    ppt_count = sum(1 for name in books if name.lower().endswith(".pptx"))
    selected_name = book

    st.markdown(
        """
        <div class="study-hero">
            <div class="study-eyebrow">YOUR STUDY SPACE</div>
            <h2 style="margin:0 0 .35rem 0">Learn with confidence.</h2>
            <div style="opacity:.72">Ask questions, practise what you know, and ask questions and check your understanding directly in the conversation.</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("### Your library at a glance")
    metric_a, metric_b, metric_c = st.columns(3)
    metric_a.metric("Documents", total_docs)
    metric_b.metric("PDF files", pdf_count)
    metric_c.metric("PowerPoint files", ppt_count)

    st.markdown("### Choose how you want to study")
    action_a, action_b = st.columns(2)
    with action_a:
        st.markdown(
            '<div class="study-card"><div class="study-card-icon">💬</div>'
            '<div class="study-card-title">Ask AI</div>'
            '<div class="study-card-copy">Get answers grounded in all selected documents, with page or slide references.</div></div>',
            unsafe_allow_html=True,
        )
    with action_b:
        st.markdown(
            '<div class="study-card"><div class="study-card-icon">📝</div>'
            '<div class="study-card-title">Practise with a quiz</div>'
            '<div class="study-card-copy">Generate self-tests from your material and review explanations after submitting.</div></div>',
            unsafe_allow_html=True,
        )

    st.caption(f"Study sources: {len(study_books)} selected in the Library sidebar.")

    st.markdown("### Your progress")
    summary = db.quiz_summary(current_user["id"])
    prog_a, prog_b, prog_c, prog_d = st.columns(4)
    prog_a.metric("Questions asked", db.count_questions_asked(current_user["id"]))
    prog_b.metric("Quizzes taken", summary["quizzes"])
    prog_c.metric(
        "Average quiz score",
        f"{round(summary['correct'] / summary['total'] * 100)}%" if summary["total"] else "—",
    )
    prog_d.metric("Storage used", f"{db.storage_used(current_user['id']) / (1024 * 1024):.1f} MB")

    recent_quizzes = db.quiz_history(current_user["id"], limit=10)
    if recent_quizzes:
        st.markdown("#### Recent quizzes")
        st.dataframe(
            [
                {
                    "Date": row["created_at"][:16].replace("T", " "),
                    "Topic": row["topic"] or "Random sections",
                    "Type": row["question_type"],
                    "Difficulty": row["difficulty"],
                    "Score": f"{row['score']}/{row['total']}",
                    "Percent": round(row["score"] / row["total"] * 100) if row["total"] else 0,
                }
                for row in recent_quizzes
            ],
            hide_index=True,
            use_container_width=True,
        )
    st.markdown("### Your documents")
    for doc_name in books:
        doc_icon = "📕" if doc_name.lower().endswith(".pdf") else "📊"
        st.write(f"{doc_icon}  {doc_name}")


# =========================================================
# ASK TAB
# =========================================================

with tab_ask:

    if not study_books:
        st.warning("Select at least one document from the sidebar to use Ask AI.")
        st.stop()

    if "messages" not in st.session_state:
        st.session_state.messages = []

    if st.button("🧹 Clear chat"):

        st.session_state.messages = []
        db.clear_chat(current_user_id(), db.doc_set_key(study_books))
        for key in (
            "last_study_context", "last_study_question",
            "understanding_mcq", "understanding_mcq_submitted",
            "understanding_mcq_selected", "understanding_mcq_history",
        ):
            st.session_state.pop(key, None)
        st.rerun()

    chat_box = st.container()

    question = st.chat_input(
        "Ask a question about your notes"
    )

    # Display previous messages.
    with chat_box:

        for message in st.session_state.messages:

            with st.chat_message(message["role"]):
                st.markdown(message["content"])

    if question:

        with chat_box:

            with st.chat_message("user"):
                st.markdown(question)

        previous_user_questions = [
            message["content"]
            for message in st.session_state.messages
            if message["role"] == "user"
        ]

        search_text = question

        if previous_user_questions:

            search_text = (
                question + " " + previous_user_questions[-1]
            )

        history = "\n".join(
            f"{message['role']}: {message['content']}"
            for message in st.session_state.messages[-6:]
        )

        with chat_box:

            with st.chat_message("assistant"):

                with st.spinner(
                    "Searching your selected documents and preparing an answer..."
                ):

                    context = find_chunks(
                        search_text,
                        study_books
                    )

                    prompt = f"""You are an accurate and helpful university study assistant.

Answer the student's question using the retrieved study material below.
The material may come from multiple selected PDFs or PowerPoint files.
Use conversation history only to understand follow-up references.
Keep information from different sources distinct when necessary.
The retrieved study material is the evidence for factual answers.

SOURCE ACCURACY:
- Do not invent facts, values, examples, tables, slide contents or page contents.
- Do not claim the original document lacks information when it may simply
  be missing from the retrieved excerpts.
- If the retrieved excerpts do not contain enough information, say so.
- Cite source locations such as (Page 12) or (Slide 8), using only locations
  shown in the retrieved material.

TABLES AND NUMERICAL EXAMPLES:
- Inspect retrieved text for numerical tables, activity schedules,
  frequency lists, formulas and worked examples.
- If a relevant table or example is present, include its actual values
  when the student asks for an example or asks how the method works.
- Do not replace an available numerical example with generic symbols.
- Do not omit relevant rows or columns from a retrieved table.
- If a table is incomplete, say so instead of inventing missing rows.
- You may create a new practice example if requested. Label it clearly
  as an additional example, not as an example from the source.

MATHEMATICAL FORMATTING:
- Use $...$ for inline mathematical expressions.
- Use $$...$$ for standalone equations.
- Format subscripts, superscripts, sets, inequalities and operators
  using valid LaTeX inside dollar delimiters.
- Example: $s_i \\geq f_j$.
- Never display raw LaTeX commands outside math delimiters.
- Never put equations inside backticks.
- Write variables with proper subscripts, such as $s_i$ and $f_i$.
- Avoid placing complex equations inside Markdown table cells.

TABLE FORMATTING:
- Use valid Markdown tables with a header and separator row.
- Keep the same number of columns in every row.
- Keep table cells concise.
- Put detailed reasoning below the table.
- Preserve relevant source table values and labels.

ANSWER STYLE:
- Begin with a direct answer.
- Use headings only when they help organize a longer answer.
- Explain concepts in simple university-level English.
- Use numbered steps for algorithms and procedures.
- Explain why important steps happen.
- Avoid unnecessary repetition and overly long introductions.
- Explain numbered algorithms by their actual concept name.

CONVERSATION HISTORY:
{history}

RETRIEVED STUDY MATERIAL:
{context}

STUDENT QUESTION:
{question}

Provide a relevant, accurate, well-formatted answer.
Do not add a generic example in place of a relevant source example."""

                    answer = ask_llm(prompt)

                    answer = format_math_for_streamlit(
                        answer
                    )

                st.markdown(answer)

                with st.expander(
                    "📄 Notes used for this answer"
                ):

                    if context:
                        st.text(context)
                    else:
                        st.info(
                            "No matching passages were retrieved "
                            "from the selected documents."
                        )

        st.session_state.messages.append({
            "role": "user",
            "content": question
        })

        st.session_state.messages.append({
            "role": "assistant",
            "content": answer
        })

        if not answer.startswith("⚠️"):
            chat_key = db.doc_set_key(study_books)
            db.add_chat_message(current_user_id(), chat_key, "user", question)
            db.add_chat_message(current_user_id(), chat_key, "assistant", answer)

        # Keep the retrieved evidence so follow-up MCQs stay grounded in this source.
        st.session_state.last_study_context = context
        st.session_state.last_study_question = question
        st.session_state.pop("understanding_mcq", None)
        st.session_state.pop("understanding_mcq_submitted", None)
        st.session_state.pop("understanding_mcq_selected", None)

    # Conversational knowledge check: one source-grounded MCQ at a time.
    if st.session_state.get("last_study_context", "").strip():
        st.divider()
        st.markdown("### Check your understanding")
        st.caption("Answer a quick multiple-choice question based on the topic you just discussed.")

        def create_understanding_mcq(source_text, previous_questions=None):
            previous_questions = previous_questions or []
            mcq_prompt = f'''Create ONE clear multiple-choice question to check whether a university student understood the supplied study material.

STRICT SOURCE RULES:
- Use ONLY the supplied material. Do not introduce outside facts.
- Test understanding, application, or interpretation of a concept in the material.
- Do not refer to slide numbers, algorithm numbers, tables, or examples unless their names and details are explicitly included in the source.
- Make four plausible options labelled A, B, C, D.
- Exactly one option must be correct.
- The explanation must briefly explain why the correct answer is right, using the supplied material.
- Avoid repeating these previous questions: {json.dumps(previous_questions[-8:], ensure_ascii=False)}
- Return ONLY valid JSON, no Markdown.

JSON format:
{{
  "question": "Question text",
  "options": {{
    "A": "Option A",
    "B": "Option B",
    "C": "Option C",
    "D": "Option D"
  }},
  "correct_answer": "A",
  "explanation": "Short explanation grounded in the source"
}}

STUDY MATERIAL:
{source_text}'''
            raw = ask_llm(mcq_prompt)
            if not raw or raw.startswith("⚠️"):
                raise ValueError(raw or "The AI returned an empty response.")
            start = raw.find("{")
            end = raw.rfind("}") + 1
            if start < 0 or end <= start:
                raise ValueError("The AI response did not contain valid JSON.")
            data = json.loads(raw[start:end])
            options = data.get("options", {})
            correct = str(data.get("correct_answer", "")).strip().upper()
            if (
                not str(data.get("question", "")).strip()
                or not isinstance(options, dict)
                or any(letter not in options for letter in ("A", "B", "C", "D"))
                or correct not in ("A", "B", "C", "D")
                or not str(data.get("explanation", "")).strip()
            ):
                raise ValueError("The AI returned an incomplete MCQ.")
            return {
                "question": str(data["question"]).strip(),
                "options": {letter: str(options[letter]).strip() for letter in ("A", "B", "C", "D")},
                "correct_answer": correct,
                "explanation": str(data["explanation"]).strip(),
            }

        if st.button("🧠 Ask me an MCQ", type="primary", key="start_understanding_mcq"):
            try:
                with st.spinner("Preparing a question from your study material..."):
                    mcq = create_understanding_mcq(
                        st.session_state.last_study_context,
                        st.session_state.get("understanding_mcq_history", []),
                    )
                st.session_state.understanding_mcq = mcq
                st.session_state.understanding_mcq_submitted = False
                st.session_state.understanding_mcq_selected = None
                st.session_state.understanding_mcq_history = (
                    st.session_state.get("understanding_mcq_history", []) + [mcq["question"]]
                )
                st.rerun()
            except Exception as exc:
                st.error(f"Couldn't generate a source-based question: {exc}")

        mcq = st.session_state.get("understanding_mcq")
        if mcq:
            with st.chat_message("assistant", avatar="🧠"):
                st.markdown("**Quick knowledge check**")
                st.markdown(mcq["question"])
                option_letters = ["A", "B", "C", "D"]
                selected = st.radio(
                    "Choose your answer",
                    option_letters,
                    format_func=lambda letter: f"{letter}. {mcq['options'][letter]}",
                    key=f"understanding_choice_{len(st.session_state.get('understanding_mcq_history', []))}",
                    disabled=st.session_state.get("understanding_mcq_submitted", False),
                )
                if not st.session_state.get("understanding_mcq_submitted", False):
                    if st.button(
                        "Submit answer",
                        type="primary",
                        key=f"submit_understanding_{len(st.session_state.get('understanding_mcq_history', []))}",
                    ):
                        st.session_state.understanding_mcq_selected = selected
                        st.session_state.understanding_mcq_submitted = True
                        st.rerun()
                else:
                    chosen = st.session_state.get("understanding_mcq_selected")
                    if chosen == mcq["correct_answer"]:
                        st.success("Correct! You understood this concept.")
                    else:
                        st.error(
                            f"Not quite. The correct answer is {mcq['correct_answer']}: "
                            f"{mcq['options'][mcq['correct_answer']]}"
                        )
                    st.markdown(f"**Why?** {mcq['explanation']}")
                    if st.button(
                        "Next question →",
                        type="primary",
                        key=f"next_understanding_{len(st.session_state.get('understanding_mcq_history', []))}",
                    ):
                        try:
                            with st.spinner("Preparing your next question..."):
                                next_mcq = create_understanding_mcq(
                                    st.session_state.last_study_context,
                                    st.session_state.get("understanding_mcq_history", []),
                                )
                            st.session_state.understanding_mcq = next_mcq
                            st.session_state.understanding_mcq_history.append(next_mcq["question"])
                            st.session_state.understanding_mcq_submitted = False
                            st.session_state.understanding_mcq_selected = None
                            st.rerun()
                        except Exception as exc:
                            st.error(f"Couldn't generate the next question: {exc}")


# =========================================================
# AI Notes was removed from the main navigation because the previous
# retrieval-based notes panel duplicated the Ask AI workflow. Students can
# request a summary or revision outline directly in Ask AI, grounded in the
# selected source document.


# =========================================================
# QUIZ TAB
# =========================================================

with tab_quiz:

    if not study_books:
        st.warning("Select at least one document from the sidebar to generate a quiz.")
        st.stop()

    topic = st.text_input(
        "Topic (leave empty for random parts of the book)"
    )

    question_type = st.radio(
        "Question type",
        [
            "MCQ only",
            "True/False only",
            "Mixed"
        ],
        horizontal=True,
    )

    number_of_questions = st.slider(
        "Number of questions",
        1,
        10,
        5
    )

    difficulty = st.select_slider(
        "Difficulty",
        options=["Easy", "Medium", "Hard"],
        value="Medium",
        help="Controls the depth of reasoning expected in the questions.",
    )

    timed_quiz = st.toggle(
        "Enable countdown timer",
        value=False,
        help="When enabled, the quiz starts after you press Start timed quiz.",
        key="timed_quiz_toggle",
    )
    timer_minutes = st.select_slider(
        "Time limit",
        options=[5, 10, 15, 20, 30],
        value=10,
        format_func=lambda minutes: f"{minutes} minutes",
        disabled=not timed_quiz,
        key="quiz_timer_duration",
    )

    if st.button("Generate quiz", type="primary", use_container_width=True):

        if question_type == "MCQ only":

            type_rule = (
                'Every question must have "type": "mcq".'
            )

        elif question_type == "True/False only":

            type_rule = (
                'Every question must have "type": "tf".'
            )

        else:

            type_rule = (
                'Use a reasonable mix of "mcq" and "tf" questions.'
            )

        with st.spinner(
            "Finding relevant study material..."
        ):

            if topic.strip():

                quiz_context = find_chunks(
                    topic,
                    study_books,
                    k=20,
                    max_chunks=20
                )

            else:

                quiz_context = random_chunks(
                    study_books,
                    k=15
                )

        if not quiz_context.strip():

            st.error(
                "No study material was retrieved. "
                "Try another topic or re-upload the document."
            )

        else:

            quiz_prompt = f"""You are an expert university-level examination question setter.

Create exactly {number_of_questions} high-quality questions based ONLY on
concepts, methods, definitions, principles and algorithms taught in
the study material below, which may combine multiple selected source documents.
Do not confuse similarly named concepts from different documents.

SUBJECT:
{topic if topic.strip() else "Identify the main topics in the supplied material."}

QUESTION TYPE:
{type_rule}

DIFFICULTY:
{difficulty}
- Easy: definitions, recognition and basic understanding.
- Medium: explain concepts, compare ideas and apply taught methods.
- Hard: multi-step reasoning and problem-solving using only taught concepts.
- Difficulty must not introduce topics or methods absent from the supplied material.

RELEVANCE AND SOURCE RULES:
- Every question must test something genuinely taught in the supplied material.
- Do not introduce unrelated topics or unsupported facts.
- Use the source's actual concept names, not unexplained references such as
  "Algorithm 3", "Figure 2" or "the table above".
- A question must be understandable without looking back at a slide.
- If a question relies on a table, diagram, formula or dataset, include all
  information required to answer it in the question itself.

QUESTION QUALITY:
- Include conceptual understanding and application where the source supports both.
- Avoid asking several questions that test the same fact.
- Do not simply copy sentences from the slides as questions.
- Use clear university-level language.

NEW APPLICATION EXAMPLES:
- For application-based questions, you MUST create a new practice scenario
  rather than copying the exact worked-example values from the slides.
- The new scenario must use the same method or concept taught in the source.
- You may create new activity start/finish times, character frequencies,
  numerical inputs or problem scenarios when the method is explained
  in the supplied material.
- Include every necessary input value in the question.
- Do not claim generated values came from the uploaded slides.
- Check calculations carefully and ensure the answer follows from the
  method taught in the source.
- Do not invent a new algorithm or an untaught concept.

MCQ RULES:
- Each MCQ must have exactly four options labelled A, B, C and D.
- Exactly one option must be correct.
- Distractors must be plausible but clearly incorrect.

TRUE/FALSE RULES:
- Each statement must be clear, unambiguous and answerable from the source.
- Avoid trick wording and unsupported claims.

EXPLANATIONS:
- Explain why the correct answer is correct.
- For numerical/application questions, show the essential reasoning
  or calculation in the explanation.
- Do not add unsupported facts.

FINAL VALIDATION:
Before returning each question, check that it is relevant, self-contained,
solvable, unambiguous and has a correct answer and explanation.
Rewrite any question that fails these checks.

OUTPUT FORMAT:
Return ONLY valid JSON. Do not use Markdown fences or extra commentary.
Use exactly this structure:

{{
  "questions": [
    {{
      "type": "mcq",
      "question": "A complete, self-contained question",
      "options": {{
        "A": "Option A",
        "B": "Option B",
        "C": "Option C",
        "D": "Option D"
      }},
      "answer": "B",
      "explanation": "A clear explanation based on the supplied material."
    }},
    {{
      "type": "tf",
      "question": "A complete true-or-false statement",
      "answer": "True",
      "explanation": "A clear explanation based on the supplied material."
    }}
  ]
}}

Generate exactly {number_of_questions} questions and follow the requested
question type exactly.

STUDY MATERIAL:
{quiz_context}"""

            quiz = None
            last_quiz_error = None

            with st.spinner("Making your quiz..."):

                for attempt in range(2):

                    raw = ask_llm(quiz_prompt)

                    if raw.startswith("⚠️"):
                        st.error(raw)
                        break

                    try:

                        json_start = raw.find("{")
                        json_end = raw.rfind("}") + 1

                        if (
                            json_start == -1
                            or json_end <= json_start
                        ):
                            raise ValueError(
                                "The AI response did not contain JSON."
                            )

                        parsed = json.loads(
                            raw[json_start:json_end]
                        )

                        candidate_questions = parsed.get(
                            "questions",
                            []
                        )

                        if not isinstance(candidate_questions, list):

                            raise ValueError(
                                "The questions field is not a list."
                            )

                        if len(candidate_questions) != number_of_questions:

                            raise ValueError(
                                "The AI returned the wrong number of questions."
                            )

                        # Validate question structure.
                        for q in candidate_questions:

                            if not isinstance(q, dict):
                                raise ValueError(
                                    "A question is not a JSON object."
                                )

                            if q.get("type") not in {"mcq", "tf"}:
                                raise ValueError(
                                    "A question has an invalid type."
                                )

                            if (
                                not q.get("question")
                                or not q.get("answer")
                                or not q.get("explanation")
                            ):
                                raise ValueError(
                                    "A question is missing required text."
                                )

                            if q["type"] == "mcq":

                                options = q.get("options")

                                if (
                                    not isinstance(options, dict)
                                    or not all(
                                        letter in options
                                        for letter in ["A", "B", "C", "D"]
                                    )
                                ):
                                    raise ValueError(
                                        "An MCQ is missing one or more options."
                                    )

                                if q["answer"].strip().upper()[:1] not in {
                                    "A", "B", "C", "D"
                                }:
                                    raise ValueError(
                                        "An MCQ has an invalid answer key."
                                    )

                            elif q["answer"].strip().lower() not in {
                                "true", "false"
                            }:

                                raise ValueError(
                                    "A True/False question has an invalid answer."
                                )

                        # Check requested question types.
                        if (
                            question_type == "MCQ only"
                            and any(
                                q["type"] != "mcq"
                                for q in candidate_questions
                            )
                        ):
                            raise ValueError(
                                "The AI did not follow the MCQ-only instruction."
                            )

                        if (
                            question_type == "True/False only"
                            and any(
                                q["type"] != "tf"
                                for q in candidate_questions
                            )
                        ):
                            raise ValueError(
                                "The AI did not follow the True/False-only instruction."
                            )

                        quiz = candidate_questions
                        break

                    except (
                        json.JSONDecodeError,
                        KeyError,
                        TypeError,
                        ValueError
                    ) as e:

                        quiz = None
                        last_quiz_error = str(e)

            if quiz is None:

                st.error(
                    "Couldn't make a valid quiz after two attempts. "
                    "Please try again. "
                    + (
                        f"Details: {last_quiz_error}"
                        if last_quiz_error
                        else ""
                    )
                )

            else:

                for key in list(st.session_state.keys()):

                    if key.startswith("answer_"):
                        del st.session_state[key]

                st.session_state.quiz = quiz
                st.session_state.submitted = False
                st.session_state.quiz_saved = False
                st.session_state.quiz_meta = {
                    "topic": topic.strip(),
                    "question_type": question_type,
                    "difficulty": difficulty,
                    "documents": list(study_books),
                }
                st.session_state.quiz_timer_enabled = timed_quiz
                st.session_state.quiz_timer_minutes_value = timer_minutes
                # Countdown starts as soon as the generated quiz is displayed.
                st.session_state.quiz_started_at = time.time() if timed_quiz else None
                st.session_state.quiz_deadline = (
                    st.session_state.quiz_started_at + timer_minutes * 60
                    if timed_quiz else None
                )
                st.session_state.quiz_time_expired = False


    # =====================================================
    # DISPLAY GENERATED QUIZ
    # =====================================================

    if "quiz" in st.session_state:

        current_quiz = st.session_state.quiz
        total_questions = len(current_quiz)

        st.divider()
        st.markdown("### Your practice session")
        st.caption(
            f"{total_questions} questions · "
            f"{st.session_state.get('quiz_meta', {}).get('difficulty', difficulty)} difficulty · "
            f"{len(study_books)} source document(s)"
        )

        # Countdown begins immediately after quiz generation completes.
        if st.session_state.get("quiz_timer_enabled", False):
            @st.fragment(run_every="1s")
            def render_quiz_countdown():
                remaining = max(
                    0,
                    int(st.session_state.quiz_deadline - time.time())
                )
                minutes, seconds = divmod(remaining, 60)
                st.markdown(
                    f'<div class="quiz-timer">⏱ Time remaining: {minutes:02d}:{seconds:02d}</div>',
                    unsafe_allow_html=True,
                )
                if remaining <= 0 and not st.session_state.get("submitted", False):
                    st.session_state.submitted = True
                    st.session_state.quiz_time_expired = True
                    st.rerun()

            render_quiz_countdown()

        answered_count = sum(
            1 for i in range(total_questions)
            if st.session_state.get(f"answer_{i}") is not None
        )

        st.progress(
            answered_count / total_questions,
            text=f"{answered_count} of {total_questions} answered"
        )

        for question_index, question_data in enumerate(current_quiz):

            label = (
                "TRUE / FALSE"
                if question_data["type"] == "tf"
                else "MULTIPLE CHOICE"
            )

            with st.container(border=True):

                st.markdown(
                    f'<div class="study-question-meta">'
                    f'QUESTION {question_index + 1:02d} '
                    f'&nbsp;·&nbsp; {label}</div>',
                    unsafe_allow_html=True,
                )

                st.markdown(
                    f'<div class="study-question-title">'
                    f'{html.escape(str(question_data["question"]))}</div>',
                    unsafe_allow_html=True,
                )

                if question_data["type"] == "tf":
                    answer_options = ["True", "False"]
                else:
                    answer_options = [
                        f"{letter}) {question_data['options'][letter]}"
                        for letter in ["A", "B", "C", "D"]
                    ]

                st.radio(
                    "Choose your answer",
                    answer_options,
                    key=f"answer_{question_index}",
                    index=None,
                    label_visibility="collapsed",
                    disabled=(
                        st.session_state.get("submitted", False)
                        or (
                            st.session_state.get("quiz_timer_enabled", False)
                            and st.session_state.get("quiz_started_at") is None
                        )
                    ),
                )

                if st.session_state.get("submitted"):

                    selected = st.session_state.get(
                        f"answer_{question_index}"
                    )
                    correct_answer = question_data["answer"].strip()

                    if question_data["type"] == "mcq":
                        correct_letter = correct_answer.upper()[:1]
                        user_letter = selected[:1] if selected else ""
                        correct_text = question_data["options"].get(
                            correct_letter, correct_answer
                        )
                        correct_display = f"{correct_letter}) {correct_text}"
                    else:
                        correct_letter = correct_answer.lower()
                        user_letter = selected.lower() if selected else ""
                        correct_display = correct_answer

                    if user_letter == correct_letter:
                        st.success("Correct — well done!")
                    else:
                        st.error(f"Not quite. Correct answer: {correct_display}")

                    with st.expander("View explanation", expanded=True):
                        st.write(question_data["explanation"])

        if st.session_state.get("quiz_time_expired", False):
            st.warning("Time is up. Your answers have been submitted automatically.")

        if not st.session_state.get("submitted") and (
            not st.session_state.get("quiz_timer_enabled", False)
            or st.session_state.get("quiz_started_at") is not None
        ):

            if st.button(
                "Submit quiz",
                type="primary",
                use_container_width=True,
            ):
                st.session_state.submitted = True
                st.rerun()

        elif st.session_state.get("submitted", False):

            score = 0
            for question_index, question_data in enumerate(current_quiz):

                selected = st.session_state.get(
                    f"answer_{question_index}"
                )
                correct_answer = question_data["answer"].strip()

                if question_data["type"] == "mcq":
                    correct = (
                        selected[:1] == correct_answer.upper()[:1]
                        if selected else False
                    )
                else:
                    correct = (
                        selected.lower() == correct_answer.lower()
                        if selected else False
                    )

                if correct:
                    score += 1

            percentage = round((score / total_questions) * 100)

            if not st.session_state.get("quiz_saved", False):
                meta = st.session_state.get("quiz_meta", {})
                db.save_quiz_result(
                    current_user_id(),
                    meta.get("documents", study_books),
                    meta.get("topic", ""),
                    meta.get("question_type", ""),
                    meta.get("difficulty", ""),
                    score,
                    total_questions,
                    st.session_state.get("quiz_time_expired", False),
                )
                st.session_state.quiz_saved = True

            st.divider()
            st.markdown("### Your results")

            result_col1, result_col2, result_col3 = st.columns(3)

            result_col1.metric("Score", f"{score}/{total_questions}")
            result_col2.metric("Accuracy", f"{percentage}%")
            result_col3.metric(
                "Unanswered",
                sum(
                    1 for i in range(total_questions)
                    if st.session_state.get(f"answer_{i}") is None
                ),
            )

            if percentage >= 80:
                st.success("Excellent work! You have a strong understanding of this material.")
            elif percentage >= 50:
                st.info("Good effort. Review the explanations to strengthen your understanding.")
            else:
                st.warning("Keep practising. Review the explanations and try another quiz.")

            if st.button("Try another quiz", use_container_width=True):
                st.session_state.pop("quiz", None)
                st.session_state.submitted = False
                st.session_state.quiz_started_at = None
                st.session_state.quiz_deadline = None
                st.session_state.quiz_time_expired = False
                for key in list(st.session_state.keys()):
                    if key.startswith("answer_"):
                        del st.session_state[key]
                st.rerun()



# =========================================================
# FINAL THEME OVERRIDES
# Applied last so Streamlit's built-in widget styles cannot
# reintroduce dark controls while Light mode is selected.
# =========================================================
if st.session_state.get("study_theme") == "Light":
    st.markdown(
        """
        <style>
        :root {
            color-scheme: light !important;
            --primary-color: #5B55C8 !important;
            --background-color: #F5F6FA !important;
            --secondary-background-color: #FFFFFF !important;
            --text-color: #202333 !important;
        }
        html, body, .stApp, [data-testid="stAppViewContainer"],
        [data-testid="stMain"], [data-testid="stMainBlockContainer"],
        [data-testid="stSidebar"], [data-testid="stSidebarContent"],
        [data-testid="stVerticalBlock"], [data-testid="stHorizontalBlock"] {
            color-scheme: light !important;
        }
        .stApp, [data-testid="stAppViewContainer"],
        [data-testid="stMain"], [data-testid="stMainBlockContainer"] {
            background-color: #F5F6FA !important;
            color: #202333 !important;
        }
        [data-testid="stSidebar"], [data-testid="stSidebarContent"],
        [data-testid="stSidebar"] > div {
            background-color: #FFFFFF !important;
            color: #202333 !important;
        }

        /* Make all text readable, including nested widget text and icons. */
        .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5,
        .stApp p, .stApp span, .stApp label, .stApp li,
        .stApp [data-testid="stMarkdownContainer"],
        .stApp [data-testid="stWidgetLabel"],
        .stApp [data-testid="stCaptionContainer"],
        [data-testid="stSidebar"] * {
            color: #202333 !important;
        }
        .stApp [data-testid="stCaptionContainer"] *,
        .stApp small {
            color: #62697B !important;
        }

        /* Sidebar library, expanders and upload panels. */
        [data-testid="stSidebar"] [data-testid="stExpander"],
        [data-testid="stSidebar"] [data-testid="stVerticalBlockBorderWrapper"],
        [data-testid="stSidebar"] [data-testid="stExpander"] details,
        [data-testid="stSidebar"] [data-testid="stExpander"] summary,
        [data-testid="stSidebar"] [data-testid="stExpander"] summary:hover {
            background: #FFFFFF !important;
            color: #202333 !important;
            border-color: #D9DCE7 !important;
        }
        [data-testid="stSidebar"] [data-testid="stFileUploader"],
        [data-testid="stSidebar"] [data-testid="stFileUploader"] section,
        [data-testid="stSidebar"] [data-testid="stFileUploader"] section > div {
            background: #F8F9FC !important;
            color: #202333 !important;
            border-color: #C9CDE0 !important;
        }

        /* Buttons: neutral light surface by default. */
        .stApp .stButton > button,
        .stApp button[kind="secondary"],
        [data-testid="stSidebar"] button {
            background: #FFFFFF !important;
            color: #202333 !important;
            border: 1px solid #D0D4E0 !important;
            box-shadow: none !important;
        }
        .stApp .stButton > button:hover,
        [data-testid="stSidebar"] button:hover {
            background: #F0EEFF !important;
            color: #29234F !important;
            border-color: #8176D9 !important;
        }
        .stApp .stButton > button[kind="primary"],
        .stApp button[kind="primary"] {
            background: #5B55C8 !important;
            color: #FFFFFF !important;
            border-color: #5B55C8 !important;
        }
        .stApp .stButton > button[kind="primary"] *,
        .stApp button[kind="primary"] * {
            color: #FFFFFF !important;
        }

        /* Library checkbox: keep BaseWeb's visible indicator and hide only
           its visually-hidden native input. This prevents the duplicate
           square at the far right of each document row. */
        .stApp [data-testid="stCheckbox"] {
            background: transparent !important;
            color: #202333 !important;
        }
        .stApp [data-testid="stCheckbox"] > label {
            display: flex !important;
            align-items: center !important;
            justify-content: flex-start !important;
            gap: .65rem !important;
            width: 100% !important;
            min-height: 42px !important;
            padding: .45rem .65rem !important;
            box-sizing: border-box !important;
            border: 1px solid #D5D9E5 !important;
            border-radius: 9px !important;
            background: #FFFFFF !important;
            color: #202333 !important;
        }
        .stApp [data-testid="stCheckbox"] > label:hover {
            background: #F4F2FF !important;
            border-color: #8176D9 !important;
        }
        .stApp [data-testid="stCheckbox"] > label p,
        .stApp [data-testid="stCheckbox"] > label span {
            color: #202333 !important;
        }

        /* Hide the native accessibility input without removing it from the
           DOM. The BaseWeb checkbox indicator remains the sole visible box. */
        .stApp [data-testid="stCheckbox"] input[type="checkbox"] {
            position: absolute !important;
            width: 1px !important;
            height: 1px !important;
            padding: 0 !important;
            margin: -1px !important;
            overflow: hidden !important;
            clip: rect(0, 0, 0, 0) !important;
            clip-path: inset(50%) !important;
            white-space: nowrap !important;
            border: 0 !important;
            opacity: 0 !important;
            pointer-events: none !important;
            background: transparent !important;
            box-shadow: none !important;
        }
        .stApp [data-testid="stCheckbox"] [data-baseweb="checkbox"] {
            display: flex !important;
            align-items: center !important;
            justify-content: center !important;
            flex: 0 0 22px !important;
            width: 22px !important;
            height: 22px !important;
            min-width: 22px !important;
            background: transparent !important;
        }
        .stApp [data-testid="stCheckbox"] [role="checkbox"] {
            display: flex !important;
            align-items: center !important;
            justify-content: center !important;
            width: 22px !important;
            height: 22px !important;
            min-width: 22px !important;
            box-sizing: border-box !important;
            border: 2px solid #697386 !important;
            border-radius: 6px !important;
            background: #FFFFFF !important;
            box-shadow: none !important;
        }
        .stApp [data-testid="stCheckbox"] [role="checkbox"][aria-checked="true"],
        .stApp [data-testid="stCheckbox"] [role="checkbox"][aria-checked="mixed"] {
            background: #5B55C8 !important;
            border-color: #5B55C8 !important;
        }
        .stApp [data-testid="stCheckbox"] [role="checkbox"][aria-checked="true"] svg,
        .stApp [data-testid="stCheckbox"] [role="checkbox"][aria-checked="mixed"] svg {
            color: #FFFFFF !important;
            stroke: #FFFFFF !important;
            fill: none !important;
        }
        .stApp [data-testid="stCheckbox"]:has(input[type="checkbox"]:checked) > label {
            background: #F0EEFF !important;
            border-color: #8176D9 !important;
        }

        /* Inputs, chat composer, selectbox and multiselect. */
        .stApp input:not([type="checkbox"]):not([type="radio"]), .stApp textarea,
        .stApp [data-baseweb="input"],
        .stApp [data-baseweb="input"] > div,
        .stApp [data-baseweb="textarea"],
        .stApp [data-baseweb="textarea"] > div,
        .stApp [data-baseweb="select"],
        .stApp [data-baseweb="select"] > div,
        .stApp [data-testid="stChatInput"],
        .stApp [data-testid="stChatInput"] > div,
        .stApp [data-testid="stChatInput"] textarea,
        .stApp [data-testid="stChatInput"] form,
        .stApp [data-testid="stChatInput"] form > div {
            background: #FFFFFF !important;
            color: #202333 !important;
            border-color: #D0D4E0 !important;
            caret-color: #202333 !important;
        }
        .stApp input::placeholder, .stApp textarea::placeholder,
        .stApp [data-testid="stChatInput"] textarea::placeholder {
            color: #73798A !important;
            opacity: 1 !important;
        }
        .stApp [data-baseweb="popover"],
        .stApp [data-baseweb="menu"],
        .stApp [role="listbox"],
        .stApp [role="option"] {
            background: #FFFFFF !important;
            color: #202333 !important;
        }
        .stApp [data-baseweb="tag"] {
            background: #E9E6FF !important;
            color: #29234F !important;
        }

        /* Segmented controls and tabs. */
        .stApp [data-testid="stSegmentedControl"],
        .stApp [data-testid="stSegmentedControl"] > div {
            background: #ECEEF5 !important;
            border-color: #D0D4E0 !important;
        }
        .stApp [data-testid="stSegmentedControl"] button {
            background: #FFFFFF !important;
            color: #30364A !important;
            border-color: #D0D4E0 !important;
        }
        .stApp [data-testid="stSegmentedControl"] button[aria-pressed="true"] {
            background: #E9E6FF !important;
            color: #29234F !important;
            border-color: #8176D9 !important;
        }
        .stApp [data-testid="stTabs"] button {
            color: #30364A !important;
        }

        /* Cards, chat bubbles, bordered containers and expanders. */
        .stApp [data-testid="stVerticalBlockBorderWrapper"],
        .stApp [data-testid="stExpander"],
        .stApp [data-testid="stChatMessage"],
        .stApp [data-testid="stMetric"],
        .stApp [data-testid="stAlert"] {
            background-color: #FFFFFF !important;
            color: #202333 !important;
            border-color: #D9DCE7 !important;
        }
        .stApp a { color: #5146B8 !important; }
    
        /* Final checkbox guard: no visible native input square. */
        .stApp [data-testid="stCheckbox"] input[type="checkbox"] {
            position: absolute !important;
            width: 1px !important;
            height: 1px !important;
            margin: -1px !important;
            padding: 0 !important;
            overflow: hidden !important;
            clip: rect(0, 0, 0, 0) !important;
            clip-path: inset(50%) !important;
            opacity: 0 !important;
            pointer-events: none !important;
            appearance: none !important;
            -webkit-appearance: none !important;
            background: transparent !important;
            border: 0 !important;
            box-shadow: none !important;
        }
    </style>
        """,
        unsafe_allow_html=True,
    )
