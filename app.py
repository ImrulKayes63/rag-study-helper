import io
import json
import random
import chromadb
import streamlit as st
from dotenv import load_dotenv
from groq import Groq
from pypdf import PdfReader
from sentence_transformers import SentenceTransformer

load_dotenv()
client = Groq()
LLM_MODEL = "openai/gpt-oss-120b"

st.set_page_config(page_title="RAG Study Helper", page_icon="📚")
st.title("📚 RAG Study Helper")


# ---------- load models and database (only once) ----------
@st.cache_resource
def load_embedder():
    return SentenceTransformer("all-MiniLM-L6-v2")


@st.cache_resource
def get_collection():
    db = chromadb.PersistentClient(path="vector_db")   # saved in a folder
    return db.get_or_create_collection("study_notes")


embedder = load_embedder()
collection = get_collection()


# ---------- helper functions ----------
def add_book(name, file_bytes):
    """Read a PDF, cut each page into chunks, save them in the database."""
    reader = PdfReader(io.BytesIO(file_bytes))
    docs, metas, ids = [], [], []

    for page_num, page in enumerate(reader.pages, start=1):
        page_text = page.extract_text() or ""
        start = 0
        while start < len(page_text):
            chunk = page_text[start:start + 500]
            if chunk.strip():
                docs.append(chunk)
                metas.append({"source": name, "page": page_num})
                ids.append(f"{name}_{len(ids)}")
            start += 450

    if not docs:
        return 0

    progress = st.sidebar.progress(0.0, text="Saving to database...")
    batch = 200
    for i in range(0, len(docs), batch):
        embeddings = embedder.encode(docs[i:i + batch]).tolist()
        collection.add(ids=ids[i:i + batch], documents=docs[i:i + batch],
                       embeddings=embeddings, metadatas=metas[i:i + batch])
        done = min((i + batch) / len(docs), 1.0)
        progress.progress(done, text=f"Saving to database... {int(done * 100)}%")
    progress.empty()
    return len(docs)


# FIX 2: cached, so it doesn't reload every chunk on every click
@st.cache_data
def list_books():
    data = collection.get(include=["metadatas"])
    return sorted({m["source"] for m in data["metadatas"]})


STOPWORDS = {"what", "how", "why", "does", "the", "and", "happens", "explain",
             "which", "when", "about", "with", "from", "this", "that", "define",
             "describe", "are", "for", "can", "you", "tell", "between", "difference",
             "give", "all", "list", "show", "some", "example", "examples", "please"}


def find_chunks(query, book, k=6):
    """Hybrid search: meaning-based matches + exact keyword matches."""
    found = {}   # chunk id -> (text, info)

    # FIX 3: meaning search FIRST, so its best results are always kept
    query_embedding = embedder.encode(query).tolist()
    res = collection.query(query_embeddings=[query_embedding], n_results=k,
                           where={"source": book})
    for cid, doc, meta in zip(res["ids"][0], res["documents"][0], res["metadatas"][0]):
        found.setdefault(cid, (doc, meta))

    # then keyword search: chunks that contain the exact word
    for word in query.split():
        word = word.strip("?.,!:;()\"'")
        if len(word) < 3 or word.lower() in STOPWORDS:
            continue
        forms = {word, word.upper()}
        if len(word) >= 5:
            forms.add(word.lower())       # e.g. "Branch" also finds "branch"
        for form in forms:
            res = collection.get(where={"source": book},
                                 where_document={"$contains": form},
                                 limit=3, include=["documents", "metadatas"])
            for cid, doc, meta in zip(res["ids"], res["documents"], res["metadatas"]):
                found.setdefault(cid, (doc, meta))

    items = list(found.values())[:10]      # send at most 10 chunks to the AI
    return "\n\n".join(f"[Page {m['page']}]\n{d}" for d, m in items)


def random_chunks(book, k=8):
    """Pick random chunks from a book (for quizzes with no topic)."""
    data = collection.get(where={"source": book}, include=["documents", "metadatas"])
    pairs = list(zip(data["documents"], data["metadatas"]))
    picked = random.sample(pairs, min(k, len(pairs)))
    return "\n\n".join(f"[Page {m['page']}]\n{d}" for d, m in picked)


# FIX 5: no more red error screens if Groq or the internet fails
def ask_llm(prompt):
    try:
        response = client.chat.completions.create(
            model=LLM_MODEL,
            messages=[{"role": "user", "content": prompt}]
        )
        return response.choices[0].message.content
    except Exception as e:
        return f"⚠️ The AI service had a problem: {e}. Please try again."


# ---------- sidebar: upload and choose books ----------
# FIX 1: a changing key lets us empty the upload box after deleting a book
if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

uploaded = st.sidebar.file_uploader("Upload notes or a book (PDF)", type="pdf",
                                    key=f"uploader_{st.session_state.uploader_key}")

if uploaded is not None and uploaded.name not in list_books():
    with st.spinner(f"Processing {uploaded.name}... (big books take a few minutes)"):
        count = add_book(uploaded.name, uploaded.getvalue())
    list_books.clear()                       # refresh the book list
    if count == 0:
        st.sidebar.error("No text found. This PDF might be scanned.")
    else:
        st.sidebar.success(f"Saved {uploaded.name} ({count} chunks)")

books = list_books()
if not books:
    st.info("👈 Upload a PDF in the sidebar to start.")
    st.stop()

book = st.sidebar.selectbox("📖 Study from", books)

if st.sidebar.button("🗑️ Delete this book"):
    collection.delete(where={"source": book})
    list_books.clear()                       # refresh the book list
    st.session_state.uploader_key += 1       # empty the upload box
    st.rerun()

# EXTRA: start fresh (chat + quiz) when you switch to another book
if st.session_state.get("current_book") != book:
    st.session_state.current_book = book
    st.session_state.messages = []
    st.session_state.pop("quiz", None)
    st.session_state.submitted = False
    for key in list(st.session_state.keys()):
        if key.startswith("answer_"):
            del st.session_state[key]

tab_ask, tab_quiz = st.tabs(["💬 Ask", "📝 Quiz"])


# ---------- ASK TAB (chat with history) ----------
with tab_ask:
    if "messages" not in st.session_state:
        st.session_state.messages = []      # the chat history

    if st.button("🧹 Clear chat"):
        st.session_state.messages = []
        st.rerun()

    chat_box = st.container()               # messages go here, above the input box
    question = st.chat_input("Ask a question about your notes")

    # show all earlier messages
    with chat_box:
        for msg in st.session_state.messages:
            with st.chat_message(msg["role"]):
                st.markdown(msg["content"])

    if question:
        with chat_box:
            with st.chat_message("user"):
                st.markdown(question)

        # for follow-up questions like "explain it simpler",
        # also search using the previous question
        previous = [m["content"] for m in st.session_state.messages if m["role"] == "user"]
        search_text = question + " " + previous[-1] if previous else question

        # the last few messages, so the AI knows what "it" or "that" means
        history = "\n".join(f"{m['role']}: {m['content']}"
                            for m in st.session_state.messages[-6:])

        with chat_box:
            with st.chat_message("assistant"):
                with st.spinner("Thinking..."):
                    context = find_chunks(search_text, book)
                    prompt = f"""Answer the question using ONLY the notes below.
Use the conversation so far to understand follow-up questions.
Mention the page number(s) you used, like (Page 12).
If the notes only partly answer the question, give what they contain
and say the list or answer may be incomplete.
Only if the notes have nothing related, say "I couldn't find that in your notes."

Conversation so far:
{history}

Notes:
{context}

Question: {question}"""
                    answer = ask_llm(prompt)
                st.markdown(answer)
                with st.expander("📄 Notes used for this answer"):
                    st.text(context)

        st.session_state.messages.append({"role": "user", "content": question})
        st.session_state.messages.append({"role": "assistant", "content": answer})


# ---------- QUIZ TAB ----------
with tab_quiz:
    topic = st.text_input("Topic (leave empty for random parts of the book)")
    qtype = st.radio("Question type", ["MCQ only", "True/False only", "Mixed"], horizontal=True)
    num = st.slider("Number of questions", 1, 10, 5)

    if st.button("Generate quiz"):
        if qtype == "MCQ only":
            type_rule = 'Every question must have "type": "mcq".'
        elif qtype == "True/False only":
            type_rule = 'Every question must have "type": "tf".'
        else:
            type_rule = 'Mix both types: about half "mcq" and half "tf".'

        if topic.strip() == "":
            context = random_chunks(book)
        else:
            context = find_chunks(topic, book)

        prompt = f"""Create {num} quiz questions using ONLY the notes below.
{type_rule}

Rules:
- "mcq" questions have 4 options (A, B, C, D) and "answer" is one letter.
- "tf" questions have NO options and "answer" is either "True" or "False".
- Include a mix of true and false statements for "tf" questions.
- Ignore things like page headers, publisher info and table of contents.

Reply with ONLY valid JSON in exactly this format, nothing else:
{{"questions": [
  {{"type": "mcq", "question": "...",
    "options": {{"A": "...", "B": "...", "C": "...", "D": "..."}},
    "answer": "B", "explanation": "..."}},
  {{"type": "tf", "question": "...", "answer": "False", "explanation": "..."}}
]}}

Notes:
{context}"""

        quiz = None
        with st.spinner("Making your quiz..."):
            for attempt in range(2):          # try twice if the JSON is broken
                raw = ask_llm(prompt)
                try:
                    json_part = raw[raw.find("{"): raw.rfind("}") + 1]
                    quiz = json.loads(json_part)["questions"]
                    break
                except Exception:
                    pass

        if quiz is None:
            st.error("Couldn't make the quiz. Please click Generate again.")
        else:
            for key in list(st.session_state.keys()):
                if key.startswith("answer_"):
                    del st.session_state[key]
            st.session_state.quiz = quiz
            st.session_state.submitted = False

    # ----- show the quiz -----
    if "quiz" in st.session_state:
        quiz = st.session_state.quiz
        st.divider()

        for n, q in enumerate(quiz):
            label = "True/False" if q["type"] == "tf" else "MCQ"
            st.markdown(f"**Q{n + 1}. [{label}] {q['question']}**")
            if q["type"] == "tf":
                options = ["True", "False"]
            else:
                options = [f"{letter}) {opt}" for letter, opt in q["options"].items()]
            st.radio("Your answer", options, key=f"answer_{n}",
                     index=None, label_visibility="collapsed")

        if st.button("Submit answers"):
            st.session_state.submitted = True

        # ----- show results -----
        if st.session_state.get("submitted"):
            st.divider()
            score = 0
            for n, q in enumerate(quiz):
                choice = st.session_state.get(f"answer_{n}")
                correct = q["answer"].strip().upper()
                if q["type"] == "mcq":
                    correct = correct[0]      # FIX 4: "B)" or "B) text" -> "B"
                if choice is None:
                    user = ""
                elif q["type"] == "tf":
                    user = choice.upper()
                else:
                    user = choice[0]          # first letter, e.g. "B"
                if user == correct:
                    score += 1
                    st.success(f"Q{n + 1}: Correct ✅")
                else:
                    st.error(f"Q{n + 1}: Wrong ❌ (correct answer: {q['answer']})")
                st.caption(q["explanation"])

            st.subheader(f"Your score: {score} / {len(quiz)}")
