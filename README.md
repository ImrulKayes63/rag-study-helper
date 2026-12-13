# 📚 StudyAI — RAG Study Helper

A study app where you create an account, upload your PDF books, lecture slides or photos of notes, then **ask questions**, **take quizzes** and **review flashcards** made from them. Answers come only from your own material, with page and slide numbers.

Built with **Retrieval-Augmented Generation (RAG)**: the app finds the most relevant parts of your files and gives them to an AI model, so answers stay grounded in the text instead of guesses.

CSE299.12 Junior Design Project · Group 5 · North South University

## ▶️ Quick start (Windows, one click)

1. Right-click the zip file and choose **Extract All**.
2. Open the extracted folder and double-click **`setup_and_run.bat`**.
3. The first run needs internet and takes 5–15 minutes. It installs Python 3.12 if your laptop doesn't have it, then the packages. At the end it asks for a free Groq API key from https://console.groq.com/keys.
4. Your browser opens at http://localhost:8501. Create an account and upload a PDF, PowerPoint or a photo of notes (`notes.pdf` is a sample).

Next time, double-click `setup_and_run.bat` again: it starts in seconds. Keep the black window open while you use the app; closing it stops the app.

If Windows shows "Windows protected your PC", click **More info → Run anyway** (the file is a plain text script you can open in Notepad).

## ✨ Features

- **Accounts that stay signed in**: refreshing the page keeps you logged in and on the same tab (30-day session, stored as a hash)
- **Upload PDF, PowerPoint (PPTX) or images (PNG/JPG)**
- **OCR for scanned books**: pages without a text layer, pictures inside slides and photos of notes are read with RapidOCR
- **Ask AI**: chat with follow-up questions, page/slide citations, a "Notes used" panel, and a one-question knowledge check after each answer
- **Ask by voice**: tap the mic in the chat box and speak; Groq's free Whisper model turns it into text (English or Bangla)
- **Saved chats**: a chat list in the sidebar, like a chat app: start a new chat, reopen, rename or delete old ones; the open chat survives a refresh
- **Quizzes**: multiple choice, true/false, **short answer (marked by the AI out of 10)** or mixed; topic or random sections; Easy/Medium/Hard; optional countdown timer
- **Weak-topic tracking**: every question is tagged with a topic; the Home page lists your weakest topics with a *Practise* button
- **Chapter summaries**: pick the pages or slides of a chapter, or a topic, and get short or detailed revision notes with page citations; saved, downloadable as Markdown
- **Flashcards with spaced repetition**: generate cards from your files, or turn quiz mistakes into cards; cards you know come back less often
- **Study several files together**: tick any combination in the Library; your selection is remembered
- **Hybrid search**: meaning-based search (embeddings) plus exact keyword search, merged with reciprocal rank fusion
- **Light and dark theme** (⋮ menu at the top right → Light or Dark)
- **Runs locally or online**: SQLite on your computer, or a free PostgreSQL cloud database when hosted

## 🛠️ Tech stack

| Part | Tool |
|---|---|
| Interface | [Streamlit](https://streamlit.io) 1.68 |
| Reading files | pypdf, python-pptx, pypdfium2 (page images) |
| OCR | RapidOCR (ONNX Runtime) |
| Embeddings | `all-MiniLM-L6-v2` via sentence-transformers (local) or fastembed (online, no PyTorch needed) |
| Search | NumPy cosine similarity + keyword search, RRF fusion |
| AI model | `openai/gpt-oss-120b` via [Groq](https://groq.com) |
| Speech to text | `whisper-large-v3-turbo` via Groq |
| Database | SQLite locally, PostgreSQL online (e.g. [Neon](https://neon.tech) free tier) |
| Passwords | PBKDF2-SHA256, 200,000 iterations, per-user salt |

## ⚙️ How it works

```
UPLOAD:  file → text per page/slide (OCR for scanned pages and pictures)
              → 500-character overlapping chunks → embeddings → chunks table

ASK:     question → embedding → most similar chunks (cosine similarity)
                              + chunks containing the keywords
                              → merged with RRF → sent to the AI with the question
                              → answer with page/slide citations

QUIZ:    topic search (or random chunks) → AI writes questions with a topic label
         → you answer → short answers marked by the AI → score + per-topic results saved

CARDS:   AI writes front/back cards, or quiz mistakes become cards
         → Leitner boxes: "I knew it" moves a card up (1, 3, 7, 14 days), "Still learning" resets it
```

## 🗄️ Database

`db.py` works with SQLite or PostgreSQL. It uses the same SQL for both.

| Table | What it stores |
|---|---|
| `users` | username (case-insensitive), full name, email, salted password hash |
| `sessions` | SHA-256 hash of each login token and its expiry date |
| `documents` | each user's files: name, hash, size, number of chunks |
| `chunks` | the text chunks, their page/slide, owner and embedding (384 numbers as bytes) |
| `conversations` | each saved chat: title, when it was started and last used |
| `chat_messages` | the messages of each chat |
| `quiz_results` | score, total, topic, type and difficulty of every quiz |
| `quiz_answers` | each answered question with its topic and whether it was right (weak topics) |
| `flashcards` | front, back, source location, Leitner box and next review date |
| `summaries` | saved revision notes: file, page range or topic, length |
| `app_settings` | small settings, such as each user's selected files |

Older versions stored chunks in ChromaDB (`vector_db` folder). The first time this version runs, it copies them into the database.

## 🧰 Manual setup (any system)

```bash
git clone https://github.com/ImrulKayes63/rag-study-helper.git
cd rag-study-helper
python -m venv venv
venv\Scripts\activate          # Windows  (source venv/bin/activate on Mac/Linux)
pip install -r requirements.txt
```

Create a file named `.env` with your Groq key ([get one free](https://console.groq.com/keys)):

```
GROQ_API_KEY=your_key_here
```

Then run `streamlit run app.py`.

## ☁️ Host it online for free

1. Create a free PostgreSQL database at [neon.tech](https://neon.tech) and copy its connection string.
2. At [share.streamlit.io](https://share.streamlit.io), create an app from this repository (`app.py`) and pick **Python 3.12** under *Advanced settings*.
3. Under **Secrets**, paste:
   ```toml
   GROQ_API_KEY = "your Groq key"
   DATABASE_URL = "postgresql://...neon.tech/neondb?sslmode=require"
   ```

The online version installs from `pyproject.toml` + `uv.lock`, which use the lighter fastembed package and a headless OpenCV build. It needs no system packages.

## 👥 Team

H M Imrul Kayes Emon · Rebecca Sultana Asha · Al-Shahnewaz Leemon · Tanvir Bin Hossain Arik

Instructor: Omar Ibne Shahid (OISD)

## Look inside the database

Double-click `view_database.bat` (after running `setup_and_run.bat` once). It opens a read-only page in the browser showing every table: users, documents, chats, quiz scores, flashcards and summaries. Passwords appear only as hashes.
