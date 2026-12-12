# 📚 RAG Study Helper

A study app that lets you create an account, upload PDF books, notes or PowerPoint slides, **ask questions about it**, and **generate quizzes** from it. Answers come only from your own material, with page numbers.

Built with **Retrieval-Augmented Generation (RAG)**: the app finds the most relevant parts of your book and gives them to an AI model, so the answers stay grounded in the text instead of guesses.

<!-- Add a screenshot: put an image named screenshot.png in this folder and remove the comment marks below -->
<!-- ![App screenshot](screenshot.png) -->

## ✨ Features

- **User accounts**: sign up and sign in; each student has a private library, chat history and quiz history
- **Upload PDFs and PowerPoint (PPTX)** up to 200 MB (tested with a 134 MB textbook)
- **Ask questions** in a chat, with follow-up questions ("explain it simpler") that keep context
- **Page citations** in every answer, plus a "Notes used" panel showing the exact text retrieved
- **Quiz generator**: MCQ, True/False, or mixed, on a chosen topic or random parts of the book, with scoring and explanations
- **Multiple books**: switch between books or delete one from the sidebar
- **Hybrid search**: meaning-based search (embeddings) combined with exact keyword search, so technical terms are found reliably
- **Saved library**: books are stored locally, so you only process each one once
- **Check your understanding**: after an answer, get a one-question MCQ on the topic you just asked about
- **Progress dashboard**: questions asked, quizzes taken, average score and storage used

## 🛠️ Tech stack

| Part | Tool |
|---|---|
| Interface | [Streamlit](https://streamlit.io) |
| PDF reading | pypdf |
| Embeddings | sentence-transformers (`all-MiniLM-L6-v2`) |
| Vector database | ChromaDB |
| AI model | `openai/gpt-oss-120b` via [Groq](https://groq.com) |
| Accounts and storage | SQLite (`study_helper.db`), passwords hashed with PBKDF2-SHA256 |

## ⚙️ How it works

```
UPLOAD:  PDF → pages → 500-character chunks → embeddings → ChromaDB (vector_db folder)

ACCOUNT: sign up → SQLite users table (salted password hash)
         every chunk in ChromaDB is tagged with its owner, so each user only searches their own files

ASK:     question → embedding → ChromaDB finds the closest chunks
                                 + keyword search adds exact matches
                                 → chunks + question sent to the AI → answer with page numbers

SAVE:    chat messages and quiz scores → SQLite; uploaded files → user_files/<user id>/
```

## 🗄️ Database

`db.py` creates `study_helper.db` (SQLite, built into Python) the first time the app starts:

| Table | What it stores |
|---|---|
| `users` | username, full name, email, salted password hash, sign-up and last-login time |
| `documents` | each user's uploaded files: name, hash, size, number of chunks, where the file is saved |
| `chat_messages` | the Ask AI conversation for each set of selected documents |
| `quiz_results` | score, total, topic, question type and difficulty of every quiz taken |

The first account created also takes over any documents that were indexed before accounts existed.

## 🚀 How to run it

1. **Clone the project**
   ```bash
   git clone https://github.com/ImrulKayes63/rag-study-helper.git
   cd rag-study-helper
   ```

2. **Create and activate a virtual environment**
   ```bash
   python -m venv venv
   venv\Scripts\activate        # Windows
   source venv/bin/activate     # Mac / Linux
   ```

3. **Install the packages**
   ```bash
   pip install -r requirements.txt
   ```

4. **Add your Groq API key**
   Get a free key at [console.groq.com](https://console.groq.com), then create a file named `.env` in the project folder:
   ```
   GROQ_API_KEY=your_key_here
   ```

5. **Start the app**
   ```bash
   streamlit run app.py
   ```
   It opens in your browser at `http://localhost:8501`. Create an account on the first screen.

## 📝 Notes

- Scanned PDFs (images of pages) have no extractable text and can't be processed.
- The first run downloads the embedding model (about 90 MB).
- Your `.env` file, `vector_db` folder, `study_helper.db` and `user_files` folder are excluded from Git by `.gitignore`, so no passwords or private files are uploaded.
