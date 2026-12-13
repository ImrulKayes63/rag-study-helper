"""Shows what is in study_helper.db as a web page (read-only).
Double-click view_database.bat to run it. Passwords appear only as hashes."""
import datetime, html, os, sqlite3, webbrowser

HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(HERE, "study_helper.db")
OUT = os.path.join(HERE, "database_view.html")
ROW_LIMIT = 200

def show(table, column, value):
    if value is None:
        return '<span class="dim">-</span>'
    if isinstance(value, bytes):
        if column == "embedding":
            return f'<span class="dim">{len(value) // 4} numbers</span>'
        return f'<span class="dim">{len(value)} bytes</span>'
    text = str(value)
    if column in ("password_hash", "salt", "token_hash", "file_hash"):
        return f'<code>{html.escape(text[:12])}…</code> <span class="dim">(hash)</span>'
    if len(text) > 160:
        text = text[:160] + "…"
    return html.escape(text)

con = sqlite3.connect(f"file:{DB}?mode=ro", uri=True)
tables = [r[0] for r in con.execute(
    "select name from sqlite_master where type='table' and name not like 'sqlite_%' order by name")]
order = ["users", "documents", "conversations", "chat_messages", "quiz_results",
         "quiz_answers", "flashcards", "summaries", "chunks", "sessions", "app_settings"]
tables.sort(key=lambda t: order.index(t) if t in order else 99)

parts = []
for t in tables:
    cols = [r[1] for r in con.execute(f'pragma table_info("{t}")')]
    total = con.execute(f'select count(*) from "{t}"').fetchone()[0]
    rows = con.execute(f'select * from "{t}" order by rowid desc limit {ROW_LIMIT}').fetchall()
    head = "".join(f"<th>{html.escape(c)}</th>" for c in cols)
    body = "".join("<tr>" + "".join(f"<td>{show(t, c, v)}</td>" for c, v in zip(cols, r)) + "</tr>" for r in rows)
    note = f" (newest {ROW_LIMIT} shown)" if total > ROW_LIMIT else ""
    parts.append(f'<section id="{t}"><h2>{t} <span class="count">{total} row{"" if total == 1 else "s"}{note}</span></h2>'
                 f'<div class="wrap"><table><tr>{head}</tr>{body or "<tr><td class=dim>Empty</td></tr>"}</table></div></section>')

nav = " ".join(f'<a href="#{t}">{t}</a>' for t in tables)
stamp = datetime.datetime.now().strftime("%d %b %Y, %I:%M %p")
page = f"""<!doctype html><html><head><meta charset="utf-8"><title>StudyAI database</title><style>
body{{font-family:Segoe UI,system-ui,sans-serif;margin:0;padding:24px 32px;background:#0f1424;color:#e6e8f2}}
h1{{margin:0 0 4px;font-size:24px}} .sub{{color:#9aa3c0;margin-bottom:16px}}
nav a{{display:inline-block;margin:0 6px 8px 0;padding:4px 10px;border:1px solid #3a4266;border-radius:999px;color:#c9c4ff;text-decoration:none;font-size:13px}}
h2{{font-size:18px;margin:28px 0 8px}} .count{{font-size:13px;color:#9aa3c0;font-weight:400}}
.wrap{{overflow-x:auto;border:1px solid #2c3352;border-radius:10px}}
table{{border-collapse:collapse;width:100%;font-size:13px}} th,td{{padding:7px 10px;border-bottom:1px solid #242a45;text-align:left;vertical-align:top}}
th{{background:#1a2038;position:sticky;top:0}} td{{max-width:420px;overflow-wrap:anywhere}} .dim{{color:#7c84a6}} code{{color:#c9c4ff}}
</style></head><body><h1>StudyAI database</h1>
<div class="sub">study_helper.db, read at {stamp}. Read-only view: nothing here can be changed. Passwords are stored only as hashes.</div>
<nav>{nav}</nav>{''.join(parts)}</body></html>"""
with open(OUT, "w", encoding="utf-8") as f:
    f.write(page)
webbrowser.open("file:///" + OUT.replace("\\", "/"))
