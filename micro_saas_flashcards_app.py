# micro_saas_flashcards_app.py
"""
GUFY Decks — single-file FastAPI + embedded React frontend
- SQLite persistence (gufy.db)
- Endpoints compatible with the React client embedded below
- File upload parsing (PDF/DOCX/TXT)
- Quiz generation + grading
- Export JSON / CSV / PDF
Run:
    uvicorn micro_saas_flashcards_app:app --reload
"""

import io
import re
import uuid
import json
import random
import sqlite3
import os
from typing import List, Optional, Tuple
from datetime import datetime, timedelta

from fastapi import FastAPI, UploadFile, File, Form, Request, HTTPException
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse, PlainTextResponse
from fastapi.middleware.cors import CORSMiddleware

# Document parsing
try:
    from PyPDF2 import PdfReader
except Exception:
    PdfReader = None

try:
    from docx import Document
except Exception:
    Document = None

# PDF export
try:
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfgen import canvas
except Exception:
    letter = None
    canvas = None

# Config
DB_PATH = "gufy.db"
APP_PORT = 8000
UPLOAD_MAX_BYTES = 20 * 1024 * 1024  # 20 MB
APP_TITLE = "GUFY Decks"

app = FastAPI(title=APP_TITLE)

# Allow all during local dev (adjust for production)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


# -----------------------
# Database helpers
# -----------------------
def init_db(path: str = DB_PATH):
    conn = sqlite3.connect(path)
    c = conn.cursor()
    c.execute("""
      CREATE TABLE IF NOT EXISTS decks (
        id TEXT PRIMARY KEY,
        title TEXT NOT NULL,
        created_at TEXT,
        updated_at TEXT
      );
    """)
    c.execute("""
      CREATE TABLE IF NOT EXISTS cards (
        id TEXT PRIMARY KEY,
        deck_id TEXT,
        question TEXT,
        answer TEXT,
        tags TEXT DEFAULT '',
        notes TEXT DEFAULT '',
        created_at TEXT,
        updated_at TEXT
      );
    """)
    c.execute("""
      CREATE TABLE IF NOT EXISTS reviews (
        card_id TEXT PRIMARY KEY,
        interval INTEGER,
        repetitions INTEGER,
        ef REAL,
        due_date TEXT
      );
    """)
    c.execute("""
      CREATE TABLE IF NOT EXISTS review_logs (
        id TEXT PRIMARY KEY,
        card_id TEXT,
        quality INTEGER,
        timestamp TEXT
      );
    """)
    conn.commit()
    conn.close()


def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


init_db(DB_PATH)


# -----------------------
# Utilities: text extraction & parsing
# -----------------------
def extract_text_from_pdf_bytes(b: bytes) -> str:
    if PdfReader is None:
        # fallback to raw decode if PyPDF2 not available
        try:
            return b.decode(errors="ignore")
        except Exception:
            return ""
    try:
        reader = PdfReader(io.BytesIO(b))
        pages = []
        for p in reader.pages:
            try:
                t = p.extract_text() or ""
            except Exception:
                t = ""
            pages.append(t)
        return "\n".join(pages)
    except Exception:
        try:
            return b.decode(errors="ignore")
        except Exception:
            return ""


def extract_text_from_docx_bytes(b: bytes) -> str:
    if Document is None:
        try:
            return b.decode(errors="ignore")
        except Exception:
            return ""
    try:
        tmp = io.BytesIO(b)
        doc = Document(tmp)
        paragraphs = [p.text for p in doc.paragraphs if p.text and p.text.strip()]
        return "\n".join(paragraphs)
    except Exception:
        try:
            return b.decode(errors="ignore")
        except Exception:
            return ""


def md_to_text(md: str) -> str:
    if not md:
        return ""
    text = re.sub(r'\r\n', '\n', md)
    text = re.sub(r'\n\s*\n+', '\n', text)
    return text.strip()


def parse_text_to_cards(text: str, max_cards: int = 500) -> List[dict]:
    text = md_to_text(text)
    if not text:
        return []
    lines = [l.rstrip() for l in text.splitlines() if l.strip() or l == '']
    cards: List[dict] = []
    i = 0
    while i < len(lines) and len(cards) < max_cards:
        line = lines[i].strip()
        # heading
        if re.match(r'^\#{1,6}\s+', line):
            q = re.sub(r'^\#{1,6}\s+', '', line).strip()
            j = i + 1
            ans_lines = []
            while j < len(lines) and not re.match(r'^\#{1,6}\s+', lines[j]):
                if lines[j].strip():
                    ans_lines.append(lines[j].strip())
                j += 1
            if ans_lines:
                a = " ".join(ans_lines)
                cards.append({'q': q, 'a': a})
                i = j
                continue
        # colon split (short key: value)
        if ':' in line and len(line.split(':', 1)[0].split()) <= 8:
            parts = line.split(':', 1)
            q = parts[0].strip()
            a = parts[1].strip() or (lines[i+1].strip() if i+1 < len(lines) else '')
            cards.append({'q': q, 'a': a})
            i += 1
            continue
        # dash split
        if re.search(r'\s-\s', line):
            parts = re.split(r'\s-\s', line, 1)
            if len(parts) >= 2:
                cards.append({'q': parts[0].strip(), 'a': parts[1].strip()})
                i += 1
                continue
        # list item
        if re.match(r'^[-*+]\s+', line):
            q = re.sub(r'^[-*+]\s+', '', line).strip()
            a = ''
            if i + 1 < len(lines) and not re.match(r'^[-*+]|^#{1,6}', lines[i+1]):
                a = lines[i+1].strip()
                i += 1
            cards.append({'q': q, 'a': a or '...'})
            i += 1
            continue
        # sentence split
        sentences = re.split(r'(?<=[.!?])\s+', line)
        if len(sentences) >= 2:
            q = sentences[0].strip()
            a = ' '.join(sentences[1:]).strip()
            if len(q.split()) > 3:
                cards.append({'q': q, 'a': a})
                i += 1
                continue
        # fallback
        words = line.split()
        if len(words) > 10:
            mid = len(words) // 2
            q = ' '.join(words[:mid]) + ' [...]'
            cards.append({'q': q, 'a': line})
        else:
            if i + 1 < len(lines):
                cards.append({'q': line, 'a': lines[i+1].strip()})
                i += 1
            else:
                cards.append({'q': line, 'a': ''})
        i += 1
    # dedupe
    seen = set()
    final: List[dict] = []
    for c in cards:
        key = (c['q'][:160].strip().lower(), c['a'][:160].strip().lower())
        if key not in seen:
            seen.add(key)
            final.append(c)
        if len(final) >= max_cards:
            break
    return final[:max_cards]


def auto_tag_text(text: str, max_tags: int = 6) -> List[str]:
    if not text:
        return []
    text = text.lower()
    words = re.findall(r'\b[a-z]{3,}\b', text)
    stop = set([
        'the','and','for','that','with','this','from','are','was','were','have','has','but','not','you','your',
        'their','they','our','can','will','which','about','when','what','where','how','why','use','used','also',
        'into','than','more','these','those','them','such','each','other','over','study','learn','in','on','at',
    ])
    freq = {}
    for w in words:
        if w in stop: continue
        freq[w] = freq.get(w, 0) + 1
    items = sorted(freq.items(), key=lambda x: (-x[1], x[0]))
    tags = []
    for w, _ in items:
        t = w
        if t.endswith('ies'):
            t = t[:-3] + 'y'
        elif t.endswith('s') and len(t) > 4:
            t = t[:-1]
        if t not in tags:
            tags.append(t)
        if len(tags) >= max_tags:
            break
    return tags


# -----------------------
# SM-2 scheduling helper (utility - kept for future)
# -----------------------
def sm2_update(repetitions: int, ef: float, interval: int, quality: int) -> Tuple[int, float, int, str]:
    if quality < 3:
        repetitions = 0
        interval = 1
    else:
        if repetitions == 0:
            interval = 1
        elif repetitions == 1:
            interval = 6
        else:
            interval = int(round(interval * ef))
        repetitions += 1
    ef = max(1.3, ef + (0.1 - (5 - quality) * (0.08 + (5 - quality) * 0.02)))
    due = (datetime.utcnow() + timedelta(days=interval)).isoformat()
    return repetitions, ef, interval, due


# -----------------------
# API Endpoints (match frontend)
# -----------------------
@app.post("/api/deck/create")
def api_create_deck(title: str = Form(...)):
    deck_id = str(uuid.uuid4())
    now = datetime.utcnow().isoformat()
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("INSERT INTO decks (id, title, created_at, updated_at) VALUES (?, ?, ?, ?)",
                  (deck_id, title.strip(), now, now))
        conn.commit()
    return JSONResponse({"status": "ok", "deck_id": deck_id, "title": title})


@app.get("/api/decks")
def api_list_decks():
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT id, title, created_at, updated_at FROM decks ORDER BY updated_at DESC")
        rows = c.fetchall()
        decks = [{"id": r["id"], "title": r["title"], "created_at": r["created_at"], "updated_at": r["updated_at"]} for r in rows]
    return JSONResponse({"decks": decks})


@app.get("/api/deck/{deck_id}")
def api_get_deck(deck_id: str):
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT id, title FROM decks WHERE id=?", (deck_id,))
        d = c.fetchone()
        if not d:
            raise HTTPException(status_code=404, detail="deck not found")
        c.execute("SELECT id, question, answer, tags, notes, created_at, updated_at FROM cards WHERE deck_id=? ORDER BY created_at", (deck_id,))
        rows = c.fetchall()
        cards = [{"id": r["id"], "question": r["question"], "answer": r["answer"], "tags": (r["tags"] or ''), "notes": (r["notes"] or ''), "created_at": r["created_at"], "updated_at": r["updated_at"]} for r in rows]
    return JSONResponse({"deck": {"id": d["id"], "title": d["title"]}, "cards": cards})


@app.post("/api/deck/{deck_id}/add_card")
def api_add_card(deck_id: str, question: str = Form(...), answer: str = Form(...), tags: str = Form(''), notes: str = Form('')):
    card_id = str(uuid.uuid4())
    now = datetime.utcnow().isoformat()
    with get_conn() as conn:
        c = conn.cursor()
        # ensure deck exists
        c.execute("SELECT id FROM decks WHERE id=?", (deck_id,))
        if not c.fetchone():
            raise HTTPException(status_code=404, detail="deck not found")
        c.execute("INSERT INTO cards (id, deck_id, question, answer, tags, notes, created_at, updated_at) VALUES (?,?,?,?,?,?,?,?)",
                  (card_id, deck_id, question.strip(), answer.strip(), tags.strip(), notes.strip(), now, now))
        c.execute("INSERT OR REPLACE INTO reviews (card_id, interval, repetitions, ef, due_date) VALUES (?,?,?,?,?)",
                  (card_id, 1, 0, 2.5, now))
        conn.commit()
    return JSONResponse({"status": "ok", "card_id": card_id})


@app.post("/api/card/edit")
def api_edit_card(card_id: str = Form(...), question: str = Form(...), answer: str = Form(...), tags: str = Form(''), notes: str = Form('')):
    now = datetime.utcnow().isoformat()
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("UPDATE cards SET question=?, answer=?, tags=?, notes=?, updated_at=? WHERE id=?", (question.strip(), answer.strip(), tags.strip(), notes.strip(), now, card_id))
        conn.commit()
    return JSONResponse({"status": "ok", "card_id": card_id})


@app.post("/api/card/delete")
def api_delete_card(card_id: str = Form(...)):
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("DELETE FROM cards WHERE id=?", (card_id,))
        c.execute("DELETE FROM reviews WHERE card_id=?", (card_id,))
        c.execute("DELETE FROM review_logs WHERE card_id=?", (card_id,))
        conn.commit()
    return JSONResponse({"status": "ok", "card_id": card_id})


@app.post("/api/deck/delete")
def api_delete_deck(deck_id: str = Form(...)):
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT id FROM cards WHERE deck_id=?", (deck_id,))
        rows = c.fetchall()
        for r in rows:
            cid = r["id"]
            c.execute("DELETE FROM reviews WHERE card_id=?", (cid,))
            c.execute("DELETE FROM review_logs WHERE card_id=?", (cid,))
        c.execute("DELETE FROM cards WHERE deck_id=?", (deck_id,))
        c.execute("DELETE FROM decks WHERE id=?", (deck_id,))
        conn.commit()
    return JSONResponse({"status": "ok", "deck_id": deck_id})


# -----------------------
# Upload/import
# -----------------------
@app.post("/api/upload")
async def api_upload(file: UploadFile = File(...), deck_id: Optional[str] = Form(None), new_deck_title: Optional[str] = Form(None), default_tags: Optional[str] = Form('')):
    content = await file.read()
    if len(content) > UPLOAD_MAX_BYTES:
        raise HTTPException(status_code=413, detail=f"File too large (limit {UPLOAD_MAX_BYTES} bytes)")

    filename = (file.filename or "").lower()
    text = ""
    if (filename.endswith(".pdf") or file.content_type == "application/pdf") and PdfReader is not None:
        text = extract_text_from_pdf_bytes(content)
    elif (filename.endswith(".docx") or file.content_type in ("application/vnd.openxmlformats-officedocument.wordprocessingml.document",)) and Document is not None:
        text = extract_text_from_docx_bytes(content)
    else:
        try:
            text = content.decode(errors="ignore")
        except Exception:
            text = ""

    cards = parse_text_to_cards(text, max_cards=800)

    now = datetime.utcnow().isoformat()
    with get_conn() as conn:
        c = conn.cursor()
        if deck_id:
            c.execute("SELECT id FROM decks WHERE id=?", (deck_id,))
            if not c.fetchone():
                raise HTTPException(status_code=404, detail="deck not found")
        else:
            title = (new_deck_title.strip() if new_deck_title and new_deck_title.strip() else (file.filename or "Imported Deck"))
            deck_id = str(uuid.uuid4())
            c.execute("INSERT INTO decks (id, title, created_at, updated_at) VALUES (?, ?, ?, ?)", (deck_id, title, now, now))

        auto_tags = auto_tag_text(text, max_tags=6)
        merged_default = ','.join([t.strip() for t in (default_tags or '').split(',') if t.strip()])
        merged_tags = ','.join([t for t in (merged_default + ',' + ','.join(auto_tags)).split(',') if t.strip()])

        count = 0
        for cc in cards:
            q = cc.get('q', '').strip()
            a = cc.get('a', '').strip()
            if not q and not a:
                continue
            cid = str(uuid.uuid4())
            c.execute("INSERT INTO cards (id, deck_id, question, answer, tags, notes, created_at, updated_at) VALUES (?,?,?,?,?,?,?,?)",
                      (cid, deck_id, q, a, merged_tags, '', now, now))
            c.execute("INSERT OR REPLACE INTO reviews (card_id, interval, repetitions, ef, due_date) VALUES (?,?,?,?,?)",
                      (cid, 1, 0, 2.5, now))
            count += 1
        c.execute("UPDATE decks SET updated_at=? WHERE id=?", (now, deck_id))
        conn.commit()
    return JSONResponse({"status": "ok", "deck_id": deck_id, "created": count, "suggested_tags": auto_tags})


# -----------------------
# Tags & cards by tag
# -----------------------
@app.get("/api/tags")
def api_tags():
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT tags FROM cards")
        rows = c.fetchall()
    tag_counts = {}
    for r in rows:
        t = r["tags"]
        if not t:
            continue
        for tag in [x.strip() for x in t.split(',') if x.strip()]:
            tag_counts[tag] = tag_counts.get(tag, 0) + 1
    items = [{"tag": k, "count": v} for k, v in sorted(tag_counts.items(), key=lambda x: -x[1])]
    return JSONResponse({"tags": items})


@app.get("/api/cards_by_tag")
def api_cards_by_tag(tag: str):
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT id, deck_id, question, answer, tags, notes FROM cards WHERE tags LIKE ?", (f'%{tag}%',))
        rows = c.fetchall()
    cards = [{"id": r["id"], "deck_id": r["deck_id"], "question": r["question"], "answer": r["answer"], "tags": r["tags"], "notes": r["notes"]} for r in rows]
    return JSONResponse({"cards": cards})


# -----------------------
# Quiz generation & grading (in-memory store)
# -----------------------
QUIZZES = {}


@app.post("/api/quiz/generate")
def api_generate_quiz(deck_id: str = Form(...), num_questions: int = Form(10), qtype: str = Form('mixed')):
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT id, question, answer FROM cards WHERE deck_id=?", (deck_id,))
        rows = c.fetchall()
    if not rows:
        raise HTTPException(status_code=404, detail="no cards found")
    cards = [{"id": r["id"], "q": r["question"], "a": r["answer"]} for r in rows]
    sample = random.sample(cards, min(num_questions, len(cards)))
    qlist = []
    for card in sample:
        if qtype == 'mcq' or (qtype == 'mixed' and random.random() < 0.6):
            distractors = [c['a'] for c in cards if c['id'] != card['id'] and c['a'].strip()]
            distractors = list(dict.fromkeys(distractors))
            choices = random.sample(distractors, min(3, len(distractors))) if distractors else []
            choices.append(card['a'])
            random.shuffle(choices)
            qlist.append({'card_id': card['id'], 'type': 'mcq', 'q': card['q'], 'choices': choices, 'answer': card['a']})
        else:
            qlist.append({'card_id': card['id'], 'type': 'short', 'q': card['q'], 'answer': card['a']})
    quiz_id = str(uuid.uuid4())
    QUIZZES[quiz_id] = {'deck_id': deck_id, 'questions': qlist, 'created': datetime.utcnow().isoformat()}
    public = [{k: v for k, v in q.items() if k != 'answer'} for q in qlist]
    return JSONResponse({"quiz_id": quiz_id, "questions": public})


@app.get("/api/quiz/{quiz_id}")
def api_get_quiz(quiz_id: str):
    q = QUIZZES.get(quiz_id)
    if not q:
        raise HTTPException(status_code=404, detail="not found")
    public = [{k: v for k, v in item.items() if k != 'answer'} for item in q['questions']]
    return JSONResponse({"quiz_id": quiz_id, "questions": public})


@app.post("/api/quiz/grade/{quiz_id}")
def api_grade_quiz(quiz_id: str, payload: str = Form(...)):
    q = QUIZZES.get(quiz_id)
    if not q:
        raise HTTPException(status_code=404, detail="not found")
    try:
        data = json.loads(payload)
    except Exception:
        raise HTTPException(status_code=400, detail="invalid payload")
    answers = data.get('answers', [])
    total = len(q['questions'])
    correct = 0
    results = []
    for item in q['questions']:
        card_id = item['card_id']
        user_ans = ''
        found = next((x for x in answers if x.get('card_id') == card_id), None)
        if found:
            user_ans = (found.get('response') or '').strip()
        if item['type'] == 'mcq':
            is_correct = (user_ans == item['answer'])
            if is_correct:
                correct += 1
            results.append({'card_id': card_id, 'type': 'mcq', 'question': item['q'], 'selected': user_ans, 'correct_answer': item['answer'], 'correct': is_correct})
        else:
            ref = (item['answer'] or '').strip().lower()
            resp = user_ans.lower()
            is_correct = False
            if resp == ref or resp in ref or ref in resp:
                is_correct = True
            else:
                rset = set(re.findall(r'\w+', ref)); pset = set(re.findall(r'\w+', resp))
                if rset and pset and (len(rset & pset) / max(1, len(rset))) >= 0.6:
                    is_correct = True
            if is_correct:
                correct += 1
            results.append({'card_id': card_id, 'type': 'short', 'question': item['q'], 'response': user_ans, 'correct_answer': item['answer'], 'correct': is_correct})
    score = int(round(100 * (correct / total))) if total else 0
    return JSONResponse({"score": score, "total": total, "correct": correct, "results": results})


# -----------------------
# Analytics
# -----------------------
@app.get("/api/stats")
def api_stats():
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT COUNT(*) as cnt FROM decks")
        decks_cnt = c.fetchone()["cnt"]
        c.execute("SELECT COUNT(*) as cnt FROM cards")
        cards_cnt = c.fetchone()["cnt"]
        c.execute("SELECT tags FROM cards")
        rows = c.fetchall()
    tag_counts = {}
    for r in rows:
        t = r["tags"]
        if not t:
            continue
        for tag in [x.strip() for x in t.split(',') if x.strip()]:
            tag_counts[tag] = tag_counts.get(tag, 0) + 1
    popular = sorted([{'tag': k, 'count': v} for k, v in tag_counts.items()], key=lambda x: -x['count'])[:10]
    return JSONResponse({"decks": decks_cnt, "cards": cards_cnt, "top_tags": popular})


# -----------------------
# Export endpoints
# -----------------------
@app.get("/api/export/deck/{deck_id}/json")
def export_deck_json(deck_id: str):
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT title FROM decks WHERE id=?", (deck_id,))
        r = c.fetchone()
        if not r:
            raise HTTPException(status_code=404, detail="deck not found")
        title = r["title"]
        c.execute("SELECT id, question, answer, tags, notes, created_at FROM cards WHERE deck_id=?", (deck_id,))
        rows = c.fetchall()
    deck = {"id": deck_id, "title": title, "cards": []}
    for r in rows:
        deck["cards"].append({"id": r["id"], "question": r["question"], "answer": r["answer"], "tags": r["tags"], "notes": r["notes"], "created_at": r["created_at"]})
    content = json.dumps(deck, indent=2)
    safe_name = re.sub(r'[^0-9A-Za-z_.-]', '_', title)[:40]
    headers = {"Content-Disposition": f'attachment; filename="{safe_name}_deck.json"'}
    return StreamingResponse(io.BytesIO(content.encode()), media_type="application/json", headers=headers)


@app.get("/api/export/deck/{deck_id}/csv")
def export_deck_csv(deck_id: str):
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT title FROM decks WHERE id=?", (deck_id,))
        r = c.fetchone()
        if not r:
            raise HTTPException(status_code=404, detail="deck not found")
        title = r["title"]
        c.execute("SELECT id, question, answer, tags, notes, created_at FROM cards WHERE deck_id=?", (deck_id,))
        rows = c.fetchall()
    out = io.StringIO()
    out.write("id,question,answer,tags,notes,created_at\n")
    for r in rows:
        q = (r["question"] or "").replace('"', '""')
        a = (r["answer"] or "").replace('"', '""')
        tags = (r["tags"] or "").replace('"', '""')
        notes = (r["notes"] or "").replace('"', '""')
        created = r["created_at"] or ""
        out.write(f'"{r["id"]}","{q}","{a}","{tags}","{notes}","{created}"\n')
    safe_name = re.sub(r'[^0-9A-Za-z_.-]', '_', title)[:40]
    headers = {"Content-Disposition": f'attachment; filename="{safe_name}_deck.csv"'}
    return StreamingResponse(io.BytesIO(out.getvalue().encode()), media_type="text/csv", headers=headers)


@app.get("/api/export/deck/{deck_id}/pdf")
def export_deck_pdf(deck_id: str):
    if canvas is None or letter is None:
        raise HTTPException(status_code=501, detail="PDF export requires reportlab (not installed)")
    with get_conn() as conn:
        c = conn.cursor()
        c.execute("SELECT title FROM decks WHERE id=?", (deck_id,))
        r = c.fetchone()
        if not r:
            raise HTTPException(status_code=404, detail="deck not found")
        title = r["title"]
        c.execute("SELECT question, answer FROM cards WHERE deck_id=?", (deck_id,))
        rows = c.fetchall()
    buffer = io.BytesIO()
    p = canvas.Canvas(buffer, pagesize=letter)
    width, height = letter
    y = height - 40
    p.setFont("Helvetica-Bold", 14)
    p.drawString(40, y, f"{title} — {APP_TITLE}")
    p.setFont("Helvetica", 10)
    y -= 28
    for idx, r in enumerate(rows, start=1):
        q = (r["question"] or "")
        a = (r["answer"] or "")
        p.drawString(40, y, f"{idx}. Q: {q}"[:1000])
        y -= 14
        p.drawString(60, y, f"A: {a}"[:1000])
        y -= 20
        if y < 80:
            p.showPage()
            y = height - 40
    p.save()
    buffer.seek(0)
    safe_name = re.sub(r'[^0-9A-Za-z_.-]', '_', title)[:40]
    headers = {"Content-Disposition": f'attachment; filename="{safe_name}_deck.pdf"'}
    return StreamingResponse(buffer, media_type="application/pdf", headers=headers)


# -----------------------
# Embedded frontend (full React single-file)
# -----------------------
def render_frontend() -> str:
    # Use a plain triple-quoted string. Keep {{APP_TITLE}} replaced by Python format later.
    html = r"""
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>GUFY Decks</title>

<link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;600;700;800&family=Lora:wght@400;700&display=swap" rel="stylesheet">

<style>
:root{
  --bg:#f4f7f9;
  --panel:#ffffff;
  --muted:#6b7280;
  --text:#071428;
  --accent-1:#8b0f2e;
  --accent-2:#047481;
  --card-radius:14px;
  --shadow-1: 10px 12px 20px rgba(9,23,44,0.06);
  --soft-highlight: -6px -6px 12px rgba(255,255,255,0.9);
}
*{box-sizing:border-box}
html,body,#root{height:100%}
body{margin:0;background:linear-gradient(180deg,var(--bg), #ffffff);font-family:Inter, system-ui, -apple-system; color:var(--text); -webkit-font-smoothing:antialiased}
.container{max-width:1200px;margin:28px auto;padding:18px}
.header{display:flex;align-items:center;justify-content:space-between;gap:12px;margin-bottom:18px}
.brand{display:flex;align-items:center;gap:12px}
.logo{width:56px;height:56px;border-radius:12px;display:flex;align-items:center;justify-content:center;color:white;font-weight:800;font-size:18px}
.logo.grad{background:linear-gradient(135deg,var(--accent-1),var(--accent-2));box-shadow:var(--shadow-1), var(--soft-highlight)}
.title{font-weight:800;font-size:18px}
.subtitle{font-size:12px;color:var(--muted)}
.controls{display:flex;gap:10px;align-items:center}
.btn{padding:10px 14px;border-radius:12px;border:none;cursor:pointer;font-weight:700;box-shadow:var(--shadow-1)}
.btn.primary{background:linear-gradient(135deg,var(--accent-1),var(--accent-2));color:white}
.btn.ghost{background:transparent;border:1px solid rgba(9,23,44,0.06);color:var(--text)}
.grid{display:grid;grid-template-columns:320px 1fr;gap:20px;align-items:start}
.panel{background:var(--panel);padding:16px;border-radius:var(--card-radius);box-shadow:var(--shadow-1)}
.left-col{min-height:320px}
.deck-list{margin-top:12px}
.deck-item{padding:12px;border-radius:10px;background:linear-gradient(180deg,#fbfdff,#f3f6fa);display:flex;justify-content:space-between;align-items:center;margin-bottom:10px}
.deck-meta{font-size:13px;color:var(--muted)}
.search-input{padding:10px;border-radius:10px;border:1px solid rgba(9,23,44,0.06);width:100%}
.main-panel{padding:14px;border-radius:var(--card-radius);background:linear-gradient(180deg,#ffffff,#fbfdff);min-height:360px}
.study-card-area{background:linear-gradient(180deg,#0f1724,#121827);color:white;padding:26px;border-radius:14px;min-height:240px;display:flex;flex-direction:column;justify-content:center;align-items:center;box-shadow:inset 6px 6px 18px rgba(0,0,0,0.3), -6px -6px 14px rgba(255,255,255,0.02)}
.card-q{font-family:Lora,serif;font-weight:700;font-size:20px;text-align:center;margin-bottom:12px}
.card-a{font-size:15px;text-align:center;opacity:0.95;margin-top:10px}
.controls-row{display:flex;gap:10px;margin-top:14px}
.small{font-size:13px;color:var(--muted)}
.modal-backdrop{position:fixed;left:0;top:0;right:0;bottom:0;display:none;align-items:center;justify-content:center;background:rgba(2,6,23,0.45);z-index:9998}
.modal-backdrop.show{display:flex}
.modal{width:880px;background:linear-gradient(180deg,#ffffff,#fbfdff);padding:18px;border-radius:12px;max-height:86vh;overflow:auto;box-shadow:var(--shadow-1);position:relative}
.modal .close{position:absolute;right:12px;top:12px}
.quiz-root{width:100%}
.quiz-question{padding:10px;border-radius:10px;background:#fff;margin-bottom:10px}
.flip-card{perspective:1000px}
.flip-inner{position:relative;width:100%;height:260px;transition:transform 0.6s;transform-style:preserve-3d}
.flip-inner.is-flipped{transform:rotateY(180deg)}
.flip-front, .flip-back{position:absolute;width:100%;height:100%;backface-visibility:hidden;left:0;top:0;padding:20px;border-radius:12px}
.flip-front{background:linear-gradient(180deg,#ffffff,#f3f6fa);color:var(--text);display:flex;align-items:center;justify-content:center}
.flip-back{background:linear-gradient(180deg,#0b1220,#121826);color:white;transform:rotateY(180deg);display:flex;align-items:center;justify-content:center}
.footer{margin-top:20px;display:flex;justify-content:space-between;align-items:center}
.stats{display:flex;gap:10px;align-items:center}
.tag-pill{padding:6px 8px;border-radius:999px;background:#eef8fb;color:#036;font-size:12px;margin-right:6px}
.empty{padding:32px;text-align:center;color:var(--muted)}
.responsive-row{display:flex;gap:10px;flex-wrap:wrap}
@media (max-width:900px){
  .grid{grid-template-columns:1fr}
  .logo{width:48px;height:48px}
  .modal{width:92%}
}
</style>
</head>
<body>
<div id="root"></div>

<!-- React (UMD) -->
<script crossorigin src="https://unpkg.com/react@18/umd/react.development.js"></script>
<script crossorigin src="https://unpkg.com/react-dom@18/umd/react-dom.development.js"></script>

<script>
(function(){
  const e = React.createElement;
  const {useState, useEffect, useRef} = React;

  // small helper fetch
  async function jfetch(url, opts){
    const res = await fetch(url, opts);
    const txt = await res.text();
    try { return JSON.parse(txt); } catch(e) { return {error:'invalid-json', raw:txt, status:res.status}; }
  }

  function formatDate(iso){
    if(!iso) return '';
    try{
      const d = new Date(iso);
      return d.toLocaleString();
    }catch(e){ return iso; }
  }

  function App(){
    const [decks, setDecks] = useState([]);
    const [selectedDeck, setSelectedDeck] = useState(null);
    const [cards, setCards] = useState([]);
    const [studyIndex, setStudyIndex] = useState(0);
    const [flipped, setFlipped] = useState(false);
    const [modalHtml, setModalHtml] = useState(null);
    const [showModal, setShowModal] = useState(false);
    const [stats, setStats] = useState({decks:0,cards:0,top_tags:[]});
    const [owner, setOwner] = useState(localStorage.getItem('gufy_name') || '');
    const [search, setSearch] = useState('');
    const modalRootRef = useRef(null);

    useEffect(()=>{ refreshDecks(); refreshStats(); }, []);

    async function refreshStats(){
      const data = await jfetch('/api/stats');
      if(!data.error) setStats(data);
    }

    async function refreshDecks(){
      const data = await jfetch('/api/decks');
      if(!data.error) setDecks(data.decks || []);
    }

    async function loadDeck(id){
      const data = await jfetch('/api/deck/' + encodeURIComponent(id));
      if(!data.error){
        setSelectedDeck(data.deck);
        setCards(data.cards || []);
        setStudyIndex(0);
        setFlipped(false);
      }
    }

    function openModal(innerHtml){
      setModalHtml(innerHtml);
      setShowModal(true);
      document.body.style.overflow = 'hidden';
    }
    function closeModal(){
      setShowModal(false);
      setModalHtml(null);
      document.body.style.overflow = '';
    }

    async function createDeck(){
      const title = prompt('New deck title:', 'Untitled Deck');
      if(!title) return;
      const fd = new FormData(); fd.append('title', title);
      const res = await fetch('/api/deck/create', {method:'POST', body: fd});
      const j = await res.json();
      if(j.status === 'ok'){ await refreshDecks(); loadDeck(j.deck_id); }
    }

    async function addManualCard(){
      if(!selectedDeck){ alert('Select a deck first'); return; }
      const q = prompt('Question:');
      if(q === null) return;
      const a = prompt('Answer:');
      if(a === null) return;
      const tags = prompt('Tags (comma separated):', '');
      const fd = new FormData();
      fd.append('deck_id', selectedDeck.id);
      fd.append('question', q);
      fd.append('answer', a);
      fd.append('tags', tags || '');
      const res = await fetch('/api/deck/' + encodeURIComponent(selectedDeck.id) + '/add_card', {method:'POST', body: fd});
      const j = await res.json();
      if(j.status === 'ok'){ await loadDeck(selectedDeck.id); await refreshStats(); }
    }

    async function uploadFile(evt){
      const f = evt.target.files[0];
      if(!f) return;
      const newDeck = confirm('Create as a NEW deck? OK = new deck, Cancel = import into selected deck');
      const fd = new FormData(); fd.append('file', f);
      if(newDeck){
        const t = prompt('New deck title (optional):', f.name);
        if(t) fd.append('new_deck_title', t);
      } else {
        if(selectedDeck) fd.append('deck_id', selectedDeck.id);
        else { fd.append('new_deck_title', f.name); }
      }
      const res = await fetch('/api/upload', {method:'POST', body: fd});
      const j = await res.json();
      if(j.status === 'ok'){
        alert('Imported ' + j.created + ' cards. Suggested tags: ' + (j.suggested_tags || []).join(', '));
        await refreshDecks();
        await loadDeck(j.deck_id);
        await refreshStats();
      } else {
        alert('Import failed');
      }
    }

    async function startQuiz(){
      if(!selectedDeck){ alert('Select a deck'); return; }
      const num = parseInt(prompt('How many questions?', '10') || '10', 10);
      const qtype = confirm('OK = MCQ, Cancel = Mixed') ? 'mcq' : 'mixed';
      const fd = new FormData(); fd.append('deck_id', selectedDeck.id); fd.append('num_questions', String(num)); fd.append('qtype', qtype);
      const res = await fetch('/api/quiz/generate', {method:'POST', body: fd});
      const j = await res.json();
      if(j.quiz_id){
        // show quiz modal with dynamic content
        openModal('<div id="quiz-root"></div>');
        setTimeout(()=> renderQuiz(j.quiz_id), 150);
      } else {
        alert('Quiz generation failed');
      }
    }

    function renderQuiz(quiz_id){
      const root = document.getElementById('quiz-root');
      if(!root) return;
      root.innerHTML = '';
      fetch('/api/quiz/' + quiz_id).then(r => r.json()).then(data => {
        const questions = data.questions || [];
        let answers = {};
        function showQuestion(idx){
          const q = questions[idx];
          root.innerHTML = '';
          const container = document.createElement('div');
          container.style.padding = '8px';
          const title = document.createElement('div'); title.style.fontWeight='700'; title.innerText = `Question ${idx+1} / ${questions.length}`;
          const qtext = document.createElement('div'); qtext.style.marginTop='10px'; qtext.style.fontSize='18px'; qtext.innerText = q.q;
          container.appendChild(title); container.appendChild(qtext);
          if(q.type === 'mcq'){
            q.choices.forEach(ch => {
              const btn = document.createElement('button');
              btn.className = 'btn ghost';
              btn.style.display='block'; btn.style.marginTop='8px';
              btn.innerText = ch;
              btn.onclick = () => {
                answers[q.card_id] = ch;
                if(idx+1 < questions.length) showQuestion(idx+1); else finish();
              };
              container.appendChild(btn);
            });
          } else {
            const ta = document.createElement('textarea'); ta.style.width='100%'; ta.style.height='120px'; ta.style.marginTop='10px';
            const sub = document.createElement('div'); sub.style.marginTop='8px';
            const submit = document.createElement('button'); submit.className='btn primary'; submit.innerText='Submit';
            submit.onclick = () => {
              answers[q.card_id] = ta.value || '';
              if(idx+1 < questions.length) showQuestion(idx+1); else finish();
            };
            sub.appendChild(submit); container.appendChild(ta); container.appendChild(sub);
          }
          root.appendChild(container);
        }
        function finish(){
          const answersArr = Object.keys(answers).map(k => ({card_id: k, response: answers[k]}));
          const payload = JSON.stringify({answers: answersArr});
          const fd = new FormData(); fd.append('payload', payload);
          fetch('/api/quiz/grade/' + quiz_id, {method:'POST', body: fd}).then(r => r.json()).then(res => {
            root.innerHTML = '';
            const score = document.createElement('div'); score.style.fontSize='20px'; score.style.fontWeight='800'; score.innerText = 'Score: ' + res.score + '%';
            root.appendChild(score);
            const list = document.createElement('div'); list.style.marginTop='12px';
            res.results.forEach(it => {
              const row = document.createElement('div'); row.style.padding='8px'; row.style.borderBottom='1px solid #eee';
              row.innerHTML = `<div style="font-weight:700">${it.question}</div>
                               <div style="font-size:13px;color:#444">Your answer: ${it.selected || it.response || ''}</div>
                               <div style="font-size:13px;color:${it.correct ? 'green':'#a00'}">Correct: ${it.correct_answer}</div>`;
              list.appendChild(row);
            });
            root.appendChild(list);
          });
        }
        if(questions.length === 0){
          root.innerHTML = '<div class="empty">No questions generated.</div>';
        } else {
          showQuestion(0);
        }
      });
    }

    function showCardDetails(card){
      openModal(`
        <div style="font-weight:700">Card</div>
        <div style="margin-top:8px"><b>Q</b>: ${escapeHtml(card.question)}</div>
        <div style="margin-top:8px"><b>A</b>: ${escapeHtml(card.answer)}</div>
        <div style="margin-top:8px"><b>Tags</b>: ${escapeHtml(card.tags || '')}</div>
        <div style="margin-top:8px">
          <button class="btn primary" id="edit-btn">Edit</button>
          <button class="btn ghost" id="del-btn">Delete</button>
        </div>
      `);
      setTimeout(() => {
        const eb = document.getElementById('edit-btn');
        const db = document.getElementById('del-btn');
        if(eb) eb.onclick = async () => {
          const q = prompt('Edit question:', card.question);
          if(q === null) return;
          const a = prompt('Edit answer:', card.answer);
          if(a === null) return;
          const tags = prompt('Tags (comma separated):', card.tags || '');
          const fd = new FormData();
          fd.append('card_id', card.id);
          fd.append('question', q);
          fd.append('answer', a);
          fd.append('tags', tags || '');
          fd.append('notes', '');
          const res = await fetch('/api/card/edit', {method:'POST', body: fd});
          const j = await res.json();
          if(j.status === 'ok'){ closeModal(); await loadDeck(selectedDeck.id); }
        };
        if(db) db.onclick = async () => {
          if(!confirm('Delete card? This cannot be undone.')) return;
          const fd = new FormData(); fd.append('card_id', card.id);
          const res = await fetch('/api/card/delete', {method:'POST', body: fd});
          const j = await res.json();
          if(j.status === 'ok'){ closeModal(); loadDeck(selectedDeck.id); }
        };
      }, 80);
    }

    function escapeHtml(s){
      if(!s) return '';
      return s.replace(/[&<>"']/g, function(m){ return ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[m]; });
    }

    function studyNext(){
      if(!cards || cards.length === 0) return;
      setFlipped(false);
      setStudyIndex((idx) => (idx + 1) % cards.length);
    }
    function studyPrev(){
      if(!cards || cards.length === 0) return;
      setFlipped(false);
      setStudyIndex((idx) => (idx - 1 + cards.length) % cards.length);
    }

    async function exportJSON(){
      if(!selectedDeck){ alert('Select deck'); return; }
      window.location = '/api/export/deck/' + selectedDeck.id + '/json';
    }
    async function exportCSV(){
      if(!selectedDeck){ alert('Select deck'); return; }
      window.location = '/api/export/deck/' + selectedDeck.id + '/csv';
    }
    async function exportPDF(){
      if(!selectedDeck){ alert('Select deck'); return; }
      window.location = '/api/export/deck/' + selectedDeck.id + '/pdf';
    }

    async function deleteDeck(deck){
      if(!confirm('Delete deck "' + deck.title + '"? This will remove all cards.')) return;
      const fd = new FormData(); fd.append('deck_id', deck.id);
      const res = await fetch('/api/deck/delete', {method:'POST', body: fd});
      const j = await res.json();
      if(j.status === 'ok'){
        if(selectedDeck && selectedDeck.id === deck.id){ setSelectedDeck(null); setCards([]); }
        await refreshDecks();
        await refreshStats();
      }
    }

    // derived
    const filteredDecks = decks.filter(d => !search || d.title.toLowerCase().includes(search.toLowerCase()));

    return e('div',{className:'container'}, [
      e('div',{className:'header', key:'hdr'}, [
        e('div',{className:'brand'}, [
          e('div',{className:'logo grad'}, 'GU'),
          e('div', null, [
            e('div',{className:'title'}, 'GUFY Decks'),
            e('div',{className:'subtitle'}, 'Neumorphic study, local auto-tagging, quiz mode')
          ])
        ]),
        e('div',{className:'controls'}, [
          e('div', null, owner ? e('div',{className:'small'}, 'Welcome, ' + owner) : null),
          e('button',{className:'btn ghost', onClick: async ()=> {
            const name = prompt('Set display name:', owner || '');
            if(name !== null){ setOwner(name || ''); localStorage.setItem('gufy_name', name || ''); }
          }}, 'Set Name'),
          e('label',{className:'btn primary', style:{display:'inline-flex', alignItems:'center', gap:'8px', cursor:'pointer'}},
            e('span', null, 'Import Notes'),
            e('input',{type:'file', style:{display:'none'}, onChange: uploadFile})
          )
        ])
      ]),
      e('div',{className:'grid', key:'grid'}, [
        // left column
        e('div',{className:'panel left-col'}, [
          e('div',{style:{display:'flex', justifyContent:'space-between', alignItems:'center'}}, [
            e('div',{style:{fontWeight:700}}, 'Decks'),
            e('div', null, [
              e('button',{className:'btn ghost', onClick: createDeck}, 'New'),
              e('button',{className:'btn ghost', onClick: refreshDecks, style:{marginLeft:8}}, 'Refresh')
            ])
          ]),
          e('div',{style:{marginTop:10}}, [
            e('input',{className:'search-input', placeholder:'Filter decks', value:search, onChange:(ev)=>setSearch(ev.target.value)})
          ]),
          e('div',{className:'deck-list'}, filteredDecks.length ? filteredDecks.map(d => {
            return e('div',{className:'deck-item', key:d.id}, [
              e('div', null, [
                e('div',{style:{fontWeight:700}}, d.title),
                e('div',{className:'deck-meta'}, formatDate(d.updated_at))
              ]),
              e('div', null, [
                e('button',{className:'btn ghost', onClick: ()=> loadDeck(d.id)}, 'Open'),
                e('button',{className:'btn ghost', onClick: ()=> deleteDeck(d), style:{marginLeft:8}}, 'Delete')
              ])
            ]);
          }) : e('div',{className:'empty'}, 'No decks yet. Import notes or create a new deck.'))
        ]),
        // main
        e('div',{className:'main-panel'}, [
          e('div',{style:{display:'flex', justifyContent:'space-between', alignItems:'center'}}, [
            e('div', null, selectedDeck ? e('div', null, [ e('div',{style:{fontWeight:800,fontSize:18}}, selectedDeck.title), e('div',{className:'small'}, (cards||[]).length + ' cards') ]) : e('div',{className:'small'}, 'Select or create a deck')),
            e('div', null, [
              e('button',{className:'btn ghost', onClick: addManualCard}, 'Add Card'),
              e('button',{className:'btn ghost', onClick: startQuiz, style:{marginLeft:8}}, 'Generate Quiz'),
              e('button',{className:'btn primary', onClick: exportJSON, style:{marginLeft:8}}, 'Export JSON')
            ])
          ]),
          e('div',{style:{height:18}}),
          selectedDeck ? e('div', null, [
            e('div',{className:'study-card-area'}, [
              (cards && cards.length) ? e('div', {style:{width:'100%', maxWidth:900, position:'relative'}}, [
                e('div',{className:'flip-card'}, e('div',{className:'flip-inner' + (flipped ? ' is-flipped' : ''), style:{minHeight:240}}, [
                  // front
                  e('div',{className:'flip-front'}, e('div', {style:{textAlign:'center', width:'100%'}}, [
                    e('div',{className:'card-q'}, cards[studyIndex].question || '—'),
                    e('div',{className:'small'}, 'Card ' + (studyIndex + 1) + ' / ' + cards.length)
                  ])),
                  // back
                  e('div',{className:'flip-back'}, e('div', {style:{textAlign:'center', width:'100%'}}, [
                    e('div',{className:'card-a'}, cards[studyIndex].answer || '—'),
                    e('div',{style:{marginTop:12}}, e('button',{className:'btn ghost', onClick: ()=> showCardDetails(cards[studyIndex])}, 'Details'))
                  ]))
                ])),
                e('div',{className:'controls-row', style:{justifyContent:'center', marginTop:12}}, [
                  e('button',{className:'btn ghost', onClick: studyPrev}, 'Prev'),
                  e('button',{className:'btn primary', onClick: ()=> setFlipped(s => !s), style:{marginLeft:10}}, flipped ? 'Show Question' : 'Show Answer'),
                  e('button',{className:'btn ghost', onClick: studyNext, style:{marginLeft:10}}, 'Next')
                ])
              ]) : e('div',{className:'empty'}, 'No cards in this deck. Add cards or import notes.')
            ]),
            e('div',{className:'footer'}, [
              e('div',{className:'stats'}, [
                e('div', {style:{fontWeight:700}}, 'Analytics'),
                e('div',{className:'small', style:{marginLeft:8}}, stats.decks + ' decks • ' + stats.cards + ' cards')
              ]),
              e('div', null, [
                e('button',{className:'btn ghost', onClick: exportCSV}, 'Export CSV'),
                e('button',{className:'btn ghost', onClick: exportPDF, style:{marginLeft:8}}, 'Export PDF')
              ])
            ])
          ]) : e('div',{className:'empty'}, 'Select a deck to begin studying.')
        ])
      ]),
      // modal root
      showModal ? e('div',{className:'modal-backdrop show', id:'modal-root', ref:modalRootRef}, [
        e('div',{className:'modal'}, [
          e('button',{className:'close btn ghost', onClick: closeModal}, 'Close'),
          e('div',{dangerouslySetInnerHTML: {__html: modalHtml || ''}})
        ])
      ]) : null
    ]);
  }

  function AppWrapper(){
    return e(App);
  }

  const domRoot = document.getElementById('root');
  ReactDOM.createRoot(domRoot).render(e(AppWrapper));
})();
</script>

</body>
</html>
"""
    return html.replace("GUFY Decks", APP_TITLE)


@app.get("/", response_class=HTMLResponse)
def homepage():
    return HTMLResponse(render_frontend())


# Simple health and version routes
@app.get("/health")
def health():
    return PlainTextResponse("ok")


@app.get("/version")
def version():
    return JSONResponse({"app": APP_TITLE, "version": "1.0.0", "python": f"{os.sys.version_info.major}.{os.sys.version_info.minor}"})


# When executed directly, offer to run uvicorn
if __name__ == "__main__":
    try:
        import uvicorn
        print(f"Starting {APP_TITLE} on http://127.0.0.1:{APP_PORT}")
        uvicorn.run("micro_saas_flashcards_app:app", host="127.0.0.1", port=APP_PORT, reload=True)
    except Exception as e:
        print("uvicorn is not available or failed to start. Run with: uvicorn micro_saas_flashcards_app:app --reload")
        print("Error:", e)
