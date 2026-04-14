from __future__ import annotations

import html
import io
import json
import re
import sqlite3
from collections import Counter
from dataclasses import dataclass, asdict
from datetime import datetime, timezone
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

import requests
from docx import Document
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from pypdf import PdfReader

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
STATIC_DIR = BASE_DIR / "static"
DB_PATH = DATA_DIR / "app.db"
DATA_DIR.mkdir(exist_ok=True)
STATIC_DIR.mkdir(exist_ok=True)

APP_TITLE = "Ассистент переводчика"
LANG_OPTIONS = ["Русский", "Английский", "Немецкий", "Французский", "Испанский", "Итальянский", "Китайский", "Японский", "Другой"]
TEXT_TYPES = ["Технический", "Художественный", "Научный", "Деловой", "Маркетинговый", "Юридический", "Медицинский", "Другой"]
IDIOM_PATTERNS = [r"\bbreak the ice\b", r"\bpiece of cake\b", r"\bon the same page\b", r"\bin the long run\b", r"\bunder the weather\b", r"\bkeep me posted\b", r"\bкозёл отпущения\b", r"\bдело в шляпе\b", r"\bдержать в курсе\b"]
CULTURAL_PATTERNS = [r"\bThanksgiving\b", r"\bBlack Friday\b", r"\bA-levels\b", r"\bSAT\b", r"\bЕГЭ\b", r"\bМасленица\b", r"\bГосдума\b"]
MACHINE_ARTIFACT_PATTERNS = [
    (r"\b(очень|very)\s+\1\b", "Повторение усилителя"),
    (r"\b(это|this|there)\s+является\b", "Возможная калька конструкции"),
    (r"\bв рамках данного\b", "Канцелярит / шаблонная формулировка"),
    (r"\bосуществлять\s+выполнение\b", "Тяжеловесная конструкция"),
    (r"\bимеет место быть\b", "Неестественный оборот"),
]
DEMO_DICTIONARY = {
    "technical": {"system": "система", "translation": "перевод", "translator": "переводчик", "assistant": "ассистент", "quality": "качество", "source": "исходный", "target": "целевой", "segment": "сегмент", "review": "проверка", "editor": "редактор", "document": "документ", "accuracy": "точность", "glossary": "глоссарий", "memory": "память", "consistency": "согласованность", "interface": "интерфейс"},
    "general": {"hello": "здравствуйте", "project": "проект", "language": "язык", "text": "текст", "meaning": "смысл", "style": "стиль", "term": "термин", "customer": "заказчик", "file": "файл", "workflow": "процесс", "deadline": "срок", "report": "отчёт", "improve": "улучшить", "check": "проверить"},
}


@dataclass
class SegmentModel:
    seq: int
    source: str
    draft: str
    edited: str
    confidence: float
    flags: list[str]


class ProjectCreate(BaseModel):
    name: str = Field(..., min_length=1, max_length=200)
    source_lang: str = "Английский"
    target_lang: str = "Русский"
    text_type: str = "Технический"
    source_text: str = ""


class ProjectUpdate(BaseModel):
    name: str | None = None
    source_lang: str | None = None
    target_lang: str | None = None
    text_type: str | None = None
    source_text: str | None = None


class DraftRequest(BaseModel):
    provider_mode: str = "Rule-based"
    provider_base_url: str | None = None
    provider_model: str | None = None
    provider_api_key: str | None = None
    style_preferences: str = ""
    glossary: list[dict[str, str]] = Field(default_factory=list)


class SegmentUpdate(BaseModel):
    seq: int
    edited: str


class SegmentSaveRequest(BaseModel):
    segments: list[SegmentUpdate]


class GlossarySaveRequest(BaseModel):
    glossary: list[dict[str, str]] = Field(default_factory=list)


class SettingsPayload(BaseModel):
    provider_base_url: str = "https://api.openai.com/v1"
    provider_model: str = "gpt-4.1-mini"
    provider_mode: str = "Rule-based"
    style_preferences: str = ""


app = FastAPI(title=APP_TITLE)
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_credentials=True, allow_methods=["*"], allow_headers=["*"])


def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def utcnow() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def init_db() -> None:
    conn = get_conn()
    cur = conn.cursor()
    cur.executescript(
        """
        CREATE TABLE IF NOT EXISTS projects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            source_lang TEXT NOT NULL,
            target_lang TEXT NOT NULL,
            text_type TEXT NOT NULL,
            source_text TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS segments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            project_id INTEGER NOT NULL,
            seq INTEGER NOT NULL,
            source TEXT NOT NULL,
            draft TEXT NOT NULL,
            edited TEXT NOT NULL,
            confidence REAL NOT NULL,
            flags_json TEXT NOT NULL,
            FOREIGN KEY(project_id) REFERENCES projects(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS glossary (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            project_id INTEGER NOT NULL,
            source TEXT NOT NULL,
            target TEXT NOT NULL DEFAULT '',
            note TEXT NOT NULL DEFAULT '',
            FOREIGN KEY(project_id) REFERENCES projects(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS translation_memory (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source TEXT NOT NULL,
            draft TEXT NOT NULL,
            edited TEXT NOT NULL,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS app_settings (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );
        """
    )
    conn.commit()
    conn.close()


@app.on_event("startup")
def startup_event() -> None:
    init_db()


def normalize_space(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"\t+", " ", text)
    text = re.sub(r"[ ]{2,}", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def split_segments(text: str) -> list[str]:
    text = normalize_space(text)
    if not text:
        return []
    paragraphs = [p.strip() for p in re.split(r"\n{2,}", text) if p.strip()]
    segments: list[str] = []
    for paragraph in paragraphs:
        if len(paragraph) <= 480:
            segments.append(paragraph)
            continue
        sentences = re.split(r"(?<=[.!?…])\s+(?=[A-ZА-ЯЁ])", paragraph)
        current = ""
        for sentence in sentences:
            trial = f"{current} {sentence}".strip()
            if len(trial) <= 480:
                current = trial
            else:
                if current:
                    segments.append(current)
                current = sentence
        if current:
            segments.append(current)
    return segments


def estimate_confidence(source: str) -> tuple[float, list[str]]:
    reasons: list[str] = []
    score = 0.9
    if len(source) > 240:
        score -= 0.12
        reasons.append("длинный сегмент")
    if re.search(r"\d", source):
        score -= 0.07
        reasons.append("есть числа или даты")
    if re.search(r"\b[A-ZА-ЯЁ]{2,}\b", source):
        score -= 0.08
        reasons.append("есть аббревиатуры")
    if re.search(r'''["'«»“”].+?["'«»“”]''', source):
        score -= 0.06
        reasons.append("есть цитаты")
    if any(re.search(p, source, flags=re.I) for p in IDIOM_PATTERNS):
        score -= 0.15
        reasons.append("возможная идиома")
    if any(re.search(p, source, flags=re.I) for p in CULTURAL_PATTERNS):
        score -= 0.14
        reasons.append("культурная реалия")
    if ":" in source or ";" in source:
        score -= 0.05
        reasons.append("сложный синтаксис")
    return max(0.35, min(score, 0.98)), reasons


def transliterate_token(token: str) -> str:
    mapping = {"a": "а", "b": "б", "c": "к", "d": "д", "e": "е", "f": "ф", "g": "г", "h": "х", "i": "и", "j": "дж", "k": "к", "l": "л", "m": "м", "n": "н", "o": "о", "p": "п", "q": "к", "r": "р", "s": "с", "t": "т", "u": "у", "v": "в", "w": "в", "x": "кс", "y": "й", "z": "з"}
    return "".join(mapping.get(ch, ch) for ch in token.lower())


def apply_rule_translation(text: str, text_type: str) -> str:
    dictionary = dict(DEMO_DICTIONARY["general"])
    if any(mark in text_type.lower() for mark in ["тех", "науч", "юрид"]):
        dictionary.update(DEMO_DICTIONARY["technical"])

    def replace(match: re.Match[str]) -> str:
        word = match.group(0)
        translated = dictionary.get(word.lower())
        if translated:
            return translated.capitalize() if word[:1].isupper() else translated
        if re.fullmatch(r"[A-Za-z]{4,}", word):
            return transliterate_token(word)
        return word

    translated = re.sub(r"\b[A-Za-z]{2,}\b", replace, text)
    translated = translated.replace(" ,", ",").replace(" .", ".")
    return translated


def load_tm_candidates(source: str) -> str | None:
    conn = get_conn()
    rows = conn.execute("SELECT source, edited FROM translation_memory ORDER BY id DESC LIMIT 200").fetchall()
    conn.close()
    best_match = None
    best_ratio = 0.0
    for row in rows:
        ratio = SequenceMatcher(None, source, row["source"]).ratio()
        if ratio > best_ratio:
            best_ratio = ratio
            best_match = row["edited"]
    return best_match if best_ratio >= 0.92 else None


def translate_with_provider(source: str, *, source_lang: str, target_lang: str, text_type: str, style_preferences: str, glossary: list[dict[str, str]], provider_mode: str, provider_base_url: str | None, provider_model: str | None, provider_api_key: str | None) -> str:
    glossary_map = {item.get("source", "").strip().lower(): item.get("target", "").strip() for item in glossary if item.get("source") and item.get("target")}
    tm_hit = load_tm_candidates(source)
    if tm_hit:
        return tm_hit
    if provider_mode.lower().startswith("rule"):
        translated = source
        for src_term, tgt_term in sorted(glossary_map.items(), key=lambda x: len(x[0]), reverse=True):
            translated = re.sub(rf"\b{re.escape(src_term)}\b", tgt_term, translated, flags=re.I)
        if source_lang != target_lang:
            translated = apply_rule_translation(translated, text_type)
        return translated
    if not provider_base_url or not provider_model or not provider_api_key:
        raise HTTPException(status_code=400, detail="Не заполнены параметры внешнего API.")
    glossary_lines = [f"- {item['source']} -> {item['target']}" for item in glossary if item.get("source") and item.get("target")]
    glossary_block = "\n".join(glossary_lines[:50]) or "- нет"
    system_prompt = "Ты профессиональный переводчик и редактор. Верни только перевод без комментариев. Сохраняй структуру, числа, единицы измерения, имена и факты."
    user_prompt = f"""Переведи текст.

Язык оригинала: {source_lang}
Язык перевода: {target_lang}
Тип текста: {text_type}
Стилевые пожелания: {style_preferences or 'не указаны'}
Глоссарий:
{glossary_block}

Текст:
{source}"""
    url = provider_base_url.rstrip("/") + "/chat/completions"
    resp = requests.post(url, headers={"Authorization": f"Bearer {provider_api_key}", "Content-Type": "application/json"}, json={"model": provider_model, "messages": [{"role": "system", "content": system_prompt}, {"role": "user", "content": user_prompt}], "temperature": 0.2}, timeout=90)
    try:
        resp.raise_for_status()
    except requests.HTTPError as exc:
        raise HTTPException(status_code=502, detail=f"Ошибка провайдера: {resp.text[:500]}") from exc
    data = resp.json()
    content = data["choices"][0]["message"]["content"]
    if isinstance(content, list):
        parts = [chunk.get("text", "") for chunk in content if isinstance(chunk, dict) and chunk.get("type") == "text"]
        content = "".join(parts)
    return str(content).strip()


def compute_edit_similarity(a: str, b: str) -> float:
    return SequenceMatcher(None, a, b).ratio()


def suggest_terms(text: str, top_n: int = 18) -> list[dict[str, str]]:
    tokens = re.findall(r"\b[\w\-]{4,}\b", text, flags=re.UNICODE)
    normalized = [t.lower() for t in tokens if not t.isdigit()]
    counts = Counter(normalized)
    items: list[dict[str, str]] = []
    for term, count in counts.most_common(top_n * 2):
        if count < 2 and not term.isupper():
            continue
        items.append({"source": term, "target": "", "note": f"встречается {count} раз(а)"})
        if len(items) >= top_n:
            break
    return items


def detect_cultural_items(text: str) -> list[str]:
    findings: list[str] = []
    for pattern in CULTURAL_PATTERNS + IDIOM_PATTERNS:
        findings.extend(match.group(0) for match in re.finditer(pattern, text, flags=re.I))
    return sorted(set(findings), key=str.lower)


def detect_machine_artifacts(text: str) -> list[str]:
    findings: list[str] = []
    for pattern, reason in MACHINE_ARTIFACT_PATTERNS:
        findings.extend(f"{match.group(0)} — {reason}" for match in re.finditer(pattern, text, flags=re.I))
    return findings


def check_terminology(segments: list[SegmentModel], glossary: list[dict[str, str]]) -> list[str]:
    warnings: list[str] = []
    for item in glossary:
        src = item.get("source", "").strip()
        tgt = item.get("target", "").strip()
        if not src or not tgt:
            continue
        occurrences = [seg for seg in segments if re.search(rf"\b{re.escape(src)}\b", seg.source, flags=re.I)]
        missing = [seg.seq + 1 for seg in occurrences if tgt.lower() not in seg.edited.lower()]
        if missing:
            warnings.append(f"Термин '{src}' ожидаемо переводится как '{tgt}', но не найден в сегментах: {', '.join(map(str, missing[:10]))}")
    return warnings


def qa_checks(segments: list[SegmentModel], glossary: list[dict[str, str]]) -> dict[str, Any]:
    source_text = "\n\n".join(seg.source for seg in segments)
    edited_text = "\n\n".join(seg.edited for seg in segments)
    issues: list[str] = []
    risk_segments: list[dict[str, Any]] = []
    for seg in segments:
        seg_issues: list[str] = []
        if not seg.edited.strip():
            seg_issues.append("Пустой перевод")
        src_numbers = re.findall(r"\d+[\d.,]*", seg.source)
        tgt_numbers = re.findall(r"\d+[\d.,]*", seg.edited)
        if src_numbers != tgt_numbers:
            seg_issues.append("Проверьте числа, даты или проценты")
        if re.search(r"\b(\w+)\s+\1\b", seg.edited, flags=re.I):
            seg_issues.append("Повтор слова")
        if re.search(r"\s+[,.!?;:]", seg.edited):
            seg_issues.append("Лишний пробел перед пунктуацией")
        if len(seg.edited) < max(4, int(len(seg.source) * 0.28)):
            seg_issues.append("Подозрительно короткий перевод")
        if len(seg.edited) > max(40, int(len(seg.source) * 2.4)):
            seg_issues.append("Подозрительно длинный перевод")
        if re.search(r"\b[A-Za-z]{5,}\b", seg.edited) and re.search(r"\b[A-Za-z]{5,}\b", seg.source):
            seg_issues.append("Возможно, часть оригинала осталась без перевода")
        if re.search(r"\{[^{}]+\}|\[[^\]]+\]|<[^>]+>", seg.source):
            src_tags = re.findall(r"\{[^{}]+\}|\[[^\]]+\]|<[^>]+>", seg.source)
            tgt_tags = re.findall(r"\{[^{}]+\}|\[[^\]]+\]|<[^>]+>", seg.edited)
            if src_tags != tgt_tags:
                seg_issues.append("Плейсхолдеры или теги изменились")
        seg_issues.extend(seg.flags)
        if seg_issues:
            risk_segments.append({"seq": seg.seq + 1, "confidence": seg.confidence, "issues": sorted(set(seg_issues))})
            issues.extend(f"Сегмент {seg.seq + 1}: {issue}." for issue in sorted(set(seg_issues)))
    changed_segments = sum(1 for seg in segments if seg.edited.strip() != seg.draft.strip())
    similarities = [compute_edit_similarity(seg.draft, seg.edited) for seg in segments if seg.edited.strip()]
    avg_similarity = sum(similarities) / len(similarities) if similarities else 0.0
    translator_share = 1.0 - avg_similarity if similarities else 0.0
    qa_score = max(35, 100 - min(35, len(risk_segments) * 4) - min(15, len(detect_machine_artifacts(edited_text)) * 2) - min(15, len(check_terminology(segments, glossary)) * 3))
    return {
        "summary": {
            "segments_total": len(segments),
            "segments_changed": changed_segments,
            "translator_contribution": round(translator_share * 100, 1),
            "average_similarity_to_draft": round(avg_similarity * 100, 1),
            "qa_score": qa_score,
            "estimated_time_saved_percent": max(10, min(70, int(55 - translator_share * 20 + qa_score / 5))),
        },
        "cultural_items": detect_cultural_items(source_text),
        "machine_artifacts": detect_machine_artifacts(edited_text),
        "terminology_warnings": check_terminology(segments, glossary),
        "issues": issues,
        "risk_segments": risk_segments,
    }


def parse_uploaded_file(file: UploadFile) -> str:
    suffix = Path(file.filename or "").suffix.lower()
    file_bytes = file.file.read()
    if suffix == ".txt":
        return file_bytes.decode("utf-8", errors="ignore")
    if suffix == ".docx":
        document = Document(io.BytesIO(file_bytes))
        return "\n".join(p.text for p in document.paragraphs if p.text.strip())
    if suffix == ".pdf":
        reader = PdfReader(io.BytesIO(file_bytes))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    raise HTTPException(status_code=400, detail="Поддерживаются только TXT, DOCX и PDF.")


def save_segments(project_id: int, segments: list[SegmentModel]) -> None:
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("DELETE FROM segments WHERE project_id = ?", (project_id,))
    cur.executemany("INSERT INTO segments(project_id, seq, source, draft, edited, confidence, flags_json) VALUES (?, ?, ?, ?, ?, ?, ?)", [(project_id, seg.seq, seg.source, seg.draft, seg.edited, seg.confidence, json.dumps(seg.flags, ensure_ascii=False)) for seg in segments])
    cur.execute("UPDATE projects SET updated_at = ? WHERE id = ?", (utcnow(), project_id))
    conn.commit()
    conn.close()


def load_segments(project_id: int) -> list[SegmentModel]:
    conn = get_conn()
    rows = conn.execute("SELECT seq, source, draft, edited, confidence, flags_json FROM segments WHERE project_id = ? ORDER BY seq", (project_id,)).fetchall()
    conn.close()
    return [SegmentModel(seq=row["seq"], source=row["source"], draft=row["draft"], edited=row["edited"], confidence=row["confidence"], flags=json.loads(row["flags_json"] or "[]")) for row in rows]


def save_glossary(project_id: int, glossary: list[dict[str, str]]) -> None:
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("DELETE FROM glossary WHERE project_id = ?", (project_id,))
    cur.executemany("INSERT INTO glossary(project_id, source, target, note) VALUES (?, ?, ?, ?)", [(project_id, item.get("source", ""), item.get("target", ""), item.get("note", "")) for item in glossary if item.get("source", "").strip()])
    cur.execute("UPDATE projects SET updated_at = ? WHERE id = ?", (utcnow(), project_id))
    conn.commit()
    conn.close()


def load_glossary(project_id: int) -> list[dict[str, str]]:
    conn = get_conn()
    rows = conn.execute("SELECT source, target, note FROM glossary WHERE project_id = ? ORDER BY id", (project_id,)).fetchall()
    conn.close()
    return [{"source": row["source"], "target": row["target"], "note": row["note"]} for row in rows]


def learn_from_project(project_id: int) -> None:
    segments = load_segments(project_id)
    conn = get_conn()
    cur = conn.cursor()
    for seg in segments:
        if seg.edited.strip() and seg.edited.strip() != seg.draft.strip():
            cur.execute("INSERT INTO translation_memory(source, draft, edited, created_at) VALUES (?, ?, ?, ?)", (seg.source[:2000], seg.draft[:2000], seg.edited[:2000], utcnow()))
    conn.commit()
    conn.close()


def get_project_or_404(project_id: int) -> sqlite3.Row:
    conn = get_conn()
    row = conn.execute("SELECT * FROM projects WHERE id = ?", (project_id,)).fetchone()
    conn.close()
    if not row:
        raise HTTPException(status_code=404, detail="Проект не найден.")
    return row


def serialize_project_row(row: sqlite3.Row) -> dict[str, Any]:
    return {"id": row["id"], "name": row["name"], "source_lang": row["source_lang"], "target_lang": row["target_lang"], "text_type": row["text_type"], "source_text": row["source_text"], "created_at": row["created_at"], "updated_at": row["updated_at"]}


def export_project_html(project: dict[str, Any], segments: list[SegmentModel], qa_report: dict[str, Any]) -> str:
    rows = [f"<tr><td>{seg.seq + 1}</td><td>{html.escape(seg.source)}</td><td>{html.escape(seg.edited)}</td></tr>" for seg in segments]
    return f"""<!DOCTYPE html><html lang='ru'><head><meta charset='utf-8'><title>{html.escape(project['name'])}</title><style>body{{font-family:Inter,Arial,sans-serif;margin:32px;color:#111827}}table{{width:100%;border-collapse:collapse;margin-top:16px}}th,td{{border:1px solid #d1d5db;padding:10px;vertical-align:top}}th{{background:#f3f4f6;text-align:left}}pre{{white-space:pre-wrap;background:#f9fafb;padding:16px;border-radius:12px}}</style></head><body><h1>{html.escape(project['name'])}</h1><p>Пара языков: {html.escape(project['source_lang'])} → {html.escape(project['target_lang'])}</p><p>Тип текста: {html.escape(project['text_type'])}</p><h2>Сводка QA</h2><pre>{html.escape(json.dumps(qa_report, ensure_ascii=False, indent=2))}</pre><h2>Итоговый перевод</h2><table><thead><tr><th>#</th><th>Исходный текст</th><th>Итоговый перевод</th></tr></thead><tbody>{''.join(rows)}</tbody></table></body></html>"""


@app.get("/", response_class=HTMLResponse)
def root() -> HTMLResponse:
    return HTMLResponse((STATIC_DIR / "index.html").read_text(encoding="utf-8"))


@app.get("/api/health")
def health() -> dict[str, str]:
    return {"status": "ok", "service": APP_TITLE}


@app.get("/api/meta")
def meta() -> dict[str, Any]:
    return {"title": APP_TITLE, "languages": LANG_OPTIONS, "text_types": TEXT_TYPES}


@app.post("/api/upload")
def upload(file: UploadFile = File(...)) -> dict[str, str]:
    return {"filename": file.filename or "uploaded", "text": normalize_space(parse_uploaded_file(file))}


@app.post("/api/projects")
def create_project(payload: ProjectCreate) -> dict[str, Any]:
    conn = get_conn()
    cur = conn.cursor()
    now = utcnow()
    cur.execute("INSERT INTO projects(name, source_lang, target_lang, text_type, source_text, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?)", (payload.name, payload.source_lang, payload.target_lang, payload.text_type, normalize_space(payload.source_text), now, now))
    project_id = cur.lastrowid
    conn.commit()
    row = conn.execute("SELECT * FROM projects WHERE id = ?", (project_id,)).fetchone()
    conn.close()
    return {"project": serialize_project_row(row)}


@app.get("/api/projects")
def list_projects() -> dict[str, Any]:
    conn = get_conn()
    rows = conn.execute("SELECT * FROM projects ORDER BY updated_at DESC, id DESC").fetchall()
    conn.close()
    return {"projects": [serialize_project_row(row) for row in rows]}


@app.get("/api/projects/{project_id}")
def get_project(project_id: int) -> dict[str, Any]:
    row = get_project_or_404(project_id)
    return {"project": serialize_project_row(row), "segments": [asdict(seg) for seg in load_segments(project_id)], "glossary": load_glossary(project_id)}


@app.put("/api/projects/{project_id}")
def update_project(project_id: int, payload: ProjectUpdate) -> dict[str, Any]:
    row = get_project_or_404(project_id)
    project = dict(row)
    conn = get_conn()
    conn.execute("UPDATE projects SET name = ?, source_lang = ?, target_lang = ?, text_type = ?, source_text = ?, updated_at = ? WHERE id = ?", (payload.name or project["name"], payload.source_lang or project["source_lang"], payload.target_lang or project["target_lang"], payload.text_type or project["text_type"], normalize_space(payload.source_text) if payload.source_text is not None else project["source_text"], utcnow(), project_id))
    conn.commit()
    row = conn.execute("SELECT * FROM projects WHERE id = ?", (project_id,)).fetchone()
    conn.close()
    return {"project": serialize_project_row(row)}


@app.delete("/api/projects/{project_id}")
def delete_project(project_id: int) -> dict[str, bool]:
    get_project_or_404(project_id)
    conn = get_conn()
    conn.execute("DELETE FROM projects WHERE id = ?", (project_id,))
    conn.execute("DELETE FROM segments WHERE project_id = ?", (project_id,))
    conn.execute("DELETE FROM glossary WHERE project_id = ?", (project_id,))
    conn.commit()
    conn.close()
    return {"ok": True}


@app.post("/api/projects/{project_id}/glossary")
def save_project_glossary(project_id: int, payload: GlossarySaveRequest) -> dict[str, Any]:
    get_project_or_404(project_id)
    save_glossary(project_id, payload.glossary)
    return {"glossary": load_glossary(project_id)}


@app.post("/api/projects/{project_id}/glossary/suggest")
def suggest_project_glossary(project_id: int) -> dict[str, Any]:
    row = get_project_or_404(project_id)
    current = load_glossary(project_id)
    existing = {item["source"].lower() for item in current}
    for item in suggest_terms(row["source_text"]):
        if item["source"].lower() not in existing:
            current.append(item)
    save_glossary(project_id, current)
    return {"glossary": current}


@app.post("/api/projects/{project_id}/draft")
def build_draft(project_id: int, payload: DraftRequest) -> dict[str, Any]:
    row = get_project_or_404(project_id)
    if not row["source_text"].strip():
        raise HTTPException(status_code=400, detail="В проекте нет исходного текста.")
    glossary = payload.glossary or load_glossary(project_id)
    segments: list[SegmentModel] = []
    for idx, source in enumerate(split_segments(row["source_text"])):
        confidence, flags = estimate_confidence(source)
        draft = translate_with_provider(source, source_lang=row["source_lang"], target_lang=row["target_lang"], text_type=row["text_type"], style_preferences=payload.style_preferences, glossary=glossary, provider_mode=payload.provider_mode, provider_base_url=payload.provider_base_url, provider_model=payload.provider_model, provider_api_key=payload.provider_api_key)
        segments.append(SegmentModel(idx, source, draft, draft, confidence, flags))
    save_segments(project_id, segments)
    return {"segments": [asdict(seg) for seg in segments]}


@app.put("/api/projects/{project_id}/segments")
def save_project_segments(project_id: int, payload: SegmentSaveRequest) -> dict[str, Any]:
    get_project_or_404(project_id)
    segments = load_segments(project_id)
    by_seq = {item.seq: item.edited for item in payload.segments}
    for seg in segments:
        if seg.seq in by_seq:
            seg.edited = by_seq[seg.seq]
    save_segments(project_id, segments)
    learn_from_project(project_id)
    return {"segments": [asdict(seg) for seg in segments]}


@app.get("/api/projects/{project_id}/qa")
def project_qa(project_id: int) -> dict[str, Any]:
    get_project_or_404(project_id)
    return qa_checks(load_segments(project_id), load_glossary(project_id))


@app.get("/api/projects/{project_id}/export/{fmt}")
def project_export(project_id: int, fmt: str) -> Response:
    row = get_project_or_404(project_id)
    project = serialize_project_row(row)
    segments = load_segments(project_id)
    qa_report = qa_checks(segments, load_glossary(project_id))
    safe_name = re.sub(r"[^\w\-.]+", "_", project["name"])[:50] or "translation_project"
    if fmt == "txt":
        return Response(content="\n\n".join(seg.edited for seg in segments).encode("utf-8"), media_type="text/plain; charset=utf-8", headers={"Content-Disposition": f"attachment; filename={safe_name}.txt"})
    if fmt == "json":
        return Response(content=json.dumps({"project": project, "segments": [asdict(s) for s in segments], "qa": qa_report}, ensure_ascii=False, indent=2).encode("utf-8"), media_type="application/json", headers={"Content-Disposition": f"attachment; filename={safe_name}.json"})
    if fmt == "html":
        return Response(content=export_project_html(project, segments, qa_report).encode("utf-8"), media_type="text/html; charset=utf-8", headers={"Content-Disposition": f"attachment; filename={safe_name}.html"})
    if fmt == "docx":
        document = Document()
        document.add_heading(project["name"], 0)
        document.add_paragraph(f"Пара языков: {project['source_lang']} → {project['target_lang']}")
        document.add_paragraph(f"Тип текста: {project['text_type']}")
        document.add_heading("Сводка QA", level=1)
        for key, value in qa_report["summary"].items():
            document.add_paragraph(f"{key}: {value}")
        document.add_heading("Перевод", level=1)
        for seg in segments:
            document.add_heading(f"Сегмент {seg.seq + 1}", level=2)
            document.add_paragraph(f"Исходный текст: {seg.source}")
            document.add_paragraph(f"Итоговый перевод: {seg.edited}")
        buffer = io.BytesIO(); document.save(buffer)
        return Response(content=buffer.getvalue(), media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document", headers={"Content-Disposition": f"attachment; filename={safe_name}.docx"})
    raise HTTPException(status_code=400, detail="Поддерживаемые форматы: txt, html, json, docx.")


@app.get("/api/settings")
def get_settings() -> dict[str, Any]:
    conn = get_conn(); rows = conn.execute("SELECT key, value FROM app_settings").fetchall(); conn.close()
    data = {row["key"]: row["value"] for row in rows}
    return {"provider_base_url": data.get("provider_base_url", "https://api.openai.com/v1"), "provider_model": data.get("provider_model", "gpt-4.1-mini"), "provider_mode": data.get("provider_mode", "Rule-based"), "style_preferences": data.get("style_preferences", "")}


@app.put("/api/settings")
def put_settings(payload: SettingsPayload) -> dict[str, Any]:
    conn = get_conn(); cur = conn.cursor()
    for key, value in payload.model_dump().items():
        cur.execute("INSERT INTO app_settings(key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value", (key, value))
    conn.commit(); conn.close()
    return get_settings()


app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")
