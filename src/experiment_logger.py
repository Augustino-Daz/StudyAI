"""Lưu trữ kết quả thực nghiệm (RAG, Trắc nghiệm Quiz, Flashcards) ra file JSON và CSV mở bằng Excel."""

from __future__ import annotations

import csv
import json
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List

DATA_DIR = Path(__file__).resolve().parent.parent / "data"
JSON_LOG_PATH = DATA_DIR / "experiment_results.json"
RAG_CSV_PATH = DATA_DIR / "rag_experiments.csv"
QUIZ_CSV_PATH = DATA_DIR / "quiz_results.csv"
FLASHCARD_CSV_PATH = DATA_DIR / "flashcard_progress.csv"

RAG_FIELDS = [
    "event_id",
    "timestamp",
    "query",
    "tutor_mode",
    "doc_scope",
    "provider",
    "model",
    "retrieval_ms",
    "generation_ms",
    "total_ms",
    "top_k",
    "num_retrieved",
    "top1_score",
    "avg_score",
    "sources_used",
    "answer_chars",
    "user_rating",
]

QUIZ_FIELDS = [
    "event_id",
    "timestamp",
    "quiz_title",
    "doc_source",
    "difficulty",
    "total_questions",
    "correct_count",
    "accuracy_pct",
    "score_10",
    "engine_note",
]

FLASHCARD_FIELDS = [
    "deck_id",
    "timestamp",
    "deck_title",
    "doc_source",
    "difficulty",
    "total_cards",
    "mastered_count",
    "review_count",
    "mastery_pct",
    "engine_note",
]


def _ensure_storage() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)


def load_all_results() -> Dict[str, List[Dict[str, Any]]]:
    """Đọc toàn bộ dữ liệu thực nghiệm đã lưu từ ổ cứng."""
    _ensure_storage()
    if not JSON_LOG_PATH.exists():
        return {"rag_logs": [], "quiz_logs": [], "flashcard_logs": []}
    try:
        data = json.loads(JSON_LOG_PATH.read_text(encoding="utf-8"))
        return {
            "rag_logs": list(data.get("rag_logs", [])),
            "quiz_logs": list(data.get("quiz_logs", [])),
            "flashcard_logs": list(data.get("flashcard_logs", [])),
        }
    except Exception:
        return {"rag_logs": [], "quiz_logs": [], "flashcard_logs": []}


def _write_csv(path: Path, fieldnames: List[str], rows: List[Dict[str, Any]]) -> None:
    """Ghi file CSV với UTF-8 BOM (utf-8-sig) để mở trực tiếp trên Microsoft Excel không lỗi tiếng Việt."""
    _ensure_storage()
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow(row)


def _persist_all(data: Dict[str, List[Dict[str, Any]]]) -> None:
    """Đồng bộ đồng thời file JSON tổng và 3 file CSV tách biệt."""
    _ensure_storage()
    JSON_LOG_PATH.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    _write_csv(RAG_CSV_PATH, RAG_FIELDS, data["rag_logs"])
    _write_csv(QUIZ_CSV_PATH, QUIZ_FIELDS, data["quiz_logs"])
    _write_csv(FLASHCARD_CSV_PATH, FLASHCARD_FIELDS, data["flashcard_logs"])


def log_rag_interaction(
    *,
    event_id: str,
    query: str,
    tutor_mode: str,
    doc_scope: str,
    provider: str,
    model: str,
    retrieval_ms: float,
    generation_ms: float,
    top_k: int,
    scores: List[float],
    sources_used: List[str],
    answer_chars: int,
) -> Dict[str, Any]:
    """Ghi nhận 1 lượt hỏi đáp RAG (thời gian xử lý, điểm tương đồng, nguồn trích dẫn)."""
    data = load_all_results()
    top1 = round(scores[0], 4) if scores else 0.0
    avg = round(sum(scores) / len(scores), 4) if scores else 0.0
    entry = {
        "event_id": event_id,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "query": query,
        "tutor_mode": tutor_mode,
        "doc_scope": doc_scope,
        "provider": provider,
        "model": model,
        "retrieval_ms": round(retrieval_ms, 1),
        "generation_ms": round(generation_ms, 1),
        "total_ms": round(retrieval_ms + generation_ms, 1),
        "top_k": top_k,
        "num_retrieved": len(scores),
        "top1_score": top1,
        "avg_score": avg,
        "sources_used": " | ".join(sources_used),
        "answer_chars": answer_chars,
        "user_rating": "",
    }
    data["rag_logs"].append(entry)
    _persist_all(data)
    return entry


def update_rag_rating(event_id: str, rating: str) -> None:
    """Cập nhật đánh giá người dùng (Hữu ích / Chưa chính xác) cho lượt hỏi RAG."""
    data = load_all_results()
    changed = False
    for row in data["rag_logs"]:
        if row.get("event_id") == event_id:
            row["user_rating"] = rating
            changed = True
            break
    if changed:
        _persist_all(data)


def log_quiz_result(
    *,
    event_id: str,
    quiz_title: str,
    doc_source: str,
    difficulty: str,
    total_questions: int,
    correct_count: int,
    engine_note: str,
) -> Dict[str, Any]:
    """Ghi nhận kết quả 1 lần nộp bài Trắc nghiệm (Quiz)."""
    data = load_all_results()
    accuracy = (correct_count / total_questions) if total_questions else 0.0
    entry = {
        "event_id": event_id,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "quiz_title": quiz_title,
        "doc_source": doc_source,
        "difficulty": difficulty,
        "total_questions": total_questions,
        "correct_count": correct_count,
        "accuracy_pct": round(accuracy * 100.0, 1),
        "score_10": round(accuracy * 10.0, 2),
        "engine_note": engine_note,
    }
    data["quiz_logs"].append(entry)
    _persist_all(data)
    return entry


def upsert_flashcard_progress(
    *,
    deck_id: str,
    deck_title: str,
    doc_source: str,
    difficulty: str,
    total_cards: int,
    mastered_count: int,
    review_count: int,
    engine_note: str,
) -> Dict[str, Any]:
    """Lưu hoặc cập nhật tiến độ ghi nhớ của 1 bộ Flashcards."""
    data = load_all_results()
    mastery = (mastered_count / total_cards * 100.0) if total_cards else 0.0
    entry = {
        "deck_id": deck_id,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "deck_title": deck_title,
        "doc_source": doc_source,
        "difficulty": difficulty,
        "total_cards": total_cards,
        "mastered_count": mastered_count,
        "review_count": review_count,
        "mastery_pct": round(mastery, 1),
        "engine_note": engine_note,
    }

    updated = False
    for idx, row in enumerate(data["flashcard_logs"]):
        if row.get("deck_id") == deck_id:
            data["flashcard_logs"][idx] = entry
            updated = True
            break
    if not updated:
        data["flashcard_logs"].append(entry)

    _persist_all(data)
    return entry


def get_summary_metrics() -> Dict[str, Any]:
    """Tính các chỉ số tổng hợp phục vụ báo cáo thực nghiệm."""
    data = load_all_results()
    rag = data["rag_logs"]
    quiz = data["quiz_logs"]
    fc = data["flashcard_logs"]

    avg_top1 = round(sum(float(r.get("top1_score", 0.0)) for r in rag) / len(rag) * 100, 1) if rag else 0.0
    avg_ms = round(sum(float(r.get("total_ms", 0.0)) for r in rag) / len(rag), 1) if rag else 0.0
    helpful = sum(1 for r in rag if r.get("user_rating") == "Hữu ích")
    rated = sum(1 for r in rag if r.get("user_rating"))
    avg_quiz = round(sum(float(q.get("score_10", 0.0)) for q in quiz) / len(quiz), 2) if quiz else 0.0
    total_fc = sum(int(f.get("total_cards", 0)) for f in fc)
    mastered_fc = sum(int(f.get("mastered_count", 0)) for f in fc)
    fc_pct = round(mastered_fc / total_fc * 100, 1) if total_fc else 0.0

    return {
        "rag_count": len(rag),
        "avg_top1_pct": avg_top1,
        "avg_latency_ms": avg_ms,
        "helpful_count": helpful,
        "rated_count": rated,
        "quiz_count": len(quiz),
        "avg_quiz_10": avg_quiz,
        "fc_decks": len(fc),
        "fc_mastered": mastered_fc,
        "fc_total": total_fc,
        "fc_mastery_pct": fc_pct,
    }


def read_export_bytes(path: Path) -> bytes:
    """Đọc nội dung file thực nghiệm để tải xuống; tạo file rỗng có header nếu chưa có."""
    data = load_all_results()
    if not path.exists():
        _persist_all(data)
    return path.read_bytes()


def clear_all_results() -> None:
    """Xóa toàn bộ kết quả thực nghiệm đã lưu."""
    _persist_all({"rag_logs": [], "quiz_logs": [], "flashcard_logs": []})
