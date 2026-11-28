"""Bộ sinh tự động Flashcards và Trắc nghiệm (Quiz) từ tài liệu học tập."""

from __future__ import annotations

import csv
import io
import json
import random
import re
from dataclasses import dataclass
from typing import Any, List, Tuple

from src.config import (
    FLASHCARD_PROMPT_TEMPLATE,
    LLMConfig,
    PROVIDER_DEMO,
    QUIZ_PROMPT_TEMPLATE,
)
from src.document_loader import DocumentChunk
from src.llm_service import LLMService


@dataclass
class Flashcard:
    """Thẻ ghi nhớ học tập (Flashcard)."""

    card_id: int
    front: str
    back: str
    hint: str
    source: str
    status: str = "new"  # new | mastered | review


@dataclass
class QuizQuestion:
    """Câu hỏi trắc nghiệm 4 phương án kèm giải thích & nguồn."""

    question_id: int
    question: str
    options: List[str]
    answer_index: int
    explanation: str
    source: str


def _parse_json_array(raw_text: str) -> List[Any]:
    """Trích xuất và giải mã mảng JSON an toàn từ phản hồi LLM."""
    cleaned = raw_text.strip()
    # Bóc tách khỏi fenced code block ```json ... ``` nếu có
    fence_match = re.search(r"```(?:json)?\s*(\[[\s\S]*?\])\s*```", cleaned, re.IGNORECASE)
    if fence_match:
        cleaned = fence_match.group(1)
    else:
        start = cleaned.find("[")
        end = cleaned.rfind("]")
        if start != -1 and end != -1 and end > start:
            cleaned = cleaned[start : end + 1]

    data = json.loads(cleaned)
    if not isinstance(data, list):
        raise ValueError("Kết quả JSON không phải là danh sách (array).")
    return data


def _build_study_context(chunks: List[DocumentChunk]) -> str:
    """Gộp các đoạn văn bản kèm tên file & mục để đưa vào prompt sinh học liệu."""
    blocks = [
        f"[{c.doc_name} — {c.section}]\n{c.text}"
        for c in chunks
    ]
    return "\n\n---\n\n".join(blocks)


def _extract_concept_pairs(chunks: List[DocumentChunk]) -> List[Tuple[str, str, str]]:
    """
    Khai thác các cặp (Khái niệm/Tiêu đề, Giải thích, Nguồn) từ tài liệu cho chế độ Demo Offline.
    Hỗ trợ Markdown bullet định nghĩa (**Thuật ngữ**: Giải thích), câu định nghĩa ('X là ...'),
    và cặp Tiêu đề mục -> nội dung tóm tắt.
    """
    pairs: List[Tuple[str, str, str]] = []
    seen_terms = set()

    for chunk in chunks:
        source_label = f"{chunk.doc_name} — {chunk.section}"
        lines = [ln.strip() for ln in chunk.text.split("\n") if ln.strip()]

        for line in lines:
            # 1. Dạng: - **Thuật ngữ**: Nội dung giải thích...
            bold_match = re.match(r"^(?:[-*•\d\.\)]+\s*)?\*\*(.+?)\*\*\s*[:–—-]\s*(.+)$", line)
            if bold_match:
                term = bold_match.group(1).strip(" :.-")
                desc = bold_match.group(2).strip()
                key = term.lower()
                if 3 <= len(term) <= 90 and len(desc) >= 20 and key not in seen_terms:
                    seen_terms.add(key)
                    pairs.append((term, desc, source_label))
                continue

            # 2. Dạng: - Thuật ngữ: Nội dung giải thích...
            colon_match = re.match(r"^(?:[-*•]\s+)([^:]{4,65}):\s+(.{20,})$", line)
            if colon_match:
                term = colon_match.group(1).strip(" *.-")
                desc = colon_match.group(2).strip()
                key = term.lower()
                if key not in seen_terms:
                    seen_terms.add(key)
                    pairs.append((term, desc, source_label))
                continue

            # 3. Dạng câu định nghĩa: "X là ..."
            def_match = re.match(r"^([A-ZÀ-Ỹ][^.,:;]{3,60}?)\s+(là|được hiểu là|bao gồm)\s+(.{25,})$", line)
            if def_match:
                term = def_match.group(1).strip(" #*-")
                desc = f"{def_match.group(1).strip()} {def_match.group(2)} {def_match.group(3).strip()}"
                key = term.lower()
                if key not in seen_terms:
                    seen_terms.add(key)
                    pairs.append((term, desc, source_label))

    # 4. Bổ sung từ tiêu đề mục nếu số lượng cặp trích xuất còn ít
    for chunk in chunks:
        sec_clean = re.sub(r"^\d+[\.\)]\s*", "", chunk.section).strip()
        key = sec_clean.lower()
        if (
            sec_clean
            and key not in seen_terms
            and not key.startswith(("trang ", "nội dung chính", "phần mở đầu"))
        ):
            body_lines = [
                re.sub(r"^[-*•#]+\s*", "", ln.strip())
                for ln in chunk.text.split("\n")
                if ln.strip() and not ln.strip().startswith("#")
            ]
            summary = " ".join(body_lines[:2]).strip()
            if len(summary) >= 30:
                seen_terms.add(key)
                pairs.append((sec_clean, summary[:320], f"{chunk.doc_name} — {chunk.section}"))

    # 5. Nếu tài liệu là văn xuôi hoàn toàn không có heading/bullet, tách theo câu dài có nghĩa
    if len(pairs) < 4:
        for idx, chunk in enumerate(chunks, start=1):
            sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+", chunk.text) if len(s.strip()) >= 45]
            if sentences:
                term = f"Ý trọng tâm {idx} ({chunk.section})"
                if term.lower() not in seen_terms:
                    seen_terms.add(term.lower())
                    pairs.append((term, sentences[0][:300], f"{chunk.doc_name} — {chunk.section}"))

    return pairs


def _generate_demo_flashcards(
    chunks: List[DocumentChunk],
    num_cards: int,
    difficulty: str,
) -> List[Flashcard]:
    """Sinh Flashcards thực chất từ nội dung tài liệu ở chế độ Demo Offline."""
    pairs = _extract_concept_pairs(chunks)
    if not pairs:
        return []

    selected = pairs[:num_cards]
    cards: List[Flashcard] = []

    for idx, (term, desc, source) in enumerate(selected, start=1):
        if difficulty == "Nâng cao":
            front = f"Phân tích bản chất và vai trò của '{term}' trong tài liệu?"
        elif difficulty == "Trung bình":
            front = f"'{term}' được trình bày như thế nào trong bài học?"
        else:
            front = f"Khái niệm / nội dung chính của '{term}' là gì?"

        words = [w for w in re.findall(r"(?u)\b\w{3,}\b", desc) if w.lower() not in term.lower()]
        hint_words = ", ".join(words[:4]) if words else "Xem lại phần định nghĩa cốt lõi"
        hint = f"Từ khóa gợi nhớ: {hint_words}..."

        cards.append(
            Flashcard(
                card_id=idx,
                front=front,
                back=desc,
                hint=hint,
                source=source,
                status="new",
            )
        )

    return cards


def _generate_demo_quiz(
    chunks: List[DocumentChunk],
    num_questions: int,
    difficulty: str,
) -> List[QuizQuestion]:
    """Sinh câu hỏi trắc nghiệm 4 đáp án thực chất từ nội dung tài liệu ở chế độ Demo Offline."""
    pairs = _extract_concept_pairs(chunks)
    if not pairs:
        return []

    rng = random.Random(len(chunks) * 31 + num_questions)
    target_pairs = pairs[:num_questions]
    all_descriptions = [p[1] for p in pairs]
    all_terms = [p[0] for p in pairs]

    fallback_distractors = [
        "Một phương pháp chỉ áp dụng cho lưu trữ phần cứng cấp thấp, không liên quan đến ngữ cảnh bài học.",
        "Quy trình bỏ qua phản hồi của người học và không cần kiểm chứng với tài liệu gốc.",
        "Kỹ thuật nén dữ liệu hình ảnh nhị phân nhằm giảm kích thước tệp tin trên đĩa.",
        "Một mô hình mạng máy tính tầng vật lý chuyên dùng cho truyền dẫn cáp quang.",
    ]

    questions: List[QuizQuestion] = []

    for idx, (term, desc, source) in enumerate(target_pairs, start=1):
        # Xen kẽ 2 dạng câu hỏi: hỏi định nghĩa từ khái niệm & hỏi khái niệm từ định nghĩa
        ask_term_from_desc = (idx % 2 == 0) and len(all_terms) >= 4

        if ask_term_from_desc:
            short_desc = desc[:200] + ("..." if len(desc) > 200 else "")
            if difficulty == "Nâng cao":
                q_text = f"Khái niệm nào sau đây tương ứng chính xác nhất với mô tả: \"{short_desc}\"?"
            else:
                q_text = f"Phát biểu nào sau đây là tên gọi đúng của nội dung: \"{short_desc}\"?"

            correct_opt = term
            distractor_pool = [t for t in all_terms if t != term]
            rng.shuffle(distractor_pool)
            distractors = distractor_pool[:3]
            while len(distractors) < 3:
                distractors.append(f"Khái niệm không có trong tài liệu ({len(distractors) + 1})")
        else:
            if difficulty == "Nâng cao":
                q_text = f"Theo tài liệu học tập, phát biểu nào mô tả chính xác nhất về '{term}'?"
            else:
                q_text = f"Theo tài liệu, '{term}' có nội dung chính là gì?"

            correct_opt = desc[:180] + ("..." if len(desc) > 180 else "")
            distractor_pool = [
                (d[:180] + ("..." if len(d) > 180 else ""))
                for d in all_descriptions
                if d != desc
            ]
            rng.shuffle(distractor_pool)
            distractors = distractor_pool[:3]
            fb_idx = 0
            while len(distractors) < 3:
                distractors.append(fallback_distractors[fb_idx % len(fallback_distractors)])
                fb_idx += 1

        options = [correct_opt] + distractors[:3]
        rng.shuffle(options)
        answer_index = options.index(correct_opt)

        explanation = (
            f"Theo tài liệu ({source}), '{term}' được giải thích là: {desc}"
        )

        questions.append(
            QuizQuestion(
                question_id=idx,
                question=q_text,
                options=options,
                answer_index=answer_index,
                explanation=explanation,
                source=source,
            )
        )

    return questions


def generate_flashcards(
    chunks: List[DocumentChunk],
    num_cards: int,
    difficulty: str,
    topic: str,
    config: LLMConfig,
) -> Tuple[List[Flashcard], str]:
    """Tạo bộ Flashcards từ danh sách đoạn tài liệu bằng LLM hoặc chế độ Demo Offline."""
    if not chunks:
        return [], "Chưa có tài liệu để tạo Flashcards."

    if config.provider == PROVIDER_DEMO or not config.api_key:
        cards = _generate_demo_flashcards(chunks, num_cards, difficulty)
        note = "Sinh tự động bằng Chế độ Demo thông minh (Offline)"
        return cards, note

    topic_clause = (
        f'- Tập trung ưu tiên vào chủ đề: "{topic.strip()}".'
        if topic.strip()
        else "- Bao quát đều các nội dung quan trọng nhất trong tài liệu."
    )
    user_prompt = FLASHCARD_PROMPT_TEMPLATE.format(
        num_cards=num_cards,
        difficulty=difficulty,
        topic_clause=topic_clause,
        context=_build_study_context(chunks),
    )

    try:
        raw = LLMService.generate_raw_completion(
            system_prompt="Bạn là chuyên gia sư phạm tạo thẻ Flashcards chính xác dạng JSON.",
            user_prompt=user_prompt,
            config=config,
            expect_json=True,
        )
        items = _parse_json_array(raw)
        cards: List[Flashcard] = []
        for idx, item in enumerate(items[:num_cards], start=1):
            if not isinstance(item, dict):
                continue
            front = str(item.get("front", "")).strip()
            back = str(item.get("back", "")).strip()
            if not front or not back:
                continue
            cards.append(
                Flashcard(
                    card_id=idx,
                    front=front,
                    back=back,
                    hint=str(item.get("hint", "Tự nhớ lại ý chính trước khi xem đáp án.")).strip(),
                    source=str(item.get("source", chunks[0].doc_name)).strip(),
                    status="new",
                )
            )
        if not cards:
            raise ValueError("LLM không trả về thẻ Flashcard hợp lệ nào.")
        return cards, f"Sinh bởi {config.provider} ({config.model})"
    except Exception as exc:
        fallback = _generate_demo_flashcards(chunks, num_cards, difficulty)
        return fallback, f"Lỗi gọi {config.provider} ({exc}) → Tự động sinh bằng Chế độ Demo thông minh"


def generate_quiz(
    chunks: List[DocumentChunk],
    num_questions: int,
    difficulty: str,
    topic: str,
    config: LLMConfig,
) -> Tuple[List[QuizQuestion], str]:
    """Tạo bộ câu hỏi trắc nghiệm từ tài liệu bằng LLM hoặc chế độ Demo Offline."""
    if not chunks:
        return [], "Chưa có tài liệu để tạo Trắc nghiệm."

    if config.provider == PROVIDER_DEMO or not config.api_key:
        questions = _generate_demo_quiz(chunks, num_questions, difficulty)
        return questions, "Sinh tự động bằng Chế độ Demo thông minh (Offline)"

    topic_clause = (
        f'- Tập trung câu hỏi vào chủ đề: "{topic.strip()}".'
        if topic.strip()
        else "- Phân bổ đều câu hỏi trên toàn bộ nội dung tài liệu."
    )
    user_prompt = QUIZ_PROMPT_TEMPLATE.format(
        num_questions=num_questions,
        difficulty=difficulty,
        topic_clause=topic_clause,
        context=_build_study_context(chunks),
    )

    try:
        raw = LLMService.generate_raw_completion(
            system_prompt="Bạn là giảng viên ra đề trắc nghiệm chuẩn xác, chỉ trả về JSON hợp lệ.",
            user_prompt=user_prompt,
            config=config,
            expect_json=True,
        )
        items = _parse_json_array(raw)
        questions: List[QuizQuestion] = []
        for idx, item in enumerate(items[:num_questions], start=1):
            if not isinstance(item, dict):
                continue
            q_text = str(item.get("question", "")).strip()
            options = item.get("options", [])
            if not q_text or not isinstance(options, list) or len(options) < 2:
                continue
            clean_opts = [str(o).strip() for o in options[:4]]
            while len(clean_opts) < 4:
                clean_opts.append("Tất cả các phương án trên đều sai.")
            try:
                ans_idx = int(item.get("answer_index", 0))
            except (TypeError, ValueError):
                ans_idx = 0
            ans_idx = max(0, min(len(clean_opts) - 1, ans_idx))

            questions.append(
                QuizQuestion(
                    question_id=idx,
                    question=q_text,
                    options=clean_opts,
                    answer_index=ans_idx,
                    explanation=str(item.get("explanation", "Xem lại phần kiến thức liên quan trong tài liệu.")).strip(),
                    source=str(item.get("source", chunks[0].doc_name)).strip(),
                )
            )
        if not questions:
            raise ValueError("LLM không trả về câu hỏi trắc nghiệm hợp lệ nào.")
        return questions, f"Sinh bởi {config.provider} ({config.model})"
    except Exception as exc:
        fallback = _generate_demo_quiz(chunks, num_questions, difficulty)
        return fallback, f"Lỗi gọi {config.provider} ({exc}) → Tự động sinh bằng Chế độ Demo thông minh"


def export_flashcards_csv(cards: List[Flashcard]) -> str:
    """Xuất bộ Flashcards ra định dạng CSV (tương thích Anki / Quizlet)."""
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["Front", "Back", "Hint", "Source", "Status"])
    for c in cards:
        writer.writerow([c.front, c.back, c.hint, c.source, c.status])
    return output.getvalue()
