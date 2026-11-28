"""Tầng tích hợp LLM đa nguồn (Google Gemini, OpenAI, và Chế độ Demo thông minh Offline)."""

from __future__ import annotations

import re
from typing import Dict, List, Tuple

from src.config import (
    LLMConfig,
    PROVIDER_DEMO,
    PROVIDER_GEMINI,
    PROVIDER_OPENAI,
    RAG_SYSTEM_PROMPT,
    TUTOR_MODES,
)
from src.rag_engine import RetrievedChunk


def _format_rag_context(retrieved: List[RetrievedChunk]) -> str:
    """Định dạng các đoạn tri thức truy xuất thành ngữ cảnh có đánh số nguồn."""
    blocks: List[str] = []
    for idx, item in enumerate(retrieved, start=1):
        c = item.chunk
        blocks.append(
            f"[Nguồn {idx}] Tài liệu: {c.doc_name} | Mục/Trang: {c.section} | "
            f"Độ liên quan: {item.score:.0%}\n{c.text}"
        )
    return "\n\n---\n\n".join(blocks)


def _extract_relevant_lines(text: str, query: str, max_lines: int = 4) -> List[str]:
    """Trích các dòng/câu giàu thông tin và khớp tốt nhất với câu hỏi."""
    raw_lines = [ln.strip() for ln in re.split(r"\n+|(?<=[.!?])\s+", text) if len(ln.strip()) >= 20]
    if not raw_lines:
        return [text.strip()] if text.strip() else []

    q_tokens = set(re.findall(r"(?u)\b\w{2,}\b", query.lower()))
    scored: List[Tuple[float, int, str]] = []
    for idx, line in enumerate(raw_lines):
        # Bỏ qua dòng chỉ là tiêu đề markdown ngắn
        if line.startswith("#") and len(line) < 70:
            continue
        l_tokens = set(re.findall(r"(?u)\b\w{2,}\b", line.lower()))
        overlap = len(q_tokens & l_tokens)
        # Ưu tiên câu có nhiều từ khóa trùng + vị trí đầu đoạn
        score = overlap * 2.0 + (1.0 / (idx + 1)) * 0.5
        scored.append((score, idx, line))

    if not scored:
        return raw_lines[:max_lines]

    top = sorted(scored, key=lambda x: x[0], reverse=True)[:max_lines]
    # Sắp xếp lại theo thứ tự xuất hiện tự nhiên trong văn bản
    top_ordered = sorted(top, key=lambda x: x[1])
    return [item[2] for item in top_ordered]


def _synthesize_demo_answer(
    query: str,
    retrieved: List[RetrievedChunk],
    tutor_mode: str,
) -> str:
    """Tổng hợp câu trả lời học tập thông minh dựa trên kết quả RAG thực tế (không cần API key)."""
    if not retrieved:
        return (
            "Hiện chưa có đoạn tài liệu nào khớp với câu hỏi của bạn. "
            "Hãy tải lên tài liệu học tập (PDF, DOCX, TXT, MD) hoặc nhấn **📚 Nạp tài liệu mẫu** "
            "ở thanh bên trái để bắt đầu hỏi đáp RAG."
        )

    best_score = retrieved[0].score
    low_confidence_note = ""
    if best_score < 0.08:
        low_confidence_note = (
            "> 💡 *Lưu ý*: Câu hỏi của bạn có độ khớp từ vựng thấp với kho tài liệu hiện tại. "
            "Dưới đây là các đoạn gần nhất tìm được trong tài liệu:\n\n"
        )

    # Trích xuất các ý cốt lõi từ top chunks
    highlights: List[Tuple[int, str, str, List[str]]] = []
    for idx, item in enumerate(retrieved[:3], start=1):
        lines = _extract_relevant_lines(item.chunk.text, query, max_lines=3)
        cleaned_lines = [re.sub(r"^[-*•]\s*", "", ln) for ln in lines]
        highlights.append((idx, item.chunk.doc_name, item.chunk.section, cleaned_lines))

    if tutor_mode == "Tóm tắt trọng tâm":
        parts = [f"{low_confidence_note}### 📝 Tóm tắt trọng tâm theo tài liệu\n"]
        for idx, doc_name, section, lines in highlights:
            parts.append(f"**{section}** (*{doc_name}*) `[Nguồn {idx}]`:")
            for ln in lines[:2]:
                parts.append(f"- {ln}")
            parts.append("")
        parts.append(
            "👉 *Mẹo ôn tập*: Bạn có thể chuyển sang tab **🗂️ Flashcards** hoặc **📝 Trắc nghiệm (Quiz)** "
            "để tự kiểm tra ngay các kiến thức này."
        )
        return "\n".join(parts).strip()

    if tutor_mode == "Gia sư Socratic (Gợi mở)":
        lead_idx, lead_doc, lead_sec, lead_lines = highlights[0]
        core_point = lead_lines[0] if lead_lines else retrieved[0].chunk.text[:260]
        parts = [
            f"{low_confidence_note}### 🧠 Gợi mở tư duy từ tài liệu\n",
            f"Trước hết, theo mục **{lead_sec}** (*{lead_doc}*), tài liệu nêu rõ:\n",
            f"> {core_point} `[Nguồn {lead_idx}]`\n",
        ]
        if len(highlights) > 1:
            sec2_idx, _, sec2_title, sec2_lines = highlights[1]
            if sec2_lines:
                parts.append(
                    f"Ngoài ra, phần **{sec2_title}** còn bổ sung thêm góc nhìn: "
                    f"{sec2_lines[0]} `[Nguồn {sec2_idx}]`\n"
                )
        parts.extend(
            [
                "**🤔 Câu hỏi gợi mở để bạn tự suy luận:**",
                f"1. Nếu áp dụng kiến thức về **{lead_sec}** vào một sản phẩm/tình huống thực tế bạn từng dùng, bạn sẽ thấy điểm nào rõ rệt nhất?",
                "2. Theo bạn, điều gì sẽ xảy ra nếu thiếu yếu tố cốt lõi vừa nêu ở trên? Hãy thử trả lời ngắn gọn để chúng ta cùng phân tích sâu hơn!",
            ]
        )
        return "\n".join(parts).strip()

    # Mặc định: Giải thích dễ hiểu
    lead_idx, lead_doc, lead_sec, lead_lines = highlights[0]
    parts = [
        f"{low_confidence_note}### 📖 Giải đáp dựa trên tài liệu học tập\n",
        f"Dựa trên nội dung liên quan nhất tại mục **{lead_sec}** (*{lead_doc}*), câu trả lời trọng tâm như sau:\n",
    ]

    for ln in lead_lines:
        parts.append(f"- {ln} `[Nguồn {lead_idx}]`")

    if len(highlights) > 1:
        parts.append("\n**🔎 Thông tin bổ sung liên quan:**")
        for idx, doc_name, section, lines in highlights[1:]:
            if lines:
                parts.append(f"- **{section}** (*{doc_name}*): {lines[0]} `[Nguồn {idx}]`")

    parts.append(
        "\n*Bạn có thể mở mục **📚 Nguồn trích dẫn** ngay bên dưới để xem nguyên văn từng đoạn tài liệu được truy xuất.*"
    )
    return "\n".join(parts).strip()


class LLMService:
    """Dịch vụ gọi LLM thống nhất cho Chat RAG và các công cụ sinh học liệu."""

    @staticmethod
    def _discover_gemini_models(client) -> List[str]:
        """Tự động liệt kê các model Gemini hỗ trợ sinh văn bản từ tài khoản API của người dùng."""
        found: List[str] = []
        skip_keywords = ("embedding", "imagen", "veo", "tts", "audio", "live", "image", "robotics", "computer")
        try:
            for m in client.models.list():
                m_name = getattr(m, "name", "") or ""
                short_name = m_name.replace("models/", "").strip()
                if not short_name.startswith("gemini-"):
                    continue
                if any(k in short_name.lower() for k in skip_keywords):
                    continue
                actions = getattr(m, "supported_actions", None) or []
                if actions and not any("generate" in str(a).lower() for a in actions):
                    continue
                found.append(short_name)
        except Exception:
            return []

        # Ưu tiên các dòng flash/pro mới nhất lên đầu
        def _rank(name: str) -> tuple:
            low = name.lower()
            ver = 0
            if "3.5" in low:
                ver = 5
            elif "3.1" in low:
                ver = 4
            elif "3-" in low or "3.0" in low:
                ver = 3
            elif "2.5" in low:
                ver = 2
            elif "2.0" in low:
                ver = 1
            is_flash = 1 if "flash" in low else 0
            return (-ver, -is_flash, low)

        return sorted(set(found), key=_rank)

    @classmethod
    def _call_gemini(
        cls,
        system_prompt: str,
        user_prompt: str,
        config: LLMConfig,
        expect_json: bool = False,
    ) -> Tuple[str, str]:
        from google import genai
        from google.genai import types

        client = genai.Client(api_key=config.api_key)
        gen_config_kwargs = {
            "system_instruction": system_prompt,
            "temperature": config.temperature,
        }
        if expect_json:
            gen_config_kwargs["response_mime_type"] = "application/json"

        candidates: List[str] = []
        if config.model and not config.model.startswith("auto"):
            candidates.append(config.model)

        for fb in (
            "gemini-3-flash-preview",
            "gemini-3.1-pro-preview",
            "gemini-2.5-flash",
            "gemini-2.5-flash-lite",
        ):
            if fb not in candidates:
                candidates.append(fb)

        last_exc: Exception | None = None
        tried: set[str] = set()

        def _try_list(model_list: List[str]) -> Tuple[str, str] | None:
            nonlocal last_exc
            for model_name in model_list:
                if model_name in tried:
                    continue
                tried.add(model_name)
                try:
                    response = client.models.generate_content(
                        model=model_name,
                        contents=user_prompt,
                        config=types.GenerateContentConfig(**gen_config_kwargs),
                    )
                    text = getattr(response, "text", None)
                    if text:
                        return text.strip(), model_name
                except Exception as exc:
                    last_exc = exc
                    err_str = str(exc)
                    # Tự động chuyển sang model khả dụng khác nếu model bị 404 hoặc hết quota tạm thời (429)
                    if any(code in err_str for code in ("404", "NOT_FOUND", "429", "RESOURCE_EXHAUSTED")):
                        continue
                    raise
            return None

        res = _try_list(candidates)
        if res is not None:
            return res

        # Dự phòng thông minh: tự dò toàn bộ model khả dụng trực tiếp từ tài khoản API của người dùng
        discovered = cls._discover_gemini_models(client)
        res = _try_list(discovered)
        if res is not None:
            return res

        if last_exc:
            raise last_exc
        raise RuntimeError("Google Gemini không trả về nội dung văn bản.")

    @staticmethod
    def _call_openai(
        system_prompt: str,
        user_prompt: str,
        config: LLMConfig,
        expect_json: bool = False,
    ) -> str:
        from openai import OpenAI

        client = OpenAI(api_key=config.api_key)
        messages = [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ]
        kwargs = {
            "model": config.model,
            "messages": messages,
            "temperature": config.temperature,
        }
        response = client.chat.completions.create(**kwargs)
        content = response.choices[0].message.content if response.choices else ""
        if not content:
            raise RuntimeError("OpenAI không trả về nội dung văn bản.")
        return content.strip()

    @classmethod
    def generate_raw_completion(
        cls,
        system_prompt: str,
        user_prompt: str,
        config: LLMConfig,
        expect_json: bool = False,
    ) -> str:
        """Gọi trực tiếp Gemini hoặc OpenAI API; ném ngoại lệ nếu chưa cấu hình API key."""
        if config.provider == PROVIDER_GEMINI:
            if not config.api_key:
                raise ValueError("Chưa nhập GEMINI_API_KEY.")
            text, _ = cls._call_gemini(system_prompt, user_prompt, config, expect_json=expect_json)
            return text

        if config.provider == PROVIDER_OPENAI:
            if not config.api_key:
                raise ValueError("Chưa nhập OPENAI_API_KEY.")
            return cls._call_openai(system_prompt, user_prompt, config, expect_json=expect_json)

        raise ValueError("Chế độ Demo không sử dụng API ngoài.")

    @classmethod
    def generate_rag_answer(
        cls,
        query: str,
        retrieved: List[RetrievedChunk],
        chat_history: List[Dict[str, str]],
        tutor_mode: str,
        config: LLMConfig,
    ) -> Tuple[str, str]:
        """Sinh câu trả lời RAG từ ngữ cảnh tài liệu; tự động fallback về Demo nếu lỗi API."""
        mode_meta = TUTOR_MODES.get(tutor_mode, next(iter(TUTOR_MODES.values())))
        system_prompt = RAG_SYSTEM_PROMPT.format(mode_instruction=mode_meta["instruction"])

        if config.provider == PROVIDER_DEMO or not config.api_key:
            note = "Chế độ Demo thông minh (RAG cục bộ)"
            if config.provider != PROVIDER_DEMO and not config.api_key:
                note = f"Chưa nhập API Key cho {config.provider} → Tự động dùng Chế độ Demo thông minh"
            return _synthesize_demo_answer(query, retrieved, tutor_mode), note

        # Xây dựng lịch sử hội thoại gần nhất (tối đa 4 lượt để tiết kiệm token)
        recent_history = chat_history[-4:]
        history_lines: List[str] = []
        for msg in recent_history:
            role_label = "Người dùng" if msg.get("role") == "user" else "StudyAI"
            history_lines.append(f"{role_label}: {msg.get('content', '')[:500]}")
        history_block = "\n".join(history_lines) if history_lines else "(Chưa có lịch sử trước đó)"

        context_block = (
            _format_rag_context(retrieved)
            if retrieved
            else "(Kho tài liệu đang trống hoặc không tìm thấy đoạn phù hợp.)"
        )

        user_prompt = (
            f"[LỊCH SỬ HỘI THOẠI GẦN ĐÂY]:\n{history_block}\n\n"
            f"[NGỮ CẢNH TÀI LIỆU]:\n{context_block}\n\n"
            f"[CÂU HỎI CỦA NGƯỜI DÙNG]:\n{query}"
        )

        try:
            if config.provider == PROVIDER_GEMINI:
                answer, used_model = cls._call_gemini(system_prompt, user_prompt, config, expect_json=False)
                return answer, f"{config.provider} ({used_model})"
            answer = cls.generate_raw_completion(system_prompt, user_prompt, config, expect_json=False)
            return answer, f"{config.provider} ({config.model})"
        except Exception as exc:
            fallback = _synthesize_demo_answer(query, retrieved, tutor_mode)
            warning = (
                f"⚠️ *Không gọi được {config.provider} ({exc}). "
                f"Hệ thống đã tự động chuyển sang Chế độ Demo thông minh để không gián đoạn việc học.*\n\n"
            )
            return warning + fallback, "Fallback → Chế độ Demo thông minh"
