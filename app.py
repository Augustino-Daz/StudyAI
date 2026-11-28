"""Dò Bài AI (StudyAI) — Giao diện Figma kết hợp khung Chatbot AI cố định dưới cùng kiểu Antigravity."""

from __future__ import annotations

import html
import os
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List

import streamlit as st

try:
    from dotenv import load_dotenv
except ImportError:
    def load_dotenv() -> bool:  # type: ignore[misc]
        return False

from src.config import (
    DEFAULT_TOP_K,
    DIFFICULTY_LEVELS,
    LLMConfig,
    MODEL_OPTIONS,
    PROVIDER_DEMO,
    PROVIDER_GEMINI,
    PROVIDER_OPENAI,
    PROVIDERS,
    SUPPORTED_EXTENSIONS,
    TUTOR_MODES,
)
from src.document_loader import load_document_from_bytes, load_document_from_path
from src.experiment_logger import (
    log_quiz_result,
    log_rag_interaction,
    update_rag_rating,
    upsert_flashcard_progress,
)
from src.llm_service import LLMService
from src.rag_engine import RAGKnowledgeBase
from src.study_tools import (
    Flashcard,
    QuizQuestion,
    export_flashcards_csv,
    generate_flashcards,
    generate_quiz,
)
from src.ui_components import (
    inject_figma_css,
    render_citations,
    render_composer_status_bar,
    render_doc_status_list,
    render_flashcard_view,
    render_top_header,
)

load_dotenv()

SAMPLE_DOCS_DIR = Path(__file__).resolve().parent / "sample_docs"


def _init_session_state() -> None:
    """Khởi tạo trạng thái phiên học tập."""
    defaults: Dict[str, Any] = {
        "kb": RAGKnowledgeBase(),
        "processed_uploads": set(),
        # "upload" (Màn hình tải tài liệu Figma) -> tự động chuyển sang "chat" ngay khi có tài liệu
        "screen": "upload",
        "messages": [],
        "msg_counter": 0,
        "pending_prompt": "",
        # Công cụ ẩn trong nút dấu cộng ➕: None | "flashcards" | "quiz" | "tutor" | "upload_more" | "suggestions"
        "active_tool": None,
        "tutor_mode": "Giải thích dễ hiểu",
        "doc_scope": "Tất cả tài liệu",
        "quiz_history": [],
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val


def _next_id(prefix: str) -> str:
    st.session_state.msg_counter += 1
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"{prefix}_{stamp}_{st.session_state.msg_counter}"


def _sync_flashcard_log(msg: Dict[str, Any]) -> None:
    """Lưu/cập nhật tiến độ bộ Flashcards ra ổ cứng (JSON + CSV)."""
    cards: List[Flashcard] = msg.get("cards", [])
    mastered = sum(1 for c in cards if c.status == "mastered")
    review = sum(1 for c in cards if c.status == "review")
    upsert_flashcard_progress(
        deck_id=msg["id"],
        deck_title=msg.get("title", "Bộ Flashcards"),
        doc_source=msg.get("doc_source", "Tất cả tài liệu"),
        difficulty=msg.get("difficulty", "Trung bình"),
        total_cards=len(cards),
        mastered_count=mastered,
        review_count=review,
        engine_note=msg.get("engine_note", ""),
    )


def _announce_loaded_documents(new_names: List[str]) -> None:
    """Tạo tin nhắn chào mừng tự động ngay khi tải tài liệu xong để người học bắt đầu chat luôn."""
    kb: RAGKnowledgeBase = st.session_state.kb
    stats = kb.get_stats()
    doc_list_md = ", ".join(f"**{name}**" for name in new_names)
    st.session_state.messages.append(
        {
            "id": _next_id("sys"),
            "role": "assistant",
            "msg_type": "text",
            "content": (
                f"✅ Đã phân tích và lập chỉ mục xong tài liệu: {doc_list_md} "
                f"(*tổng cộng {stats['num_chunks']} đoạn tri thức RAG sẵn sàng*).\n\n"
                "Bạn có thể **nhập câu hỏi ngay ở khung chat cố định bên dưới**, chọn nhanh một câu hỏi gợi ý, "
                "hoặc bấm nút **➕** để tạo **Flashcards tự động**, **Trắc nghiệm (Quiz)** hay đổi **Chế độ gia sư**!"
            ),
            "sources": [],
            "engine_note": "Hệ thống RAG đã sẵn sàng",
            "tutor_mode": st.session_state.tutor_mode,
        }
    )


def _load_sample_documents(open_chat: bool = True) -> int:
    """Nạp các tài liệu mẫu từ sample_docs/ và tự động chuyển vào khung Chatbot AI."""
    kb: RAGKnowledgeBase = st.session_state.kb
    if not SAMPLE_DOCS_DIR.exists():
        return 0

    loaded_names: List[str] = []
    for file_path in sorted(SAMPLE_DOCS_DIR.iterdir()):
        if file_path.is_file() and file_path.suffix.lower().lstrip(".") in SUPPORTED_EXTENSIONS:
            doc = load_document_from_path(file_path)
            kb.add_document(doc)
            loaded_names.append(doc.name)

    if loaded_names and open_chat:
        st.session_state.screen = "chat"
        _announce_loaded_documents(loaded_names)
    return len(loaded_names)


def _export_chat_markdown(messages: List[Dict[str, Any]]) -> str:
    """Xuất toàn bộ phiên hội thoại (Chat + Flashcards + Quiz) ra file Markdown."""
    lines = [
        "# Nhật ký học tập — Dò Bài AI (StudyAI)",
        f"*Xuất lúc: {datetime.now().strftime('%d/%m/%Y %H:%M')}*\n",
    ]
    for msg in messages:
        role = "👤 Học viên" if msg["role"] == "user" else "✨ Dò Bài AI"
        lines.append(f"## {role}\n")
        msg_type = msg.get("msg_type", "text")
        if msg_type == "flashcards":
            cards: List[Flashcard] = msg.get("cards", [])
            lines.append(f"**Bộ Flashcards ({len(cards)} thẻ)**\n")
            for idx, c in enumerate(cards, start=1):
                lines.append(f"{idx}. **Hỏi:** {c.front}\n   - **Đáp:** {c.back}\n   - *Nguồn:* {c.source}")
        elif msg_type == "quiz":
            questions: List[QuizQuestion] = msg.get("questions", [])
            labels = ["A", "B", "C", "D"]
            lines.append(f"**Bài Trắc nghiệm ({len(questions)} câu)**\n")
            for idx, q in enumerate(questions, start=1):
                lines.append(f"{idx}. **{q.question}** (Đáp án: **{labels[q.answer_index]}**)")
                lines.append(f"   - *Giải thích:* {q.explanation}")
        else:
            lines.append(msg.get("content", ""))
            sources = msg.get("sources") or []
            if sources:
                lines.append("\n**Nguồn trích dẫn:**")
                for idx, item in enumerate(sources, start=1):
                    lines.append(f"- `[Nguồn {idx}]` {item.chunk.doc_name} — {item.chunk.section} ({item.score:.0%})")
        lines.append("\n---\n")
    return "\n".join(lines)


def _render_figma_sidebar() -> LLMConfig:
    """Thanh điều hướng bên trái tối chuẩn Figma (giữ nguyên các mục menu tượng trưng)."""
    kb: RAGKnowledgeBase = st.session_state.kb
    current_screen = st.session_state.screen

    with st.sidebar:
        # Brand logo
        st.markdown(
            """
            <div class="sb-brand">
                <div class="sb-brand-icon">✨</div>
                <div>
                    <div class="sb-brand-title">Dò Bài AI</div>
                    <div class="sb-brand-sub">HỌC TẬP THÔNG MINH</div>
                </div>
            </div>
            <div class="sb-section-label">BẢNG ĐIỀU KHIỂN</div>
            """,
            unsafe_allow_html=True,
        )

        # Các mục tượng trưng phía trên (giữ nguyên bố cục Figma)
        st.markdown(
            """
            <div class="sb-nav-static"><span>🏠</span><span>Trang tổng quan</span></div>
            <div class="sb-nav-static"><span>📚</span><span>Thư viện tài liệu</span></div>
            """,
            unsafe_allow_html=True,
        )

        # Mục Tải tài liệu (chức năng thực tế)
        if st.button(
            "⬆️   Tải tài liệu" + ("   •" if current_screen == "upload" else ""),
            key="nav_upload",
            type="primary" if current_screen == "upload" else "secondary",
            use_container_width=True,
        ):
            st.session_state.screen = "upload"
            st.session_state.active_tool = None
            st.rerun()

        # Mục Phân tích AI (tượng trưng)
        st.markdown(
            '<div class="sb-nav-static"><span>🧠</span><span>Phân tích AI</span></div>',
            unsafe_allow_html=True,
        )

        # Mục Dò bài AI (chức năng thực tế - khung chatbot cố định)
        if st.button(
            "✨   Dò bài AI" + ("   •" if current_screen == "chat" else ""),
            key="nav_chat",
            type="primary" if current_screen == "chat" else "secondary",
            use_container_width=True,
        ):
            if kb.is_empty:
                _load_sample_documents(open_chat=True)
            else:
                st.session_state.screen = "chat"
            st.rerun()

        # Các mục tượng trưng phía dưới (giữ nguyên bố cục Figma)
        st.markdown(
            """
            <div class="sb-nav-static"><span>🕒</span><span>Lịch sử học tập</span></div>
            <div class="sb-nav-static"><span>📊</span><span>Thống kê kết quả</span></div>
            <div class="sb-nav-static"><span>⚙️</span><span>Cài đặt & trợ giúp</span></div>
            """,
            unsafe_allow_html=True,
        )

        # Thẻ "Trợ lý học tập của bạn" giống hệt đáy sidebar trong Figma
        st.markdown(
            """
            <div class="sb-assistant-card">
                <div class="sb-assistant-icon">🎓</div>
                <div class="sb-assistant-title">Trợ lý học tập của bạn</div>
                <div class="sb-assistant-desc">
                    Cùng luyện tập mỗi ngày, ghi nhớ tốt hơn và tự tin khi kiểm tra.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button("✨  Bắt đầu dò bài  →", key="sb_cta_start", type="primary", use_container_width=True):
            if kb.is_empty:
                _load_sample_documents(open_chat=True)
            else:
                st.session_state.screen = "chat"
            st.rerun()

        # Cấu hình LLM gọn gàng trong expander (không phá bố cục Figma)
        with st.expander("🔌 Cấu hình LLM / API Key", expanded=False):
            provider = st.selectbox("Nhà cung cấp", options=PROVIDERS, index=0)
            model = st.selectbox("Mô hình", options=MODEL_OPTIONS[provider], index=0)
            api_key = ""
            if provider == PROVIDER_GEMINI:
                api_key = st.text_input(
                    "Gemini API Key",
                    value=os.getenv("GEMINI_API_KEY", ""),
                    type="password",
                    placeholder="AIza...",
                )
            elif provider == PROVIDER_OPENAI:
                api_key = st.text_input(
                    "OpenAI API Key",
                    value=os.getenv("OPENAI_API_KEY", ""),
                    type="password",
                    placeholder="sk-...",
                )
            else:
                st.caption("Chạy Offline RAG không cần API Key.")

            top_k = st.slider("Top-K đoạn RAG", 2, 8, DEFAULT_TOP_K)
            temperature = st.slider("Temperature", 0.0, 1.0, 0.3, 0.1)

    return LLMConfig(
        provider=provider,
        model=model,
        api_key=api_key.strip(),
        temperature=temperature,
        top_k=top_k,
    )


def _render_upload_screen() -> None:
    """Màn hình Tải tài liệu lên hệ thống chuẩn bố cục Figma — tải xong tự mở Chatbot AI."""
    kb: RAGKnowledgeBase = st.session_state.kb

    # Hàng tiêu đề + nút Nạp tài liệu mẫu bên phải
    h_left, h_right = st.columns([3.4, 1.1], vertical_alignment="bottom")
    with h_left:
        st.markdown(
            """
            <div class="page-kicker">KHÔNG GIAN HỌC TẬP / TẢI TÀI LIỆU LÊN HỆ THỐNG</div>
            <div class="page-title">Tải tài liệu lên hệ thống</div>
            <p class="page-subtitle">Thêm nguồn kiến thức để Dò Bài AI chuẩn bị hội thoại RAG, Flashcards và câu hỏi trắc nghiệm.</p>
            """,
            unsafe_allow_html=True,
        )
    with h_right:
        if st.button("📚 Nạp tài liệu mẫu", key="top_load_sample", use_container_width=True):
            _load_sample_documents(open_chat=True)
            st.rerun()

    # Bố cục 2 cột chuẩn Figma: 68% trái (Dropzone + Trạng thái) | 32% phải (Hướng dẫn + Riêng tư + Đi tiếp)
    col_main, col_side = st.columns([2.15, 1.0], gap="large")

    with col_main:
        # Thẻ Dropzone tải tài liệu
        with st.container(key="upload_dropzone_card", border=True):
            st.markdown(
                """
                <div class="dropzone-visual">
                    <div class="dropzone-icon-wrap">
                        ☁️
                        <span class="dropzone-dot"></span>
                    </div>
                    <div class="dropzone-heading">Kéo thả tài liệu của bạn vào đây</div>
                    <div class="dropzone-sub">hoặc chọn tệp từ thiết bị — hệ thống sẽ tự mở khung Chatbot AI ngay sau khi tải</div>
                    <div class="format-badges">
                        <span class="format-badge">PDF</span>
                        <span class="format-badge">DOCX</span>
                        <span class="format-badge">TXT</span>
                        <span class="format-badge">MD</span>
                        <span class="format-limit">Tối đa 50 MB mỗi tệp</span>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            uploaded_files = st.file_uploader(
                "Chọn tệp từ máy tính",
                type=SUPPORTED_EXTENSIONS,
                accept_multiple_files=True,
                label_visibility="collapsed",
                key="main_figma_uploader",
            )

            if uploaded_files:
                newly_added: List[str] = []
                for uf in uploaded_files:
                    sig = (uf.name, uf.size)
                    if sig in st.session_state.processed_uploads:
                        continue
                    try:
                        doc = load_document_from_bytes(uf.name, uf.getvalue())
                        kb.add_document(doc)
                        st.session_state.processed_uploads.add(sig)
                        newly_added.append(doc.name)
                    except Exception as exc:
                        st.error(f"Không thể đọc tệp '{uf.name}': {exc}")

                if newly_added:
                    # Tự động chuyển thẳng sang khung Chatbot AI cố định ở dưới cùng!
                    st.session_state.screen = "chat"
                    _announce_loaded_documents(newly_added)
                    st.rerun()

        st.markdown("<div style='height: 0.7rem;'></div>", unsafe_allow_html=True)

        # Thẻ Trạng thái tài liệu phía dưới
        with st.container(border=True):
            st.markdown(
                """
                <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:0.65rem;">
                    <span class="figma-card-title" style="margin:0;">Trạng thái tài liệu</span>
                    <span style="font-size:0.78rem; color:#5B5CE6; font-weight:700;">Hoạt động gần đây</span>
                </div>
                """,
                unsafe_allow_html=True,
            )
            render_doc_status_list(kb.documents)
            if not kb.is_empty:
                b_l, b_r = st.columns([2, 1])
                with b_l:
                    if st.button("✨ Mở khung Chatbot Dò Bài AI ngay →", type="primary", use_container_width=True):
                        st.session_state.screen = "chat"
                        st.rerun()
                with b_r:
                    if st.button("🗑️ Xóa danh sách", use_container_width=True):
                        kb.clear()
                        st.session_state.processed_uploads.clear()
                        st.rerun()

    with col_side:
        # Card 1: Hướng dẫn nhanh
        st.markdown(
            """
            <div class="figma-card">
                <div class="figma-card-title">Hướng dẫn nhanh</div>
                <div class="figma-card-sub">Chỉ cần 3 bước để bắt đầu học tập cùng Dò Bài AI.</div>
                <div class="guide-step">
                    <span class="guide-num">01</span>
                    <div>
                        <div class="guide-step-title">Chọn tài liệu</div>
                        <div class="guide-step-desc">PDF, Word (.docx), TXT hoặc Markdown</div>
                    </div>
                </div>
                <div class="guide-step">
                    <span class="guide-num">02</span>
                    <div>
                        <div class="guide-step-title">Hệ thống phân tích RAG</div>
                        <div class="guide-step-desc">Tách đoạn và lập chỉ mục tri thức tự động</div>
                    </div>
                </div>
                <div class="guide-step">
                    <span class="guide-num">03</span>
                    <div>
                        <div class="guide-step-title">Hỏi đáp & Luyện tập AI</div>
                        <div class="guide-step-desc">Chat RAG, tạo Flashcards & Trắc nghiệm ngay trong dấu <b>➕</b></div>
                    </div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # Card 2: Quyền riêng tư
        st.markdown(
            """
            <div class="figma-card-lavender">
                <div class="figma-card-title">🛡️ Quyền riêng tư</div>
                <div class="figma-card-sub" style="margin-bottom:0;">
                    Tài liệu chỉ được dùng để trích xuất câu trả lời, Flashcards và câu hỏi trắc nghiệm theo đúng nội dung bạn cung cấp.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # Card 3: Đi tiếp sau khi tải lên
        with st.container(border=True):
            st.markdown(
                """
                <div class="figma-card-title">Đi tiếp sau khi tải lên</div>
                <div class="figma-card-sub">
                    Khám phá khung hội thoại AI cố định bên dưới cùng toàn bộ công cụ tạo Flashcards và Quiz trong nút dấu cộng.
                </div>
                """,
                unsafe_allow_html=True,
            )
            btn_label = "→ Vào khung Chatbot AI" if not kb.is_empty else "→ Dùng thử với tài liệu mẫu"
            if st.button(btn_label, key="side_go_chat", type="primary", use_container_width=True):
                if kb.is_empty:
                    _load_sample_documents(open_chat=True)
                else:
                    st.session_state.screen = "chat"
                st.rerun()


def _render_inline_flashcards(msg: Dict[str, Any]) -> None:
    """Bộ Flashcards tương tác hiển thị ngay trong luồng chat chạy lướt lên."""
    deck_id = msg["id"]
    cards: List[Flashcard] = msg["cards"]
    if not cards:
        st.warning("Bộ thẻ trống.")
        return

    st.markdown(f"**🗂️ {msg.get('title', 'Bộ Flashcards tự động')}**")
    if msg.get("engine_note"):
        st.caption(f"⚙️ {msg['engine_note']}")

    mastered = sum(1 for c in cards if c.status == "mastered")
    need_review = sum(1 for c in cards if c.status == "review")
    st.progress(mastered / len(cards), text=f"Tiến độ: {mastered}/{len(cards)} đã thuộc • {need_review} cần ôn lại")

    top_l, top_r = st.columns([2.2, 1.1])
    with top_l:
        only_review = st.toggle(
            "🔁 Chỉ xem thẻ chưa thuộc",
            value=msg.get("only_review", False),
            key=f"fc_rev_toggle_{deck_id}",
        )
        if only_review != msg.get("only_review", False):
            msg["only_review"] = only_review
            msg["index"] = 0
            msg["flipped"] = False
            msg["show_hint"] = False
            st.rerun()
    with top_r:
        st.download_button(
            "📥 Xuất CSV",
            data=export_flashcards_csv(cards),
            file_name=f"dobai_ai_{deck_id}.csv",
            mime="text/csv",
            key=f"fc_csv_{deck_id}",
            use_container_width=True,
        )

    visible_cards = [c for c in cards if c.status != "mastered"] if msg.get("only_review") else cards
    if not visible_cards:
        st.success("🎉 Bạn đã đánh dấu thuộc toàn bộ bộ thẻ này!")
        if st.button("🔄 Học lại từ đầu", key=f"fc_reset_{deck_id}"):
            for c in cards:
                c.status = "new"
            msg["only_review"] = False
            msg["index"] = 0
            msg["flipped"] = False
            _sync_flashcard_log(msg)
            st.rerun()
        return

    msg["index"] = max(0, min(msg.get("index", 0), len(visible_cards) - 1))
    current_card = visible_cards[msg["index"]]

    render_flashcard_view(
        card=current_card,
        flipped=msg.get("flipped", False),
        position=msg["index"] + 1,
        total=len(visible_cards),
    )

    if msg.get("show_hint") and not msg.get("flipped"):
        st.info(f"💡 **Gợi ý:** {current_card.hint}")

    b1, b2, b3, b4, b5 = st.columns([1.0, 1.45, 1.0, 1.2, 1.2])
    with b1:
        if st.button("⬅️ Trước", key=f"fc_prev_{deck_id}", use_container_width=True, disabled=msg["index"] == 0):
            msg["index"] -= 1
            msg["flipped"] = False
            msg["show_hint"] = False
            st.rerun()
    with b2:
        flip_text = "🔄 Lật đáp án" if not msg.get("flipped") else "🔄 Xem câu hỏi"
        if st.button(flip_text, key=f"fc_flip_{deck_id}", type="primary", use_container_width=True):
            msg["flipped"] = not msg.get("flipped", False)
            st.rerun()
    with b3:
        if st.button("💡 Gợi ý", key=f"fc_hint_{deck_id}", use_container_width=True, disabled=msg.get("flipped", False)):
            msg["show_hint"] = not msg.get("show_hint", False)
            st.rerun()
    with b4:
        if st.button("🔁 Ôn lại", key=f"fc_rev_{deck_id}", use_container_width=True):
            current_card.status = "review"
            _sync_flashcard_log(msg)
            if msg["index"] < len(visible_cards) - 1:
                msg["index"] += 1
            msg["flipped"] = False
            msg["show_hint"] = False
            st.rerun()
    with b5:
        if st.button("✅ Đã thuộc", key=f"fc_ok_{deck_id}", use_container_width=True):
            current_card.status = "mastered"
            _sync_flashcard_log(msg)
            if msg["index"] < len(visible_cards) - 1:
                msg["index"] += 1
            msg["flipped"] = False
            msg["show_hint"] = False
            st.rerun()


def _render_inline_quiz(msg: Dict[str, Any]) -> None:
    """Bài Trắc nghiệm tương tác hiển thị ngay trong luồng chat chạy lướt lên."""
    quiz_id = msg["id"]
    questions: List[QuizQuestion] = msg["questions"]
    answers: Dict[int, int] = msg["answers"]
    submitted: bool = msg["submitted"]
    attempt: int = msg["attempt"]
    option_labels = ["A", "B", "C", "D"]

    st.markdown(f"**📝 {msg.get('title', 'Bài kiểm tra Trắc nghiệm (Quiz)')}**")
    if msg.get("engine_note"):
        st.caption(f"⚙️ {msg['engine_note']}")

    if submitted:
        correct_total = sum(1 for q in questions if answers.get(q.question_id) == q.answer_index)
        accuracy = correct_total / len(questions)
        score_10 = accuracy * 10.0

        verdict = (
            "🌟 Xuất sắc! Bạn nắm rất chắc kiến thức trong tài liệu."
            if accuracy >= 0.8
            else ("👍 Khá tốt! Hãy xem lại giải thích các câu sai." if accuracy >= 0.5 else "📖 Cần ôn kỹ hơn từ tài liệu nhé!")
        )
        st.markdown(
            f"""
            <div class="quiz-result-banner">
                <div class="quiz-score-big">Điểm: {score_10:.1f} / 10 ({correct_total}/{len(questions)} đúng • {accuracy:.0%})</div>
                <p style="margin: 0.2rem 0 0 0; color: #334155; font-size: 0.88rem;">{verdict}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        r1, r2 = st.columns(2)
        with r1:
            if st.button("🔁 Làm lại đề này", key=f"qz_retry_{quiz_id}", use_container_width=True):
                msg["answers"] = {}
                msg["submitted"] = False
                msg["attempt"] += 1
                st.rerun()
        with r2:
            wrong_qs = [q for q in questions if answers.get(q.question_id) != q.answer_index]
            if st.button(
                f"🎯 Chỉ ôn câu sai ({len(wrong_qs)})",
                key=f"qz_wrong_{quiz_id}",
                use_container_width=True,
                disabled=len(wrong_qs) == 0,
            ):
                msg["questions"] = wrong_qs
                msg["answers"] = {}
                msg["submitted"] = False
                msg["attempt"] += 1
                st.rerun()

    for idx, q in enumerate(questions, start=1):
        with st.container(border=True):
            st.markdown(f"**Câu {idx}/{len(questions)}:** {q.question}")
            choices = list(range(len(q.options)))
            current_sel = answers.get(q.question_id, None)
            selected = st.radio(
                label=f"Câu {idx}",
                options=choices,
                index=current_sel,
                format_func=lambda i, opts=q.options: f"{option_labels[i]}. {opts[i]}",
                key=f"qz_rad_{quiz_id}_{attempt}_{q.question_id}_{idx}",
                disabled=submitted,
                label_visibility="collapsed",
            )
            if not submitted and selected is not None:
                answers[q.question_id] = selected

            if submitted:
                user_ans = answers.get(q.question_id)
                correct_letter = option_labels[q.answer_index]
                correct_text = q.options[q.answer_index]
                if user_ans == q.answer_index:
                    st.markdown(
                        f"""
                        <div class="quiz-feedback-correct">
                            <b>✅ Chính xác!</b> Đáp án đúng là <b>{correct_letter}</b>.<br/>
                            <b>Giải thích:</b> {html.escape(q.explanation)}<br/>
                            <small>📌 Nguồn: {html.escape(q.source)}</small>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                else:
                    chosen_str = option_labels[user_ans] if user_ans is not None else "Chưa chọn"
                    st.markdown(
                        f"""
                        <div class="quiz-feedback-wrong">
                            <b>❌ Chưa chính xác</b> (Chọn: <b>{chosen_str}</b> • Đúng: <b>{correct_letter}. {html.escape(correct_text)}</b>).<br/>
                            <b>Giải thích:</b> {html.escape(q.explanation)}<br/>
                            <small>📌 Nguồn: {html.escape(q.source)}</small>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

    if not submitted:
        st.caption(f"Đã chọn: {len(answers)}/{len(questions)} câu.")
        if st.button("✅ Nộp bài & Chấm điểm", key=f"qz_submit_{quiz_id}", type="primary", use_container_width=True):
            msg["submitted"] = True
            correct_total = sum(1 for q in questions if answers.get(q.question_id) == q.answer_index)
            st.session_state.quiz_history.append(
                {
                    "time": datetime.now().strftime("%H:%M:%S"),
                    "correct": correct_total,
                    "total": len(questions),
                    "score_10": (correct_total / len(questions)) * 10.0,
                }
            )
            log_quiz_result(
                event_id=f"{quiz_id}_try{attempt + 1}",
                quiz_title=msg.get("title", "Trắc nghiệm"),
                doc_source=msg.get("doc_source", "Tất cả tài liệu"),
                difficulty=msg.get("difficulty", "Trung bình"),
                total_questions=len(questions),
                correct_count=correct_total,
                engine_note=msg.get("engine_note", ""),
            )
            st.rerun()


def _render_active_tool_card(config: LLMConfig) -> None:
    """Thẻ lựa chọn tương tác (Option Pills) mở ra ngay trong luồng chat khi chọn chức năng từ nút ➕."""
    tool = st.session_state.active_tool
    if not tool:
        return

    kb: RAGKnowledgeBase = st.session_state.kb

    with st.container(border=True):
        if tool == "flashcards":
            st.markdown(
                '<div class="option-card-header">🗂️ Tạo bộ Flashcards tự động</div>'
                '<p class="option-card-sub">Chọn nhanh các tùy chọn bên dưới — thẻ lật sẽ xuất hiện ngay trong luồng chat.</p>',
                unsafe_allow_html=True,
            )
            doc_choices = ["Tất cả tài liệu"] + kb.list_document_names()
            st.markdown('<div class="option-step-label">1. Nguồn tài liệu</div>', unsafe_allow_html=True)
            chosen_doc = st.pills(
                "Nguồn FC",
                options=doc_choices,
                default=doc_choices[0],
                label_visibility="collapsed",
                key="opt_fc_doc",
            ) or doc_choices[0]

            c1, c2 = st.columns(2)
            with c1:
                st.markdown('<div class="option-step-label">2. Số lượng thẻ</div>', unsafe_allow_html=True)
                count_opt = st.pills(
                    "Số thẻ",
                    options=[3, 6, 10, 15],
                    default=6,
                    format_func=lambda n: f"{n} thẻ",
                    label_visibility="collapsed",
                    key="opt_fc_count",
                ) or 6
            with c2:
                st.markdown('<div class="option-step-label">3. Mức độ</div>', unsafe_allow_html=True)
                diff_opt = st.pills(
                    "Mức độ FC",
                    options=DIFFICULTY_LEVELS,
                    default="Trung bình",
                    label_visibility="collapsed",
                    key="opt_fc_diff",
                ) or "Trung bình"

            topic_opt = st.text_input(
                "4. Chủ đề trọng tâm (tùy chọn)",
                placeholder="Để trống để phủ đều toàn bộ tài liệu...",
                key="opt_fc_topic",
            )

            a1, a2 = st.columns([2, 1])
            with a1:
                if st.button("✨ Tạo Flashcards ngay", type="primary", use_container_width=True):
                    with st.spinner("Đang tạo bộ Flashcards từ tài liệu..."):
                        chunks = kb.get_chunks_for_study_tools(doc_filter=chosen_doc, topic=topic_opt, config=config)
                        cards, note = generate_flashcards(chunks, int(count_opt), diff_opt, topic_opt, config)
                    if cards:
                        st.session_state.messages.append(
                            {
                                "id": _next_id("usr"),
                                "role": "user",
                                "msg_type": "text",
                                "content": f"🗂️ Tạo **{len(cards)} thẻ Flashcards** (mức *{diff_opt}*) từ **{chosen_doc}**.",
                            }
                        )
                        fc_msg = {
                            "id": _next_id("fc"),
                            "role": "assistant",
                            "msg_type": "flashcards",
                            "title": f"Bộ {len(cards)} Flashcards • {chosen_doc} ({diff_opt})",
                            "doc_source": chosen_doc,
                            "difficulty": diff_opt,
                            "cards": cards,
                            "engine_note": note,
                            "index": 0,
                            "flipped": False,
                            "show_hint": False,
                            "only_review": False,
                        }
                        st.session_state.messages.append(fc_msg)
                        _sync_flashcard_log(fc_msg)
                        st.session_state.active_tool = None
                        st.rerun()
            with a2:
                if st.button("✕ Hủy", key="cancel_fc", use_container_width=True):
                    st.session_state.active_tool = None
                    st.rerun()
            return

        if tool == "quiz":
            st.markdown(
                '<div class="option-card-header">📝 Tạo bài Trắc nghiệm (Quiz) tự động</div>'
                '<p class="option-card-sub">Chọn số câu & mức độ — đề trắc nghiệm chấm điểm sẽ xuất hiện ngay trong luồng chat.</p>',
                unsafe_allow_html=True,
            )
            doc_choices = ["Tất cả tài liệu"] + kb.list_document_names()
            st.markdown('<div class="option-step-label">1. Nguồn tài liệu</div>', unsafe_allow_html=True)
            chosen_doc = st.pills(
                "Nguồn Quiz",
                options=doc_choices,
                default=doc_choices[0],
                label_visibility="collapsed",
                key="opt_qz_doc",
            ) or doc_choices[0]

            c1, c2 = st.columns(2)
            with c1:
                st.markdown('<div class="option-step-label">2. Số câu hỏi</div>', unsafe_allow_html=True)
                count_opt = st.pills(
                    "Số câu",
                    options=[3, 5, 8, 10],
                    default=5,
                    format_func=lambda n: f"{n} câu",
                    label_visibility="collapsed",
                    key="opt_qz_count",
                ) or 5
            with c2:
                st.markdown('<div class="option-step-label">3. Mức độ</div>', unsafe_allow_html=True)
                diff_opt = st.pills(
                    "Mức độ Quiz",
                    options=DIFFICULTY_LEVELS,
                    default="Trung bình",
                    label_visibility="collapsed",
                    key="opt_qz_diff",
                ) or "Trung bình"

            topic_opt = st.text_input(
                "4. Chủ đề kiểm tra (tùy chọn)",
                placeholder="Để trống để kiểm tra tổng hợp...",
                key="opt_qz_topic",
            )

            a1, a2 = st.columns([2, 1])
            with a1:
                if st.button("🎯 Tạo đề Trắc nghiệm ngay", type="primary", use_container_width=True):
                    with st.spinner("Đang xây dựng đề trắc nghiệm từ tài liệu..."):
                        chunks = kb.get_chunks_for_study_tools(doc_filter=chosen_doc, topic=topic_opt, config=config)
                        questions, note = generate_quiz(chunks, int(count_opt), diff_opt, topic_opt, config)
                    if questions:
                        st.session_state.messages.append(
                            {
                                "id": _next_id("usr"),
                                "role": "user",
                                "msg_type": "text",
                                "content": f"📝 Tạo đề **Trắc nghiệm {len(questions)} câu** (mức *{diff_opt}*) từ **{chosen_doc}**.",
                            }
                        )
                        st.session_state.messages.append(
                            {
                                "id": _next_id("qz"),
                                "role": "assistant",
                                "msg_type": "quiz",
                                "title": f"Trắc nghiệm {len(questions)} câu • {chosen_doc} ({diff_opt})",
                                "doc_source": chosen_doc,
                                "difficulty": diff_opt,
                                "questions": questions,
                                "answers": {},
                                "submitted": False,
                                "attempt": 0,
                                "engine_note": note,
                            }
                        )
                        st.session_state.active_tool = None
                        st.rerun()
            with a2:
                if st.button("✕ Hủy", key="cancel_qz", use_container_width=True):
                    st.session_state.active_tool = None
                    st.rerun()
            return

        if tool == "tutor":
            st.markdown(
                '<div class="option-card-header">🎭 Chế độ Gia sư & Phạm vi RAG</div>'
                '<p class="option-card-sub">Chọn cách AI giải thích và phạm vi tài liệu muốn truy xuất.</p>',
                unsafe_allow_html=True,
            )
            mode_keys = list(TUTOR_MODES.keys())
            st.markdown('<div class="option-step-label">1. Chế độ phản hồi</div>', unsafe_allow_html=True)
            picked_mode = st.pills(
                "Chế độ gia sư",
                options=mode_keys,
                default=st.session_state.tutor_mode,
                format_func=lambda k: f"{TUTOR_MODES[k]['icon']} {k}",
                label_visibility="collapsed",
                key="opt_tutor_mode",
            ) or st.session_state.tutor_mode
            st.caption(f"💡 {TUTOR_MODES[picked_mode]['description']}")

            doc_choices = ["Tất cả tài liệu"] + kb.list_document_names()
            default_scope = st.session_state.doc_scope if st.session_state.doc_scope in doc_choices else "Tất cả tài liệu"
            st.markdown('<div class="option-step-label">2. Phạm vi tài liệu</div>', unsafe_allow_html=True)
            picked_scope = st.pills(
                "Phạm vi tài liệu",
                options=doc_choices,
                default=default_scope,
                label_visibility="collapsed",
                key="opt_doc_scope",
            ) or "Tất cả tài liệu"

            a1, a2 = st.columns([2, 1])
            with a1:
                if st.button("✅ Áp dụng", type="primary", use_container_width=True):
                    st.session_state.tutor_mode = picked_mode
                    st.session_state.doc_scope = picked_scope
                    st.session_state.active_tool = None
                    st.rerun()
            with a2:
                if st.button("✕ Đóng", key="cancel_tutor", use_container_width=True):
                    st.session_state.active_tool = None
                    st.rerun()
            return

        if tool == "upload_more":
            st.markdown(
                '<div class="option-card-header">📎 Tải thêm tài liệu vào phiên hội thoại</div>'
                '<p class="option-card-sub">Tài liệu mới sẽ được lập chỉ mục ngay vào kho RAG đang dùng.</p>',
                unsafe_allow_html=True,
            )
            more_files = st.file_uploader(
                "Chọn tệp PDF, DOCX, TXT, MD",
                type=SUPPORTED_EXTENSIONS,
                accept_multiple_files=True,
                key="inline_more_uploader",
            )
            if more_files:
                added_names: List[str] = []
                for uf in more_files:
                    sig = (uf.name, uf.size)
                    if sig in st.session_state.processed_uploads:
                        continue
                    try:
                        doc = load_document_from_bytes(uf.name, uf.getvalue())
                        kb.add_document(doc)
                        st.session_state.processed_uploads.add(sig)
                        added_names.append(doc.name)
                    except Exception as exc:
                        st.error(f"Lỗi đọc '{uf.name}': {exc}")
                if added_names:
                    _announce_loaded_documents(added_names)
                    st.session_state.active_tool = None
                    st.rerun()

            if st.button("✕ Đóng", key="cancel_up_more"):
                st.session_state.active_tool = None
                st.rerun()
            return

        if tool == "suggestions":
            st.markdown(
                '<div class="option-card-header">💡 Gợi ý câu hỏi nhanh từ tài liệu</div>'
                '<p class="option-card-sub">Nhấn vào một câu hỏi bất kỳ để Dò Bài AI trả lời ngay.</p>',
                unsafe_allow_html=True,
            )
            suggestions = kb.get_suggested_questions(limit=4)
            cols = st.columns(2)
            for idx, q_text in enumerate(suggestions):
                with cols[idx % 2]:
                    if st.button(f"💬 {q_text}", key=f"tool_sug_{idx}", use_container_width=True):
                        st.session_state.pending_prompt = q_text
                        st.session_state.active_tool = None
                        st.rerun()
            if st.button("✕ Đóng", key="cancel_sug"):
                st.session_state.active_tool = None
                st.rerun()


def _handle_user_prompt(prompt_text: str, config: LLMConfig) -> None:
    """Truy xuất RAG, lưu cặp câu hỏi / câu trả lời và ghi log thực nghiệm tự động."""
    kb: RAGKnowledgeBase = st.session_state.kb
    tutor_mode: str = st.session_state.tutor_mode
    doc_scope: str = st.session_state.doc_scope

    st.session_state.messages.append(
        {
            "id": _next_id("usr"),
            "role": "user",
            "msg_type": "text",
            "content": prompt_text,
        }
    )

    t0 = time.perf_counter()
    retrieved = kb.retrieve(
        query=prompt_text,
        top_k=config.top_k,
        doc_filter=doc_scope,
        config=config,
    )
    t1 = time.perf_counter()

    history_for_llm = [
        {"role": m["role"], "content": m.get("content", "")}
        for m in st.session_state.messages[:-1]
        if m.get("msg_type", "text") == "text"
    ]
    answer, engine_note = LLMService.generate_rag_answer(
        query=prompt_text,
        retrieved=retrieved,
        chat_history=history_for_llm,
        tutor_mode=tutor_mode,
        config=config,
    )
    t2 = time.perf_counter()

    retrieval_ms = (t1 - t0) * 1000.0
    generation_ms = (t2 - t1) * 1000.0
    event_id = _next_id("rag")

    log_rag_interaction(
        event_id=event_id,
        query=prompt_text,
        tutor_mode=tutor_mode,
        doc_scope=doc_scope,
        provider=config.provider,
        model=config.model,
        retrieval_ms=retrieval_ms,
        generation_ms=generation_ms,
        top_k=config.top_k,
        scores=[item.score for item in retrieved],
        sources_used=[f"{item.chunk.doc_name}:{item.chunk.section}" for item in retrieved],
        answer_chars=len(answer),
    )

    st.session_state.messages.append(
        {
            "id": event_id,
            "event_id": event_id,
            "role": "assistant",
            "msg_type": "text",
            "content": answer,
            "sources": retrieved,
            "engine_note": engine_note,
            "tutor_mode": tutor_mode,
            "latency_ms": round(retrieval_ms + generation_ms, 1),
            "user_rating": "",
        }
    )


def _render_chat_screen(config: LLMConfig, engine_short: str) -> None:
    """Màn hình Dò bài AI: luồng thông tin chạy lướt lên + khung Chatbot cố định ở dưới cùng với nút ➕."""
    kb: RAGKnowledgeBase = st.session_state.kb

    # Xử lý câu hỏi chờ trước khi render luồng chat
    if st.session_state.pending_prompt:
        q_run = st.session_state.pending_prompt
        st.session_state.pending_prompt = ""
        with st.spinner("Đang truy xuất tài liệu RAG và tổng hợp câu trả lời..."):
            _handle_user_prompt(q_run, config)

    # Dải thông tin tài liệu gọn phía trên luồng chat
    chips_html = "".join(
        f'<span class="chat-doc-chip">📄 {html.escape(d.name)} ({len(d.chunks)} đoạn)</span>'
        for d in kb.documents.values()
    )
    strip_l, strip_r = st.columns([4.0, 1.1], vertical_alignment="center")
    with strip_l:
        st.markdown(
            f"""
            <div class="chat-doc-strip">
                <div class="chat-doc-chips">
                    <span style="font-size:0.78rem; font-weight:700; color:#475569;">Nguồn RAG:</span>
                    {chips_html}
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with strip_r:
        if st.session_state.messages:
            st.download_button(
                "📥 Xuất .MD",
                data=_export_chat_markdown(st.session_state.messages),
                file_name="dobai_ai_session.md",
                mime="text/markdown",
                use_container_width=True,
            )

    # 1. KHUNG LUỒNG HỘI THOẠI TỰ CUỘN LƯỚT LÊN (autoscroll=True)
    with st.container(key="chat_stream_area", height=460, border=True, autoscroll=True):
        for msg in st.session_state.messages:
            avatar = "🧑‍🎓" if msg["role"] == "user" else "✨"
            with st.chat_message(msg["role"], avatar=avatar):
                msg_type = msg.get("msg_type", "text")
                if msg_type == "flashcards":
                    _render_inline_flashcards(msg)
                elif msg_type == "quiz":
                    _render_inline_quiz(msg)
                else:
                    st.markdown(msg.get("content", ""))
                    if msg["role"] == "assistant":
                        latency_txt = f" • {msg['latency_ms']} ms" if msg.get("latency_ms") is not None else ""
                        if msg.get("engine_note"):
                            st.caption(f"⚙️ {msg['engine_note']} • {msg.get('tutor_mode', '')}{latency_txt}")
                        render_citations(msg.get("sources", []))

                        # Nút đánh giá thực nghiệm nhanh (👍 / 👎) cho mỗi câu trả lời RAG
                        ev_id = msg.get("event_id")
                        if ev_id:
                            cur_rating = msg.get("user_rating", "")
                            fb1, fb2, fb3 = st.columns([0.9, 1.0, 4.1], vertical_alignment="center")
                            with fb1:
                                if st.button(
                                    "👍 Hữu ích",
                                    key=f"rate_up_{ev_id}",
                                    type="primary" if cur_rating == "Hữu ích" else "secondary",
                                    use_container_width=True,
                                ):
                                    msg["user_rating"] = "Hữu ích"
                                    update_rag_rating(ev_id, "Hữu ích")
                                    st.rerun()
                            with fb2:
                                if st.button(
                                    "👎 Chưa đạt",
                                    key=f"rate_down_{ev_id}",
                                    type="primary" if cur_rating == "Chưa đạt" else "secondary",
                                    use_container_width=True,
                                ):
                                    msg["user_rating"] = "Chưa đạt"
                                    update_rag_rating(ev_id, "Chưa đạt")
                                    st.rerun()
                            with fb3:
                                if cur_rating:
                                    st.caption(f"Đã lưu đánh giá thực nghiệm: **{cur_rating}**")

        # Hiển thị gợi ý câu hỏi nhanh nếu người dùng chưa hỏi câu nào
        has_user_msg = any(m["role"] == "user" for m in st.session_state.messages)
        if not has_user_msg and not st.session_state.active_tool:
            st.markdown("**✨ Gợi ý câu hỏi nhanh từ tài liệu vừa tải lên:**")
            sugs = kb.get_suggested_questions(limit=4)
            s_cols = st.columns(2)
            for idx, sug in enumerate(sugs):
                with s_cols[idx % 2]:
                    if st.button(f"💬 {sug}", key=f"init_sug_{idx}", use_container_width=True):
                        st.session_state.pending_prompt = sug
                        st.rerun()

        # Thẻ lựa chọn tương tác (Flashcards / Quiz / Gia sư / Tải thêm) khi bấm từ nút ➕
        _render_active_tool_card(config)

    # 2. KHUNG CHATBOT AI CỐ ĐỊNH Ở DƯỚI CÙNG (KIỂU ANTIGRAVITY VỚI NÚT DẤU CỘNG ➕)
    with st.container(key="fixed_composer", border=False):
        col_plus, col_form = st.columns([0.085, 0.915], vertical_alignment="center")

        with col_plus:
            with st.popover("➕", help="Mở các chức năng học tập AI", use_container_width=True):
                st.markdown("**✨ Công cụ trong Dò Bài AI**")
                st.caption("Chọn chức năng để mở thẻ tùy chọn ngay trong khung chat:")

                if st.button("🗂️ Tạo Flashcards tự động", key="plus_fc", use_container_width=True):
                    st.session_state.active_tool = "flashcards"
                    st.rerun()

                if st.button("📝 Tạo Trắc nghiệm (Quiz) tự động", key="plus_qz", use_container_width=True):
                    st.session_state.active_tool = "quiz"
                    st.rerun()

                if st.button("🎭 Chế độ Gia sư & Phạm vi RAG", key="plus_tutor", use_container_width=True):
                    st.session_state.active_tool = "tutor"
                    st.rerun()

                if st.button("💡 Gợi ý câu hỏi nhanh", key="plus_sug", use_container_width=True):
                    st.session_state.active_tool = "suggestions"
                    st.rerun()

                if st.button("📎 Tải thêm tài liệu", key="plus_upload", use_container_width=True):
                    st.session_state.active_tool = "upload_more"
                    st.rerun()

                st.divider()
                if st.button("🔄 Cuộc trò chuyện mới", key="plus_reset", use_container_width=True):
                    st.session_state.messages = []
                    st.session_state.active_tool = None
                    _announce_loaded_documents(kb.list_document_names())
                    st.rerun()

        with col_form:
            with st.form("fixed_chat_form", clear_on_submit=True, border=False):
                in_col, send_col = st.columns([0.86, 0.14], vertical_alignment="center")
                with in_col:
                    user_text = st.text_input(
                        "Nhập câu hỏi",
                        placeholder="Hỏi Dò Bài AI về tài liệu của bạn... (nhấn Enter để gửi hoặc bấm ➕ mở công cụ)",
                        label_visibility="collapsed",
                    )
                with send_col:
                    submitted = st.form_submit_button("Gửi ➤", type="primary", use_container_width=True)

            if submitted and user_text.strip():
                st.session_state.pending_prompt = user_text.strip()
                st.session_state.active_tool = None
                st.rerun()

        mode_meta = TUTOR_MODES.get(st.session_state.tutor_mode, next(iter(TUTOR_MODES.values())))
        render_composer_status_bar(
            tutor_mode=st.session_state.tutor_mode,
            tutor_icon=mode_meta["icon"],
            doc_scope=st.session_state.doc_scope,
            num_docs=len(kb.documents),
            engine_label=engine_short,
        )


def main() -> None:
    """Điểm khởi chạy chính của Dò Bài AI (StudyAI)."""
    st.set_page_config(
        page_title="Dò Bài AI — Hệ thống học tập thông minh LLM & RAG",
        page_icon="✨",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    inject_figma_css()
    _init_session_state()

    config = _render_figma_sidebar()
    kb: RAGKnowledgeBase = st.session_state.kb

    # Nếu chưa có tài liệu nào mà đang ở màn hình chat thì quay lại màn hình tải tài liệu
    if st.session_state.screen == "chat" and kb.is_empty:
        st.session_state.screen = "upload"

    engine_short = (
        f"{config.model}"
        if (config.provider != PROVIDER_DEMO and config.api_key)
        else "Bản mẫu tương tác"
    )
    section_label = "Tải tài liệu" if st.session_state.screen == "upload" else "Dò bài AI"
    render_top_header(current_section=section_label, engine_pill=engine_short)

    if st.session_state.screen == "upload":
        _render_upload_screen()
    else:
        _render_chat_screen(config, engine_short)


if __name__ == "__main__":
    main()
