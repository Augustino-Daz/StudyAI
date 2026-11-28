"""Hệ thống giao diện chuẩn Figma (Dò Bài AI) kết hợp khung Chatbot Antigravity cố định dưới cùng."""

from __future__ import annotations

import html
from typing import Dict, List

import streamlit as st

from src.document_loader import LoadedDocument
from src.rag_engine import RetrievedChunk
from src.study_tools import Flashcard


def inject_figma_css() -> None:
    """Chèn bộ CSS đồng bộ với bản thiết kế Figma Dò Bài AI và thanh chat cố định kiểu Antigravity."""
    st.markdown(
        """
        <style>
        /* Ẩn khoảng thừa thanh header mặc định của Streamlit để giao diện sát khung Figma */
        header[data-testid="stHeader"] {
            background: transparent !important;
            height: 2.2rem !important;
        }
        [data-testid="stAppViewContainer"] {
            background-color: #F6F8FC;
        }
        .block-container {
            padding-top: 0.6rem !important;
            padding-bottom: 0.8rem !important;
            padding-left: 1.8rem !important;
            padding-right: 1.8rem !important;
            max-width: 1240px !important;
        }

        /* ==================== SIDEBAR TỐI CHUẨN FIGMA ==================== */
        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #11182C 0%, #0E1526 100%) !important;
            border-right: 1px solid #1E293B !important;
            min-width: 255px !important;
            max-width: 265px !important;
        }
        section[data-testid="stSidebar"] > div {
            padding-top: 0.9rem !important;
            padding-left: 0.85rem !important;
            padding-right: 0.85rem !important;
        }
        section[data-testid="stSidebar"] * {
            color: #CBD5E1;
        }
        section[data-testid="stSidebar"] .stMarkdown p {
            margin-bottom: 0.2rem;
        }

        /* Logo thương hiệu sidebar */
        .sb-brand {
            display: flex;
            align-items: center;
            gap: 0.72rem;
            padding: 0.25rem 0.2rem 1rem 0.2rem;
            border-bottom: 1px dashed rgba(148, 163, 184, 0.2);
            margin-bottom: 0.85rem;
        }
        .sb-brand-icon {
            width: 38px;
            height: 38px;
            border-radius: 12px;
            background: linear-gradient(135deg, #6366F1 0%, #7C3AED 100%);
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 1.15rem;
            color: #FFFFFF !important;
            box-shadow: 0 6px 16px rgba(99, 102, 241, 0.35);
            flex-shrink: 0;
        }
        .sb-brand-title {
            font-size: 1.05rem;
            font-weight: 800;
            color: #FFFFFF !important;
            line-height: 1.15;
        }
        .sb-brand-sub {
            font-size: 0.65rem;
            font-weight: 700;
            letter-spacing: 0.08em;
            color: #94A3B8 !important;
            margin-top: 0.12rem;
        }
        .sb-section-label {
            font-size: 0.67rem;
            font-weight: 700;
            letter-spacing: 0.09em;
            color: #64748B !important;
            margin: 0.3rem 0 0.45rem 0.4rem;
            text-transform: uppercase;
        }

        /* Mục menu tượng trưng trên sidebar */
        .sb-nav-static {
            display: flex;
            align-items: center;
            gap: 0.65rem;
            padding: 0.52rem 0.78rem;
            border-radius: 11px;
            font-size: 0.86rem;
            font-weight: 500;
            color: #94A3B8 !important;
            margin-bottom: 0.22rem;
            cursor: default;
            user-select: none;
        }
        .sb-nav-static span {
            color: #94A3B8 !important;
        }

        /* Mục menu hoạt động (Tải tài liệu / Dò bài AI) dùng nút Streamlit tùy biến */
        section[data-testid="stSidebar"] .stButton > button {
            text-align: left !important;
            justify-content: flex-start !important;
            border-radius: 11px !important;
            padding: 0.52rem 0.78rem !important;
            font-size: 0.86rem !important;
            font-weight: 600 !important;
            border: 1px solid transparent !important;
            transition: all 0.15s ease !important;
        }
        section[data-testid="stSidebar"] .stButton > button[kind="primary"] {
            background: linear-gradient(90deg, #5B5CE6 0%, #6D63F2 100%) !important;
            color: #FFFFFF !important;
            box-shadow: 0 6px 16px rgba(91, 92, 230, 0.35) !important;
        }
        section[data-testid="stSidebar"] .stButton > button[kind="primary"] * {
            color: #FFFFFF !important;
        }
        section[data-testid="stSidebar"] .stButton > button[kind="secondary"] {
            background: transparent !important;
            color: #CBD5E1 !important;
        }
        section[data-testid="stSidebar"] .stButton > button[kind="secondary"]:hover {
            background: rgba(148, 163, 184, 0.1) !important;
            color: #FFFFFF !important;
        }

        /* Thẻ Trợ lý học tập ở đáy sidebar giống Figma */
        .sb-assistant-card {
            background: linear-gradient(180deg, #1E2749 0%, #171F3A 100%);
            border: 1px solid rgba(129, 140, 248, 0.24);
            border-radius: 16px;
            padding: 0.95rem 0.9rem 0.75rem 0.9rem;
            margin-top: 0.9rem;
        }
        .sb-assistant-icon {
            width: 34px;
            height: 34px;
            border-radius: 10px;
            background: rgba(99, 102, 241, 0.25);
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 1rem;
            margin-bottom: 0.55rem;
        }
        .sb-assistant-title {
            font-size: 0.88rem;
            font-weight: 700;
            color: #FFFFFF !important;
            margin-bottom: 0.25rem;
        }
        .sb-assistant-desc {
            font-size: 0.76rem;
            line-height: 1.45;
            color: #94A3B8 !important;
            margin-bottom: 0.55rem;
        }

        /* Expander cài đặt LLM trên sidebar tối */
        section[data-testid="stSidebar"] [data-testid="stExpander"] {
            background: rgba(30, 41, 59, 0.45);
            border: 1px solid rgba(148, 163, 184, 0.18);
            border-radius: 12px;
            margin-top: 0.65rem;
        }
        section[data-testid="stSidebar"] input,
        section[data-testid="stSidebar"] [data-baseweb="select"] > div {
            background-color: #0F172A !important;
            color: #F8FAFC !important;
            border-color: #334155 !important;
        }

        /* ==================== TOP HEADER BAR CHUẨN FIGMA ==================== */
        .figma-topbar {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 14px;
            padding: 0.62rem 1.15rem;
            margin-bottom: 1rem;
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 0.75rem;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
        }
        .figma-breadcrumb {
            font-size: 0.84rem;
            color: #64748B;
            font-weight: 500;
        }
        .figma-breadcrumb strong {
            color: #0F172A;
            font-weight: 700;
        }
        .figma-top-right {
            display: flex;
            align-items: center;
            gap: 0.75rem;
        }
        .figma-status-pill {
            display: inline-flex;
            align-items: center;
            gap: 0.35rem;
            background: #ECFDF5;
            border: 1px solid #A7F3D0;
            color: #059669;
            padding: 0.22rem 0.72rem;
            border-radius: 999px;
            font-size: 0.76rem;
            font-weight: 700;
        }
        .figma-top-icon {
            color: #64748B;
            font-size: 0.95rem;
            padding: 0.2rem 0.35rem;
        }
        .figma-user-pill {
            display: inline-flex;
            align-items: center;
            gap: 0.5rem;
            padding-left: 0.55rem;
            border-left: 1px solid #E2E8F0;
        }
        .figma-avatar {
            width: 30px;
            height: 30px;
            border-radius: 999px;
            background: linear-gradient(135deg, #F59E0B 0%, #EF4444 100%);
            color: #FFFFFF;
            font-size: 0.78rem;
            font-weight: 800;
            display: inline-flex;
            align-items: center;
            justify-content: center;
        }
        .figma-user-name {
            font-size: 0.8rem;
            font-weight: 700;
            color: #0F172A;
            line-height: 1.1;
        }
        .figma-user-role {
            font-size: 0.69rem;
            color: #64748B;
            line-height: 1.1;
        }

        /* ==================== MÀN HÌNH 1: TẢI TÀI LIỆU FIGMA ==================== */
        .page-kicker {
            font-size: 0.72rem;
            font-weight: 700;
            letter-spacing: 0.06em;
            color: #6366F1;
            text-transform: uppercase;
            margin-bottom: 0.15rem;
        }
        .page-title {
            font-size: 1.65rem;
            font-weight: 800;
            color: #0F172A;
            letter-spacing: -0.02em;
            margin: 0 0 0.25rem 0;
        }
        .page-subtitle {
            font-size: 0.88rem;
            color: #64748B;
            margin: 0 0 0.8rem 0;
        }

        /* Khung dropzone trắng bo góc chuẩn Figma */
        .st-key-upload_dropzone_card {
            background: #FFFFFF;
            border: 1px solid #E2E8F0 !important;
            border-radius: 18px !important;
            padding: 1.25rem !important;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.03);
        }
        .dropzone-visual {
            border: 2px dashed #CBD5E1;
            border-radius: 14px;
            background: #FAFBFD;
            padding: 1.5rem 1rem 1rem 1rem;
            text-align: center;
            margin-bottom: 0.85rem;
        }
        .dropzone-icon-wrap {
            width: 58px;
            height: 58px;
            margin: 0 auto 0.75rem auto;
            border-radius: 16px;
            background: #EEF2FF;
            color: #5B5CE6;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 1.65rem;
            position: relative;
        }
        .dropzone-dot {
            width: 11px;
            height: 11px;
            border-radius: 999px;
            background: #22C55E;
            border: 2px solid #FFFFFF;
            position: absolute;
            top: -2px;
            right: -2px;
        }
        .dropzone-heading {
            font-size: 1.08rem;
            font-weight: 800;
            color: #0F172A;
            margin-bottom: 0.22rem;
        }
        .dropzone-sub {
            font-size: 0.83rem;
            color: #64748B;
            margin-bottom: 0.75rem;
        }
        .format-badges {
            display: flex;
            justify-content: center;
            align-items: center;
            gap: 0.4rem;
            flex-wrap: wrap;
        }
        .format-badge {
            background: #F1F5F9;
            color: #475569;
            font-size: 0.7rem;
            font-weight: 700;
            padding: 0.16rem 0.5rem;
            border-radius: 6px;
        }
        .format-limit {
            font-size: 0.74rem;
            color: #94A3B8;
            margin-left: 0.35rem;
        }

        /* Thẻ bên phải (Hướng dẫn nhanh, Quyền riêng tư, Đi tiếp) */
        .figma-card {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 16px;
            padding: 1.05rem 1.15rem;
            margin-bottom: 0.85rem;
            box-shadow: 0 3px 12px rgba(15, 23, 42, 0.03);
        }
        .figma-card-lavender {
            background: #F4F3FF;
            border: 1px solid #E0E7FF;
            border-radius: 16px;
            padding: 1rem 1.15rem;
            margin-bottom: 0.85rem;
        }
        .figma-card-title {
            font-size: 0.96rem;
            font-weight: 800;
            color: #0F172A;
            margin-bottom: 0.25rem;
        }
        .figma-card-sub {
            font-size: 0.8rem;
            color: #64748B;
            margin-bottom: 0.75rem;
            line-height: 1.45;
        }
        .guide-step {
            display: flex;
            align-items: flex-start;
            gap: 0.65rem;
            margin-bottom: 0.68rem;
        }
        .guide-step:last-child {
            margin-bottom: 0;
        }
        .guide-num {
            width: 24px;
            height: 24px;
            border-radius: 999px;
            background: #EEF2FF;
            color: #5B5CE6;
            font-size: 0.72rem;
            font-weight: 800;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
            margin-top: 0.08rem;
        }
        .guide-step-title {
            font-size: 0.83rem;
            font-weight: 700;
            color: #1E293B;
            line-height: 1.25;
        }
        .guide-step-desc {
            font-size: 0.77rem;
            color: #64748B;
            line-height: 1.35;
        }

        /* Dòng trạng thái file đã tải */
        .doc-status-row {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 0.75rem;
            padding: 0.65rem 0.8rem;
            border: 1px solid #F1F5F9;
            background: #FAFBFD;
            border-radius: 12px;
            margin-bottom: 0.45rem;
        }
        .doc-status-left {
            display: flex;
            align-items: center;
            gap: 0.65rem;
        }
        .doc-ext-badge {
            width: 34px;
            height: 34px;
            border-radius: 9px;
            background: #FEE2E2;
            color: #DC2626;
            font-size: 0.68rem;
            font-weight: 800;
            display: inline-flex;
            align-items: center;
            justify-content: center;
        }
        .doc-ext-md {
            background: #EEF2FF;
            color: #4F46E5;
        }
        .doc-ext-docx {
            background: #DBEAFE;
            color: #2563EB;
        }
        .doc-name {
            font-size: 0.85rem;
            font-weight: 700;
            color: #0F172A;
        }
        .doc-meta {
            font-size: 0.75rem;
            color: #64748B;
        }
        .doc-done-pill {
            background: #ECFDF5;
            color: #059669;
            border: 1px solid #A7F3D0;
            padding: 0.18rem 0.62rem;
            border-radius: 999px;
            font-size: 0.74rem;
            font-weight: 700;
            white-space: nowrap;
        }

        /* ==================== MÀN HÌNH 2: CHATBOT CỐ ĐỊNH KIỂU ANTIGRAVITY ==================== */
        /* Thanh tài liệu gọn phía trên luồng chat */
        .chat-doc-strip {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 0.5rem 0.9rem;
            margin-bottom: 0.65rem;
            display: flex;
            align-items: center;
            justify-content: space-between;
            flex-wrap: wrap;
            gap: 0.5rem;
        }
        .chat-doc-chips {
            display: flex;
            align-items: center;
            flex-wrap: wrap;
            gap: 0.4rem;
        }
        .chat-doc-chip {
            background: #EEF2FF;
            border: 1px solid #C7D2FE;
            color: #4338CA;
            padding: 0.16rem 0.6rem;
            border-radius: 999px;
            font-size: 0.75rem;
            font-weight: 700;
        }

        /* Khung luồng hội thoại chạy lướt lên mượt mà, chiều cao tự khớp màn hình */
        .st-key-chat_stream_area {
            height: calc(100vh - 335px) !important;
            min-height: 300px !important;
            max-height: 64vh !important;
            background: #FFFFFF;
            border: 1px solid #E2E8F0 !important;
            border-radius: 16px !important;
            padding: 0.9rem 1.1rem !important;
            box-shadow: 0 3px 12px rgba(15, 23, 42, 0.03);
            margin-bottom: 0.65rem;
        }

        /* Khung Chatbot AI cố định ở dưới cùng giống Antigravity */
        .st-key-fixed_composer {
            background: #FFFFFF !important;
            border: 1.5px solid #CBD5E1 !important;
            border-radius: 18px !important;
            padding: 0.75rem 0.95rem 0.9rem 0.95rem !important;
            box-shadow: 0 10px 28px -8px rgba(15, 23, 42, 0.12) !important;
            box-sizing: border-box !important;
            height: auto !important;
        }
        .st-key-fixed_composer > div,
        .st-key-fixed_composer [data-testid="stVerticalBlock"] {
            gap: 0.45rem !important;
        }
        .st-key-fixed_composer [data-testid="stForm"] {
            padding: 0 !important;
            border: none !important;
            margin: 0 !important;
        }
        .st-key-fixed_composer [data-testid="InputInstructions"] {
            display: none !important;
        }
        .st-key-fixed_composer [data-testid="stMarkdownContainer"] {
            margin: 0 !important;
            padding: 0 !important;
            height: auto !important;
        }
        .st-key-fixed_composer [data-testid="stElementContainer"] {
            margin: 0 !important;
            padding: 0 !important;
            height: auto !important;
        }
        .st-key-fixed_composer [data-testid="stHorizontalBlock"] {
            align-items: center !important;
        }

        /* Nút dấu cộng ➕ nổi bật trong thanh composer */
        .st-key-fixed_composer div[data-testid="stPopover"] > button {
            border-radius: 12px !important;
            font-weight: 800 !important;
            font-size: 1.05rem !important;
            min-height: 2.55rem !important;
            border: 1.5px solid #C7D2FE !important;
            background: #EEF2FF !important;
            color: #4F46E5 !important;
        }
        .st-key-fixed_composer div[data-testid="stPopover"] > button:hover {
            background: #E0E7FF !important;
            border-color: #818CF8 !important;
        }

        /* Meta chips dưới ô nhập liệu — nằm gọn 100% bên trong khung viền */
        .composer-status-bar {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 0.45rem;
            margin: 0 !important;
            padding: 0.25rem 0.15rem 0.1rem 0.15rem !important;
            line-height: 1.4;
        }
        .composer-chip {
            display: inline-flex;
            align-items: center;
            gap: 0.22rem;
            background: #F1F5F9;
            border: 1px solid #E2E8F0;
            color: #334155;
            border-radius: 999px;
            padding: 0.12rem 0.58rem;
            font-size: 0.73rem;
            font-weight: 600;
        }
        .composer-chip-accent {
            background: #EEF2FF;
            border-color: #C7D2FE;
            color: #4338CA;
        }
        .composer-hint {
            margin-left: auto;
            font-size: 0.72rem;
            color: #94A3B8;
        }

        /* Thẻ tùy chọn tương tác mở từ dấu cộng ➕ */
        .option-card-header {
            font-size: 0.98rem;
            font-weight: 800;
            color: #0F172A;
            margin-bottom: 0.15rem;
        }
        .option-card-sub {
            font-size: 0.81rem;
            color: #64748B;
            margin: 0 0 0.65rem 0;
        }
        .option-step-label {
            font-size: 0.8rem;
            font-weight: 700;
            color: #334155;
            margin: 0.45rem 0 0.18rem 0;
        }

        /* Thẻ nguồn trích dẫn RAG */
        .citation-card {
            background: #F8FAFC;
            border: 1px solid #E2E8F0;
            border-left: 4px solid #5B5CE6;
            border-radius: 10px;
            padding: 0.65rem 0.85rem;
            margin-bottom: 0.5rem;
        }
        .citation-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 0.5rem;
            margin-bottom: 0.28rem;
            font-size: 0.82rem;
            font-weight: 700;
            color: #1E293B;
        }
        .citation-score {
            background: #EEF2FF;
            color: #4338CA;
            padding: 0.08rem 0.48rem;
            border-radius: 999px;
            font-size: 0.72rem;
            font-weight: 700;
        }
        .citation-text {
            font-size: 0.83rem;
            color: #334155;
            line-height: 1.48;
            white-space: pre-wrap;
        }

        /* Thẻ Flashcard inline */
        .flashcard-box {
            border-radius: 15px;
            padding: 1.35rem 1.4rem;
            min-height: 175px;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            box-shadow: 0 6px 20px -10px rgba(15, 23, 42, 0.14);
            margin: 0.45rem 0 0.75rem 0;
        }
        .flashcard-front {
            background: linear-gradient(180deg, #FFFFFF 0%, #EEF2FF 100%);
            border: 2px solid #818CF8;
        }
        .flashcard-back {
            background: linear-gradient(180deg, #FFFFFF 0%, #ECFDF5 100%);
            border: 2px solid #34D399;
        }
        .flashcard-meta {
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-size: 0.74rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            margin-bottom: 0.5rem;
        }
        .flashcard-side-front { color: #4338CA; }
        .flashcard-side-back { color: #059669; }
        .flashcard-content {
            font-size: 1.06rem;
            font-weight: 600;
            color: #0F172A;
            line-height: 1.5;
            margin: 0.25rem 0 0.7rem 0;
        }
        .flashcard-content-back {
            font-size: 0.95rem;
            font-weight: 400;
            color: #1E293B;
            line-height: 1.58;
            margin: 0.25rem 0 0.7rem 0;
        }
        .flashcard-source {
            font-size: 0.76rem;
            color: #64748B;
            border-top: 1px dashed #CBD5E1;
            padding-top: 0.45rem;
        }
        .status-pill {
            padding: 0.12rem 0.5rem;
            border-radius: 999px;
            font-size: 0.7rem;
            font-weight: 700;
        }
        .status-new { background: #E2E8F0; color: #334155; }
        .status-mastered { background: #D1FAE5; color: #065F46; }
        .status-review { background: #FEF3C7; color: #92400E; }

        /* Kết quả Quiz inline */
        .quiz-result-banner {
            border-radius: 13px;
            padding: 0.9rem 1.1rem;
            margin: 0.45rem 0 0.8rem 0;
            border: 1px solid #C7D2FE;
            background: linear-gradient(135deg, #EEF2FF 0%, #F5F3FF 100%);
        }
        .quiz-score-big {
            font-size: 1.32rem;
            font-weight: 800;
            color: #4338CA;
            margin: 0;
        }
        .quiz-feedback-correct {
            background: #ECFDF5;
            border: 1px solid #A7F3D0;
            border-left: 4px solid #10B981;
            border-radius: 10px;
            padding: 0.6rem 0.85rem;
            margin-top: 0.4rem;
            color: #065F46;
            font-size: 0.86rem;
        }
        .quiz-feedback-wrong {
            background: #FEF2F2;
            border: 1px solid #FECACA;
            border-left: 4px solid #EF4444;
            border-radius: 10px;
            padding: 0.6rem 0.85rem;
            margin-top: 0.4rem;
            color: #991B1B;
            font-size: 0.86rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_top_header(current_section: str, engine_pill: str) -> None:
    """Thanh header trắng chuẩn Figma với breadcrumb, trạng thái và hồ sơ học viên."""
    st.markdown(
        f"""
        <div class="figma-topbar">
            <div class="figma-breadcrumb">
                Không gian học tập &nbsp;/&nbsp; <strong>{html.escape(current_section)}</strong>
            </div>
            <div class="figma-top-right">
                <span class="figma-status-pill">● {html.escape(engine_pill)}</span>
                <span class="figma-top-icon" title="Thông báo">🔔</span>
                <span class="figma-top-icon" title="Trợ giúp">❔</span>
                <div class="figma-user-pill">
                    <span class="figma-avatar">Đ</span>
                    <div>
                        <div class="figma-user-name">Ngô Bá Đạt</div>
                        <div class="figma-user-role">Học viên</div>
                    </div>
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_doc_status_list(documents: Dict[str, LoadedDocument]) -> None:
    """Hiển thị danh sách tài liệu đã tải theo phong cách thẻ Trạng thái tài liệu trên Figma."""
    if not documents:
        st.caption("Chưa có tài liệu nào được tải lên. Hãy chọn tệp phía trên hoặc bấm **Nạp tài liệu mẫu**.")
        return

    for doc in documents.values():
        ext_cls = "doc-ext-badge"
        if doc.file_type in ("MD", "TXT"):
            ext_cls += " doc-ext-md"
        elif doc.file_type == "DOCX":
            ext_cls += " doc-ext-docx"

        size_kb = max(1, doc.total_chars // 1000)
        st.markdown(
            f"""
            <div class="doc-status-row">
                <div class="doc-status-left">
                    <span class="{ext_cls}">{html.escape(doc.file_type)}</span>
                    <div>
                        <div class="doc-name">{html.escape(doc.name)}</div>
                        <div class="doc-meta">~{size_kb} KB văn bản • {len(doc.chunks)} đoạn tri thức RAG • Đã sẵn sàng</div>
                    </div>
                </div>
                <span class="doc-done-pill">✓ Hoàn tất</span>
            </div>
            """,
            unsafe_allow_html=True,
        )


def render_citations(sources: List[RetrievedChunk]) -> None:
    """Hiển thị danh sách nguồn trích dẫn RAG có thể mở rộng."""
    if not sources:
        return

    with st.expander(f"📚 Nguồn trích dẫn RAG ({len(sources)} đoạn liên quan)", expanded=False):
        for idx, item in enumerate(sources, start=1):
            c = item.chunk
            snippet = c.text if len(c.text) <= 450 else c.text[:450].rstrip() + "..."
            st.markdown(
                f"""
                <div class="citation-card">
                    <div class="citation-header">
                        <span>[Nguồn {idx}] {html.escape(c.doc_name)} — {html.escape(c.section)}</span>
                        <span class="citation-score">Độ khớp {item.score:.0%}</span>
                    </div>
                    <div class="citation-text">{html.escape(snippet)}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )


def render_flashcard_view(card: Flashcard, flipped: bool, position: int, total: int) -> None:
    """Hiển thị thẻ Flashcard mặt trước hoặc mặt sau."""
    status_map = {
        "new": ("Chưa đánh dấu", "status-new"),
        "mastered": ("✅ Đã thuộc", "status-mastered"),
        "review": ("🔁 Cần ôn lại", "status-review"),
    }
    status_label, status_cls = status_map.get(card.status, ("Chưa đánh dấu", "status-new"))

    if not flipped:
        card_cls = "flashcard-box flashcard-front"
        side_cls = "flashcard-side-front"
        side_label = f"MẶT TRƯỚC • CÂU HỎI ({position}/{total})"
        body_html = f'<div class="flashcard-content">{html.escape(card.front)}</div>'
    else:
        card_cls = "flashcard-box flashcard-back"
        side_cls = "flashcard-side-back"
        side_label = f"MẶT SAU • ĐÁP ÁN ({position}/{total})"
        body_html = f'<div class="flashcard-content-back">{html.escape(card.back)}</div>'

    st.markdown(
        f"""
        <div class="{card_cls}">
            <div class="flashcard-meta">
                <span class="{side_cls}">{side_label}</span>
                <span class="status-pill {status_cls}">{status_label}</span>
            </div>
            {body_html}
            <div class="flashcard-source">📌 Nguồn: {html.escape(card.source)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_composer_status_bar(
    tutor_mode: str,
    tutor_icon: str,
    doc_scope: str,
    num_docs: int,
    engine_label: str,
) -> None:
    """Hiển thị dải chip trạng thái gọn bên dưới khung nhập liệu cố định."""
    st.markdown(
        f"""
        <div class="composer-status-bar">
            <span class="composer-chip composer-chip-accent">{html.escape(tutor_icon)} {html.escape(tutor_mode)}</span>
            <span class="composer-chip">📚 {html.escape(doc_scope)} ({num_docs})</span>
            <span class="composer-chip">🤖 {html.escape(engine_label)}</span>
            <span class="composer-hint">Bấm <b>➕</b> để tạo Flashcards, Trắc nghiệm hoặc đổi chế độ</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
