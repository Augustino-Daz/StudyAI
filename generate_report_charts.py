"""Sinh toàn bộ biểu đồ chuẩn báo cáo (PNG 200 DPI) từ file khảo sát người dùng và dữ liệu thực nghiệm data/."""

from __future__ import annotations

import csv
import json
from collections import Counter
from pathlib import Path
from typing import Dict, List

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import numpy as np

BASE_DIR = Path(__file__).resolve().parent
CHARTS_DIR = BASE_DIR / "report_assets" / "charts"
CHARTS_DIR.mkdir(parents=True, exist_ok=True)

SURVEY_CSV = BASE_DIR / "Khảo sát ý kiến người dùng về bản thiết kế.csv"
EXP_JSON = BASE_DIR / "data" / "experiment_results.json"

plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.edgecolor"] = "#CBD5E1"
plt.rcParams["axes.linewidth"] = 0.8

INDIGO = "#5B5CE6"
VIOLET = "#7C3AED"
EMERALD = "#10B981"
AMBER = "#F59E0B"
ROSE = "#EF4444"
SLATE = "#475569"
LIGHT_BG = "#F8FAFC"


def parse_survey() -> Dict:
    """Phân tích chuẩn xác dữ liệu khảo sát 20 người dùng (lọc câu chữ không phù hợp và cột chuyển đổi form)."""
    with SURVEY_CSV.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))

    headers = rows[0]
    data_rows = rows[1:]
    n_total = len(data_rows)

    genders = Counter(r[1].strip() for r in data_rows if len(r) > 1 and r[1].strip())
    ages = Counter(r[2].strip() for r in data_rows if len(r) > 2 and r[2].strip())
    used_ai = Counter(r[3].strip() for r in data_rows if len(r) > 3 and r[3].strip())

    devices = Counter()
    for r in data_rows:
        if len(r) > 4 and r[4].strip():
            for part in r[4].split(";"):
                p = part.strip().rstrip(":")
                if p:
                    devices[p] += 1

    criteria_map = [
        (5, "Giao diện tổng thể"),
        (6, "Thư viện tài liệu"),
        (7, "Tải tài liệu lên"),
        (8, "Thiết lập buổi dò"),
        (9, "DS câu hỏi & tiến độ"),
        (10, "Nhận xét & nguồn trích dẫn"),
        (11, "Biểu đồ & gợi ý sau dò"),
        (12, "Lịch sử & tiến độ thời gian"),
        (13, "Tiếp cận & hướng dẫn"),
    ]

    criteria_stats = []
    for col_idx, short_name in criteria_map:
        scores = []
        for r in data_rows:
            if len(r) > col_idx:
                val = r[col_idx].strip()
                if val.isdigit() and 1 <= int(val) <= 5:
                    scores.append(int(val))
        n_valid = len(scores)
        avg = sum(scores) / n_valid if n_valid else 0.0
        pct_pos = sum(1 for s in scores if s >= 4) / n_valid * 100 if n_valid else 0.0
        dist = Counter(scores)
        criteria_stats.append(
            {
                "col_idx": col_idx,
                "name": short_name,
                "question": headers[col_idx],
                "n": n_valid,
                "avg": round(avg, 2),
                "pct_4_5": round(pct_pos, 1),
                "c3": dist.get(3, 0),
                "c4": dist.get(4, 0),
                "c5": dist.get(5, 0),
                "c12": dist.get(1, 0) + dist.get(2, 0),
            }
        )

    # Trích xuất các góp ý mang tính xây dựng (lọc câu đùa/thô tục)
    blocked_words = ("xạo", "lol", "chửi")
    constructive_notes = []
    for idx, r in enumerate(data_rows, start=1):
        # Đợt 1 góp ý ở cột 9 (text); Đợt 2 góp ý ở cột 15
        note_candidates = []
        if len(r) > 9 and r[9].strip() and not r[9].strip().isdigit():
            note_candidates.append(r[9].strip())
        if len(r) > 15 and r[15].strip():
            note_candidates.append(r[15].strip())
        fav = r[14].strip() if len(r) > 14 else ""
        for note in note_candidates:
            low = note.lower()
            if any(bw in low for bw in blocked_words):
                continue
            if note in (".", "không có", "không có í kiến", "Không ko có đề xuất", "chưa nghĩ ra"):
                continue
            constructive_notes.append(
                {
                    "id": idx,
                    "gender": r[1].strip(),
                    "age": r[2].strip(),
                    "fav": fav,
                    "note": " ".join(note.split()),
                }
            )

    return {
        "n_total": n_total,
        "genders": dict(genders),
        "ages": dict(ages),
        "used_ai": dict(used_ai),
        "devices": dict(devices),
        "criteria": criteria_stats,
        "notes": constructive_notes,
    }


def plot_survey_demographics(sv: Dict) -> Path:
    fig, axes = plt.subplots(1, 3, figsize=(13.5, 4.3), dpi=200)
    fig.patch.set_facecolor("white")

    # 1. Giới tính
    g_labels = list(sv["genders"].keys())
    g_vals = list(sv["genders"].values())
    axes[0].pie(
        g_vals,
        labels=[f"{k}\n({v} - {v/sv['n_total']*100:.0f}%)" for k, v in zip(g_labels, g_vals)],
        colors=[INDIGO, "#EC4899"],
        startangle=90,
        wedgeprops={"width": 0.45, "edgecolor": "white", "linewidth": 2},
        textprops={"fontsize": 9.5, "fontweight": "bold"},
    )
    axes[0].set_title(f"Phân bố giới tính (n = {sv['n_total']})", fontsize=11, fontweight="bold", color="#0F172A", pad=10)

    # 2. Độ tuổi
    age_order = ["Dưới 18", "18 - 22", "22 - 30", "Trên 30"]
    a_vals = [sv["ages"].get(k, 0) for k in age_order]
    bars = axes[1].bar(age_order, a_vals, color=[AMBER, INDIGO, VIOLET, EMERALD], width=0.58)
    axes[1].set_title("Phân bố độ tuổi", fontsize=11, fontweight="bold", color="#0F172A", pad=10)
    axes[1].set_ylabel("Số người", fontsize=9.5, color=SLATE)
    axes[1].set_ylim(0, max(a_vals) + 2.5)
    axes[1].grid(axis="y", linestyle="--", alpha=0.4)
    axes[1].set_axisbelow(True)
    for b, v in zip(bars, a_vals):
        axes[1].text(b.get_x() + b.get_width() / 2, v + 0.25, f"{v} ({v/sv['n_total']*100:.0f}%)",
                     ha="center", va="bottom", fontsize=8.8, fontweight="bold", color="#1E293B")

    # 3. Thiết bị học tập (nhiều lựa chọn)
    dev_items = sorted(sv["devices"].items(), key=lambda x: x[1], reverse=True)
    d_labels = [x[0] for x in dev_items]
    d_vals = [x[1] for x in dev_items]
    y_pos = np.arange(len(d_labels))
    hbars = axes[2].barh(y_pos, d_vals, color=INDIGO, height=0.55)
    axes[2].set_yticks(y_pos)
    axes[2].set_yticklabels(d_labels, fontsize=9.5)
    axes[2].invert_yaxis()
    axes[2].set_xlim(0, max(d_vals) + 4)
    axes[2].set_title("Thiết bị thường dùng học tập", fontsize=11, fontweight="bold", color="#0F172A", pad=10)
    axes[2].set_xlabel("Số lượt chọn", fontsize=9.5, color=SLATE)
    axes[2].grid(axis="x", linestyle="--", alpha=0.4)
    axes[2].set_axisbelow(True)
    for b, v in zip(hbars, d_vals):
        axes[2].text(v + 0.35, b.get_y() + b.get_height() / 2, f"{v} ({v/sv['n_total']*100:.0f}%)",
                     va="center", fontsize=8.8, fontweight="bold", color="#1E293B")

    plt.tight_layout(pad=1.6)
    out = CHARTS_DIR / "chart_survey_demographics.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_survey_satisfaction(sv: Dict) -> Path:
    crit = sv["criteria"]
    labels = [f"{c['name']} (n={c['n']})" for c in crit]
    avgs = [c["avg"] for c in crit]
    c3 = [c["c3"] for c in crit]
    c4 = [c["c4"] for c in crit]
    c5 = [c["c5"] for c in crit]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.8, 5.2), dpi=200)
    fig.patch.set_facecolor("white")

    y = np.arange(len(labels))
    bar_colors = [EMERALD if a >= 4.5 else (INDIGO if a >= 4.2 else AMBER) for a in avgs]
    bars = ax1.barh(y, avgs, color=bar_colors, height=0.6)
    ax1.set_yticks(y)
    ax1.set_yticklabels(labels, fontsize=9.2)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 5.55)
    ax1.axvline(4.0, color=SLATE, linestyle="--", linewidth=1, alpha=0.65, label="Ngưỡng hài lòng (4.0/5)")
    ax1.set_xlabel("Điểm trung bình (thang 1 – 5)", fontsize=9.5, color=SLATE)
    ax1.set_title("Điểm đánh giá trung bình theo từng tiêu chí UI/UX", fontsize=11, fontweight="bold", color="#0F172A")
    ax1.grid(axis="x", linestyle="--", alpha=0.35)
    ax1.set_axisbelow(True)
    ax1.legend(loc="lower right", fontsize=8.5)
    for b, c in zip(bars, crit):
        ax1.text(c["avg"] + 0.08, b.get_y() + b.get_height() / 2,
                 f"{c['avg']:.2f}/5 ({c['pct_4_5']:.0f}% ≥4★)",
                 va="center", fontsize=8.4, fontweight="bold", color="#0F172A")

    # Stacked percentage distribution (3, 4, 5)
    p3 = [c["c3"] / c["n"] * 100 if c["n"] else 0 for c in crit]
    p4 = [c["c4"] / c["n"] * 100 if c["n"] else 0 for c in crit]
    p5 = [c["c5"] / c["n"] * 100 if c["n"] else 0 for c in crit]

    ax2.barh(y, p5, color=EMERALD, height=0.6, label="Rất hài lòng (5★)")
    ax2.barh(y, p4, left=p5, color=INDIGO, height=0.6, label="Hài lòng (4★)")
    ax2.barh(y, p3, left=np.array(p5) + np.array(p4), color=AMBER, height=0.6, label="Bình thường (3★)")
    ax2.set_yticks(y)
    ax2.set_yticklabels(["" for _ in labels])
    ax2.invert_yaxis()
    ax2.set_xlim(0, 105)
    ax2.set_xlabel("Tỷ lệ phản hồi (%)", fontsize=9.5, color=SLATE)
    ax2.set_title("Phân bố tỷ lệ mức độ đánh giá (3★ / 4★ / 5★)", fontsize=11, fontweight="bold", color="#0F172A")
    ax2.grid(axis="x", linestyle="--", alpha=0.35)
    ax2.set_axisbelow(True)
    ax2.legend(loc="lower right", fontsize=8.5)

    for idx in range(len(crit)):
        if p5[idx] >= 18:
            ax2.text(p5[idx] / 2, idx, f"{p5[idx]:.0f}%", ha="center", va="center", color="white", fontsize=8.2, fontweight="bold")
        if p4[idx] >= 18:
            ax2.text(p5[idx] + p4[idx] / 2, idx, f"{p4[idx]:.0f}%", ha="center", va="center", color="white", fontsize=8.2, fontweight="bold")
        if p3[idx] >= 12:
            ax2.text(p5[idx] + p4[idx] + p3[idx] / 2, idx, f"{p3[idx]:.0f}%", ha="center", va="center", color="#0F172A", fontsize=8, fontweight="bold")

    plt.tight_layout(pad=1.5)
    out = CHARTS_DIR / "chart_survey_satisfaction.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_rag_experiments(exp: Dict) -> Path:
    rag = exp["rag_logs"]

    # Phân nhóm truy vấn theo loại/ngôn ngữ
    groups: Dict[str, List[float]] = {
        "HCI\n(Tiếng Việt)": [],
        "Phương pháp tính\n(Tiếng Việt)": [],
        "Cơ sở dữ liệu\n(Tiếng Việt)": [],
        "Software & AI\n(Tiếng Anh)": [],
        "Networks & Sec\n(Tiếng Anh)": [],
        "Đa tài liệu\n(Song ngữ)": [],
        "Ca ngoại lệ /\nSai phạm vi": [],
    }

    for r in rag:
        score_pct = float(r["top1_score"]) * 100
        scope = r["doc_scope"]
        rating = r.get("user_rating", "")
        if rating == "Chưa đạt":
            groups["Ca ngoại lệ /\nSai phạm vi"].append(score_pct)
        elif scope == "Tuong_tac_nguoi_may.docx":
            groups["HCI\n(Tiếng Việt)"].append(score_pct)
        elif scope == "Phuong_phap_tinh.docx":
            groups["Phương pháp tính\n(Tiếng Việt)"].append(score_pct)
        elif scope == "Co_so_du_lieu.docx":
            groups["Cơ sở dữ liệu\n(Tiếng Việt)"].append(score_pct)
        elif scope == "Software_Engineering_and_AI_Systems.docx":
            groups["Software & AI\n(Tiếng Anh)"].append(score_pct)
        elif scope == "Computer_Networks_and_Security.docx":
            groups["Networks & Sec\n(Tiếng Anh)"].append(score_pct)
        else:
            groups["Đa tài liệu\n(Song ngữ)"].append(score_pct)

    g_labels = list(groups.keys())
    g_avgs = [sum(v) / len(v) if v else 0.0 for v in groups.values()]
    g_counts = [len(v) for v in groups.values()]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.6, 4.7), dpi=200, gridspec_kw={"width_ratios": [2.2, 1.0]})
    fig.patch.set_facecolor("white")

    colors = [INDIGO, INDIGO, INDIGO, VIOLET, VIOLET, EMERALD, ROSE]
    bars = ax1.bar(g_labels, g_avgs, color=colors, width=0.58)
    ax1.set_ylabel("Độ tương đồng Cosine Top-1 TB (%)", fontsize=9.5, color=SLATE)
    ax1.set_title("Độ khớp truy xuất RAG theo từng bộ dữ liệu (50 truy vấn)", fontsize=11, fontweight="bold", color="#0F172A")
    ax1.set_ylim(0, max(g_avgs) + 12)
    ax1.grid(axis="y", linestyle="--", alpha=0.35)
    ax1.set_axisbelow(True)
    ax1.tick_params(axis="x", labelsize=8.4)
    for b, avg, cnt in zip(bars, g_avgs, g_counts):
        ax1.text(b.get_x() + b.get_width() / 2, avg + 1.0, f"{avg:.1f}%\n(n={cnt})",
                 ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#0F172A")

    # Pie: Hữu ích vs Chưa đạt
    helpful = sum(1 for r in rag if r.get("user_rating") == "Hữu ích")
    not_helpful = len(rag) - helpful
    ax2.pie(
        [helpful, not_helpful],
        labels=[f"Hữu ích\n({helpful} - {helpful/len(rag)*100:.0f}%)", f"Chưa đạt\n({not_helpful} - {not_helpful/len(rag)*100:.0f}%)"],
        colors=[EMERALD, ROSE],
        startangle=90,
        wedgeprops={"width": 0.45, "edgecolor": "white", "linewidth": 2},
        textprops={"fontsize": 9.5, "fontweight": "bold"},
    )
    ax2.set_title("Đánh giá chất lượng phản hồi RAG", fontsize=11, fontweight="bold", color="#0F172A")

    plt.tight_layout(pad=1.5)
    out = CHARTS_DIR / "chart_rag_performance.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_quiz_and_flashcards(exp: Dict) -> Path:
    quizzes = exp["quiz_logs"]
    fcs = exp["flashcard_logs"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.8, 4.9), dpi=200)
    fig.patch.set_facecolor("white")

    # 1. Điểm 16 bài Quiz
    x_q = np.arange(1, len(quizzes) + 1)
    q_scores = [float(q["score_10"]) for q in quizzes]
    q_colors = [EMERALD if s >= 8.0 else (INDIGO if s >= 5.0 else ROSE) for s in q_scores]
    bars = ax1.bar(x_q, q_scores, color=q_colors, width=0.62)
    avg_q = sum(q_scores) / len(q_scores)
    ax1.axhline(avg_q, color=AMBER, linestyle="--", linewidth=1.6, label=f"Điểm TB: {avg_q:.2f}/10")
    ax1.set_xticks(x_q)
    ax1.set_xticklabels([f"Q{i}" for i in x_q], fontsize=8.2)
    ax1.set_ylim(0, 11.4)
    ax1.set_ylabel("Điểm số (thang 10)", fontsize=9.5, color=SLATE)
    ax1.set_xlabel("Lần làm bài kiểm tra (Q1–Q16 trên 5 môn học)", fontsize=9.2, color=SLATE)
    ax1.set_title("Phân bố điểm 16 bài kiểm tra Trắc nghiệm (Quiz)", fontsize=11, fontweight="bold", color="#0F172A")
    ax1.grid(axis="y", linestyle="--", alpha=0.35)
    ax1.set_axisbelow(True)
    ax1.legend(loc="upper right", fontsize=8.8)
    for b, s in zip(bars, q_scores):
        ax1.text(b.get_x() + b.get_width() / 2, s + 0.2, f"{s:.1f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold")

    # 2. Flashcards theo môn học
    short_doc = {
        "Tuong_tac_nguoi_may.docx": "HCI (VI)",
        "Phuong_phap_tinh.docx": "PP Tính (VI)",
        "Co_so_du_lieu.docx": "CSDL (VI)",
        "Software_Engineering_and_AI_Systems.docx": "SE & AI (EN)",
        "Computer_Networks_and_Security.docx": "Networks (EN)",
        "Tất cả tài liệu": "Tổng hợp",
    }
    by_doc: Dict[str, List[int]] = {}
    for fc in fcs:
        key = short_doc.get(fc["doc_source"], fc["doc_source"])
        if key not in by_doc:
            by_doc[key] = [0, 0, 0]  # mastered, review, remaining
        m = int(fc["mastered_count"])
        rv = int(fc["review_count"])
        tot = int(fc["total_cards"])
        by_doc[key][0] += m
        by_doc[key][1] += rv
        by_doc[key][2] += max(0, tot - m - rv)

    d_labels = list(by_doc.keys())
    m_vals = np.array([v[0] for v in by_doc.values()])
    r_vals = np.array([v[1] for v in by_doc.values()])
    u_vals = np.array([v[2] for v in by_doc.values()])
    y_fc = np.arange(len(d_labels))

    ax2.barh(y_fc, m_vals, color=EMERALD, height=0.55, label="Đã thuộc")
    ax2.barh(y_fc, r_vals, left=m_vals, color=AMBER, height=0.55, label="Cần ôn lại")
    ax2.barh(y_fc, u_vals, left=m_vals + r_vals, color="#CBD5E1", height=0.55, label="Chưa đánh dấu")
    ax2.set_yticks(y_fc)
    ax2.set_yticklabels(d_labels, fontsize=9.2)
    ax2.invert_yaxis()
    ax2.set_xlabel("Số lượng thẻ Flashcards (tổng 127 thẻ / 14 bộ)", fontsize=9.2, color=SLATE)
    ax2.set_title("Tiến độ ghi nhớ Flashcards theo bộ tài liệu", fontsize=11, fontweight="bold", color="#0F172A")
    ax2.grid(axis="x", linestyle="--", alpha=0.35)
    ax2.set_axisbelow(True)
    ax2.legend(loc="lower right", fontsize=8.5)
    for idx in range(len(d_labels)):
        tot = m_vals[idx] + r_vals[idx] + u_vals[idx]
        pct = m_vals[idx] / tot * 100 if tot else 0
        ax2.text(tot + 0.5, idx, f"{m_vals[idx]}/{tot} ({pct:.0f}%)", va="center", fontsize=8.4, fontweight="bold", color="#0F172A")
    ax2.set_xlim(0, max(m_vals + r_vals + u_vals) + 9)

    plt.tight_layout(pad=1.5)
    out = CHARTS_DIR / "chart_quiz_flashcards.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_architecture_diagram() -> Path:
    """Vẽ sơ đồ kiến trúc hệ thống Dò Bài AI (StudyAI) dùng LLM & Hybrid RAG."""
    fig, ax = plt.subplots(figsize=(13.0, 5.4), dpi=200)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 13)
    ax.set_ylim(0, 5.4)
    ax.axis("off")

    ax.text(6.5, 5.05, "KIẾN TRÚC TỔNG THỂ HỆ THỐNG HỘI THOẠI HỌC TẬP STUDYAI (DÒ BÀI AI — LLM & HYBRID RAG)",
            ha="center", va="center", fontsize=11.5, fontweight="bold", color="#1E1B4B")

    def draw_box(x, y, w, h, title, desc, fc, ec, tc="#0F172A"):
        rect = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.1,rounding_size=0.18",
                                      facecolor=fc, edgecolor=ec, linewidth=1.6)
        ax.add_patch(rect)
        ax.text(x + w / 2, y + h * 0.66, title, ha="center", va="center", fontsize=9.2, fontweight="bold", color=tc)
        ax.text(x + w / 2, y + h * 0.28, desc, ha="center", va="center", fontsize=7.8, color="#334155")

    def arrow(x1, y1, x2, y2):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="->,head_width=0.25,head_length=0.35", color="#4F46E5", lw=1.7))

    # Row 1: Ingestion pipeline
    draw_box(0.3, 3.35, 2.3, 1.15, "1. Tài liệu học tập", "PDF · DOCX · TXT · MD\n(Tải lên qua giao diện Figma)", "#EEF2FF", INDIGO, "#312E81")
    draw_box(3.15, 3.35, 2.4, 1.15, "2. Tiền xử lý & Tách đoạn", "Chunking 750 ký tự\nGối đầu (Overlap) 120 ký tự", "#F5F3FF", VIOLET, "#4C1D95")
    draw_box(6.1, 3.35, 2.7, 1.15, "3. Kho tri thức Hybrid RAG", "TF-IDF Cosine (Offline)\n+ Dense Embeddings (API)", "#ECFDF5", EMERALD, "#065F46")
    draw_box(9.35, 3.35, 3.25, 1.15, "4. Tăng cường & Tầng LLM", "Gemini / OpenAI / Demo Offline\n3 Chế độ gia sư + Trích dẫn [Nguồn X]", "#FFFBEB", AMBER, "#92400E")

    arrow(2.7, 3.92, 3.05, 3.92)
    arrow(5.65, 3.92, 6.0, 3.92)
    arrow(8.9, 3.92, 9.25, 3.92)

    # Row 2: Interactive Workspace & Logger
    draw_box(0.3, 0.7, 3.7, 1.55, "Giao diện Streamlit chuẩn Figma", "Khung Chatbot cố định đáy màn hình\nNút dấu cộng (+) ẩn mở Option Pills\nHội thoại RAG · Flashcards · Quiz inline", "#1E293B", "#0F172A", "#FFFFFF")
    # fix desc color on dark card
    ax.patches[-1].set_facecolor("#F1F5F9")
    ax.patches[-1].set_edgecolor("#475569")
    ax.texts[-2].set_color("#0F172A")

    draw_box(4.6, 0.7, 3.7, 1.55, "Bộ sinh Học liệu Chủ động", "Flashcards (Lật thẻ + Gợi ý + Xuất CSV)\nTrắc nghiệm 4 đáp án (Chấm điểm + Giải thích)\nÔn lại riêng các câu trả lời sai", "#EEF2FF", INDIGO, "#312E81")
    draw_box(8.9, 0.7, 3.7, 1.55, "Ghi nhận Thực nghiệm Tự động", "Lưu ngầm JSON & CSV (UTF-8 Excel)\nĐộ trễ (ms) · Top-1 Score · Đánh giá Hữu ích\nĐiểm Quiz · Tiến độ thuộc Flashcards", "#ECFDF5", EMERALD, "#065F46")

    # Connecting arrows between rows
    arrow(2.15, 2.35, 6.9, 3.25)   # User query -> Retriever
    arrow(10.9, 3.25, 3.5, 2.35)   # LLM answer -> UI
    arrow(7.45, 3.25, 6.45, 2.35)  # RAG chunks -> Study tools
    arrow(8.4, 1.48, 8.8, 1.48)    # Study tools -> Logger
    arrow(10.95, 3.25, 10.95, 2.35)  # LLM/RAG metrics -> Logger

    ax.text(4.1, 2.93, "Câu hỏi người học (Top-K)", fontsize=7.6, color="#4338CA", fontweight="bold", rotation=11)
    ax.text(8.15, 2.75, "Phản hồi + Nguồn", fontsize=7.6, color="#4338CA", fontweight="bold")

    out = CHARTS_DIR / "chart_system_architecture.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return out


if __name__ == "__main__":
    sv = parse_survey()
    exp = json.loads(EXP_JSON.read_text(encoding="utf-8"))
    out1 = plot_survey_demographics(sv)
    out2 = plot_survey_satisfaction(sv)
    out3 = plot_rag_experiments(exp)
    out4 = plot_quiz_and_flashcards(exp)
    out5 = plot_architecture_diagram()
    print("SURVEY SUMMARY:", json.dumps(sv, ensure_ascii=False, indent=2))
    print("CHARTS CREATED:", [p.name for p in [out1, out2, out3, out4, out5]])
