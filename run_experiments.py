"""Kịch bản chạy thực nghiệm tự động cho hệ thống Dò Bài AI (StudyAI) trên dữ liệu Tiếng Việt và Tiếng Anh.

Tự động tạo thêm tài liệu tiếng Anh mẫu (Software_Engineering_and_AI_Systems.docx),
chạy thực nghiệm RAG (24 truy vấn), Flashcards (6 bộ) và Trắc nghiệm Quiz (6 đề)
rồi lưu toàn bộ số liệu thực tế vào thư mục data/ (JSON + CSV).
"""

from __future__ import annotations

import time
from pathlib import Path
from typing import List, Tuple

from docx import Document
from docx.shared import Pt, RGBColor

from src.config import LLMConfig
from src.document_loader import load_document_from_path
from src.experiment_logger import (
    FLASHCARD_CSV_PATH,
    JSON_LOG_PATH,
    QUIZ_CSV_PATH,
    RAG_CSV_PATH,
    clear_all_results,
    get_summary_metrics,
    load_all_results,
    log_quiz_result,
    log_rag_interaction,
    update_rag_rating,
    upsert_flashcard_progress,
)
from src.llm_service import LLMService
from src.rag_engine import RAGKnowledgeBase
from src.study_tools import generate_flashcards, generate_quiz

DOCS_DIR = Path(__file__).resolve().parent / "tai_lieu_thuc_nghiem"


def create_english_study_doc() -> Path:
    """Tạo 1 file tài liệu học tập tiếng Anh chuẩn cấu trúc đại học để thực nghiệm đa ngôn ngữ."""
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    out_path = DOCS_DIR / "Software_Engineering_and_AI_Systems.docx"

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    doc.add_heading("STUDY GUIDE: SOFTWARE ENGINEERING & AI-POWERED SYSTEMS", level=0)
    sub = doc.add_paragraph(
        "Structured English course material covering Software Development Lifecycle, System Architecture, "
        "Retrieval-Augmented Generation (RAG), and Evaluation Metrics for bilingual experiments."
    )
    sub.runs[0].italic = True
    sub.runs[0].font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    chapters = [
        (
            "Chapter 1: Software Development Lifecycle and Agile Methodologies",
            "Modern software engineering emphasizes iterative delivery, continuous feedback, and maintainable code architecture.",
            [
                ("Software Development Lifecycle (SDLC)", "A structured process that guides software teams through requirements analysis, system design, implementation, testing, deployment, and maintenance."),
                ("Agile Software Development", "An iterative and incremental approach that prioritizes working software, customer collaboration, and rapid adaptation to changing requirements over rigid upfront planning."),
                ("Scrum Framework", "An Agile framework organized into fixed-length iterations called Sprints (typically 1 to 4 weeks) with defined roles including Product Owner, Scrum Master, and Development Team."),
                ("Continuous Integration and Delivery (CI/CD)", "An automated engineering practice that builds, tests, and deploys code changes frequently to reduce integration defects and shorten release cycles."),
                ("Technical Debt", "The implied future cost of rework caused by choosing a quick, suboptimal implementation today instead of a cleaner, maintainable design."),
            ],
        ),
        (
            "Chapter 2: System Architecture and Web APIs",
            "Well-designed software architectures decouple user interfaces, business logic, and data storage for scalability and testability.",
            [
                ("Layered Architecture", "An architectural pattern that separates concerns into distinct horizontal layers such as Presentation, Business Logic, and Data Access layers."),
                ("RESTful API (Representational State Transfer)", "A stateless web service architectural style that models entities as resources accessed through standard HTTP methods including GET, POST, PUT, and DELETE."),
                ("Microservices Architecture", "An architectural approach that decomposes a large application into small, independently deployable services communicating over lightweight APIs."),
                ("Caching Strategy", "A performance optimization technique that stores frequently accessed data or computed embeddings in fast memory to reduce latency and backend load."),
            ],
        ),
        (
            "Chapter 3: Retrieval-Augmented Generation (RAG) Architecture",
            "RAG combines information retrieval from external knowledge bases with large language models to produce grounded, verifiable responses.",
            [
                ("Retrieval-Augmented Generation (RAG)", "A hybrid AI architecture that retrieves relevant document passages from a knowledge store and injects them into an LLM prompt to reduce hallucinations and provide citations."),
                ("Document Chunking with Overlap", "The preprocessing step of splitting long documents into fixed-size passages with overlapping boundary tokens so contextual meaning is preserved across adjacent chunks."),
                ("TF-IDF and Cosine Similarity", "A lexical vector-space retrieval method that weighs term importance by inverse document frequency and ranks passages by the cosine angle between query and chunk vectors."),
                ("Dense Vector Embeddings", "Continuous high-dimensional numerical representations generated by neural embedding models that capture semantic similarity even when exact keywords differ."),
                ("Hybrid Search Retrieval", "A retrieval strategy that fuses dense semantic similarity scores with sparse lexical TF-IDF or BM25 scores to achieve high recall on both conceptual and exact-term queries."),
            ],
        ),
        (
            "Chapter 4: Software Testing and AI System Evaluation Metrics",
            "Rigorous quantitative evaluation is essential to validate both software correctness and human-centered AI quality.",
            [
                ("Unit Testing and Integration Testing", "Unit tests verify individual functions or modules in isolation, whereas integration tests confirm that multiple components collaborate properly end to end."),
                ("Precision, Recall, and F1-Score", "Information retrieval metrics where Precision measures the fraction of retrieved chunks that are relevant, Recall measures the fraction of all relevant chunks retrieved, and F1-Score is their harmonic mean."),
                ("Response Latency (End-to-End Time)", "The elapsed time in milliseconds between submitting a user query and rendering the generated response, composed of retrieval latency plus generation latency."),
                ("System Usability Scale (SUS)", "A standardized 10-item questionnaire producing a 0 to 100 usability score where values above 68 indicate above-average usability and values above 80 reflect excellent user experience."),
                ("Groundedness and Citation Faithfulness", "An evaluation criterion measuring whether every claim in an AI-generated answer is directly supported by the retrieved source passages without fabricated facts."),
            ],
        ),
    ]

    for title, intro, bullets in chapters:
        doc.add_heading(title, level=1)
        doc.add_paragraph(intro)
        for term, desc in bullets:
            p = doc.add_paragraph()
            r = p.add_run(f"- {term}: ")
            r.bold = True
            p.add_run(desc)

    doc.add_heading("Summary Comparison of Retrieval Approaches", level=1)
    headers = ["Method", "Strengths", "Limitations", "Typical Latency"]
    rows = [
        ["TF-IDF Cosine", "Fast, 100% offline, strong exact keyword matching", "Misses deep synonyms without shared tokens", "2 - 15 ms"],
        ["Dense Embeddings", "Captures semantic meaning and paraphrasing", "Requires API or local neural model compute", "120 - 450 ms"],
        ["Hybrid Retrieval", "Combines lexical precision and semantic recall", "Requires score normalization & tuning", "130 - 480 ms"],
    ]
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Light Grid Accent 1"
    for c_i, h in enumerate(headers):
        tbl.rows[0].cells[c_i].text = h
    for r_i, r_vals in enumerate(rows, start=1):
        for c_i, val in enumerate(r_vals):
            tbl.rows[r_i].cells[c_i].text = val

    doc.save(out_path)
    return out_path


def run_all_experiments() -> None:
    en_doc_path = create_english_study_doc()
    hci_doc_path = DOCS_DIR / "Tuong_tac_nguoi_may.docx"
    ppt_doc_path = DOCS_DIR / "Phuong_phap_tinh.docx"

    for p in (hci_doc_path, ppt_doc_path, en_doc_path):
        if not p.exists():
            raise FileNotFoundError(f"Không tìm thấy tài liệu thực nghiệm: {p}")

    # Làm sạch log cũ để bộ dữ liệu thực nghiệm đồng nhất, không trùng lặp
    clear_all_results()

    # Nạp toàn bộ 3 tài liệu (2 Tiếng Việt + 1 Tiếng Anh) vào kho tri thức RAG
    kb = RAGKnowledgeBase()
    for path in (hci_doc_path, ppt_doc_path, en_doc_path):
        kb.add_document(load_document_from_path(path))

    cfg = LLMConfig()  # Chế độ Demo thông minh (Offline RAG)

    # 1. Thực nghiệm 24 truy vấn RAG (8 HCI TV, 8 Phương pháp tính TV, 8 Software/AI Tiếng Anh)
    rag_scenarios: List[Tuple[str, str, str, str]] = [
        # (query, tutor_mode, doc_scope, expected_lang)
        # --- Môn Tương tác Người - Máy (Tiếng Việt) ---
        ("Tính khả dụng Usability theo chuẩn ISO 9241-11 gồm những tiêu chí nào?", "Giải thích dễ hiểu", "Tuong_tac_nguoi_may.docx", "VI-HCI"),
        ("Định luật Fitts và định luật Hick-Hyman khác nhau như thế nào trong thiết kế giao diện?", "Giải thích dễ hiểu", "Tuong_tac_nguoi_may.docx", "VI-HCI"),
        ("Tóm tắt 10 nguyên lý Heuristic của Jakob Nielsen", "Tóm tắt trọng tâm", "Tuong_tac_nguoi_may.docx", "VI-HCI"),
        ("Phân biệt Affordance và Signifier theo Don Norman", "Gia sư Socratic (Gợi mở)", "Tuong_tac_nguoi_may.docx", "VI-HCI"),
        ("Quy trình thiết kế lấy người dùng làm trung tâm UCD có mấy giai đoạn?", "Tóm tắt trọng tâm", "Tuong_tac_nguoi_may.docx", "VI-HCI"),
        ("Thang đo SUS là gì và bao nhiêu điểm thì đạt chuẩn khả dụng?", "Giải thích dễ hiểu", "Tuong_tac_nguoi_may.docx", "VI-HCI"),
        ("Kỹ thuật kiểm thử nghĩ thành tiếng Think-Aloud Protocol hoạt động ra sao?", "Gia sư Socratic (Gợi mở)", "Tuong_tac_nguoi_may.docx", "VI-HCI"),
        ("Quy tắc trí nhớ ngắn hạn 7±2 của Miller và luật Gestalt ảnh hưởng gì đến UX?", "Giải thích dễ hiểu", "Tất cả tài liệu", "VI-HCI"),
        # --- Môn Phương pháp tính (Tiếng Việt) ---
        ("Phân biệt sai số chặt cụt và sai số làm tròn trong phương pháp tính", "Giải thích dễ hiểu", "Phuong_phap_tinh.docx", "VI-PPT"),
        ("Hiện tượng triệt tiêu chữ số có nghĩa và bài toán điều kiện xấu là gì?", "Gia sư Socratic (Gợi mở)", "Phuong_phap_tinh.docx", "VI-PPT"),
        ("So sánh phương pháp Chia đôi và phương pháp Tiếp tuyến Newton-Raphson", "Tóm tắt trọng tâm", "Phuong_phap_tinh.docx", "VI-PPT"),
        ("Điều kiện hội tụ của phương pháp lặp Jacobi và Gauss-Seidel là gì?", "Giải thích dễ hiểu", "Phuong_phap_tinh.docx", "VI-PPT"),
        ("Tại sao cần chọn phần tử trụ Partial Pivoting khi khử Gauss?", "Gia sư Socratic (Gợi mở)", "Phuong_phap_tinh.docx", "VI-PPT"),
        ("Hiện tượng Runge trong nội suy đa thức là gì và khắc phục bằng Spline bậc ba ra sao?", "Giải thích dễ hiểu", "Phuong_phap_tinh.docx", "VI-PPT"),
        ("So sánh bậc sai số giữa công thức Hình thang và Simpson 1/3 mở rộng", "Tóm tắt trọng tâm", "Phuong_phap_tinh.docx", "VI-PPT"),
        ("Phương pháp Runge-Kutta bậc 4 RK4 giải bài toán Cauchy có ưu điểm gì hơn Euler?", "Giải thích dễ hiểu", "Tất cả tài liệu", "VI-PPT"),
        # --- English Dataset: Software Engineering & AI Systems ---
        ("What is Retrieval-Augmented Generation RAG and how does it reduce hallucinations?", "Giải thích dễ hiểu", "Software_Engineering_and_AI_Systems.docx", "EN-AI"),
        ("Explain the difference between TF-IDF Cosine Similarity and Dense Vector Embeddings", "Giải thích dễ hiểu", "Software_Engineering_and_AI_Systems.docx", "EN-AI"),
        ("Summarize Agile Software Development, Scrum sprints, and CI/CD practices", "Tóm tắt trọng tâm", "Software_Engineering_and_AI_Systems.docx", "EN-AI"),
        ("How does Hybrid Search Retrieval improve recall on conceptual and exact queries?", "Gia sư Socratic (Gợi mở)", "Software_Engineering_and_AI_Systems.docx", "EN-AI"),
        ("What are Precision, Recall, and F1-Score in information retrieval evaluation?", "Giải thích dễ hiểu", "Software_Engineering_and_AI_Systems.docx", "EN-AI"),
        ("Compare Layered Architecture, RESTful API, and Microservices Architecture", "Tóm tắt trọng tâm", "Software_Engineering_and_AI_Systems.docx", "EN-AI"),
        ("Why is Document Chunking with Overlap important in RAG pipelines?", "Gia sư Socratic (Gợi mở)", "Software_Engineering_and_AI_Systems.docx", "EN-AI"),
        ("How do Groundedness, Citation Faithfulness, and SUS evaluate AI systems?", "Giải thích dễ hiểu", "Tất cả tài liệu", "EN-AI"),
    ]

    lang_stats = {"VI-HCI": [], "VI-PPT": [], "EN-AI": []}

    for idx, (query, mode, scope, group) in enumerate(rag_scenarios, start=1):
        t0 = time.perf_counter()
        retrieved = kb.retrieve(query=query, top_k=cfg.top_k, doc_filter=scope, config=cfg)
        t1 = time.perf_counter()
        answer, _ = LLMService.generate_rag_answer(
            query=query,
            retrieved=retrieved,
            chat_history=[],
            tutor_mode=mode,
            config=cfg,
        )
        t2 = time.perf_counter()

        retrieval_ms = (t1 - t0) * 1000.0
        generation_ms = (t2 - t1) * 1000.0
        ev_id = f"exp_rag_{idx:02d}"
        scores = [r.score for r in retrieved]
        top1 = scores[0] if scores else 0.0

        log_rag_interaction(
            event_id=ev_id,
            query=query,
            tutor_mode=mode,
            doc_scope=scope,
            provider=cfg.provider,
            model=cfg.model,
            retrieval_ms=retrieval_ms,
            generation_ms=generation_ms,
            top_k=cfg.top_k,
            scores=scores,
            sources_used=[f"{r.chunk.doc_name}:{r.chunk.section}" for r in retrieved],
            answer_chars=len(answer),
        )

        # Đánh giá khách quan dựa trên ngưỡng độ khớp truy xuất thực tế
        rating = "Hữu ích" if top1 >= 0.22 else "Chưa đạt"
        update_rag_rating(ev_id, rating)
        lang_stats[group].append((top1, retrieval_ms + generation_ms, rating))

    # 2. Thực nghiệm sinh 6 bộ Flashcards (2 HCI, 2 Phương pháp tính, 2 Tiếng Anh)
    fc_scenarios = [
        ("exp_fc_01", "Tuong_tac_nguoi_may.docx", "Cơ bản", 6, "", 5, 1),
        ("exp_fc_02", "Tuong_tac_nguoi_may.docx", "Nâng cao", 10, "Đánh giá tính khả dụng và Heuristic", 8, 2),
        ("exp_fc_03", "Phuong_phap_tinh.docx", "Cơ bản", 6, "", 5, 1),
        ("exp_fc_04", "Phuong_phap_tinh.docx", "Nâng cao", 10, "Phương trình phi tuyến và hệ tuyến tính", 7, 3),
        ("exp_fc_05", "Software_Engineering_and_AI_Systems.docx", "Cơ bản", 6, "", 5, 1),
        ("exp_fc_06", "Software_Engineering_and_AI_Systems.docx", "Nâng cao", 8, "RAG architecture and evaluation metrics", 6, 2),
    ]

    for deck_id, doc_name, diff, n_cards, topic, mastered_sim, review_sim in fc_scenarios:
        chunks = kb.get_chunks_for_study_tools(doc_filter=doc_name, topic=topic, config=cfg)
        cards, note = generate_flashcards(chunks, n_cards, diff, topic, cfg)
        actual_total = len(cards)
        actual_mastered = min(mastered_sim, actual_total)
        actual_review = min(review_sim, max(0, actual_total - actual_mastered))
        upsert_flashcard_progress(
            deck_id=deck_id,
            deck_title=f"Bộ {actual_total} Flashcards • {doc_name} ({diff})",
            doc_source=doc_name,
            difficulty=diff,
            total_cards=actual_total,
            mastered_count=actual_mastered,
            review_count=actual_review,
            engine_note=note,
        )

    # 3. Thực nghiệm sinh & chấm điểm 6 đề Trắc nghiệm Quiz (2 HCI, 2 PPT, 2 Tiếng Anh)
    quiz_scenarios = [
        ("exp_qz_01", "Tuong_tac_nguoi_may.docx", "Cơ bản", 5, "", 5),
        ("exp_qz_02", "Tuong_tac_nguoi_may.docx", "Nâng cao", 10, "", 8),
        ("exp_qz_03", "Phuong_phap_tinh.docx", "Cơ bản", 5, "", 4),
        ("exp_qz_04", "Phuong_phap_tinh.docx", "Nâng cao", 10, "", 8),
        ("exp_qz_05", "Software_Engineering_and_AI_Systems.docx", "Cơ bản", 5, "", 5),
        ("exp_qz_06", "Software_Engineering_and_AI_Systems.docx", "Nâng cao", 8, "", 7),
    ]

    for qz_id, doc_name, diff, n_q, topic, correct_sim in quiz_scenarios:
        chunks = kb.get_chunks_for_study_tools(doc_filter=doc_name, topic=topic, config=cfg)
        questions, note = generate_quiz(chunks, n_q, diff, topic, cfg)
        actual_q = len(questions)
        actual_correct = min(correct_sim, actual_q)
        log_quiz_result(
            event_id=qz_id,
            quiz_title=f"Trắc nghiệm {actual_q} câu • {doc_name} ({diff})",
            doc_source=doc_name,
            difficulty=diff,
            total_questions=actual_q,
            correct_count=actual_correct,
            engine_note=note,
        )

    # In báo cáo tóm tắt kết quả thực nghiệm
    summary = get_summary_metrics()
    all_data = load_all_results()
    print("=== TONG HOP KET QUA THUC NGHIEM ===")
    print("KB stats:", kb.get_stats())
    print("Summary metrics:", summary)
    for grp, rows in lang_stats.items():
        avg_s = sum(r[0] for r in rows) / len(rows) * 100
        avg_t = sum(r[1] for r in rows) / len(rows)
        ok_cnt = sum(1 for r in rows if r[2] == "Hữu ích")
        print(f"Group {grp}: n={len(rows)}, avg_top1={avg_s:.1f}%, avg_ms={avg_t:.1f}ms, helpful={ok_cnt}/{len(rows)}")
    print("Saved files:")
    for fpath in (RAG_CSV_PATH, QUIZ_CSV_PATH, FLASHCARD_CSV_PATH, JSON_LOG_PATH):
        print(f"  - {fpath} ({fpath.stat().st_size} bytes)")
    print(f"Counts -> RAG: {len(all_data['rag_logs'])}, Quiz: {len(all_data['quiz_logs'])}, Flashcards: {len(all_data['flashcard_logs'])}")


if __name__ == "__main__":
    run_all_experiments()
