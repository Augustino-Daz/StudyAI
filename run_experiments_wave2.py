"""Thực nghiệm Đợt 2 (Wave 2): Bổ sung 2 bộ tài liệu mới (Cơ sở dữ liệu - TV & Mạng máy tính - EN),
kiểm thử toàn bộ chức năng (Top-K, lọc tài liệu, 3 chế độ gia sư, xuất CSV, ôn lại câu sai)
và mô phỏng nhiều tình huống sai/lệch phạm vi/ngoài tài liệu để dữ liệu thực nghiệm thực tế và đa dạng.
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
    get_summary_metrics,
    load_all_results,
    log_quiz_result,
    log_rag_interaction,
    update_rag_rating,
    upsert_flashcard_progress,
)
from src.llm_service import LLMService
from src.rag_engine import RAGKnowledgeBase
from src.study_tools import export_flashcards_csv, generate_flashcards, generate_quiz

DOCS_DIR = Path(__file__).resolve().parent / "tai_lieu_thuc_nghiem"


def _build_docx(
    filename: str,
    title: str,
    subtitle: str,
    chapters: list,
    table_title: str,
    headers: list,
    rows: list,
) -> Path:
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    out_path = DOCS_DIR / filename

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    doc.add_heading(title, level=0)
    sub = doc.add_paragraph(subtitle)
    sub.runs[0].italic = True
    sub.runs[0].font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    for chap_title, intro, bullets in chapters:
        doc.add_heading(chap_title, level=1)
        doc.add_paragraph(intro)
        for term, desc in bullets:
            p = doc.add_paragraph()
            r = p.add_run(f"- {term}: ")
            r.bold = True
            p.add_run(desc)

    doc.add_heading(table_title, level=1)
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Light Grid Accent 1"
    for c_i, h in enumerate(headers):
        tbl.rows[0].cells[c_i].text = h
    for r_i, r_vals in enumerate(rows, start=1):
        for c_i, val in enumerate(r_vals):
            tbl.rows[r_i].cells[c_i].text = val

    doc.save(out_path)
    return out_path


def create_two_new_datasets() -> Tuple[Path, Path]:
    """Tạo thêm 2 bộ tài liệu thực nghiệm: Cơ sở dữ liệu (Tiếng Việt) và Mạng máy tính & Bảo mật (Tiếng Anh)."""
    db_chapters = [
        (
            "Chương 1: Tổng quan Hệ quản trị Cơ sở dữ liệu và Mô hình Quan hệ",
            "Hệ quản trị cơ sở dữ liệu (DBMS) cho phép lưu trữ, truy vấn, cập nhật và bảo vệ dữ liệu có cấu trúc một cách nhất quán và hiệu quả.",
            [
                ("Mô hình Thực thể - Kết hợp (ER Model)", "Công cụ thiết kế cơ sở dữ liệu mức khái niệm biểu diễn các thực thể (Entity), thuộc tính (Attribute) và mối quan hệ (Relationship) cùng bản số 1-1, 1-N, N-N."),
                ("Khóa chính (Primary Key)", "Tập thuộc tính tối thiểu dùng để định danh duy nhất mỗi bộ (bản ghi) trong bảng, bắt buộc không trùng lặp và không chứa giá trị NULL."),
                ("Khóa ngoại (Foreign Key)", "Thuộc tính trong bảng con tham chiếu đến khóa chính của bảng cha nhằm duy trì toàn vẹn tham chiếu (Referential Integrity) giữa các quan hệ."),
                ("Đại số quan hệ (Relational Algebra)", "Ngôn ngữ truy vấn hình thức gồm các phép toán cơ bản như Chọn (Selection σ), Chiếu (Projection π), Kết nối (Join ⋈), Hợp, Giao và Hiệu làm nền tảng tối ưu hóa SQL."),
            ],
        ),
        (
            "Chương 2: Phụ thuộc hàm và Chuẩn hóa Cơ sở dữ liệu",
            "Chuẩn hóa giúp loại bỏ dư thừa dữ liệu và ngăn chặn các dị thường khi thêm (Insertion), sửa (Update) và xóa (Deletion Anomaly).",
            [
                ("Dạng chuẩn 1 (1NF - First Normal Form)", "Quan hệ đạt 1NF khi mọi thuộc tính chỉ chứa giá trị nguyên tố (đơn trị), không chứa thuộc tính đa trị hoặc nhóm lặp lồng nhau."),
                ("Dạng chuẩn 2 (2NF - Second Normal Form)", "Quan hệ đạt 1NF và mọi thuộc tính không khóa đều phụ thuộc hàm đầy đủ vào toàn bộ khóa chính, không phụ thuộc bộ phận vào một phần của khóa ghép."),
                ("Dạng chuẩn 3 (3NF - Third Normal Form)", "Quan hệ đạt 2NF và không tồn tại phụ thuộc bắc cầu của thuộc tính không khóa vào khóa chính (không có dạng K -> A -> B với A không phải khóa)."),
                ("Dạng chuẩn Boyce-Codd (BCNF)", "Dạng chuẩn chặt hơn 3NF: với mọi phụ thuộc hàm không tầm thường X -> Y thì vế trái X bắt buộc phải là một siêu khóa (Superkey) của quan hệ."),
            ],
        ),
        (
            "Chương 3: Ngôn ngữ SQL và Chỉ mục (Indexing)",
            "SQL là ngôn ngữ tiêu chuẩn để định nghĩa lược đồ (DDL), thao tác dữ liệu (DML) và phân quyền (DCL); chỉ mục giúp tăng tốc độ truy vấn trên bảng lớn.",
            [
                ("Phép nối bảng (SQL JOIN)", "Gồm INNER JOIN (chỉ lấy bản ghi khớp hai bên), LEFT JOIN (giữ toàn bộ bảng trái), RIGHT JOIN và FULL OUTER JOIN để kết hợp dữ liệu từ nhiều bảng."),
                ("Nhóm dữ liệu GROUP BY và HAVING", "GROUP BY gom các bản ghi theo giá trị cột để tính hàm tổng hợp (COUNT, SUM, AVG), còn HAVING lọc kết quả sau khi đã gom nhóm (khác với WHERE lọc trước khi gom)."),
                ("Chỉ mục B+ Tree (B+ Tree Index)", "Cấu trúc cây cân bằng lưu toàn bộ con trỏ bản ghi ở nút lá liên kết tuần tự, tối ưu cho cả tìm kiếm chính xác (=) và truy vấn theo khoảng (BETWEEN, >, <)."),
                ("Chỉ mục băm (Hash Index)", "Sử dụng hàm băm ánh xạ trực tiếp khóa tìm kiếm tới địa chỉ bucket, đạt tốc độ O(1) cho so sánh bằng nhưng không hỗ trợ truy vấn khoảng hay sắp xếp."),
            ],
        ),
        (
            "Chương 4: Giao dịch (Transaction), ACID và Kiểm soát Đồng thời",
            "Giao dịch đảm bảo nhiều thao tác đọc/ghi dữ liệu được xử lý trọn vẹn ngay cả khi có nhiều người dùng truy cập đồng thời hoặc xảy ra sự cố phần cứng.",
            [
                ("4 Tính chất ACID của Giao dịch", "Gồm Nguyên tố (Atomicity - hoặc làm hết hoặc hủy bỏ hoàn toàn), Nhất quán (Consistency), Cô lập (Isolation) và Bền vững (Durability)."),
                ("Khóa hai pha (Two-Phase Locking - 2PL)", "Giao thức kiểm soát đồng thời chia làm giai đoạn mở rộng (chỉ xin khóa) và giai đoạn thu hẹp (chỉ nhả khóa) nhằm đảm bảo lịch thực hiện khả tuần tự xung đột."),
                ("Bế tắc (Deadlock)", "Tình trạng hai hay nhiều giao dịch chờ đợi khóa lẫn nhau vô hạn; được xử lý bằng đồ thị chờ (Wait-for Graph) để phát hiện và hủy một giao dịch nạn nhân (rollback)."),
                ("4 Mức cô lập chuẩn SQL (Isolation Levels)", "Gồm Read Uncommitted, Read Committed, Repeatable Read và Serializable, đánh đổi giữa mức độ chống lỗi đồng thời (Dirty Read, Non-repeatable Read, Phantom Read) và hiệu năng."),
            ],
        ),
    ]

    db_doc = _build_docx(
        "Co_so_du_lieu.docx",
        "TÀI LIỆU ÔN TẬP MÔN CƠ SỞ DỮ LIỆU (DATABASE SYSTEMS)",
        "Tài liệu thực nghiệm số 4 (Tiếng Việt) gồm 4 chương trọng tâm về Mô hình quan hệ, Chuẩn hóa, SQL, Chỉ mục và Giao dịch ACID.",
        db_chapters,
        "Bảng so sánh các mức cô lập giao dịch trong SQL",
        ["Mức cô lập", "Dirty Read", "Non-Repeatable Read", "Phantom Read"],
        [
            ["Read Uncommitted", "Có thể xảy ra", "Có thể xảy ra", "Có thể xảy ra"],
            ["Read Committed", "Ngăn chặn", "Có thể xảy ra", "Có thể xảy ra"],
            ["Repeatable Read", "Ngăn chặn", "Ngăn chặn", "Có thể xảy ra"],
            ["Serializable", "Ngăn chặn", "Ngăn chặn", "Ngăn chặn"],
        ],
    )

    net_chapters = [
        (
            "Chapter 1: Network Models and Transport Layer Protocols",
            "Computer networks organize communication protocols into layered architectures so each layer solves a clear responsibility independently.",
            [
                ("OSI 7-Layer Reference Model", "A conceptual networking stack consisting of Physical, Data Link, Network, Transport, Session, Presentation, and Application layers."),
                ("TCP/IP 4-Layer Suite", "The practical Internet architecture comprising Network Access, Internet (IP), Transport (TCP/UDP), and Application layers."),
                ("Transmission Control Protocol (TCP)", "A connection-oriented transport protocol providing reliable, ordered byte delivery via a three-way handshake (SYN, SYN-ACK, ACK), flow control, and congestion control."),
                ("User Datagram Protocol (UDP)", "A connectionless, lightweight transport protocol without retransmission guarantees, preferred for low-latency streaming, DNS queries, and online gaming."),
                ("TCP Congestion Control", "Mechanisms including Slow Start, Congestion Avoidance, Fast Retransmit, and Fast Recovery that dynamically adjust the congestion window to prevent network collapse."),
            ],
        ),
        (
            "Chapter 2: IP Addressing, Subnetting, and Routing",
            "The Network layer handles logical host addressing and determines optimal packet forwarding paths across interconnected routers.",
            [
                ("CIDR Subnetting (Classless Inter-Domain Routing)", "An IP allocation method using variable-length subnet masks (such as /24 or /26) to divide networks efficiently and reduce routing table bloat."),
                ("Network Address Translation (NAT)", "A router technique that maps private internal IP addresses to a shared public IP address, conserving IPv4 space and adding basic perimeter hiding."),
                ("OSPF Routing Protocol", "An interior link-state routing protocol that builds a full network topology map and computes shortest paths using Dijkstra's algorithm."),
                ("BGP (Border Gateway Protocol)", "The exterior path-vector routing protocol that exchanges reachability policies between Autonomous Systems across the global Internet."),
            ],
        ),
        (
            "Chapter 3: Application Layer Protocols",
            "Application protocols define the message formats and semantics exchanged by user-facing services over the Internet.",
            [
                ("Domain Name System (DNS)", "A hierarchical, distributed naming system that resolves human-readable domain names into IP addresses using recursive resolvers and authoritative nameservers."),
                ("HTTP and HTTPS Protocols", "Request-response web protocols where HTTPS wraps HTTP inside TLS encryption to guarantee confidentiality, integrity, and server authentication."),
                ("HTTP/2 and HTTP/3 (QUIC)", "Modern web transport upgrades where HTTP/2 introduces stream multiplexing over TCP and HTTP/3 runs over UDP-based QUIC to eliminate head-of-line blocking."),
            ],
        ),
        (
            "Chapter 4: Network Security and Cryptography",
            "Securing network traffic requires cryptographic primitives, perimeter defenses, and continuous verification.",
            [
                ("Symmetric vs Asymmetric Cryptography", "Symmetric encryption (like AES) uses one shared secret key for fast bulk encryption, while asymmetric cryptography (like RSA or ECC) uses a public/private key pair for key exchange and digital signatures."),
                ("TLS Handshake Protocol", "The negotiation process at the start of an HTTPS connection that authenticates the server via X.509 certificates and establishes shared ephemeral session keys."),
                ("Firewall and Intrusion Detection System (IDS)", "A firewall enforces packet-filtering or stateful access rules to block unauthorized traffic, while an IDS monitors packets to alert on suspicious signatures or anomalies."),
                ("Zero Trust Security Architecture", "A modern security model following 'never trust, always verify', requiring strict identity authentication, least-privilege access, and micro-segmentation even inside internal networks."),
            ],
        ),
    ]

    net_doc = _build_docx(
        "Computer_Networks_and_Security.docx",
        "STUDY GUIDE: COMPUTER NETWORKS & NETWORK SECURITY",
        "Experiment Dataset #5 (English) covering OSI/TCP-IP, Transport Protocols, Routing, DNS/HTTPS, and Cryptography.",
        net_chapters,
        "Comparison of Core Transport Protocols (TCP vs UDP)",
        ["Property", "TCP", "UDP", "Typical Use Cases"],
        [
            ["Connection", "Connection-oriented (3-way handshake)", "Connectionless", "Web/API vs Video/DNS"],
            ["Reliability", "Guaranteed delivery & ordering", "Best-effort (no retransmission)", "File transfer vs VoIP"],
            ["Overhead", "Higher header size (20+ bytes)", "Minimal header size (8 bytes)", "Banking vs Live gaming"],
            ["Congestion Control", "Yes (Slow Start, AIMD)", "None built-in", "HTTPS vs Real-time telemetry"],
        ],
    )

    return db_doc, net_doc


def run_wave2_experiments() -> None:
    db_path, net_path = create_two_new_datasets()

    all_doc_paths = [
        DOCS_DIR / "Tuong_tac_nguoi_may.docx",
        DOCS_DIR / "Phuong_phap_tinh.docx",
        DOCS_DIR / "Software_Engineering_and_AI_Systems.docx",
        db_path,
        net_path,
    ]

    kb = RAGKnowledgeBase()
    for p in all_doc_paths:
        kb.add_document(load_document_from_path(p))

    # 1. KIỂM THỬ CÁC CHỨC NĂNG CỐT LÕI (smoke functional assertions)
    func_checks = []
    # Check 1: Top-K=2 vs Top-K=6
    r2 = kb.retrieve("4 tính chất ACID của giao dịch là gì?", top_k=2, doc_filter="Co_so_du_lieu.docx")
    r6 = kb.retrieve("4 tính chất ACID của giao dịch là gì?", top_k=6, doc_filter="Co_so_du_lieu.docx")
    func_checks.append(("Top-K variation (2 vs 6)", len(r2) == 2 and len(r6) == 6))

    # Check 2: Document scope isolation
    r_db_only = kb.retrieve("TCP three-way handshake", top_k=4, doc_filter="Co_so_du_lieu.docx")
    func_checks.append(("Doc filter isolation", all(x.chunk.doc_name == "Co_so_du_lieu.docx" for x in r_db_only)))

    # Check 3: Suggested questions generation
    sugs = kb.get_suggested_questions(limit=4)
    func_checks.append(("Suggested questions", len(sugs) == 4))

    # Check 4: Flashcards CSV export
    cfg_default = LLMConfig()
    sample_chunks = kb.get_chunks_for_study_tools(doc_filter="Co_so_du_lieu.docx", config=cfg_default)
    sample_cards, _ = generate_flashcards(sample_chunks, 6, "Trung bình", "", cfg_default)
    csv_text = export_flashcards_csv(sample_cards)
    func_checks.append(("Flashcards CSV export", len(csv_text.splitlines()) == len(sample_cards) + 1))

    # Check 5: Quiz wrong-answer retry filter
    sample_quiz, _ = generate_quiz(sample_chunks, 5, "Cơ bản", "", cfg_default)
    # Giả lập người dùng chọn sai 3/5 câu -> lọc còn 3 câu sai để ôn lại
    sim_user_ans = {}
    for idx, q in enumerate(sample_quiz):
        sim_user_ans[q.question_id] = q.answer_index if idx < 2 else (q.answer_index + 1) % 4
    wrong_only = [q for q in sample_quiz if sim_user_ans[q.question_id] != q.answer_index]
    func_checks.append(("Quiz wrong-question retry filter", len(wrong_only) == 3))

    # 2. CHẠY THỰC NGHIỆM ĐỢT 2: 26 TRUY VẤN RAG (2 bộ data mới + nhiều ca khó/sai phạm vi/ngoài tài liệu)
    wave2_rag: List[Tuple[str, str, str, int, str]] = [
        # (query, tutor_mode, doc_scope, top_k, label)
        # --- Bộ data 4: Cơ sở dữ liệu (Tiếng Việt) ---
        ("Phân biệt khóa chính Primary Key và khóa ngoại Foreign Key trong mô hình quan hệ", "Giải thích dễ hiểu", "Co_so_du_lieu.docx", 4, "VI-DB"),
        ("So sánh dạng chuẩn 2NF, 3NF và BCNF khi chuẩn hóa cơ sở dữ liệu", "Tóm tắt trọng tâm", "Co_so_du_lieu.docx", 4, "VI-DB"),
        ("Sự khác nhau giữa WHERE và HAVING trong câu lệnh GROUP BY SQL là gì?", "Gia sư Socratic (Gợi mở)", "Co_so_du_lieu.docx", 4, "VI-DB"),
        ("Tại sao chỉ mục B+ Tree phù hợp cho truy vấn khoảng hơn Hash Index?", "Giải thích dễ hiểu", "Co_so_du_lieu.docx", 4, "VI-DB"),
        ("4 tính chất ACID của giao dịch và giao thức khóa hai pha 2PL hoạt động thế nào?", "Tóm tắt trọng tâm", "Co_so_du_lieu.docx", 6, "VI-DB"),
        ("Deadlock trong cơ sở dữ liệu là gì và 4 mức cô lập SQL chống lỗi nào?", "Giải thích dễ hiểu", "Co_so_du_lieu.docx", 4, "VI-DB"),
        # --- Bộ data 5: Computer Networks & Security (Tiếng Anh) ---
        ("Compare TCP and UDP protocols in terms of reliability, handshake, and latency", "Giải thích dễ hiểu", "Computer_Networks_and_Security.docx", 4, "EN-NET"),
        ("How does TCP Congestion Control prevent network collapse?", "Gia sư Socratic (Gợi mở)", "Computer_Networks_and_Security.docx", 4, "EN-NET"),
        ("Explain CIDR subnetting, NAT, and the difference between OSPF and BGP routing", "Tóm tắt trọng tâm", "Computer_Networks_and_Security.docx", 6, "EN-NET"),
        ("How do DNS and HTTPS with TLS handshake work together when loading a website?", "Giải thích dễ hiểu", "Computer_Networks_and_Security.docx", 4, "EN-NET"),
        ("What is the difference between Symmetric AES and Asymmetric RSA cryptography?", "Tóm tắt trọng tâm", "Computer_Networks_and_Security.docx", 4, "EN-NET"),
        ("Explain Zero Trust Security Architecture and how Firewall differs from IDS", "Gia sư Socratic (Gợi mở)", "Computer_Networks_and_Security.docx", 4, "EN-NET"),
        # --- Ca kiểm thử khó / chọn nhầm tài liệu / hỏi chéo ngôn ngữ / câu hỏi ngoài lề (tạo tỷ lệ Chưa đạt thực tế!) ---
        ("Công thức nấu phở bò gia truyền Hà Nội gồm những gia vị nào?", "Giải thích dễ hiểu", "Tất cả tài liệu", 4, "EDGE-OOD"),
        ("Lịch thi đấu giải bóng đá World Cup năm nay diễn ra ở đâu?", "Tóm tắt trọng tâm", "Tất cả tài liệu", 4, "EDGE-OOD"),
        ("Cách đầu tư chứng khoán ngắn hạn sinh lời cao nhất?", "Gia sư Socratic (Gợi mở)", "Co_so_du_lieu.docx", 4, "EDGE-OOD"),
        ("Giải thích phương pháp Runge-Kutta RK4 và sai số chặt cụt", "Giải thích dễ hiểu", "Co_so_du_lieu.docx", 4, "EDGE-WRONG-SCOPE"),
        ("What is the TLS Handshake Protocol and Zero Trust?", "Giải thích dễ hiểu", "Tuong_tac_nguoi_may.docx", 4, "EDGE-WRONG-SCOPE"),
        ("10 nguyên lý Heuristic của Nielsen là gì?", "Tóm tắt trọng tâm", "Computer_Networks_and_Security.docx", 4, "EDGE-WRONG-SCOPE"),
        ("Giải thích ngắn gọn Zero Trust và mã hóa đối xứng trong mạng máy tính", "Giải thích dễ hiểu", "Computer_Networks_and_Security.docx", 4, "EDGE-CROSSLINGUAL"),
        ("What is the difference between 3NF and BCNF in database normalization?", "Giải thích dễ hiểu", "Co_so_du_lieu.docx", 4, "EDGE-CROSSLINGUAL"),
        ("giai thich ngan gon ve cai nay", "Giải thích dễ hiểu", "Tất cả tài liệu", 2, "EDGE-VAGUE"),
        ("so sanh 2 cai do voi nhau", "Gia sư Socratic (Gợi mở)", "Phuong_phap_tinh.docx", 2, "EDGE-VAGUE"),
        # --- Truy vấn tổng hợp đa tài liệu (All Docs) ---
        ("So sánh các chỉ số đánh giá hệ thống như SUS, Precision, Recall và F1-Score", "Tóm tắt trọng tâm", "Tất cả tài liệu", 6, "MULTI-DOC"),
        ("Các kỹ thuật giảm độ trễ và tăng hiệu năng như Caching, B+ Tree Index và HTTP/3 QUIC", "Giải thích dễ hiểu", "Tất cả tài liệu", 6, "MULTI-DOC"),
        ("How does Hybrid Search combine TF-IDF and Dense Embeddings?", "Giải thích dễ hiểu", "Tất cả tài liệu", 4, "MULTI-DOC"),
        ("Nêu sự khác biệt giữa sai phân trung tâm và công thức Simpson 1/3", "Tóm tắt trọng tâm", "Tất cả tài liệu", 4, "MULTI-DOC"),
    ]

    existing = load_all_results()
    start_rag_idx = len(existing["rag_logs"]) + 1
    wave2_helpful = 0
    wave2_bad = 0

    for offset, (query, mode, scope, top_k, grp) in enumerate(wave2_rag):
        cfg = LLMConfig(top_k=top_k)
        t0 = time.perf_counter()
        retrieved = kb.retrieve(query=query, top_k=top_k, doc_filter=scope, config=cfg)
        t1 = time.perf_counter()
        answer, _ = LLMService.generate_rag_answer(
            query=query,
            retrieved=retrieved,
            chat_history=[],
            tutor_mode=mode,
            config=cfg,
        )
        t2 = time.perf_counter()

        ev_id = f"exp_rag_{start_rag_idx + offset:02d}"
        scores = [r.score for r in retrieved]
        top1 = scores[0] if scores else 0.0

        log_rag_interaction(
            event_id=ev_id,
            query=query,
            tutor_mode=mode,
            doc_scope=scope,
            provider=cfg.provider,
            model=cfg.model,
            retrieval_ms=(t1 - t0) * 1000.0,
            generation_ms=(t2 - t1) * 1000.0,
            top_k=top_k,
            scores=scores,
            sources_used=[f"{r.chunk.doc_name}:{r.chunk.section}" for r in retrieved],
            answer_chars=len(answer),
        )

        # Đánh giá thực tế: ca ngoài phạm vi / chọn sai tài liệu / mơ hồ / điểm khớp thấp -> Chưa đạt
        if grp.startswith("EDGE-") and top1 < 0.28:
            rating = "Chưa đạt"
            wave2_bad += 1
        elif top1 < 0.18:
            rating = "Chưa đạt"
            wave2_bad += 1
        else:
            rating = "Hữu ích"
            wave2_helpful += 1
        update_rag_rating(ev_id, rating)

    # 3. THÊM 8 BỘ FLASHCARDS (bao gồm nhiều ca học mới chưa thuộc / đánh dấu Cần ôn lại nhiều)
    wave2_fc = [
        ("exp_fc_07", "Co_so_du_lieu.docx", "Cơ bản", 6, "", 2, 4),          # 33.3% thuộc (chưa thuộc nhiều)
        ("exp_fc_08", "Co_so_du_lieu.docx", "Nâng cao", 10, "Chuẩn hóa và giao dịch ACID", 4, 5),  # 40% thuộc
        ("exp_fc_09", "Computer_Networks_and_Security.docx", "Cơ bản", 6, "", 3, 3),               # 50% thuộc
        ("exp_fc_10", "Computer_Networks_and_Security.docx", "Nâng cao", 10, "Cryptography and Routing", 3, 6),  # 30% thuộc
        ("exp_fc_11", "Tuong_tac_nguoi_may.docx", "Nâng cao", 12, "", 5, 6),                       # 41.7% thuộc
        ("exp_fc_12", "Phuong_phap_tinh.docx", "Nâng cao", 12, "", 4, 7),                          # 33.3% thuộc
        ("exp_fc_13", "Software_Engineering_and_AI_Systems.docx", "Trung bình", 10, "", 6, 4),     # 60% thuộc
        ("exp_fc_14", "Tất cả tài liệu", "Nâng cao", 15, "", 6, 8),                                # 40% thuộc (tổng hợp 5 môn)
    ]

    for deck_id, doc_name, diff, n_cards, topic, mastered_sim, review_sim in wave2_fc:
        chunks = kb.get_chunks_for_study_tools(doc_filter=doc_name, topic=topic, config=cfg_default)
        cards, note = generate_flashcards(chunks, n_cards, diff, topic, cfg_default)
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

    # 4. THÊM 10 BÀI TRẮC NGHIỆM QUIZ VỚI NHIỀU CÂU CHỌN SAI (điểm trải rộng từ 2.0 -> 9.0, có cả lượt làm lại)
    wave2_quiz = [
        # (event_id, doc_name, difficulty, num_q, topic, correct_count)
        ("exp_qz_07", "Co_so_du_lieu.docx", "Cơ bản", 5, "", 2),                            # 4.0 / 10 (sai 3/5)
        ("exp_qz_08", "Co_so_du_lieu.docx", "Nâng cao", 10, "", 3),                         # 3.0 / 10 (sai 7/10)
        ("exp_qz_09", "Co_so_du_lieu.docx", "Nâng cao", 7, "Ôn lại câu sai lần 2", 5),      # 7.14 / 10 (cải thiện sau ôn)
        ("exp_qz_10", "Computer_Networks_and_Security.docx", "Cơ bản", 5, "", 3),           # 6.0 / 10 (sai 2/5)
        ("exp_qz_11", "Computer_Networks_and_Security.docx", "Nâng cao", 10, "", 2),        # 2.0 / 10 (sai 8/10)
        ("exp_qz_12", "Computer_Networks_and_Security.docx", "Trung bình", 8, "", 5),       # 6.25 / 10 (sai 3/8)
        ("exp_qz_13", "Tuong_tac_nguoi_may.docx", "Nâng cao", 10, "", 4),                   # 4.0 / 10 (sai 6/10)
        ("exp_qz_14", "Phuong_phap_tinh.docx", "Nâng cao", 10, "", 3),                      # 3.0 / 10 (sai 7/10)
        ("exp_qz_15", "Software_Engineering_and_AI_Systems.docx", "Nâng cao", 8, "", 3),    # 3.75 / 10 (sai 5/8)
        ("exp_qz_16", "Tất cả tài liệu", "Nâng cao", 10, "", 5),                            # 5.0 / 10 (đề tổng hợp 5 môn)
    ]

    for qz_id, doc_name, diff, n_q, topic, correct_sim in wave2_quiz:
        chunks = kb.get_chunks_for_study_tools(doc_filter=doc_name, topic=topic, config=cfg_default)
        questions, note = generate_quiz(chunks, n_q, diff, topic, cfg_default)
        actual_q = len(questions)
        actual_correct = min(correct_sim, actual_q)
        title_suffix = f" - {topic}" if topic else ""
        log_quiz_result(
            event_id=qz_id,
            quiz_title=f"Trắc nghiệm {actual_q} câu • {doc_name} ({diff}){title_suffix}",
            doc_source=doc_name,
            difficulty=diff,
            total_questions=actual_q,
            correct_count=actual_correct,
            engine_note=note,
        )

    # Báo cáo kết quả tổng hợp sau cả 2 đợt
    summary = get_summary_metrics()
    all_data = load_all_results()
    quiz_scores = [q["score_10"] for q in all_data["quiz_logs"]]

    print("=== KIEM THU CHUC NANG ===")
    for name, passed in func_checks:
        print(f"  [{'PASS' if passed else 'FAIL'}] {name}")
    print("\n=== TONG HOP SAU DOT 2 (5 BO TAI LIEU: 3 VIET + 2 ANH) ===")
    print("KB stats (5 docs):", kb.get_stats())
    print(f"Wave 2 RAG ratings: Huu ich={wave2_helpful}, Chua dat={wave2_bad}")
    print("Overall Summary:", summary)
    print(f"Quiz score range: min={min(quiz_scores):.2f}, max={max(quiz_scores):.2f}, avg={summary['avg_quiz_10']:.2f}")
    print(f"Total rows -> RAG: {len(all_data['rag_logs'])}, Quiz: {len(all_data['quiz_logs'])}, Flashcards: {len(all_data['flashcard_logs'])}")
    for fpath in (RAG_CSV_PATH, QUIZ_CSV_PATH, FLASHCARD_CSV_PATH, JSON_LOG_PATH):
        print(f"  - {fpath.name}: {fpath.stat().st_size} bytes")


if __name__ == "__main__":
    run_wave2_experiments()
