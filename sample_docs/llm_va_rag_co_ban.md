# Kiến thức nền tảng về LLM và Hệ thống RAG trong Giáo dục

## 1. Mô hình ngôn ngữ lớn (LLM) là gì?
**Mô hình ngôn ngữ lớn (Large Language Model - LLM)**: Là mô hình trí tuệ nhân tạo được huấn luyện trên kho dữ liệu văn bản khổng lồ dựa trên kiến trúc Transformer, có khả năng hiểu ngữ cảnh, tổng hợp thông tin, giải thích kiến thức và sinh ngôn ngữ tự nhiên giống con người.

**Ảo giác AI (Hallucination)**: Là hiện tượng LLM tạo ra câu trả lời nghe có vẻ rất thuyết phục nhưng thực tế lại sai sự thật hoặc không dựa trên nguồn tài liệu kiểm chứng nào.

**Cửa sổ ngữ cảnh (Context Window)**: Là giới hạn số lượng token (từ hoặc mảnh từ) tối đa mà mô hình LLM có thể đọc và xử lý trong một lần suy luận.

## 2. Kiến trúc RAG (Retrieval-Augmented Generation)
**RAG (Retrieval-Augmented Generation)**: Là kỹ thuật kết hợp giữa cơ chế truy xuất thông tin (Retrieval) từ kho tài liệu riêng và khả năng sinh văn bản (Generation) của LLM nhằm tạo ra câu trả lời chính xác, cập nhật và có trích dẫn nguồn rõ ràng.

Một đường ống RAG chuẩn gồm 4 thành phần chính:
- **Tiền xử lý và Tách đoạn (Document Chunking)**: Đọc tài liệu PDF, DOCX, TXT, Markdown rồi chia nhỏ thành các đoạn văn bản có kích thước hợp lý kèm phần gối đầu (overlap) để không làm đứt gãy ngữ nghĩa.
- **Biểu diễn Vector (Vector Embedding / TF-IDF)**: Chuyển mỗi đoạn văn bản thành vector số phản ánh ngữ nghĩa hoặc trọng số từ khóa để máy tính có thể đo lường độ tương đồng.
- **Truy xuất ngữ nghĩa (Retriever)**: Khi người học đặt câu hỏi, hệ thống biến đổi câu hỏi thành vector và tính độ tương đồng Cosine (Cosine Similarity) để chọn ra Top-K đoạn văn liên quan nhất.
- **Tăng cường sinh câu trả lời (Augmented Generation)**: Ghép Top-K đoạn văn vừa tìm được vào prompt gửi tới LLM cùng chỉ dẫn yêu cầu bám sát ngữ cảnh và trích dẫn nguồn cụ thể.

## 3. Lợi ích của RAG trong hệ thống hỗ trợ học tập StudyAI
- **Giảm thiểu ảo giác AI**: Câu trả lời được neo chặt vào giáo trình và slide môn học mà sinh viên cung cấp thay vì chỉ dựa vào trí nhớ tổng quát của mô hình.
- **Minh bạch nguồn trích dẫn**: Người học có thể kiểm chứng ngay từng ý trả lời nằm ở tài liệu nào, trang hay mục nào trong giáo trình gốc.
- **Cá nhân hóa tài liệu học tập**: Sinh viên có thể nạp tài liệu mới của bất kỳ môn học nào mà không cần huấn luyện lại (fine-tune) mô hình LLM tốn kém.
- **Hỗ trợ học tập chủ động (Active Recall)**: Từ cùng một kho tri thức RAG, hệ thống có thể tự động sinh thẻ ghi nhớ Flashcards và câu hỏi trắc nghiệm Quiz để củng cố trí nhớ dài hạn.

## 4. Phương pháp Học tập Chủ động và Lặp lại Ngắt quãng
**Gợi nhớ chủ động (Active Recall)**: Là phương pháp học tập buộc não bộ phải tự truy xuất kiến thức từ trí nhớ thông qua việc tự trả lời câu hỏi, lật Flashcards hoặc làm bài trắc nghiệm thay vì chỉ đọc thụ động tài liệu.

**Phương pháp gia sư Socratic**: Là cách giảng dạy bằng chuỗi câu hỏi gợi mở giúp người học tự suy luận, phát hiện lỗ hổng hiểu biết và hình thành tư duy phản biện thay vì nhận ngay đáp án có sẵn.
