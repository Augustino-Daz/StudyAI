"""Tạo Kịch bản Thuyết trình đầy đủ (.docx) cho 16 slide StudyAI (Tương tác Người Máy)
kèm Kịch bản Demo trực tiếp 2 phút và Bộ 8 câu hỏi phản biện Q&A, đồng thời nạp trực tiếp vào Speaker Notes của file .pptx.
"""

from __future__ import annotations

from pathlib import Path
from typing import List, Optional, Tuple

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Cm, Pt, RGBColor
from pptx import Presentation

BASE_DIR = Path(__file__).resolve().parent
OUT_DOCX = BASE_DIR / "Kich_ban_Thuyet_Trinh_StudyAI_HCI.docx"
PPTX_PATH = BASE_DIR / "Slide_Bao_Cao_StudyAI_HCI_Morph.pptx"

NAVY = RGBColor(0x1E, 0x1B, 0x4B)
INDIGO = RGBColor(0x43, 0x38, 0xCA)
EMERALD = RGBColor(0x06, 0x5F, 0x46)
DARK = RGBColor(0x0F, 0x17, 0x2A)
MUTED = RGBColor(0x47, 0x55, 0x69)


SLIDE_SCRIPTS: List[Tuple[int, str, str, str, str]] = [
    (
        1,
        "Slide 1: Trang bìa — Giới thiệu đề tài StudyAI",
        "~45 giây",
        "Chào hỏi tự nhiên, giới thiệu bản thân, tên đề tài và lý do ngắn gọn khiến đề tài này đáng chú ý.",
        "Xin chào mọi người và các bạn.\n"
        "Tôi là Ngô Bá Đạt, mã sinh viên 4651050053, lớp CNTT K46D.\n"
        "Hôm nay tôi xin chia sẻ bài báo cáo Bài tập lớn học phần Tương tác Người Máy với đề tài: "
        "“StudyAI – Hệ thống hội thoại thông minh hỗ trợ học tập bằng LLM và RAG”.\n\n"
        "Mục tiêu xuyên suốt của dự án này không chỉ dừng lại ở việc vẽ một bộ giao diện đẹp trên Figma, "
        "mà là đi trọn vẹn quy trình Thiết kế lấy người dùng làm trung tâm (User-Centered Design – UCD): "
        "từ khảo sát các hệ thống thực tế, thiết kế 2 vòng nguyên mẫu trên Figma, khảo sát phản hồi trực tiếp từ 20 người dùng, "
        "cho đến việc lập trình một ứng dụng web chạy thực tế bằng Python Streamlit tích hợp Hybrid RAG và chạy thực nghiệm định lượng trên 5 bộ tài liệu song ngữ Việt – Anh.",
    ),
    (
        2,
        "Slide 2: Lộ trình trình bày (Agenda)",
        "~30 giây",
        "Dẫn dắt người nghe nắm nhanh mạch câu chuyện gồm 6 chặng xuyên suốt 12–15 phút.",
        "Phần trình bày của tôi hôm nay gồm 6 nội dung chính:\n"
        "Thứ nhất, lý do chọn đề tài và bài toán thực tiễn của sinh viên khi ôn tập.\n"
        "Thứ hai, khảo sát 6 nền tảng hỗ trợ học tập tiêu biểu gồm 3 hệ thống trong nước và 3 hệ thống quốc tế để tìm ra khoảng trống thiết kế.\n"
        "Thứ ba, phân tích 2 lớp đối tượng người dùng, xây dựng 5 hồ sơ chân dung Persona và đúc kết 4 yêu cầu HCI cốt lõi.\n"
        "Thứ tư, quá trình cải tiến giao diện từ Bản mẫu 2 (12 màn hình) lên Bản chi tiết (10 màn hình) trên Figma dựa theo các nguyên lý Heuristic.\n"
        "Thứ năm, phân tích dữ liệu khảo sát UX từ 20 người dùng thực tế và cách tôi tiếp thu góp ý để nâng cấp sản phẩm.\n"
        "Và cuối cùng là kiến trúc kỹ thuật Hybrid RAG, trải nghiệm giao diện hợp nhất có nút dấu cộng (+), cùng toàn bộ số liệu thực nghiệm và phần Demo trực tiếp.",
    ),
    (
        3,
        "Slide 3: Vấn đề thực tiễn & Giải pháp StudyAI",
        "~1 phút",
        "Nhấn mạnh 3 nỗi đau rất thật của sinh viên khi ôn thi và lý do phải kết hợp cả HCI + RAG.",
        "Xuất phát từ chính trải nghiệm tự học của sinh viên đại học, các bạn chắc hẳn cũng từng gặp 3 rào cản lớn khi ôn thi:\n"
        "Một là quá tải tài liệu đa định dạng: giáo trình PDF, file Word bài giảng, slide cả tiếng Việt lẫn tiếng Anh dài hàng trăm trang, đọc thụ động rất dễ quên và tốn thời gian tự tóm tắt.\n"
        "Hai là hiện tượng Ảo giác AI (Hallucination): khi hỏi trực tiếp các chatbot AI phổ thông, mô hình thường trả lời theo kiến thức chung trên mạng, dễ lệch giáo trình của môn học và không trích dẫn nguồn cụ thể để đối chiếu.\n"
        "Ba là trải nghiệm tương tác bị phân mảnh: người học phải mở một cửa sổ đọc PDF, một tab để hỏi ChatGPT, một app khác để tự gõ Flashcards và thêm một trang web khác để làm đề trắc nghiệm — điều này làm tăng tải nhận thức (Cognitive Load) và rất dễ mất tập trung.\n\n"
        "Vì vậy, StudyAI được xây dựng như một giải pháp hợp nhất: bạn chỉ cần tải giáo trình (PDF, DOCX, TXT, MD) lên hệ thống. StudyAI tự động tách đoạn, lập chỉ mục Hybrid RAG để trả lời bám sát 100% tài liệu kèm trích dẫn [Nguồn X] và độ khớp phần trăm; đồng thời tích hợp ngay 3 chế độ gia sư, Flashcards lật thẻ và Trắc nghiệm chấm điểm trong cùng một không gian hội thoại duy nhất.",
    ),
    (
        4,
        "Slide 4: Khảo sát 3 nền tảng hỗ trợ học tập trong nước",
        "~1 phút",
        "Chỉ vào ảnh chụp chức năng thực tế của Azota, Onluyen.vn, SHub Classroom và nêu rõ khoảng trống chung.",
        "Để thiết kế có cơ sở thực tiễn, tôi đã khảo sát 3 nền tảng học tập phổ biến nhất tại Việt Nam:\n"
        "Đầu tiên là Azota: điểm mạnh rất rõ là giao diện tiếng Việt đơn giản, khả năng nhận diện và tách câu hỏi từ file DOCX, PDF, Excel rất nhanh để giao bài và chấm điểm tự động. Tuy nhiên, Azota thiên về luồng giao đề — nộp bài, chưa có trợ lý hội thoại AI giải thích từng đoạn giáo trình.\n"
        "Thứ hai là Onluyen.vn: giao diện nổi bật với cây kiến thức và các biểu đồ báo cáo thống kê tiến độ rất trực quan giúp người học nhận ra lỗ hổng kiến thức. Hạn chế là kho nội dung đóng gói cố định cho bậc phổ thông, sinh viên đại học không thể tự tải giáo trình chuyên ngành như Tương tác Người Máy hay Phương pháp tính lên để luyện.\n"
        "Thứ ba là SHub Classroom: quản lý lớp học, bảng điểm chi tiết và lịch dạy rất khoa học. Nhưng trải nghiệm của người học vẫn mang tính một chiều — tải tài liệu về đọc hoặc làm đề tĩnh, thiếu vòng lặp hội thoại hỏi – đáp thông minh.\n\n"
        "Tóm lại, các nền tảng trong nước làm rất tốt phần quản lý lớp và chấm trắc nghiệm, nhưng còn thiếu mảnh ghép trợ lý AI đọc hiểu tài liệu cá nhân (RAG).",
    ),
    (
        5,
        "Slide 5: Khảo sát 3 nền tảng học tập quốc tế",
        "~1 phút",
        "Phân tích ưu – nhược điểm của NotebookLM, Quizlet, ChatPDF và chốt công thức hội tụ của StudyAI.",
        "Tiếp theo, tôi mở rộng khảo sát sang 3 nền tảng học tập quốc tế tiêu biểu:\n"
        "Một là Google NotebookLM: đây là hình mẫu xuất sắc về kiến trúc RAG đa nguồn — nạp PDF, Slides, Audio, Web và sinh câu trả lời bám sát nguồn, trích dẫn cực kỳ đáng tin cậy. Tuy vậy, NotebookLM thiên về nghiên cứu tài liệu hơn là một công cụ dò bài có chấm điểm thang 10 hay ôn riêng câu sai, và bắt buộc phải có kết nối mạng.\n"
        "Hai là Quizlet: trải nghiệm gợi nhớ chủ động (Active Recall) qua thẻ lật Flashcards với hai nút đánh dấu 'Still learning' và 'Know it', kết hợp chế độ Learn trắc nghiệm rất trực quan và gây hứng thú. Nhược điểm là tính năng AI sinh thẻ từ tài liệu bị khóa trả phí và không hỗ trợ hội thoại RAG chuyên sâu.\n"
        "Ba là ChatPDF: điểm rất đáng học hỏi về mặt UX là luồng cực kỳ tối giản — thả 1 file PDF là mở ngay khung chat kèm trích dẫn số trang [1]. Nhưng ChatPDF chỉ dừng ở hỏi đáp văn bản thuần, chưa có Flashcards hay Quiz chấm điểm.\n\n"
        "Từ 6 hệ thống trên, định hướng của StudyAI rất rõ ràng: kế thừa khả năng RAG trích dẫn của NotebookLM/ChatPDF, kết hợp trải nghiệm Flashcards/Quiz chủ động của Quizlet, đóng gói trong giao diện tiếng Việt trực quan và chạy được cả bằng API LLM lẫn chế độ Offline.",
    ),
    (
        6,
        "Slide 6: Phân tích đối tượng người dùng & Xây dựng Personas",
        "~1 phút",
        "Nhấn mạnh tính chuẩn học thuật của User Personas và chỉ rõ 4 yêu cầu HCI rút ra trực tiếp từ Personas.",
        "Theo quy trình Thiết kế lấy người dùng làm trung tâm UCD, trước khi vẽ giao diện, tôi phân nhóm 2 lớp đối tượng mục tiêu và xây dựng 5 hồ sơ chân dung người dùng đại diện — gọi là User Personas. Trong HCI, Persona là các hồ sơ đại diện bán hư cấu được tổng hợp từ đặc điểm, bối cảnh và nhu cầu tiêu biểu của nhóm người dùng mục tiêu để định hướng thiết kế.\n\n"
        "Lớp thứ nhất là Sinh viên và người tự học (gồm 3 Persona: sinh viên CNTT năm 3 cần hỏi đáp giáo trình PDF tiếng Việt/Anh và ôn câu sai; sinh viên năm 1–2 cần giao diện tối giản, dễ nhớ bằng Flashcards; và người đi làm có quỹ thời gian ngắn 30–45 phút mỗi tối cần theo dõi tiến độ).\n"
        "Lớp thứ hai là Giảng viên và Trợ giảng (gồm 2 Persona: trợ giảng cần tạo nhanh câu hỏi bám sát giáo trình, xuất CSV chia sẻ cho lớp; và giảng viên đề cao phương pháp gợi mở Socratic thay vì để người học chỉ chép đáp án sẵn).\n\n"
        "Từ 5 Persona này, tôi rút ra 4 yêu cầu HCI làm kim chỉ nam cho bản thiết kế: "
        "(1) Nhận diện thay vì ghi nhớ (hiển thị sẵn câu hỏi gợi ý và nút Option Pills); "
        "(2) Minh bạch nguồn AI (trích dẫn nguyên văn và % độ khớp); "
        "(3) Giảm số lần chuyển trang; và "
        "(4) Phản hồi tức thì hỗ trợ ôn lại riêng các câu trả lời sai.",
    ),
    (
        7,
        "Slide 7: Bản phác thảo lần 1 — Bản mẫu 2 trên Figma (12 màn hình)",
        "~50 giây",
        "Trình bày luồng 12 màn hình vòng 1 và tự chỉ ra hạn chế để dẫn tự nhiên sang Slide 8.",
        "Bước sang giai đoạn tạo mẫu thử trên Figma, ở vòng phác thảo thứ nhất — tương ứng với 'Bản mẫu 2' trong file Figma — tôi xây dựng trọn vẹn 12 màn hình trên khung desktop 1440×900 với thanh điều hướng sáng bên trái.\n\n"
        "12 màn hình này mô tả đầy đủ hành trình từ: Trang chủ bắt đầu nhanh → Thư viện tài liệu → Tải tài liệu → Phân tích cấu trúc chương mục → Thiết lập buổi dò → Dò bài chế độ văn bản → Dò bài chế độ giọng nói → Tiến độ phiên học → Màn hình AI đang đánh giá → Đánh giá từng câu → Tổng kết buổi dò → Thống kê dài hạn.\n\n"
        "Tuy nhiên, khi tự đánh giá lại theo 10 nguyên lý Heuristic của Nielsen, tôi nhận thấy hai điểm còn hạn chế ở Bản mẫu 2: thứ nhất là luồng dò bài bị tách thành quá nhiều màn hình trung gian (tách riêng văn bản, giọng nói và tiến độ); thứ hai là thanh điều hướng nền sáng chưa tạo đủ độ tương phản với vùng nội dung chính, đồng thời thiếu thanh định vị Breadcrumb.",
    ),
    (
        8,
        "Slide 8: Cải tiến HCI từ Bản mẫu 2 → Bản chi tiết (10 màn hình)",
        "~1 phút",
        "Chỉ rõ sự khác biệt trực quan Trước ↔ Sau ngay trên slide và gắn tên chính xác nguyên lý Nielsen & Don Norman.",
        "Các bạn có thể thấy sự so sánh trực quan giữa Bản mẫu 2 bên trái và Bản chi tiết bên phải tại cùng màn hình Tải tài liệu.\n\n"
        "Ở Bản chi tiết, tôi áp dụng trực tiếp các nguyên lý của Jakob Nielsen và Don Norman để thực hiện 3 nâng cấp lớn:\n"
        "Thứ nhất, chuyển thanh Sidebar sang tông Dark Navy (#11182C) đối lập với nền nội dung sáng (#F6F8FC). Theo nguyên lý Thiết kế thẩm mỹ tối giản và luật Hình – Nền (Figure-Ground của Gestalt), mắt người dùng lập tức phân biệt rạch ròi đâu là khu vực điều hướng và đâu là vùng thao tác chính.\n"
        "Thứ hai, bổ sung thanh Top Header có đường dẫn Breadcrumb ('Không gian học tập / Tải tài liệu'), nhãn trạng thái xanh lá 'Bản mẫu tương tác' (đáp ứng nguyên lý Hiển thị trạng thái hệ thống), cùng cột bên phải gồm 'Hướng dẫn nhanh 3 bước' và thẻ 'Quyền riêng tư' đóng vai trò dấu hiệu chỉ dẫn (Signifier) giúp người mới không bỡ ngỡ.\n"
        "Thứ ba, tinh gọn từ 12 màn hình xuống còn 10 màn hình liền mạch bằng cách hợp nhất luồng dò bài văn bản, giọng nói và theo dõi tiến độ vào một màn hình Phòng dò bài AI duy nhất, đồng thời bổ sung màn hình Cài đặt & Hỗ trợ tiếp cận (Accessibility).",
    ),
    (
        9,
        "Slide 9: Trưng bày 4 màn hình trọng tâm của Bản chi tiết Figma",
        "~45 giây",
        "Điểm nhanh qua 4 màn hình đẹp nhất của Bản chi tiết, nhấn mạnh tính nhất quán hệ thống thiết kế.",
        "Slide này giới thiệu 4 màn hình tiêu biểu nhất trong bộ 10 màn hình của Bản chi tiết trên Figma:\n"
        "Ở góc trên bên trái là Trang tổng quan với các thẻ chỉ số học tập và nút CTA 'Tạo buổi dò bài' nổi bật.\n"
        "Ở góc trên bên phải là màn hình AI phân tích tài liệu, áp dụng bố cục chia đôi rất trực quan: bên trái xem trước từng trang tài liệu, bên phải hiển thị ngay số chương, chủ đề, khái niệm chính và gợi ý cấu hình buổi dò.\n"
        "Ở góc dưới bên trái là Phòng dò bài AI trung tâm giúp người học tập trung tối đa vào câu hỏi và câu trả lời.\n"
        "Và góc dưới bên phải là màn hình Lịch sử và tiến độ học tập với bộ lọc thời gian, 4 thẻ KPI, biểu đồ đường xu hướng điểm số và biểu đồ Radar so sánh mức độ thành thạo theo từng môn học.",
    ),
    (
        10,
        "Slide 10: Khảo sát ý kiến người dùng về bản thiết kế (n = 20) — Nhân khẩu học",
        "~45 giây",
        "Trình bày số liệu thật từ file CSV khảo sát 20 người dùng và liên hệ tới quyết định thiết kế.",
        "Sau khi hoàn thiện Bản chi tiết trên Figma, tôi đã triển khai khảo sát trực tuyến qua Google Form và thu về 20 phiếu đánh giá hợp lệ theo thang Likert 5 mức độ.\n\n"
        "Nhìn vào biểu đồ nhân khẩu học thực tế: có 14 bạn Nam (70%) và 6 bạn Nữ (30%). Nhóm tuổi 18–22 chiếm 40% và 22–30 chiếm 35%, tức tổng cộng 75% thuộc đúng nhóm sinh viên đại học và người trẻ đi làm tự học — hoàn toàn trùng khớp với nhóm đối tượng mục tiêu của đề tài.\n"
        "Đáng chú ý, có tới 90% (18/20 người) đã từng sử dụng các công cụ AI hỗ trợ học tập, và 70% ưu tiên sử dụng Laptop (14 lượt chọn), tiếp theo là Điện thoại (11 lượt). Điều này xác nhận việc ưu tiên tối ưu không gian làm việc trên màn hình Desktop/Laptop là hoàn toàn hợp lý.",
    ),
    (
        11,
        "Slide 11: Kết quả đánh giá 9 tiêu chí UI/UX & Tiếp thu cải tiến",
        "~1 phút",
        "Nêu bật điểm trung bình cao (4.38–4.69/5) và đặc biệt nhấn mạnh vòng lặp UCD: lắng nghe góp ý thấp điểm nhất để sửa ngay vào app thật!",
        "Đây là biểu đồ tổng hợp điểm đánh giá trung bình và phân bố mức sao (3★, 4★, 5★) cho cả 9 tiêu chí giao diện.\n"
        "Kết quả rất tích cực: tất cả 9/9 tiêu chí đều đạt điểm trung bình từ 4.38 đến 4.69 trên 5.00 và không có bất kỳ đánh giá nào ở mức 1★ hoặc 2★. Trong đó, tiêu chí đạt điểm cao nhất là 'Cách bố trí nội dung nhận xét, đáp án tham khảo và nguồn tài liệu' với 4.69/5 và 100% người tham gia chọn 4★ hoặc 5★.\n\n"
        "Tuy nhiên, giá trị lớn nhất của khảo sát HCI nằm ở việc phát hiện các điểm yếu để cải thiện. Qua biểu đồ và câu hỏi mở, tôi ghi nhận hai góp ý rất sát thực tế:\n"
        "Thứ nhất, tiêu chí 'Hiển thị cột danh sách câu hỏi và tiến độ' đạt điểm thấp nhất (4.38/5) kèm 2 nhận xét cho rằng màn hình Dò bài AI nhìn còn hơi phức tạp. Từ đó, khi lập trình ứng dụng thực tế, tôi đã đơn giản hóa thành 1 khung Chatbot AI cố định ở đáy màn hình kiểu Antigravity kết hợp nút dấu cộng (+) gom gọn công cụ.\n"
        "Thứ hai, một người dùng đề xuất bổ sung mục tổng hợp các câu trả lời sai kèm đáp án đúng để tiện ôn lại — và tôi đã hiện thực hóa ngay nút 'Chỉ ôn câu sai' sau khi nộp bài Quiz cùng bộ lọc 'Chỉ xem thẻ chưa thuộc' trong Flashcards.",
    ),
    (
        12,
        "Slide 12: Kiến trúc Chatbot LLM & Hybrid RAG (StudyAI)",
        "~1 phút",
        "Giải thích rõ luồng xử lý từ file tài liệu -> Chunking -> Hybrid RAG -> LLM -> UI & Auto Logger một cách dễ hiểu.",
        "Chuyển sang phần xây dựng hệ thống thực tế, slide này minh họa kiến trúc tổng thể của StudyAI được cài đặt bằng Python và Streamlit.\n\n"
        "Đường ống xử lý gồm 4 bước chính:\n"
        "Bước 1 – Nạp tài liệu: hỗ trợ đọc PDF (pypdf), DOCX (python-docx), TXT và Markdown, tự động giữ lại metadata số trang hoặc tên tiêu đề mục.\n"
        "Bước 2 – Tách đoạn (Chunking): chia văn bản thành các đoạn dài 750 ký tự có phần gối đầu (overlap) 120 ký tự để không làm đứt gãy ngữ nghĩa giữa hai đoạn liên tiếp.\n"
        "Bước 3 – Kho tri thức Hybrid RAG: hệ thống luôn duy trì chỉ mục TF-IDF Cosine Similarity cục bộ (hoạt động 100% offline chỉ mất khoảng 2 mili-giây); đồng thời khi nhập API Key của Google Gemini hoặc OpenAI, hệ thống tự động kết hợp Dense Vector Embeddings theo trọng số 70% ngữ nghĩa + 30% từ khóa (Hybrid Search).\n"
        "Bước 4 – Tầng LLM & Học liệu: hỗ trợ 3 chế độ gia sư (Giải thích dễ hiểu, Gia sư Socratic gợi mở, Tóm tắt trọng tâm) kèm trích dẫn [Nguồn X], tự động sinh Flashcards & Quiz, và tự động ghi ngầm toàn bộ thông số thực nghiệm ra file JSON/CSV trong thư mục data/.",
    ),
    (
        13,
        "Slide 13: Giao diện hợp nhất kiểu Antigravity & Nút dấu cộng (+)",
        "~50 giây",
        "Nhấn mạnh triết lý HCI của ứng dụng chạy thật: giữ chuẩn hình ảnh Figma nhưng tối ưu thao tác 1 khung chat cố định.",
        "Để kế thừa đúng ngôn ngữ thẩm mỹ của Figma nhưng vẫn tối ưu thao tác theo góp ý khảo sát, tôi thiết kế giao diện chạy thực tế theo phong cách hội thoại hợp nhất kiểu Antigravity:\n\n"
        "Khi mới mở ứng dụng, màn hình Tải tài liệu tái hiện chuẩn bố cục 2 cột và Sidebar tối Dark Navy từ bản Figma. Ngay khi bạn kéo thả tài liệu lên, hệ thống tự động lập chỉ mục RAG và mở ngay khung Chatbot AI cố định ở dưới cùng màn hình.\n"
        "Toàn bộ tin nhắn, thẻ Flashcards lật mặt trước/sau và đề Trắc nghiệm chấm điểm sẽ chạy lướt dần lên mượt mà phía trên (autoscroll), trong khi khung nhập liệu luôn đứng yên cố định.\n"
        "Đặc biệt, thay vì phải chuyển qua lại giữa nhiều trang, mọi công cụ như Tạo Flashcards, Tạo Trắc nghiệm, Đổi Chế độ gia sư hay Tải thêm tài liệu đều được gom gọn trong nút dấu cộng (+) bên trái ô nhập liệu. Khi bấm chọn, hệ thống mở ngay thẻ tùy chọn dạng nút bấm (Option Pills) giúp thao tác nhanh và giảm tối đa tải trí nhớ.",
    ),
    (
        14,
        "Slide 14: Thực nghiệm RAG trên 5 bộ tài liệu song ngữ (50 truy vấn)",
        "~1 phút 10 giây",
        "Trình bày số liệu thực nghiệm khách quan (có cả ca đúng lẫn ca ngoại lệ/chọn sai phạm vi — rất thuyết phục người nghe!).",
        "Để đánh giá khách quan hiệu năng hệ thống, tôi biên soạn 5 bộ tài liệu chuẩn giáo trình đại học gồm 3 môn tiếng Việt (Tương tác Người Máy, Phương pháp tính, Cơ sở dữ liệu) và 2 môn tiếng Anh (Software Engineering & AI, Computer Networks & Security), tạo thành kho 73 đoạn RAG với gần 33.000 ký tự.\n\n"
        "Trước tiên, cả 5 bài kiểm thử chức năng (thay đổi Top-K 2 so với 6, cách ly lọc 1 tài liệu, tự sinh câu hỏi gợi ý, xuất Flashcards CSV và lọc câu sai Quiz) đều đạt 5/5 PASS.\n"
        "Tiếp theo, tôi chạy thực nghiệm 50 truy vấn RAG phủ đều 5 môn và 3 chế độ gia sư, trong đó cố tình đưa thêm nhóm tình huống khó như câu hỏi ngoài tài liệu, chọn nhầm phạm vi môn, câu mơ hồ không dấu và hỏi chéo ngôn ngữ Việt – Anh.\n"
        "Kết quả ghi nhận tự động trong file data/rag_experiments.csv cho thấy: độ trễ trung bình chế độ Offline chỉ 2.2 mili-giây; các truy vấn đúng phạm vi ở cả tiếng Việt và tiếng Anh đều đạt độ tương đồng Cosine Top-1 ổn định từ 33% đến 40%; tỷ lệ phản hồi Hữu ích đạt 78% (39/50 lượt), còn 22% (11/50 lượt) Chưa đạt tập trung đúng ở nhóm câu hỏi ngoài lề hoặc chọn nhầm tài liệu — đồng thời hệ thống có cơ chế tự phát hiện độ khớp thấp để cảnh báo người dùng.",
    ),
    (
        15,
        "Slide 15: Thực nghiệm Flashcards (14 bộ) & Trắc nghiệm Quiz (16 bài)",
        "~55 giây",
        "Phân tích phổ điểm Quiz thực tế và nêu ví dụ cụ thể về hiệu quả cải thiện điểm sau khi ôn lại câu sai.",
        "Song song với hội thoại RAG, tôi cũng chạy thực nghiệm sinh học liệu chủ động và lưu log tự động trong hai tệp quiz_results.csv và flashcard_progress.csv.\n\n"
        "Ở biểu đồ bên trái là phổ điểm của 16 bài kiểm tra Trắc nghiệm trên cả 5 môn học tiếng Việt và tiếng Anh. Để phản ánh quá trình học thực tế, kịch bản bao gồm cả các lượt làm mức Cơ bản lẫn các lượt mức Nâng cao chọn sai nhiều (6 đến 8 câu trên 10), nên điểm số trải rộng tự nhiên từ 2.0 đến 10.0 với điểm trung bình là 6.06/10.\n"
        "Điểm đáng chú ý là khi sử dụng tính năng 'Chỉ ôn lại câu sai' ở bài Cơ sở dữ liệu nâng cao, điểm số đã cải thiện rõ rệt từ 3.0/10 ở lần 1 lên 7.14/10 ở lần 2.\n"
        "Ở biểu đồ bên phải, 14 bộ Flashcards với tổng cộng 127 thẻ ghi nhớ đã được sinh ra trên 5 môn học, tỷ lệ thẻ đánh dấu Đã thuộc đạt 54.3% (69/127 thẻ), phần còn lại được gắn nhãn Cần ôn lại để người học tiếp tục luyện tập hoặc xuất sang Anki/Quizlet bằng file CSV.",
    ),
    (
        16,
        "Slide 16: Kết luận, Hướng phát triển & Lời cảm ơn",
        "~45 giây",
        "Chốt lại 3 thành tựu lớn nhất, nhìn thẳng hạn chế/hướng phát triển và mời mọi người xem Demo trực tiếp.",
        "Tổng kết lại, đề tài StudyAI đã hoàn thành đầy đủ cả hai trụ cột của học phần Tương tác Người Máy:\n"
        "Về thiết kế HCI: thực hiện trọn vẹn quy trình UCD từ khảo sát 6 nền tảng, xây dựng 5 Persona, thiết kế 2 vòng Figma (12 màn hình xuống 10 màn hình) và kiểm chứng bằng khảo sát 20 người dùng với điểm hài lòng 4.38 – 4.69/5.\n"
        "Về cài đặt và thực nghiệm: xây dựng thành công ứng dụng web chạy thực tế với Hybrid RAG, giao diện khung Chatbot cố định tích hợp nút dấu cộng (+), 3 chế độ gia sư, Flashcards, Quiz và hệ thống ghi nhận thực nghiệm định lượng trên 5 bộ tài liệu song ngữ.\n\n"
        "Trong thời gian tới, tôi định hướng mở rộng 3 tính năng: tích hợp giọng nói Speech-to-Text/TTS tiếng Việt như trên bản Figma; bổ sung OCR cho PDF ảnh scan cùng mô hình Embedding đa ngôn ngữ cục bộ (như BGE-M3) để hỏi chéo Việt – Anh offline tốt hơn; và phát triển cơ sở dữ liệu tài khoản kết hợp thuật toán lặp lại ngắt quãng SM-2.\n\n"
        "Cảm ơn mọi người và các bạn đã lắng nghe phần trình bày của tôi. Ngay sau đây, tôi xin mời mọi người cùng xem phần Demo trực tiếp ứng dụng StudyAI tại địa chỉ localhost:8501!",
    ),
]


QA_LIST: List[Tuple[str, str]] = [
    (
        "1. Tại sao bạn chọn LLM + Hybrid RAG thay vì Chatbot kịch bản (Rasa) hay gọi thẳng ChatGPT?",
        "Chatbot kịch bản hoặc Rasa đòi hỏi phải chuẩn bị sẵn bộ intent/story cố định cho từng câu hỏi, nên nếu người học đổi sang môn học mới (ví dụ từ Tương tác Người Máy sang Phương pháp tính hay Cơ sở dữ liệu) thì phải gán nhãn và huấn luyện lại từ đầu. "
        "Còn nếu chỉ gọi thẳng LLM mà không có RAG thì mô hình dễ sinh ảo giác (Hallucination), trả lời kiến thức chung trên Internet chứ không bám sát giáo trình và không dẫn nguồn. "
        "Kiến trúc Hybrid RAG (kết hợp TF-IDF Cosine cục bộ + Dense Embeddings khi có API) cho phép người dùng nạp bất kỳ tài liệu mới nào là hỏi đáp được ngay, luôn có trích dẫn [Nguồn X] kèm độ khớp %, và vẫn chạy được ở chế độ Demo Offline khi không có mạng hoặc chưa có API Key.",
    ),
    (
        "2. 5 hồ sơ Persona ở Mục IV là người phỏng vấn thật hay giả lập?",
        "5 hồ sơ ở Mục IV là các Chân dung người dùng đại diện (User Personas) — theo chuẩn lý thuyết Thiết kế lấy người dùng làm trung tâm (UCD), Persona là hồ sơ đại diện bán hư cấu được tổng hợp từ đặc điểm, độ tuổi và thói quen của 2 lớp người dùng mục tiêu để định hướng thiết kế ngay từ đầu. "
        "Còn dữ liệu khảo sát người dùng thật nằm ở Mục VII với 20 phiếu khảo sát Google Form thực tế đánh giá trên 9 tiêu chí giao diện.",
    ),
    (
        "3. Vì sao kết quả thực nghiệm RAG chỉ đạt 78% Hữu ích (có 22% Chưa đạt)? Hệ thống có bị lỗi không?",
        "Không phải lỗi hệ thống, mà đó là kịch bản tôi chủ động đưa các ca kiểm thử biên (edge cases) vào Đợt 2 để đánh giá trung thực giới hạn của hệ thống: bao gồm câu hỏi hoàn toàn ngoài tài liệu (ví dụ hỏi công thức nấu phở, lịch bóng đá), câu hỏi chọn nhầm phạm vi tài liệu môn khác, câu quá mơ hồ không dấu và câu hỏi chéo ngôn ngữ Việt – Anh ở chế độ Offline chỉ dùng TF-IDF. "
        "Khi người dùng hỏi đúng phạm vi tài liệu, độ khớp Top-1 đạt ổn định 33–40% và tỷ lệ hữu ích đạt 100% ở Đợt 1. Việc ghi nhận 22% ca chưa đạt giúp chỉ ra rõ hạn chế của TF-IDF với truy vấn chéo ngôn ngữ và đề xuất hướng phát triển dùng Dense Embeddings đa ngôn ngữ (BGE-M3 / Gemini Embeddings).",
    ),
    (
        "4. Tại sao điểm Quiz trung bình chỉ là 6.06/10 và có bài thấp tới 2.0/10?",
        "Điểm Quiz phản ánh kết quả làm bài của người học chứ không phải độ chính xác của thuật toán sinh đề. "
        "Ở Đợt 2, tôi chủ động mô phỏng đa dạng năng lực người học — có lượt người mới học chọn sai nhiều (6–8/10 câu, điểm 2.0–4.0/10) để kiểm chứng đầy đủ luồng chấm điểm, hiển thị phản hồi lỗi sai kèm giải thích trích dẫn và kiểm chứng tính năng 'Chỉ ôn lại câu sai' (giúp tăng điểm từ 3.0 lên 7.14/10 ở lần làm lại).",
    ),
    (
        "5. Bạn đã vận dụng cụ thể những nguyên lý HCI nào của Jakob Nielsen và Don Norman vào sản phẩm?",
        "Tôi vận dụng trực tiếp 6 nguyên lý nổi bật nhất:\n"
        "- Hiển thị trạng thái hệ thống (Visibility): thanh Breadcrumb, nhãn trạng thái động cơ AI, trạng thái 'Hoàn tất' từng file tải lên, thanh tiến độ thuộc Flashcards và độ khớp % nguồn RAG.\n"
        "- Nhận diện thay vì ghi nhớ (Recognition rather than Recall): tự động sinh 4 gợi ý câu hỏi từ tiêu đề tài liệu và dùng thẻ bấm Option Pills trong menu dấu cộng (+).\n"
        "- Phòng ngừa lỗi & Hỗ trợ khắc phục lỗi: báo rõ định dạng hỗ trợ (PDF/DOCX/TXT/MD tối đa 50MB), cảnh báo nếu PDF scan không có lớp chữ, và tự động fallback về Demo Offline nếu lỗi API Key.\n"
        "- Thẩm mỹ tối giản & Hình – Nền (Gestalt): Sidebar Dark Navy tương phản nền nội dung sáng, gom các chức năng nâng cao vào nút (+) ẩn.\n"
        "- Phản hồi (Feedback) & Dấu hiệu chỉ dẫn (Signifier) của Don Norman: thẻ Hướng dẫn 3 bước, phản hồi đúng/sai màu xanh/đỏ kèm giải thích ngay sau khi nộp Quiz, nút đánh giá Hữu ích/Chưa đạt dưới câu trả lời RAG.",
    ),
    (
        "6. Tại sao bản cài đặt thực tế lại gom Flashcards và Quiz vào nút dấu cộng (+) thay vì làm nhiều trang như trên Figma?",
        "Chính là nhờ vòng lặp tiếp thu phản hồi từ khảo sát 20 người dùng. Trong khảo sát, tiêu chí 'cột danh sách câu hỏi và tiến độ' có điểm thấp nhất (4.38/5) và có 2 góp ý nhận xét màn hình Dò bài AI hơi khó hiểu, nhiều mục rối mắt. "
        "Vì vậy khi lập trình bản chạy thực tế, tôi giữ nguyên ngôn ngữ thiết kế Figma (sidebar tối, màn hình tải tài liệu 2 cột) nhưng nâng cấp luồng tương tác thành 1 khung Chatbot cố định đáy màn hình giống Antigravity, gom các công cụ vào nút (+) ẩn để người học vừa hỏi đáp vừa lật Flashcards và làm Quiz trên cùng một mạch hội thoại mà không bị đứt quãng khi chuyển trang.",
    ),
    (
        "7. Chế độ Gia sư Socratic trong hệ thống hoạt động thế nào và có ý nghĩa gì?",
        "Ở chế độ Giải thích dễ hiểu, AI đóng vai giảng viên giải thích trọn vẹn khái niệm kèm nguồn [Nguồn X]. Còn ở chế độ Gia sư Socratic, thay vì đưa hết lời giải một chiều, AI chỉ nêu ý cốt lõi từ tài liệu rồi đặt ngược lại 1–2 câu hỏi gợi mở liên hệ thực tế để người học tự suy luận. "
        "Về mặt Tương tác Người – Máy trong giáo dục, điều này chuyển người học từ trạng thái tiếp nhận thụ động sang tương tác chủ động (Active Learning), tránh tình trạng phụ thuộc hoàn toàn vào AI.",
    ),
    (
        "8. Nếu người dùng tải một bài báo khoa học dạng PDF ảnh scan hoặc bài báo tiếng Anh thì hệ thống xử lý ra sao?",
        "Với bài báo PDF có lớp chữ (kể cả tiếng Anh), hệ thống đọc bình thường theo từng trang (`Trang 1`, `Trang 2`...), tách đoạn 750 ký tự và cho phép hỏi đáp, tạo Flashcards và Quiz kèm trích dẫn đúng trang. "
        "Nếu bật Gemini/OpenAI API, người dùng có thể hỏi bằng tiếng Việt trên bài báo tiếng Anh rất mượt. Còn nếu là file PDF dạng ảnh scan không có lớp chữ, `pypdf` sẽ không trích được văn bản và hệ thống sẽ hiển thị thông báo hướng dẫn rõ ràng thay vì bị treo/crash — đây cũng là lý do tôi đề xuất tích hợp OCR (Tesseract/PaddleOCR) trong phần hướng phát triển.",
    ),
]


def _set_cell_shading(cell, fill_hex: str) -> None:
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def _set_borders(table, color: str = "CBD5E1") -> None:
    table._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            f"</w:tblBorders>"
        )
    )


def build_script_docx() -> Path:
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.4)
        sec.right_margin = Cm(2.0)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal.font.color.rgb = DARK
    normal.paragraph_format.line_spacing = 1.35
    normal.paragraph_format.space_after = Pt(5)

    # Tiêu đề đầu trang
    p0 = doc.add_paragraph()
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r0 = p0.add_run("KỊCH BẢN THUYẾT TRÌNH CHI TIẾT (16 SLIDE + DEMO + Q&A)")
    r0.font.name = "Times New Roman"
    r0.font.size = Pt(16)
    r0.bold = True
    r0.font.color.rgb = NAVY

    p1 = doc.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p1.add_run(
        "Đề tài: StudyAI – Hệ thống hội thoại thông minh hỗ trợ học tập bằng LLM và RAG\n"
        "Học phần: Tương tác Người Máy  |  SV: Ngô Bá Đạt (4651050053 – CNTT K46D)  |  Thời lượng dự kiến: 12 – 15 phút"
    )
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)
    r1.italic = True
    r1.font.color.rgb = MUTED

    # Mẹo trình bày nhanh
    tip_tbl = doc.add_table(rows=1, cols=1)
    tip_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_borders(tip_tbl, "4F46E5")
    c = tip_tbl.rows[0].cells[0]
    _set_cell_shading(c, "EEF2FF")
    pt = c.paragraphs[0]
    rt1 = pt.add_run("MẸO TRÌNH CHIẾU HIỆU ỨNG MORPH & PRESENTER VIEW: ")
    rt1.font.name = "Times New Roman"
    rt1.font.size = Pt(12)
    rt1.bold = True
    rt1.font.color.rgb = NAVY
    rt2 = pt.add_run(
        "Toàn bộ lời thoại từng slide dưới đây cũng đã được nạp sẵn vào mục Speaker Notes của file "
        "Slide_Bao_Cao_StudyAI_HCI_Morph.pptx. Khi cắm máy chiếu, bạn chỉ cần bật Presenter View (Alt + F5) "
        "để màn hình chiếu chạy hiệu ứng Morph mượt mà còn màn hình laptop hiện sẵn lời thuyết trình chi tiết!"
    )
    rt2.font.name = "Times New Roman"
    rt2.font.size = Pt(12)

    # PHẦN 1: LỜI THUYẾT TRÌNH 16 SLIDE
    h_p1 = doc.add_paragraph()
    h_p1.paragraph_format.space_before = Pt(12)
    rh1 = h_p1.add_run("PHẦN 1: LỜI THUYẾT TRÌNH CHI TIẾT CHO TỪNG SLIDE (SLIDE 1 – SLIDE 16)")
    rh1.font.name = "Times New Roman"
    rh1.font.size = Pt(14.5)
    rh1.bold = True
    rh1.font.color.rgb = NAVY

    for snum, stitle, stime, sgoal, sbody in SLIDE_SCRIPTS:
        hp = doc.add_paragraph()
        hp.paragraph_format.space_before = Pt(10)
        hp.paragraph_format.space_after = Pt(2)
        hp.paragraph_format.keep_with_next = True
        rh = hp.add_run(f"{stitle}   [{stime}]")
        rh.font.name = "Times New Roman"
        rh.font.size = Pt(13.5)
        rh.bold = True
        rh.font.color.rgb = INDIGO

        gp = doc.add_paragraph()
        gp.paragraph_format.space_after = Pt(4)
        rg1 = gp.add_run("Mục tiêu cần nhấn mạnh: ")
        rg1.font.name = "Times New Roman"
        rg1.font.size = Pt(12)
        rg1.bold = True
        rg1.italic = True
        rg1.font.color.rgb = EMERALD
        rg2 = gp.add_run(sgoal)
        rg2.font.name = "Times New Roman"
        rg2.font.size = Pt(12)
        rg2.italic = True
        rg2.font.color.rgb = MUTED

        for para_text in sbody.split("\n\n"):
            bp = doc.add_paragraph()
            bp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            bp.paragraph_format.line_spacing = 1.35
            bp.paragraph_format.space_after = Pt(5)
            rb = bp.add_run(para_text)
            rb.font.name = "Times New Roman"
            rb.font.size = Pt(13)

    # PHẦN 2: KỊCH BẢN DEMO TRỰC TIẾP 2 PHÚT
    doc.add_page_break()
    h_p2 = doc.add_paragraph()
    rh2 = h_p2.add_run("PHẦN 2: KỊCH BẢN DEMO TRỰC TIẾP ỨNG DỤNG STUDYAI (~2 PHÚT)")
    rh2.font.name = "Times New Roman"
    rh2.font.size = Pt(14.5)
    rh2.bold = True
    rh2.font.color.rgb = NAVY

    demo_steps = [
        ("Bước 1 — Mở ứng dụng & Tải tài liệu (20 giây):",
         "Mở trình duyệt tại http://localhost:8501. Chỉ vào bố cục chuẩn Figma (Sidebar tối Dark Navy, Header breadcrumb, khung kéo thả 2 cột). "
         "Kéo thả file Tuong_tac_nguoi_may.docx (hoặc bấm 'Nạp tài liệu mẫu'). Nhấn mạnh: vừa tải xong, hệ thống tự lập chỉ mục RAG và tự chuyển thẳng sang khung Chatbot AI cố định dưới cùng."),
        ("Bước 2 — Hỏi đáp RAG có trích dẫn nguồn & Đánh giá (35 giây):",
         "Bấm 1 câu hỏi gợi ý nhanh (hoặc gõ: 'Thang đo SUS là gì và bao nhiêu điểm thì đạt?'). "
         "Mở mục 'Nguồn trích dẫn RAG' ngay dưới câu trả lời để mọi người thấy tên file, tên chương, % độ khớp và nguyên văn đoạn gốc. "
         "Bấm nút 'Hữu ích' để minh họa cơ chế tự động ghi log vào data/rag_experiments.csv."),
        ("Bước 3 — Mở nút dấu cộng (+) tạo Flashcards & Đổi Chế độ gia sư (35 giây):",
         "Bấm nút (+) ở góc trái khung nhập → chọn 'Tạo Flashcards tự động' → bấm chọn Option Pills (6 thẻ, mức Trung bình) → Tạo ngay. "
         "Lật 1–2 thẻ Mặt trước/Mặt sau, bấm 'Gợi ý', đánh dấu 'Đã thuộc' và chỉ vào thanh tiến độ + nút 'Xuất CSV (Anki/Quizlet)'. "
         "Nhấn mạnh mọi thao tác diễn ra ngay trong luồng chat, không hề chuyển trang."),
        ("Bước 4 — Mở nút dấu cộng (+) tạo Trắc nghiệm Quiz & Ôn câu sai (30 giây):",
         "Bấm nút (+) → chọn 'Tạo Trắc nghiệm (Quiz)' → chọn 3 câu → chọn nhanh đáp án (cố tình chọn sai 1–2 câu) → bấm 'Nộp bài & Chấm điểm'. "
         "Chỉ vào khung điểm hệ 10, giải thích chi tiết kèm nguồn cho câu sai, và bấm thử nút 'Chỉ ôn câu sai' để minh họa việc tiếp thu góp ý khảo sát người dùng!"),
    ]
    for st_title, st_desc in demo_steps:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(6)
        r1 = p.add_run(st_title + " ")
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(13)
        r1.bold = True
        r1.font.color.rgb = INDIGO
        r2 = p.add_run(st_desc)
        r2.font.name = "Times New Roman"
        r2.font.size = Pt(13)

    # PHẦN 3: 8 CÂU HỎI PHẢN BIỆN Q&A THƯỜNG GẶP
    doc.add_page_break()
    h_p3 = doc.add_paragraph()
    rh3 = h_p3.add_run("PHẦN 3: BỘ 8 CÂU HỎI PHẢN BIỆN THƯỜNG GẶP (Q&A) & GỢI Ý TRẢ LỜI")
    rh3.font.name = "Times New Roman"
    rh3.font.size = Pt(14.5)
    rh3.bold = True
    rh3.font.color.rgb = NAVY

    for q_text, a_text in QA_LIST:
        pq = doc.add_paragraph()
        pq.paragraph_format.space_before = Pt(8)
        pq.paragraph_format.space_after = Pt(3)
        pq.paragraph_format.keep_with_next = True
        rq = pq.add_run("Câu hỏi " + q_text)
        rq.font.name = "Times New Roman"
        rq.font.size = Pt(13)
        rq.bold = True
        rq.font.color.rgb = INDIGO

        pa = doc.add_paragraph()
        pa.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pa.paragraph_format.line_spacing = 1.35
        pa.paragraph_format.space_after = Pt(6)
        ra1 = pa.add_run("Gợi ý trả lời: ")
        ra1.font.name = "Times New Roman"
        ra1.font.size = Pt(13)
        ra1.bold = True
        ra1.font.color.rgb = EMERALD
        ra2 = pa.add_run(a_text)
        ra2.font.name = "Times New Roman"
        ra2.font.size = Pt(13)

    try:
        doc.save(OUT_DOCX)
        saved_docx = OUT_DOCX
    except PermissionError:
        saved_docx = OUT_DOCX.with_name(OUT_DOCX.stem + "_v2.docx")
        doc.save(saved_docx)
    return saved_docx


def sync_notes_into_pptx() -> Optional[Path]:
    """Nạp toàn bộ lời thoại chi tiết của 16 slide vào Speaker Notes của file PowerPoint (nếu còn trong thư mục)."""
    target = PPTX_PATH
    if not target.exists():
        matches = sorted(BASE_DIR.glob("*.pptx"))
        if not matches:
            return None
        target = matches[0]
    prs = Presentation(target)
    for snum, stitle, stime, sgoal, sbody in SLIDE_SCRIPTS:
        if snum <= len(prs.slides):
            slide = prs.slides[snum - 1]
            slide.notes_slide.notes_text_frame.text = (
                f"[{stitle} | {stime}]\n"
                f"Trọng tâm: {sgoal}\n\n"
                f"{sbody}"
            )
    try:
        prs.save(target)
        return target
    except PermissionError:
        alt = target.with_name(target.stem + "_with_script.pptx")
        prs.save(alt)
        return alt


if __name__ == "__main__":
    out_doc = build_script_docx()
    out_ppt = sync_notes_into_pptx()
    total_words = sum(len(x[4].split()) for x in SLIDE_SCRIPTS) + sum(len(a.split()) for _, a in QA_LIST)
    print(f"SCRIPT DOCX: {out_doc.name} ({out_doc.stat().st_size:,} bytes), ~{total_words} words")
    if out_ppt:
        print(f"PPTX NOTES SYNCED: {out_ppt.name} ({out_ppt.stat().st_size:,} bytes)")
    else:
        print("PPTX NOTES: Không thấy file .pptx trong thư mục gốc (chỉ xuất bản Word kịch bản).")
