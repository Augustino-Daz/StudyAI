"""Cấu hình trung tâm và prompt templates cho hệ thống StudyAI."""

from dataclasses import dataclass

APP_NAME = "StudyAI"
APP_TAGLINE = "Hệ thống hội thoại thông minh hỗ trợ học tập bằng LLM & RAG"

# Cấu hình chunking mặc định
DEFAULT_CHUNK_SIZE = 750
DEFAULT_CHUNK_OVERLAP = 120
DEFAULT_TOP_K = 4

# Danh sách nhà cung cấp và mô hình hỗ trợ
PROVIDER_DEMO = "Demo thông minh (Offline - Không cần API Key)"
PROVIDER_GEMINI = "Google Gemini API"
PROVIDER_OPENAI = "OpenAI API"

PROVIDERS = [PROVIDER_DEMO, PROVIDER_GEMINI, PROVIDER_OPENAI]

MODEL_OPTIONS = {
    PROVIDER_DEMO: ["studyai-rag-offline-v1"],
    PROVIDER_GEMINI: [
        "auto (Tự chọn model Gemini khả dụng)",
        "gemini-3-flash-preview",
        "gemini-3.1-pro-preview",
        "gemini-2.5-flash",
        "gemini-2.5-flash-lite",
    ],
    PROVIDER_OPENAI: ["gpt-4o-mini", "gpt-4o", "gpt-4.1-mini"],
}

# Chế độ gia sư trong Chat RAG
TUTOR_MODES = {
    "Giải thích dễ hiểu": {
        "icon": "📖",
        "description": "Giải thích khái niệm rõ ràng, có cấu trúc, kèm ví dụ trực quan dựa trên tài liệu.",
        "instruction": (
            "Hãy đóng vai một trợ lý học tập thông minh, gần gũi (xưng 'tôi' và gọi người học là 'bạn'). "
            "Giải thích rõ ràng, mạch lạc theo cấu trúc (định nghĩa ngắn gọn -> các ý chính -> ví dụ minh họa nếu có). "
            "Trích dẫn nguồn bằng ký hiệu [Nguồn X]."
        ),
    },
    "Gia sư Socratic (Gợi mở)": {
        "icon": "🧠",
        "description": "Không chỉ đưa đáp án ngay mà dẫn dắt người học tư duy và tự khám phá kiến thức.",
        "instruction": (
            "Hãy đóng vai trợ lý học tập theo phương pháp Socratic (xưng 'tôi' và gọi người học là 'bạn'). "
            "Trả lời ngắn gọn phần cốt lõi dựa trên tài liệu (kèm trích dẫn [Nguồn X]), sau đó đặt 1-2 câu hỏi gợi mở "
            "để kích thích bạn tự suy luận và đào sâu."
        ),
    },
    "Tóm tắt trọng tâm": {
        "icon": "📝",
        "description": "Cô đọng kiến thức thành các gạch đầu dòng ngắn gọn, dễ ghi nhớ và ôn thi.",
        "instruction": (
            "Hãy tóm tắt ngắn gọn, súc tích thành các gạch đầu dòng in đậm từ khóa quan trọng dựa hoàn toàn "
            "vào tài liệu cung cấp (xưng 'tôi' và gọi người học là 'bạn'), kèm trích dẫn [Nguồn X] ở cuối ý."
        ),
    },
}

DIFFICULTY_LEVELS = ["Cơ bản", "Trung bình", "Nâng cao"]

SUPPORTED_EXTENSIONS = ["pdf", "docx", "txt", "md"]


@dataclass
class LLMConfig:
    """Thông số cấu hình cho tầng gọi LLM."""

    provider: str = PROVIDER_DEMO
    model: str = "studyai-rag-offline-v1"
    api_key: str = ""
    temperature: float = 0.3
    top_k: int = DEFAULT_TOP_K


RAG_SYSTEM_PROMPT = """Bạn là StudyAI — trợ lý học tập thông minh sử dụng kiến thức từ tài liệu học tập của người dùng (RAG).

Nguyên tắc bắt buộc:
1. Ưu tiên tuyệt đối thông tin có trong phần [NGỮ CẢNH TÀI LIỆU] được cung cấp.
2. Khi sử dụng thông tin từ đoạn trích nào, hãy trích dẫn rõ bằng ký hiệu [Nguồn 1], [Nguồn 2], ... tương ứng.
3. Nếu tài liệu không chứa đủ thông tin để trả lời một phần câu hỏi, hãy nói rõ phần nào không có trong tài liệu thay vì bịa đặt.
4. Trình bày bằng tiếng Việt tự nhiên, dễ đọc, sử dụng Markdown (in đậm từ khóa, danh sách, bảng khi cần).
5. Luôn xưng hô tự nhiên, thân thiện là "tôi" và gọi người dùng là "bạn". Tuyệt đối KHÔNG xưng "Thầy", "Cô" và KHÔNG gọi người dùng là "em".
6. {mode_instruction}
"""

FLASHCARD_PROMPT_TEMPLATE = """Bạn là chuyên gia thiết kế học liệu. Dựa HOÀN TOÀN trên nội dung tài liệu dưới đây, hãy tạo đúng {num_cards} thẻ ghi nhớ (Flashcards) chất lượng cao ở mức độ "{difficulty}".
{topic_clause}

Yêu cầu:
- Mỗi thẻ gồm:
  - "front": Câu hỏi ngắn gọn, khái niệm, hoặc thuật ngữ cần nhớ (tối đa 25 từ).
  - "back": Câu trả lời súc tích, chính xác, dễ học thuộc (2-4 câu hoặc gạch đầu dòng ngắn).
  - "hint": Một gợi ý ngắn giúp người học tự nhớ lại trước khi lật thẻ.
  - "source": Tên tài liệu / mục trích xuất.
- Không lặp ý giữa các thẻ, bao quát các kiến thức quan trọng nhất.
- Trả về DUY NHẤT một mảng JSON hợp lệ (không thêm chữ giải thích ngoài JSON), đúng cấu trúc:
[
  {{
    "front": "...",
    "back": "...",
    "hint": "...",
    "source": "..."
  }}
]

[NỘI DUNG TÀI LIỆU]:
{context}
"""

QUIZ_PROMPT_TEMPLATE = """Bạn là giảng viên ra đề thi trắc nghiệm. Dựa HOÀN TOÀN trên nội dung tài liệu dưới đây, hãy tạo đúng {num_questions} câu hỏi trắc nghiệm khách quan ở mức độ "{difficulty}".
{topic_clause}

Yêu cầu:
- Mỗi câu hỏi gồm 4 phương án trả lời (A, B, C, D), chỉ có DUY NHẤT 1 đáp án đúng.
- Các phương án nhiễu phải hợp lý, liên quan đến ngữ cảnh học tập, tránh quá lộ liễu.
- "answer_index" là chỉ số nguyên từ 0 đến 3 tương ứng với đáp án đúng trong mảng "options".
- "explanation" giải thích rõ vì sao đáp án đó đúng dựa trên tài liệu.
- "source" ghi tên tài liệu / phần chứa kiến thức đó.
- Trả về DUY NHẤT một mảng JSON hợp lệ (không thêm chữ giải thích ngoài JSON), đúng cấu trúc:
[
  {{
    "question": "...",
    "options": ["Phương án 1", "Phương án 2", "Phương án 3", "Phương án 4"],
    "answer_index": 0,
    "explanation": "...",
    "source": "..."
  }}
]

[NỘI DUNG TÀI LIỆU]:
{context}
"""
