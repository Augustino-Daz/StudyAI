# 🎓 StudyAI — Hướng dẫn cài đặt và chạy chương trình

## 1. Yêu cầu
- **Python 3.10+** (khi cài trên Windows nhớ tích chọn **Add python.exe to PATH**).

## 2. Cài đặt thư viện
Mở Terminal / PowerShell tại thư mục dự án và chạy:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## 3. Chạy ứng dụng
```powershell
streamlit run app.py
```

Hoặc trên Windows có thể nhấp đúp trực tiếp file `run_studyai.bat`.

Sau khi chạy, mở trình duyệt tại: **http://localhost:8501**

## 4. Cấu hình API Key (tùy chọn)
- Hệ thống chạy sẵn **Chế độ Demo thông minh (Offline)** không cần API Key.
- Nếu muốn dùng **Google Gemini** hoặc **OpenAI**, dán API Key trực tiếp ở mục **🔌 Cấu hình LLM / API Key** trên thanh bên trái, hoặc tạo file `.env` từ `.env.example`:

```env
GEMINI_API_KEY=your_gemini_api_key
OPENAI_API_KEY=your_openai_api_key
```
