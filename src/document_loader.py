"""Đọc, làm sạch và tách đoạn (chunking) tài liệu học tập (PDF, DOCX, TXT, MD)."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Tuple

from src.config import DEFAULT_CHUNK_OVERLAP, DEFAULT_CHUNK_SIZE


@dataclass
class DocumentChunk:
    """Một đoạn tri thức sau khi tách từ tài liệu gốc."""

    chunk_id: str
    doc_name: str
    section: str
    text: str
    char_count: int = 0

    def __post_init__(self) -> None:
        if not self.char_count:
            self.char_count = len(self.text)


@dataclass
class LoadedDocument:
    """Thông tin tổng hợp của một tài liệu đã được nạp vào hệ thống."""

    name: str
    file_type: str
    total_sections: int
    total_chars: int
    chunks: List[DocumentChunk] = field(default_factory=list)


def _clean_text(text: str) -> str:
    """Chuẩn hóa khoảng trắng và loại bỏ ký tự thừa nhưng giữ cấu trúc đoạn."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def _split_text_into_chunks(
    text: str,
    chunk_size: int = DEFAULT_CHUNK_SIZE,
    chunk_overlap: int = DEFAULT_CHUNK_OVERLAP,
) -> List[str]:
    """Tách văn bản thông minh theo đoạn văn và ranh giới câu có gối đầu (overlap)."""
    cleaned = _clean_text(text)
    if not cleaned:
        return []
    if len(cleaned) <= chunk_size:
        return [cleaned]

    paragraphs = [p.strip() for p in cleaned.split("\n\n") if p.strip()]
    chunks: List[str] = []
    current = ""

    for para in paragraphs:
        if len(para) > chunk_size:
            # Đẩy đoạn hiện tại ra trước nếu có
            if current:
                chunks.append(current.strip())
                current = ""
            # Tách đoạn dài theo câu
            sentences = re.split(r"(?<=[.!?…])\s+|\n", para)
            sent_buf = ""
            for sent in sentences:
                sent = sent.strip()
                if not sent:
                    continue
                if len(sent_buf) + len(sent) + 1 <= chunk_size:
                    sent_buf = f"{sent_buf} {sent}".strip()
                else:
                    if sent_buf:
                        chunks.append(sent_buf)
                    # Nếu một câu đơn vẫn quá dài, cắt cứng theo độ dài
                    if len(sent) > chunk_size:
                        step = max(1, chunk_size - chunk_overlap)
                        for start in range(0, len(sent), step):
                            piece = sent[start : start + chunk_size].strip()
                            if piece:
                                chunks.append(piece)
                        sent_buf = ""
                    else:
                        overlap_tail = sent_buf[-chunk_overlap:].strip() if sent_buf else ""
                        sent_buf = f"{overlap_tail} {sent}".strip() if overlap_tail else sent
            if sent_buf:
                current = sent_buf
        else:
            candidate = f"{current}\n\n{para}".strip() if current else para
            if len(candidate) <= chunk_size:
                current = candidate
            else:
                if current:
                    chunks.append(current.strip())
                    overlap_tail = current[-chunk_overlap:].strip()
                    current = f"{overlap_tail}\n\n{para}".strip() if overlap_tail else para
                else:
                    current = para

    if current.strip():
        chunks.append(current.strip())

    return chunks


def _extract_pdf_sections(file_bytes: bytes) -> List[Tuple[str, str]]:
    """Trích xuất văn bản theo từng trang PDF."""
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise RuntimeError(
            "Thiếu thư viện 'pypdf'. Hãy cài đặt bằng lệnh: pip install pypdf"
        ) from exc

    reader = PdfReader(io.BytesIO(file_bytes))
    sections: List[Tuple[str, str]] = []
    for idx, page in enumerate(reader.pages, start=1):
        raw_text = page.extract_text() or ""
        cleaned = _clean_text(raw_text)
        if cleaned:
            sections.append((f"Trang {idx}", cleaned))
    return sections


def _extract_docx_sections(file_bytes: bytes) -> List[Tuple[str, str]]:
    """Trích xuất văn bản từ DOCX và gom nhóm theo tiêu đề (Heading)."""
    try:
        import docx
    except ImportError as exc:
        raise RuntimeError(
            "Thiếu thư viện 'python-docx'. Hãy cài đặt bằng lệnh: pip install python-docx"
        ) from exc

    document = docx.Document(io.BytesIO(file_bytes))
    sections: List[Tuple[str, str]] = []
    current_heading = "Phần mở đầu"
    buffer: List[str] = []

    for para in document.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        style_name = (para.style.name if para.style else "").lower()
        if "heading" in style_name or "title" in style_name:
            if buffer:
                sections.append((current_heading, "\n\n".join(buffer)))
                buffer = []
            current_heading = text[:80]
            buffer.append(text)
        else:
            buffer.append(text)

    # Đọc thêm nội dung bảng (nếu có)
    for table_idx, table in enumerate(document.tables, start=1):
        rows_text: List[str] = []
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if cells:
                rows_text.append(" | ".join(cells))
        if rows_text:
            sections.append((f"Bảng {table_idx}", "\n".join(rows_text)))

    if buffer:
        sections.append((current_heading, "\n\n".join(buffer)))

    return sections


def _extract_markdown_or_text_sections(file_bytes: bytes) -> List[Tuple[str, str]]:
    """Đọc TXT/MD và phân tách theo heading Markdown nếu có."""
    text = ""
    for encoding in ("utf-8-sig", "utf-8", "cp1258", "latin-1"):
        try:
            text = file_bytes.decode(encoding)
            break
        except UnicodeDecodeError:
            continue

    cleaned = _clean_text(text)
    if not cleaned:
        return []

    lines = cleaned.split("\n")
    sections: List[Tuple[str, str]] = []
    current_heading = "Nội dung chính"
    buffer: List[str] = []

    for line in lines:
        heading_match = re.match(r"^(#{1,3})\s+(.+)$", line.strip())
        if heading_match:
            if buffer:
                sections.append((current_heading, "\n".join(buffer).strip()))
                buffer = []
            current_heading = heading_match.group(2).strip()[:80]
            buffer.append(line.strip())
        else:
            buffer.append(line)

    if buffer:
        sections.append((current_heading, "\n".join(buffer).strip()))

    return [(sec, content) for sec, content in sections if content.strip()]


def load_document_from_bytes(
    file_name: str,
    file_bytes: bytes,
    chunk_size: int = DEFAULT_CHUNK_SIZE,
    chunk_overlap: int = DEFAULT_CHUNK_OVERLAP,
) -> LoadedDocument:
    """Đọc tài liệu từ bytes và tách thành danh sách DocumentChunk kèm metadata."""
    ext = Path(file_name).suffix.lower().lstrip(".")

    if ext == "pdf":
        sections = _extract_pdf_sections(file_bytes)
    elif ext == "docx":
        sections = _extract_docx_sections(file_bytes)
    elif ext in ("txt", "md"):
        sections = _extract_markdown_or_text_sections(file_bytes)
    else:
        raise ValueError(f"Định dạng '.{ext}' chưa được hỗ trợ. Hãy dùng PDF, DOCX, TXT hoặc MD.")

    if not sections:
        raise ValueError(
            f"Không trích xuất được nội dung văn bản từ '{file_name}'. "
            "Nếu là file PDF scan dạng ảnh, hãy dùng file PDF có lớp văn bản (text layer)."
        )

    chunks: List[DocumentChunk] = []
    total_chars = 0
    chunk_counter = 1

    for section_label, section_text in sections:
        total_chars += len(section_text)
        pieces = _split_text_into_chunks(
            section_text,
            chunk_size=chunk_size,
            chunk_overlap=chunk_overlap,
        )
        for piece in pieces:
            chunks.append(
                DocumentChunk(
                    chunk_id=f"{file_name}::chunk_{chunk_counter}",
                    doc_name=file_name,
                    section=section_label,
                    text=piece,
                )
            )
            chunk_counter += 1

    return LoadedDocument(
        name=file_name,
        file_type=ext.upper(),
        total_sections=len(sections),
        total_chars=total_chars,
        chunks=chunks,
    )


def load_document_from_path(
    file_path: str | Path,
    chunk_size: int = DEFAULT_CHUNK_SIZE,
    chunk_overlap: int = DEFAULT_CHUNK_OVERLAP,
) -> LoadedDocument:
    """Đọc tài liệu học tập trực tiếp từ đường dẫn cục bộ."""
    path = Path(file_path)
    return load_document_from_bytes(
        file_name=path.name,
        file_bytes=path.read_bytes(),
        chunk_size=chunk_size,
        chunk_overlap=chunk_overlap,
    )
