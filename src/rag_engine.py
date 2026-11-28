"""Bộ máy RAG (Retrieval-Augmented Generation) kết hợp TF-IDF và Vector Embeddings."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Dict, List, Optional

import numpy as np
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

from src.config import LLMConfig, PROVIDER_GEMINI, PROVIDER_OPENAI
from src.document_loader import DocumentChunk, LoadedDocument


@dataclass
class RetrievedChunk:
    """Đoạn văn được truy xuất kèm điểm tương đồng (0.0 -> 1.0)."""

    chunk: DocumentChunk
    score: float


class RAGKnowledgeBase:
    """Kho tri thức RAG hỗ trợ Hybrid Retrieval (Dense Embeddings + TF-IDF)."""

    def __init__(self) -> None:
        self.documents: Dict[str, LoadedDocument] = {}
        self.chunks: List[DocumentChunk] = []

        # Chỉ mục TF-IDF cục bộ (luôn sẵn sàng, hoạt động offline)
        self._vectorizer: Optional[TfidfVectorizer] = None
        self._tfidf_matrix = None

        # Bộ đệm dense embeddings theo provider (tránh gọi API lặp lại tốn phí)
        self._dense_provider: str = ""
        self._dense_matrix: Optional[np.ndarray] = None
        self._dense_chunk_ids: List[str] = []

    @property
    def is_empty(self) -> bool:
        return len(self.chunks) == 0

    def list_document_names(self) -> List[str]:
        return list(self.documents.keys())

    def add_document(self, doc: LoadedDocument) -> None:
        """Thêm hoặc cập nhật một tài liệu vào kho tri thức và lập chỉ mục lại."""
        self.documents[doc.name] = doc
        self._rebuild_index()

    def remove_document(self, doc_name: str) -> None:
        """Xóa một tài liệu khỏi kho tri thức."""
        if doc_name in self.documents:
            del self.documents[doc_name]
            self._rebuild_index()

    def clear(self) -> None:
        """Xóa toàn bộ kho tri thức."""
        self.documents.clear()
        self.chunks.clear()
        self._vectorizer = None
        self._tfidf_matrix = None
        self._invalidate_dense_cache()

    def _invalidate_dense_cache(self) -> None:
        self._dense_provider = ""
        self._dense_matrix = None
        self._dense_chunk_ids = []

    def _rebuild_index(self) -> None:
        """Xây dựng lại danh sách chunks và ma trận TF-IDF."""
        self.chunks = []
        for doc in self.documents.values():
            self.chunks.extend(doc.chunks)

        self._invalidate_dense_cache()

        if not self.chunks:
            self._vectorizer = None
            self._tfidf_matrix = None
            return

        corpus = [f"{c.section}\n{c.text}" for c in self.chunks]
        self._vectorizer = TfidfVectorizer(
            lowercase=True,
            token_pattern=r"(?u)\b\w+\b",
            ngram_range=(1, 2),
            sublinear_tf=True,
        )
        self._tfidf_matrix = self._vectorizer.fit_transform(corpus)

    def _embed_texts_via_api(self, texts: List[str], config: LLMConfig) -> Optional[np.ndarray]:
        """Tính vector embedding qua Gemini hoặc OpenAI API; trả về None nếu lỗi/offline."""
        if not config.api_key or config.provider not in (PROVIDER_GEMINI, PROVIDER_OPENAI):
            return None

        try:
            if config.provider == PROVIDER_GEMINI:
                from google import genai

                client = genai.Client(api_key=config.api_key)
                vectors: List[List[float]] = []
                # Thử các model embedding phổ biến của Gemini
                embed_models = ["gemini-embedding-001", "text-embedding-004"]
                selected_model = None
                for candidate in embed_models:
                    try:
                        probe = client.models.embed_content(
                            model=candidate,
                            contents=texts[0][:2000],
                        )
                        if probe.embeddings and probe.embeddings[0].values:
                            selected_model = candidate
                            vectors.append(list(probe.embeddings[0].values))
                            break
                    except Exception:
                        continue

                if not selected_model:
                    return None

                for text in texts[1:]:
                    resp = client.models.embed_content(
                        model=selected_model,
                        contents=text[:2000],
                    )
                    vectors.append(list(resp.embeddings[0].values))

                mat = np.array(vectors, dtype=np.float32)
                norms = np.linalg.norm(mat, axis=1, keepdims=True)
                norms[norms == 0] = 1.0
                return mat / norms

            if config.provider == PROVIDER_OPENAI:
                from openai import OpenAI

                client = OpenAI(api_key=config.api_key)
                trimmed = [t[:4000] for t in texts]
                resp = client.embeddings.create(
                    model="text-embedding-3-small",
                    input=trimmed,
                )
                vectors = [item.embedding for item in resp.data]
                mat = np.array(vectors, dtype=np.float32)
                norms = np.linalg.norm(mat, axis=1, keepdims=True)
                norms[norms == 0] = 1.0
                return mat / norms
        except Exception:
            return None

        return None

    def _ensure_dense_index(self, config: Optional[LLMConfig]) -> bool:
        """Đảm bảo dense embeddings đã được tính nếu người dùng bật API provider."""
        if not config or not config.api_key or config.provider not in (PROVIDER_GEMINI, PROVIDER_OPENAI):
            return False

        current_ids = [c.chunk_id for c in self.chunks]
        if (
            self._dense_matrix is not None
            and self._dense_provider == config.provider
            and self._dense_chunk_ids == current_ids
        ):
            return True

        # Giới hạn embed trực tiếp nếu tài liệu cực lớn để giữ tốc độ phản hồi tốt
        if len(self.chunks) > 120:
            return False

        corpus = [f"{c.section}\n{c.text}" for c in self.chunks]
        mat = self._embed_texts_via_api(corpus, config)
        if mat is None:
            return False

        self._dense_provider = config.provider
        self._dense_matrix = mat
        self._dense_chunk_ids = current_ids
        return True

    def retrieve(
        self,
        query: str,
        top_k: int = 4,
        doc_filter: Optional[str] = None,
        config: Optional[LLMConfig] = None,
    ) -> List[RetrievedChunk]:
        """Truy xuất top-k đoạn văn liên quan nhất đến câu hỏi của người học."""
        if self.is_empty or self._vectorizer is None or self._tfidf_matrix is None:
            return []

        cleaned_query = query.strip()
        if not cleaned_query:
            return []

        # 1. Tính điểm TF-IDF Cosine Similarity
        q_vec = self._vectorizer.transform([cleaned_query])
        tfidf_scores = cosine_similarity(q_vec, self._tfidf_matrix).flatten()

        # Cộng điểm thưởng nhẹ nếu từ khóa xuất hiện trực tiếp trong tên mục (section)
        query_tokens = set(re.findall(r"(?u)\b\w{2,}\b", cleaned_query.lower()))
        title_bonus = np.zeros(len(self.chunks), dtype=np.float32)
        if query_tokens:
            for idx, chunk in enumerate(self.chunks):
                sec_tokens = set(re.findall(r"(?u)\b\w{2,}\b", chunk.section.lower()))
                overlap = len(query_tokens & sec_tokens)
                if overlap:
                    title_bonus[idx] = min(0.15, 0.05 * overlap)

        combined_scores = tfidf_scores + title_bonus

        # 2. Kết hợp Hybrid Search nếu Dense Embeddings khả dụng
        if self._ensure_dense_index(config) and self._dense_matrix is not None and config is not None:
            q_dense = self._embed_texts_via_api([cleaned_query], config)
            if q_dense is not None:
                dense_scores = np.dot(self._dense_matrix, q_dense[0])
                dense_scores = np.clip(dense_scores, 0.0, 1.0)
                combined_scores = 0.70 * dense_scores + 0.30 * np.clip(combined_scores, 0.0, 1.0)

        # 3. Lọc theo tài liệu (nếu người dùng chọn)
        candidate_indices = [
            idx
            for idx, chunk in enumerate(self.chunks)
            if (not doc_filter or doc_filter == "Tất cả tài liệu" or chunk.doc_name == doc_filter)
        ]

        if not candidate_indices:
            return []

        ranked = sorted(candidate_indices, key=lambda i: float(combined_scores[i]), reverse=True)

        results: List[RetrievedChunk] = []
        for idx in ranked[:top_k]:
            score = float(np.clip(combined_scores[idx], 0.0, 1.0))
            results.append(RetrievedChunk(chunk=self.chunks[idx], score=score))

        return results

    def get_chunks_for_study_tools(
        self,
        doc_filter: Optional[str] = None,
        topic: str = "",
        max_chars: int = 12000,
        config: Optional[LLMConfig] = None,
    ) -> List[DocumentChunk]:
        """Chọn tập đoạn văn đại diện để tạo Flashcards hoặc Quiz phủ đều nội dung."""
        if self.is_empty:
            return []

        if topic.strip():
            retrieved = self.retrieve(
                query=topic.strip(),
                top_k=12,
                doc_filter=doc_filter,
                config=config,
            )
            selected: List[DocumentChunk] = []
            total = 0
            for item in retrieved:
                if total + item.chunk.char_count > max_chars and selected:
                    break
                selected.append(item.chunk)
                total += item.chunk.char_count
            return selected

        pool = [
            c
            for c in self.chunks
            if (not doc_filter or doc_filter == "Tất cả tài liệu" or c.doc_name == doc_filter)
        ]
        if not pool:
            return []

        # Lấy mẫu rải đều trên toàn tài liệu nếu nội dung vượt quá giới hạn ký tự
        total_pool_chars = sum(c.char_count for c in pool)
        if total_pool_chars <= max_chars:
            return pool

        step = max(1, len(pool) // 14)
        selected = []
        total = 0
        for idx in range(0, len(pool), step):
            chunk = pool[idx]
            if total + chunk.char_count > max_chars and selected:
                break
            selected.append(chunk)
            total += chunk.char_count
        return selected

    def get_suggested_questions(self, limit: int = 4) -> List[str]:
        """Sinh gợi ý câu hỏi nhanh từ tiêu đề các mục trong tài liệu đã tải lên."""
        if self.is_empty:
            return [
                "Tóm tắt các khái niệm cốt lõi trong tài liệu này.",
                "Giải thích nguyên lý quan trọng nhất kèm ví dụ thực tế.",
                "So sánh các phương pháp được đề cập trong bài học.",
                "Những điểm nào dễ nhầm lẫn cần lưu ý khi ôn thi?",
            ]

        seen_sections: List[str] = []
        for chunk in self.chunks:
            sec = re.sub(r"^\d+[\.\)]\s*", "", chunk.section).strip()
            if (
                sec
                and sec not in seen_sections
                and not sec.lower().startswith(("trang ", "phần mở đầu", "nội dung chính", "bảng "))
            ):
                seen_sections.append(sec)

        prompts: List[str] = []
        templates = [
            "Giải thích chi tiết về {sec} dựa trên tài liệu?",
            "Tóm tắt các ý trọng tâm của phần {sec}?",
            "Cho ví dụ minh họa dễ hiểu về {sec}?",
            "Những điểm cần nhớ khi ôn tập phần {sec} là gì?",
        ]

        for idx, sec in enumerate(seen_sections[:limit]):
            prompts.append(templates[idx % len(templates)].format(sec=sec))

        while len(prompts) < limit:
            fallback = [
                "Tóm tắt toàn bộ nội dung chính của tài liệu đang học?",
                "Liệt kê các khái niệm và thuật ngữ quan trọng nhất trong tài liệu?",
                "Đặt cho tôi 3 câu hỏi tự kiểm tra kiến thức từ tài liệu này?",
                "Lập dàn ý ôn tập nhanh theo nội dung tài liệu đã tải lên?",
            ]
            candidate = fallback[len(prompts) % len(fallback)]
            if candidate not in prompts:
                prompts.append(candidate)
            else:
                break

        return prompts[:limit]

    def get_stats(self) -> Dict[str, int]:
        """Trả về thống kê ngắn gọn về kho tri thức."""
        return {
            "num_docs": len(self.documents),
            "num_chunks": len(self.chunks),
            "total_chars": sum(d.total_chars for d in self.documents.values()),
        }
