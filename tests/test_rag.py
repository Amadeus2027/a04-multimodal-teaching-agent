"""Deterministic checks for retrieval. No network, credentials or corpus required."""
from importlib.util import find_spec
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

from services.rag_service import LocalRAGService


class RetrievalTests(unittest.TestCase):
    def setUp(self):
        self.rag = LocalRAGService(None)

    def test_scope_and_global_switch(self):
        self.rag.add_document("a", "a.txt", "导数\n定义，函数的局部变化率。", "text")
        self.rag.add_document("b", "b.txt", "导数\n定义，另一份材料。", "text")
        self.rag.add_global_document("g.txt", "导数\n定义，来自公共教材。", "text")
        self.assertEqual([h["source_name"] for h in self.rag.search("a", "导数")],
                         ["a.txt", "g.txt"])
        hits = self.rag.search("a", "导数", include_global=False)
        self.assertEqual([h["source_name"] for h in hits], ["a.txt"])

    def test_no_match_and_blank_query(self):
        self.rag.add_global_document("g.txt", "定积分\n性质，交换上下限。", "text")
        self.assertEqual(self.rag.search("a", "导数"), [])
        self.assertEqual(self.rag.search("a", "  "), [])

    def test_slice_overlap(self):
        text = "".join(chr(0x4e00 + i) for i in range(661))
        chunks = self.rag._slice_text(text)
        self.assertEqual(chunks, [text[:360], text[300:660], text[600:]])

    def test_type_preference_can_change_order(self):
        self.rag.add_document("a", "notes", "导数\n定义，瞬时变化率。", "text")
        self.rag.add_global_document("book", "导数\n例题，求切线。", "text")
        self.assertEqual(self.rag.search("a", "导数", top_k=1)[0]["source_name"], "notes")
        hits = self.rag.search("a", "导数", query_hints={"desired_chunk_types": ["case"]})
        self.assertEqual([(h["source_name"], h["score"]) for h in hits],
                         [("book", 0.43), ("notes", 0.38)])

    def test_duplicate_and_per_source_limit(self):
        for i in (1, 1, 2, 3):
            self.rag.add_global_document("book", f"导数\n例题，第{i}题。", "text")
        self.rag.add_global_document("other", "导数\n例题，第4题。", "text")
        hits = self.rag.search("a", "导数")
        self.assertEqual([h["source_name"] for h in hits], ["book", "book", "other"])
        self.assertEqual(len({h["text"] for h in hits}), 3)

    def test_hybrid_merge_with_fixed_vector_scores(self):
        # Control vector ranks and scores to test fusion independently of the model.
        for sid in ("b", "a"):
            self.rag.add_document(sid, sid, "导数\n例题，求切线。", "text")
        self.rag.metadata = self.rag.fallback_metadata.copy()
        self.rag.index = Mock(ntotal=2)
        self.rag.index.search.return_value = ([[0.9, 0.5]], [[0, 1]])
        with patch.object(self.rag, "_embed", return_value=[[1.0]]):
            hits = self.rag.search("a", "导数 例题", query_hints={"desired_chunk_types": ["case"]})
        self.assertEqual(len(hits), 1)
        self.assertEqual(hits[0]["source_name"], "a")
        self.assertEqual(hits[0]["score"], 0.8)  # .68 * .5 + .32 + .08 + .06

    @unittest.skipUnless(find_spec("faiss"), "requires faiss-cpu")
    def test_faiss_upgrade_and_reload(self):
        import numpy as np

        with TemporaryDirectory() as temp:
            rag = LocalRAGService(Path(temp))
            rag.add_global_document_fallback("book", "导数\n定义，瞬时变化率。", "text")
            vector = np.eye(1, 384, dtype="float32")
            with patch.object(rag, "_ensure_embedding_model", return_value=True), \
                    patch.object(rag, "_embed", return_value=vector):
                self.assertEqual(rag.upgrade_scope_to_vector(rag.global_session_id), 1)
                self.assertEqual(rag.upgrade_scope_to_vector(rag.global_session_id), 0)
            restored = LocalRAGService(Path(temp))
            with patch.object(restored, "_embed", return_value=vector):
                hits = restored.search("a", "导数")
            self.assertEqual([h["score"] for h in hits], [1.03])


if __name__ == "__main__":
    unittest.main()
