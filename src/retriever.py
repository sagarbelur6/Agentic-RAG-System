import json
import logging
import pickle
import re
import shutil
from pathlib import Path

import numpy as np
from langchain_chroma import Chroma
from langchain_core.documents import Document
from langchain_core.embeddings import Embeddings
from langchain_core.language_models import BaseChatModel
from rank_bm25 import BM25Okapi

from src.config import Config
from src.prompts import MULTI_QUERY_PROMPT

logger = logging.getLogger(__name__)

CACHE_FILE = "index_cache.pkl"


def _tokenize(text: str) -> list[str]:
    return re.findall(r"\w+", text.lower())


class HybridRetriever:
    """Combines dense (ChromaDB) + sparse (BM25) retrieval with
    multi-query generation and reciprocal rank fusion."""

    def __init__(self, config: Config, embeddings: Embeddings, llm: BaseChatModel):
        self.config = config
        self.embeddings = embeddings
        self.llm = llm
        self.vectorstore: Chroma | None = None
        self.bm25: BM25Okapi | None = None
        self.bm25_chunks: list[Document] = []
        self.parent_store: dict[str, Document] = {}

    # ── Persistence ──────────────────────────────────────────────

    def has_cached_index(self) -> bool:
        cache_path = self.config.CHROMA_DIR / CACHE_FILE
        chroma_exists = (self.config.CHROMA_DIR / "chroma.sqlite3").exists()
        return cache_path.exists() and chroma_exists

    def load_cached_index(self) -> None:
        """Load persisted ChromaDB + BM25 + parent store from disk."""
        self.vectorstore = Chroma(
            persist_directory=str(self.config.CHROMA_DIR),
            embedding_function=self.embeddings,
            collection_name="rag_collection",
        )

        cache_path = self.config.CHROMA_DIR / CACHE_FILE
        with open(cache_path, "rb") as f:
            cache = pickle.load(f)

        self.parent_store = cache["parent_store"]
        self.bm25_chunks = cache["bm25_chunks"]
        tokenized_corpus = cache.get("bm25_tokenized")

        if tokenized_corpus is None:
            tokenized_corpus = [_tokenize(c.page_content) for c in self.bm25_chunks]

        self.bm25 = BM25Okapi(tokenized_corpus)

    # ── Index building ───────────────────────────────────────────

    def build_index(
        self,
        child_chunks: list[Document],
        parent_store: dict[str, Document],
    ) -> None:
        """Build both dense and sparse indices from child chunks."""
        self.parent_store = parent_store

        persist_dir = str(self.config.CHROMA_DIR)
        chroma_path = self.config.CHROMA_DIR
        if chroma_path.exists():
            shutil.rmtree(chroma_path)

        self.vectorstore = Chroma.from_documents(
            documents=child_chunks,
            embedding=self.embeddings,
            persist_directory=persist_dir,
            collection_name="rag_collection",
        )

        self.bm25_chunks = list(child_chunks)
        tokenized_corpus = [_tokenize(c.page_content) for c in child_chunks]
        self.bm25 = BM25Okapi(tokenized_corpus)

        cache_path = Path(persist_dir) / CACHE_FILE
        with open(cache_path, "wb") as f:
            pickle.dump({
                "parent_store": parent_store,
                "bm25_chunks": child_chunks,
                "bm25_tokenized": tokenized_corpus,
            }, f)

    # ── Retrieval pipeline ───────────────────────────────────────

    def retrieve(self, question: str) -> list[Document]:
        """Full retrieval pipeline: multi-query -> hybrid search -> RRF -> parent expansion."""
        queries = self._generate_multi_queries(question)
        queries.insert(0, question)

        all_dense_results: list[list[Document]] = []
        all_sparse_results: list[list[Document]] = []

        for q in queries:
            dense = self._dense_search(q, k=self.config.TOP_K_PER_QUERY)
            sparse = self._sparse_search(q, k=self.config.TOP_K_PER_QUERY)
            all_dense_results.append(dense)
            all_sparse_results.append(sparse)

        all_result_lists = all_dense_results + all_sparse_results
        fused = self._reciprocal_rank_fusion(all_result_lists)

        expanded = self._expand_to_parents(fused[: self.config.FINAL_TOP_K])
        return expanded

    # ── Search methods ───────────────────────────────────────────

    def _dense_search(self, query: str, k: int = 10) -> list[Document]:
        if not self.vectorstore:
            return []
        try:
            return self.vectorstore.similarity_search(query, k=k)
        except Exception as e:
            logger.warning("Dense search error: %s", e)
            return []

    def _sparse_search(self, query: str, k: int = 10) -> list[Document]:
        if not self.bm25 or not self.bm25_chunks:
            return []
        tokens = _tokenize(query)
        if not tokens:
            return []
        scores = self.bm25.get_scores(tokens)
        top_indices = np.argsort(scores)[::-1][:k]
        return [self.bm25_chunks[i] for i in top_indices if scores[i] > 0]

    # ── Multi-query generation ───────────────────────────────────

    def _generate_multi_queries(self, question: str) -> list[str]:
        try:
            prompt = MULTI_QUERY_PROMPT.format(
                n=self.config.MULTI_QUERY_COUNT, question=question,
            )
            response = self.llm.invoke(prompt)
            lines = [
                line.strip()
                for line in response.content.strip().split("\n")
                if line.strip()
            ]
            return lines[: self.config.MULTI_QUERY_COUNT]
        except Exception as e:
            logger.warning("Multi-query generation failed: %s", e)
            return []

    # ── Reciprocal Rank Fusion ───────────────────────────────────

    def _reciprocal_rank_fusion(
        self,
        result_lists: list[list[Document]],
        k: int = 60,
    ) -> list[Document]:
        """Merge multiple ranked lists using RRF scoring."""
        doc_scores: dict[str, float] = {}
        doc_map: dict[str, Document] = {}

        for results in result_lists:
            for rank, doc in enumerate(results):
                doc_id = doc.metadata.get("chunk_id", id(doc))
                doc_scores[doc_id] = doc_scores.get(doc_id, 0) + 1.0 / (rank + k)
                doc_map[doc_id] = doc

        sorted_ids = sorted(doc_scores, key=lambda x: doc_scores[x], reverse=True)
        return [doc_map[did] for did in sorted_ids]

    # ── Parent document expansion ────────────────────────────────

    def _expand_to_parents(self, chunks: list[Document]) -> list[Document]:
        """Replace child chunks with their parent chunks for richer context."""
        seen_parents: set[str] = set()
        expanded: list[Document] = []

        for chunk in chunks:
            parent_id = chunk.metadata.get("parent_id")
            if parent_id and parent_id in self.parent_store:
                if parent_id not in seen_parents:
                    seen_parents.add(parent_id)
                    parent = self.parent_store[parent_id]
                    expanded.append(parent)
            else:
                chunk_id = chunk.metadata.get("chunk_id", "")
                if chunk_id not in seen_parents:
                    seen_parents.add(chunk_id)
                    expanded.append(chunk)

        return expanded
