import logging
import uuid

from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_core.documents import Document

from src.config import Config

logger = logging.getLogger(__name__)


class DocumentChunker:
    """Creates parent-child chunks with contextual metadata."""

    def __init__(self, config: Config):
        self.config = config
        self.parent_splitter = RecursiveCharacterTextSplitter(
            chunk_size=config.PARENT_CHUNK_SIZE,
            chunk_overlap=config.PARENT_CHUNK_OVERLAP,
            separators=["\n\n", "\n", ". ", " ", ""],
            length_function=len,
        )
        self.child_splitter = RecursiveCharacterTextSplitter(
            chunk_size=config.CHILD_CHUNK_SIZE,
            chunk_overlap=config.CHILD_CHUNK_OVERLAP,
            separators=["\n\n", "\n", ". ", " ", ""],
            length_function=len,
        )

    def create_chunks(
        self, documents: list[Document]
    ) -> tuple[dict[str, Document], list[Document]]:
        """Split documents into parent and child chunks.

        Returns:
            (parent_store, child_chunks) where parent_store maps
            parent_id → Document, and child_chunks are small chunks
            linked to parents via metadata["parent_id"].
        """
        parent_store: dict[str, Document] = {}
        child_chunks: list[Document] = []

        for doc in documents:
            if doc.metadata.get("element_type") == "table":
                chunk = self._make_table_chunk(doc)
                pid = chunk.metadata["chunk_id"]
                parent_store[pid] = chunk
                child_chunks.append(chunk)
                continue

            if doc.metadata.get("element_type") == "image_description":
                chunk = self._make_image_chunk(doc)
                pid = chunk.metadata["chunk_id"]
                parent_store[pid] = chunk
                child_chunks.append(chunk)
                continue

            parents = self.parent_splitter.split_documents([doc])
            for parent in parents:
                parent_id = str(uuid.uuid4())
                context_prefix = self._build_context_prefix(parent)

                parent.metadata = {
                    **doc.metadata,
                    "chunk_id": parent_id,
                    "chunk_type": "parent",
                }
                parent_store[parent_id] = parent

                children = self.child_splitter.split_documents([parent])

                if not children:
                    child = Document(
                        page_content=f"{context_prefix}\n{parent.page_content}",
                        metadata={
                            **doc.metadata,
                            "chunk_id": str(uuid.uuid4()),
                            "parent_id": parent_id,
                            "chunk_type": "child",
                        },
                    )
                    child_chunks.append(child)
                    continue

                for child in children:
                    child.page_content = f"{context_prefix}\n{child.page_content}"
                    child.metadata = {
                        **doc.metadata,
                        "chunk_id": str(uuid.uuid4()),
                        "parent_id": parent_id,
                        "chunk_type": "child",
                    }
                    child_chunks.append(child)

        logger.info(
            "Chunking complete: %d parents, %d children",
            len(parent_store), len(child_chunks),
        )
        return parent_store, child_chunks

    # ── Helpers ──────────────────────────────────────────────────

    def _build_context_prefix(self, doc: Document) -> str:
        """Build a contextual prefix from document metadata for richer embeddings."""
        parts: list[str] = []
        source = doc.metadata.get("source", "")
        if source:
            parts.append(f"[Source: {source}")
            page = doc.metadata.get("page_number")
            if page:
                parts[-1] += f", Page {page}"
            section = doc.metadata.get("section_title")
            if section:
                parts[-1] += f", Section: {section}"
            parts[-1] += "]"
        return " ".join(parts)

    def _make_table_chunk(self, doc: Document) -> Document:
        """Wrap a table document as a single chunk (no further splitting)."""
        prefix = self._build_context_prefix(doc)
        chunk_id = str(uuid.uuid4())
        return Document(
            page_content=f"{prefix}\n[Table]\n{doc.page_content}",
            metadata={
                **doc.metadata,
                "chunk_id": chunk_id,
                "parent_id": chunk_id,
                "chunk_type": "table",
            },
        )

    def _make_image_chunk(self, doc: Document) -> Document:
        """Wrap an image description as a single chunk."""
        prefix = self._build_context_prefix(doc)
        chunk_id = str(uuid.uuid4())
        return Document(
            page_content=f"{prefix}\n[Image Description]\n{doc.page_content}",
            metadata={
                **doc.metadata,
                "chunk_id": chunk_id,
                "parent_id": chunk_id,
                "chunk_type": "image",
            },
        )
