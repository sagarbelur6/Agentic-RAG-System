import os
from pathlib import Path


class Config:
    DATASET_DIR: Path = Path("dataset")
    CHROMA_DIR: Path = Path("chroma_db")

    LLM_MODEL: str = "gpt-4o"
    LLM_MODEL_FAST: str = "gpt-4o-mini"
    EMBEDDING_MODEL: str = "text-embedding-3-small"
    LLM_TEMPERATURE: float = 0

    PARENT_CHUNK_SIZE: int = 1500
    PARENT_CHUNK_OVERLAP: int = 200
    CHILD_CHUNK_SIZE: int = 500
    CHILD_CHUNK_OVERLAP: int = 50

    TOP_K_PER_QUERY: int = 10
    MULTI_QUERY_COUNT: int = 3
    FINAL_TOP_K: int = 8
    MAX_RETRIES: int = 2

    PROCESS_IMAGES: bool = False
    VERBOSE: bool = True

    SUPPORTED_EXTENSIONS: dict = {
        "pdf": [".pdf"],
        "word": [".docx", ".doc"],
        "csv": [".csv"],
        "excel": [".xlsx", ".xls"],
        "image": [".png", ".jpg", ".jpeg", ".gif", ".webp"],
    }

    @property
    def openai_api_key(self) -> str:
        key = os.getenv("OPENAI_API_KEY", "")
        if not key:
            raise ValueError(
                "OPENAI_API_KEY not found. Set it in a .env file or as an environment variable."
            )
        return key
