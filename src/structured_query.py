import logging
import io
import contextlib

import numpy as np
import pandas as pd
from langchain_core.language_models import BaseChatModel

from src.prompts import STRUCTURED_QUERY_PROMPT

logger = logging.getLogger(__name__)

SAFE_BUILTINS = {
    "len": len, "str": str, "int": int, "float": float,
    "list": list, "dict": dict, "tuple": tuple, "set": set,
    "range": range, "enumerate": enumerate, "zip": zip,
    "map": map, "filter": filter,
    "min": min, "max": max, "sum": sum, "sorted": sorted,
    "abs": abs, "round": round, "bool": bool, "type": type,
    "isinstance": isinstance, "hasattr": hasattr, "getattr": getattr,
    "True": True, "False": False, "None": None,
    "ValueError": ValueError, "TypeError": TypeError,
    "KeyError": KeyError, "IndexError": IndexError,
}


class StructuredQueryEngine:
    """Generates and executes pandas queries against loaded DataFrames."""

    def __init__(self, dataframes: dict[str, pd.DataFrame], llm: BaseChatModel):
        self.dataframes = dataframes
        self.llm = llm
        self._schema_info = self._build_schema_info()

    def query(self, question: str) -> str:
        """Answer a question by generating and executing pandas code."""
        code = self._generate_code(question)
        result = self._execute_code(code)
        return result

    def get_schema_summary(self) -> str:
        return self._schema_info

    # ── Code generation ──────────────────────────────────────────

    def _generate_code(self, question: str) -> str:
        prompt = STRUCTURED_QUERY_PROMPT.format(
            dataframe_info=self._schema_info,
            question=question,
        )
        response = self.llm.invoke(prompt)
        code = response.content.strip()

        if "```python" in code:
            code = code.split("```python")[-1]
        if "```" in code:
            code = code.split("```")[0]
        code = code.strip()

        return code

    # ── Safe execution ───────────────────────────────────────────

    def _execute_code(self, code: str) -> str:
        namespace = {
            "__builtins__": SAFE_BUILTINS,
            "pd": pd,
            "np": np,
        }
        namespace.update(self.dataframes)

        stdout_capture = io.StringIO()

        try:
            with contextlib.redirect_stdout(stdout_capture):
                exec(code, namespace)

            if "result" in namespace and namespace["result"] is not None:
                result = namespace["result"]
                if isinstance(result, pd.DataFrame):
                    return result.to_string(index=False, max_rows=50)
                return str(result)

            stdout_output = stdout_capture.getvalue().strip()
            if stdout_output:
                return stdout_output

            return "Query executed but produced no output. The code may need a 'result' variable."

        except Exception as e:
            logger.warning("Pandas execution error: %s\nCode:\n%s", e, code)
            return f"Error executing data query: {type(e).__name__}: {e}"

    # ── Schema introspection ─────────────────────────────────────

    def _build_schema_info(self) -> str:
        parts: list[str] = []

        for name, df in self.dataframes.items():
            col_info = []
            for col in df.columns:
                dtype = str(df[col].dtype)
                non_null = df[col].notna().sum()
                sample_vals = df[col].dropna().head(3).tolist()
                sample_str = ", ".join(str(v) for v in sample_vals)
                col_info.append(f"    - {col} ({dtype}, {non_null} non-null) e.g.: {sample_str}")

            section = (
                f"DataFrame: `{name}`\n"
                f"  Shape: {df.shape[0]} rows x {df.shape[1]} columns\n"
                f"  Columns:\n" + "\n".join(col_info) + "\n"
            )
            parts.append(section)

        return "\n".join(parts)
