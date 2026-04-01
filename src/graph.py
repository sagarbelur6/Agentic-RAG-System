import logging
from typing import TypedDict

from langchain_core.language_models import BaseChatModel
from langchain_openai import ChatOpenAI
from langgraph.graph import END, START, StateGraph

from src.config import Config
from src.prompts import (
    ANSWER_QUALITY_PROMPT,
    CONVERSATIONAL_PROMPT,
    GENERATE_PROMPT,
    GRADE_DOCUMENT_PROMPT,
    HALLUCINATION_PROMPT,
    REWRITE_QUERY_PROMPT,
    ROUTE_PROMPT,
)
from src.retriever import HybridRetriever
from src.structured_query import StructuredQueryEngine

logger = logging.getLogger(__name__)


# ── Agent State ──────────────────────────────────────────────────

class AgentState(TypedDict):
    question: str
    original_question: str
    documents: list
    structured_results: str
    generation: str
    route: str
    retry_count: int


# ── Node factory ─────────────────────────────────────────────────

def _build_nodes(
    config: Config,
    retriever: HybridRetriever,
    query_engine: StructuredQueryEngine | None,
    llm: BaseChatModel,
    llm_fast: BaseChatModel,
):
    """Create all graph node functions as closures over shared resources."""

    verbose = config.VERBOSE

    def route_question(state: AgentState) -> dict:
        question = state["question"]
        prompt = ROUTE_PROMPT.format(question=question)
        response = llm_fast.invoke(prompt)
        route = response.content.strip().lower().replace('"', "").replace("'", "")

        valid_routes = {"conversational", "vectorstore", "structured", "hybrid"}
        if route not in valid_routes:
            route = "hybrid"

        if query_engine is None and route in ("structured", "hybrid"):
            route = "vectorstore"

        if verbose:
            print(f"  [Router] Route decided: {route}")

        return {
            "route": route,
            "original_question": question,
            "retry_count": state.get("retry_count", 0),
        }

    def handle_conversational(state: AgentState) -> dict:
        """Handle greetings, small talk, and general questions directly."""
        question = state["question"]
        prompt = CONVERSATIONAL_PROMPT.format(question=question)
        response = llm_fast.invoke(prompt)

        if verbose:
            print(f"  [Conversational] Direct response")

        return {"generation": response.content}

    def retrieve_documents(state: AgentState) -> dict:
        question = state["question"]
        if verbose:
            print(f"  [Retrieve] Searching for: {question[:80]}...")

        docs = retriever.retrieve(question)

        if verbose:
            print(f"  [Retrieve] Found {len(docs)} chunks")

        return {"documents": docs}

    def grade_documents(state: AgentState) -> dict:
        question = state["question"]
        documents = state.get("documents", [])
        if not documents:
            return {"documents": []}

        relevant_docs = []
        for doc in documents:
            prompt = GRADE_DOCUMENT_PROMPT.format(
                question=question,
                document=doc.page_content[:1500],
            )
            response = llm_fast.invoke(prompt)
            grade = response.content.strip().lower()
            if "yes" in grade:
                relevant_docs.append(doc)

        if verbose:
            print(f"  [Grader] {len(relevant_docs)}/{len(documents)} documents deemed relevant")

        return {"documents": relevant_docs}

    def rewrite_query(state: AgentState) -> dict:
        question = state["question"]
        retry_count = state.get("retry_count", 0)

        prompt = REWRITE_QUERY_PROMPT.format(question=question)
        response = llm_fast.invoke(prompt)
        rewritten = response.content.strip()

        if verbose:
            print(f"  [Rewrite] '{question[:50]}...' -> '{rewritten[:50]}...'")

        return {
            "question": rewritten,
            "retry_count": retry_count + 1,
        }

    def query_structured_data(state: AgentState) -> dict:
        question = state.get("original_question", state["question"])

        if query_engine is None:
            return {"structured_results": "No structured data available."}

        if verbose:
            print(f"  [Structured Query] Analyzing tabular data...")

        result = query_engine.query(question)

        if verbose:
            preview = result[:200].replace("\n", " ")
            print(f"  [Structured Query] Result: {preview}...")

        return {"structured_results": result}

    def generate_answer(state: AgentState) -> dict:
        question = state.get("original_question", state["question"])
        documents = state.get("documents", [])
        structured_results = state.get("structured_results", "")

        doc_context_parts = []
        for i, doc in enumerate(documents, 1):
            source = doc.metadata.get("source", "unknown")
            page = doc.metadata.get("page_number", "")
            section = doc.metadata.get("section_title", "")
            header = f"--- Document {i} [Source: {source}"
            if page:
                header += f", Page {page}"
            if section:
                header += f", Section: {section}"
            header += "] ---"
            doc_context_parts.append(f"{header}\n{doc.page_content}")

        document_context = "\n\n".join(doc_context_parts) if doc_context_parts else "No relevant documents were found in the dataset."
        structured_results = structured_results or "No structured data analysis was performed."

        prompt = GENERATE_PROMPT.format(
            document_context=document_context,
            structured_results=structured_results,
            question=question,
        )
        response = llm.invoke(prompt)

        if verbose:
            print(f"  [Generate] Answer produced ({len(response.content)} chars)")

        return {"generation": response.content}

    def grade_generation(state: AgentState) -> dict:
        """Combined hallucination + answer quality check."""
        generation = state.get("generation", "")
        documents = state.get("documents", [])
        question = state.get("original_question", state["question"])

        docs_text = "\n\n".join(d.page_content[:800] for d in documents[:5])

        hall_prompt = HALLUCINATION_PROMPT.format(
            documents=docs_text or "No source documents.",
            generation=generation,
        )
        hall_response = llm_fast.invoke(hall_prompt)
        is_grounded = "grounded" in hall_response.content.strip().lower()

        qual_prompt = ANSWER_QUALITY_PROMPT.format(
            question=question,
            generation=generation,
        )
        qual_response = llm_fast.invoke(qual_prompt)
        is_useful = "useful" in qual_response.content.strip().lower()

        if verbose:
            print(f"  [Grade] Grounded: {is_grounded} | Useful: {is_useful}")

        verdict = "pass" if (is_grounded and is_useful) else "fail"
        return {"generation_grade": verdict}

    return {
        "route_question": route_question,
        "handle_conversational": handle_conversational,
        "retrieve_documents": retrieve_documents,
        "grade_documents": grade_documents,
        "rewrite_query": rewrite_query,
        "query_structured_data": query_structured_data,
        "generate_answer": generate_answer,
        "grade_generation": grade_generation,
    }


# ── Conditional edge functions ───────────────────────────────────

def _decide_after_route(state: AgentState) -> str:
    route = state.get("route", "hybrid")
    if route == "conversational":
        return "handle_conversational"
    if route == "structured":
        return "query_structured_data"
    return "retrieve_documents"


def _decide_after_grading(state: AgentState) -> str:
    documents = state.get("documents", [])
    route = state.get("route", "")
    retry_count = state.get("retry_count", 0)
    max_retries = 2

    has_relevant = len(documents) > 0

    if has_relevant and route == "hybrid":
        return "query_structured_data"
    if has_relevant:
        return "generate_answer"
    if retry_count < max_retries:
        return "rewrite_query"
    if route == "hybrid":
        return "query_structured_data"
    return "generate_answer"


def _decide_after_generation_grade(state: AgentState) -> str:
    grade = state.get("generation_grade", "pass")
    retry_count = state.get("retry_count", 0)
    max_retries = 2

    if grade == "pass":
        return END
    if retry_count < max_retries:
        return "rewrite_query"
    return END


# ── Graph builder ────────────────────────────────────────────────

def build_agent(
    config: Config,
    retriever: HybridRetriever,
    query_engine: StructuredQueryEngine | None,
):
    """Construct and compile the LangGraph agentic RAG workflow."""
    llm = ChatOpenAI(
        model=config.LLM_MODEL,
        temperature=config.LLM_TEMPERATURE,
        api_key=config.openai_api_key,
    )
    llm_fast = ChatOpenAI(
        model=config.LLM_MODEL_FAST,
        temperature=config.LLM_TEMPERATURE,
        api_key=config.openai_api_key,
    )

    nodes = _build_nodes(config, retriever, query_engine, llm, llm_fast)

    workflow = StateGraph(AgentState)

    for name, fn in nodes.items():
        workflow.add_node(name, fn)

    workflow.add_edge(START, "route_question")

    workflow.add_conditional_edges(
        "route_question",
        _decide_after_route,
        {
            "handle_conversational": "handle_conversational",
            "retrieve_documents": "retrieve_documents",
            "query_structured_data": "query_structured_data",
        },
    )

    # Conversational goes straight to END (no grading needed)
    workflow.add_edge("handle_conversational", END)

    workflow.add_edge("retrieve_documents", "grade_documents")

    workflow.add_conditional_edges(
        "grade_documents",
        _decide_after_grading,
        {
            "generate_answer": "generate_answer",
            "query_structured_data": "query_structured_data",
            "rewrite_query": "rewrite_query",
        },
    )

    workflow.add_edge("query_structured_data", "generate_answer")

    workflow.add_edge("rewrite_query", "retrieve_documents")

    workflow.add_edge("generate_answer", "grade_generation")

    workflow.add_conditional_edges(
        "grade_generation",
        _decide_after_generation_grade,
        {
            END: END,
            "rewrite_query": "rewrite_query",
        },
    )

    app = workflow.compile()
    return app
