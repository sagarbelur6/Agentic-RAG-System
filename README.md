# Agentic RAG System — Multi-Format Enterprise Document Q&A

An AI-powered agent that analyzes and answers questions across **PDFs, Word documents, CSVs, and Excel files** using an advanced Agentic RAG (Retrieval-Augmented Generation) architecture built with **LangChain** and **LangGraph**.

---

## Architecture

```
┌─────────────┐
│   Question   │
└──────┬──────┘
       ▼
┌──────────────┐     "conversational"     ┌───────────────┐
│    Router     │ ────────────────────────►│ Direct Reply   │ ──► END
└──────┬───────┘                          └───────────────┘
       │ "vectorstore" / "hybrid" / "structured"
       ├────────────────────────┐
       ▼                        ▼
┌──────────────┐        ┌───────────────────┐
│   Retrieve    │        │ Structured Query   │
│ (Multi-Query  │        │ (Pandas Agent)     │
│  + Hybrid     │        └─────────┬─────────┘
│  + RRF)       │                  │
└──────┬───────┘                  │
       ▼                          │
┌──────────────┐                  │
│ Grade Docs    │ ── Not relevant → Rewrite Query → Retry (max 2x)
└──────┬───────┘                  │
       ├──────────────────────────┘
       ▼
┌──────────────┐
│   Generate    │ ── Synthesizes answer with citations
└──────┬───────┘    (falls back to general knowledge with disclaimer if no context)
       ▼
┌──────────────┐
│ Grade Answer  │ ── Hallucination + quality check
└──────┬───────┘
       ▼
┌──────────────┐
│    Answer     │
└──────────────┘
```

## Key Features

- **Multi-format ingestion**: PDFs, Word (.docx), CSV, Excel (.xlsx), and images (charts/graphs)
- **Parent-child chunking**: Small chunks for precise retrieval, large parents for rich context
- **Contextual embeddings**: Document metadata prepended to chunks before embedding
- **Hybrid retrieval**: Dense (ChromaDB) + Sparse (BM25) with Reciprocal Rank Fusion
- **Multi-query generation**: LLM generates query variations for broader recall
- **Agentic workflow (LangGraph)**: Router → Retrieve → Grade → Generate → Verify, with retry loops
- **Structured data querying**: LLM-generated pandas code executed safely against DataFrames
- **Hallucination detection**: Verifies answers are grounded in source documents
- **Conversational fallback**: Greetings and general questions answered directly without retrieval
- **General knowledge fallback**: When no dataset context found, uses LLM knowledge with clear disclaimer
- **Index caching**: First run builds and caches the index; subsequent runs load in seconds

---

## Prerequisites

- Python 3.10+
- An OpenAI API key

## Setup

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Set your OpenAI API key — create a .env file:
echo OPENAI_API_KEY=sk-your-key-here > .env

# 3. Run
python main.py
```

## Usage

```bash
python main.py                              # Interactive Q&A bot
python main.py --query "your question"      # Single query, prints answer, exits
python main.py --rebuild                    # Force rebuild index (after changing dataset)
python main.py --no-images                  # Skip image processing for faster build
python main.py --verbose                    # Show agent reasoning steps (router, grader, etc.)
```

| Flag | Description |
|------|-------------|
| `--query "..."` | Run a single question and exit |
| `--rebuild` | Force rebuild the vector index from scratch |
| `--no-images` | Skip image description via vision model |
| `--verbose` | Show agent reasoning steps in the terminal |

---

## Project Structure

```
Assignment/
├── dataset/                        # Data files (auto-discovered by the system)
│   ├── Annual_Compliance_Report_2024.pdf
│   ├── Company_Policy_Handbook.pdf
│   ├── Internal_Audit_Notes.docx
│   ├── Management_Communications.docx
│   ├── employee_records.csv
│   ├── compliance_violations_log.csv
│   ├── financial_transactions.xlsx
│   ├── vendor_assessments.xlsx
│   └── *.png (chart images)
│
├── src/
│   ├── __init__.py
│   ├── config.py                   # Configuration (models, chunk sizes, paths)
│   ├── prompts.py                  # All LLM prompt templates
│   ├── loader.py                   # Multi-format document loader
│   ├── chunker.py                  # Parent-child chunking with contextual metadata
│   ├── retriever.py                # Hybrid retriever (ChromaDB + BM25 + RRF)
│   ├── structured_query.py         # Safe pandas query execution engine
│   └── graph.py                    # LangGraph agentic RAG workflow
│
├── main.py                         # Entry point
├── generate_dataset.py             # Script to regenerate sample data from scratch
├── sample_questions/questions.txt  # 20 sample questions to test with
├── requirements.txt                # Python dependencies
├── .env.example                    # Environment variable template
├── .gitignore                      # Excludes .env, chroma_db/, __pycache__/
└── README.md
```

---

## How It Works

### 1. Document Loading (`loader.py`)
- **PDFs**: Text + table extraction page-by-page using PyMuPDF
- **Word docs**: Section-aware parsing with heading detection and table extraction
- **CSV/Excel**: Loaded as pandas DataFrames with automatic schema introspection
- **Images**: Described using GPT-4o vision model, stored as searchable text chunks

### 2. Chunking Strategy (`chunker.py`)
- **Parent chunks** (~1500 tokens): Large context windows returned to the LLM
- **Child chunks** (~500 tokens): Small, precise chunks used for search indexing
- **Tables and images**: Kept as single chunks (no further splitting)
- **Contextual prefix**: Each chunk is prepended with `[Source: filename, Page X, Section: Y]` before embedding — this improves retrieval accuracy

### 3. Hybrid Retrieval (`retriever.py`)
- **Multi-query**: LLM generates 3 alternative phrasings of the user's question
- **Dense search**: Semantic similarity via ChromaDB (OpenAI embeddings)
- **Sparse search**: Keyword matching via BM25
- **Reciprocal Rank Fusion (RRF)**: Merges dense and sparse ranked lists into one
- **Parent expansion**: Retrieves the larger parent chunk for richer context

### 4. Agentic RAG Workflow (`graph.py`)
A LangGraph state machine with these nodes:
- **Router**: Classifies the question → conversational / vectorstore / structured / hybrid
- **Conversational Handler**: Responds directly to greetings and general questions (no retrieval)
- **Retriever**: Runs the full hybrid retrieval pipeline
- **Document Grader**: LLM filters out irrelevant documents
- **Query Rewriter**: Rewrites the question if retrieval quality is poor (max 2 retries)
- **Structured Query**: Generates and executes pandas code for tabular data
- **Answer Generator**: Synthesizes a cited answer; falls back to general knowledge with disclaimer when no context found
- **Generation Grader**: Checks for hallucination and answer quality

### 5. Structured Data Querying (`structured_query.py`)
- DataFrames schemas (columns, types, sample values) are passed to the LLM dynamically
- LLM generates pandas code to answer the question
- Code executes in a sandboxed namespace with restricted builtins
- No hardcoded queries — fully dynamic based on available data

### 6. Fallback Strategy
| Scenario | Behavior |
|----------|----------|
| Greeting / small talk | Direct LLM response, no retrieval |
| Dataset has relevant context | Grounded answer with source citations |
| Partial context found | Answers from available data, flags what's missing |
| No context in dataset | Uses LLM general knowledge with explicit disclaimer |

---

## Sample Questions

See `sample_questions/questions.txt` for 20 ready-to-use test questions, including:

```
What are the compliance issues for NovaCrest Financial Services?
Which entities are classified as HIGH risk and why?
How many employees have not completed their annual training?
What are the AML violations found in the audit?
Which vendors have no risk assessment on file?
What is the total estimated fine exposure across all entities?
```

---

## Regenerating the Dataset

The `dataset/` folder comes pre-populated. To regenerate from scratch:

```bash
pip install matplotlib fpdf2 python-docx openpyxl pandas pillow
python generate_dataset.py
```

This creates all 12 files: 2 PDFs, 2 Word docs, 2 CSVs, 2 Excel files, and 4 chart images.
