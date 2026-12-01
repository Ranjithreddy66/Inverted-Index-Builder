import re
from collections import Counter, defaultdict

import pandas as pd
import streamlit as st
from io import BytesIO
import csv
import json
import xml.etree.ElementTree as ET

# Optional format readers. Install the packages listed in requirements.txt.


# -------------------- PAGE CONFIG --------------------
st.set_page_config(
    page_title="Inverted Index Builder",
    page_icon="🔎",
    layout="wide",
    initial_sidebar_state="expanded",
)

# -------------------- SIMPLE, CLEAN STYLING --------------------
st.markdown(
    """
    <style>
    .stApp {
        background: #111315;
        color: #f3f4f6;
    }
    [data-testid="stHeader"] {
        background: rgba(17, 19, 21, 0.95);
    }
    [data-testid="stSidebar"] {
        background: #1b1d20;
    }
    .block-container {
        padding-top: 2rem;
        padding-bottom: 3rem;
        max-width: 1200px;
    }
    .hero {
        padding: 1.7rem 2rem;
        border-radius: 18px;
        background: linear-gradient(110deg, #202124, #303238);
        border: 1px solid #41444b;
        color: #ffffff;
        margin-bottom: 1.4rem;
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.28);
    }
    .hero h1 {
        color: #ffffff !important;
        margin: 0;
        font-size: 2.15rem;
    }
    .hero p {
        color: #d1d5db !important;
        margin: .5rem 0 0 0;
        font-size: 1rem;
    }
    div[data-testid="stMetric"] {
        background: #202226;
        border: 1px solid #3b3f46;
        padding: 1rem;
        border-radius: 14px;
        box-shadow: 0 3px 12px rgba(0, 0, 0, .18);
    }
    div[data-testid="stMetric"] label,
    div[data-testid="stMetric"] [data-testid="stMetricValue"] {
        color: #f9fafb !important;
    }
    .section-label {
        color: #a5b4fc;
        font-weight: 700;
        letter-spacing: .04em;
        text-transform: uppercase;
        font-size: .78rem;
        margin-bottom: .25rem;
    }
    .result-card {
        background: #202226;
        color: #f3f4f6;
        border: 1px solid #3b3f46;
        border-left: 5px solid #818cf8;
        border-radius: 12px;
        padding: 1rem 1.2rem;
        margin: .6rem 0;
    }
    .small-note {
        color: #cbd5e1 !important;
        font-size: .9rem;
    }
    [data-testid="stDataFrame"],
    [data-testid="stTable"] {
        background: #202226;
        border-radius: 10px;
    }
    hr {
        border-color: #3b3f46;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# -------------------- DOCUMENT TEXT EXTRACTION --------------------
SUPPORTED_TYPES = [
    "txt", "md", "markdown", "csv", "tsv", "json", "xml", "html", "htm",
    "yaml", "yml", "rtf", "pdf", "docx", "xlsx", "xls", "pptx",
    "py", "java", "c", "cpp", "h", "cs", "js", "ts", "jsx", "tsx",
    "css", "sql", "php", "sh", "bat", "log", "ini", "cfg", "toml",
]

def extract_document_text(uploaded_file):
    """Extract readable text from common document, office, data and code formats."""
    name = uploaded_file.name
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    raw = uploaded_file.getvalue()

    # Plain-text and source-code formats
    if ext in {
        "txt", "md", "markdown", "py", "java", "c", "cpp", "h", "cs",
        "js", "ts", "jsx", "tsx", "css", "sql", "php", "sh", "bat",
        "log", "ini", "cfg", "toml", "yaml", "yml"
    }:
        return raw.decode("utf-8-sig", errors="replace")

    if ext in {"csv", "tsv"}:
        delimiter = "\t" if ext == "tsv" else ","
        decoded = raw.decode("utf-8-sig", errors="replace")
        rows = csv.reader(decoded.splitlines(), delimiter=delimiter)
        return "\n".join(" ".join(cell for cell in row) for row in rows)

    if ext == "json":
        try:
            return json.dumps(json.loads(raw.decode("utf-8-sig", errors="replace")), ensure_ascii=False, indent=2)
        except Exception:
            return raw.decode("utf-8-sig", errors="replace")

    if ext == "xml":
        try:
            root = ET.fromstring(raw)
            return " ".join(part.strip() for part in root.itertext() if part.strip())
        except Exception:
            return raw.decode("utf-8-sig", errors="replace")

    if ext in {"html", "htm"}:
        try:
            from bs4 import BeautifulSoup
            return BeautifulSoup(raw, "html.parser").get_text(" ", strip=True)
        except ImportError:
            return raw.decode("utf-8-sig", errors="replace")

    if ext == "rtf":
        try:
            from striprtf.striprtf import rtf_to_text
            return rtf_to_text(raw.decode("utf-8", errors="replace"))
        except ImportError:
            return raw.decode("utf-8", errors="replace")

    if ext == "pdf":
        from pypdf import PdfReader
        reader = PdfReader(BytesIO(raw))
        return "\n".join(page.extract_text() or "" for page in reader.pages)

    if ext == "docx":
        from docx import Document
        doc = Document(BytesIO(raw))
        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                parts.append(" ".join(cell.text for cell in row.cells))
        return "\n".join(parts)

    if ext in {"xlsx", "xls"}:
        if ext == "xls":
            import pandas as pd
            sheets = pd.read_excel(BytesIO(raw), sheet_name=None, engine="xlrd")
        else:
            import pandas as pd
            sheets = pd.read_excel(BytesIO(raw), sheet_name=None, engine="openpyxl")
        parts = []
        for sheet_name, frame in sheets.items():
            parts.append(f"Sheet: {sheet_name}")
            parts.append(frame.fillna("").astype(str).to_csv(index=False))
        return "\n".join(parts)

    if ext == "pptx":
        from pptx import Presentation
        presentation = Presentation(BytesIO(raw))
        parts = []
        for slide_no, slide in enumerate(presentation.slides, start=1):
            parts.append(f"Slide {slide_no}")
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    parts.append(shape.text)
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        parts.append(" ".join(cell.text for cell in row.cells))
        return "\n".join(parts)

    raise ValueError(f"Unsupported file type: .{ext or 'unknown'}")


# -------------------- SAMPLE DOCUMENTS --------------------
SAMPLE_DOCS = {
    "D1.txt": "Hadoop is a big data technology",
    "D2.txt": "Hadoop is used for big data processing",
    "D3.txt": "Python is a programming language",
}

if "documents" not in st.session_state:
    st.session_state.documents = SAMPLE_DOCS.copy()


# -------------------- INVERTED INDEX LOGIC --------------------
def tokenize(text):
    """Convert text to lowercase words and ignore punctuation."""
    return re.findall(r"[a-z0-9]+", text.lower())


def build_inverted_index(documents):
    """Run the Map, Shuffle & Sort, and Reduce stages."""
    mapper_pairs = []

    # MAP: emit (word, document name)
    for document_name, content in documents.items():
        for word in tokenize(content):
            mapper_pairs.append((word, document_name))

    # SHUFFLE & SORT: group document names by word
    grouped = defaultdict(list)
    for word, document_name in mapper_pairs:
        grouped[word].append(document_name)

    grouped = dict(sorted(grouped.items()))

    # REDUCE: remove duplicate document names for each word
    inverted_index = {
        word: sorted(set(document_names))
        for word, document_names in grouped.items()
    }

    return mapper_pairs, grouped, inverted_index


# -------------------- SIDEBAR: USER INPUT --------------------
with st.sidebar:
    st.title("📁 Document Input")
    st.write("Upload common document, spreadsheet, presentation, data, or code files.")

    uploaded_files = st.file_uploader(
        "Choose files",
        type=SUPPORTED_TYPES,
        accept_multiple_files=True,
        help="Supports PDF, DOCX, PPTX, XLSX, TXT, CSV, JSON, XML, HTML, Markdown and common code/text files.",
    )

    if uploaded_files:
        for uploaded_file in uploaded_files:
            try:
                extracted_text = extract_document_text(uploaded_file)
                if extracted_text.strip():
                    st.session_state.documents[uploaded_file.name] = extracted_text
                    st.success(f"Loaded: {uploaded_file.name}")
                else:
                    st.warning(f"No extractable text found in {uploaded_file.name}.")
            except Exception as error:
                st.error(f"Could not read {uploaded_file.name}: {error}")

    st.divider()
    st.subheader("Manage documents")

    if st.session_state.documents:
        selected_file = st.selectbox(
            "Select a document to remove",
            [""] + list(st.session_state.documents.keys()),
        )
        if st.button("Remove selected file", use_container_width=True):
            if selected_file:
                del st.session_state.documents[selected_file]
                st.rerun()

    if st.button("Restore sample documents", use_container_width=True):
        st.session_state.documents = SAMPLE_DOCS.copy()
        st.rerun()

    st.caption("Files are converted to text before indexing. Scanned PDFs and images need OCR, which is not included in this simple version.")


# -------------------- MAIN HEADER --------------------
st.markdown(
    """
    <div class="hero">
        <div class="section-label" style="color:#c7d2fe;">MAPREDUCE MINI PROJECT</div>
        <h1>🔎 Inverted Index Builder</h1>
        <p>Upload common file formats, extract their text, build an inverted index, and search across documents.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

documents = st.session_state.documents

if not documents:
    st.info("No documents added yet. Upload a supported document using the Document Input panel.")
    st.stop()

# Build the index automatically whenever the document collection changes.
mapper_pairs, grouped, inverted_index = build_inverted_index(documents)

# -------------------- OVERVIEW --------------------
st.markdown('<div class="section-label">Project overview</div>', unsafe_allow_html=True)
metric1, metric2, metric3 = st.columns(3)
metric1.metric("Documents uploaded", len(documents))
metric2.metric("Total words processed", len(mapper_pairs))
metric3.metric("Unique words indexed", len(inverted_index))

st.divider()

# -------------------- INPUT DOCUMENTS --------------------
st.subheader("1. Input Documents")
st.write("These are the documents currently being processed.")

document_columns = st.columns(min(3, len(documents)))
for position, (document_name, content) in enumerate(documents.items()):
    with document_columns[position % len(document_columns)]:
        with st.container(border=True):
            st.markdown(f"**📄 {document_name}**")
            st.write(content[:350] + ("..." if len(content) > 350 else ""))
            st.caption(f"{len(tokenize(content))} words")

st.divider()

# -------------------- MAPREDUCE STEPS --------------------
st.subheader("2. MapReduce Processing")
st.write("The application performs the three stages of the MapReduce model.")

map_tab, shuffle_tab, reduce_tab = st.tabs(
    ["🟦 1. Mapper", "🟨 2. Shuffle & Sort", "🟩 3. Reducer"]
)

with map_tab:
    st.markdown("**Mapper:** Each word is emitted with the name of the document in which it appears.")
    mapper_df = pd.DataFrame(
        mapper_pairs,
        columns=["Word (Key)", "Document Name (Value)"],
    )
    st.dataframe(mapper_df, use_container_width=True, hide_index=True)
    st.caption(f"Mapper generated {len(mapper_pairs)} key-value pairs.")

with shuffle_tab:
    st.markdown("**Shuffle & Sort:** All identical words are grouped together with their document names.")
    shuffle_df = pd.DataFrame(
        [
            {"Word (Key)": word, "Document Names (Values)": ", ".join(names)}
            for word, names in grouped.items()
        ]
    )
    st.dataframe(shuffle_df, use_container_width=True, hide_index=True)
    st.caption(f"{len(grouped)} unique words were grouped.")

with reduce_tab:
    st.markdown("**Reducer:** Duplicate document names are removed to create the final inverted index.")
    reducer_df = pd.DataFrame(
        [
            {
                "Word": word,
                "Document List": ", ".join(names),
                "Number of Documents": len(names),
            }
            for word, names in inverted_index.items()
        ]
    )
    st.dataframe(reducer_df, use_container_width=True, hide_index=True)
    st.caption(f"Final inverted index contains {len(inverted_index)} terms.")

st.divider()

# -------------------- SEARCH --------------------
st.subheader("3. Search Documents")
st.write("Choose how you want to search across the uploaded documents.")

search_mode = st.selectbox(
    "Search method",
    ["OR - Any word", "AND - All words", "Exact phrase"],
)

search_col, button_col = st.columns([4, 1])
with search_col:
    search_text = st.text_input(
        "Search words or phrase",
        placeholder="For example: Hadoop big data",
        label_visibility="collapsed",
    )
with button_col:
    search_clicked = st.button("🔎 Search", use_container_width=True, type="primary")

if search_clicked:
    search_terms = tokenize(search_text)
    matching_documents = []

    if not search_text.strip() or not search_terms:
        st.warning("Please enter a valid word or phrase.")
    else:
        if search_mode == "OR - Any word":
            found = set()
            for term in search_terms:
                found.update(inverted_index.get(term, []))
            matching_documents = sorted(found)

        elif search_mode == "AND - All words":
            term_document_sets = [
                set(inverted_index.get(term, [])) for term in search_terms
            ]
            if term_document_sets:
                found = term_document_sets[0]
                for document_set in term_document_sets[1:]:
                    found = found.intersection(document_set)
                matching_documents = sorted(found)

        else:  # Exact phrase
            phrase = search_text.strip().lower()
            matching_documents = [
                name for name, content in documents.items()
                if phrase in content.lower()
            ]

        if matching_documents:
            st.success(
                f"Found {len(matching_documents)} matching document(s) "
                f"using {search_mode}."
            )
            for document_name in matching_documents:
                st.markdown(
                    f"""
                    <div class="result-card">
                        <strong>📄 {document_name}</strong><br>
                        <span class="small-note">{documents[document_name][:500]}</span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
        else:
            st.warning("No documents matched your search.")

st.divider()

# -------------------- WORD FREQUENCY ANALYSIS --------------------
st.subheader("4. Word Frequency Analysis")
st.write("See how often each word appears across all uploaded documents.")

word_counts = Counter()
for content in documents.values():
    word_counts.update(tokenize(content))

frequency_df = pd.DataFrame(
    [
        {"Word": word, "Occurrences": count}
        for word, count in word_counts.most_common()
    ]
)

if not frequency_df.empty:
    left, right = st.columns([1, 1])
    with left:
        st.markdown("**Most frequently used words**")
        st.dataframe(
            frequency_df.head(15),
            use_container_width=True,
            hide_index=True,
        )
    with right:
        st.markdown("**Top 10 words chart**")
        chart_df = frequency_df.head(10).set_index("Word")
        st.bar_chart(chart_df, use_container_width=True)

    st.caption(
        f"Total word occurrences: {sum(word_counts.values())} | "
        f"Unique words: {len(word_counts)}"
    )
else:
    st.info("There are no words available to analyse.")

st.divider()

# -------------------- FINAL OUTPUT & DOWNLOAD --------------------
st.subheader("5. Final Inverted Index")
st.write("The final output maps each unique word to the documents containing that word.")

final_df = pd.DataFrame(
    [
        {
            "Word": word,
            "Document IDs": ", ".join(document_names),
        }
        for word, document_names in inverted_index.items()
    ]
)
st.dataframe(final_df, use_container_width=True, hide_index=True)

csv_data = final_df.to_csv(index=False).encode("utf-8")
st.download_button(
    "⬇️ Download Final Inverted Index (CSV)",
    data=csv_data,
    file_name="inverted_index.csv",
    mime="text/csv",
)

st.markdown(
    """
    <p class="small-note" style="text-align:center; margin-top:2rem;">
        Inverted Index Builder • Python + Streamlit • MapReduce educational demonstration
    </p>
    """,
    unsafe_allow_html=True,
)
