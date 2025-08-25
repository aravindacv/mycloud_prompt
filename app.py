# ============================
# My cloud  — Streamlit App
# ============================
# REQUIRED PACKAGES (install all):
# pip install streamlit pandas matplotlib wordcloud python-docx python-pptx pdfplumber openpyxl xlrd chardet

import io
import re
import os
import base64
import chardet
import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
from collections import Counter
from wordcloud import WordCloud, STOPWORDS

# Optional format readers
try:
    from docx import Document  # .docx
except Exception:
    Document = None

try:
    from pptx import Presentation  # .pptx
except Exception:
    Presentation = None

try:
    import pdfplumber  # .pdf
except Exception:
    pdfplumber = None

# ---------- Streamlit Page Config ----------
st.set_page_config(page_title="My cloud", page_icon="☁️", layout="wide")

# ---------- Title ----------
st.title("My cloud")
st.caption("Upload a document → generate a word cloud → explore word frequencies")

# ---------- Sidebar: Options ----------
st.sidebar.header("Options")

remove_default_stopwords = st.sidebar.checkbox(
    "Remove default stopwords (the, and, of, ...)", value=True,
    help="If checked, common English stopwords will be removed from the word cloud."
)

additional_stopwords_text = st.sidebar.text_input(
    "Additional stopwords (comma-separated)",
    value="",
    help="Add words to exclude. Example: data, project, analysis"
)

# Social media (configurable by you)
st.sidebar.header("Author / Social")
sm_github = st.sidebar.text_input("GitHub URL", value="")
sm_linkedin = st.sidebar.text_input("LinkedIn URL", value="")
sm_x = st.sidebar.text_input("X (Twitter) URL", value="")

# ---------- File Uploader ----------
st.subheader("1) Upload your file")
uploaded = st.file_uploader(
    "Supported: .txt, .docx, .pdf, .pptx, .xls, .xlsx, .csv, .md",
    type=["txt", "docx", "pdf", "pptx", "xls", "xlsx", "csv", "md"]
)

# ---------- Helper: robust text extraction ----------
def decode_txt_bytes(raw: bytes) -> str:
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        enc = chardet.detect(raw).get("encoding") or "latin-1"
        return raw.decode(enc, errors="ignore")

def extract_text_from_docx(file) -> str:
    if Document is None:
        st.error("Package `python-docx` not installed. Please install to read .docx files.")
        return ""
    try:
        doc = Document(file)
        return "\n".join(p.text for p in doc.paragraphs)
    except Exception as e:
        st.error(f"Could not read .docx: {e}")
        return ""

def extract_text_from_pdf(file) -> str:
    if pdfplumber is None:
        st.error("Package `pdfplumber` not installed. Please install to read .pdf files.")
        return ""
    try:
        text = []
        with pdfplumber.open(file) as pdf:
            for page in pdf.pages:
                t = page.extract_text() or ""
                if t:
                    text.append(t)
        return "\n".join(text)
    except Exception as e:
        st.error(f"Could not read .pdf: {e}")
        return ""

def extract_text_from_pptx(file) -> str:
    if Presentation is None:
        st.error("Package `python-pptx` not installed. Please install to read .pptx files.")
        return ""
    try:
        prs = Presentation(file)
        chunks = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "has_text_frame") and shape.has_text_frame:
                    for p in shape.text_frame.paragraphs:
                        chunks.append(p.text)
        return "\n".join(chunks)
    except Exception as e:
        st.error(f"Could not read .pptx: {e}")
        return ""

def extract_text_from_excel(file, ext: str) -> str:
    try:
        # Read all sheets; join text from cells
        if ext == ".xls":
            df_dict = pd.read_excel(file, sheet_name=None, engine="xlrd")
        else:
            df_dict = pd.read_excel(file, sheet_name=None)  # auto-detect engine
        parts = []
        for name, df in df_dict.items():
            df = df.astype(str)
            parts.append("\n".join(df.fillna("").values.ravel()))
        return "\n".join(parts)
    except Exception as e:
        st.error(f"Could not read {ext}: {e}")
        return ""

def extract_text_from_csv(file) -> str:
    try:
        df = pd.read_csv(file)
        df = df.astype(str)
        return "\n".join(df.fillna("").values.ravel())
    except Exception as e:
        st.error(f"Could not read .csv: {e}")
        return ""

def extract_text_from_md_or_txt(file) -> str:
    try:
        raw = file.read()
        if isinstance(raw, bytes):
            return decode_txt_bytes(raw)
        return str(raw)
    except Exception as e:
        st.error(f"Could not read text file: {e}")
        return ""

def extract_text(uploaded_file) -> str:
    name = uploaded_file.name
    ext = os.path.splitext(name)[1].lower()

    if ext == ".docx":
        return extract_text_from_docx(uploaded_file)
    elif ext == ".pdf":
        return extract_text_from_pdf(uploaded_file)
    elif ext == ".pptx":
        return extract_text_from_pptx(uploaded_file)
    elif ext in (".xls", ".xlsx"):
        return extract_text_from_excel(uploaded_file, ext)
    elif ext == ".csv":
        return extract_text_from_csv(uploaded_file)
    elif ext in (".txt", ".md"):
        return extract_text_from_md_or_txt(uploaded_file)
    else:
        st.error(f"Unsupported format: {ext}. Please upload one of the supported types.")
        return ""

# ---------- Helper: tokenize & count ----------
WORD_PATTERN = re.compile(r"\b[a-zA-Z']+\b")

def tokenize(text: str):
    return WORD_PATTERN.findall(text.lower())

def build_stopword_set(base_on: bool, additional: str, also_exclude=None):
    sw = set()
    if base_on:
        sw |= set(STOPWORDS)
    if additional:
        sw |= {w.strip().lower() for w in additional.split(",") if w.strip()}
    if also_exclude:
        sw |= set(w.lower() for w in also_exclude if w)
    return sw

def make_freq(tokens, stopwords_set):
    words = [w for w in tokens if w not in stopwords_set]
    return Counter(words)

def plot_wordcloud(freq_counter: Counter, width=1200, height=600):
    if not freq_counter:
        st.warning("No words to display after applying stopwords/filters.")
        return None
    wc = WordCloud(
        width=width, height=height, background_color="white",
        colormap="viridis"
    ).generate_from_frequencies(freq_counter)
    fig, ax = plt.subplots(figsize=(width/100, height/100))
    ax.imshow(wc, interpolation="bilinear")
    ax.axis("off")
    return fig

# ---------- Main Workflow ----------
if uploaded is not None:
    st.subheader("2) Preview & Options")

    # Extract text
    text = extract_text(uploaded)
    if not text.strip():
        st.info("No extractable text found in the uploaded file.")
        st.stop()

    with st.expander("Show extracted text (preview)", expanded=False):
        st.text_area("Extracted text", value=text[:5000], height=200)

    # Initial tokenization
    tokens = tokenize(text)

    # Build initial stopwords (from sidebar options)
    stopwords_set = build_stopword_set(remove_default_stopwords, additional_stopwords_text)

    # Initial frequency (before top-10 selection)
    freq_initial = make_freq(tokens, stopwords_set)

    # 3) Make the word cloud from that file (after current stopwords)
    st.subheader("3) Word Cloud")
    fig = plot_wordcloud(freq_initial)
    if fig is not None:
        st.pyplot(fig, use_container_width=True)

        # Download image
        buf = io.BytesIO()
        fig.savefig(buf, format="png", bbox_inches="tight")
        st.download_button(
            "Download Word Cloud (PNG)",
            data=buf.getvalue(),
            file_name="wordcloud.png",
            mime="image/png"
        )

    # 4) Table with frequency descending
    st.subheader("4) Word Frequency Table (Descending)")
    df_freq = pd.DataFrame(
        [{"word": w, "frequency": c} for w, c in freq_initial.most_common()]
    )
    st.dataframe(df_freq, use_container_width=True, height=min(500, 40 + 24 * min(15, len(df_freq))))

    # Download CSV
    st.download_button(
        "Download Frequency CSV",
        data=df_freq.to_csv(index=False).encode("utf-8"),
        file_name="word_frequencies.csv",
        mime="text/csv"
    )

    # 6) Enlist top 10 words and allow adding to stopwords
    st.subheader("5) Stopwords Controls")
    st.write("Top 10 words currently (after default/additional stopwords):")
    top10 = [w for w, _ in freq_initial.most_common(10)]
    if top10:
        st.write(", ".join(top10))
    else:
        st.write("_No words remain after current filters._")

    to_exclude_more = st.multiselect(
        "Select any of the top words to exclude from the cloud",
        options=top10,
        help="These will be added to the stopwords for the next render."
    )

    extra_manual = st.text_input(
        "Add more stopwords (comma-separated) to remove from the cloud",
        value="",
        help="Example: report, page, item"
    )

    regenerate = st.button("Regenerate Word Cloud with Updated Stopwords")

    if regenerate:
        combined_stop = build_stopword_set(remove_default_stopwords, additional_stopwords_text, also_exclude=to_exclude_more)
        if extra_manual:
            combined_stop |= {w.strip().lower() for w in extra_manual.split(",") if w.strip()}

        freq_updated = make_freq(tokens, combined_stop)
        st.subheader("Updated Word Cloud")
        fig2 = plot_wordcloud(freq_updated)
        if fig2 is not None:
            st.pyplot(fig2, use_container_width=True)
            buf2 = io.BytesIO()
            fig2.savefig(buf2, format="png", bbox_inches="tight")
            st.download_button(
                "Download Updated Word Cloud (PNG)",
                data=buf2.getvalue(),
                file_name="wordcloud_updated.png",
                mime="image/png"
            )

        st.subheader("Updated Frequency Table")
        df_freq2 = pd.DataFrame(
            [{"word": w, "frequency": c} for w, c in freq_updated.most_common()]
        )
        st.dataframe(df_freq2, use_container_width=True, height=min(500, 40 + 24 * min(15, len(df_freq2))))
        st.download_button(
            "Download Updated Frequency CSV",
            data=df_freq2.to_csv(index=False).encode("utf-8"),
            file_name="word_frequencies_updated.csv",
            mime="text/csv"
        )

# 7) Social media (at the end)
st.markdown("---")
st.subheader("Connect with me")
if any([sm_github, sm_linkedin, sm_x]):
    cols = st.columns(3)
    if sm_github:
        cols[0].markdown(f"**GitHub:** [{sm_github}]({sm_github})")
    if sm_linkedin:
        cols[1].markdown(f"**LinkedIn:** [{sm_linkedin}]({sm_linkedin})")
    if sm_x:
        cols[2].markdown(f"**X (Twitter):** [{sm_x}]({sm_x})")
else:
    st.info("Add your social links in the sidebar to display them here.")

# Helpful note if user uploads legacy formats
st.caption("Note: Legacy formats like .doc and .ppt are not supported directly. Please convert to .docx or .pptx.")
