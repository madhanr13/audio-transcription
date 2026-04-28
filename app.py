import streamlit as st
import whisper
import tempfile
import os
import io
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import time

# ─── Page Config ────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="TranscribeAI",
    page_icon="🎙️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─── Custom CSS ─────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Serif+Display&family=DM+Mono:wght@400;500&family=DM+Sans:wght@300;400;500;600&display=swap');

html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}

.stApp {
    background: #0f0f0f;
    color: #e8e8e8;
}

/* Sidebar */
section[data-testid="stSidebar"] {
    background: #161616;
    border-right: 1px solid #2a2a2a;
}

/* Main hero title */
.hero-title {
    font-family: 'DM Serif Display', serif;
    font-size: 3.2rem;
    color: #f0ede6;
    line-height: 1.1;
    margin-bottom: 0.2rem;
}
.hero-sub {
    font-family: 'DM Mono', monospace;
    font-size: 0.82rem;
    color: #888;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    margin-bottom: 2.5rem;
}

/* Upload zone */
.upload-zone {
    border: 2px dashed #333;
    border-radius: 12px;
    padding: 3rem 2rem;
    text-align: center;
    background: #141414;
    transition: border-color 0.2s;
}
.upload-zone:hover { border-color: #c8a96e; }

/* Transcript box */
.transcript-box {
    background: #141414;
    border: 1px solid #222;
    border-radius: 10px;
    padding: 1.8rem;
    font-family: 'DM Mono', monospace;
    font-size: 0.88rem;
    line-height: 1.9;
    color: #d4d0c8;
    white-space: pre-wrap;
    max-height: 500px;
    overflow-y: auto;
}

/* Segment card */
.segment-card {
    background: #161616;
    border-left: 3px solid #c8a96e;
    border-radius: 0 8px 8px 0;
    padding: 0.8rem 1.2rem;
    margin-bottom: 0.6rem;
    font-family: 'DM Sans', sans-serif;
}
.seg-time {
    font-family: 'DM Mono', monospace;
    font-size: 0.72rem;
    color: #c8a96e;
    margin-bottom: 0.25rem;
    letter-spacing: 0.05em;
}
.seg-text { font-size: 0.92rem; color: #d4d0c8; }

/* Stats */
.stat-card {
    background: #161616;
    border: 1px solid #222;
    border-radius: 10px;
    padding: 1.2rem;
    text-align: center;
}
.stat-number {
    font-family: 'DM Serif Display', serif;
    font-size: 2rem;
    color: #c8a96e;
}
.stat-label {
    font-family: 'DM Mono', monospace;
    font-size: 0.7rem;
    color: #666;
    text-transform: uppercase;
    letter-spacing: 0.1em;
}

/* Buttons */
.stButton > button {
    background: #c8a96e !important;
    color: #0f0f0f !important;
    border: none !important;
    border-radius: 6px !important;
    font-family: 'DM Sans', sans-serif !important;
    font-weight: 600 !important;
    font-size: 0.88rem !important;
    padding: 0.55rem 1.4rem !important;
    letter-spacing: 0.03em !important;
}
.stButton > button:hover {
    background: #dfc08a !important;
}

/* Download button */
.stDownloadButton > button {
    background: transparent !important;
    color: #c8a96e !important;
    border: 1px solid #c8a96e !important;
    border-radius: 6px !important;
    font-family: 'DM Sans', sans-serif !important;
    font-weight: 500 !important;
}
.stDownloadButton > button:hover {
    background: #c8a96e22 !important;
}

/* Select box */
.stSelectbox > div > div {
    background: #161616 !important;
    border: 1px solid #2a2a2a !important;
    color: #e8e8e8 !important;
}

/* Spinner color */
.stSpinner > div { border-top-color: #c8a96e !important; }

/* Divider */
hr { border-color: #222 !important; }

/* Hide Streamlit branding */
#MainMenu, footer, header { visibility: hidden; }
</style>
""", unsafe_allow_html=True)


# ─── Helpers ────────────────────────────────────────────────────────────────────

def format_time(seconds: float) -> str:
    h = int(seconds // 3600)
    m = int((seconds % 3600) // 60)
    s = int(seconds % 60)
    ms = int((seconds % 1) * 100)
    if h > 0:
        return f"{h:02d}:{m:02d}:{s:02d}.{ms:02d}"
    return f"{m:02d}:{s:02d}.{ms:02d}"


@st.cache_resource
def load_model(model_size: str):
    return whisper.load_model(model_size)


def export_txt(segments) -> bytes:
    lines = []
    for seg in segments:
        lines.append(f"[{format_time(seg['start'])} → {format_time(seg['end'])}]")
        lines.append(seg['text'].strip())
        lines.append("")
    return "\n".join(lines).encode("utf-8")


def export_docx(segments, filename: str) -> bytes:
    doc = Document()

    # Title
    title = doc.add_heading("Transcription", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title.runs[0].font.color.rgb = RGBColor(0x1a, 0x1a, 0x1a)

    # Source info
    info = doc.add_paragraph(f"Source file: {filename}")
    info.runs[0].font.size = Pt(9)
    info.runs[0].font.color.rgb = RGBColor(0x88, 0x88, 0x88)
    doc.add_paragraph()

    for seg in segments:
        # Timestamp
        ts = doc.add_paragraph()
        ts_run = ts.add_run(f"[{format_time(seg['start'])} → {format_time(seg['end'])}]")
        ts_run.font.size = Pt(8)
        ts_run.font.color.rgb = RGBColor(0xC8, 0xA9, 0x6E)
        ts_run.font.name = "Courier New"
        ts.paragraph_format.space_after = Pt(2)

        # Text
        para = doc.add_paragraph(seg['text'].strip())
        para.runs[0].font.size = Pt(11)
        para.paragraph_format.space_after = Pt(10)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def count_words(segments) -> int:
    return sum(len(s['text'].split()) for s in segments)


# ─── Sidebar ────────────────────────────────────────────────────────────────────

with st.sidebar:
    st.markdown("### 🎙️ Transcribe AI")
    
    st.divider()

    model_size = st.selectbox(
        "Whisper Model",
        ["tiny", "base", "small", "medium", "large"],
        index=1,
        help="Larger = more accurate but slower. 'base' is a good balance."
    )
    MODEL_INFO = {
        "tiny":   ("~39M params", "~32x speed"),
        "base":   ("~74M params", "~16x speed"),
        "small":  ("~244M params", "~6x speed"),
        "medium": ("~769M params", "~2x speed"),
        "large":  ("~1550M params", "~1x speed"),
    }
    info = MODEL_INFO[model_size]
    st.markdown(f"<div style='font-family:DM Mono,monospace;font-size:0.72rem;color:#555;'>{info[0]} · {info[1]}</div>", unsafe_allow_html=True)

    st.divider()
    st.markdown("<div style='color:#555;font-size:0.75rem;'>Supports: MP3, MP4, WAV, M4A, FLAC, OGG, WEBM</div>", unsafe_allow_html=True)
    st.markdown("<div style='color:#555;font-size:0.75rem;margin-top:0.5rem;'>Powered by OpenAI Whisper</div>", unsafe_allow_html=True)


# ─── Main Layout ────────────────────────────────────────────────────────────────

st.markdown('<div class="hero-title">Audio Transcription</div>', unsafe_allow_html=True)
st.markdown('<div class="hero-sub">Whisper-powered · Timestamped · Exportable</div>', unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "Drop your audio or video file here",
    type=["mp3", "mp4", "wav", "m4a", "flac", "ogg", "webm"],
    label_visibility="collapsed"
)

if uploaded_file:
    st.markdown(f"<div style='font-family:DM Mono,monospace;font-size:0.78rem;color:#c8a96e;margin:0.8rem 0;'>📎 {uploaded_file.name} · {uploaded_file.size / 1024:.1f} KB</div>", unsafe_allow_html=True)

    col1, col2 = st.columns([1, 5])
    with col1:
        transcribe_btn = st.button("▶ Transcribe")

    if transcribe_btn:
        with st.spinner("Loading model..."):
            model = load_model(model_size)

        with tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(uploaded_file.name)[1]) as tmp:
            tmp.write(uploaded_file.read())
            tmp_path = tmp.name

        with st.spinner("Transcribing... this may take a moment"):
            start_time = time.time()
            result = model.transcribe(tmp_path, verbose=False)
            elapsed = time.time() - start_time

        os.unlink(tmp_path)
        st.session_state["result"] = result
        st.session_state["filename"] = uploaded_file.name
        st.session_state["elapsed"] = elapsed
        st.rerun()

# ─── Results ────────────────────────────────────────────────────────────────────

if "result" in st.session_state:
    result = st.session_state["result"]
    segments = result["segments"]
    filename = st.session_state["filename"]
    elapsed = st.session_state["elapsed"]
    full_text = result["text"].strip()
    word_count = count_words(segments)
    duration = segments[-1]["end"] if segments else 0

    st.divider()

    # Stats row
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f'<div class="stat-card"><div class="stat-number">{len(segments)}</div><div class="stat-label">Segments</div></div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f'<div class="stat-card"><div class="stat-number">{word_count}</div><div class="stat-label">Words</div></div>', unsafe_allow_html=True)
    with c3:
        st.markdown(f'<div class="stat-card"><div class="stat-number">{format_time(duration)}</div><div class="stat-label">Duration</div></div>', unsafe_allow_html=True)
    with c4:
        st.markdown(f'<div class="stat-card"><div class="stat-number">{elapsed:.1f}s</div><div class="stat-label">Processed In</div></div>', unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Tabs
    tab1, tab2 = st.tabs(["📄 Full Transcript", "🕐 Timestamped Segments"])

    with tab1:
        st.markdown(f'<div class="transcript-box">{full_text}</div>', unsafe_allow_html=True)

    with tab2:
        for seg in segments:
            st.markdown(f"""
            <div class="segment-card">
                <div class="seg-time">{format_time(seg['start'])} → {format_time(seg['end'])}</div>
                <div class="seg-text">{seg['text'].strip()}</div>
            </div>
            """, unsafe_allow_html=True)

    # Export
    st.divider()
    st.markdown("**Export Transcript**")
    ecol1, ecol2, _ = st.columns([1, 1, 4])
    base_name = os.path.splitext(filename)[0]

    with ecol1:
        st.download_button(
            "⬇ Download .txt",
            data=export_txt(segments),
            file_name=f"{base_name}_transcript.txt",
            mime="text/plain"
        )
    with ecol2:
        st.download_button(
            "⬇ Download .docx",
            data=export_docx(segments, filename),
            file_name=f"{base_name}_transcript.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
