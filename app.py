from __future__ import annotations

import hmac
import os

import streamlit as st
from audio_app_core import SUPPORTED_TYPES, make_word_document, safe_stem, transcribe_upload
from transcript_summary import make_summary_word_document, summarize_transcript


WORD_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def get_secret(name: str) -> str:
    """Read a value from Streamlit secrets, with local environment fallback."""
    try:
        value = st.secrets.get(name, "")
    except Exception:
        value = ""
    return str(value or os.getenv(name, "")).strip()


def require_password() -> None:
    expected_password = get_secret("APP_PASSWORD")
    if not expected_password:
        # Local/desktop runs do not configure APP_PASSWORD. Streamlit Cloud does,
        # so the hosted app remains protected while the desktop app opens normally.
        return
    if st.session_state.get("authenticated"):
        return

    st.title("Audio App")
    st.caption("Private transcription workspace")
    entered_password = st.text_input("Access password", type="password")
    if st.button("Open Audio App", type="primary", use_container_width=True):
        if hmac.compare_digest(entered_password, expected_password):
            st.session_state["authenticated"] = True
            st.rerun()
        st.error("Incorrect password.")
    st.stop()


st.set_page_config(page_title="Audio App", page_icon="🎙️", layout="centered")
require_password()

st.markdown(
    """
    <style>
    :root { --ink:#182334; --muted:#6a7483; --cream:#f6f3ed; --line:#dedbd4; --accent:#ff6b4a; --green:#0a684e; }
    .stApp { background:var(--cream); color:var(--ink); }
    [data-testid="stHeader"] { background:transparent; }
    .block-container { max-width:820px; padding-top:2.2rem; padding-bottom:3rem; }
    .brand-row { display:flex; align-items:center; justify-content:space-between; border-bottom:1px solid var(--line); padding-bottom:1.2rem; }
    .brand { font-family:Georgia,serif; font-size:1.35rem; font-weight:700; }
    .brand-mark { display:inline-grid; place-items:center; width:32px; height:32px; border:2px solid var(--ink); border-radius:50%; margin-right:.55rem; font-size:.95rem; }
    .private { color:var(--green); font-size:.72rem; letter-spacing:.08em; text-transform:uppercase; }
    .hero { text-align:center; padding:3.4rem 1rem 2rem; }
    .eyebrow { color:var(--green); font-size:.7rem; letter-spacing:.18em; font-weight:700; }
    .hero h1 { font-family:Georgia,serif; font-size:clamp(2.35rem,7vw,3.4rem); font-weight:400; letter-spacing:-.035em; margin:.8rem 0; }
    .hero p { max-width:650px; margin:auto; color:var(--muted); line-height:1.65; }
    [data-testid="stFileUploader"], [data-testid="stForm"] { background:white; border:1px solid var(--line); border-radius:16px; padding:1.25rem; box-shadow:0 18px 55px rgba(24,35,52,.06); }
    [data-testid="stFileUploaderDropzone"] { background:#fbfaf7; border-color:#b7b5ae; }
    .stButton > button[kind="primary"] { background:var(--accent); border-color:var(--accent); color:white; width:100%; font-weight:700; }
    .stDownloadButton > button { background:var(--ink); border-color:var(--ink); color:white; width:100%; }
    .helper { color:var(--muted); font-size:.82rem; margin:.3rem 0 1rem; }
    .footer { display:flex; justify-content:space-between; color:var(--muted); font-size:.75rem; border-top:1px solid var(--line); padding-top:1.2rem; margin-top:2.5rem; }
    @media (max-width:600px) { .private{display:none} .hero{padding-top:2.2rem} .footer{display:block} }
    </style>
    <div class="brand-row"><div class="brand"><span class="brand-mark">W</span>WordWave</div><div class="private">Private by default</div></div>
    <div class="hero"><div class="eyebrow">● &nbsp; AUDIO TO DOCUMENT</div><h1>Audio App</h1><p>Upload a recording to get an editable transcript and a detailed Q&amp;A summary as separate Word documents.</p></div>
    """,
    unsafe_allow_html=True,
)

uploaded = st.file_uploader(
    "Choose your audio",
    type=SUPPORTED_TYPES,
    help="MP3, MP4, MPEG, M4A, OGG, WAV, or WEBM. Large recordings are split automatically.",
)
st.markdown('<div class="helper">Large files are automatically divided into safe segments before transcription.</div>', unsafe_allow_html=True)

api_key = get_secret("OPENAI_API_KEY")
transcribe_clicked = st.button(
    "Transcribe audio",
    type="primary",
    use_container_width=True,
    disabled=uploaded is None,
)

transcript_ready = False
if transcribe_clicked and uploaded is not None:
    if not api_key:
        st.error("The transcription service still needs its private OpenAI API key.")
    else:
        status = st.empty()
        progress = st.progress(0)
        try:
            transcript = transcribe_upload(uploaded, api_key, status, progress)
            if not transcript.strip():
                raise ValueError("No speech was transcribed from this recording.")
            st.session_state["transcript"] = transcript
            st.session_state["transcript_editor"] = transcript
            st.session_state["source_name"] = uploaded.name
            st.session_state.pop("summary_report", None)
            transcript_ready = True
            status.success("Transcript ready")
        except Exception as exc:
            status.error(str(exc))
            progress.empty()

if st.session_state.get("transcript"):
    st.subheader("Your transcript")
    if "transcript_editor" not in st.session_state:
        st.session_state["transcript_editor"] = st.session_state["transcript"]
    edited_transcript = st.text_area(
        "Editable transcript",
        key="transcript_editor",
        height=360,
        label_visibility="collapsed",
    )
    source_name = st.session_state.get("source_name", "audio")
    document_bytes = make_word_document(edited_transcript, source_name)
    st.download_button(
        "Download raw transcript (.docx)",
        data=document_bytes,
        file_name=f"{safe_stem(source_name)}-transcript.docx",
        mime=WORD_MIME,
        use_container_width=True,
    )

    report = st.session_state.get("summary_report")
    summary_clicked = st.button(
        "Regenerate summary" if report else "Generate summary",
        key="generate_summary",
        disabled=not api_key or not edited_transcript.strip(),
    )
    if transcript_ready or summary_clicked:
        with st.spinner("Preparing the Q&A summary…"):
            try:
                blocks, summary_model = summarize_transcript(edited_transcript, api_key)
                summary_bytes, summary_name = make_summary_word_document(blocks, source_name)
            except Exception:
                st.warning("The summary could not be generated. Use the summary button to retry. "
                           "Your raw transcript is available above.")
            else:
                report = (summary_bytes, summary_name, edited_transcript)
                st.session_state["summary_report"] = report
                st.session_state["summary_model"] = summary_model
    if report:
        summary_bytes, summary_name, summarized_text = report
        if summarized_text != edited_transcript:
            st.caption("This summary is from an earlier version of the transcript. Regenerate it to include your edits.")
        if summary_model := st.session_state.get("summary_model"):
            st.caption(f"Summary model · {summary_model}")
        st.download_button(
            "Download transcript summary (.docx)",
            data=summary_bytes,
            file_name=summary_name,
            mime=WORD_MIME,
            use_container_width=True,
        )

st.markdown(
    '<div class="footer"><span>WordWave · Private transcription workspace</span></div>',
    unsafe_allow_html=True,
)
