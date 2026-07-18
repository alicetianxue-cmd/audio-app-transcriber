from __future__ import annotations

import io
import os
import shutil
import subprocess
import tempfile
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from uuid import uuid4

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from openai import OpenAI


DIRECT_UPLOAD_LIMIT = 24 * 1024 * 1024
CHUNK_SECONDS = 8 * 60
SUPPORTED_TYPES = ["flac", "mp3", "mp4", "mpeg", "mpga", "m4a", "ogg", "wav", "webm"]


@contextmanager
def temporary_audio_directory():
    """Create an FFmpeg-accessible temporary folder on Windows and Linux."""
    if os.name == "nt":
        base = Path.cwd() / ".audio-temp"
    else:
        base = Path(tempfile.gettempdir())
    folder = base / f"audio-app-{uuid4().hex}"
    folder.mkdir(parents=True, mode=0o755)
    try:
        yield folder
    finally:
        shutil.rmtree(folder, ignore_errors=True)


def safe_stem(filename: str) -> str:
    stem = Path(filename).stem.strip()
    return stem or "audio"


def make_word_document(transcript: str, source_name: str) -> bytes:
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.9)
    section.right_margin = Inches(0.9)

    title = document.add_heading("Audio Transcript", level=0)
    title.runs[0].font.name = "Aptos Display"
    title.runs[0].font.size = Pt(24)

    metadata = document.add_paragraph()
    metadata_run = metadata.add_run(
        f"Source: {source_name}\nCreated: {datetime.now().strftime('%B %d, %Y')}"
    )
    metadata_run.font.size = Pt(9)
    metadata_run.font.color.rgb = RGBColor(100, 116, 139)

    document.add_paragraph()
    for block in transcript.strip().split("\n\n"):
        if block.strip():
            paragraph = document.add_paragraph(block.strip())
            paragraph.style = document.styles["Normal"]
            paragraph.paragraph_format.space_after = Pt(8)
            for run in paragraph.runs:
                run.font.name = "Aptos"
                run.font.size = Pt(11)

    output = io.BytesIO()
    document.save(output)
    return output.getvalue()


def split_audio(input_path: Path, output_dir: Path) -> list[Path]:
    """Convert an audio file into mono 16 kHz WAV segments under 25 MB each."""
    output_pattern = output_dir / "part-%03d.wav"
    command = [
        "ffmpeg",
        "-hide_banner",
        "-loglevel",
        "error",
        "-i",
        str(input_path),
        "-map",
        "0:a:0",
        "-ac",
        "1",
        "-ar",
        "16000",
        "-c:a",
        "pcm_s16le",
        "-f",
        "segment",
        "-segment_format",
        "wav",
        "-segment_time",
        str(CHUNK_SECONDS),
        "-reset_timestamps",
        "1",
        str(output_pattern),
    ]
    try:
        completed = subprocess.run(command, capture_output=True, text=True, check=False)
    except FileNotFoundError as exc:
        raise RuntimeError("The audio converter is unavailable. Please reboot the app and try again.") from exc
    if completed.returncode != 0:
        detail = completed.stderr.strip().splitlines()
        message = detail[-1] if detail else "Unknown audio conversion error"
        raise RuntimeError(f"This audio file could not be prepared: {message}")

    chunks = sorted(output_dir.glob("part-*.wav"))
    if not chunks:
        raise RuntimeError("No audio was found in this file.")
    oversized = [chunk for chunk in chunks if chunk.stat().st_size > DIRECT_UPLOAD_LIMIT]
    if oversized:
        raise RuntimeError("An audio segment remained too large after conversion.")
    return chunks


def transcribe_file(client: OpenAI, file_object, filename: str, prompt: str = "") -> str:
    options = {
        "model": "whisper-1",
        "file": (filename, file_object),
        "response_format": "json",
    }
    if prompt.strip():
        options["prompt"] = prompt[-500:]
    response = client.audio.transcriptions.create(**options)
    return str(response.text or "").strip()


def transcribe_upload(uploaded_file, api_key: str, status_box, progress_bar) -> str:
    client = OpenAI(api_key=api_key)
    if uploaded_file.size <= DIRECT_UPLOAD_LIMIT:
        status_box.info("Uploading securely and listening carefully…")
        progress_bar.progress(15)
        text = transcribe_file(client, io.BytesIO(uploaded_file.getvalue()), uploaded_file.name)
        progress_bar.progress(100)
        return text

    status_box.info("Preparing the large recording…")
    progress_bar.progress(5)
    suffix = Path(uploaded_file.name).suffix or ".audio"
    with temporary_audio_directory() as temp_dir:
        input_path = temp_dir / f"source{suffix}"
        input_path.write_bytes(uploaded_file.getvalue())
        chunks = split_audio(input_path, temp_dir)
        parts: list[str] = []
        for index, chunk_path in enumerate(chunks, start=1):
            status_box.info(f"Transcribing part {index} of {len(chunks)}…")
            progress_bar.progress(10 + int(90 * (index - 1) / len(chunks)))
            with chunk_path.open("rb") as chunk_file:
                context = parts[-1][-400:] if parts else ""
                parts.append(transcribe_file(client, chunk_file, chunk_path.name, context))
        progress_bar.progress(100)
        return "\n\n".join(part for part in parts if part)
