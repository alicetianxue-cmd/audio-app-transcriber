# Audio App

Audio App is a Streamlit website that turns uploaded recordings into editable transcripts and downloadable Word documents using OpenAI Whisper.

## Features

- Upload MP3, MP4, MPEG, M4A, OGG, WAV, or WEBM audio.
- Automatically split recordings larger than the direct transcription limit.
- Transcribe with the `whisper-1` model.
- Edit the transcript in the browser.
- Export a formatted `.docx` Word document.

## Run locally

1. Install Python dependencies: `pip install -r requirements.txt`
2. Install FFmpeg and make sure `ffmpeg` is available on your PATH.
3. Set `OPENAI_API_KEY` in your environment.
4. Run `streamlit run app.py`.

## Deploy on Streamlit Community Cloud

1. Push this project to a GitHub repository.
2. Create a Streamlit Community Cloud app using `app.py` as the entry point.
3. In the app's **Settings > Secrets**, add your existing key:

   ```toml
   OPENAI_API_KEY = "your-existing-openai-api-key"
   ```

The uploaded audio is processed temporarily and is not saved by this app.
