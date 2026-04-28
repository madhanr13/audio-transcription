# 🎙️ TranscribeAI — Audio Transcription Dashboard

A Python web app that transcribes audio/video files using OpenAI Whisper, 
displays timestamped segments, and lets you export as `.txt` or `.docx`.

Built as a portfolio project for a **Python Developer Intern** role.

---

## ✅ Features

- Upload MP3, MP4, WAV, M4A, FLAC, OGG, WEBM files
- Transcribe using OpenAI Whisper (runs fully offline/locally)
- Choose model size: tiny → large (speed vs accuracy tradeoff)
- View full transcript or timestamped segments
- Stats: word count, segment count, audio duration, processing time
- Export transcript as `.txt` or `.docx`

---

## 🛠️ Setup & Run

### 1. Prerequisites

- Python 3.9+
- ffmpeg installed on your system

**Install ffmpeg:**
```bash
# macOS
brew install ffmpeg

# Ubuntu/Debian
sudo apt install ffmpeg

# Windows — download from https://ffmpeg.org/download.html
```

### 2. Clone / download this project

```bash
cd transcription_app
```

### 3. Create a virtual environment (recommended)

```bash
python -m venv venv
source venv/bin/activate        # macOS/Linux
venv\Scripts\activate           # Windows
```

### 4. Install dependencies

```bash
pip install -r requirements.txt
```

> ⚠️ First run will download the Whisper model (~74MB for "base"). This is one-time only.

### 5. Run the app

```bash
streamlit run app.py
```

Open your browser at **http://localhost:8501**

---

## 📁 Project Structure

```
transcription_app/
├── app.py              # Main Streamlit application
├── requirements.txt    # Python dependencies
└── README.md           # This file
```

---

## 🧠 How It Works

1. User uploads an audio/video file via the browser UI
2. File is saved to a temp location on disk
3. `whisper.load_model()` loads the selected model (cached after first load)
4. `model.transcribe()` runs inference and returns segments with timestamps
5. Results are displayed in the UI; user can export via `python-docx` or plain text

---

## 🚀 Model Guide

| Model  | Size     | Speed      | Best For              |
|--------|----------|------------|-----------------------|
| tiny   | ~39M     | ~32x       | Quick drafts          |
| base   | ~74M     | ~16x       | General use ✅        |
| small  | ~244M    | ~6x        | Better accuracy       |
| medium | ~769M    | ~2x        | High accuracy         |
| large  | ~1550M   | ~1x        | Best accuracy         |

---

## 💡 Possible Extensions

- Speaker diarization (who said what)
- Multi-language support (Whisper supports 99 languages)
- Summarization via OpenAI API
- SRT subtitle export
- Batch file processing

---

## 📦 Dependencies

- [streamlit](https://streamlit.io) — Web UI framework
- [openai-whisper](https://github.com/openai/whisper) — Speech recognition
- [python-docx](https://python-docx.readthedocs.io) — Word document export
- [ffmpeg-python](https://github.com/kkroening/ffmpeg-python) — Audio processing
