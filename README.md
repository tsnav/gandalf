# Gandalf — Meeting Recorder & Assistant

A personal desktop assistant (Python + tkinter) that records meetings, transcribes
them with speaker identification, summarizes them with AI, and tracks action items
in a persistent digest.

## Features

- **Record** — captures meeting audio via OBS Studio.
- **Transcribe** — local transcription with [WhisperX](https://github.com/m-bain/whisperX)
  and [pyannote](https://github.com/pyannote/pyannote-audio) speaker diarization.
  Speakers are auto-labeled (`Speaker 1`, `Speaker 2`, …) with timestamps.
- **Summarize** — generates a structured DOCX summary via the Claude CLI, with
  chunked summarization for long transcripts.
- **Digest** — manages action items (To-Do / Next Steps / Follow-Up) parsed from
  summaries, with filtering by project and owner, drag-and-drop reordering, and
  DOCX/TXT export.

## Tech stack

- Python 3.12 + tkinter
- WhisperX + pyannote (speaker diarization)
- python-docx (DOCX generation and parsing)
- Claude CLI (summarization)
- JSON persistence

## Requirements

- Python 3.12
- [OBS Studio](https://obsproject.com/) (recording)
- [FFmpeg](https://ffmpeg.org/) (audio extraction)
- `pip install whisperx python-docx`
- A HuggingFace account with access to the gated `pyannote` diarization models,
  plus a read token (stored locally in `digest_config.json`, which is gitignored).

## Notes

This is a personal project. Local configuration, recordings, transcripts, and the
HuggingFace token are intentionally excluded from version control.
