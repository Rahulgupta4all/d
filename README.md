
# MR DOCX → Decipher XML Prototype

A lightweight web tool that:
- Uploads a `.docx` questionnaire
- Parses Single/Multi/Grid questions
- Generates **Decipher XML** only (right pane)
- Adds `<comment>` instruction (can be suppressed)
- Row/column randomization + optional anchoring of NA/exclusive rows
- Full export at `/xml/<sessionId>`

## Quick Start
```bash
python -m venv .venv
# macOS/Linux
. .venv/bin/activate
# Windows (PowerShell)
# .venv\Scripts\Activate.ps1
pip install -r requirements.txt
uvicorn main:app --reload
```
Open: http://127.0.0.1:8000

Use `sample/survey.docx` or upload your own.
