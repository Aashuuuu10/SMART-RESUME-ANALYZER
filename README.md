# SMART RESUME ANALYZER (Python + Tkinter)

A lightweight ATS-style resume analyzer you can submit as a college project.

## Features
- Open resume files: **PDF / DOCX / TXT**
- Extracts text (PDF via PyPDF2, DOCX via python-docx)
- Detects **contact info** (email, phone, links)
- Checks for **key sections**: Summary, Skills, Experience, Projects, Education, etc.
- Finds **skills/technologies** from a customizable lexicon
- Estimates **years of experience**
- Paste **Job Description (JD)** to compute a match score and see missing keywords
- **Export report** to Markdown/Text

## Quick Start
1. **Install Python 3.9+** (recommended).
2. Create a virtual environment (optional but recommended):
   ```bash
   python -m venv venv
   source venv/bin/activate  # Windows: venv\Scripts\activate
   ```
3. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```
4. **Run**:
   ```bash
   python main.py
   ```

## Dependencies
- `PyPDF2` — PDF text extraction
- `python-docx` — DOCX reading (skip if you only use PDF/TXT)
- `tkinter` — comes with Python on Windows/macOS; on Linux install via package manager if missing

## Notes
- For **scanned PDFs**, text may not extract (need OCR). Convert to text or DOCX first.
- You can **edit the skill list** in the left panel or extend `DEFAULT_SKILLS` in `main.py`.
- Report exports to `.md` so you can submit or print it.

## File Structure
```
SmartResumeAnalyzer/
├── main.py
├── requirements.txt
└── README.md
```

## Viva Points (What to say)
- We tokenize the resume, detect contact info via regex, and compute section presence by keyword heuristics.
- Skills are matched via a customizable lexicon; term frequencies highlight emphasis.
- JD match uses simple keyword coverage with a small bonus for skill overlaps.
- Provide actionable suggestions based on missing sections, low/high word count, and contact/link presence.

Good luck! 🚀
