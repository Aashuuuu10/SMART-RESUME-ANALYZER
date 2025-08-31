#!/usr/bin/env python3
# Smart Resume Analyzer (Tkinter)
# Author: ChatGPT
# Generated on 2025-08-25

# Description:
#   - Open a resume (PDF/DOCX/TXT)
#   - Extract text
#   - Optional: paste Job Description (JD)
#   - Analyze for contacts, skills, sections, experience, ATS-friendliness
#   - Compute match score vs JD keywords
#   - Export a report (.txt/.md)
#
# NOTE: Install dependencies from requirements.txt before running:
#   pip install -r requirements.txt
#
import os
import re
import sys
import math
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from dataclasses import dataclass, field
from typing import List, Dict, Tuple, Optional, Set

# -------- Optional dependencies (handled gracefully) --------
PDF_AVAILABLE = True
DOCX_AVAILABLE = True
try:
    import PyPDF2
except Exception:
    PDF_AVAILABLE = False

try:
    import docx  # python-docx
except Exception:
    DOCX_AVAILABLE = False

EMAIL_RE = re.compile(r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{{2,}}')
PHONE_RE = re.compile(r'(\+?\d[\d\s\-()]{7,}\d)')
URL_RE   = re.compile(r'(https?://[^\s)]+)')

SECTION_KEYWORDS = {
    "summary": ["summary", "objective", "profile", "about me"],

    "experience": ["experience", "work experience", "employment", "professional experience"],
    "projects": ["projects", "project work"],
    "education": ["education", "academics", "qualifications"],
    "skills": ["skills", "technical skills", "skills & tools", "core competencies"],
    "certifications": ["certifications", "certificates", "achievements"],
    "awards": ["awards", "honors"],
    "links": ["links", "profiles"],

   }

# A lightweight default skill lexicon (you can extend from settings panel if needed)
DEFAULT_SKILLS = [
    # Programming & scripting
    "python","java","c","c++","c#","javascript","typescript","go","rust","scala","kotlin","php","r",
    # Web
    "html","css","react","vue","angular","node","express","next.js","redux","tailwind","sass","bootstrap",
    # Data
    "sql","mysql","postgresql","mongodb","pandas","numpy","matplotlib","seaborn","power bi","tableau","excel",
    # ML/AI
    "machine learning","deep learning","scikit-learn","tensorflow","pytorch","nlp","computer vision","opencv",
    # Cloud/DevOps
    "git","github","gitlab","docker","kubernetes","aws","gcp","azure","ci/cd","linux","bash",
    # Mobile & Apps
    "android","kotlin","swift","flutter","dart","react native",
]

STOPWORDS = set("""a an the and or but if while this that those these with to for of in on at by as from into onto over under again further then once here there all any both each few more most other some such no nor not only own same so than too very can will just don should now""".split())

def normalize_text(s: str) -> str:
    s = s.replace('\x00',' ')
    return ' '.join(s.split())

def extract_text_from_pdf(path: str) -> str:
    if not PDF_AVAILABLE:
        raise RuntimeError("PyPDF2 not installed.")
    text_parts = []
    with open(path, 'rb') as f:
        reader = PyPDF2.PdfReader(f)
        for i, page in enumerate(reader.pages):
            try:
                text_parts.append(page.extract_text() or "")
            except Exception:
                # fallback: ignore problematic page
                pass
    return normalize_text("\n".join(text_parts))

def extract_text_from_docx(path: str) -> str:
    if not DOCX_AVAILABLE:
        raise RuntimeError("python-docx not installed.")
    d = docx.Document(path)
    parts = []
    for p in d.paragraphs:
        parts.append(p.text)
    # tables content
    for t in d.tables:
        for row in t.rows:
            parts.append(" | ".join(cell.text for cell in row.cells))
    return normalize_text("\n".join(parts))

def guess_years_of_experience(text: str) -> float:
    # Rough estimation based on patterns like "X years" or date ranges
    years = 0.0
    for m in re.finditer(r'(\d+(?:\.\d+)?)\s*(?:\+?\s*)?(?:years|yrs|yr)', text, flags=re.I):
        try:
            years = max(years, float(m.group(1)))
        except:
            pass
    # Check year ranges like 2021-2024
    ranges = re.findall(r'((20\d{{2}}|19\d{{2}})\s*[–\-]\s*(20\d{{2}}|19\d{{2}}))', text)
    for rng, y1, y2 in ranges:
        try:
            span = int(y2) - int(y1)
            if 0 < span < 50:
                years = max(years, float(span))
        except:
            pass
    return round(years, 1)

def tokenize(text: str) -> List[str]:
    tokens = re.findall(r"[A-Za-z][A-Za-z\.\+#/\-]*", text.lower())
    return [t for t in tokens if t not in STOPWORDS]

def extract_skills(text: str, skill_lexicon: List[str]) -> Tuple[Set[str], Dict[str, int]]:
    tokens = tokenize(text)
    joined = " " + " ".join(tokens) + " "
    found = set()
    tf = {}
    # match single/multi-word skills
    for skill in skill_lexicon:
        s = skill.lower()
        if f" {{s}} " in joined:
            found.add(skill)
            tf[skill] = joined.count(f" {{s}} ")
    return found, tf

def section_presence(text: str) -> Dict[str, bool]:
    presence = {}
    low = text.lower()
    for name, keys in SECTION_KEYWORDS.items():
        present = any(re.search(r'\b' + re.escape(k) + r'\b', low) for k in keys)
        presence[name] = bool(present)
    return presence

def jd_keywords(jd_text: str) -> Set[str]:
    tokens = tokenize(jd_text)
    # simple keyword set after removing stopwords
    return set(tokens)

from dataclasses import dataclass, field

@dataclass
class AnalysisResult:
    emails: List[str] = field(default_factory=list)
    phones: List[str] = field(default_factory=list)
    links: List[str] = field(default_factory=list)
    word_count: int = 0
    sections: Dict[str, bool] = field(default_factory=dict)
    skills_found: Set[str] = field(default_factory=set)
    top_skill_hits: List[Tuple[str,int]] = field(default_factory=list)
    years_of_experience: float = 0.0
    match_score: int = 0
    matched_keywords: List[str] = field(default_factory=list)
    missing_keywords: List[str] = field(default_factory=list)
    suggestions: List[str] = field(default_factory=list)

class Analyzer:
    def __init__(self, skill_lexicon: Optional[List[str]] = None):
        self.skill_lexicon = list(dict.fromkeys((skill_lexicon or DEFAULT_SKILLS)))  # unique preserve order

    def analyze(self, text: str, jd_text: str = "") -> AnalysisResult:
        text_norm = normalize_text(text)
        res = AnalysisResult()
        res.word_count = len(text_norm.split())

        res.emails = sorted(set(EMAIL_RE.findall(text_norm)))
        res.phones = sorted(set(PHONE_RE.findall(text_norm)))
        res.links  = sorted(set(URL_RE.findall(text_norm)))

        res.sections = section_presence(text_norm)

        skills_found, tf = extract_skills(text_norm, self.skill_lexicon)
        res.skills_found = skills_found
        res.top_skill_hits = sorted(tf.items(), key=lambda x: (-x[1], x[0]))[:20]

        res.years_of_experience = guess_years_of_experience(text_norm)

        # JD match
        if jd_text.strip():
            jd_keys = jd_keywords(jd_text)
            resume_tokens = set(tokenize(text_norm))
            matched = sorted(k for k in jd_keys if k in resume_tokens)
            missing = sorted(k for k in jd_keys if k not in resume_tokens)
            coverage = (len(matched) / max(1, len(jd_keys)))
            bonus = len(skills_found & jd_keys) / max(1, len(jd_keys))
            res.match_score = int(round((0.85 * coverage + 0.15 * bonus) * 100))
            res.matched_keywords = matched[:100]
            res.missing_keywords = missing[:100]
        else:
            res.match_score = 0

        # Suggestions
        sugg = []
        if not res.sections.get("summary"): sugg.append("Add a 2–3 line Professional Summary at the top.")
        if not res.sections.get("skills"): sugg.append("Include a Skills section with grouped tools/technologies.")
        if not res.sections.get("experience"): sugg.append("Add recent Work Experience with impact bullets (STAR).")
        if not res.sections.get("projects"): sugg.append("Showcase 2–4 Projects with metrics and links.")
        if not res.sections.get("education"): sugg.append("Add Education with degree, institute, CGPA/percentage.")
        if res.word_count > 900: sugg.append("Your resume is quite long. Aim for 1 page (0–3 yrs) or 2 pages (3–10 yrs).")
        if res.word_count < 250: sugg.append("Your resume looks short; add details, metrics, and outcomes.")
        if not res.emails: sugg.append("Add a professional email address.")
        if not res.phones: sugg.append("Add a reachable phone number with country code.")
        if not res.links: sugg.append("Add links: GitHub/LinkedIn/Portfolio.")
        if res.years_of_experience == 0.0: sugg.append("Mention timelines (e.g., 06/2023–08/2024) to reflect experience clearly.")
        if not skills_found: sugg.append("Add relevant technical keywords to pass ATS scans.")
        res.suggestions = sugg[:15]
        return res

def render_report(result: AnalysisResult, file_name: str, jd_provided: bool) -> str:
    lines = []
    lines.append(f"# Smart Resume Analyzer Report — {os.path.basename(file_name)}")
    lines.append("")
    lines.append("## Contact Info")
    lines.append(f"- Emails: {', '.join(result.emails) if result.emails else '—'}")
    lines.append(f"- Phones: {', '.join(result.phones) if result.phones else '—'}")
    lines.append(f"- Links: {', '.join(result.links) if result.links else '—'}")
    lines.append("")
    lines.append("## Quick Stats")
    lines.append(f"- Word count: {result.word_count}")
    lines.append(f"- Estimated years of experience: {result.years_of_experience}")
    lines.append("")
    lines.append("## Sections Detected")
    for sec, present in result.sections.items():
        lines.append(f"- {sec.capitalize()}: {'✅' if present else '❌'}")
    lines.append("")
    lines.append("## Top Skills Detected")
    if result.top_skill_hits:
        for skill, cnt in result.top_skill_hits[:15]:
            lines.append(f"- {skill} ×{cnt}")
    else:
        lines.append("- —")
    lines.append("")
    if jd_provided:
        lines.append("## JD Match")
        lines.append(f"- Match score: {result.match_score}/100")
        lines.append(f"- Matched keywords ({len(result.matched_keywords)}): {', '.join(result.matched_keywords) if result.matched_keywords else '—'}")
        lines.append(f"- Missing keywords ({len(result.missing_keywords)}): {', '.join(result.missing_keywords) if result.missing_keywords else '—'}")
        lines.append("")
    lines.append("## Suggestions (Actionable)")
    for s in result.suggestions:
        lines.append(f"- {s}")
    return "\n".join(lines)

class App(ttk.Frame):
    def __init__(self, master):
        super().__init__(master)
        self.master = master
        self.pack(fill='both', expand=True)
        master.title("SMART RESUME ANALYZER")
        master.geometry("1080x680")
        master.minsize(900, 600)

        # State
        self.file_path: Optional[str] = None
        self.resume_text: str = ""
        self.analyzer = Analyzer()
        self.analysis: Optional[AnalysisResult] = None

        # Layout: Left actions | Center preview | Right analysis
        self._build_ui()

    def _build_ui(self):
        self.columnconfigure(0, weight=0)  # left
        self.columnconfigure(1, weight=2)  # center
        self.columnconfigure(2, weight=1)  # right
        self.rowconfigure(0, weight=1)

        # Left panel (actions)
        left = ttk.Frame(self, padding=12)
        left.grid(row=0, column=0, sticky="nsw")

        ttk.Label(left, text="Actions", font=("Segoe UI", 12, "bold")).pack(anchor='w', pady=(0,8))
        ttk.Button(left, text="Open Resume (PDF/DOCX/TXT)", command=self.open_file).pack(fill='x', pady=4)
        ttk.Button(left, text="Analyze", command=self.run_analysis).pack(fill='x', pady=4)
        ttk.Button(left, text="Export Report", command=self.export_report).pack(fill='x', pady=4)
        ttk.Separator(left, orient='horizontal').pack(fill='x', pady=10)
        ttk.Label(left, text="Job Description (optional):").pack(anchor='w')
        self.jd_text = tk.Text(left, height=10, width=34, wrap='word')
        self.jd_text.pack(fill='both', pady=4)
        ttk.Button(left, text="Clear JD", command=lambda: self.jd_text.delete('1.0','end')).pack(fill='x', pady=2)

        ttk.Separator(left, orient='horizontal').pack(fill='x', pady=10)
        ttk.Label(left, text="Skill Lexicon (comma separated, optional):").pack(anchor='w')
        self.skill_entry = tk.Text(left, height=6, width=34, wrap='word')
        self.skill_entry.insert('1.0', ", ".join(DEFAULT_SKILLS))
        self.skill_entry.pack(fill='both', pady=4)
        ttk.Button(left, text="Apply Skills", command=self.apply_custom_skills).pack(fill='x', pady=2)

        # Center panel (resume preview)
        center = ttk.Frame(self, padding=12)
        center.grid(row=0, column=1, sticky="nsew")
        center.rowconfigure(1, weight=1)
        ttk.Label(center, text="Resume Text Preview", font=("Segoe UI", 12, "bold")).grid(row=0, column=0, sticky='w')
        self.preview = tk.Text(center, wrap='word')
        self.preview.grid(row=1, column=0, sticky='nsew')
        self.preview.configure(state='disabled')
        pv_scroll = ttk.Scrollbar(center, command=self.preview.yview)
        self.preview['yscrollcommand'] = pv_scroll.set
        pv_scroll.grid(row=1, column=1, sticky='ns')

        # Right panel (analysis)
        right = ttk.Frame(self, padding=12)
        right.grid(row=0, column=2, sticky="nsew")
        right.rowconfigure(1, weight=1)
        ttk.Label(right, text="Analysis Result", font=("Segoe UI", 12, "bold")).grid(row=0, column=0, sticky='w')
        self.result_box = tk.Text(right, wrap='word', state='disabled')
        self.result_box.grid(row=1, column=0, sticky='nsew')
        rb_scroll = ttk.Scrollbar(right, command=self.result_box.yview)
        self.result_box['yscrollcommand'] = rb_scroll.set
        rb_scroll.grid(row=1, column=1, sticky='ns')

        # Status bar
        self.status = ttk.Label(self, text="Ready.", anchor='w', relief='sunken')
        self.status.grid(row=1, column=0, columnspan=3, sticky='we')

    def set_status(self, msg: str):
        self.status.config(text=msg)
        self.status.update_idletasks()

    def open_file(self):
        path = filedialog.askopenfilename(
            title="Select Resume",
            filetypes=[("All Supported","*.pdf *.docx *.txt"),("PDF","*.pdf"),("Word (docx)","*.docx"),("Text","*.txt")]
        )
        if not path:
            return
        try:
            text = ""
            if path.lower().endswith(".pdf"):
                text = extract_text_from_pdf(path)
            elif path.lower().endswith(".docx"):
                text = extract_text_from_docx(path)
            elif path.lower().endswith(".txt"):
                with open(path, "r", encoding="utf-8", errors="ignore") as f:
                    text = f.read()
            else:
                raise RuntimeError("Unsupported file format.")
            self.file_path = path
            self.resume_text = text
            self.preview.configure(state='normal')
            self.preview.delete('1.0','end')
            self.preview.insert('1.0', text if text.strip() else "[No text extracted. If it's a scanned PDF, please convert to OCR text.]")
            self.preview.configure(state='disabled')
            self.set_status(f"Loaded: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read file:\n{e}")
            self.set_status("Failed to load file.")

    def apply_custom_skills(self):
        raw = self.skill_entry.get('1.0','end').strip()
        skills = [s.strip() for s in raw.split(',') if s.strip()]
        if not skills:
            messagebox.showwarning("Skills", "Please provide at least one skill or keep defaults.")
            return
        self.analyzer = Analyzer(skills)
        messagebox.showinfo("Skills", "Custom skill lexicon applied!")

    def run_analysis(self):
        if not self.resume_text.strip():
            messagebox.showwarning("Analyze", "Please load a resume first.")
            return
        jd = self.jd_text.get('1.0','end').strip()
        try:
            self.analysis = self.analyzer.analyze(self.resume_text, jd)
            self.show_result(self.analysis, bool(jd))
            self.set_status("Analysis complete.")
        except Exception as e:
            messagebox.showerror("Error", f"Analysis failed:\n{e}")
            self.set_status("Analysis failed.")

    def show_result(self, res: AnalysisResult, jd_provided: bool):
        lines = []
        lines.append("CONTACT")
        lines.append(f"Emails: {', '.join(res.emails) if res.emails else '—'}")
        lines.append(f"Phones: {', '.join(res.phones) if res.phones else '—'}")
        lines.append(f"Links : {', '.join(res.links) if res.links else '—'}")
        lines.append("")
        lines.append("STATS")
        lines.append(f"Word Count: {res.word_count}")
        lines.append(f"Years of Experience (est.): {res.years_of_experience}")
        lines.append("")
        lines.append("SECTIONS")
        for sec, present in res.sections.items():
            lines.append(f"- {sec.capitalize():12s} : {'YES' if present else 'NO'}")
        lines.append("")
        lines.append("TOP SKILLS")
        if res.top_skill_hits:
            for skill, cnt in res.top_skill_hits[:15]:
                lines.append(f"- {skill} x{cnt}")
        else:
            lines.append("- —")
        lines.append("")
        if jd_provided:
            lines.append("JD MATCH")
            lines.append(f"Score: {res.match_score}/100")
            lines.append(f"Matched: {', '.join(res.matched_keywords) if res.matched_keywords else '—'}")
            lines.append(f"Missing: {', '.join(res.missing_keywords) if res.missing_keywords else '—'}")
            lines.append("")
        lines.append("SUGGESTIONS")
        for s in res.suggestions:
            lines.append(f"- {s}")

        self.result_box.configure(state='normal')
        self.result_box.delete('1.0','end')
        self.result_box.insert('1.0', "\n".join(lines))
        self.result_box.configure(state='disabled')

    def export_report(self):
        if not self.analysis:
            messagebox.showwarning("Export", "Run analysis first.")
            return
        initname = "resume_analysis_report.md"
        dest = filedialog.asksaveasfilename(
            defaultextension=".md",
            initialfile=initname,
            filetypes=[("Markdown",".md"),("Text",".txt"),("All Files","*.*")]
        )
        if not dest:
            return
        try:
            jd_provided = bool(self.jd_text.get('1.0','end').strip())
            report = render_report(self.analysis, self.file_path or 'resume', jd_provided)
            with open(dest, "w", encoding="utf-8") as f:
                f.write(report)
            messagebox.showinfo("Export", f"Report saved to:\n{dest}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export:\n{e}")

def main():
    root = tk.Tk()
    # Try to use a nicer ttk theme if available; otherwise default
    style = ttk.Style(root)
    try:
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    app = App(root)
    app.mainloop()

if __name__ == "__main__":
    main()
