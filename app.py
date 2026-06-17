
from __future__ import annotations

import re
import csv
import json
import time
import html
import uuid
import hashlib
import zipfile
import xml.etree.ElementTree as ET
from io import BytesIO, StringIO
from pathlib import Path
from collections import Counter

import requests
import streamlit as st
import fitz
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
try:
    from pptx import Presentation
except Exception:
    Presentation = None

st.set_page_config(page_title="Graduate Study Assistant V11.2", page_icon="📚", layout="wide")

# =========================================================
# STYLE
# =========================================================
st.markdown("""
<style>
html, body, [class*="css"] { font-family: Segoe UI, Arial, sans-serif; }
.block-container { padding-top: 1.0rem; max-width: 1380px; }
.hero {
    background: linear-gradient(135deg,#0f172a,#1e3a8a,#6d28d9);
    color: white !important;
    padding: 30px 34px;
    border-radius: 22px;
    margin-bottom: 20px;
    box-shadow: 0 12px 32px rgba(15,23,42,.18);
}
.hero h1 { margin:0; font-size:36px; color:white !important; }
.hero p { margin:9px 0 0 0; color:#dbeafe !important; font-size:16px; }
section[data-testid="stSidebar"] {
    background: linear-gradient(180deg,#0f172a,#111827,#1e1b4b) !important;
}
section[data-testid="stSidebar"] * { color:#f8fafc !important; }
.study-card {
    background:#ffffff !important; color:#172033 !important;
    border:1px solid #dbe3ef; border-radius:18px;
    padding:18px 20px; margin:12px 0;
    box-shadow:0 7px 20px rgba(15,23,42,.08);
}
.study-card * { color:#172033 !important; }
.summary-card { border-left:8px solid #16a34a; background:#f0fdf4 !important; }
.important-card { border-left:8px solid #f59e0b; background:#fffbeb !important; }
.why-card { border-left:8px solid #2563eb; background:#eff6ff !important; }
.warning-card { border-left:8px solid #dc2626; background:#fef2f2 !important; }
.purple-card { border-left:8px solid #7c3aed; background:#f5f3ff !important; }
.neutral-card { border-left:8px solid #64748b; background:#f8fafc !important; }
.note-title {
    color:#1e3a8a !important; border-bottom:2px solid #bfdbfe;
    padding-bottom:8px; margin-top:24px;
}
.term-badge {
    display:inline-block; background:#e0e7ff; color:#312e81 !important;
    border-radius:999px; padding:7px 12px; margin:4px; font-weight:800;
}
.section-ribbon {
    background:linear-gradient(135deg,#eff6ff,#f5f3ff); border:1px solid #dbeafe;
    border-left:8px solid #2563eb; padding:16px 18px; border-radius:18px; margin:14px 0;
}
.section-ribbon h3 { margin:0; color:#1e3a8a !important; }
.section-ribbon p { margin:6px 0 0 0; color:#334155 !important; }
.diagram-box {
    background:#0f172a !important; color:#e0f2fe !important;
    border-radius:18px; padding:22px; white-space:pre-wrap;
    font-family:Consolas, monospace; line-height:1.58; font-size:15px;
}
.visual-card {
    background:linear-gradient(135deg,#ffffff,#eff6ff) !important;
    color:#172033 !important; border:1px solid #bfdbfe;
    border-radius:20px; padding:22px; margin:14px 0;
}
.visual-row { display:flex; gap:12px; align-items:center; justify-content:center; flex-wrap:wrap; }
.visual-node {
    min-width:150px; text-align:center; background:white; border:2px solid #60a5fa;
    border-radius:18px; padding:14px 16px; font-weight:900;
    color:#1e3a8a !important; box-shadow:0 6px 16px rgba(37,99,235,.14);
}
.visual-arrow { font-size:28px; font-weight:900; color:#7c3aed !important; }
.copy-box {
    background:#ffffff !important; color:#111827 !important;
    border:1px solid #dbe3ef; border-radius:16px; padding:20px;
    white-space:pre-wrap; line-height:1.62; max-height:700px; overflow-y:auto;
}
.quiz-explain {
    background:#eff6ff !important; color:#172033 !important;
    border-left:7px solid #2563eb; border-radius:14px; padding:14px 16px; margin-top:10px;
}
.memory-box {
    background:#ecfdf5 !important; color:#172033 !important;
    border-left:7px solid #22c55e; border-radius:14px; padding:14px 16px; margin:10px 0;
}
.exam-tip {
    background:#fff7ed !important; color:#172033 !important;
    border-left:7px solid #f97316; border-radius:14px; padding:14px 16px; margin:10px 0;
}
.stTabs [data-baseweb="tab-list"] {
    gap:8px; background:#f8fafc; padding:10px; border-radius:16px;
    border:1px solid #dbe3ef; overflow-x:auto; white-space:nowrap;
}
.stTabs [data-baseweb="tab"] {
    background:white; border-radius:12px; padding:9px 12px;
    border:1px solid #dbe3ef; font-weight:800; min-width:fit-content;
}
.stTabs [aria-selected="true"] {
    background:linear-gradient(135deg,#2563eb,#7c3aed) !important; color:white !important;
}

.deep-note-card {
    background:#ffffff !important;
    color:#172033 !important;
    border:1px solid #dbe3ef;
    border-radius:18px;
    padding:20px;
    margin:14px 0;
    box-shadow:0 8px 22px rgba(15,23,42,.08);
}
.deep-note-card h3 {
    color:#1e3a8a !important;
    margin-top:0;
}
.deep-grid {
    display:grid;
    grid-template-columns: 1fr 1fr;
    gap:14px;
}
.deep-box {
    background:#f8fafc !important;
    border:1px solid #e2e8f0;
    border-radius:14px;
    padding:14px 16px;
    color:#172033 !important;
}
.deep-box b { color:#1e3a8a !important; }
.deep-box.green { background:#f0fdf4 !important; border-left:6px solid #22c55e; }
.deep-box.blue { background:#eff6ff !important; border-left:6px solid #2563eb; }
.deep-box.orange { background:#fff7ed !important; border-left:6px solid #f97316; }
.deep-box.red { background:#fef2f2 !important; border-left:6px solid #ef4444; }
.deep-box.purple { background:#f5f3ff !important; border-left:6px solid #7c3aed; }
.answer-formula {
    background:linear-gradient(135deg,#eef2ff,#f8fafc) !important;
    border:1px solid #c7d2fe;
    border-left:7px solid #4f46e5;
    border-radius:14px;
    padding:14px 16px;
    margin-top:14px;
    color:#172033 !important;
}
@media (max-width: 900px) {
    .deep-grid { grid-template-columns: 1fr; }
}


.question-card {
    background:linear-gradient(135deg,#ffffff,#f8fafc) !important;
    color:#172033 !important;
    border:1px solid #dbe3ef;
    border-left:8px solid #0ea5e9;
    border-radius:18px;
    padding:18px 20px;
    margin:14px 0;
    box-shadow:0 8px 22px rgba(15,23,42,.08);
}
.question-card h4 { color:#075985 !important; margin:0 0 10px 0; }
.answer-card {
    background:#ecfeff !important;
    border:1px solid #a5f3fc;
    border-left:7px solid #06b6d4;
    border-radius:14px;
    padding:14px 16px;
    margin-top:10px;
    color:#172033 !important;
}
.evidence-card {
    background:#f0fdf4 !important;
    border:1px solid #bbf7d0;
    border-left:7px solid #22c55e;
    border-radius:14px;
    padding:14px 16px;
    margin-top:10px;
    color:#172033 !important;
}
.pro-summary-panel {
    background:linear-gradient(135deg,#f8fafc,#eef2ff) !important;
    border:1px solid #c7d2fe;
    border-left:8px solid #4f46e5;
    border-radius:18px;
    padding:18px 20px;
    margin:14px 0;
    color:#172033 !important;
}
.pro-summary-panel h4 { color:#312e81 !important; margin:0 0 8px 0; }
.section-summary-card {
    background:#ffffff !important;
    border:1px solid #dbe3ef;
    border-left:7px solid #7c3aed;
    border-radius:16px;
    padding:16px 18px;
    margin:12px 0;
    color:#172033 !important;
}
.section-summary-card h4 { color:#5b21b6 !important; margin:0 0 8px 0; }
.final-badge {
    display:inline-block;
    padding:8px 13px;
    border-radius:999px;
    background:#dcfce7;
    color:#166534 !important;
    border:1px solid #86efac;
    font-weight:800;
    margin:4px 6px 4px 0;
}


/* V10 animated hero */
.hero {
    position: relative;
    overflow: hidden;
    background:
      radial-gradient(circle at 15% 20%, rgba(34,197,94,.35), transparent 22%),
      radial-gradient(circle at 85% 30%, rgba(168,85,247,.45), transparent 24%),
      linear-gradient(135deg,#07111f,#102a6b 45%,#6d28d9);
    color: white !important;
    padding: 34px 38px !important;
    border-radius: 26px !important;
    margin-bottom: 20px;
    box-shadow: 0 16px 45px rgba(15,23,42,.28);
}
.hero:before {
    content:"";
    position:absolute;
    inset:-80px;
    background:
      linear-gradient(115deg, transparent 0%, rgba(255,255,255,.14) 42%, transparent 58%),
      radial-gradient(circle, rgba(255,255,255,.18) 1px, transparent 2px);
    background-size: 260px 260px, 28px 28px;
    animation: heroFloat 9s linear infinite;
    opacity:.65;
}
.hero:after {
    content:"";
    position:absolute;
    right:-80px;
    top:-80px;
    width:240px;
    height:240px;
    border-radius:999px;
    background:rgba(255,255,255,.09);
    animation: pulseOrb 4.5s ease-in-out infinite;
}
.hero-content { position:relative; z-index:2; display:flex; gap:20px; align-items:center; }
.hero-icon {
    width:74px; height:74px; border-radius:22px;
    background:rgba(255,255,255,.13);
    border:1px solid rgba(255,255,255,.22);
    display:flex; align-items:center; justify-content:center;
    box-shadow: inset 0 0 30px rgba(255,255,255,.08), 0 10px 24px rgba(0,0,0,.18);
    animation: iconFloat 3.8s ease-in-out infinite;
    font-size:38px;
}
.hero h1 { margin:0; font-size:38px; line-height:1.12; color:white !important; letter-spacing:-.5px; }
.hero p { margin:10px 0 0 0; color:#dbeafe !important; font-size:17px; max-width:980px; }
.hero-badges { margin-top:14px; display:flex; gap:10px; flex-wrap:wrap; }
.hero-badge {
    color:#e0f2fe !important;
    background:rgba(255,255,255,.12);
    border:1px solid rgba(255,255,255,.20);
    border-radius:999px;
    padding:7px 11px;
    font-size:13px;
    font-weight:800;
}
@keyframes heroFloat {
    0% { transform: translateX(-120px) translateY(0) rotate(0deg); }
    100% { transform: translateX(120px) translateY(30px) rotate(2deg); }
}
@keyframes pulseOrb {
    0%,100% { transform:scale(.92); opacity:.55; }
    50% { transform:scale(1.08); opacity:.95; }
}
@keyframes iconFloat {
    0%,100% { transform:translateY(0) rotate(-2deg); }
    50% { transform:translateY(-8px) rotate(3deg); }
}


/* V10.1 radio visibility fix */
div[data-testid="stRadio"] label,
div[data-testid="stRadio"] p,
div[data-testid="stRadio"] span {
    visibility: visible !important;
}
div[data-testid="stRadio"] [role="radiogroup"] {
    background: transparent !important;
    border: 0 !important;
    padding: 0 !important;
}
/* Make the top section navigator readable without affecting quiz options */
div[data-testid="stRadio"] [role="radiogroup"] label {
    min-height: 28px;
}

</style>
""", unsafe_allow_html=True)

# =========================================================
# DOMAIN GLOSSARIES
# =========================================================
BUSINESS_GLOSSARY = {
    "mba": ("MBA Program", "A graduate business program designed to develop managerial, analytical, leadership, and strategic decision-making abilities.", "It defines the academic program being reviewed.", "MBA curriculum, program review, degree requirements."),
    "business administration": ("Business Administration", "An interdisciplinary field covering management, finance, marketing, accounting, operations, strategy, and organizational decision-making.", "It is the core academic field of the uploaded program review.", "Core MBA courses and professional competencies."),
    "curriculum": ("Curriculum", "The structured set of courses, learning experiences, requirements, sequencing, and assessments in a program.", "Curriculum design determines whether students meet program goals.", "Core courses, electives, sequencing, and capstone experiences."),
    "program review": ("Program Review", "A systematic evaluation of a program’s mission, curriculum, outcomes, quality, resources, and improvement needs.", "It supports accountability and continuous improvement.", "Reviewing an MBA curriculum for coherence and relevance."),
    "learning outcome": ("Learning Outcomes", "Statements describing what students should know or be able to do after completing a course or program.", "They connect curriculum design to assessment and student success.", "Students demonstrate leadership, analytical reasoning, communication, or strategic thinking."),
    "assessment": ("Assessment", "Evidence-based evaluation of whether students meet stated learning outcomes.", "Assessment shows whether the curriculum works and where improvement is needed.", "Rubrics, capstone projects, exams, portfolios, and course-embedded measures."),
    "accreditation": ("Accreditation", "External or formal quality assurance review based on academic and professional standards.", "It supports credibility, quality assurance, and continuous improvement.", "Business-school standards and program review evidence."),
    "credit hours": ("Credit Hours", "Academic units representing workload and degree requirements.", "They determine program structure, pacing, and graduation requirements.", "A course may carry three credit hours."),
    "management": ("Management", "Planning, organizing, leading, and controlling resources to achieve organizational goals.", "Management is a central MBA competency.", "Leadership, organizational behavior, and operations decisions."),
    "marketing": ("Marketing", "Understanding customers, creating value, positioning offerings, and communicating with markets.", "Marketing connects strategy to customer needs and competitive positioning.", "Market analysis, segmentation, branding, and promotion."),
    "finance": ("Finance", "Decision-making about money, investment, risk, capital, and financial performance.", "Finance is essential for strategic and operational business decisions.", "Budgeting, capital structure, valuation, and financial analysis."),
    "accounting": ("Accounting", "Measurement, analysis, and communication of financial information.", "Accounting supports reporting, accountability, and decision-making.", "Financial statements and managerial accounting."),
    "strategy": ("Strategic Management", "Long-term organizational direction, competitive positioning, and resource alignment.", "Strategy integrates multiple business disciplines.", "MBA capstone strategy analysis."),
    "capstone": ("Capstone", "A culminating course or project that integrates program learning.", "It assesses whether students can apply learning holistically.", "Strategic management project or final consulting case."),
    "leadership": ("Leadership", "Influencing individuals and organizations toward goals.", "Leadership development is a major graduate business outcome.", "Team leadership, change management, ethical decision-making."),
    "competency": ("Competency", "A measurable ability combining knowledge, skill, and application.", "Competencies translate curriculum into professional readiness.", "Analytical, communication, leadership, and ethical competencies."),
    "course": ("Course", "A structured instructional unit within a curriculum.", "Courses deliver content and evidence for learning outcomes.", "Core MBA course or elective."),
    "elective": ("Electives", "Courses students choose to customize learning within program requirements.", "Electives allow specialization and flexibility.", "Finance, marketing, analytics, or management electives."),
}

MOLECULAR_GLOSSARY = {
    "dna": ("DNA", "Deoxyribonucleic acid; the main molecule used for long-term storage of hereditary information.", "DNA stores instructions that can be copied, inherited, and expressed.", "Chromosomal DNA contains genes."),
    "rna": ("RNA", "Ribonucleic acid; a nucleic acid involved in gene expression, regulation, and protein synthesis.", "RNA helps convert stored genetic information into cellular activity.", "mRNA, tRNA, rRNA, and regulatory RNAs."),
    "nucleotide": ("Nucleotide", "The monomer of DNA/RNA, made of a sugar, phosphate group, and nitrogenous base.", "Nucleotides build nucleic acid chains and encode sequence information.", "ATP, dATP, and GTP."),
    "nucleoside": ("Nucleoside", "A sugar plus a nitrogenous base, without phosphate.", "This prevents confusion in molecular-structure questions.", "Adenosine is a nucleoside; AMP is a nucleotide."),
    "central dogma": ("Central Dogma", "The usual flow of genetic information from DNA to RNA to protein.", "It links stored genetic information to functional molecules.", "DNA is transcribed into RNA; RNA may be translated into protein."),
    "transcription": ("Transcription", "The process of making RNA from a DNA template.", "It is a major step in gene expression.", "RNA polymerase synthesizes RNA."),
    "translation": ("Translation", "The process of making protein using mRNA information.", "It converts nucleotide sequence into amino acid sequence.", "Ribosomes read codons and build polypeptides."),
}

MOLECULAR_LEAK_TERMS = {
    "dna", "rna", "nucleotide", "nucleoside", "central dogma", "transcription",
    "translation", "sugar-phosphate", "nitrogenous base", "ribonucleic",
    "deoxyribonucleic", "ribosome", "codon", "protein synthesis"
}

STOPWORDS = set("""
there their these those because about which should would could lecture notes introduction important explain used using with from that this have were they single bound student document active uploaded according through across between within while into also such after before during without current previous question answer option correct false true select file page section figure table abstract introduction methods results discussion conclusion references copyright creative commons slide slides chapter powerpoint ppt pptx deck zhou professor lecture
""".split())

# =========================================================
# TEXT EXTRACTION AND CLEANING
# =========================================================
def exact_present(term: str, text: str) -> bool:
    term = term.lower().strip()
    return re.search(r"(?<![a-z0-9])" + re.escape(term) + r"(?![a-z0-9])", text.lower()) is not None

def contains_molecular_leak(text: str) -> bool:
    low = str(text).lower()
    return any(exact_present(t, low) for t in MOLECULAR_LEAK_TERMS)

def repair_pdf_spacing(text: str) -> str:
    replacements = {
        r"\banno\s+tated\b": "annotated",
        r"\banno\s+tation\b": "annotation",
        r"\bbe\s+longing\b": "belonging",
        r"\blitera\s+ture\b": "literature",
        r"\bma\s+terial\b": "material",
        r"\bma\s+terials\b": "materials",
        r"\babi\s+lity\b": "ability",
        r"\bhon\s+eybees\b": "honeybees",
        r"\bhoney\s+bees\b": "honeybees",
        r"\bse\s+quenced\b": "sequenced",
        r"\bsequ\s+enced\b": "sequenced",
        r"\bseque\s+nce\b": "sequence",
        r"\bsequ\s+ence\b": "sequence",
        r"\btran\s+script\b": "transcript",
        r"\btran\s+scripts\b": "transcripts",
        r"\btranscrip\s+tome\b": "transcriptome",
        r"\bcompo\s+nents\b": "components",
        r"\bpoly\s+ethylene\b": "polyethylene",
        r"\blow-\s+density\b": "low-density",
        r"\bcatabo\s+lize\b": "catabolize",
        r"\bdegra\s+dation\b": "degradation",
        r"\borgan\s+isms\b": "organisms",
        r"\bsecre\s+tory\b": "secretory",
        r"\bprote\s+ins\b": "proteins",
        r"\biden\s+tified\b": "identified",
        r"\bidenti\s+fied\b": "identified",
        r"\bassign\s+ed\b": "assigned",
        r"\bnum\s+ber\b": "number",
        r"\bgen\s+omes\b": "genomes",
        r"\ben\s+zyme\b": "enzyme",
        r"\ben\s+zymes\b": "enzymes",
        r"\bhydro\s+carbon\b": "hydrocarbon",
        r"\bhydrocar\s+bon\b": "hydrocarbon",
    }
    for pat, rep in replacements.items():
        text = re.sub(pat, rep, text, flags=re.I)
    suffixes = "tion|sion|ment|ture|tory|tome|some|zyme|zymes|script|scripts|rated|tated|cated|fied|lity|rial|rials|nents|teins|nase|merase"
    text = re.sub(r"\b([A-Za-z]{3,})\s+(" + suffixes + r")\b", r"\1\2", text, flags=re.I)
    text = re.sub(r"\b([A-Za-z]+)-\s+([A-Za-z]+)\b", r"\1-\2", text)
    text = re.sub(r"\s+([,.;:)])", r"\1", text)
    text = re.sub(r"([(])\s+", r"\1", text)
    return text

def clean_text(text: str) -> str:
    text = text.replace("\x00", " ").replace("￾", "-")
    text = text.replace("ﬁ", "fi").replace("ﬂ", "fl")
    text = re.sub(r"===== FILE:.*?=====", " ", text)
    text = re.sub(r"--- Page \d+ ---", " ", text)
    text = re.sub(r"\bFILE:\s*[^\n]+", " ", text, flags=re.I)
    text = re.sub(r"\bPage\s+\d+\b", " ", text, flags=re.I)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{2,}", "\n", text)
    text = repair_pdf_spacing(text)
    text = re.sub(r"\s+", " ", text).strip()
    text = repair_pdf_spacing(text)
    return text


def remove_reference_tail(text):
    """Remove reference/bibliography tail so summaries and quizzes do not use references."""
    text = str(text)
    patterns = [
        r"\n\s*references\s*\n",
        r"\n\s*literature cited\s*\n",
        r"\n\s*bibliography\s*\n",
        r"\n\s*works cited\s*\n",
        r"\n\s*acknowledg(e)?ments\s*\n",
    ]
    low = text.lower()
    cut_positions = []
    for pat in patterns:
        m = re.search(pat, text, flags=re.I)
        if m and m.start() > max(800, int(len(text) * 0.25)):
            cut_positions.append(m.start())
    if cut_positions:
        text = text[:min(cut_positions)]
    return text

def clean_summary_text(text):
    """Clean summary text so it reads like notes, not raw PDF extraction."""
    text = str(text)
    text = repair_pdf_spacing(text)
    text = re.sub(r"\s*>\s*", " ", text)
    text = re.sub(r"\bMolecular Biology Notes\s*\(Lecture\s*\d+\)\s*", "", text, flags=re.I)
    text = re.sub(r"\bNOTE:\s*", "", text, flags=re.I)
    text = re.sub(r"\s+", " ", text).strip()
    # Remove repeated adjacent sentences.
    sents = split_sentences(text)
    out, seen = [], set()
    for s in sents:
        key = re.sub(r"\W+", "", s.lower())[:120]
        if key and key not in seen:
            seen.add(key)
            out.append(s.strip())
    return " ".join(out).strip()

def concise_join_sentences(sentences, max_sentences=4):
    out, seen = [], set()
    for s in sentences or []:
        s = clean_summary_text(s)
        if not s:
            continue
        # Skip obvious external/reference-like lines.
        low = s.lower()
        if any(x in low for x in ["doi:", "copyright", "creative commons", "this is an open access", "corresponding author", "et al."]):
            continue
        key = re.sub(r"\W+", "", s.lower())[:120]
        if key not in seen:
            seen.add(key)
            out.append(s)
        if len(out) >= max_sentences:
            break
    return " ".join(out)


def extract_pdf(uploaded_file) -> str:
    data = uploaded_file.getvalue()
    pages = []
    with fitz.open(stream=data, filetype="pdf") as doc:
        for page in doc:
            txt = page.get_text("text")
            if txt.strip():
                pages.append(txt)
    return clean_text("\n".join(pages))

def extract_docx(uploaded_file) -> str:
    doc = Document(uploaded_file)
    out = []
    for p in doc.paragraphs:
        if p.text.strip():
            out.append(p.text.strip())
    for table in doc.tables:
        for row in table.rows:
            vals = [c.text.strip() for c in row.cells if c.text.strip()]
            if vals:
                out.append(" | ".join(vals))
    return clean_text("\n".join(out))

def extract_pptx_fallback_xml(uploaded_file) -> str:
    """Read PPTX text directly from the zipped XML structure."""
    data = uploaded_file.getvalue()
    out = []
    with zipfile.ZipFile(BytesIO(data)) as z:
        slide_files = sorted(
            [n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
            key=lambda x: int(re.findall(r"slide(\d+)\.xml", x)[0])
        )

        for idx, slide_name in enumerate(slide_files, 1):
            xml_bytes = z.read(slide_name)
            root = ET.fromstring(xml_bytes)
            texts = []
            for elem in root.iter():
                if elem.tag.endswith("}t") and elem.text and elem.text.strip():
                    texts.append(elem.text.strip())

            cleaned = []
            seen = set()
            for t in texts:
                t = repair_pdf_spacing(re.sub(r"\s+", " ", t).strip())
                key = re.sub(r"\W+", "", t.lower())[:100]
                if t and key not in seen:
                    seen.add(key)
                    cleaned.append(t)
            if cleaned:
                title = cleaned[0]
                body = "; ".join(cleaned[1:]) if len(cleaned) > 1 else ""
                out.append(f"Slide {idx}: {title}. {body}")

        notes_files = sorted([n for n in z.namelist() if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)])
        for notes_name in notes_files:
            try:
                root = ET.fromstring(z.read(notes_name))
                texts = []
                for elem in root.iter():
                    if elem.tag.endswith("}t") and elem.text and elem.text.strip():
                        texts.append(elem.text.strip())
                if texts:
                    out.append("Speaker notes: " + " ".join(texts))
            except Exception:
                continue

    return clean_text("\n".join(out))


def extract_pptx(uploaded_file) -> str:
    """Extract readable text from PowerPoint .pptx slides."""
    if Presentation is not None:
        try:
            prs = Presentation(uploaded_file)
            out = []
            for i, slide in enumerate(prs.slides, 1):
                slide_texts = []
                for shape in slide.shapes:
                    try:
                        if hasattr(shape, "text") and shape.text and shape.text.strip():
                            for line in shape.text.splitlines():
                                line = line.strip()
                                if line:
                                    slide_texts.append(line)
                        if getattr(shape, "has_table", False):
                            for row in shape.table.rows:
                                vals = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                                if vals:
                                    slide_texts.append(" | ".join(vals))
                    except Exception:
                        continue
                cleaned, seen = [], set()
                for t in slide_texts:
                    t = repair_pdf_spacing(re.sub(r"\s+", " ", t).strip())
                    key = re.sub(r"\W+", "", t.lower())[:100]
                    if t and key not in seen:
                        seen.add(key)
                        cleaned.append(t)
                if cleaned:
                    title = cleaned[0]
                    body = "; ".join(cleaned[1:]) if len(cleaned) > 1 else ""
                    out.append(f"Slide {i}: {title}. {body}")
            txt = clean_text("\n".join(out))
            if txt.strip():
                return txt
        except Exception:
            pass

    return extract_pptx_fallback_xml(uploaded_file)


def extract_files(files):
    parts, names = [], []
    for f in files or []:
        names.append(f.name)
        ext = f.name.lower().split(".")[-1]
        try:
            if ext == "pdf":
                txt = extract_pdf(f)
            elif ext == "docx":
                txt = extract_docx(f)
            elif ext == "pptx":
                txt = extract_pptx(f)
            elif ext == "ppt":
                raise RuntimeError("Old .ppt files are not supported online. Please save/export the presentation as .pptx and upload again.")
            else:
                txt = f.getvalue().decode("utf-8", errors="ignore")
                txt = clean_text(txt)
            parts.append(txt)
        except Exception as e:
            st.error(f"Could not read {public_file_label(1)}. Details: {e}")
    return clean_text("\n".join(parts)), names

# =========================================================
# ACTIVE FILE AND SESSION STATE
# =========================================================
def select_active_files(files, mode="Newest uploaded file only"):
    if not files:
        return []
    files = list(files)
    return files if mode == "All uploaded files together" else [files[-1]]

def upload_identity(files) -> str:
    h = hashlib.sha256()
    if not files:
        return "no_files"
    for f in files:
        data = f.getvalue()
        h.update(f.name.encode("utf-8", errors="ignore"))
        h.update(str(len(data)).encode("utf-8"))
        h.update(hashlib.sha256(data).digest())
    return h.hexdigest()[:24]

def settings_signature(files, topic_input, use_sources, n_sources, quiz_target, difficulty_focus):
    h = hashlib.sha256()
    h.update(upload_identity(files).encode("utf-8"))
    for x in [topic_input, use_sources, n_sources, quiz_target, difficulty_focus]:
        h.update(str(x).encode("utf-8", errors="ignore"))
    return h.hexdigest()[:20]

def clear_old_widgets():
    prefixes = ("quiz_v7_", "quiz_v101_", "card_search_v7_", "note_search_v7_")
    for k in list(st.session_state.keys()):
        if k.startswith(prefixes):
            del st.session_state[k]


# =========================================================
# SOURCE / LEGITIMACY HELPERS
# =========================================================
def evidence_label(kind):
    labels = {
        "file": "File-derived",
        "academic": "Academic-source supported",
        "background": "General academic background",
        "generated": "Generated study aid"
    }
    return labels.get(kind, "Generated study aid")

def legitimacy_notice(domain, sources_used):
    source_text = "Optional OpenAlex academic-source support was used." if sources_used else "Only the uploaded file and built-in study-structure logic were used."
    if domain == "molecular_biology":
        background = "Molecular-biology quiz distractors may use standard textbook-level background, but correct answers are built from detected concepts and supported study knowledge."
    elif domain == "business_curriculum":
        background = "MBA/curriculum quiz distractors may use standard program-review background, but correct answers are built from detected concepts and supported study knowledge."
    else:
        background = "General-topic distractors are used only to make MCQs work; the app should not treat distractors as claims from the file."
    return {
        "Source priority": "Uploaded file first → optional OpenAlex academic sources → clearly marked general study background.",
        "External source used": source_text,
        "Correct-answer policy": "Correct answers are generated from extracted file content, section summaries, detected concepts, detected document questions, or topic-relevant academic-source context.",
        "Distractor policy": background,
        "Important limitation": "For publication, grading, or citation, verify exact wording, statistics, figure labels, and table values against the original PDF because automatic PDF extraction can miss images or complex formatting."
    }

def add_source_tags_to_question(q, tag="File-derived"):
    q["source_basis"] = tag
    return q

# =========================================================
# ANALYSIS HELPERS
# =========================================================
def split_sentences(text):
    parts = re.split(r"(?<=[.!?])\s+", re.sub(r"\s+", " ", text))
    out, seen = [], set()
    for p in parts:
        p = repair_pdf_spacing(p.strip())
        if 45 <= len(p) <= 360 and re.search(r"[A-Za-z]{4,}", p):
            low = p.lower()
            if low not in seen and not any(x in low for x in ["copyright", "creative commons attribution license"]):
                seen.add(low)
                out.append(p)
    return out

def score_sentence(sentence: str, topic: str = "") -> int:
    s = sentence.lower()
    score = 0
    priority = [
        "because", "therefore", "important", "function", "structure", "mechanism",
        "process", "role", "difference", "compare", "regulation", "outcome",
        "curriculum", "program", "course", "assessment", "learning", "management",
        "finance", "marketing", "strategy", "leadership", "credit", "result",
        "data", "significant", "figure", "table", "objective", "method"
    ]
    for w in priority:
        if w in s:
            score += 2
    if topic:
        for w in re.findall(r"[A-Za-z]{4,}", topic.lower()):
            if w in s:
                score += 1
    if 70 <= len(sentence) <= 260:
        score += 2
    return score

def top_sentences(text, topic="", limit=16):
    sents = split_sentences(text)
    ranked = sorted(sents, key=lambda x: score_sentence(x, topic), reverse=True)
    out, seen = [], set()
    for s in ranked:
        key = re.sub(r"\W+", "", s.lower())[:90]
        if key not in seen:
            seen.add(key)
            out.append(s)
        if len(out) >= limit:
            break
    return out

def infer_topic(text, topic_input, names):
    if topic_input.strip():
        return topic_input.strip()
    lines = [repair_pdf_spacing(x.strip()) for x in re.split(r"[\n\r]", text) if x.strip()]
    for line in lines[:40]:
        clean = re.sub(r"\s+", " ", line).strip(" -–—|")
        if 12 <= len(clean) <= 150:
            bad = any(b in clean.lower() for b in ["copyright", "creative commons", "received", "accepted", "abstract", "keywords", "page "])
            if not bad and len(re.findall(r"[A-Za-z]{4,}", clean)) >= 3:
                return clean[:130]
    if names:
        return Path(names[0]).stem.replace("_", " ").replace("-", " ").title()[:130]
    return "Study Notes"

def classify_domain(topic: str, text: str) -> str:
    low = (topic + " " + text[:9000]).lower()
    business = [
        "mba", "business administration", "curriculum", "program", "course", "credit hours",
        "learning outcome", "accreditation", "management", "marketing", "finance",
        "business school", "graduate business", "capstone", "strategic management",
        "master in business administration", "master of business administration"
    ]
    molecular = [
        "central dogma", "nucleotide", "nucleoside", "dna and rna",
        "transcription", "translation", "sugar-phosphate", "nitrogenous base",
        "dna", "rna", "gene", "chromosome", "protein synthesis"
    ]
    cancer_biology = [
        "cancer", "tumor", "tumour", "mutation", "mutations", "p53", "ras",
        "oncogene", "proto-oncogene", "tumor suppressor", "tumour suppressor",
        "cell cycle", "checkpoint", "mitosis", "cytokinesis", "apoptosis",
        "carcinogen", "carcinogens", "ames test", "methylation", "cpg island",
        "hpv", "dna repair", "metastasis", "angiogenesis", "hela"
    ]
    research = ["abstract", "introduction", "methods", "results", "discussion", "conclusion", "references"]

    b = sum(exact_present(x, low) for x in business)
    m = sum(exact_present(x, low) for x in molecular)
    c = sum(exact_present(x, low) for x in cancer_biology)
    r = sum(exact_present(x, low) for x in research)

    if b >= 2:
        return "business_curriculum"

    # Cancer/cell-cycle slide decks are biology content, even if they do not mention "molecular biology" directly.
    if c >= 2 and b == 0:
        return "molecular_biology"

    if m >= 3 and b == 0:
        return "molecular_biology"

    if r >= 3:
        return "research_paper"

    return "general"


def extract_keywords(text, domain, limit=18):
    low = text.lower()
    terms = []

    if domain == "business_curriculum":
        for key, vals in BUSINESS_GLOSSARY.items():
            if exact_present(key, low):
                term, meaning, why, example = vals
                terms.append({"term": term, "meaning": meaning, "why": why, "example": example})
        for key in ["curriculum", "program review", "learning outcome", "assessment", "management", "finance", "marketing", "strategy", "leadership", "capstone"]:
            if len(terms) >= limit:
                break
            vals = BUSINESS_GLOSSARY.get(key)
            if vals and not any(vals[0].lower() == t["term"].lower() for t in terms):
                term, meaning, why, example = vals
                terms.append({"term": term, "meaning": meaning, "why": why, "example": example})

    elif domain == "molecular_biology":
        # Standard molecular glossary first
        for key, vals in MOLECULAR_GLOSSARY.items():
            if exact_present(key, low):
                term, meaning, why, example = vals
                terms.append({"term": term, "meaning": meaning, "why": why, "example": example})
        # Lecture/PPT biology glossary next
        if "BIO_TEACHING_GLOSSARY" in globals():
            for key, vals in BIO_TEACHING_GLOSSARY.items():
                if exact_present(key, low):
                    term, meaning, why, example = vals
                    if not any(term.lower() == t["term"].lower() for t in terms):
                        terms.append({"term": term, "meaning": meaning, "why": why, "example": example})
                    if len(terms) >= limit:
                        break

    # Generic detected terms only after curated terms.
    words = re.findall(r"[A-Za-z][A-Za-z\-]{4,}", low)
    freq = Counter()
    extra_stop = {"slide", "slides", "chapter", "powerpoint", "lecture", "notes", "zhou", "s25", "s24", "book"}
    for w in words:
        if w in STOPWORDS or w in extra_stop or w in {x.replace(" ", "") for x in MOLECULAR_LEAK_TERMS}:
            continue
        if w.startswith("slide") or w.startswith("chapter"):
            continue
        if domain != "molecular_biology" and contains_molecular_leak(w):
            continue
        freq[w] += 1

    for w, _ in freq.most_common(50):
        if len(terms) >= limit:
            break
        title = w.title()
        if title.lower() in extra_stop:
            continue
        if not any(title.lower() == t["term"].lower() for t in terms):
            terms.append({
                "term": title,
                "meaning": "A key concept detected from the active document.",
                "why": "It should be connected to the document's main explanation, mechanism, evidence, or application.",
                "example": f"Use {w} in a complete explanation linked to the active file."
            })
    return terms[:limit]


# =========================================================
# PPT / LECTURE DECK HELPERS
# =========================================================
BIO_TEACHING_GLOSSARY = {
    "cancer": ("Cancer", "A group of diseases in which cells divide abnormally and can invade nearby tissues.", "Cancer connects mutations, cell-cycle control, DNA repair, proliferation, and tumor progression.", "Cancer cells often bypass normal growth-control signals."),
    "mutation": ("Mutation", "A change in DNA sequence.", "Mutations can alter genes that control growth, repair, death, or differentiation.", "A DNA base substitution can change protein function."),
    "carcinogen": ("Carcinogen", "An agent that can increase cancer risk by causing or promoting DNA damage or abnormal growth.", "Carcinogens connect environmental exposure to mutation and cancer development.", "Tobacco smoke contains carcinogenic chemicals."),
    "ames test": ("Ames Test", "A bacterial assay used to screen whether a chemical is mutagenic.", "It matters because mutagenicity can indicate possible carcinogenic potential.", "A chemical that increases revertant bacterial colonies may be mutagenic."),
    "oncogene": ("Oncogene", "A gene that can promote cancer when abnormally activated or overexpressed.", "Gain-of-function changes can drive uncontrolled proliferation.", "Activated Ras can act as an oncogene."),
    "proto-oncogene": ("Proto-oncogene", "A normal growth-promoting gene that can become an oncogene when altered.", "It explains how normal growth-control genes can become cancer-promoting genes.", "A growth-signaling gene can become oncogenic after mutation."),
    "tumor suppressor": ("Tumor Suppressor", "A gene that normally restrains cell division, promotes repair, or triggers cell death when damage is severe.", "Loss-of-function mutations can remove brakes on cell growth.", "p53 is a tumor suppressor."),
    "p53": ("p53", "A tumor-suppressor protein that responds to DNA damage by promoting cell-cycle arrest, DNA repair, or apoptosis.", "p53 helps prevent damaged cells from continuing to divide.", "Loss of p53 function allows damaged cells to survive and proliferate."),
    "ras": ("Ras", "A signaling protein that helps transmit growth signals and can become oncogenic when abnormally activated.", "Persistent Ras signaling can push cells toward uncontrolled proliferation.", "Mutated Ras can keep growth signaling active."),
    "cell cycle": ("Cell Cycle", "The ordered series of events by which cells grow, copy DNA, and divide.", "Loss of cell-cycle control can allow abnormal proliferation.", "G1/S and G2/M checkpoints monitor readiness for DNA replication or mitosis."),
    "checkpoint": ("Checkpoint", "A control point that delays cell-cycle progression until key conditions are met.", "Checkpoints help prevent cells with damaged or incomplete DNA from dividing.", "The G1 checkpoint can stop cells with DNA damage."),
    "mitosis": ("Mitosis", "Nuclear division that separates duplicated chromosomes into two daughter nuclei.", "Errors in mitosis can contribute to genomic instability.", "Cancer cells often show abnormal mitotic control."),
    "cytokinesis": ("Cytokinesis", "Division of the cytoplasm to form separate daughter cells.", "Cytokinesis completes cell division after mitosis.", "HeLa cells completing cytokinesis are an example of cell division."),
    "apoptosis": ("Apoptosis", "Programmed cell death that removes damaged or unwanted cells.", "Cancer cells often evade death signals.", "p53 can promote apoptosis when DNA damage is severe."),
    "dna repair": ("DNA Repair", "Cellular processes that detect and correct DNA damage.", "DNA repair protects genome stability and lowers mutation accumulation.", "Repair pathways respond to base damage, strand breaks, or crosslinks."),
    "methylation": ("DNA Methylation", "A chemical modification of DNA that can regulate gene expression, often at CpG sites.", "Abnormal promoter methylation can silence tumor-suppressor genes.", "Methylation of a tumor-suppressor promoter can reduce gene expression."),
    "cpg island": ("CpG Island", "A DNA region rich in CpG sites, often found near gene promoters.", "CpG islands matter because methylation there can regulate transcription.", "Promoter CpG island methylation can silence a gene."),
    "hpv": ("HPV", "Human papillomavirus, a virus associated with several cancers.", "High-risk HPV proteins can interfere with tumor-suppressor pathways.", "HPV can contribute to cervical cancer."),
    "metastasis": ("Metastasis", "Spread of cancer cells from a primary tumor to distant sites.", "Metastasis is a major cause of cancer morbidity and mortality.", "Cancer cells may invade, enter circulation, and colonize another tissue."),
    "angiogenesis": ("Angiogenesis", "Formation of new blood vessels.", "Tumors can stimulate angiogenesis to obtain oxygen and nutrients.", "A growing tumor may induce vascular growth."),
}

def is_ppt_deck(names, text=""):
    """Detect whether the uploaded input is a PowerPoint/lecture deck."""
    names = names or []
    if any(str(n).lower().endswith((".pptx", ".ppt")) for n in names):
        return True
    return bool(re.search(r"\bSlide\s+\d+\b", str(text), flags=re.I))

def extract_slide_chunks(text):
    """Split extracted PPT text into slide-level chunks."""
    text = clean_summary_text(text)
    parts = re.split(r"(?=\bSlide\s+\d+\b)", text)
    slides = []
    for part in parts:
        part = part.strip()
        if not part:
            continue
        m = re.match(r"Slide\s+(\d+)\s*[:.]?\s*(.*)", part, flags=re.I)
        if not m:
            continue
        num = int(m.group(1))
        body = clean_summary_text(m.group(2))
        if not body:
            continue
        body = re.sub(r"\bSlide\s+\d+\b", " ", body, flags=re.I)
        body = clean_summary_text(body)
        sents = split_sentences(body)
        first = sents[0] if sents else body[:160]
        title = first[:90].strip(" -:;")
        if len(title.split()) > 12:
            title = " ".join(title.split()[:10])
        slides.append({"num": num, "title": title, "text": body, "sentences": sents})
    return slides

def deck_core_terms(text, limit=16):
    low = str(text).lower()
    found = []
    for key, vals in BIO_TEACHING_GLOSSARY.items():
        if exact_present(key, low):
            term, meaning, why, example = vals
            found.append({"term": term, "meaning": meaning, "why": why, "example": example})
    found.sort(key=lambda x: low.find(x["term"].lower().split()[0]) if x["term"].lower().split()[0] in low else 999999)
    seen, out = set(), []
    for t in found:
        if t["term"].lower() not in seen:
            seen.add(t["term"].lower())
            out.append(t)
        if len(out) >= limit:
            break
    return out

def make_ppt_summary_rows(topic, text):
    slides = extract_slide_chunks(text)
    terms = deck_core_terms(text, limit=18)
    term_names = [t["term"] for t in terms]
    rows = []

    overview = f"The slide deck introduces {topic} and should be studied as a lecture sequence rather than as a research paper."
    if term_names:
        overview += " Major concepts include " + ", ".join(term_names[:10]) + "."
    rows.append({"Section": "Lecture overview", "Professional summary": clean_summary_text(overview), "What to focus on": "Understand the main biological theme and the order of the lecture."})

    core = [f"{t['term']}: {t['meaning']}" for t in terms[:8]]
    if not core:
        core = top_sentences(text, topic, limit=4)
    rows.append({"Section": "Core concepts and definitions", "Professional summary": clean_summary_text(" ".join(core)), "What to focus on": "Know important terms before mechanism or application questions."})

    mechanisms = []
    for t in terms:
        if t["term"].lower() in ["p53", "ras", "tumor suppressor", "oncogene", "proto-oncogene", "cell cycle", "checkpoint", "dna repair", "apoptosis", "dna methylation", "cpg island"]:
            mechanisms.append(f"{t['term']}: {t['why']}")
    if not mechanisms:
        mechanisms = top_sentences(text, topic, limit=5)
    rows.append({"Section": "Mechanisms and pathways", "Professional summary": clean_summary_text(" ".join(mechanisms[:7])), "What to focus on": "Connect each term to cause, mechanism, and biological outcome."})

    examples = [f"{t['term']}: {t['example']}" for t in terms if t.get("example")]
    if not examples:
        examples = top_sentences(text, topic, limit=5)
    rows.append({"Section": "Examples and applications", "Professional summary": clean_summary_text(" ".join(examples[:7])), "What to focus on": "Use examples to answer quiz and exam questions naturally."})

    take_home = "A strong answer should explain how mutations, altered growth control, DNA repair failure, oncogene activation, tumor-suppressor loss, and environmental carcinogens can contribute to cancer development."
    rows.append({"Section": "Final take-home points", "Professional summary": clean_summary_text(take_home), "What to focus on": "Explain relationships among terms instead of memorizing isolated definitions."})
    return rows

def ppt_deck_overview(topic, text):
    rows = make_ppt_summary_rows(topic, text)
    return clean_summary_text(" ".join([f"{r['Section']}: {r['Professional summary']}" for r in rows]))

def add_deck_quiz_item(qs, question, answer, options, explanation, deep, difficulty="Medium", stage_order=0):
    opts = [answer] + [o for o in options if o != answer]
    if len(opts) < 4:
        return
    before = len(qs)
    add_manual_quiz(qs, question, opts[:4], answer, explanation, deep, difficulty, "molecular_biology", answer)
    if len(qs) > before:
        qs[-1]["stage_order"] = stage_order

def build_ppt_deck_quiz(handout, target=60):
    """Professional lecture-deck quiz. Avoids asking about slide labels."""
    topic = handout.get("topic", "the lecture deck")
    terms = [t for t in handout.get("terms", []) if str(t.get("term","")).lower() not in {"slide", "slides", "chapter", "powerpoint"}]
    term_names = [t["term"] for t in terms]
    qs = []

    all_meanings = [t["meaning"] for t in terms if t.get("meaning")]
    for t in terms[:12]:
        term = t["term"]
        answer = t["meaning"]
        distractors = [m for m in all_meanings if m != answer][:6]
        # Add generic same-domain distractors if deck is short
        fallback_defs = [
            "A process that alters cell behavior but is not the specific term asked.",
            "A related cancer-biology concept with a different mechanism.",
            "A general cellular event that does not precisely define this term.",
            "A regulatory concept that overlaps with the topic but is not the best definition."
        ]
        for fd in fallback_defs:
            if len(distractors) >= 3:
                break
            if fd not in distractors:
                distractors.append(fd)
        add_deck_quiz_item(
            qs,
            f"Which definition best matches {term}?",
            answer,
            distractors,
            f"{term} is an important lecture term.",
            f"Be able to define {term} and then connect it to mechanism, disease, or cell behavior when relevant.",
            "Easy",
            0
        )

    low_terms = " ".join(term_names).lower() + " " + topic.lower()
    bank = [
        ("A cell has severe DNA damage. Which response best explains how p53 can prevent propagation of that damage?",
         "p53 can trigger cell-cycle arrest, DNA repair, or apoptosis.",
         ["p53 directly increases random mutation rates.", "p53 permanently activates Ras signaling in all cells.", "p53 replaces damaged DNA with viral DNA."],
         "p53 is a tumor suppressor that responds to DNA damage.", "Connect p53 to checkpoints, repair, apoptosis, and cancer prevention.", "Medium", "p53"),
        ("Which change is most consistent with activation of an oncogene?",
         "A growth-promoting gene becomes overactive or permanently active.",
         ["Both gene copies of a tumor suppressor are deleted.", "A DNA repair gene becomes more accurate.", "A checkpoint becomes more sensitive to DNA damage."],
         "Oncogenes usually act through gain-of-function changes.", "Oncogenes push proliferation forward; tumor suppressors normally restrain it.", "Medium", "oncogene"),
        ("Which change best represents loss of tumor-suppressor function?",
         "A gene that normally restrains division or promotes repair is inactivated.",
         ["A growth-promoting gene becomes constitutively active.", "A harmless passenger mutation increases no growth pathway.", "A normal gene increases genome stability."],
         "Tumor suppressors function like cellular brakes.", "Loss of tumor suppressors removes restraints on cell division or DNA-damage responses.", "Medium", "tumor suppressor"),
        ("Why can carcinogens increase cancer risk?",
         "They can damage DNA or increase mutation frequency in genes controlling growth and survival.",
         ["They always repair DNA before replication.", "They prevent every mutation from being inherited by daughter cells.", "They only affect proteins without influencing genetic information."],
         "Carcinogens are connected to DNA damage and mutation.", "A carcinogen does not automatically cause cancer, but it can increase cancer-promoting mutation risk.", "Medium", "carcinogen"),
        ("What does the Ames test mainly screen for?",
         "Whether a chemical increases mutation frequency in bacteria.",
         ["Whether a tumor has metastasized in a patient.", "Whether a cell is currently in cytokinesis.", "Whether p53 protein is phosphorylated."],
         "The Ames test is a mutagenicity screen.", "Mutagenicity is relevant because many carcinogens act by increasing DNA mutations.", "Medium", "ames"),
        ("How can promoter methylation contribute to cancer?",
         "It can silence tumor-suppressor gene expression when abnormal methylation occurs at promoter CpG regions.",
         ["It always converts RNA into DNA.", "It directly creates ribosomes from DNA.", "It guarantees activation of every oncogene."],
         "DNA methylation can regulate gene expression.", "Abnormal methylation of tumor-suppressor promoters can reduce protective gene expression.", "Hard", "methylation"),
        ("Why is Ras important in cancer biology?",
         "Mutated Ras can keep growth signaling active and promote uncontrolled proliferation.",
         ["Ras is mainly a DNA repair enzyme that removes thymine dimers.", "Ras is a structural histone that packages DNA.", "Ras is a bacterial assay for mutagen detection."],
         "Ras is a signaling protein linked to growth control.", "A gain-of-function Ras mutation can make growth signaling continuously active.", "Hard", "ras"),
        ("Which event best explains why checkpoint failure can promote cancer?",
         "Cells with DNA damage can continue through the cell cycle and divide.",
         ["Cells stop dividing permanently after every normal signal.", "DNA damage is always repaired before S phase.", "Chromosomes become immune to mutation."],
         "Checkpoints protect genome integrity.", "If checkpoints fail, cells may replicate or segregate damaged DNA, increasing cancer risk.", "Hard", "checkpoint"),
    ]
    for q, ans, distractors, exp, deep, diff, needed in bank:
        if needed in low_terms:
            add_deck_quiz_item(qs, q, ans, distractors, exp, deep, diff, 1 if diff == "Medium" else 2)

    if len(qs) < min(target, 30):
        relation_bank = [
            ("Which pairing is most accurate?", "Oncogene activation: increased growth signaling; tumor-suppressor loss: reduced growth restraint.", ["Oncogene activation: reduced growth signaling; tumor-suppressor loss: stronger repair.", "Carcinogen exposure: always beneficial DNA repair; p53 loss: improved apoptosis.", "Methylation: protein synthesis only; Ras: DNA packaging only."], "This tests relationships among major cancer-biology terms.", "Compare functions, not just definitions.", "Hard"),
            ("Which sequence best represents a common cancer-development logic?", "DNA damage or mutation → altered growth-control genes → abnormal proliferation.", ["Protein folding → ribosome assembly → normal cytokinesis only.", "Mitosis → no mutation → permanent checkpoint activation.", "Ames test → metastasis → guaranteed tumor suppression."], "This tests conceptual flow across the lecture.", "Cancer biology often connects DNA-level change to cell behavior and disease outcome.", "Hard"),
        ]
        for q, ans, opts, exp, deep, diff in relation_bank:
            add_deck_quiz_item(qs, q, ans, opts, exp, deep, diff, 3)

    qs.sort(key=lambda q: (q.get("stage_order", 99), {"Easy":0, "Medium":1, "Hard":2}.get(q.get("difficulty","Medium"),1)))
    return qs[:target]


# =========================================================
# SOURCES
# =========================================================
def reconstruct_abstract(inv):
    if not inv:
        return ""
    pairs = []
    for word, positions in inv.items():
        for pos in positions:
            pairs.append((pos, word))
    return " ".join(w for _, w in sorted(pairs))

def search_sources(topic, n=8):
    # Optional enrichment only; if offline/fails, app continues.
    results = []
    try:
        r = requests.get("https://api.openalex.org/works", params={"search": topic, "per-page": n}, timeout=8)
        r.raise_for_status()
        for item in r.json().get("results", []):
            results.append({
                "source": "OpenAlex",
                "title": item.get("title") or "Academic source",
                "year": item.get("publication_year") or "",
                "abstract": reconstruct_abstract(item.get("abstract_inverted_index") or {})[:900],
                "doi": item.get("doi") or "",
                "url": item.get("id") or ""
            })
    except Exception:
        pass
    return results[:n]

# =========================================================
# PAPER SUMMARY, FIGURES, TABLES
# =========================================================
def section_extract(text, start_terms, end_terms, max_chars=4500):
    low = text.lower()
    start_pos = None
    for term in start_terms:
        m = re.search(r"\b" + re.escape(term.lower()) + r"\b", low)
        if m:
            start_pos = m.end()
            break
    if start_pos is None:
        return ""
    end_pos = len(text)
    for term in end_terms:
        m = re.search(r"\b" + re.escape(term.lower()) + r"\b", low[start_pos:])
        if m:
            end_pos = start_pos + m.start()
            break
    return text[start_pos:end_pos][:max_chars].strip()

def get_sections(text):
    """Extract major sections from uploaded file.
    Discussion can be used for summary, but the quiz engine does not use discussion as a question source.
    References/bibliography are removed before section extraction.
    """
    text = remove_reference_tail(text)
    abstract = section_extract(text, ["abstract"], ["introduction", "keywords", "background"])
    background = section_extract(text, ["introduction", "background"], ["materials and methods", "materials & methods", "methods", "methodology", "results"])
    methods = section_extract(text, ["materials and methods", "materials & methods", "methods", "methodology"], ["results", "discussion", "conclusion", "conclusions"])
    results = section_extract(text, ["results"], ["discussion", "conclusion", "conclusions", "references", "acknowledgements"])
    discussion = section_extract(text, ["discussion"], ["conclusion", "conclusions", "references", "acknowledgements"])
    conclusion = section_extract(text, ["conclusion", "conclusions"], ["references", "acknowledgements", "supplementary", "appendix"])

    return {
        "Abstract": abstract,
        "Background / Rationale": background,
        "Methods / Approach": methods,
        "Key results / data": results,
        "Discussion / Interpretation": discussion,
        "Interpretation / Take-home message": conclusion or discussion,
        "Conclusion / Take-home message": conclusion,
    }

def extract_caption_items(text, kind="figure", max_items=12):
    if kind == "figure":
        pattern = r"(?i)\b(Fig(?:ure)?\.?\s*\d+[A-Za-z]?(?:\s*[:.\-])?\s*.{40,650}?)(?=\bFig(?:ure)?\.?\s*\d+|\bTable\s*\d+|\bReferences\b|\bDiscussion\b|\bMethods\b|$)"
    else:
        pattern = r"(?i)\b(Table\s*\d+[A-Za-z]?(?:\s*[:.\-])?\s*.{40,650}?)(?=\bTable\s*\d+|\bFig(?:ure)?\.?\s*\d+|\bReferences\b|\bDiscussion\b|\bMethods\b|$)"
    rows, seen = [], set()
    for m in re.findall(pattern, text, flags=re.S):
        caption = repair_pdf_spacing(re.sub(r"\s+", " ", m).strip())
        key = re.sub(r"\W+", "", caption.lower())[:100]
        if key in seen:
            continue
        seen.add(key)
        label_m = re.match(r"(?i)(Fig(?:ure)?\.?\s*\d+[A-Za-z]?|Table\s*\d+[A-Za-z]?)", caption)
        label = label_m.group(1).replace(".", "") if label_m else kind.title()
        rows.append({
            "Item": label,
            "Detected caption / description": caption[:500],
            "Professional interpretation": interpret_caption(caption, kind),
        })
        if len(rows) >= max_items:
            break
    return rows

def interpret_caption(caption, kind):
    low = caption.lower()
    if "curriculum" in low or "course" in low or "program" in low:
        return "Interpret this item by identifying what part of the program/curriculum is being evaluated and what improvement or conclusion follows."
    if "pca" in low or "principal component" in low:
        return "Focus on sample clustering, separation, and which variables explain variation."
    if "heatmap" in low or "cluster" in low:
        return "Focus on patterns, clusters, and group-specific trends."
    if "expression" in low or "fold change" in low:
        return "Focus on direction, magnitude, statistical support, and biological meaning."
    if kind == "figure":
        return "Identify the question tested, axes/labels, controls, major trend, and conclusion."
    return "Identify variables, key comparisons, strongest rows, and the conclusion supported by the table."

def data_sentences(text, max_items=14):
    sents = split_sentences(text)
    words = ["significant", "p-value", "fold", "increase", "decrease", "higher", "lower", "correlation", "mean", "percentage", "credit", "course", "curriculum", "outcome", "assessment", "program"]
    out = []
    for s in sents:
        low = s.lower()
        if any(w in low for w in words) or re.search(r"\b\d+(\.\d+)?\s*(%|credits?|hours?|fold|x|ng|kb|bp)\b", low):
            out.append(s)
        if len(out) >= max_items:
            break
    return out



# =========================================================
# RESEARCH-PAPER FILE-FIRST HELPERS
# =========================================================
NO_QUIZ_TERMS = [
    "author", "authors", "published", "publication", "journal", "doi",
    "received", "accepted", "copyright", "creative commons", "license",
    "corresponding author", "affiliation", "et al."
]

def looks_like_research_paper(topic, text, sections=None):
    low = (topic + " " + text[:12000]).lower()
    sections = sections or {}
    strong_markers = sum(1 for x in ["abstract", "introduction", "methods", "results", "conclusion", "references"] if re.search(r"\b" + re.escape(x) + r"\b", low))
    has_results = bool(sections.get("Key results / data"))
    has_abstract = bool(sections.get("Abstract"))
    return (has_abstract and has_results) or strong_markers >= 4

def clean_research_sentence(s):
    s = repair_pdf_spacing(re.sub(r"\s+", " ", str(s)).strip())
    return s

def valid_research_quiz_text(s):
    s = clean_research_sentence(s)
    low = s.lower()
    if len(s) < 45 or len(s) > 420:
        return False
    if any(b in low for b in NO_QUIZ_TERMS):
        return False
    if "discussion" in low and len(s) < 120:
        return False
    if len(re.findall(r"[A-Za-z]{4,}", s)) < 5:
        return False
    return True

def section_sentences_for_quiz(block, topic="", limit=10):
    sents = top_sentences(block, topic, limit=limit * 2)
    out, seen = [], set()
    for s in sents:
        s = clean_research_sentence(s)
        key = re.sub(r"\W+", "", s.lower())[:120]
        if key not in seen and valid_research_quiz_text(s):
            seen.add(key)
            out.append(s)
        if len(out) >= limit:
            break
    return out

def make_research_summary_rows(topic, domain, sections, text):
    """Create clean section-by-section research summary from uploaded file only.
    It covers sections before references and avoids reference/citation metadata.
    """
    text = remove_reference_tail(text)
    rows = []
    section_plan = [
        ("Abstract", "Overall purpose, key approach, major finding, and broad conclusion."),
        ("Background / Rationale", "Problem, knowledge gap, biological/academic context, and why the study was needed."),
        ("Methods / Approach", "Study design, samples/data, measurements, comparisons, controls, and analysis approach."),
        ("Key results / data", "Main findings, patterns, significant changes, measured outcomes, and figure/table-supported results."),
        ("Discussion / Interpretation", "How the authors interpret the results, what the findings mean, and how they connect to the broader problem."),
        ("Conclusion / Take-home message", "Final conclusion, direct implication of the results, and what the reader should remember.")
    ]
    for section, focus in section_plan:
        block = sections.get(section, "")
        if section == "Conclusion / Take-home message" and not block:
            block = sections.get("Interpretation / Take-home message", "")
        pts = section_sentences_for_quiz(block, topic, limit=7) if block else []
        summary = concise_join_sentences(pts, max_sentences=5)
        if not summary:
            summary = "This section was not clearly extracted as text. Check the original file if this section appears as scanned text, a figure, or unusual formatting."
        rows.append({"Section": section, "Professional summary": summary, "What to focus on": focus})
    return rows

def file_first_research_overview(topic, rows, figures, tables, data_points):
    """Clean professional summary, not raw sentence dump."""
    parts = [f"This file is summarized as a research paper about {topic}. The summary focuses on the study purpose, background, methods, results, visual/table evidence, interpretation, and conclusion, while excluding references and publication metadata."]
    for row in rows:
        sec = row.get("Section", "")
        summ = clean_summary_text(row.get("Professional summary", ""))
        if summ and "not clearly extracted" not in summ.lower():
            parts.append(f"{sec}: {summ}")
    figure_bits = []
    for r in figures[:3]:
        desc = clean_summary_text(r.get("Detected caption / description", ""))
        if desc and "no formal figure caption" not in desc.lower():
            figure_bits.append(f"{r.get('Item','Figure')}: {desc[:220]}")
    if figure_bits:
        parts.append("Visual evidence: " + " ".join(figure_bits))
    table_bits = []
    for r in tables[:2]:
        desc = clean_summary_text(r.get("Detected caption / description", ""))
        if desc and "no formal table caption" not in desc.lower():
            table_bits.append(f"{r.get('Item','Table')}: {desc[:220]}")
    if table_bits:
        parts.append("Table/data evidence: " + " ".join(table_bits))
    data_clean = [clean_summary_text(x) for x in data_points if clean_summary_text(x)]
    if data_clean:
        parts.append("Important data statements: " + " ".join(data_clean[:3]))
    return clean_summary_text(" ".join(parts))

def relevant_research_fallbacks(question, correct, max_needed=4):
    """Create relevant, natural fallback distractors when the uploaded file does not provide enough same-section options.
    These are not random; they are matched to the question type.
    """
    q = clean_quiz_text(question).lower()
    c = clean_quiz_text(correct)
    fallbacks = []

    if "objective" in q or "take-home message" in q or "purpose" in q:
        fallbacks = [
            "The paper mainly presents background context without identifying the study's central aim.",
            "The paper focuses only on general terminology rather than the specific research problem.",
            "The main purpose is to describe a related concept but not the tested question or conclusion.",
            "The statement describes a supporting detail rather than the paper's overall objective."
        ]
    elif "background" in q or "rationale" in q or "introduction" in q:
        fallbacks = [
            "The statement describes a method step rather than the reason the study was needed.",
            "The statement reports a result rather than explaining the background problem.",
            "The statement gives a final implication rather than the knowledge gap or rationale.",
            "The statement describes a visual or table instead of the introduction-level context."
        ]
    elif "method" in q or "design" in q or "sample" in q or "measurement" in q or "approach" in q:
        fallbacks = [
            "The statement explains why the topic matters but does not describe how the study was performed.",
            "The statement reports an outcome rather than identifying the method or measurement approach.",
            "The statement gives a conclusion without specifying the study design or analysis step.",
            "The statement describes background context rather than samples, variables, or procedures."
        ]
    elif "result" in q or "finding" in q or "data" in q or "reported" in q:
        fallbacks = [
            "The statement describes the study rationale but does not report a measured result.",
            "The statement describes a method step rather than a data-supported finding.",
            "The statement is a broad implication rather than a specific result from the paper.",
            "The statement describes a figure/table category but not the reported finding."
        ]
    elif "figure" in q or "plot" in q or "diagram" in q or "visual" in q:
        fallbacks = [
            "The visual mainly shows a different comparison than the one asked in the question.",
            "The option describes a table-style summary rather than the figure or diagram.",
            "The option describes background rationale rather than the plotted or visual evidence.",
            "The option describes a method detail instead of the main visual pattern."
        ]
    elif "table" in q:
        fallbacks = [
            "The table mainly summarizes a different set of variables than the one asked.",
            "The option describes a figure or plot rather than a table-based data summary.",
            "The option describes general background rather than tabulated categories or values.",
            "The option describes the conclusion rather than the table's measured information."
        ]
    elif "conclusion" in q:
        fallbacks = [
            "The statement is a background rationale rather than a final supported conclusion.",
            "The statement describes methods but does not state the paper's take-home message.",
            "The statement reports an isolated detail without connecting it to the final conclusion.",
            "The statement describes possible context but not the supported end interpretation."
        ]
    elif "term" in q or "terminology" in q or "closely connected" in q:
        fallbacks = [
            "A related term from the same topic but not the best match for the given statement.",
            "A broader category that overlaps with the statement but is less specific.",
            "A method-related term that does not match the concept described.",
            "A result-related term that is less directly connected to the statement."
        ]
    else:
        fallbacks = [
            "A related statement from the same topic but not the specific answer requested.",
            "A plausible detail that belongs to another part of the paper.",
            "A broader interpretation that does not match the exact question.",
            "A method, result, or background detail that is less directly connected."
        ]

    # Avoid accidentally duplicating the correct answer.
    out = []
    for f in fallbacks:
        f = trim_option(f)
        if f and f != c and f not in out:
            out.append(f)
        if len(out) >= max_needed:
            break
    return out


def research_options(correct, same_pool, other_pool, max_options=4, question=""):
    """Build natural research-paper MCQ options.
    Priority:
    1. same-section uploaded-file statements
    2. related uploaded-file statements from other allowed sections
    3. relevant question-type fallback distractors
    This does not skip just because extracted PDF text is limited.
    """
    correct = trim_option(correct)
    opts = [correct]

    def add_from_pool(pool):
        for x in pool:
            x = trim_option(x)
            if not x or x in opts:
                continue
            if not valid_research_quiz_text(x):
                continue
            if len(x) < 40:
                continue
            opts.append(x)
            if len(opts) >= max_options:
                return True
        return False

    add_from_pool(same_pool)
    if len(opts) < max_options:
        add_from_pool(other_pool)

    if len(opts) < max_options:
        for f in relevant_research_fallbacks(question, correct, max_needed=max_options):
            if f not in opts:
                opts.append(f)
            if len(opts) >= max_options:
                break

    return opts[:max_options]

def add_research_mcq(qs, question, correct, same_pool, other_pool, explanation, detailed, difficulty="Medium"):
    if not valid_research_quiz_text(correct):
        return
    if any(b in question.lower() for b in ["author", "published", "publication date", "who wrote"]):
        return
    options = research_options(correct, same_pool, other_pool, 4, question=question)
    if len(set(options)) < 4:
        # Last rescue: still make a relevant set, not random.
        options = [trim_option(correct)] + [
            f for f in relevant_research_fallbacks(question, correct, max_needed=4)
            if f != trim_option(correct)
        ]
    if len(set(options)) < 4:
        return
    add_manual_quiz(qs, question, options[:4], correct, explanation, detailed, difficulty, "research_paper", "research paper")

RESEARCH_GENERIC_TERMS = {
    "abstract", "introduction", "method", "methods", "result", "results", "discussion", "conclusion",
    "study", "paper", "article", "figure", "table", "data", "analysis", "author", "authors",
    "published", "journal", "research", "section", "background", "objective", "purpose", "file",
    "model", "sample", "samples", "significant", "important", "reported", "using", "based",
    "associated", "observed", "investigated", "including", "within", "between", "across"
}


def good_research_term(term):
    t = clean_quiz_text(term)
    low = t.lower().strip()
    if not low or low in RESEARCH_GENERIC_TERMS:
        return False
    if any(b in low for b in NO_QUIZ_TERMS):
        return False
    if len(low) < 4 or len(low) > 55:
        return False
    if re.fullmatch(r"[0-9.\-]+", low):
        return False
    if len(re.findall(r"[A-Za-z]{3,}", t)) > 5:
        return False
    return True


def research_question_rank(q):
    difficulty_rank = {"Easy": 0, "Medium": 1, "Hard": 2}
    return (difficulty_rank.get(q.get("difficulty", "Medium"), 1), q.get("stage_order", 99))


def collect_research_terms_for_quiz(handout, section_statement_pool, limit=12):
    """Collect important terminology from detected file terms and section statements.
    These become simple, early quiz questions before harder result/figure questions.
    """
    candidate_terms = []
    for t in handout.get("terms", []):
        term = t.get("term", "")
        if good_research_term(term):
            candidate_terms.append(term)
    for row in handout.get("concept_table", []):
        term = row.get("Concept", "")
        if good_research_term(term):
            candidate_terms.append(term)

    # Prefer terms that actually appear in section-derived statements.
    final_terms = []
    seen = set()
    joined = " ".join(section_statement_pool).lower()
    for term in candidate_terms:
        low = term.lower()
        if low in seen:
            continue
        if low in joined or any(part in joined for part in low.split() if len(part) > 5):
            seen.add(low)
            final_terms.append(term)
        if len(final_terms) >= limit:
            break
    return final_terms[:limit]


def context_for_research_term(term, statements):
    low = term.lower()
    parts = [p for p in low.split() if len(p) > 4]
    for s in statements:
        sl = s.lower()
        if low in sl or any(p in sl for p in parts):
            return clean_research_sentence(s)
    return ""


def add_research_term_questions(qs, handout, statements, stage_order=0, max_questions=8):
    terms = collect_research_terms_for_quiz(handout, statements, limit=14)
    if len(terms) < 4:
        return
    made = 0
    for term in terms:
        context = context_for_research_term(term, statements)
        if not context or not valid_research_quiz_text(context):
            continue
        options = [term] + [t for t in terms if t != term]
        before = len(qs)
        add_manual_quiz(
            qs,
            f"Which key term is most closely connected to this statement from the paper: {context}",
            options[:8],
            term,
            "This question checks terminology in context using wording extracted from the uploaded paper.",
            "Start with key terms before moving to methods, results, figures, and conclusions. This makes the quiz progress from simple recognition to harder interpretation.",
            "Easy",
            "research_paper",
            term
        )
        if len(qs) > before:
            qs[-1]["stage_order"] = stage_order
            qs[-1]["source_basis"] = "Uploaded-file terminology/context."
            made += 1
        if made >= max_questions:
            break


def build_research_file_first_quiz(handout, target=60):
    """Build research-paper quiz from the uploaded file first, ordered simple to hard.
    Order:
    1) terminology/context (Easy)
    2) abstract/objective (Easy/Medium)
    3) introduction/background (Medium)
    4) methods (Medium)
    5) results/data (Hard)
    6) figures/tables (Hard)
    7) conclusion (Hard)
    8) detected file prompts / optional academic background only if needed
    """
    qs = []
    topic = clean_quiz_text(handout.get("topic", "the research paper"))
    ps = handout.get("paper_summary", {})
    rows = ps.get("Section-by-section summary", [])
    sec_map = {r.get("Section", ""): r.get("Professional summary", "") for r in rows}

    abstract = section_sentences_for_quiz(sec_map.get("Abstract", ""), topic, limit=8)
    intro = section_sentences_for_quiz(sec_map.get("Background / Rationale", ""), topic, limit=8)
    methods = section_sentences_for_quiz(sec_map.get("Methods / Approach", ""), topic, limit=8)
    results = section_sentences_for_quiz(sec_map.get("Key results / data", ""), topic, limit=12)
    conclusion = section_sentences_for_quiz(sec_map.get("Conclusion / Take-home message", "") or sec_map.get("Interpretation / Take-home message", ""), topic, limit=8)
    data_points = [clean_research_sentence(x) for x in ps.get("Important data statements", []) if valid_research_quiz_text(x)]

    figure_rows = ps.get("Figure summaries", [])
    table_rows = ps.get("Table summaries", [])
    figure_caps = [clean_research_sentence(r.get("Detected caption / description", "")) for r in figure_rows if valid_research_quiz_text(r.get("Detected caption / description", ""))]
    table_caps = [clean_research_sentence(r.get("Detected caption / description", "")) for r in table_rows if valid_research_quiz_text(r.get("Detected caption / description", ""))]

    section_statements = abstract + intro + methods + results + conclusion + data_points + figure_caps + table_caps
    all_file_statements = section_statements[:]

    def add_stage(question, correct, same_pool, other_pool, explanation, detailed, difficulty, stage_order):
        before = len(qs)
        add_research_mcq(qs, question, correct, same_pool, other_pool, explanation, detailed, difficulty)
        if len(qs) > before:
            qs[-1]["stage_order"] = stage_order
            qs[-1]["source_basis"] = "Uploaded-file research content."

    # 1) Simple terminology and important terms first.
    add_research_term_questions(qs, handout, section_statements, stage_order=0, max_questions=8)

    # 2) Abstract/objective: simple-to-medium.
    for correct in abstract[:5]:
        add_stage(
            "What is the main objective or take-home message stated early in the paper?",
            correct,
            abstract,
            intro + methods + results + conclusion,
            "The correct option comes from the abstract-level summary of the uploaded paper.",
            "Abstract questions should test the central purpose, main approach, key finding, and take-home message before moving into harder results.",
            "Easy" if len(qs) < 10 else "Medium",
            1,
        )

    # 3) Introduction/background: rationale and problem.
    for correct in intro[:6]:
        add_stage(
            "Which statement best explains the background or rationale for the study?",
            correct,
            intro,
            abstract + methods + results + conclusion,
            "The correct option reflects the introduction/background section, not author information or publication metadata.",
            "Introduction questions should test the research problem, knowledge gap, context, and why the study was needed.",
            "Medium",
            2,
        )

    # 4) Methods: design, samples, measurements.
    for correct in methods[:6]:
        add_stage(
            "Which statement best describes the study design, method, sample, or measurement approach?",
            correct,
            methods,
            intro + results + conclusion + abstract,
            "The correct option describes how the study was performed or analyzed.",
            "Methods questions should focus on design, samples/data, variables, comparisons, measurements, and whether the approach supports the study question.",
            "Medium",
            3,
        )

    # 5) Results/data: harder interpretation.
    result_pool = results + data_points
    for correct in result_pool[:12]:
        add_stage(
            "Which result or data-supported finding is reported in the paper?",
            correct,
            result_pool,
            intro + methods + conclusion + abstract,
            "The correct option is a result/data statement extracted from the uploaded paper.",
            "Results questions should test what was measured, what changed, what pattern was observed, and how the data support the conclusion.",
            "Hard",
            4,
        )

    # 6) Figures / plots / diagrams.
    for i, correct in enumerate(figure_caps[:8], 1):
        add_stage(
            f"What is the main information shown by figure, plot, or diagram item {i}?",
            correct,
            figure_caps,
            table_caps + results + methods + intro,
            "The correct option is based on the detected figure/plot/diagram caption or description.",
            "For figures, focus on what was compared, axes/labels if available, main pattern, and the result supported by the visual.",
            "Hard",
            5,
        )

    # 7) Tables / data summaries.
    for i, correct in enumerate(table_caps[:6], 1):
        add_stage(
            f"What is the main information shown by table or data item {i}?",
            correct,
            table_caps,
            figure_caps + results + methods + intro,
            "The correct option is based on the detected table/data caption or description.",
            "For tables, focus on variables, categories, comparisons, values, and the conclusion supported by the table.",
            "Hard",
            6,
        )

    # 8) Conclusion: final supported take-home message.
    for correct in conclusion[:6]:
        add_stage(
            "Which conclusion is best supported by the paper?",
            correct,
            conclusion,
            results + abstract + intro + methods,
            "The correct option comes from the conclusion/take-home part of the uploaded paper, not the discussion section.",
            "Conclusion questions should test the supported take-home message and avoid unsupported speculation.",
            "Hard",
            7,
        )

    # 9) Detected file questions/prompts.
    qa_answers = [clean_research_sentence(x.get("Answer based on file", "")) for x in handout.get("document_questions", []) if valid_research_quiz_text(x.get("Answer based on file", ""))]
    for qa in handout.get("document_questions", [])[:8]:
        qtext = clean_quiz_text(qa.get("Question / prompt from file", ""))
        answer = clean_research_sentence(qa.get("Answer based on file", ""))
        if qtext and valid_research_quiz_text(answer):
            add_stage(
                f"What is the best answer to this file prompt: {qtext}",
                answer,
                qa_answers,
                all_file_statements,
                "The answer is built from the prompt and supporting content in the uploaded paper.",
                "File-question items are included only when the PDF itself contains explicit questions or prompts.",
                "Hard",
                8,
            )

    # 10) Optional academic-source background only if the uploaded file does not provide enough quiz-worthy items.
    if len(qs) < min(target, 30):
        source_sents = []
        for s in handout.get("sources", []):
            source_sents.extend([clean_research_sentence(x) for x in split_sentences(s.get("abstract", "")) if valid_research_quiz_text(x)])
        for correct in source_sents[:max(0, target - len(qs))]:
            add_stage(
                f"Which background statement is most relevant to the paper topic: {topic}?",
                correct,
                source_sents,
                all_file_statements,
                "The correct option uses optional academic-source background because the uploaded file did not provide enough quiz-worthy extracted text.",
                "External-source questions are used only after file-derived questions and never ask author/date trivia.",
                "Hard",
                9,
            )
            if len(qs) >= target:
                break

    cleaned, seen = [], set()
    for q in qs:
        blob = q.get("question", "") + " " + " ".join(q.get("options", [])) + " " + q.get("answer", "")
        low = blob.lower()
        if any(b in low for b in NO_QUIZ_TERMS):
            continue
        if "discussion section" in q.get("question", "").lower() or "who wrote" in q.get("question", "").lower():
            continue
        key = re.sub(r"\W+", "", q.get("question", "").lower() + q.get("answer", "").lower())[:180]
        if key not in seen and len(q.get("options", [])) == 4 and q.get("answer") in q.get("options", []):
            seen.add(key)
            q.setdefault("source_basis", "Uploaded-file research content first; optional academic background only if needed.")
            cleaned.append(q)

    cleaned.sort(key=research_question_rank)
    return cleaned[:target]



# =========================================================
# DOCUMENT QUESTIONS AND PROFESSIONAL SECTION SUMMARIES
# =========================================================
def extract_document_questions(text, max_questions=25):
    """Extract explicit questions and assignment-style prompts from the active file."""
    clean = repair_pdf_spacing(text)
    questions = []
    seen = set()

    # Standard question-mark questions.
    for q in re.findall(r"(?:(?:Question|Q)\s*\d*[\s:.)-]*)?[^.!?\n]{12,260}\?", clean, flags=re.I):
        q = repair_pdf_spacing(re.sub(r"\s+", " ", q).strip(" -–—"))
        if len(q) < 12:
            continue
        key = re.sub(r"\W+", "", q.lower())[:100]
        if key not in seen:
            seen.add(key)
            questions.append(q)

    # Prompt-style questions that may not end with a question mark.
    prompt_pattern = r"(?:^|[.;]\s*)((?:Explain|Describe|Discuss|Compare|Evaluate|Analyze|Identify|Summarize|Justify|Interpret|Critique|List)\s+[^.;?]{20,240})(?:[.;?]|$)"
    for q in re.findall(prompt_pattern, clean, flags=re.I):
        q = repair_pdf_spacing(re.sub(r"\s+", " ", q).strip(" -–—"))
        if len(q) < 20:
            continue
        key = re.sub(r"\W+", "", q.lower())[:100]
        if key not in seen:
            seen.add(key)
            # Add a question mark only if it reads like an instruction? Keep as prompt.
            questions.append(q)

    # Avoid copyright/license or reference questions.
    bad = ["creative commons", "license", "copyright", "http", "www", "permission"]
    questions = [q for q in questions if not any(b in q.lower() for b in bad)]
    return questions[:max_questions]

def keyword_set(text):
    words = re.findall(r"[A-Za-z][A-Za-z\-]{3,}", text.lower())
    return {w for w in words if w not in STOPWORDS and len(w) > 3}

def evidence_for_question(question, text, sources=None, limit=4):
    qwords = keyword_set(question)
    candidates = split_sentences(text)
    source_text = " ".join([s.get("abstract", "") for s in (sources or [])])
    if source_text:
        candidates += split_sentences(source_text)

    scored = []
    for s in candidates:
        swords = keyword_set(s)
        overlap = len(qwords & swords)
        if overlap:
            scored.append((overlap, score_sentence(s), s))
    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)

    evidence, seen = [], set()
    for _, _, s in scored:
        key = re.sub(r"\W+", "", s.lower())[:100]
        if key not in seen:
            seen.add(key)
            evidence.append(s)
        if len(evidence) >= limit:
            break

    if not evidence:
        evidence = top_sentences(text, "", limit=limit)
    return evidence[:limit]

def answer_document_question(question, handout, text, sources=None):
    domain = handout.get("domain", "general")
    topic = handout.get("topic", "active file")
    evidence = evidence_for_question(question, text, sources, limit=4)

    if domain == "business_curriculum":
        answer_intro = (
            "Based on the file, answer this by connecting the question to the MBA/program-review context: "
            "program purpose, curriculum structure, learning outcomes, assessment evidence, and improvement implications."
        )
        answer_strategy = "Use this answer pattern: identify the curriculum issue → cite evidence from the file → explain implication for program quality → suggest improvement if appropriate."
    elif domain == "molecular_biology":
        answer_intro = (
            "Based on the file, answer this by defining the key molecular concept, explaining the mechanism, "
            "and connecting it to biological function or interpretation."
        )
        answer_strategy = "Use this answer pattern: definition → mechanism → evidence/example → biological meaning."
    else:
        answer_intro = (
            "Based on the file, answer this by identifying the main concept, using evidence from the document, "
            "and explaining the interpretation or implication."
        )
        answer_strategy = "Use this answer pattern: claim → evidence → interpretation → limitation or conclusion."

    if evidence:
        evidence_text = " ".join(evidence[:3])
        complete_answer = f"{answer_intro} The strongest evidence from the file is: {evidence_text}"
    else:
        complete_answer = f"{answer_intro} The file does not provide enough directly extracted evidence, so verify the original PDF around this question."

    return {
        "Question / prompt from file": question,
        "Answer based on file": complete_answer,
        "Evidence used": evidence,
        "How to write it for class": answer_strategy,
    }

def build_document_question_answers(text, handout, sources=None):
    questions = extract_document_questions(text)
    return [answer_document_question(q, handout, text, sources) for q in questions]

def section_summary_rows(topic, domain, sections, text):
    """Create professional summaries from uploaded file only."""
    text = remove_reference_tail(text)
    if domain == "research_paper" or looks_like_research_paper(topic, text, sections):
        return make_research_summary_rows(topic, domain, sections, text)

    points = top_sentences(text, topic, limit=20)
    # Clean and de-duplicate before chunking.
    cleaned_points = []
    seen = set()
    for p in points:
        p = clean_summary_text(p)
        low = p.lower()
        if any(x in low for x in ["doi:", "copyright", "creative commons", "open access article", "references"]):
            continue
        key = re.sub(r"\W+", "", p.lower())[:120]
        if key and key not in seen:
            seen.add(key)
            cleaned_points.append(p)

    rows = [
        ("Overview", cleaned_points[:4], "Understand the main topic and the learning purpose of the file."),
        ("Core concepts and definitions", cleaned_points[4:9], "Focus on important terms, definitions, and relationships."),
        ("Mechanisms, examples, and evidence", cleaned_points[9:15], "Connect definitions to mechanisms, examples, and supporting details."),
        ("Final take-home points", cleaned_points[15:20], "Review the main ideas that should be remembered for exams or discussion."),
    ]
    out = []
    for section, pts, focus in rows:
        out.append({
            "Section": section,
            "Professional summary": concise_join_sentences(pts, max_sentences=4) or "No additional extracted text was available for this part.",
            "What to focus on": focus
        })
    return out

def improved_professional_summary(topic, domain, section_rows, summary_points):
    clean_points = concise_join_sentences(summary_points, max_sentences=3)
    if domain == "business_curriculum":
        opening = f"This file focuses on {topic} in a graduate business or curriculum-review context."
    elif domain == "research_paper":
        opening = f"This file is a research paper about {topic}."
    elif domain == "molecular_biology":
        opening = f"This file explains {topic} as a molecular biology learning topic."
    else:
        opening = f"This file focuses on {topic}."
    best_sections = []
    for r in section_rows[:3]:
        summ = clean_summary_text(r.get("Professional summary", ""))
        if summ and "not clearly extracted" not in summ.lower():
            best_sections.append(f"{r.get('Section','Section')}: {summ}")
    return clean_summary_text(" ".join([opening] + best_sections + ([clean_points] if clean_points else [])))

def complete_coverage_summary(topic, domain, section_rows, summary_points, important_points):
    """Professional coverage summary without raw PDF/reference/source dumping."""
    if domain == "research_paper" or any(r.get("Section") == "Key results / data" for r in section_rows):
        lead = f"This research paper is about {topic}. It should be read by following the study flow from abstract and background to methods, results, interpretation, and conclusion."
    elif domain == "business_curriculum":
        lead = f"This file reviews {topic} in relation to curriculum structure, learning outcomes, assessment, and program improvement."
    elif domain == "molecular_biology":
        lead = f"This file introduces {topic} by connecting nucleic-acid structure, DNA/RNA roles, molecular mechanisms, and information flow."
    else:
        lead = f"This file explains {topic} and should be studied by connecting the main concepts to evidence and interpretation."

    pieces = [lead]
    for row in section_rows:
        sec = row.get("Section", "Section")
        if sec.lower() in ["whole-file overview", "key concepts", "evidence / details"]:
            # legacy labels if old cache exists
            continue
        summ = clean_summary_text(row.get("Professional summary", ""))
        if summ and "not clearly extracted" not in summ.lower():
            pieces.append(f"{sec}: {summ}")
    selected = concise_join_sentences((summary_points or [])[:3] + (important_points or [])[:3], max_sentences=4)
    if selected:
        pieces.append(selected)
    return clean_summary_text(" ".join(pieces))

# =========================================================
# HANDOUT GENERATION
# =========================================================
def build_handout(topic, text, sources, names):
    text = remove_reference_tail(text)
    text = clean_summary_text(text)
    deck_mode = is_ppt_deck(names, text)
    domain = classify_domain(topic, text)
    curated_deck_terms = deck_core_terms(text, limit=18) if deck_mode else []
    if deck_mode and curated_deck_terms:
        domain = "molecular_biology"
    terms = extract_keywords(text, domain, limit=18)
    if deck_mode and domain == "molecular_biology":
        curated = curated_deck_terms
        if curated:
            seen_terms = {t["term"].lower() for t in curated}
            terms = curated + [t for t in terms if t["term"].lower() not in seen_terms and t["term"].lower() not in {"slide", "chapter"}]
            terms = terms[:18]
    source_first = top_sentences(text, topic, limit=16)
    source_text = " ".join([s.get("abstract", "") for s in sources])
    sections = get_sections(text)
    section_rows = make_ppt_summary_rows(topic, text) if deck_mode else section_summary_rows(topic, domain, sections, text)
    fallback = text

    summary = top_sentences((sections.get("Abstract") or "") + " " + text, topic, limit=7)
    if not summary:
        summary = [f"The active uploaded document focuses on {topic}."]

    important = top_sentences(text, topic, limit=12)

    detailed = []
    for i, t in enumerate(terms, 1):
        source_connection = source_first[(i - 1) % len(source_first)] if source_first else f"This concept appears in the active uploaded document: {topic}."
        detailed.append({
            "title": f"{i}. {t['term']}",
            "source_connection": source_connection,
            "meaning": t["meaning"],
            "why": t["why"],
            "mechanism": domain_mechanism(domain, t["term"], topic),
            "interpretation": domain_interpretation(domain, t["term"], topic),
            "example": t["example"],
            "exam": domain_exam_use(domain, t["term"], topic),
            "mistake": domain_mistake(domain),
        })

    concept_table = []
    for t in terms[:14]:
        concept_table.append({
            "Concept": t["term"],
            "Precise meaning": t["meaning"],
            "Structure / component": domain_component(domain),
            "Why important": t["why"],
            "Example": t["example"],
            "Common mistake": domain_mistake(domain),
        })

    comparison_table, advanced_table, misconception_table, exam_table = domain_tables(domain)

    figures = extract_caption_items(text, "figure", 12)
    tables = extract_caption_items(text, "table", 10)
    if not figures:
        figures = [{
            "Item": "Generated concept visual",
            "Detected caption / description": "No formal figure caption was extracted from the active file. The app generated a concept-flow visual from the document domain.",
            "Professional interpretation": "Use this generated visual as a study guide, but check original PDF figures manually if figures are important."
        }]
    if not tables:
        tables = [{
            "Item": "Generated study table",
            "Detected caption / description": "No formal table caption was extracted from the active file. The app generated concept/comparison tables from the document.",
            "Professional interpretation": "Use generated tables to compare definitions, roles, examples, and common mistakes."
        }]

    paper_summary = {
        "Professional summary": improved_professional_summary(topic, domain, section_rows, summary),
        "Complete coverage summary": complete_coverage_summary(topic, domain, section_rows, summary, important),
        "Section-by-section summary": section_rows,
        "Background / Rationale": top_sentences(sections.get("Background / Rationale", "") or fallback, topic, 5),
        "Main objective / central question": infer_objective(topic, text, domain),
        "Methods / Approach": top_sentences(sections.get("Methods / Approach", ""), topic, 5) or ["Methods were not clearly detected as a separate section in the extracted text."],
        "Key results / data": top_sentences(sections.get("Key results / data", "") or fallback, topic, 6),
        "Figure summaries": figures,
        "Table summaries": tables,
        "Important data statements": data_sentences(text, 16),
        "Interpretation / Take-home message": top_sentences(sections.get("Interpretation / Take-home message", "") or fallback, topic, 5),
        "Limitations / What to check": [
            "Verify exact values, axis labels, statistical tests, and figure/table legends from the original PDF before using them in an assignment.",
            "Automatically extracted PDF text may miss images or complex table formatting, so check the original paper for visual details.",
        ],
    }

    # V10.4: for research papers, make the top summary file-first and section complete.
    if domain == "research_paper" or looks_like_research_paper(topic, text, sections):
        paper_summary["Professional summary"] = file_first_research_overview(
            topic,
            paper_summary.get("Section-by-section summary", []),
            paper_summary.get("Figure summaries", []),
            paper_summary.get("Table summaries", []),
            paper_summary.get("Important data statements", [])
        )
        paper_summary["Complete coverage summary"] = file_first_research_overview(
            topic,
            paper_summary.get("Section-by-section summary", []),
            paper_summary.get("Figure summaries", []),
            paper_summary.get("Table summaries", []),
            paper_summary.get("Important data statements", [])
        )


    if deck_mode:
        paper_summary["Professional summary"] = ppt_deck_overview(topic, text)
        paper_summary["Complete coverage summary"] = ppt_deck_overview(topic, text)
        paper_summary["Section-by-section summary"] = make_ppt_summary_rows(topic, text)
        paper_summary["Background / Rationale"] = top_sentences(text, topic, 5)
        paper_summary["Main objective / central question"] = [f"Understand the lecture topic {topic} by connecting definitions, mechanisms, and applied examples."]
        paper_summary["Methods / Approach"] = ["This is a lecture slide deck, so the study approach should be treated as instructional organization rather than a research methods section."]
        paper_summary["Key results / data"] = top_sentences(text, topic, 6)
        paper_summary["Interpretation / Take-home message"] = ["Explain the major biological relationships in the deck, not the slide numbers."]

    memory_hooks = memory_for_domain(domain)
    learning_goals = goals_for_domain(domain, topic)

    diagram = build_diagram(domain, topic, [t["term"] for t in terms[:5]])
    visual_html = build_visual_html(domain, topic, [t["term"] for t in terms[:4]])

    copy_notes = build_copy_notes(topic, source_first, summary, important, detailed, concept_table, paper_summary)

    handout = {
        "topic": topic,
        "domain": domain,
        "names": names,
        "summary": summary,
        "important": important,
        "terms": terms,
        "source_first_notes": source_first,
        "detailed": detailed,
        "concept_table": concept_table,
        "comparison_table": comparison_table,
        "advanced_table": advanced_table,
        "misconception_table": misconception_table,
        "exam_table": exam_table,
        "coverage_table": [{"Topic area": t["term"], "How notes use it": "Defined, explained, connected to example and exam use.", "Study action": f"Explain {t['term']} in one complete sentence using the active file."} for t in terms[:14]],
        "diagram": diagram,
        "visual_html": visual_html,
        "paper_summary": paper_summary,
        "document_questions": build_document_question_answers(text, {"domain": domain, "topic": topic}, sources),
        "sources": sources,
        "legitimacy": legitimacy_notice(domain, bool(sources)),
        "learning_goals": learning_goals,
        "memory_hooks": memory_hooks,
        "copy_notes": copy_notes,
        "input_type": "pptx_deck" if deck_mode else "document",
    }
    return remove_cross_domain_leaks(handout)

def domain_mechanism(domain, term, topic):
    if domain == "business_curriculum":
        return f"Explain how {term} functions within the MBA/curriculum review. Connect it to program quality, curriculum alignment, learning outcomes, student preparation, assessment evidence, and continuous improvement."
    if domain == "molecular_biology":
        return f"Explain how {term} fits into molecular structure, information flow, gene expression, or cellular function."
    return f"Explain how {term} supports the main argument, evidence, data, or interpretation in {topic}."

def domain_interpretation(domain, term, topic):
    if domain == "business_curriculum":
        return f"Use {term} to evaluate whether the program structure is coherent, whether courses support stated outcomes, and whether evidence suggests the curriculum prepares students for graduate-level business practice."
    if domain == "molecular_biology":
        return f"Use {term} to connect molecular structure to biological mechanism and outcome."
    return f"Use {term} to interpret the document’s main claim or evidence."

def domain_exam_use(domain, term, topic):
    if domain == "business_curriculum":
        return f"Define {term}, explain its role in the MBA/curriculum review, cite one piece of evidence or example from the file, and connect it to a program-improvement recommendation."
    if domain == "molecular_biology":
        return f"Define {term}, explain the molecular mechanism, and connect it to biological function."
    return f"Define {term}, connect it to evidence from the active file, and explain its importance."

def domain_component(domain):
    if domain == "business_curriculum":
        return "Program/curriculum/review component"
    if domain == "molecular_biology":
        return "Molecular structure/process component"
    return "Concept/evidence/argument component"

def domain_mistake(domain):
    if domain == "business_curriculum":
        return "Do not answer with unrelated biology content or generic definitions without MBA/curriculum context."
    if domain == "molecular_biology":
        return "Do not memorize the term without connecting structure, mechanism, and biological function."
    return "Do not memorize the term alone; connect it to purpose, evidence, and interpretation."

def domain_tables(domain):
    if domain == "business_curriculum":
        comparison = [
            {"Feature": "Purpose", "Curriculum": "Organizes learning experiences", "Assessment": "Measures whether outcomes are achieved", "Program review": "Evaluates quality and improvement needs"},
            {"Feature": "Evidence", "Curriculum": "Course map and sequence", "Assessment": "Rubrics, projects, exams", "Program review": "Outcomes, enrollment, feedback, performance data"},
            {"Feature": "Graduate expectation", "Curriculum": "Advanced integration", "Assessment": "Application and analysis", "Program review": "Continuous improvement"},
        ]
        advanced = [
            {"Graduate concept": "Curriculum alignment", "Explanation": "Courses, outcomes, assessments, and program goals should support one another.", "Application": "Check whether MBA courses build toward stated outcomes."},
            {"Graduate concept": "Outcome assessment", "Explanation": "Learning outcomes must be measured with appropriate evidence.", "Application": "Use rubrics, capstone work, or embedded assignments."},
            {"Graduate concept": "Program coherence", "Explanation": "Courses should not be random; they should form a logical learning pathway.", "Application": "Evaluate core, elective, and capstone sequencing."},
            {"Graduate concept": "Continuous improvement", "Explanation": "Program review should identify strengths, gaps, and changes.", "Application": "Recommend curriculum updates based on evidence."},
        ]
        misconceptions = [
            {"Misconception": "Curriculum review is only a list of courses.", "Correction": "It evaluates alignment, outcomes, evidence, and improvement.", "Why it matters": "Makes the review analytical rather than descriptive."},
            {"Misconception": "Assessment is the same as grading.", "Correction": "Assessment evaluates learning outcomes and program effectiveness.", "Why it matters": "Supports quality improvement."},
            {"Misconception": "MBA curriculum should be judged only by credit hours.", "Correction": "Credit hours matter, but coherence, outcomes, relevance, and assessment also matter.", "Why it matters": "Gives a more complete program evaluation."},
        ]
        exam = [
            {"Question type": "Program evaluation", "What professor expects": "Evidence-based judgment", "Best answer pattern": "Claim → evidence → implication → recommendation"},
            {"Question type": "Curriculum alignment", "What professor expects": "Connection among goals, courses, and assessment", "Best answer pattern": "Outcome → course structure → assessment evidence"},
            {"Question type": "Improvement recommendation", "What professor expects": "Practical, justified change", "Best answer pattern": "Gap → reason → recommendation → expected benefit"},
        ]
    elif domain == "molecular_biology":
        comparison = [
            {"Feature": "Main role", "DNA": "Information storage", "RNA": "Information expression/regulation", "Protein": "Functional product"},
            {"Feature": "Building block", "DNA": "Deoxyribonucleotide", "RNA": "Ribonucleotide", "Protein": "Amino acid"},
            {"Feature": "Information flow", "DNA": "Template/storage", "RNA": "Message/function", "Protein": "Cellular activity"},
        ]
        advanced = [
            {"Graduate concept": "Directionality", "Explanation": "Nucleic acids have 5′ and 3′ ends.", "Application": "Replication, transcription, primer design."},
            {"Graduate concept": "Complementarity", "Explanation": "Base pairing enables template-based copying.", "Application": "PCR, sequencing, transcription."},
        ]
        misconceptions = [
            {"Misconception": "RNA is only a temporary copy.", "Correction": "Some RNAs are functional molecules.", "Why it matters": "Prevents oversimplifying gene expression."},
        ]
        exam = [
            {"Question type": "Mechanism", "What professor expects": "Stepwise explanation", "Best answer pattern": "Molecule → process → product → function"},
        ]
    else:
        comparison = [
            {"Feature": "Definition", "Concept A": "What it means", "Concept B": "How it differs from related terms", "Why it matters": "Prevents vague answers"},
            {"Feature": "Evidence", "Concept A": "What supports it", "Concept B": "What result would challenge it", "Why it matters": "Improves reasoning"},
        ]
        advanced = [
            {"Graduate concept": "Evidence", "Explanation": "Claims must connect to source text, data, or accepted mechanism.", "Application": "Use source-supported details."},
            {"Graduate concept": "Interpretation", "Explanation": "Interpretation explains what the result means.", "Application": "Write conclusions from evidence."},
        ]
        misconceptions = [
            {"Misconception": "A definition alone is enough.", "Correction": "Graduate answers require reason, evidence, and interpretation.", "Why it matters": "Improves exam performance."},
        ]
        exam = [
            {"Question type": "Explain", "What professor expects": "Definition plus reason", "Best answer pattern": "Concept → why → example"},
        ]
    return comparison, advanced, misconceptions, exam

def professional_summary_paragraph(topic, domain, summary):
    if domain == "business_curriculum":
        return f"This active document is an MBA/business curriculum or program-review document about {topic}. The summary focuses on program structure, curriculum alignment, learning outcomes, assessment, and evidence-based improvement. " + " ".join(summary[:3])
    if domain == "molecular_biology":
        return f"This active document is a molecular biology document about {topic}. The summary focuses on core concepts, molecular mechanisms, and exam-ready interpretation. " + " ".join(summary[:3])
    return f"This active document focuses on {topic}. The summary organizes the document into background, central purpose, methods/approach, key results or evidence, figures/tables, interpretation, and limitations. " + " ".join(summary[:3])

def infer_objective(topic, text, domain):
    sents = split_sentences(text)
    obj = []
    for s in sents:
        low = s.lower()
        if any(w in low for w in ["objective", "aim", "goal", "purpose", "we investigated", "we examined", "this study", "program review"]):
            obj.append(s)
        if len(obj) >= 4:
            break
    if obj:
        return obj
    if domain == "business_curriculum":
        return [f"The central objective is to evaluate the MBA/business curriculum or program structure related to {topic}."]
    return [f"The central objective is to understand and interpret the active document topic: {topic}."]

def memory_for_domain(domain):
    if domain == "business_curriculum":
        return [
            "Curriculum review is not just course listing; it is alignment, evidence, outcomes, and improvement.",
            "Strong MBA analysis uses: program goal → course structure → learning outcome → assessment evidence → recommendation.",
            "For each course/program feature, ask: what competency does it develop and how is it assessed?",
            "Do not use biology terms in business curriculum analysis."
        ]
    if domain == "molecular_biology":
        return [
            "Nucleoside = sugar + base. Nucleotide = sugar + base + phosphate.",
            "Bases carry information; sugar-phosphate backbone gives structure.",
            "Central dogma: DNA → RNA → Protein, but expression is regulated."
        ]
    return [
        "Definition → evidence → interpretation → limitation is the safest graduate-answer order.",
        "Tables are for comparison; figures are for trends; summary is for meaning.",
        "Always connect claims to the active uploaded document."
    ]

def goals_for_domain(domain, topic):
    if domain == "business_curriculum":
        return [
            "Explain the purpose and structure of the MBA/business curriculum review.",
            "Identify core program components, outcomes, assessment evidence, and improvement needs.",
            "Evaluate curriculum coherence and alignment with graduate business competencies.",
            "Write evidence-based recommendations using the active document."
        ]
    if domain == "molecular_biology":
        return [
            "Explain core molecular biology terms and mechanisms.",
            "Connect structure to function and information flow.",
            "Apply concepts to exam-style scenarios."
        ]
    return [
        f"Explain the main purpose of {topic}.",
        "Define core terms and connect them to evidence.",
        "Interpret figures, tables, and data statements.",
        "Prepare medium/hard exam-style answers from the active file."
    ]

def build_diagram(domain, topic, labels):
    if domain == "business_curriculum":
        return f"""{topic}

Program mission / purpose
   ↓
Curriculum structure
   ↓
Courses and credit requirements
   ↓
Learning outcomes and competencies
   ↓
Assessment evidence
   ↓
Program strengths, gaps, and recommendations

Graduate review logic:
Goal → curriculum alignment → evidence → interpretation → improvement
"""
    if domain == "molecular_biology":
        return f"""{topic}

Molecular structure
   ↓
Information storage or transfer
   ↓
Molecular process
   ↓
Regulation
   ↓
Biological function / phenotype
"""
    return f"""{topic}

Background
   ↓
Main concept / question
   ↓
Method or evidence
   ↓
Data / figure / table
   ↓
Interpretation
   ↓
Conclusion and limitation
"""

def build_visual_html(domain, topic, labels):
    def nodes_html(nodes):
        parts = []
        for i, n in enumerate(nodes):
            if i:
                parts.append('<div class="visual-arrow">→</div>')
            parts.append(f'<div class="visual-node">{html.escape(n)}</div>')
        return "".join(parts)
    if domain == "business_curriculum":
        nodes = ["Program Goals", "Curriculum", "Learning Outcomes", "Assessment", "Improvement"]
        title = "MBA / Curriculum Review Visual"
        desc = "Read this as a program-quality chain: goals should guide curriculum, curriculum should produce outcomes, assessment should provide evidence, and evidence should guide improvement."
    elif domain == "molecular_biology":
        nodes = ["Structure", "Information", "Process", "Regulation", "Function"]
        title = "Molecular Biology Visual"
        desc = "Read this as a molecular reasoning chain from structure to biological function."
    else:
        nodes = labels[:5] if labels else ["Question", "Evidence", "Data", "Interpretation", "Conclusion"]
        while len(nodes) < 5:
            nodes.append(["Evidence", "Data", "Interpretation", "Conclusion"][len(nodes)-1])
        title = "Active Document Concept Flow"
        desc = "Read this as a study flow from concept to evidence and interpretation."
    return f"""
    <div class="visual-card">
      <h3 style="color:#1e3a8a;">{html.escape(title)}</h3>
      <div class="visual-row">{nodes_html(nodes)}</div>
      <p style="color:#334155;margin-top:16px;"><b>How to read it:</b> {html.escape(desc)}</p>
    </div>
    """

def remove_cross_domain_leaks(handout):
    if handout.get("domain") == "molecular_biology":
        return handout
    def leaky_obj(obj):
        if isinstance(obj, dict):
            return contains_molecular_leak(" ".join(str(v) for v in obj.values()))
        return contains_molecular_leak(str(obj))
    for key in ["terms", "concept_table", "detailed", "coverage_table"]:
        if key in handout and isinstance(handout[key], list):
            handout[key] = [x for x in handout[key] if not leaky_obj(x)]
    return handout

def build_copy_notes(topic, source_first, summary, important, detailed, concept_table, paper_summary):
    lines = [topic, "=" * len(topic), "", "PROFESSIONAL SUMMARY", paper_summary.get("Professional summary", ""), ""]

    if paper_summary.get("Section-by-section summary"):
        lines += ["SECTION-BY-SECTION SUMMARY"]
        for row in paper_summary["Section-by-section summary"]:
            lines += ["", row.get("Section", "Section"), "-" * len(row.get("Section", "Section"))]
            lines += [row.get("Professional summary", ""), "Focus: " + row.get("What to focus on", "")]
        lines += [""]

    lines += ["SOURCE-FIRST NOTES"]
    lines += [f"- {x}" for x in source_first]
    lines += ["", "EXECUTIVE SUMMARY"]
    lines += [f"- {x}" for x in summary]
    lines += ["", "IMPORTANT POINTS"]
    lines += [f"- {x}" for x in important]
    lines += ["", "DETAILED NOTES"]
    for d in detailed:
        lines += ["", d["title"], f"Meaning: {d['meaning']}", f"Why it matters: {d['why']}", f"Mechanism/context: {d['mechanism']}", f"Interpretation: {d['interpretation']}", f"Example: {d['example']}", f"Exam use: {d['exam']}", f"Mistake: {d['mistake']}"]
    return "\n".join(lines)

# =========================================================
# QUIZ AND FLASHCARDS
# =========================================================

def stable_shuffle_options(question, options, answer):
    """Shuffle MCQ options deterministically so correct answers are not always A.
    Deterministic means the same question keeps the same option order after rerun.
    """
    import hashlib
    import random

    clean_options = []
    for opt in options:
        opt = str(opt).strip()
        if opt and opt not in clean_options:
            clean_options.append(opt)

    if answer not in clean_options:
        clean_options.insert(0, answer)

    seed_text = str(question) + "||" + str(answer) + "||" + "||".join(clean_options)
    seed = int(hashlib.sha256(seed_text.encode("utf-8", errors="ignore")).hexdigest()[:12], 16)
    rng = random.Random(seed)
    shuffled = clean_options[:]
    rng.shuffle(shuffled)

    # Very rare case: if correct still lands first too often, rotate based on seed.
    # This prevents a generated pack from putting nearly everything as option A.
    if len(shuffled) >= 4 and shuffled[0] == answer:
        shift = (seed % 3) + 1
        shuffled = shuffled[shift:] + shuffled[:shift]

    return shuffled


def add_quiz(qs, question, options, answer, explanation, deep, difficulty="Medium"):
    if not question or not answer:
        return
    key = re.sub(r"\W+", "", question.lower())[:150]
    if key in {re.sub(r"\W+", "", q["question"].lower())[:150] for q in qs}:
        return

    opts = []
    for o in options:
        if o and o not in opts:
            opts.append(o)

    if answer not in opts:
        opts.insert(0, answer)

    # Keep exactly 4 options when possible, but guarantee the answer is included.
    selected = opts[:4]
    if answer not in selected:
        selected = [answer] + [o for o in opts if o != answer][:3]

    selected = stable_shuffle_options(question, selected, answer)

    qs.append({
        "type": "MCQ",
        "difficulty": difficulty,
        "question": question,
        "options": selected[:4],
        "answer": answer,
        "explanation": explanation,
        "deep": deep
    })

def clean_quiz_text(text):
    """Remove app-internal wording from user-facing quiz questions/options."""
    text = str(text)
    replacements = [
        ("According to the active file, ", ""),
        ("according to the active file, ", ""),
        ("from the active file", ""),
        ("in the active file", ""),
        ("active uploaded file", "document"),
        ("active file", "document"),
        ("uploaded file", "document"),
    ]
    for a, b in replacements:
        text = text.replace(a, b)
    text = re.sub(r"\s+", " ", text).strip()
    text = text.replace(" ,", ",").replace(" .", ".").replace(" :", ":")
    return text

GENERIC_QUIZ_TERMS = {
    "molecule", "molecular", "single", "bound", "they", "there", "these", "those",
    "important", "introduction", "document", "study", "page", "file", "biology",
    "business", "program", "course"  # too broad alone; use specific terms instead
}

def is_good_quiz_concept(concept, domain="general"):
    c = clean_quiz_text(concept).lower().strip()
    if not c or c in GENERIC_QUIZ_TERMS:
        return False
    if len(c) < 3:
        return False
    if domain == "molecular_biology":
        allowed = [
            "dna", "rna", "nucleotide", "nucleotides", "nucleoside", "central dogma",
            "transcription", "translation", "reverse transcription", "rna replication",
            "phosphate", "nitrogenous base", "base", "sugar", "protein", "macromolecule",
            "polymer", "monomer", "codon", "ribosome", "gene expression"
        ]
        return any(a in c for a in allowed)
    if domain == "business_curriculum":
        allowed = [
            "mba", "curriculum", "program review", "learning outcome", "assessment",
            "accreditation", "credit hours", "management", "marketing", "finance",
            "accounting", "strategy", "capstone", "leadership", "competency", "elective"
        ]
        return any(a in c for a in allowed)
    return c not in GENERIC_QUIZ_TERMS and len(c) >= 4

def option_quality_bad(text):
    low = str(text).lower()
    bad_phrases = [
        "old uploaded file", "different uploaded file", "unrelated active",
        "no useful evidence", "ignore", "only the title matters",
        "incorrect option", "not the best match", "different concept",
        "source-first note #", "source first note #",
        "which statement is directly supported by source-first",
        "which statement is directly supported by source first",
        "use molecule in a complete explanation", "use molecular in a complete explanation",
        "document’s argument, evidence, curriculum structure, or interpretation"
    ]
    return any(b in low for b in bad_phrases)

def trim_option(text, max_len=220):
    text = clean_quiz_text(text)
    if len(text) > max_len:
        text = text[:max_len-3].rsplit(" ", 1)[0] + "..."
    return text

def add_manual_quiz(qs, question, options, answer, explanation, deep="", difficulty="Medium", domain="general", concept="", section=""):
    question = clean_quiz_text(question)
    options = [trim_option(o) for o in options if trim_option(o)]
    answer = trim_option(answer)
    if answer not in options:
        options.insert(0, answer)
    # keep 4 unique options
    unique = []
    for o in options:
        if o not in unique:
            unique.append(o)
    if len(unique) < 4:
        return

    enriched_explanation = rich_explanation_for_answer(question, answer, domain, concept=concept, section=section)
    enriched_deep = rich_detailed_note_for_answer(question, answer, domain, concept=concept, section=section)

    # If custom explanation is more specific, append it briefly.
    custom_exp = clean_quiz_text(explanation)
    if custom_exp and custom_exp not in enriched_explanation and len(custom_exp) > 35:
        enriched_explanation = enriched_explanation + " " + custom_exp

    custom_deep = clean_quiz_text(deep)
    if custom_deep and custom_deep != custom_exp and custom_deep not in enriched_deep and len(custom_deep) > 45:
        enriched_deep = enriched_deep + " " + custom_deep

    add_quiz(qs, question, unique[:4], answer, enriched_explanation, enriched_deep, difficulty)

def molecular_quiz_bank(handout):
    """Real molecular biology quiz questions: scenario, mechanism, comparison, exception, and application."""
    topic_text = " ".join([t.get("term","") for t in handout.get("terms", [])]).lower() + " " + handout.get("topic","").lower()
    qs = []

    bank = [
        {
            "needs": ["dna", "rna"],
            "q": "A sample contains a long nucleic acid with deoxyribose, thymine, and a stable double-stranded structure. Which molecule is most consistent with this description?",
            "opts": ["DNA", "RNA", "A nucleoside", "A polypeptide"],
            "ans": "DNA",
            "exp": "Deoxyribose and thymine are characteristic of DNA, especially in a stable double-stranded form.",
            "diff": "Medium"
        },
        {
            "needs": ["rna"],
            "q": "A molecule is made of ribonucleotides and helps connect genetic information to protein synthesis. Which molecule best fits this role?",
            "opts": ["RNA", "DNA", "Nucleoside", "Phospholipid"],
            "ans": "RNA",
            "exp": "RNA molecules such as mRNA, tRNA, and rRNA participate in expression and protein synthesis.",
            "diff": "Medium"
        },
        {
            "needs": ["nucleotide", "nucleoside"],
            "q": "A molecule contains ribose and adenine but no phosphate group. What is the most precise classification?",
            "opts": ["Nucleoside", "Nucleotide", "DNA polymer", "Amino acid"],
            "ans": "Nucleoside",
            "exp": "A nucleoside is sugar plus base; a nucleotide also contains phosphate.",
            "diff": "Hard"
        },
        {
            "needs": ["nucleotide"],
            "q": "Which structural feature distinguishes a nucleotide from a nucleoside?",
            "opts": ["Presence of one or more phosphate groups", "Presence of a nitrogenous base", "Presence of a pentose sugar", "Presence of carbon atoms"],
            "ans": "Presence of one or more phosphate groups",
            "exp": "Both nucleosides and nucleotides contain sugar and base; phosphate makes it a nucleotide.",
            "diff": "Hard"
        },
        {
            "needs": ["nucleotide"],
            "q": "Why can nucleotide sequence store biological information?",
            "opts": ["The order of bases can vary along the polymer", "Every nucleotide has the same base", "The sugar alone encodes amino acid identity", "Phosphate groups are translated directly into proteins"],
            "ans": "The order of bases can vary along the polymer",
            "exp": "Information is encoded by the order of bases in nucleic acid chains.",
            "diff": "Hard"
        },
        {
            "needs": ["central dogma"],
            "q": "Which pathway best represents the central dogma model taught in introductory molecular biology?",
            "opts": ["DNA → RNA → Protein", "Protein → RNA → DNA", "RNA → Protein → Lipid", "DNA → Protein → RNA"],
            "ans": "DNA → RNA → Protein",
            "exp": "The central dogma describes information flow from DNA to RNA to protein.",
            "diff": "Medium"
        },
        {
            "needs": ["central dogma"],
            "q": "Why is the central dogma considered a model rather than a complete description of all gene regulation?",
            "opts": ["Gene expression includes regulation, RNA processing, and exceptions such as reverse transcription", "DNA always becomes protein without intermediates", "RNA has no functional role in cells", "Proteins usually serve as templates for DNA replication"],
            "ans": "Gene expression includes regulation, RNA processing, and exceptions such as reverse transcription",
            "exp": "The central dogma is useful, but real gene expression includes regulatory steps and exceptions.",
            "diff": "Hard"
        },
        {
            "needs": ["transcription"],
            "q": "During transcription, what is produced directly from a DNA template?",
            "opts": ["RNA", "Protein", "Lipid", "Amino acid"],
            "ans": "RNA",
            "exp": "Transcription synthesizes RNA from a DNA template.",
            "diff": "Medium"
        },
        {
            "needs": ["translation"],
            "q": "During translation, what is produced using information carried by mRNA?",
            "opts": ["A polypeptide/protein", "DNA", "A phospholipid bilayer", "A nucleoside"],
            "ans": "A polypeptide/protein",
            "exp": "Translation uses mRNA codons to build a polypeptide chain.",
            "diff": "Medium"
        },
        {
            "needs": ["reverse transcription"],
            "q": "Which process synthesizes DNA using RNA as the template?",
            "opts": ["Reverse transcription", "Transcription", "Translation", "DNA replication"],
            "ans": "Reverse transcription",
            "exp": "Reverse transcription makes DNA from an RNA template.",
            "diff": "Hard"
        },
        {
            "needs": ["rna replication"],
            "q": "Which process synthesizes RNA using RNA as the template?",
            "opts": ["RNA replication", "Reverse transcription", "Translation", "DNA replication"],
            "ans": "RNA replication",
            "exp": "RNA replication uses an RNA molecule as a template to make RNA.",
            "diff": "Hard"
        },
        {
            "needs": ["phosphate", "nucleotide"],
            "q": "What type of bond links nucleotides together in a nucleic acid backbone?",
            "opts": ["Phosphodiester bond", "Peptide bond", "Glycosidic bond between amino acids", "Hydrogen bond only"],
            "ans": "Phosphodiester bond",
            "exp": "Nucleotides are linked by phosphodiester bonds in nucleic acid backbones.",
            "diff": "Hard"
        },
        {
            "needs": ["base", "dna"],
            "q": "Which pairing is most consistent with standard DNA base-pairing rules?",
            "opts": ["A pairs with T; G pairs with C", "A pairs with G; T pairs with C", "A pairs with C; G pairs with T", "All bases pair equally with all others"],
            "ans": "A pairs with T; G pairs with C",
            "exp": "DNA base pairing uses A–T and G–C complementarity.",
            "diff": "Medium"
        },
        {
            "needs": ["rna", "translation"],
            "q": "Which RNA type carries codon information from a gene to the ribosome?",
            "opts": ["mRNA", "tRNA", "rRNA", "Genomic DNA"],
            "ans": "mRNA",
            "exp": "mRNA carries coding information that ribosomes read during translation.",
            "diff": "Medium"
        },
        {
            "needs": ["rna", "translation"],
            "q": "Which RNA type helps match amino acids to codons during translation?",
            "opts": ["tRNA", "mRNA", "rRNA", "DNA"],
            "ans": "tRNA",
            "exp": "tRNA carries amino acids and pairs anticodons with mRNA codons.",
            "diff": "Hard"
        },
        {
            "needs": ["rna", "ribosome"],
            "q": "Which RNA type is a major structural and catalytic component of ribosomes?",
            "opts": ["rRNA", "mRNA", "tRNA", "DNA"],
            "ans": "rRNA",
            "exp": "rRNA contributes to ribosome structure and catalytic activity.",
            "diff": "Hard"
        },
        {
            "needs": ["macromolecule", "polymer"],
            "q": "Why are nucleic acids considered polymers?",
            "opts": ["They are built from repeated nucleotide monomers", "They are made only of single unlinked bases", "They are folded amino acid chains", "They are hydrophobic membrane molecules"],
            "ans": "They are built from repeated nucleotide monomers",
            "exp": "DNA and RNA are polymers because they consist of linked nucleotide monomers.",
            "diff": "Medium"
        },
        {
            "needs": ["protein", "translation"],
            "q": "A mutation changes an mRNA codon. What is the most direct possible consequence during translation?",
            "opts": ["A different amino acid may be inserted into the polypeptide", "DNA immediately changes into lipid", "A phosphate group becomes a ribosome", "The cell stops using RNA completely"],
            "ans": "A different amino acid may be inserted into the polypeptide",
            "exp": "Codons specify amino acids; changing a codon can alter the protein sequence.",
            "diff": "Hard"
        },
        {
            "needs": ["dna", "transcription"],
            "q": "If a gene is not transcribed, what immediate product is missing?",
            "opts": ["RNA transcript", "Phospholipid", "Completed chromosome", "Nucleoside without a base"],
            "ans": "RNA transcript",
            "exp": "Transcription produces RNA from a DNA gene template.",
            "diff": "Medium"
        },
    ]

    # Include question if any needed word appears; if no match because the lecture is broad, include core questions.
    broad = any(x in topic_text for x in ["dna", "rna", "nucleotide", "central dogma", "molecular"])
    for item in bank:
        if broad or any(n in topic_text for n in item["needs"]):
            add_manual_quiz(qs, item["q"], item["opts"], item["ans"], item["exp"], item["exp"], item["diff"], handout.get("domain","molecular_biology"), item["needs"][0] if item.get("needs") else "")
    return qs

def business_quiz_bank(handout):
    qs = []
    topic_text = " ".join([t.get("term","") for t in handout.get("terms", [])]).lower() + " " + handout.get("topic","").lower()
    bank = [
        ("In curriculum review, what is the main purpose of mapping courses to learning outcomes?", ["To show whether course requirements support the intended competencies", "To replace all assessment with course titles", "To count faculty workload only", "To remove the need for program improvement"], "To show whether course requirements support the intended competencies", "Curriculum mapping tests alignment between courses and outcomes.", "Hard"),
        ("Which evidence best supports a claim that an MBA curriculum is well aligned?", ["Course objectives, assessments, and program outcomes reinforce each other", "The program has many course titles but no outcome measures", "Students can choose electives without core requirements", "Credit hours are listed without competency evidence"], "Course objectives, assessments, and program outcomes reinforce each other", "Alignment requires coherent connections among goals, courses, and evidence.", "Hard"),
        ("What is the most appropriate role of a capstone in a graduate business program?", ["Integrating knowledge across functional business areas in an applied task", "Replacing all core courses with one introductory survey", "Counting credit hours without assessing performance", "Serving only as an advising form"], "Integrating knowledge across functional business areas in an applied task", "A capstone should synthesize and assess integrated learning.", "Medium"),
        ("Which situation shows outcome-based assessment?", ["Student work is evaluated with a rubric tied to program learning outcomes", "A catalog lists course names without performance evidence", "A transcript shows credits completed but no competency measurement", "A faculty meeting discusses scheduling only"], "Student work is evaluated with a rubric tied to program learning outcomes", "Assessment needs evidence of student achievement of outcomes.", "Hard"),
        ("Why are credit hours alone insufficient for evaluating curriculum quality?", ["They show workload but not whether students achieve graduate competencies", "They fully prove that learning outcomes are met", "They replace the need for assessment evidence", "They automatically show employer relevance"], "They show workload but not whether students achieve graduate competencies", "Credit hours describe structure, not learning quality by themselves.", "Hard"),
        ("Which change would most directly improve curriculum coherence?", ["Aligning course sequence, learning outcomes, and assessment points", "Increasing random electives without outcome mapping", "Removing capstone assessment", "Replacing program goals with course numbers"], "Aligning course sequence, learning outcomes, and assessment points", "Coherence improves when the program components support the same outcomes.", "Medium"),
        ("Which evidence would be most useful in a program review?", ["Learning outcome data, curriculum maps, enrollment trends, and stakeholder feedback", "Only the names of textbooks used", "Only the number of classrooms", "Only historical founding dates"], "Learning outcome data, curriculum maps, enrollment trends, and stakeholder feedback", "Program review should use evidence about quality, demand, outcomes, and improvement.", "Hard"),
        ("What is the main purpose of accreditation-related review?", ["Quality assurance and continuous improvement against external standards", "Replacing student assessment with institutional branding", "Removing curriculum evaluation", "Counting only how many courses are offered"], "Quality assurance and continuous improvement against external standards", "Accreditation focuses on standards, evidence, and improvement.", "Medium"),
    ]
    for q, opts, ans, exp, diff in bank:
        if any(k in topic_text for k in ["mba", "curriculum", "program", "assessment", "capstone", "outcome", "credit", "accreditation", "business"]) or True:
            add_manual_quiz(qs, q, opts, ans, exp, exp, diff, handout.get("domain","business_curriculum"), "")
    return qs

def clean_concept_rows_for_quiz(handout):
    domain = handout.get("domain", "general")
    rows = []
    for row in handout.get("concept_table", []):
        c = clean_quiz_text(row.get("Concept", ""))
        if is_good_quiz_concept(c, domain):
            rows.append(row)
    return rows



def molecular_concept_competitive_bank(concept, question_kind):
    """Close-but-wrong distractors for molecular biology concepts."""
    c = clean_quiz_text(concept).lower()
    banks = {
        "reverse transcription": {
            "definition": [
                "Synthesis of RNA from a DNA template by RNA polymerase.",
                "Synthesis of protein from an mRNA template by ribosomes.",
                "Copying DNA into DNA during genome replication.",
                "Formation of peptide bonds between amino acids during translation."
            ],
            "importance": [
                "It explains how ribosomes convert mRNA codons into amino-acid sequence.",
                "It explains how DNA polymerase duplicates chromosomal DNA using DNA as template.",
                "It explains how RNA polymerase produces RNA from a DNA template.",
                "It explains how tRNA anticodons deliver amino acids during translation."
            ],
            "example": [
                "DNA production from an RNA template.",
                "A retroviral-style information flow from RNA to DNA.",
                "An RNA-dependent DNA synthesis step.",
                "Formation of complementary DNA from RNA."
            ],
        },
        "rna replication": {
            "definition": [
                "Synthesis of DNA from an RNA template.",
                "Synthesis of RNA from a DNA template.",
                "Synthesis of protein from an RNA template.",
                "Synthesis of DNA from a DNA template."
            ],
            "importance": [
                "It explains reverse transcription rather than RNA-directed RNA synthesis.",
                "It explains transcription from DNA rather than RNA-templated RNA production.",
                "It explains translation rather than nucleic acid copying.",
                "It explains chromosomal DNA replication rather than RNA replication."
            ],
            "example": [
                "RNA production from another RNA molecule used as template.",
                "RNA-directed RNA synthesis.",
                "Copying an RNA genome into RNA.",
                "Template-based RNA synthesis using RNA rather than DNA."
            ],
        },
        "central dogma": {
            "definition": [
                "A pathway describing membrane transport of small molecules across lipid bilayers.",
                "A mechanism in which protein sequence is normally copied directly into DNA sequence.",
                "A process describing DNA replication only, without RNA or protein output.",
                "A metabolic pathway explaining ATP production rather than genetic information flow."
            ],
            "importance": [
                "It shows that RNA is unnecessary for gene expression.",
                "It states that proteins are normally translated back into DNA.",
                "It describes lipid catabolism rather than information transfer.",
                "It removes regulation from all gene-expression processes."
            ],
            "example": [
                "DNA sequence transcribed into RNA and then translated into protein.",
                "A gene expressed through transcription followed by translation.",
                "Using RNA as an intermediate between stored genetic information and protein function.",
                "Connecting genetic information storage to functional protein production."
            ],
        },
        "nucleoside": {
            "definition": [
                "A sugar, nitrogenous base, and phosphate group together.",
                "A polymeric nucleic acid chain containing many phosphodiester bonds.",
                "A folded amino-acid sequence with catalytic or structural function.",
                "A membrane-forming lipid with hydrophobic tails and a polar head."
            ],
            "importance": [
                "It already contains phosphate and is therefore the complete monomer of DNA/RNA.",
                "It directly forms peptide bonds during translation.",
                "It stores inherited information as a full chromosome.",
                "It is a protein subunit rather than a nucleic acid-related molecule."
            ],
            "example": [
                "Adenosine as a base-sugar molecule without phosphate.",
                "A nucleoside converted into a nucleotide after phosphorylation.",
                "A ribose or deoxyribose sugar attached to a nitrogenous base.",
                "A precursor form before phosphate addition creates a nucleotide."
            ],
        },
        "nucleotide": {
            "definition": [
                "A sugar plus nitrogenous base without a phosphate group.",
                "A polymeric nucleic acid chain containing many linked monomers.",
                "An amino acid joined to other amino acids by peptide bonds.",
                "A lipid-like molecule whose hydrophobic chains form membrane bilayers."
            ],
            "importance": [
                "It lacks phosphate and therefore cannot form phosphodiester-linked backbones.",
                "It is the folded catalytic product of translation.",
                "It forms membranes rather than information-bearing polymers.",
                "It is a complete chromosome rather than a monomeric unit."
            ],
            "example": [
                "ATP or GTP as phosphate-containing nucleotides.",
                "A base, sugar, and phosphate arranged as a nucleic acid monomer.",
                "DNA and RNA chains built by linking nucleotide units.",
                "A triphosphate nucleotide used in nucleic acid synthesis."
            ],
        },
        "dna": {
            "definition": [
                "A ribonucleotide polymer that often functions as a transcript, adaptor, regulatory molecule, or ribosomal component.",
                "A base-sugar unit that lacks phosphate and must be phosphorylated before it can form a nucleic acid backbone.",
                "A polymer of amino acids whose folded structure produces catalytic, structural, or signaling activity.",
                "A phosphate-containing monomer that can be incorporated into nucleic acid chains."
            ],
            "importance": [
                "It serves mainly as the short-lived intermediate read directly by ribosomes during translation.",
                "It delivers amino acids to the ribosome by matching anticodons with codons.",
                "It catalyzes peptide-bond formation as a structural and enzymatic component of ribosomes.",
                "It functions mainly as a phosphorylated energy carrier rather than a hereditary information archive."
            ],
            "example": [
                "A gene sequence used as a template during transcription.",
                "Chromosomal genetic material replicated before cell division.",
                "A complementary double-stranded molecule containing base-pair information.",
                "A DNA template used to produce an RNA transcript."
            ],
        },
        "rna": {
            "definition": [
                "A deoxyribonucleotide polymer optimized for stable long-term hereditary information storage.",
                "A phosphate-containing monomer that becomes part of nucleic acid chains but is not itself a polymer.",
                "A base-sugar unit that lacks phosphate and therefore is not a complete nucleotide.",
                "A folded amino-acid polymer whose sequence determines protein structure and function."
            ],
            "importance": [
                "It is primarily the stable chromosomal archive copied before cell division.",
                "It stores hereditary information in a deoxyribose-based double helix in most cells.",
                "It functions mainly as the monomeric unit from which both DNA and RNA are assembled.",
                "It is defined mainly by peptide bonds between amino acids."
            ],
            "example": [
                "mRNA carrying coding information to the ribosome.",
                "tRNA matching codons with amino acids during translation.",
                "rRNA contributing to ribosome structure and catalytic function.",
                "A regulatory RNA affecting gene-expression patterns."
            ],
        },
    }

    key = None
    for k in sorted(banks, key=len, reverse=True):
        if k in c:
            key = k
            break
    if not key:
        return []
    return banks[key].get(question_kind, banks[key].get("definition", []) + banks[key].get("importance", []))


def business_concept_competitive_bank(concept, question_kind):
    """Close-but-wrong distractors for MBA/curriculum/program-review concepts."""
    c = clean_quiz_text(concept).lower()

    if "capstone" in c:
        return [
            "A required introductory course that surveys business topics without requiring integrative application.",
            "A transcript audit used to verify credit totals without evaluating integrated student performance.",
            "A curriculum map that links courses to outcomes but is not itself a culminating student project.",
            "A faculty assessment report summarizing program evidence but not functioning as a student course."
        ]
    if "assessment" in c:
        return [
            "A catalog list of courses that describes the curriculum without measuring learning outcomes.",
            "A credit-hour total that indicates workload but not whether students met competencies.",
            "A mission statement that explains program purpose without providing performance evidence.",
            "An advising plan that guides course selection but does not evaluate student learning."
        ]
    if "curriculum" in c:
        return [
            "A single final exam used to measure one course outcome rather than the whole program structure.",
            "An accreditation decision that evaluates quality but does not itself organize the learning sequence.",
            "A transcript record showing completed courses without describing program design.",
            "A faculty workload document that tracks teaching assignments but not student learning experiences."
        ]
    if "learning outcome" in c or "outcome" in c:
        return [
            "A list of course numbers without specifying what students should know or be able to do.",
            "A budget category used for resource allocation rather than measurable student achievement.",
            "A faculty credential summary that does not describe expected student performance.",
            "A course schedule that states when classes meet but not what competencies students demonstrate."
        ]
    if "accreditation" in c:
        return [
            "An internal course preference survey used for scheduling rather than formal quality assurance.",
            "A student registration process used to select courses but not evaluate standards.",
            "An advising note focused on individual planning rather than external program quality review.",
            "A transcript review used to verify graduation progress rather than program-level standards."
        ]
    if "finance" in c:
        return [
            "A marketing function focused on customer segmentation and brand positioning.",
            "A leadership competency focused mainly on team influence and organizational change.",
            "An accounting process limited to recording and communicating financial information.",
            "A curriculum mapping process rather than a decision area about capital, risk, and performance."
        ]
    if "marketing" in c:
        return [
            "A finance function focused on capital, risk, and valuation decisions.",
            "An accounting process focused on financial statement preparation.",
            "A management process focused only on internal resource coordination.",
            "A capstone structure designed to integrate multiple courses."
        ]
    return []


def domain_competitive_bank(domain, question_kind, concept=""):
    """Plausible graduate-level distractors for MCQs."""
    if domain == "molecular_biology":
        bank = molecular_concept_competitive_bank(concept, question_kind)
        if bank:
            return bank
        return [
            "A related nucleic-acid process that uses a different template or produces a different product.",
            "A molecular component involved in gene expression but not the specific concept asked.",
            "A protein-level process involving amino-acid sequence rather than nucleic-acid information.",
            "A structural cellular component that does not carry sequence information in the same way."
        ]

    if domain == "business_curriculum":
        bank = business_concept_competitive_bank(concept, question_kind)
        if bank:
            return bank
        if question_kind == "definition":
            return [
                "A program-quality process related to the concept but focused on a different level of evaluation.",
                "A course-planning element that supports the curriculum but does not define the concept asked.",
                "An assessment-related tool that provides evidence but is not the same curriculum component.",
                "A policy or requirement that affects the program but does not describe the specific concept."
            ]
        return [
            "It supports program quality but does not capture the main importance of this concept.",
            "It relates to curriculum management but focuses on a different program function.",
            "It provides indirect evidence but is not the strongest reason this concept matters.",
            "It describes a related administrative purpose rather than the concept’s academic role."
        ]

    if question_kind == "definition":
        return [
            "A related concept that appears in the document but defines a different part of the argument.",
            "A supporting idea that helps interpret the topic but is not the requested term.",
            "A broader framework that includes the concept but does not define it precisely.",
            "An evidence-related detail rather than the concept itself."
        ]
    return [
        "It supports the document indirectly but is not the strongest reason the concept matters.",
        "It is related to the topic but focuses on a different section of the document.",
        "It is a plausible interpretation but does not match the specific concept asked.",
        "It describes background context rather than the concept’s primary importance."
    ]


def realistic_question_templates(domain, concept, field, topic):
    """Return professional quiz-style question wording for a concept.
    This fixes the missing helper bug and avoids generic source-note style questions.
    """
    c = clean_quiz_text(concept)
    low = c.lower()

    if domain == "molecular_biology":
        if field == "definition":
            if "reverse transcription" in low:
                return "Which process is best described as synthesis of DNA from an RNA template?"
            if "rna replication" in low:
                return "Which process is best described as synthesis of RNA from an RNA template?"
            if "central dogma" in low:
                return "Which statement best describes the central dogma of molecular biology?"
            if low == "dna" or "dna" in low:
                return "Which statement best defines DNA?"
            if low == "rna" or "rna" in low:
                return "Which statement best defines RNA?"
            if "nucleotide" in low:
                return "Which statement best defines a nucleotide?"
            if "nucleoside" in low:
                return "Which statement best defines a nucleoside?"
            return f"Which statement best defines {c}?"

        if field == "importance":
            if low == "dna" or "dna" in low:
                return "Which statement best explains the biological importance of DNA?"
            if low == "rna" or "rna" in low:
                return "Which statement best explains the biological importance of RNA?"
            if "nucleotide" in low:
                return "Why are nucleotides important in nucleic acids?"
            if "central dogma" in low:
                return "Why is the central dogma useful for understanding gene expression?"
            return f"Which statement best explains why {c} is biologically important?"

        if field == "example":
            if "dna" in low:
                return "Which example best represents DNA function?"
            if "rna" in low:
                return "Which example best represents RNA function?"
            if "nucleotide" in low:
                return "Which example best represents a nucleotide?"
            return f"Which example best represents {c}?"

    if domain == "business_curriculum":
        if field == "definition":
            return f"In curriculum or program review, which statement best defines {c}?"
        if field == "importance":
            return f"In an MBA or program review, why is {c} important?"
        if field == "example":
            return f"Which example best represents {c} in a graduate business program?"

    if field == "definition":
        return f"Which statement best defines {c}?"
    if field == "importance":
        return f"Why is {c} important for understanding {topic}?"
    if field == "example":
        return f"Which example best represents {c}?"
    return f"Which statement about {c} is most accurate?"



def rich_explanation_for_answer(question, answer, domain, concept="", section="", context=""):
    """Create a concise but useful explanation that is not identical to the detailed note."""
    q = clean_quiz_text(question)
    a = clean_quiz_text(answer)
    c = clean_quiz_text(concept or "")
    low_q = q.lower()
    low_a = a.lower()
    low_c = c.lower()

    if domain == "molecular_biology":
        if "base" in low_q and ("pair" in low_q or "pairing" in low_q):
            return "DNA base pairing is specific because purines pair with pyrimidines: adenine pairs with thymine and guanine pairs with cytosine. This complementary pairing helps DNA maintain a stable double-stranded structure and allows accurate copying."
        if "phosphodiester" in low_a or "bond" in low_q:
            return "Nucleotides are joined into nucleic acid chains by phosphodiester bonds between the sugar of one nucleotide and the phosphate of the next. This creates the sugar-phosphate backbone of DNA and RNA."
        if "nucleotide" in low_q or "nucleotide" in low_c:
            return "Nucleotides matter because they are the monomer units of DNA and RNA. Their bases carry sequence information, while the sugar-phosphate parts allow them to link into long nucleic acid polymers."
        if "nucleoside" in low_q or "nucleoside" in low_c:
            return "A nucleoside has a sugar and a nitrogenous base but lacks phosphate. Adding phosphate converts a nucleoside into a nucleotide, which can be used in nucleic acid synthesis."
        if "central dogma" in low_q or "central dogma" in low_c:
            return "The central dogma summarizes the usual flow of genetic information from DNA to RNA to protein. It is useful because it connects information storage, gene expression, and biological function."
        if "reverse transcription" in low_q or "reverse transcription" in low_c:
            return "Reverse transcription is the synthesis of DNA from an RNA template. It is an important exception to the simple DNA → RNA → protein pathway."
        if "rna replication" in low_q or "rna replication" in low_c:
            return "RNA replication means producing RNA from an RNA template. This differs from transcription, which produces RNA from DNA."
        if "translation" in low_q or "translation" in low_c:
            return "Translation uses the information in mRNA codons to build a polypeptide. Ribosomes read the mRNA and tRNAs help match codons with amino acids."
        if "transcription" in low_q or "transcription" in low_c:
            return "Transcription produces RNA from a DNA template. It is the first major step in expressing many genes."
        if low_c == "dna" or " dna" in low_q or low_q.startswith("dna"):
            return "DNA is important because it stores hereditary information in a stable sequence of bases. That stored sequence can be copied during replication and used as a template for RNA production."
        if low_c == "rna" or " rna" in low_q or low_q.startswith("rna"):
            return "RNA is important because it connects stored genetic information to cellular activity. Different RNA types can carry messages, help build proteins, or regulate gene expression."
        return "This answer is correct because it connects the molecule or process to information flow, structure, and biological function rather than treating the term as memorized vocabulary."

    if domain == "business_curriculum":
        if "capstone" in low_q or "capstone" in low_c:
            return "A capstone is important because it integrates learning from multiple parts of the program. It is usually used to show whether students can apply concepts in a realistic final project or strategic task."
        if "assessment" in low_q or "assessment" in low_c:
            return "Assessment is important because it provides evidence that students met learning outcomes. In a program review, assessment data helps identify strengths, gaps, and improvement needs."
        if "curriculum" in low_q or "curriculum" in low_c:
            return "Curriculum is more than a list of courses. It is the organized structure of learning experiences, requirements, and assessments that should align with program goals."
        if "outcome" in low_q or "outcome" in low_c:
            return "Learning outcomes are important because they define what students should be able to do. They make it possible to connect course design, assessment, and program quality."
        return "This answer is correct because it connects the concept to program quality, curriculum alignment, learning outcomes, and evidence-based improvement."

    # General / research paper
    if "method" in low_q:
        return "The correct answer identifies what the methods section contributes: how evidence was collected or analyzed. Methods should be read for design, sample/source, variables, and whether the approach supports the conclusions."
    if "result" in low_q or "data" in low_q:
        return "The correct answer identifies a data-supported finding. For graduate-level reading, focus on what was measured, what changed, the direction of the result, and how it supports the conclusion."
    if "discussion" in low_q or "interpretation" in low_q:
        return "The correct answer captures the interpretation of the evidence. The discussion should connect results to meaning, limitations, and broader implications."
    return "This answer is correct because it best matches the concept, evidence, or section purpose being tested. A strong explanation should connect the answer to the document’s main idea and not just repeat a definition."


def rich_detailed_note_for_answer(question, answer, domain, concept="", section="", context=""):
    """Create a fuller learning note, different from the short explanation."""
    q = clean_quiz_text(question)
    a = clean_quiz_text(answer)
    c = clean_quiz_text(concept or "")
    low_q = q.lower()
    low_c = c.lower()

    if domain == "molecular_biology":
        if "base" in low_q and ("pair" in low_q or "pairing" in low_q):
            return "Remember the logic: A–T pairs have two hydrogen bonds, and G–C pairs have three hydrogen bonds. Complementary pairing explains DNA replication, transcription template reading, primer binding, and many molecular biology techniques."
        if "nucleotide" in low_q or "nucleotide" in low_c:
            return "Graduate-level point: do not define nucleotides only as building blocks. Explain that nucleotide order carries information, phosphate groups allow backbone formation, and nucleotide chemistry also matters in energy transfer and signaling."
        if "nucleoside" in low_q or "nucleoside" in low_c:
            return "Graduate-level point: the phosphate difference is not trivial. Phosphorylation changes a nucleoside into a nucleotide and allows participation in polymerization, energy transfer, or signaling reactions."
        if "central dogma" in low_q or "central dogma" in low_c:
            return "Graduate-level point: the central dogma is a framework, not the whole story. Regulation can occur at transcription, RNA processing, translation, RNA stability, protein modification, and degradation."
        if "reverse transcription" in low_q or "reverse transcription" in low_c:
            return "Graduate-level point: reverse transcription shows that genetic information can flow from RNA back to DNA in some systems. This matters for retroviruses, cDNA synthesis, and interpreting exceptions to simple information-flow diagrams."
        if "rna replication" in low_q or "rna replication" in low_c:
            return "Graduate-level point: distinguish RNA replication from transcription and reverse transcription by checking both template and product. RNA replication uses RNA as template and produces RNA."
        if "translation" in low_q or "translation" in low_c:
            return "Graduate-level point: translation involves codon recognition, tRNA charging, ribosome movement, peptide-bond formation, and termination. It converts nucleotide information into amino-acid sequence."
        if "transcription" in low_q or "transcription" in low_c:
            return "Graduate-level point: transcription depends on template strand reading, promoter recognition, RNA polymerase activity, and regulation. It produces RNA, not protein directly."
        if low_c == "dna" or " dna" in low_q or low_q.startswith("dna"):
            return "Graduate-level point: DNA function comes from both chemistry and organization. Deoxyribose supports stability, base sequence stores information, complementary strands allow copying, and chromatin/genome organization affects gene expression."
        if low_c == "rna" or " rna" in low_q or low_q.startswith("rna"):
            return "Graduate-level point: RNA is not just a temporary copy. mRNA carries coding information, tRNA decodes codons, rRNA contributes to ribosome function, and regulatory RNAs can control expression."
        return "Graduate-level point: identify the molecule, state its structure or template/product relationship, then connect it to information flow and biological outcome."

    if domain == "business_curriculum":
        if "capstone" in low_q or "capstone" in low_c:
            return "Graduate-level point: a capstone should not simply be another course. It should demonstrate integration, application, assessment of outcomes, and readiness for professional decision-making."
        if "assessment" in low_q or "assessment" in low_c:
            return "Graduate-level point: assessment is stronger when tied to measurable outcomes and real student work. Good program review uses assessment evidence to justify curriculum changes."
        if "curriculum" in low_q or "curriculum" in low_c:
            return "Graduate-level point: curriculum quality depends on coherence. Look for alignment among mission, required courses, electives, learning outcomes, sequencing, assessment, and improvement plans."
        if "outcome" in low_q or "outcome" in low_c:
            return "Graduate-level point: outcomes should be measurable, assessable, and mapped to courses. Vague outcomes make it hard to prove student learning or improve the program."
        return "Graduate-level point: for business/program review questions, connect the answer to alignment, evidence, learning outcomes, stakeholder needs, and continuous improvement."

    # General / research
    if "method" in low_q:
        return "Graduate-level point: evaluate whether the method actually tests the question. Check sample/source, controls, variables, measurement approach, and whether the design can support the claim."
    if "result" in low_q or "data" in low_q:
        return "Graduate-level point: do not only state the result. Explain what was compared, what pattern was observed, whether the result supports the hypothesis, and what limitation should be considered."
    if "discussion" in low_q or "interpretation" in low_q:
        return "Graduate-level point: the discussion should not simply repeat results. It should explain meaning, connect to previous knowledge, acknowledge limitations, and suggest implications or future work."
    return "Graduate-level point: answer by combining definition, evidence, and interpretation. A strong answer explains why the correct option is best and why the other options are less precise."


def reject_unprofessional_quiz_item(q):
    text = (q.get("question", "") + " " + " ".join(q.get("options", []))).lower()
    banned_questions = [
        "main purpose of the whole-file overview",
        "main purpose of the key concepts",
        "main purpose of the evidence / details",
        "main purpose of the take-home message",
        "when evaluating the whole-file overview",
        "when evaluating the key concepts",
        "when evaluating the evidence / details",
        "when evaluating the take-home message",
    ]
    if any(b in text for b in banned_questions):
        return True
    if re.search(r"which (statement |example )?(best )?(defines|represents) slide\b", q.get("question", "").lower()):
        return True
    # Avoid extremely long raw PDF sentence dump options.
    if any(len(o) > 360 for o in q.get("options", [])):
        return True
    if any("references" in o.lower() or "creative commons" in o.lower() or "copyright" in o.lower() for o in q.get("options", [])):
        return True
    return False


def build_quiz_core(handout, target=60):
    """Build professional, varied, realistic quiz questions.
    Avoids generic concept questions and avoids source-note-recognition questions.
    """
    qs = []
    domain = handout["domain"]
    topic = clean_quiz_text(handout["topic"])

    if domain == "molecular_biology":
        qs.extend(molecular_quiz_bank(handout))
    elif domain == "business_curriculum":
        qs.extend(business_quiz_bank(handout))

    concept_rows = clean_concept_rows_for_quiz(handout)
    section_rows = handout.get("paper_summary", {}).get("Section-by-section summary", [])
    data_statements = [clean_quiz_text(x) for x in handout.get("paper_summary", {}).get("Important data statements", [])]
    figure_rows = handout.get("paper_summary", {}).get("Figure summaries", [])
    table_rows = handout.get("paper_summary", {}).get("Table summaries", [])
    sources = handout.get("sources", [])

    section_summaries = [clean_quiz_text(r.get("Professional summary", "")) for r in section_rows if r.get("Professional summary")]
    focus_points = [clean_quiz_text(r.get("What to focus on", "")) for r in section_rows if r.get("What to focus on")]
    source_abstract_points = []
    for s in sources:
        source_abstract_points.extend(split_sentences(s.get("abstract", ""))[:2])

    # Concept questions only for meaningful specific concepts.
    for row in concept_rows:
        concept = clean_quiz_text(row.get("Concept", "Concept"))
        meaning = clean_quiz_text(row.get("Precise meaning", ""))
        why = clean_quiz_text(row.get("Why important", ""))
        example = clean_quiz_text(row.get("Example", ""))

        if meaning and len(qs) < target:
            add_manual_quiz(
                qs,
                realistic_question_templates(domain, concept, "definition", topic),
                [meaning] + domain_competitive_bank(domain, "definition", concept=concept),
                meaning,
                f"The answer defines {concept}.",
                f"This tests precise understanding of {concept}.",
                "Medium",
                domain,
                concept
            )
        if why and len(qs) < target:
            add_manual_quiz(
                qs,
                realistic_question_templates(domain, concept, "importance", topic),
                [why] + domain_competitive_bank(domain, "importance", concept=concept),
                why,
                f"The answer explains why {concept} matters.",
                f"This tests conceptual importance, not simple word recognition.",
                "Hard",
                domain,
                concept
            )
        if example and len(qs) < target:
            add_manual_quiz(
                qs,
                realistic_question_templates(domain, concept, "example", topic),
                [example] + domain_competitive_bank(domain, "example", concept=concept),
                example,
                f"The answer is the best example of {concept}.",
                "This tests application of the concept.",
                "Medium"
            )

    # Section-purpose questions for generated sections are intentionally disabled.
    # They produced unnatural items such as "What is the main purpose of the Overview section?"
    # Research papers use the dedicated research quiz engine instead.

    # Data questions: use only substantive statements.
    for ds in data_statements[:8]:
        if len(ds) < 60:
            continue
        add_manual_quiz(
            qs,
            "Which statement best represents an important evidence-based point?",
            [ds] + data_statements[:6] + section_summaries[:4],
            ds,
            "The answer is an important extracted evidence/data statement.",
            "Use this to remember important results, evidence, or numerical findings.",
            "Hard"
        )

    # Figure/table questions.
    figure_captions = [clean_quiz_text(r.get("Detected caption / description", "")) for r in figure_rows if r.get("Detected caption / description")]
    table_captions = [clean_quiz_text(r.get("Detected caption / description", "")) for r in table_rows if r.get("Detected caption / description")]

    for row in figure_rows[:6]:
        item = clean_quiz_text(row.get("Item", "Figure"))
        caption = clean_quiz_text(row.get("Detected caption / description", ""))
        if caption and len(caption) > 40:
            add_manual_quiz(
                qs,
                f"What is the main information shown in {item}?",
                [caption] + figure_captions + table_captions + section_summaries[:4],
                caption,
                f"The answer matches the detected description for {item}.",
                "Use figures to connect visual evidence with the main conclusion.",
                "Hard"
            )

    for row in table_rows[:6]:
        item = clean_quiz_text(row.get("Item", "Table"))
        caption = clean_quiz_text(row.get("Detected caption / description", ""))
        if caption and len(caption) > 40:
            add_manual_quiz(
                qs,
                f"What is the main information shown in {item}?",
                [caption] + table_captions + figure_captions + section_summaries[:4],
                caption,
                f"The answer matches the detected description for {item}.",
                "Use tables to compare variables, values, or categories.",
                "Hard"
            )

    # Questions/prompts found in the document.
    qa_answers = [clean_quiz_text(x.get("Answer based on file", "")) for x in handout.get("document_questions", []) if x.get("Answer based on file")]
    for qa in handout.get("document_questions", [])[:8]:
        qtext = clean_quiz_text(qa.get("Question / prompt from file", ""))
        answer = clean_quiz_text(qa.get("Answer based on file", ""))
        if qtext and answer and len(answer) > 60:
            add_manual_quiz(
                qs,
                f"What is the best answer to this prompt: {qtext}",
                [answer] + qa_answers + section_summaries[:4],
                answer,
                "The answer is generated from the prompt and supporting document evidence.",
                clean_quiz_text(qa.get("How to write it for class", "")),
                "Hard"
            )

    # Source-inspired synthesis, not source-note recognition.
    for s in sources[:8]:
        abstract = clean_quiz_text(s.get("abstract", ""))
        sents = split_sentences(abstract)
        if len(sents) >= 2 and len(qs) < target:
            correct = sents[0]
            add_manual_quiz(
                qs,
                f"Which statement best reflects the broader academic context of {topic}?",
                [correct] + sents[1:4] + section_summaries[:3],
                correct,
                "This item uses optional academic-source context related to the topic.",
                "Academic-source questions add outside context without asking author/date trivia.",
                "Hard"
            )

    if domain != "molecular_biology":
        qs = [
            q for q in qs
            if not contains_molecular_leak(q.get("question", "") + " " + " ".join(q.get("options", [])) + " " + q.get("answer", ""))
        ]

    # Final cleanup: remove generic bad questions.
    cleaned = []
    seen = set()
    for q in qs:
        q["question"] = clean_quiz_text(q["question"])
        q["answer"] = trim_option(q["answer"])
        q["options"] = [trim_option(o) for o in q["options"]]
        q["explanation"] = clean_quiz_text(q["explanation"])
        q["deep"] = clean_quiz_text(q["deep"])

        if option_quality_bad(q["question"] + " " + " ".join(q["options"])):
            continue
        if reject_unprofessional_quiz_item(q):
            continue
        if any(g in q["question"].lower() for g in ["source-first note", "molecule is biologically important", "molecular is biologically important"]):
            continue
        key = re.sub(r"\W+", "", q["question"].lower())[:180]
        if key not in seen and len(set(q["options"])) == 4 and q["answer"] in q["options"]:
            seen.add(key)
            q.setdefault("source_basis", "File-derived / academic-background study question")
            cleaned.append(q)

    return cleaned[:target]


def build_quiz(handout, target=60):
    """Final quiz router.
    PPT decks use lecture-style concept/mechanism/application questions.
    Research papers use abstract→intro→methods→results→figures/tables→conclusion questions.
    Generic documents use the normal concept-based engine.
    """
    if handout.get("input_type") == "pptx_deck":
        dq = build_ppt_deck_quiz(handout, target)
        if dq:
            return dq[:target]

    ps = handout.get("paper_summary", {})
    rows = ps.get("Section-by-section summary", [])
    research_like = handout.get("domain") == "research_paper" or any(r.get("Section") == "Key results / data" for r in rows)
    if research_like:
        rq = build_research_file_first_quiz(handout, target)
        if rq:
            return rq[:target]
    return build_quiz_core(handout, target)

def build_flashcards(handout):
    cards = []
    for row in handout.get("concept_table", []):
        cards.append({
            "front": row["Concept"],
            "back": f"Meaning: {row.get('Precise meaning','')}\nWhy it matters: {row.get('Why important','')}\nExample: {row.get('Example','')}\nMistake to avoid: {row.get('Common mistake','')}"
        })
    for d in handout.get("detailed", []):
        term = d["title"].split(". ", 1)[-1]
        cards.append({"front": f"{term}: meaning", "back": d["meaning"]})
        cards.append({"front": f"{term}: exam use", "back": d["exam"]})
    if handout["domain"] != "molecular_biology":
        cards = [c for c in cards if not contains_molecular_leak(c["front"] + " " + c["back"])]
    seen, final = set(), []
    for c in cards:
        if c["front"].lower() not in seen:
            seen.add(c["front"].lower())
            final.append(c)
    return final[:80]

# =========================================================
# EXPORTS
# =========================================================
def quiz_txt(quiz):
    lines = ["GRADUATE-LEVEL QUIZ BANK", "="*26]
    for i, q in enumerate(quiz, 1):
        lines += ["", f"{i}. [{q['difficulty']}] {q['question']}"]
        for j, opt in enumerate(q["options"], 1):
            lines.append(f"   {j}) {opt}")
        lines.append(f"Answer: {q['answer']}")
        lines.append(f"Explanation: {q['explanation']}")
        lines.append(f"Detailed learning note: {q['deep']}")
    return "\n".join(lines)

def flashcards_txt(cards):
    lines = ["FLASHCARDS", "="*10]
    for i, c in enumerate(cards, 1):
        lines += ["", f"Card {i}", f"Front: {c['front']}", f"Back: {c['back']}"]
    return "\n".join(lines)

def quiz_csv(quiz):
    out = StringIO()
    writer = csv.DictWriter(out, fieldnames=["number","difficulty","question","options","answer","explanation","deep"])
    writer.writeheader()
    for i, q in enumerate(quiz, 1):
        writer.writerow({"number": i, "difficulty": q["difficulty"], "question": q["question"], "options": " | ".join(q["options"]), "answer": q["answer"], "explanation": q["explanation"], "deep": q["deep"]})
    return out.getvalue()

def flashcards_csv(cards):
    out = StringIO()
    writer = csv.DictWriter(out, fieldnames=["number","front","back"])
    writer.writeheader()
    for i, c in enumerate(cards, 1):
        writer.writerow({"number": i, "front": c["front"], "back": c["back"]})
    return out.getvalue()

def export_docx(handout, quiz, cards):
    """Export a clean, readable DOCX study note instead of raw text dump."""
    doc = Document()

    # Page margins
    for sec in doc.sections:
        sec.top_margin = Inches(0.7)
        sec.bottom_margin = Inches(0.7)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)

    # Basic styles
    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(10.5)
    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        styles[style_name].font.name = "Calibri"
        styles[style_name].font.color.rgb = RGBColor(31, 58, 138)

    def add_title(text):
        p = doc.add_heading(text, 0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return p

    def add_para(text, style=None):
        text = repair_pdf_spacing(re.sub(r"\s+", " ", str(text)).strip())
        if not text:
            return None
        p = doc.add_paragraph(style=style)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.08
        p.add_run(text)
        return p

    def add_bold_label(label, text):
        text = repair_pdf_spacing(re.sub(r"\s+", " ", str(text)).strip())
        if not text:
            return
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(label + ": ")
        r.bold = True
        r.font.color.rgb = RGBColor(31, 58, 138)
        p.add_run(text)

    def add_sentence_paragraphs(text, max_sentences=4):
        sents = split_sentences(str(text))
        if not sents:
            add_para(text)
            return
        for i in range(0, len(sents), max_sentences):
            add_para(" ".join(sents[i:i+max_sentences]))

    def add_small_table(rows, headers=None):
        if not rows:
            return
        table = doc.add_table(rows=1 if headers else 0, cols=len(headers or rows[0]))
        table.style = "Table Grid"
        if headers:
            hdr = table.rows[0].cells
            for j, h in enumerate(headers):
                hdr[j].text = str(h)
                for paragraph in hdr[j].paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
        for row in rows:
            cells = table.add_row().cells
            for j, val in enumerate(row):
                cells[j].text = repair_pdf_spacing(str(val))
        doc.add_paragraph()

    topic = handout.get("topic", "Study Pack")
    add_title(topic)
    meta_rows = [
        ["Domain", handout.get("domain", "")],
        ["Quiz questions", str(len(quiz))],
        ["Flashcards", str(len(cards))],
        ["Study note type", "Professional graduate study notes"],
    ]
    add_small_table(meta_rows, headers=["Item", "Value"])

    # Source and legitimacy
    doc.add_heading("Source and Legitimacy Check", level=1)
    for k, v in handout.get("legitimacy", {}).items():
        add_bold_label(k, v)

    # Professional summary
    doc.add_heading("Professional Summary", level=1)
    ps = handout.get("paper_summary", {})
    add_sentence_paragraphs(ps.get("Professional summary", ""), max_sentences=4)

    if ps.get("Complete coverage summary"):
        doc.add_heading("Complete Document Coverage Summary", level=2)
        add_sentence_paragraphs(ps.get("Complete coverage summary", ""), max_sentences=4)

    if ps.get("Section-by-section summary"):
        doc.add_heading("Section-by-Section Notes", level=1)
        for row in ps.get("Section-by-section summary", []):
            doc.add_heading(row.get("Section", "Section"), level=2)
            add_bold_label("Summary", row.get("Professional summary", ""))
            add_bold_label("What to focus on", row.get("What to focus on", ""))

    # Figure/table summaries
    figs = ps.get("Figure summaries", [])
    tbls = ps.get("Table summaries", [])
    if figs:
        doc.add_heading("Figures / Plots / Diagrams", level=1)
        for r in figs:
            doc.add_heading(r.get("Item", "Figure"), level=2)
            add_bold_label("Detected description", r.get("Detected caption / description", ""))
            add_bold_label("Professional interpretation", r.get("Professional interpretation", ""))
    if tbls:
        doc.add_heading("Tables / Data Summaries", level=1)
        for r in tbls:
            doc.add_heading(r.get("Item", "Table"), level=2)
            add_bold_label("Detected description", r.get("Detected caption / description", ""))
            add_bold_label("Professional interpretation", r.get("Professional interpretation", ""))

    # Important points
    if handout.get("source_first_notes"):
        doc.add_heading("Source-First Important Notes", level=1)
        for s in handout.get("source_first_notes", []):
            add_para(s, style="List Bullet")

    # Detailed notes
    if handout.get("detailed"):
        doc.add_heading("Deep Notes", level=1)
        for d in handout.get("detailed", []):
            doc.add_heading(d.get("title", "Deep note"), level=2)
            fields = [
                ("Source connection", d.get("source_connection", "")),
                ("Clear meaning", d.get("meaning", "")),
                ("Why it matters", d.get("why", "")),
                ("Mechanism / context", d.get("mechanism", "")),
                ("Graduate interpretation", d.get("interpretation", "")),
                ("Example / use", d.get("example", "")),
                ("Exam-ready use", d.get("exam", "")),
                ("Common mistake", d.get("mistake", "")),
            ]
            for label, val in fields:
                add_bold_label(label, val)

    # Questions from file
    if handout.get("document_questions"):
        doc.add_heading("Questions Found in the File", level=1)
        for i, qa in enumerate(handout.get("document_questions", []), 1):
            doc.add_heading(f"Question {i}", level=2)
            add_bold_label("Prompt", qa.get("Question / prompt from file", ""))
            add_bold_label("Answer based on file", qa.get("Answer based on file", ""))
            add_bold_label("How to write it for class", qa.get("How to write it for class", ""))
            for e in qa.get("Evidence used", []):
                add_para(e, style="List Bullet")

    # Quiz bank
    doc.add_heading("Quiz Bank", level=1)
    letters = ["A", "B", "C", "D"]
    for i, q in enumerate(quiz, 1):
        doc.add_heading(f"Question {i} [{q.get('difficulty','')}]", level=2)
        add_para(q.get("question", ""))
        for j, opt in enumerate(q.get("options", [])):
            add_para(f"{letters[j]}. {opt}", style="List Bullet")
        add_bold_label("Correct answer", q.get("answer", ""))
        add_bold_label("Explanation", q.get("explanation", ""))
        add_bold_label("Detailed note", q.get("deep", ""))

    # Flashcards as table, manageable chunks
    if cards:
        doc.add_heading("Flashcards", level=1)
        table = doc.add_table(rows=1, cols=3)
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        hdr[0].text = "#"
        hdr[1].text = "Front"
        hdr[2].text = "Back"
        for j in range(3):
            for p in hdr[j].paragraphs:
                for r in p.runs:
                    r.bold = True
        for i, c in enumerate(cards, 1):
            row = table.add_row().cells
            row[0].text = str(i)
            row[1].text = repair_pdf_spacing(c.get("front", ""))
            row[2].text = repair_pdf_spacing(c.get("back", ""))

    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio



def build_zip(handout, quiz, cards):
    bio = BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("source_legitimacy_check.json", json.dumps(handout.get("legitimacy", {}), indent=2))
        z.writestr("study_notes.txt", handout["copy_notes"])
        z.writestr("questions_found_in_file.json", json.dumps(handout.get("document_questions", []), indent=2))
        z.writestr("quiz_bank.txt", quiz_txt(quiz))
        z.writestr("quiz_bank.csv", quiz_csv(quiz))
        z.writestr("quiz_bank.json", json.dumps(quiz, indent=2))
        z.writestr("flashcards.txt", flashcards_txt(cards))
        z.writestr("flashcards.csv", flashcards_csv(cards))
        z.writestr("diagram.txt", handout["diagram"])
        z.writestr("tables.json", json.dumps({
            "concept_table": handout["concept_table"],
            "comparison_table": handout["comparison_table"],
            "advanced_table": handout["advanced_table"],
            "misconception_table": handout["misconception_table"],
            "exam_table": handout["exam_table"],
        }, indent=2))
        z.writestr("complete_study_pack.docx", export_docx(handout, quiz, cards).getvalue())
    bio.seek(0)
    return bio

# =========================================================
# PACK BUILDER
# =========================================================
def build_pack(active_files, topic_input, use_sources, n_sources, quiz_target, difficulty_focus):
    text, names = extract_files(active_files)
    topic = infer_topic(text, topic_input, names)
    domain = classify_domain(topic, text)
    sources = search_sources(topic, n_sources) if use_sources else []
    handout = build_handout(topic, text, sources, names)
    quiz = build_quiz(handout, quiz_target)
    if difficulty_focus == "Mostly Hard":
        quiz = sorted(quiz, key=lambda q: 0 if q["difficulty"] == "Hard" else 1)
    cards = build_flashcards(handout)
    sig = settings_signature(active_files, topic_input, use_sources, n_sources, quiz_target, difficulty_focus)
    return {
        "handout": handout,
        "quiz": quiz,
        "cards": cards,
        "names": names,
        "text": text,
        "signature": sig,
        "upload_id": upload_identity(active_files),
        "generation_id": uuid.uuid4().hex[:10],
        "built_at": time.time(),
    }

def tab_notice(pack):
    st.caption(f"This section was generated from: file | Domain: {pack['handout'].get('domain','general')} | Pack ID: {pack.get('generation_id','')}")

def public_file_label(count=1):
    return "file" if count == 1 else "files"

def deep_note_html(d, domain):
    title = html.escape(d.get("title", "Deep note"))
    source = html.escape(d.get("source_connection", ""))
    meaning = html.escape(d.get("meaning", ""))
    why = html.escape(d.get("why", ""))
    mechanism = html.escape(d.get("mechanism", ""))
    interpretation = html.escape(d.get("interpretation", ""))
    example = html.escape(d.get("example", ""))
    exam = html.escape(d.get("exam", ""))
    mistake = html.escape(d.get("mistake", ""))

    if domain == "business_curriculum":
        formula = "Define the concept → connect it to curriculum/program review → identify evidence → explain improvement or implication."
        professor = "A professor will expect you to connect this idea to program quality, curriculum alignment, student outcomes, and evidence-based improvement."
    elif domain == "molecular_biology":
        formula = "Define the concept → describe structure/process → explain mechanism → connect to biological function."
        professor = "A professor will expect you to connect vocabulary to molecular mechanism, evidence, and biological meaning."
    else:
        formula = "Define the concept → explain why it matters → connect to evidence → give interpretation and limitation."
        professor = "A professor will expect you to move beyond definition and explain how this idea supports the document’s main argument."

    return f"""
    <div class="deep-note-card">
      <h3>{title}</h3>
      <div class="deep-grid">
        <div class="deep-box blue"><b>1. Source connection</b><br>{source}</div>
        <div class="deep-box green"><b>2. Clear meaning</b><br>{meaning}</div>
        <div class="deep-box orange"><b>3. Why it matters</b><br>{why}</div>
        <div class="deep-box purple"><b>4. Mechanism / context</b><br>{mechanism}</div>
        <div class="deep-box blue"><b>5. Graduate interpretation</b><br>{interpretation}</div>
        <div class="deep-box green"><b>6. Example or use</b><br>{example}</div>
        <div class="deep-box orange"><b>7. Exam-ready use</b><br>{exam}</div>
        <div class="deep-box red"><b>8. Common mistake to avoid</b><br>{mistake}</div>
      </div>
      <div class="answer-formula"><b>Answer formula:</b> {html.escape(formula)}<br><br><b>What professor wants:</b> {html.escape(professor)}</div>
    </div>
    """



def keep_quiz_section():
    st.session_state.active_section = "📝 Quiz"


# =========================================================
# UI
# =========================================================
st.markdown("""
<div class="hero">
  <div class="hero-content">
    <div class="hero-icon">🎓</div>
    <div>
      <h1>StudyForge Graduate AI</h1>
      <p>Turn one PDF, DOCX, PPTX, or text file into professional summaries, deep notes, realistic quizzes, flashcards, tables, and polished downloads.</p>
      <div class="hero-badges">
        <span class="hero-badge">📄 File-first learning</span>
        <span class="hero-badge">🧠 Graduate-level notes</span>
        <span class="hero-badge">🎯 Professional quiz bank</span>
        <span class="hero-badge">⬇️ Export-ready pack</span>
      </div>
    </div>
  </div>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.header("Create Study Pack")
    uploaded_file = st.file_uploader("Upload one PDF/DOCX/PPTX/TXT", type=["pdf", "docx", "pptx", "txt", "md"], accept_multiple_files=False)
    files = [uploaded_file] if uploaded_file is not None else []
    file_mode = "Single file"
    active_files = files
    if uploaded_file is not None:
        st.caption("Active file used by app: file")
    topic_input = st.text_input("Optional topic", placeholder="Leave blank to auto-detect")
    use_sources = st.checkbox("Use free academic sources after file (OpenAlex)", value=True)
    n_sources = st.slider("Academic sources", 5, 18, 8)
    quiz_target = st.slider("Quiz target", 30, 70, 60)
    difficulty_focus = st.selectbox("Quiz difficulty focus", ["Medium + Hard", "Mostly Hard"], index=0)
    auto_update = st.checkbox("Auto-update when active file changes", value=True)
    build = st.button("Generate / Force Rebuild", type="primary", use_container_width=True)
    st.caption("V11.2 PPT domain fixed: no old molecular biology leakage into non-molecular documents.")

current_signature = settings_signature(active_files, topic_input, use_sources, n_sources, quiz_target, difficulty_focus)

if "pack" not in st.session_state:
    st.session_state.pack = None
if "active_signature" not in st.session_state:
    st.session_state.active_signature = None

signature_changed = st.session_state.active_signature != current_signature
should_build = build or (auto_update and bool(active_files) and (st.session_state.pack is None or signature_changed))

if should_build:
    if not active_files and not topic_input.strip():
        st.error("Upload a file or enter a topic.")
    else:
        with st.spinner("Building clean study pack from the active file..."):
            clear_old_widgets()
            pack = build_pack(active_files, topic_input, use_sources, n_sources, quiz_target, difficulty_focus)
            st.session_state.pack = pack
            st.session_state.active_signature = pack["signature"]
        st.success("Built all sections from the active file.")

if not active_files and not topic_input.strip():
    st.session_state.pack = None
    st.session_state.active_signature = None

if st.session_state.pack is None:
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown('<div class="study-card summary-card"><h3>One Active File</h3><p>Newest uploaded file is used by default.</p></div>', unsafe_allow_html=True)
    with c2:
        st.markdown('<div class="study-card why-card"><h3>Domain-Safe Quiz</h3><p>MBA documents cannot produce DNA/RNA questions.</p></div>', unsafe_allow_html=True)
    with c3:
        st.markdown('<div class="study-card purple-card"><h3>Clean Core</h3><p>Notes, tables, quiz, and flashcards share one pack.</p></div>', unsafe_allow_html=True)
    st.info("Upload a file in the sidebar. The app will build automatically when auto-update is checked.")
    st.stop()

pack = st.session_state.pack
if pack["signature"] != current_signature:
    st.warning("Active file/settings changed. Rebuilding now...")
    st.session_state.pack = build_pack(active_files, topic_input, use_sources, n_sources, quiz_target, difficulty_focus)
    st.session_state.active_signature = st.session_state.pack["signature"]
    st.rerun()

handout = pack["handout"]
quiz = pack["quiz"]
cards = pack["cards"]

st.subheader(handout["topic"])
st.caption("Active file used to build this pack: file")
st.caption(f"Domain: {handout['domain']} | Upload mode: single file | Pack ID: {pack['generation_id']} | Signature: {pack['signature']}")

m1, m2, m3, m4, m5 = st.columns(5)
m1.metric("Files", len(pack["names"]))
m2.metric("Text length", len(pack["text"]))
m3.metric("Sources", len(handout["sources"]))
m4.metric("Quiz questions", len(quiz))
m5.metric("Flashcards", len(cards))
st.caption(f"Questions/prompts found in file: {len(handout.get('document_questions', []))}")

with st.expander("✅ Source and legitimacy check", expanded=False):
    st.write("This app is designed to prioritize the uploaded file first. It does not intentionally invent author/date/name trivia.")
    for k, v in handout.get("legitimacy", {}).items():
        st.markdown(f"**{k}:** {v}")
    st.info("Use this as a graduate study assistant. For official submission, always verify exact quotations, data values, figure labels, and table values against the original PDF.")


leaks = []
if handout.get("input_type") != "pptx_deck" and handout["domain"] != "molecular_biology":
    leaks = [q for q in quiz if contains_molecular_leak(q["question"] + " " + " ".join(q["options"]))]
if leaks:
    st.error("Leak check failed: molecular terms were found in a non-molecular document. Force rebuild or report this file.")
else:
    st.success("Content check passed: quiz/flashcards match the active document type.")

st.markdown("""
<div class="section-ribbon">
<h3>Advanced Student Study Flow</h3>
<p>Professional Summary → Source-First Notes → Deep Notes → Tables → Visuals → Memory → Quiz → Flashcards → Download.</p>
</div>
""", unsafe_allow_html=True)

section_options = ["📄 Professional Summary", "📌 Source-First", "📖 Notes", "📚 Deep Notes", "🎯 Goals", "📊 Tables", "🧩 Visuals", "🧠 Memory", "📝 Quiz", "🎴 Flashcards", "📋 Download", "🔎 Sources"]
active_section = st.radio("Study sections", section_options, horizontal=True, key="active_section", label_visibility="visible")

if active_section == "📄 Professional Summary":
    tab_notice(pack)
    ps = handout["paper_summary"]
    st.markdown(f'<div class="study-card summary-card"><b>Overall summary:</b><br>{html.escape(ps["Professional summary"])}</div>', unsafe_allow_html=True)
    if ps.get("Complete coverage summary"):
        st.markdown(
            f'<div class="pro-summary-panel"><h4>Complete Document Coverage Summary</h4>{html.escape(ps["Complete coverage summary"])}</div>',
            unsafe_allow_html=True
        )

    if ps.get("Section-by-section summary"):
        st.markdown("### Section-by-Section Professional Summary")
        for row in ps["Section-by-section summary"]:
            st.markdown(
                f'<div class="section-summary-card"><h4>{html.escape(row.get("Section","Section"))}</h4>'
                f'<b>Summary:</b> {html.escape(row.get("Professional summary",""))}<br><br>'
                f'<b>What to focus on:</b> {html.escape(row.get("What to focus on",""))}</div>',
                unsafe_allow_html=True
            )

    c1, c2 = st.columns(2)
    with c1:
        for section in ["Background / Rationale", "Main objective / central question", "Methods / Approach"]:
            st.markdown(f"#### {section}")
            for x in ps.get(section, []):
                st.markdown(f'<div class="study-card neutral-card">{html.escape(x)}</div>', unsafe_allow_html=True)
    with c2:
        for section in ["Key results / data", "Interpretation / Take-home message", "Limitations / What to check"]:
            st.markdown(f"#### {section}")
            for x in ps.get(section, []):
                st.markdown(f'<div class="study-card important-card">{html.escape(x)}</div>', unsafe_allow_html=True)
    st.markdown("### Figures / Images Summary")
    st.dataframe(ps["Figure summaries"], use_container_width=True, hide_index=True)
    st.markdown("### Tables / Data Summary")
    st.dataframe(ps["Table summaries"], use_container_width=True, hide_index=True)
    if ps["Important data statements"]:
        st.markdown("### Important Data Statements")
        st.dataframe([{"Data statement": x} for x in ps["Important data statements"]], use_container_width=True, hide_index=True)

elif active_section == "📌 Source-First":
    tab_notice(pack)
    st.markdown("### Source-First Notes From Active File")
    for s in handout["source_first_notes"]:
        st.markdown(f'<div class="study-card neutral-card">📄 {html.escape(s)}</div>', unsafe_allow_html=True)

elif active_section == "📖 Notes":
    tab_notice(pack)
    st.markdown('<h2 class="note-title">Executive Summary</h2>', unsafe_allow_html=True)
    for s in handout["summary"]:
        st.markdown(f'<div class="study-card summary-card">✅ {html.escape(s)}</div>', unsafe_allow_html=True)
    st.markdown('<h2 class="note-title">Important Points</h2>', unsafe_allow_html=True)
    for s in handout["important"]:
        st.markdown(f'<div class="study-card important-card">⭐ {html.escape(s)}</div>', unsafe_allow_html=True)
    st.markdown('<h2 class="note-title">Key Terms</h2>', unsafe_allow_html=True)
    st.markdown(" ".join([f'<span class="term-badge">{html.escape(t["term"])}</span>' for t in handout["terms"]]), unsafe_allow_html=True)

elif active_section == "📚 Deep Notes":
    tab_notice(pack)
    st.markdown("### Polished Deep Notes")
    st.info("Each deep note is organized as: source connection → meaning → importance → mechanism/context → interpretation → example → exam use → common mistake.")
    search = st.text_input("Search detailed notes", key=f"note_search_v7_{pack['signature']}_{pack['generation_id']}")
    shown = 0
    for d in handout["detailed"]:
        blob = " ".join(str(v) for v in d.values()).lower()
        if search and search.lower() not in blob:
            continue
        shown += 1
        st.markdown(deep_note_html(d, handout["domain"]), unsafe_allow_html=True)
    if shown == 0:
        st.warning("No deep notes matched your search.")

    st.markdown("### Questions Found in the File")
    doc_questions = handout.get("document_questions", [])
    if doc_questions:
        st.info("These questions/prompts were detected from the file and answered using the file content first, with optional academic-source support when enabled.")
        for i, qa in enumerate(doc_questions, 1):
            evidence_html = "".join([f"<li>{html.escape(e)}</li>" for e in qa.get("Evidence used", [])])
            st.markdown(
                f'<div class="question-card"><h4>Question {i}: {html.escape(qa.get("Question / prompt from file",""))}</h4>'
                f'<div class="answer-card"><b>Answer based on file:</b><br>{html.escape(qa.get("Answer based on file",""))}</div>'
                f'<div class="evidence-card"><b>Evidence / basis:</b><ul>{evidence_html}</ul></div>'
                f'<div class="answer-formula"><b>How to write it for class:</b> {html.escape(qa.get("How to write it for class",""))}</div>'
                f'</div>',
                unsafe_allow_html=True
            )
    else:
        st.success("No explicit questions or assignment-style prompts were detected in this file.")

elif active_section == "🎯 Goals":
    tab_notice(pack)
    for g in handout["learning_goals"]:
        st.markdown(f'<div class="study-card summary-card">🎯 {html.escape(g)}</div>', unsafe_allow_html=True)

elif active_section == "📊 Tables":
    tab_notice(pack)
    for name in ["concept_table", "comparison_table", "advanced_table", "misconception_table", "exam_table", "coverage_table"]:
        st.markdown(f"### {name.replace('_',' ').title()}")
        st.dataframe(handout[name], use_container_width=True, hide_index=True)

elif active_section == "🧩 Visuals":
    tab_notice(pack)
    st.markdown(handout["visual_html"], unsafe_allow_html=True)
    st.markdown("### Text Diagram")
    st.markdown(f'<div class="diagram-box">{html.escape(handout["diagram"])}</div>', unsafe_allow_html=True)

elif active_section == "🧠 Memory":
    tab_notice(pack)
    for h in handout["memory_hooks"]:
        st.markdown(f'<div class="memory-box">🧠 {html.escape(h)}</div>', unsafe_allow_html=True)

elif active_section == "📝 Quiz":
    tab_notice(pack)
    st.markdown("### Professional Graduate-Level Quiz")
    c1, c2 = st.columns(2)
    with c1:
        difficulty = st.selectbox("Filter difficulty", ["All", "Medium", "Hard"])
    with c2:
        show_answers = st.checkbox("Show answer after choosing", value=True)
    visible = [q for q in quiz if difficulty == "All" or q["difficulty"] == difficulty]
    st.caption(f"Showing {len(visible)} of {len(quiz)} professional graduate-level quiz questions. Research-paper quizzes start simple and become harder: terminology → abstract → introduction → methods → results → figures/tables → conclusion. Correct answers are shuffled across A/B/C/D.")
    for i, q in enumerate(visible, 1):
        with st.container(border=True):
            st.markdown(f"**Question {i}. [{q['difficulty']}] {q['question']}**")
            choice = st.radio("Choose one answer", ["— Select an answer —"] + q["options"], key=f"quiz_v101_{pack['signature']}_{pack['generation_id']}_{difficulty}_{i}", on_change=keep_quiz_section)
            if choice != "— Select an answer —" and show_answers:
                if choice == q["answer"]:
                    st.success("Correct.")
                else:
                    st.error(f"Incorrect. Correct answer: {q['answer']}")
                st.markdown(
                    f'<div class="quiz-explain"><b>Explanation:</b> {html.escape(q["explanation"])}<br><br>'
                    f'<b>Detailed note:</b> {html.escape(q["deep"])}</div>',
                    unsafe_allow_html=True
                )

elif active_section == "🎴 Flashcards":
    tab_notice(pack)
    search = st.text_input("Search flashcards", key=f"card_search_v7_{pack['signature']}_{pack['generation_id']}")
    filtered = [c for c in cards if not search or search.lower() in (c["front"] + " " + c["back"]).lower()]
    st.caption(f"Showing {len(filtered)} of {len(cards)} flashcards.")
    for i, c in enumerate(filtered, 1):
        with st.expander(f"Card {i}: {c['front']}"):
            st.write(c["back"])

elif active_section == "📋 Download":
    tab_notice(pack)
    st.download_button("Download notes TXT", handout["copy_notes"], file_name="study_notes.txt", mime="text/plain")
    st.download_button("Download quiz TXT", quiz_txt(quiz), file_name="quiz_bank.txt", mime="text/plain")
    st.download_button("Download quiz CSV", quiz_csv(quiz), file_name="quiz_bank.csv", mime="text/csv")
    st.download_button("Download flashcards TXT", flashcards_txt(cards), file_name="flashcards.txt", mime="text/plain")
    st.download_button("Download flashcards CSV", flashcards_csv(cards), file_name="flashcards.csv", mime="text/csv")
    st.download_button("Download complete DOCX", export_docx(handout, quiz, cards), file_name="complete_study_pack.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    st.download_button("Download ALL ZIP", build_zip(handout, quiz, cards), file_name="complete_study_pack.zip", mime="application/zip")
    st.markdown("### Copy-Ready Preview")
    st.markdown(f'<div class="copy-box">{html.escape(handout["copy_notes"])}</div>', unsafe_allow_html=True)

elif active_section == "🔎 Sources":
    tab_notice(pack)
    if handout["sources"]:
        for s in handout["sources"]:
            with st.expander(f"{s['source']}: {s['title']} ({s['year']})"):
                st.write(s["abstract"] or "No abstract available.")
                if s.get("doi"):
                    st.caption("DOI: " + s["doi"])
                if s.get("url"):
                    st.caption("URL/ID: " + s["url"])
    else:
        st.info("No external academic sources were used.")
