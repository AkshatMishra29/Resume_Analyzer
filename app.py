import streamlit as st
import groq
import PyPDF2
import docx
import plotly.graph_objects as go
import json
import re
import os
import time
from io import BytesIO
from dotenv import load_dotenv

# ── Load environment variables ──────────────────────────────────────────────
load_dotenv()

# ── Page configuration ───────────────────────────────────────────────────────
st.set_page_config(
    page_title="Resume ATS Analyzer",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');

/* ── FONTS ── */
html, body, [class*="css"], * { font-family: 'Inter', sans-serif !important; }

/* ── HIDE STREAMLIT TOP HEADER / WHITE BAR ── */
#MainMenu { visibility: hidden; }
[data-testid="stHeader"] { display: none !important; }
[data-testid="stDecoration"] { display: none !important; }
[data-testid="stToolbar"] { display: none !important; }
footer { display: none !important; }

/* ── APP BACKGROUND ── */
.stApp,
[data-testid="stAppViewContainer"],
[data-testid="stAppViewBlockContainer"],
[data-testid="block-container"],
[data-testid="stMain"],
[data-testid="stMainBlockContainer"],
.main, .main .block-container {
    background: linear-gradient(135deg, #0f0f1a 0%, #1a1a2e 50%, #0f0f1a 100%) !important;
}

/* ── SIDEBAR ── */
[data-testid="stSidebar"],
[data-testid="stSidebarContent"],
section[data-testid="stSidebar"] > div {
    background-color: #0d0d1f !important;
    border-right: 1px solid rgba(255,255,255,0.07) !important;
}

/* ── COLUMNS / GENERIC CONTAINERS ── */
[data-testid="stColumn"],
[data-testid="stHorizontalBlock"],
.element-container,
[data-testid="element-container"],
[data-testid="stVerticalBlock"] {
    background: transparent !important;
}

/* ── FILE UPLOADER — target every layer ── */
[data-testid="stFileUploader"] section,
[data-testid="stFileUploader"] section > input + div,
[data-testid="stFileDropzone"],
div[data-testid="stFileDropzone"] {
    background-color: #111128 !important;
    border: 1.5px dashed rgba(102,126,234,0.45) !important;
    border-radius: 12px !important;
}
[data-testid="stFileDropzone"] span,
[data-testid="stFileDropzone"] p,
[data-testid="stFileDropzone"] small {
    color: rgba(255,255,255,0.5) !important;
}
/* Browse-files button inside uploader */
[data-testid="stFileDropzone"] button,
[data-testid="stFileUploader"] button {
    background-color: rgba(102,126,234,0.15) !important;
    border: 1px solid rgba(102,126,234,0.4) !important;
    color: #a78bfa !important;
    border-radius: 8px !important;
}

/* ── TEXT AREA ── */
textarea {
    background-color: #111128 !important;
    border: 1.5px solid rgba(255,255,255,0.1) !important;
    color: rgba(255,255,255,0.9) !important;
    border-radius: 10px !important;
    font-family: 'Inter', sans-serif !important;
    caret-color: #a78bfa !important;
}
textarea:focus {
    border-color: rgba(102,126,234,0.6) !important;
    box-shadow: 0 0 0 3px rgba(102,126,234,0.12) !important;
    outline: none !important;
}
/* wrapper */
[data-testid="stTextArea"] > div { background: transparent !important; }

/* ── SELECT BOX ── */
[data-baseweb="select"] > div:first-child {
    background-color: #111128 !important;
    border: 1px solid rgba(255,255,255,0.1) !important;
    border-radius: 10px !important;
}
[data-baseweb="select"] svg { fill: rgba(255,255,255,0.5) !important; }
[data-baseweb="popover"] > div,
[data-baseweb="menu"] {
    background-color: #1a1a35 !important;
    border: 1px solid rgba(255,255,255,0.1) !important;
    border-radius: 10px !important;
}
[data-baseweb="option"] { background-color: transparent !important; color: rgba(255,255,255,0.8) !important; }
[data-baseweb="option"]:hover { background-color: rgba(102,126,234,0.15) !important; }

/* ── PRIMARY BUTTON ── */
.stButton > button {
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%) !important;
    color: white !important;
    border: none !important;
    border-radius: 10px !important;
    font-weight: 600 !important;
    font-family: 'Inter', sans-serif !important;
    transition: transform 0.2s ease, box-shadow 0.2s ease !important;
    box-shadow: 0 4px 20px rgba(102,126,234,0.35) !important;
}
.stButton > button:hover { transform: translateY(-2px) !important; box-shadow: 0 8px 30px rgba(102,126,234,0.5) !important; }

/* ── TABS ── */
[data-baseweb="tab-list"] {
    background: rgba(255,255,255,0.03) !important;
    border-radius: 12px !important;
    padding: 0.3rem !important;
    gap: 0.25rem !important;
    border: 1px solid rgba(255,255,255,0.06) !important;
}
[data-baseweb="tab"] {
    background: transparent !important;
    border-radius: 8px !important;
    color: rgba(255,255,255,0.5) !important;
    font-weight: 500 !important;
    border: none !important;
    transition: all 0.2s ease !important;
}
[data-baseweb="tab"][aria-selected="true"] {
    background: linear-gradient(135deg, #667eea, #764ba2) !important;
    color: white !important;
}
[data-baseweb="tab-highlight"], [data-baseweb="tab-border"] { display: none !important; }
[data-baseweb="tab-panel"] { background: transparent !important; }

/* ── PROGRESS ── */
[data-testid="stProgressBar"] > div { background: rgba(255,255,255,0.06) !important; border-radius: 4px !important; }
[data-testid="stProgressBar"] > div > div { background: linear-gradient(90deg, #667eea, #a78bfa) !important; border-radius: 4px !important; }

/* ── ALERTS ── */
[data-testid="stAlert"] { border-radius: 10px !important; }

/* ── EXPANDER ── */
details { background: rgba(255,255,255,0.02) !important; border: 1px solid rgba(255,255,255,0.07) !important; border-radius: 10px !important; }
details summary { color: rgba(255,255,255,0.7) !important; }

/* ── MISC ── */
hr { border-color: rgba(255,255,255,0.07) !important; }
::-webkit-scrollbar { width: 5px; height: 5px; }
::-webkit-scrollbar-track { background: rgba(255,255,255,0.02); }
::-webkit-scrollbar-thumb { background: rgba(102,126,234,0.4); border-radius: 4px; }

/* ═══════════════════════════════════════════
   CUSTOM COMPONENT CLASSES
═══════════════════════════════════════════ */
.header-banner {
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    border-radius: 16px; padding: 2.5rem 2rem; margin-bottom: 2rem;
    text-align: center; box-shadow: 0 20px 60px rgba(102,126,234,0.3);
    animation: slideDown 0.6s ease-out;
}
.header-banner h1 { font-size: 2.4rem; font-weight: 700; color: #fff; margin: 0 0 0.5rem; letter-spacing: -0.5px; }
.header-banner p  { font-size: 1rem; color: rgba(255,255,255,0.85); margin: 0; }

.section-title {
    font-size: 0.72rem; font-weight: 700; color: #a78bfa;
    text-transform: uppercase; letter-spacing: 1.5px;
    margin-bottom: 0.85rem; padding-bottom: 0.5rem;
    border-bottom: 1px solid rgba(167,139,250,0.2);
}

.score-container {
    display: flex; flex-direction: column; align-items: center; justify-content: center;
    padding: 2rem 1.5rem; border-radius: 16px; text-align: center;
    background: linear-gradient(135deg, rgba(102,126,234,0.12), rgba(118,75,162,0.12));
    border: 1px solid rgba(102,126,234,0.25);
}
.score-number {
    font-size: 4rem; font-weight: 700; line-height: 1;
    background: linear-gradient(135deg, #667eea, #a78bfa);
    -webkit-background-clip: text; -webkit-text-fill-color: transparent; background-clip: text;
}
.score-label { font-size: 0.85rem; color: rgba(255,255,255,0.5); margin-top: 0.5rem; font-weight: 500; }
.score-grade { font-size: 0.95rem; font-weight: 600; margin-top: 0.75rem; padding: 0.3rem 1.1rem; border-radius: 20px; }

.metric-card {
    background: rgba(255,255,255,0.04); border: 1px solid rgba(255,255,255,0.1);
    border-radius: 12px; padding: 1rem 0.75rem; text-align: center;
}
.metric-value {
    font-size: 1.2rem; font-weight: 700;
    background: linear-gradient(135deg, #667eea, #a78bfa);
    -webkit-background-clip: text; -webkit-text-fill-color: transparent; background-clip: text;
}
.metric-label { font-size: 0.7rem; color: rgba(255,255,255,0.4); margin-top: 0.25rem; text-transform: uppercase; letter-spacing: 0.5px; }

.keyword-grid { display: flex; flex-wrap: wrap; gap: 0.5rem; margin-top: 0.5rem; }
.keyword-tag  { display: inline-block; padding: 0.28rem 0.85rem; border-radius: 20px; font-size: 0.8rem; font-weight: 500; }
.tag-found   { background: rgba(52,211,153,0.12);  border: 1px solid rgba(52,211,153,0.35);  color: #34d399; }
.tag-missing { background: rgba(248,113,113,0.1);  border: 1px solid rgba(248,113,113,0.3);  color: #f87171; }

.strength-item { padding: 0.55rem 1rem; background: rgba(52,211,153,0.07);  border-left: 3px solid #34d399; border-radius: 0 8px 8px 0; margin-bottom: 0.5rem; font-size: 0.88rem; color: rgba(255,255,255,0.82); }
.weakness-item { padding: 0.55rem 1rem; background: rgba(251,191,36,0.07);  border-left: 3px solid #fbbf24; border-radius: 0 8px 8px 0; margin-bottom: 0.5rem; font-size: 0.88rem; color: rgba(255,255,255,0.82); }

.rec-item {
    display: flex; align-items: flex-start; gap: 0.75rem;
    padding: 0.85rem 1rem; margin-bottom: 0.55rem;
    background: rgba(255,255,255,0.03); border: 1px solid rgba(255,255,255,0.06);
    border-radius: 10px; font-size: 0.88rem; color: rgba(255,255,255,0.78);
    transition: background 0.2s ease, border-color 0.2s ease;
}
.rec-item:hover { background: rgba(102,126,234,0.07); border-color: rgba(102,126,234,0.2); }
.rec-dot { width: 8px; height: 8px; border-radius: 50%; margin-top: 6px; flex-shrink: 0; }

@keyframes slideDown { from { opacity:0; transform:translateY(-20px); } to { opacity:1; transform:translateY(0); } }
@keyframes fadeInUp  { from { opacity:0; transform:translateY(20px);  } to { opacity:1; transform:translateY(0); } }
</style>
""", unsafe_allow_html=True)

# ── Constants ─────────────────────────────────────────────────────────────────

def _load_api_key() -> str:
    """Load Groq API key — Streamlit secrets first, then env var."""
    try:
        key = st.secrets.get("GROQ_API_KEY", "")
        if key:
            return key
    except Exception:
        pass
    key = os.getenv("GROQ_API_KEY", "")
    if key:
        return key
    raise RuntimeError(
        "GROQ_API_KEY is not configured. "
        "Add it to .streamlit/secrets.toml (Streamlit Cloud) "
        "or a .env file (local development)."
    )

GROQ_API_KEY = _load_api_key()

MODEL = "llama-3.3-70b-versatile"

# ── Helper Functions ──────────────────────────────────────────────────────────

def extract_text_from_pdf(file_bytes: bytes) -> str:
    try:
        reader = PyPDF2.PdfReader(BytesIO(file_bytes))
        return "\n".join(p.extract_text() or "" for p in reader.pages).strip()
    except Exception as exc:
        st.error(f"PDF parsing error: {exc}")
        return ""

def extract_text_from_docx(file_bytes: bytes) -> str:
    try:
        doc = docx.Document(BytesIO(file_bytes))
        return "\n".join(p.text for p in doc.paragraphs).strip()
    except Exception as exc:
        st.error(f"DOCX parsing error: {exc}")
        return ""

def extract_resume_text(uploaded_file) -> str:
    file_bytes = uploaded_file.read()
    name = uploaded_file.name.lower()
    if name.endswith(".pdf"):
        return extract_text_from_pdf(file_bytes)
    elif name.endswith((".docx", ".doc")):
        return extract_text_from_docx(file_bytes)
    elif name.endswith(".txt"):
        return file_bytes.decode("utf-8", errors="replace")
    st.warning("Unsupported file type. Please upload PDF, DOCX, or TXT.")
    return ""

def build_analysis_prompt(resume: str, jd: str) -> str:
    return f"""
You are an expert ATS (Applicant Tracking System) analyst and career coach.
Analyze the resume below against the provided job description and return a
comprehensive evaluation as a single JSON object — no markdown fences, no
additional commentary outside the JSON.

RESUME:
\"\"\"
{resume}
\"\"\"

JOB DESCRIPTION:
\"\"\"
{jd}
\"\"\"

Return exactly this JSON structure (all numeric scores are integers 0-100):

{{
  "ats_score": <overall ATS compatibility score>,
  "breakdown": {{
    "keyword_match": <0-100>,
    "skills_alignment": <0-100>,
    "experience_relevance": <0-100>,
    "education_fit": <0-100>,
    "formatting_quality": <0-100>,
    "achievement_impact": <0-100>
  }},
  "matched_keywords": [<list of keywords found in both resume and JD>],
  "missing_keywords": [<list of important JD keywords absent from resume>],
  "strengths": [<3-5 specific strengths as short strings>],
  "weaknesses": [<3-5 specific weaknesses as short strings>],
  "recommendations": [<5-8 actionable improvement suggestions>],
  "experience_years_detected": <number or null>,
  "job_title_match": <true or false>,
  "summary_quality": <"excellent"|"good"|"fair"|"poor">,
  "overall_verdict": "<one concise paragraph verdict>"
}}
"""

def call_groq(prompt: str, model: str) -> dict:
    client = groq.Groq(api_key=GROQ_API_KEY)
    completion = client.chat.completions.create(
        model=model,
        messages=[{"role": "user", "content": prompt}],
        temperature=0.2,
        max_tokens=3000,
    )
    raw = completion.choices[0].message.content.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw)
    raw = re.sub(r"\s*```$", "", raw)
    return json.loads(raw)

def score_grade(score: int) -> tuple:
    if score >= 85:   return "Excellent", "#34d399"
    elif score >= 70: return "Good",      "#60a5fa"
    elif score >= 55: return "Fair",      "#fbbf24"
    else:             return "Needs Work","#f87171"


# ── Chart Builders ────────────────────────────────────────────────────────────

def radar_chart(breakdown: dict) -> go.Figure:
    labels = ["Keyword Match","Skills Alignment","Experience","Education","Formatting","Achievements"]
    values = [
        breakdown.get("keyword_match", 0),
        breakdown.get("skills_alignment", 0),
        breakdown.get("experience_relevance", 0),
        breakdown.get("education_fit", 0),
        breakdown.get("formatting_quality", 0),
        breakdown.get("achievement_impact", 0),
    ]
    fig = go.Figure()
    fig.add_trace(go.Scatterpolar(
        r=values + [values[0]],
        theta=labels + [labels[0]],
        fill="toself",
        fillcolor="rgba(102,126,234,0.18)",
        line=dict(color="#667eea", width=2.5),
        marker=dict(size=7, color="#a78bfa"),
        name="Score",
    ))
    fig.update_layout(
        polar=dict(
            bgcolor="rgba(255,255,255,0.02)",
            radialaxis=dict(
                visible=True, range=[0, 100],
                gridcolor="rgba(255,255,255,0.1)",
                tickfont=dict(color="rgba(255,255,255,0.45)", size=10),
                ticksuffix="%",
            ),
            angularaxis=dict(
                gridcolor="rgba(255,255,255,0.1)",
                tickfont=dict(color="rgba(255,255,255,0.75)", size=12),
            ),
        ),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        showlegend=False,
        margin=dict(l=60, r=60, t=40, b=40),
        height=380,
    )
    return fig

def bar_chart(breakdown: dict) -> go.Figure:
    keys = {
        "keyword_match": "Keyword Match",
        "skills_alignment": "Skills Alignment",
        "experience_relevance": "Experience Relevance",
        "education_fit": "Education Fit",
        "formatting_quality": "Formatting Quality",
        "achievement_impact": "Achievement Impact",
    }
    cats = list(keys.values())
    vals = [breakdown.get(k, 0) for k in keys]
    colors = ["#667eea" if v >= 70 else "#fbbf24" if v >= 50 else "#f87171" for v in vals]
    fig = go.Figure(go.Bar(
        x=vals, y=cats, orientation="h",
        marker=dict(color=colors, line=dict(color="rgba(255,255,255,0.04)", width=1)),
        text=[str(v) for v in vals],
        textposition="outside",
        textfont=dict(color="rgba(255,255,255,0.8)", size=12),
    ))
    fig.update_layout(
        xaxis=dict(
            range=[0, 115],
            gridcolor="rgba(255,255,255,0.06)",
            tickfont=dict(color="rgba(255,255,255,0.5)"),
            title=dict(text="Score", font=dict(color="rgba(255,255,255,0.5)")),
        ),
        yaxis=dict(tickfont=dict(color="rgba(255,255,255,0.8)", size=12)),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        showlegend=False,
        margin=dict(l=10, r=60, t=20, b=20),
        height=320,
    )
    return fig

def gauge_chart(score: int) -> go.Figure:
    _, color = score_grade(score)
    fig = go.Figure(go.Indicator(
        mode="gauge+number",
        value=score,
        number=dict(font=dict(size=48, color=color)),
        gauge=dict(
            axis=dict(
                range=[0, 100], tickwidth=1,
                tickcolor="rgba(255,255,255,0.2)",
                tickfont=dict(color="rgba(255,255,255,0.4)", size=10),
            ),
            bar=dict(color=color, thickness=0.22),
            bgcolor="rgba(255,255,255,0.03)",
            borderwidth=0,
            steps=[
                dict(range=[0,  55], color="rgba(248,113,113,0.12)"),
                dict(range=[55, 70], color="rgba(251,191,36,0.12)"),
                dict(range=[70, 85], color="rgba(96,165,250,0.12)"),
                dict(range=[85,100], color="rgba(52,211,153,0.12)"),
            ],
            threshold=dict(line=dict(color=color, width=3), thickness=0.75, value=score),
        ),
        title=dict(text="ATS Compatibility Score", font=dict(size=14, color="rgba(255,255,255,0.6)")),
    ))
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(color="rgba(255,255,255,0.8)"),
        margin=dict(l=30, r=30, t=50, b=10),
        height=280,
    )
    return fig

def keyword_donut(matched: list, missing: list):
    total = len(matched) + len(missing)
    if total == 0:
        return None
    fig = go.Figure(go.Pie(
        labels=["Matched Keywords", "Missing Keywords"],
        values=[len(matched), max(len(missing), 0)],
        hole=0.65,
        marker=dict(colors=["#34d399","#f87171"], line=dict(color="rgba(0,0,0,0)", width=0)),
        textfont=dict(size=12, color="white"),
        hovertemplate="%{label}: %{value}<extra></extra>",
    ))
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        legend=dict(font=dict(color="rgba(255,255,255,0.75)", size=11), bgcolor="rgba(0,0,0,0)"),
        margin=dict(l=10, r=10, t=10, b=10),
        height=260,
        annotations=[dict(
            text=f"{len(matched)}/{total}<br><span style='font-size:10px'>Keywords</span>",
            x=0.5, y=0.5,
            font=dict(size=16, color="white"),
            showarrow=False,
        )],
    )
    return fig


# ── Main App ──────────────────────────────────────────────────────────────────

def main():
    # ── Sidebar ──────────────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown("""
        <div style='text-align:center; padding: 1rem 0 1.5rem;'>
            <div style='font-size:2rem; margin-bottom:0.5rem; color:#a78bfa;'>◈</div>
            <div style='font-weight:700; font-size:1.1rem; color:#a78bfa;'>ATS Analyzer</div>
            <div style='font-size:0.8rem; color:rgba(255,255,255,0.35); margin-top:0.25rem;'>Powered by Groq</div>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("""
        <div style='padding:0.55rem 0.9rem;background:rgba(102,126,234,0.1);
        border:1px solid rgba(102,126,234,0.25);border-radius:8px;
        font-size:0.82rem;color:#a78bfa;font-weight:500;'>
            Model: Llama 3.3 70B
        </div>
        """, unsafe_allow_html=True)

        st.markdown("<div style='height:1rem'></div>", unsafe_allow_html=True)
        st.markdown("### About")
        st.markdown("""
        <div style='font-size:0.82rem; color:rgba(255,255,255,0.45); line-height:1.75;'>
        This tool uses advanced AI to evaluate how well your resume aligns with a job description
        using ATS scoring methodology.
        <br><br>
        Scores are based on keyword matching, skills alignment, experience relevance,
        education fit, formatting quality, and achievement impact.
        </div>
        """, unsafe_allow_html=True)

        st.markdown("<div style='height:1rem'></div>", unsafe_allow_html=True)
        st.markdown("### Score Guide")
        guide = {
            "85 - 100": ("Excellent",  "#34d399"),
            "70 - 84":  ("Good",       "#60a5fa"),
            "55 - 69":  ("Fair",       "#fbbf24"),
            "0  - 54":  ("Needs Work", "#f87171"),
        }
        for rng, (lbl, clr) in guide.items():
            st.markdown(
                f"<div style='display:flex;justify-content:space-between;align-items:center;"
                f"padding:0.4rem 0.65rem;margin-bottom:0.35rem;background:rgba(255,255,255,0.03);"
                f"border-radius:6px;border-left:3px solid {clr};font-size:0.82rem;'>"
                f"<span style='color:rgba(255,255,255,0.55);'>{rng}</span>"
                f"<span style='color:{clr};font-weight:600;'>{lbl}</span></div>",
                unsafe_allow_html=True,
            )

    # ── Header ────────────────────────────────────────────────────────────────
    st.markdown("""
    <div class='header-banner'>
        <h1>Resume ATS Score Analyzer</h1>
        <p>Upload your resume and paste a job description to get a detailed ATS compatibility report</p>
    </div>
    """, unsafe_allow_html=True)

    # ── Input Section ─────────────────────────────────────────────────────────
    col_left, col_right = st.columns([1, 1], gap="large")

    with col_left:
        st.markdown("<div class='section-title'>Resume Upload</div>", unsafe_allow_html=True)
        resume_file = st.file_uploader(
            "Upload resume",
            type=["pdf", "docx", "doc", "txt"],
            label_visibility="collapsed",
        )
        if resume_file:
            st.markdown(
                f"<div style='display:flex;align-items:center;gap:0.6rem;padding:0.6rem 1rem;"
                f"background:rgba(52,211,153,0.07);border:1px solid rgba(52,211,153,0.22);"
                f"border-radius:8px;font-size:0.87rem;color:#34d399;margin-top:0.5rem;'>"
                f"<span style='font-weight:600;'>File loaded:</span>"
                f"<span style='color:rgba(255,255,255,0.65);'>{resume_file.name}</span></div>",
                unsafe_allow_html=True,
            )

    with col_right:
        st.markdown("<div class='section-title'>Job Description</div>", unsafe_allow_html=True)
        job_description = st.text_area(
            "Job description",
            height=180,
            placeholder="Paste the complete job description including required skills, experience, and qualifications...",
            label_visibility="collapsed",
        )

    st.markdown("<div style='height:0.5rem'></div>", unsafe_allow_html=True)

    # ── Analyze Button ────────────────────────────────────────────────────────
    _, btn_col, _ = st.columns([1, 2, 1])
    with btn_col:
        analyze_clicked = st.button("Analyze Resume", use_container_width=True, type="primary")

    # ── Validation & Analysis ─────────────────────────────────────────────────
    if analyze_clicked:
        if not resume_file:
            st.error("Please upload your resume before analyzing.")
            return
        if not job_description.strip():
            st.error("Please paste the job description before analyzing.")
            return
        if len(job_description.strip()) < 80:
            st.warning("The job description looks very short. A detailed JD gives better results.")

        with st.spinner("Extracting resume content..."):
            resume_text = extract_resume_text(resume_file)
        if not resume_text:
            st.error("Could not extract text. Please try a different file.")
            return

        progress_bar = st.progress(0, text="Initializing analysis...")
        for pct, msg in [
            (20, "Parsing resume structure..."),
            (45, "Matching keywords with job description..."),
            (70, "Calculating ATS compatibility scores..."),
            (90, "Generating recommendations..."),
            (100, "Finalizing report..."),
        ]:
            time.sleep(0.4)
            progress_bar.progress(pct, text=msg)

        try:
            with st.spinner("Running AI analysis via Groq..."):
                result = call_groq(build_analysis_prompt(resume_text, job_description), MODEL)
            progress_bar.empty()
        except json.JSONDecodeError:
            progress_bar.empty()
            st.error("The AI returned an unexpected format. Please try again or switch models.")
            return
        except Exception as exc:
            progress_bar.empty()
            st.error(f"Analysis failed: {exc}")
            return

        st.session_state["result"] = result

    # ── Results Display ───────────────────────────────────────────────────────
    if "result" not in st.session_state:
        st.markdown("<div style='height:1rem'></div>", unsafe_allow_html=True)
        st.markdown("""
        <div style='text-align:center;padding:3rem 2rem;
        background:rgba(255,255,255,0.02);
        border:1px dashed rgba(255,255,255,0.1);border-radius:16px;'>
            <div style='font-size:3rem;color:rgba(102,126,234,0.4);margin-bottom:1rem;'>◈</div>
            <div style='font-size:1.05rem;color:rgba(255,255,255,0.45);font-weight:500;'>
                Upload your resume and add a job description to begin analysis
            </div>
            <div style='font-size:0.82rem;color:rgba(255,255,255,0.28);margin-top:0.5rem;'>
                Supports PDF, DOCX, DOC, and TXT formats
            </div>
        </div>
        """, unsafe_allow_html=True)
        return

    result   = st.session_state["result"]
    score    = int(result.get("ats_score", 0))
    breakdown= result.get("breakdown", {})
    grade, grade_color = score_grade(score)

    st.markdown("<hr style='border:none;border-top:1px solid rgba(255,255,255,0.07);margin:1.5rem 0;'>",
                unsafe_allow_html=True)

    # ── Score Row ─────────────────────────────────────────────────────────────
    r1_left, r1_right = st.columns([1, 2], gap="large")

    with r1_left:
        st.markdown(
            f"""<div class='score-container'>
                <div class='score-number'>{score}</div>
                <div class='score-label'>Overall ATS Score</div>
                <div class='score-grade'
                     style='background:rgba(0,0,0,0.25);border:1px solid {grade_color}40;color:{grade_color};'>
                    {grade}
                </div>
            </div>""",
            unsafe_allow_html=True,
        )
        st.markdown("<div style='height:0.75rem'></div>", unsafe_allow_html=True)

        exp     = result.get("experience_years_detected")
        exp_str = f"{exp} yrs" if exp is not None else "N/A"
        jt_match= "Yes" if result.get("job_title_match") else "No"
        sq      = str(result.get("summary_quality", "N/A")).capitalize()

        m1, m2, m3 = st.columns(3)
        for col, label, val in [(m1,"Experience",exp_str),(m2,"Title Match",jt_match),(m3,"Summary",sq)]:
            with col:
                st.markdown(
                    f"<div class='metric-card'>"
                    f"<div class='metric-value'>{val}</div>"
                    f"<div class='metric-label'>{label}</div>"
                    f"</div>",
                    unsafe_allow_html=True,
                )

    with r1_right:
        st.plotly_chart(gauge_chart(score), use_container_width=True, config={"displayModeBar": False})

    # ── Tabs ──────────────────────────────────────────────────────────────────
    tab1, tab2, tab3, tab4 = st.tabs(["Score Breakdown", "Keywords", "Strengths & Weaknesses", "Recommendations"])

    # ── TAB 1 ─────────────────────────────────────────────────────────────────
    with tab1:
        c1, c2 = st.columns([1, 1], gap="large")
        with c1:
            st.markdown("<div class='section-title' style='margin-top:0.5rem;'>Radar Analysis</div>", unsafe_allow_html=True)
            st.plotly_chart(radar_chart(breakdown), use_container_width=True, config={"displayModeBar": False})
        with c2:
            st.markdown("<div class='section-title' style='margin-top:0.5rem;'>Category Scores</div>", unsafe_allow_html=True)
            st.plotly_chart(bar_chart(breakdown), use_container_width=True, config={"displayModeBar": False})

        st.markdown("<div class='section-title' style='margin-top:0.5rem;'>Detailed Scores</div>", unsafe_allow_html=True)
        bd_labels = {
            "keyword_match": "Keyword Match",
            "skills_alignment": "Skills Alignment",
            "experience_relevance": "Experience Relevance",
            "education_fit": "Education Fit",
            "formatting_quality": "Formatting Quality",
            "achievement_impact": "Achievement Impact",
        }
        for key, label in bd_labels.items():
            val = breakdown.get(key, 0)
            _, col_clr = score_grade(val)
            st.markdown(
                f"<div style='display:flex;align-items:center;justify-content:space-between;"
                f"margin-bottom:0.6rem;'>"
                f"<span style='color:rgba(255,255,255,0.72);font-size:0.88rem;'>{label}</span>"
                f"<span style='color:{col_clr};font-weight:600;font-size:0.88rem;'>{val}/100</span>"
                f"</div>",
                unsafe_allow_html=True,
            )
            st.progress(val / 100)

    # ── TAB 2 ─────────────────────────────────────────────────────────────────
    with tab2:
        matched = result.get("matched_keywords", [])
        missing = result.get("missing_keywords", [])

        kw1, kw2 = st.columns([1, 1], gap="large")
        with kw1:
            donut = keyword_donut(matched, missing)
            if donut:
                st.plotly_chart(donut, use_container_width=True, config={"displayModeBar": False})

        with kw2:
            total_kw = len(matched) + len(missing)
            coverage = int((len(matched) / total_kw) * 100) if total_kw else 0
            st.markdown(
                f"<div class='section-title'>Keyword Coverage</div>"
                f"<div style='text-align:center;padding:1rem;background:rgba(255,255,255,0.02);"
                f"border-radius:10px;margin-bottom:1rem;border:1px solid rgba(255,255,255,0.05);'>"
                f"<div style='font-size:2.5rem;font-weight:700;color:#a78bfa;'>{coverage}%</div>"
                f"<div style='font-size:0.82rem;color:rgba(255,255,255,0.45);'>Coverage Rate</div>"
                f"</div>"
                f"<div style='display:flex;gap:1rem;'>"
                f"<div style='flex:1;text-align:center;padding:0.75rem;"
                f"background:rgba(52,211,153,0.07);border:1px solid rgba(52,211,153,0.18);border-radius:8px;'>"
                f"<div style='font-size:1.5rem;font-weight:700;color:#34d399;'>{len(matched)}</div>"
                f"<div style='font-size:0.75rem;color:rgba(255,255,255,0.45);'>Matched</div></div>"
                f"<div style='flex:1;text-align:center;padding:0.75rem;"
                f"background:rgba(248,113,113,0.07);border:1px solid rgba(248,113,113,0.18);border-radius:8px;'>"
                f"<div style='font-size:1.5rem;font-weight:700;color:#f87171;'>{len(missing)}</div>"
                f"<div style='font-size:0.75rem;color:rgba(255,255,255,0.45);'>Missing</div></div></div>",
                unsafe_allow_html=True,
            )

        st.markdown("<div class='section-title' style='margin-top:1.25rem;'>Matched Keywords</div>", unsafe_allow_html=True)
        if matched:
            st.markdown(
                "<div class='keyword-grid'>" +
                "".join(f"<span class='keyword-tag tag-found'>{kw}</span>" for kw in matched) +
                "</div>",
                unsafe_allow_html=True,
            )
        else:
            st.markdown("<div style='color:rgba(255,255,255,0.35);font-size:0.88rem;'>No matched keywords found.</div>", unsafe_allow_html=True)

        st.markdown("<div class='section-title' style='margin-top:1.25rem;'>Missing Keywords</div>", unsafe_allow_html=True)
        if missing:
            st.markdown(
                "<div class='keyword-grid'>" +
                "".join(f"<span class='keyword-tag tag-missing'>{kw}</span>" for kw in missing) +
                "</div>",
                unsafe_allow_html=True,
            )
        else:
            st.markdown("<div style='color:rgba(255,255,255,0.35);font-size:0.88rem;'>No critical missing keywords — great job!</div>", unsafe_allow_html=True)

    # ── TAB 3 ─────────────────────────────────────────────────────────────────
    with tab3:
        sw1, sw2 = st.columns([1, 1], gap="large")
        with sw1:
            st.markdown("<div class='section-title'>Strengths</div>", unsafe_allow_html=True)
            for s in result.get("strengths", []):
                st.markdown(f"<div class='strength-item'>{s}</div>", unsafe_allow_html=True)
        with sw2:
            st.markdown("<div class='section-title'>Areas to Improve</div>", unsafe_allow_html=True)
            for w in result.get("weaknesses", []):
                st.markdown(f"<div class='weakness-item'>{w}</div>", unsafe_allow_html=True)

        st.markdown("<div class='section-title' style='margin-top:1.25rem;'>Overall Verdict</div>", unsafe_allow_html=True)
        verdict = result.get("overall_verdict", "")
        st.markdown(
            f"<div style='padding:1.25rem 1.5rem;"
            f"background:rgba(102,126,234,0.07);"
            f"border:1px solid rgba(102,126,234,0.18);border-radius:12px;"
            f"color:rgba(255,255,255,0.8);font-size:0.92rem;line-height:1.78;'>{verdict}</div>",
            unsafe_allow_html=True,
        )

    # ── TAB 4 ─────────────────────────────────────────────────────────────────
    with tab4:
        st.markdown("<div class='section-title'>Actionable Recommendations</div>", unsafe_allow_html=True)
        dot_colors = ["#667eea","#a78bfa","#60a5fa","#34d399","#fbbf24","#f87171","#fb923c","#e879f9"]
        for i, rec in enumerate(result.get("recommendations", [])):
            clr = dot_colors[i % len(dot_colors)]
            st.markdown(
                f"<div class='rec-item'>"
                f"<div class='rec-dot' style='background:{clr};box-shadow:0 0 6px {clr}60;'></div>"
                f"<div>{rec}</div></div>",
                unsafe_allow_html=True,
            )

    # ── Raw JSON expander ─────────────────────────────────────────────────────
    with st.expander("View Raw Analysis Data"):
        st.json(result)


if __name__ == "__main__":
    main()
