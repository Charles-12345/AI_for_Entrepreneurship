import os
import io
import streamlit as st
from pathlib import Path
from huggingface_hub import InferenceClient
from datetime import datetime

# Word document
try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

# PDF
try:
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib import colors
    from reportlab.lib.units import inch
    PDF_OK = True
except ImportError:
    PDF_OK = False

# ─────────────────────────────────────────────
#  LOAD .env TOKEN AUTOMATICALLY
# ─────────────────────────────────────────────
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

ENV_FILE = Path(__file__).parent / ".env"

def load_saved_token() -> str:
    """Read token from .env file."""
    if ENV_FILE.exists():
        for line in ENV_FILE.read_text().splitlines():
            if line.startswith("HF_TOKEN="):
                return line.split("=", 1)[1].strip().strip('"').strip("'")
    return os.getenv("HF_TOKEN", "")

def save_token(token: str):
    """Save token permanently to .env file."""
    content = f"HF_TOKEN={token}\n"
    ENV_FILE.write_text(content)

# ─────────────────────────────────────────────
#  BRAND
# ─────────────────────────────────────────────
BRAND_NAME    = "AI™"
BRAND_AUTHOR  = "DOKA CHARLES DANIEL"
BRAND_TAGLINE = "Built with ❤️ by"
GOLD          = "#F0A500"
GOLD_D        = "#C47F00"

# ─────────────────────────────────────────────
#  PAGE CONFIG
# ─────────────────────────────────────────────
st.set_page_config(
    page_title=f"Entrepreneur Intelligence {BRAND_NAME}",
    page_icon="✦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────
#  CSS  — bigger fonts everywhere
# ─────────────────────────────────────────────
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Inter:wght@300;400;500;600;700&family=JetBrains+Mono:wght@400;700&display=swap');

*, *::before, *::after {{ box-sizing: border-box; }}

/* ── APP BACKGROUND ── */
html, body, .stApp,
[data-testid="stAppViewContainer"],
[data-testid="stMain"],
.main .block-container
{{
    background-color: #080808 !important;
    color: #F5F0E8 !important;
    font-family: 'Inter', sans-serif !important;
    font-size: 17px !important;
}}
.block-container {{
    max-width: 920px !important;
    padding: 0 2.5rem 5rem !important;
    margin: 0 auto !important;
}}

/* ── SIDEBAR ── */
[data-testid="stSidebar"] {{
    background-color: #0f0f0f !important;
    border-right: 2px solid {GOLD} !important;
    min-width: 300px !important;
}}
[data-testid="stSidebar"] *,
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] span,
[data-testid="stSidebar"] div {{
    color: #F5F0E8 !important;
    font-size: 15px !important;
}}
[data-testid="stSidebar"] label {{
    color: {GOLD} !important;
    font-family: 'JetBrains Mono', monospace !important;
    font-size: 12px !important;
    letter-spacing: 2px !important;
    text-transform: uppercase !important;
    font-weight: 700 !important;
}}
[data-testid="stSidebar"] input {{
    background-color: #1a1a1a !important;
    color: #F5F0E8 !important;
    border: 1px solid {GOLD} !important;
    border-radius: 4px !important;
    font-family: 'JetBrains Mono', monospace !important;
    font-size: 13px !important;
    padding: 10px 14px !important;
}}
[data-testid="stSidebar"] .stSuccess,
[data-testid="stSidebar"] [data-testid="stAlert"] {{
    background: #0a1a0a !important;
    border: 1px solid #00C851 !important;
    font-size: 14px !important;
}}
[data-testid="stSidebar"] a {{
    color: {GOLD} !important;
    font-size: 13px !important;
}}

/* ── HEADINGS ── */
h1, h2, h3 {{
    font-family: 'Bebas Neue', sans-serif !important;
    color: #F5F0E8 !important;
    letter-spacing: 3px !important;
}}

/* ── HIDE CHROME ── */
#MainMenu, footer {{ visibility: hidden; }}

/* ── TEXT AREA ── */
.stTextArea textarea,
textarea,
[data-baseweb="textarea"] textarea {{
    background-color: #1a1a1a !important;
    color: #F5F0E8 !important;
    border: 1px solid rgba(240,165,0,0.35) !important;
    border-left: 4px solid {GOLD} !important;
    border-radius: 4px !important;
    font-family: 'Inter', sans-serif !important;
    font-size: 16px !important;
    line-height: 1.75 !important;
    padding: 18px !important;
    caret-color: {GOLD} !important;
}}
.stTextArea textarea::placeholder,
textarea::placeholder {{
    color: rgba(245,240,232,0.3) !important;
    font-size: 15px !important;
}}
.stTextArea textarea:focus {{
    border-color: {GOLD} !important;
    box-shadow: 0 0 0 2px rgba(240,165,0,0.2) !important;
    outline: none !important;
}}
.stTextArea label {{ display: none !important; }}

/* ── BUTTONS ── */
.stButton > button {{
    background: transparent !important;
    border: 1px solid rgba(240,165,0,0.4) !important;
    color: {GOLD} !important;
    font-family: 'JetBrains Mono', monospace !important;
    font-size: 13px !important;
    letter-spacing: 2px !important;
    text-transform: uppercase !important;
    border-radius: 3px !important;
    padding: 12px 28px !important;
    transition: all 0.2s ease !important;
    width: 100% !important;
}}
.stButton > button:hover {{
    background: rgba(240,165,0,0.1) !important;
    border-color: {GOLD} !important;
    box-shadow: 0 0 18px rgba(240,165,0,0.2) !important;
}}
[data-testid="baseButton-primary"] {{
    background: {GOLD} !important;
    border-color: {GOLD} !important;
    color: #000 !important;
    font-weight: 700 !important;
    font-size: 14px !important;
}}
[data-testid="baseButton-primary"]:hover {{
    background: {GOLD_D} !important;
    box-shadow: 0 0 24px rgba(240,165,0,0.4) !important;
}}

/* ── CARDS ── */
.card {{
    background: #111;
    border: 1px solid rgba(255,255,255,0.07);
    border-left: 4px solid {GOLD};
    border-radius: 4px;
    padding: 32px 28px;
    margin-bottom: 18px;
    position: relative;
    overflow: hidden;
}}
.card-num {{
    font-family: 'Bebas Neue', sans-serif;
    font-size: 72px;
    color: rgba(240,165,0,0.06);
    position: absolute;
    right: 20px; top: 6px;
    line-height: 1; user-select: none;
}}
.card-icon  {{ font-size: 26px; color: {GOLD}; margin-bottom: 10px; }}
.card-title {{
    font-family: 'Bebas Neue', sans-serif;
    font-size: 32px; letter-spacing: 2px;
    color: #F5F0E8; margin-bottom: 6px;
}}
.card-tag  {{ color: rgba(245,240,232,0.45); font-size: 15px; margin-bottom: 12px; }}
.card-model {{
    font-family: 'JetBrains Mono', monospace;
    font-size: 11px; color: rgba(240,165,0,0.45);
}}

/* ── RESULT BOX ── */
.result-box {{
    background: #0d0d0d;
    border: 1px solid rgba(240,165,0,0.2);
    border-left: 4px solid {GOLD};
    border-radius: 4px;
    padding: 32px;
    margin-top: 20px;
    line-height: 1.9;
    white-space: pre-wrap;
    font-size: 16px;
    color: rgba(245,240,232,0.88);
    font-family: 'Inter', sans-serif;
}}

/* ── DIVIDER ── */
.gold-line {{
    height: 1px;
    background: linear-gradient(90deg, {GOLD}, transparent);
    margin: 28px 0; opacity: 0.35;
}}

/* ── FOOTER ── */
.brand-footer {{
    text-align: center;
    padding: 36px 0 16px;
    border-top: 1px solid rgba(240,165,0,0.12);
    margin-top: 56px;
}}
.footer-tm {{
    font-family: 'Bebas Neue', sans-serif;
    font-size: 22px; letter-spacing: 5px;
    color: {GOLD}; margin-bottom: 8px;
}}
.footer-by {{
    font-family: 'JetBrains Mono', monospace;
    font-size: 12px; letter-spacing: 2px;
    text-transform: uppercase;
    color: rgba(240,165,0,0.45);
}}

/* ── MONO LABEL ── */
.mono {{
    font-family: 'JetBrains Mono', monospace;
    font-size: 11px; letter-spacing: 3px;
    text-transform: uppercase;
}}

/* ── DOWNLOAD BTN ── */
[data-testid="stDownloadButton"] button {{
    background: transparent !important;
    border: 1px solid rgba(240,165,0,0.3) !important;
    color: {GOLD} !important;
    font-size: 13px !important;
    margin-top: 14px !important;
}}

/* ── ALERT / WARNING ── */
[data-testid="stAlert"] {{
    background: #1a1200 !important;
    border: 1px solid {GOLD} !important;
    color: #F5F0E8 !important;
    font-size: 15px !important;
    border-radius: 4px !important;
}}

/* ── SPINNER ── */
[data-testid="stSpinner"] * {{ color: {GOLD} !important; }}

/* ── CAPTION ── */
.stCaption, [data-testid="stCaptionContainer"] p {{
    color: rgba(245,240,232,0.4) !important;
    font-size: 12px !important;
}}

::-webkit-scrollbar {{ width: 4px; }}
::-webkit-scrollbar-track {{ background: #0a0a0a; }}
::-webkit-scrollbar-thumb {{ background: rgba(240,165,0,0.3); border-radius: 2px; }}
</style>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────
#  MODULES
# ─────────────────────────────────────────────
MODULES = {
    "idea": {
        "label": "Idea Generator",
        "icon": "✦",
        "tagline": "From spark to validated concept",
        "model": "meta-llama/Llama-3.1-8B-Instruct",
        "system": (
            "You are an expert entrepreneurship advisor. Generate exactly 3 distinct, "
            "innovative and actionable business ideas based on the user's input. "
            "For each idea provide: Name, Problem it solves, Target market, Revenue model, "
            "and Key differentiator. Be specific and practical. Number each idea clearly."
        ),
        "placeholder": "Describe your skills, interests, or a problem you've noticed in the market...",
    },
    "research": {
        "label": "Market Research",
        "icon": "◈",
        "tagline": "Data-driven market clarity",
        "model": "Qwen/Qwen2.5-72B-Instruct",
        "system": (
            "You are a senior market research analyst. Provide an insightful market analysis "
            "for the described business. Include: Market size & growth, Top 3 competitors, "
            "Key customer pain points, Emerging opportunities, and one major Risk. "
            "Be specific with numbers and names."
        ),
        "placeholder": "Describe your business idea or the market you want to analyze...",
    },
    "services": {
        "label": "Digital Services",
        "icon": "⬡",
        "tagline": "Build & launch your digital stack",
        "model": "mistralai/Mistral-Nemo-Instruct-2407",
        "system": (
            "You are a digital product strategist. Based on the business described, "
            "recommend a complete digital blueprint: Core tech stack (specific tools), "
            "Top 5 MVP features, Monetization strategy, Go-to-market channel, "
            "and Estimated launch time in weeks."
        ),
        "placeholder": "Describe your business idea to get a complete digital service blueprint...",
    },
    "bizplan": {
        "label": "Business Plan",
        "icon": "📋",
        "tagline": "A full plan ready to present to investors",
        "model": "Qwen/Qwen2.5-72B-Instruct",
        "system": (
            "You are a professional business plan writer with MBA-level expertise. "
            "Write a structured business plan for the described business. Include these sections:\n"
            "1. Executive Summary\n"
            "2. Business Description & Mission\n"
            "3. Products / Services\n"
            "4. Target Market\n"
            "5. Revenue Model & Pricing\n"
            "6. Marketing & Sales Strategy\n"
            "7. Operations Plan\n"
            "8. Financial Highlights (Year 1-3 projections)\n"
            "9. Funding Requirements\n"
            "Be specific, professional, and investor-ready."
        ),
        "placeholder": "Describe your business idea, industry, and any details you have (budget, team, location)...",
    },
    "pitch": {
        "label": "Pitch Deck Script",
        "icon": "🎤",
        "tagline": "Slide-by-slide investor pitch script",
        "model": "meta-llama/Llama-3.1-8B-Instruct",
        "system": (
            "You are an expert startup pitch coach who has helped raise millions in funding. "
            "Create a compelling 10-slide pitch deck script for the described business. "
            "For each slide provide: Slide title, Key message (1 sentence), "
            "Talking points (3-4 bullets), and Presenter note. "
            "Slides: 1-Problem, 2-Solution, 3-Market Size, 4-Product, "
            "5-Business Model, 6-Traction, 7-Competition, 8-Team, 9-Financials, 10-Ask. "
            "Make it compelling, concise, and investor-ready."
        ),
        "placeholder": "Describe your startup, what problem it solves, and how much funding you're seeking...",
    },
    "financial": {
        "label": "Financial Projections",
        "icon": "💰",
        "tagline": "3-year revenue & cost forecasts",
        "model": "Qwen/Qwen2.5-72B-Instruct",
        "system": (
            "You are a CFO and financial modeling expert. "
            "Create detailed 3-year financial projections for the described business. Include:\n"
            "1. Revenue Projections (Year 1, 2, 3) with monthly breakdown for Year 1\n"
            "2. Cost Structure (Fixed & Variable costs)\n"
            "3. Gross Margin & Net Profit estimates\n"
            "4. Break-even Analysis\n"
            "5. Key Financial Assumptions\n"
            "6. Funding needed and how it will be used\n"
            "Use realistic numbers with clear assumptions. Format as a structured report."
        ),
        "placeholder": "Describe your business model, pricing, expected customers, and startup costs...",
    },
    "audience": {
        "label": "Target Audience",
        "icon": "🎯",
        "tagline": "Know exactly who your customer is",
        "model": "meta-llama/Llama-3.1-8B-Instruct",
        "system": (
            "You are an expert consumer psychologist and market segmentation specialist. "
            "Create a detailed target audience analysis for the described business. Include:\n"
            "1. Primary Customer Persona (name, age, job, income, location)\n"
            "2. Secondary Customer Persona\n"
            "3. Psychographics (values, interests, pain points, motivations)\n"
            "4. Buying Behaviour (how, when, why they buy)\n"
            "5. Where to find them online (platforms, communities, influencers)\n"
            "6. Messaging that resonates with them\n"
            "Be specific and detailed — make the personas feel like real people."
        ),
        "placeholder": "Describe your product or service and what problem it solves...",
    },
    "marketing": {
        "label": "Marketing Strategy",
        "icon": "📣",
        "tagline": "A complete go-to-market plan",
        "model": "mistralai/Mistral-Nemo-Instruct-2407",
        "system": (
            "You are a world-class digital marketing strategist. "
            "Create a complete marketing strategy for the described business. Include:\n"
            "1. Brand Positioning Statement\n"
            "2. Top 3 Marketing Channels (with why each works for this business)\n"
            "3. Content Strategy (what to post, how often, on which platforms)\n"
            "4. Paid Advertising Plan (budget allocation, platforms, targeting)\n"
            "5. SEO Strategy (top 5 keywords to target)\n"
            "6. Launch Campaign idea (first 30 days)\n"
            "7. KPIs to track success\n"
            "Be specific with platform names, budget suggestions, and actionable tactics."
        ),
        "placeholder": "Describe your business, target customers, and your current marketing budget...",
    },
}


# ─────────────────────────────────────────────
#  SESSION STATE  — load token once at startup
# ─────────────────────────────────────────────
if "hf_token" not in st.session_state:
    st.session_state.hf_token = load_saved_token()
if "page" not in st.session_state:
    st.session_state.page = "home"
if "result" not in st.session_state:
    st.session_state.result = ""
if "token_saved" not in st.session_state:
    st.session_state.token_saved = bool(st.session_state.hf_token)


# ─────────────────────────────────────────────
#  SIDEBAR
# ─────────────────────────────────────────────
with st.sidebar:
    st.markdown(f"""
    <div style="padding:20px 0 12px;">
      <div style="font-family:'Bebas Neue',sans-serif; font-size:26px;
                  letter-spacing:3px; color:{GOLD}; margin-bottom:4px;">
        ENTREPRENEUR AI™
      </div>
      <div style="font-family:'JetBrains Mono',monospace; font-size:10px;
                  letter-spacing:2px; color:rgba(240,165,0,0.45);">
        Built with ❤️ by {BRAND_AUTHOR}
      </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("---")

    # ── Token section ──
    if st.session_state.token_saved and st.session_state.hf_token:
        st.success("✅ Token saved — you're all set!")
        st.caption(f"Token: `{st.session_state.hf_token[:8]}...`")
        if st.button("🔄 Change Token"):
            st.session_state.token_saved = False
            st.rerun()
    else:
        st.markdown(
            f'<div class="mono" style="color:#FF6B6B; margin-bottom:10px;">'
            f'⚠ Token required</div>',
            unsafe_allow_html=True,
        )
        st.markdown(
            "**Get your free token:**\n\n"
            "1. Go to [huggingface.co/settings/tokens](https://huggingface.co/settings/tokens)\n"
            "2. Click **New Token** → type: **Fine-grained**\n"
            "3. Enable ✅ **Make calls to Inference API**\n"
            "4. Copy & paste below 👇"
        )
        new_token = st.text_input(
            "PASTE YOUR TOKEN HERE",
            type="password",
            placeholder="hf_xxxxxxxxxxxxxxxx",
        )
        if st.button("💾 Save Token Permanently", type="primary"):
            if new_token.strip().startswith("hf_"):
                save_token(new_token.strip())
                st.session_state.hf_token = new_token.strip()
                st.session_state.token_saved = True
                st.success("✅ Token saved permanently to .env!")
                st.rerun()
            else:
                st.error("Token must start with 'hf_' — please check and try again.")

    st.markdown("---")
    st.markdown(f'<div class="mono" style="color:{GOLD}; margin-bottom:12px;">🤖 AI Models</div>', unsafe_allow_html=True)
    for key, mod in MODULES.items():
        st.markdown(f"**{mod['icon']} {mod['label']}**")
        st.caption(f"`{mod['model']}`")

    st.markdown("---")
    st.markdown(
        f'<div style="font-family:monospace; font-size:10px; color:rgba(240,165,0,0.25); text-align:center;">'
        f'AI™ · {BRAND_AUTHOR} · 2025</div>',
        unsafe_allow_html=True,
    )


# ─────────────────────────────────────────────
#  HF CALL  — uses InferenceClient chat_completion
# ─────────────────────────────────────────────
def call_hf(module_key: str, user_input: str) -> str:
    mod = MODULES[module_key]
    token = st.session_state.hf_token.strip() if st.session_state.hf_token else None

    if not token:
        return "⚠️ No token found. Please add your HuggingFace token in the sidebar."

    try:
        client = InferenceClient(token=token)
        messages = [
            {"role": "system", "content": mod["system"]},
            {"role": "user",   "content": user_input},
        ]
        response = client.chat_completion(
            model=mod["model"],
            messages=messages,
            max_tokens=800,
            temperature=0.75,
        )
        return response.choices[0].message.content.strip()

    except Exception as e:
        err = str(e)
        if "403" in err or "permissions" in err.lower():
            return (
                "⚠️ Token permission error (403).\n\n"
                "Your token needs Inference API access:\n\n"
                "1. Go to huggingface.co/settings/tokens\n"
                "2. Delete your old token\n"
                "3. Create NEW token → Type: Fine-grained\n"
                "4. Scroll down → enable ✅ 'Make calls to the serverless Inference API'\n"
                "5. Copy new token → paste in sidebar → Save\n\n"
                "This is a one-time fix!"
            )
        if "401" in err or "unauthorized" in err.lower():
            return (
                "⚠️ Invalid token (401).\n\n"
                "Please check your token and re-paste it in the sidebar."
            )
        return f"⚠️ Error: {err}"


# ─────────────────────────────────────────────
#  GENERATE WORD DOCUMENT
# ─────────────────────────────────────────────
def generate_word(module_label: str, user_input: str, result: str) -> bytes:
    doc = Document()

    # Title
    title = doc.add_heading("Entrepreneur Intelligence AI™", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.runs[0]
    run.font.color.rgb = RGBColor(0xF0, 0xA5, 0x00)
    run.font.size = Pt(26)

    # Subtitle
    sub = doc.add_paragraph(f"Built with ❤️ by DOKA CHARLES DANIEL")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.runs[0].font.size = Pt(10)
    sub.runs[0].font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    doc.add_paragraph("")

    # Module & date
    meta = doc.add_paragraph()
    meta.add_run(f"Module:  ").bold = True
    meta.add_run(module_label)
    meta2 = doc.add_paragraph()
    meta2.add_run(f"Date:  ").bold = True
    meta2.add_run(datetime.now().strftime("%B %d, %Y  %H:%M"))

    doc.add_paragraph("─" * 60)

    # Prompt
    h1 = doc.add_heading("Your Prompt", level=1)
    h1.runs[0].font.color.rgb = RGBColor(0xF0, 0xA5, 0x00)
    p = doc.add_paragraph(user_input)
    p.runs[0].font.size = Pt(12)

    doc.add_paragraph("─" * 60)

    # AI Response
    h2 = doc.add_heading("AI Response", level=1)
    h2.runs[0].font.color.rgb = RGBColor(0xF0, 0xA5, 0x00)
    for line in result.split("\n"):
        if line.strip():
            doc.add_paragraph(line)
        else:
            doc.add_paragraph("")

    doc.add_paragraph("─" * 60)

    # Footer
    footer_p = doc.add_paragraph("Entrepreneur Intelligence AI™  ·  DOKA CHARLES DANIEL  ·  All rights reserved  ·  2025")
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer_p.runs[0].font.size = Pt(9)
    footer_p.runs[0].font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ─────────────────────────────────────────────
#  GENERATE PDF
# ─────────────────────────────────────────────
def generate_pdf(module_label: str, user_input: str, result: str) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter,
                            leftMargin=inch, rightMargin=inch,
                            topMargin=inch, bottomMargin=inch)

    styles = getSampleStyleSheet()
    gold = colors.HexColor("#F0A500")
    dark = colors.HexColor("#1a1a1a")

    title_style = ParagraphStyle("BrandTitle",
        fontSize=24, textColor=gold, alignment=1,
        spaceAfter=4, fontName="Helvetica-Bold", leading=28)
    sub_style = ParagraphStyle("BrandSub",
        fontSize=9, textColor=colors.grey, alignment=1, spaceAfter=20)
    meta_style = ParagraphStyle("Meta",
        fontSize=11, textColor=dark, spaceAfter=6)
    heading_style = ParagraphStyle("SectionHead",
        fontSize=14, textColor=gold, fontName="Helvetica-Bold",
        spaceBefore=16, spaceAfter=8)
    body_style = ParagraphStyle("Body",
        fontSize=11, textColor=dark, leading=18, spaceAfter=6)

    story = []
    story.append(Paragraph("Entrepreneur Intelligence AI™", title_style))
    story.append(Paragraph("Built with ❤️ by DOKA CHARLES DANIEL", sub_style))
    story.append(HRFlowable(width="100%", thickness=1, color=gold, spaceAfter=14))

    story.append(Paragraph(f"<b>Module:</b>  {module_label}", meta_style))
    story.append(Paragraph(f"<b>Date:</b>  {datetime.now().strftime('%B %d, %Y  %H:%M')}", meta_style))
    story.append(HRFlowable(width="100%", thickness=0.5, color=colors.lightgrey, spaceAfter=10))

    story.append(Paragraph("Your Prompt", heading_style))
    story.append(Paragraph(user_input.replace("\n", "<br/>"), body_style))
    story.append(HRFlowable(width="100%", thickness=0.5, color=colors.lightgrey, spaceAfter=10))

    story.append(Paragraph("AI Response", heading_style))
    for line in result.split("\n"):
        if line.strip():
            safe = line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            story.append(Paragraph(safe, body_style))
        else:
            story.append(Spacer(1, 6))

    story.append(HRFlowable(width="100%", thickness=1, color=gold, spaceBefore=20, spaceAfter=8))
    story.append(Paragraph(
        "Entrepreneur Intelligence AI™  ·  DOKA CHARLES DANIEL  ·  All rights reserved  ·  2025",
        ParagraphStyle("Footer", fontSize=8, textColor=colors.grey, alignment=1)
    ))

    doc.build(story)
    return buf.getvalue()


# ─────────────────────────────────────────────
#  TOP NAV
# ─────────────────────────────────────────────
st.markdown(f"""
<div style="background:#0d0d0d; border-bottom:1px solid rgba(240,165,0,0.25);
            padding:16px 0 14px; margin-bottom:12px;
            display:flex; align-items:center; justify-content:space-between;">
  <div>
    <div style="font-family:'Bebas Neue',sans-serif; font-size:28px;
                letter-spacing:5px; color:{GOLD};
                text-shadow:0 0 20px rgba(240,165,0,0.3);">
      ENTREPRENEUR INTELLIGENCE {BRAND_NAME}
    </div>
    <div style="font-family:'JetBrains Mono',monospace; font-size:11px;
                letter-spacing:3px; text-transform:uppercase;
                color:rgba(245,240,232,0.35); margin-top:3px;">
      {BRAND_TAGLINE} {BRAND_AUTHOR}
    </div>
  </div>
  <div style="font-family:'JetBrains Mono',monospace; font-size:11px;
              letter-spacing:2px; color:rgba(240,165,0,0.3);">
    AI PLATFORM · 2025
  </div>
</div>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────
#  HOME PAGE
# ─────────────────────────────────────────────
def render_home():
    st.markdown(f"""
    <div style="text-align:center; padding:56px 0 48px;">
      <div style="display:inline-block; border:1px solid {GOLD}; color:{GOLD};
                  font-family:'JetBrains Mono',monospace; font-size:12px;
                  letter-spacing:4px; padding:6px 20px; margin-bottom:28px; border-radius:2px;">
        ✦ AI-Powered Entrepreneurship Platform
      </div>
      <div style="font-family:'Bebas Neue',sans-serif;
                  font-size:clamp(64px,10vw,108px); line-height:0.92;
                  letter-spacing:4px; margin-bottom:24px; color:#F5F0E8;">
        BUILT FOR<br>
        <span style="color:{GOLD}; text-shadow:0 0 40px rgba(240,165,0,0.35);">FOUNDERS</span>
      </div>
      <p style="font-size:18px; color:rgba(245,240,232,0.45); max-width:480px;
                margin:0 auto; line-height:1.75; font-weight:300;">
        Eight AI engines. One platform.<br>From idea to market — in minutes.
      </p>
    </div>
    <div class="gold-line"></div>
    """, unsafe_allow_html=True)

    for i, (key, mod) in enumerate(MODULES.items(), 1):
        st.markdown(f"""
        <div class="card">
          <div class="card-num">{str(i).zfill(2)}</div>
          <div class="card-icon">{mod['icon']}</div>
          <div class="card-title">{mod['label']}</div>
          <div class="card-tag">{mod['tagline']}</div>
          <div class="card-model">Model: {mod['model']}</div>
        </div>
        """, unsafe_allow_html=True)
        if st.button(f"Launch {mod['label']} →", key=f"btn_{key}"):
            st.session_state.page = key
            st.session_state.result = ""
            st.rerun()

    st.markdown(f"""
    <div class="brand-footer">
      <div class="footer-tm">ENTREPRENEUR INTELLIGENCE {BRAND_NAME}</div>
      <div class="footer-by">
        {BRAND_TAGLINE}
        <span style="color:{GOLD};">{BRAND_AUTHOR}</span>
        &nbsp;·&nbsp; All rights reserved &nbsp;·&nbsp; 2025
      </div>
    </div>
    """, unsafe_allow_html=True)


# ─────────────────────────────────────────────
#  MODULE PAGE
# ─────────────────────────────────────────────
def render_module(key: str):
    mod = MODULES[key]

    col1, col2 = st.columns([1, 6])
    with col1:
        if st.button("← Back"):
            st.session_state.page = "home"
            st.session_state.result = ""
            st.rerun()
    with col2:
        st.markdown(
            f'<div class="mono" style="color:{GOLD}; padding-top:10px; font-size:13px;">'
            f'{mod["icon"]}  {mod["label"]}</div>',
            unsafe_allow_html=True,
        )

    st.markdown(f"""
    <div class="gold-line"></div>
    <h2 style="font-size:clamp(40px,5vw,68px); margin:0 0 8px;">
      {mod['label'].upper()}
    </h2>
    <p style="color:rgba(245,240,232,0.45); font-size:16px; margin:0 0 8px;">
      {mod['tagline']}
    </p>
    <div class="mono" style="color:rgba(240,165,0,0.4); margin-bottom:4px; font-size:11px;">
      Model → {mod['model']}
    </div>
    <div class="gold-line"></div>
    """, unsafe_allow_html=True)

    user_input = st.text_area(
        label="prompt",
        placeholder=mod["placeholder"],
        height=190,
        label_visibility="collapsed",
        key=f"input_{key}",
    )

    col_a, col_b = st.columns([4, 1])
    with col_a:
        st.markdown(
            '<div class="mono" style="color:rgba(255,255,255,0.2); padding-top:14px; font-size:11px;">'
            'Powered by Hugging Face Free Inference API</div>',
            unsafe_allow_html=True,
        )
    with col_b:
        generate = st.button("Generate →", key=f"gen_{key}", type="primary")

    if generate:
        if not user_input.strip():
            st.warning("Please enter your prompt first.")
        else:
            st.session_state.result = ""
            with st.spinner("AI is analyzing..."):
                st.session_state.result = call_hf(key, user_input.strip())

    if st.session_state.result:
        st.markdown(
            f'<div class="mono" style="color:{GOLD}; margin-top:32px; margin-bottom:12px; font-size:12px;">'
            f'▸  AI Response</div>',
            unsafe_allow_html=True,
        )
        st.markdown(
            f'<div class="result-box">{st.session_state.result}</div>',
            unsafe_allow_html=True,
        )

        # ── Download buttons ──
        st.markdown("<br>", unsafe_allow_html=True)
        prompt_val = st.session_state.get(f"input_{key}", "")
        col_w, col_p, col_t = st.columns(3)

        with col_w:
            if DOCX_OK:
                word_bytes = generate_word(mod["label"], prompt_val, st.session_state.result)
                st.download_button(
                    "📄 Download Word",
                    data=word_bytes,
                    file_name=f"{key}_response.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            else:
                st.caption("Run: `pip install python-docx`")

        with col_p:
            if PDF_OK:
                pdf_bytes = generate_pdf(mod["label"], prompt_val, st.session_state.result)
                st.download_button(
                    "📑 Download PDF",
                    data=pdf_bytes,
                    file_name=f"{key}_response.pdf",
                    mime="application/pdf",
                )
            else:
                st.caption("Run: `pip install reportlab`")

        with col_t:
            st.download_button(
                "📝 Download TXT",
                data=st.session_state.result,
                file_name=f"{key}_response.txt",
                mime="text/plain",
            )

    st.markdown(f"""
    <div class="brand-footer" style="margin-top:48px;">
      <div class="footer-tm">ENTREPRENEUR INTELLIGENCE {BRAND_NAME}</div>
      <div class="footer-by">
        {BRAND_TAGLINE}
        <span style="color:{GOLD};">{BRAND_AUTHOR}</span>
        &nbsp;·&nbsp; All rights reserved &nbsp;·&nbsp; 2025
      </div>
    </div>
    """, unsafe_allow_html=True)


# ─────────────────────────────────────────────
#  ROUTER
# ─────────────────────────────────────────────
if st.session_state.page == "home":
    render_home()
elif st.session_state.page in MODULES:
    render_module(st.session_state.page)
