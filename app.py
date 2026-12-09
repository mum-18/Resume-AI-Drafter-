import os
import re
import io
import json
from datetime import datetime

import streamlit as st
from groq import Groq
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable
import fitz


# ----------------------------- Configuration -----------------------------
MODEL = "openai/gpt-oss-120b"
MAX_UPLOAD_MB = 10

# Application login credentials requested by the owner.
# IMPORTANT: Do not publish this file in a public GitHub repository.
APP_USERNAME = "MUM-18"
APP_PASSWORD = "4589@,12"

st.set_page_config(
    page_title="CareerCraft AI | Resume Studio",
    page_icon="✦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ----------------------------- Styling ------------------------------------
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=Manrope:wght@500;600;700;800&display=swap');
    html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }
    .stApp { background: linear-gradient(135deg, #f7f9ff 0%, #f4f7fb 55%, #eef3fb 100%); }
    [data-testid="stSidebar"] { background: #101b35; }
    [data-testid="stSidebar"] * { color: #eef3ff !important; }
    .hero {
        padding: 30px 34px; border-radius: 22px; color: white;
        background: linear-gradient(115deg, #142342 0%, #244b82 58%, #3979b9 100%);
        margin-bottom: 22px; box-shadow: 0 12px 32px rgba(24,55,100,.14);
    }
    .hero h1 { font-family: Manrope,sans-serif; font-size: 34px; margin: 0 0 8px 0; }
    .hero p { color: #dce9ff; margin: 0; font-size: 15px; }
    .eyebrow { text-transform: uppercase; letter-spacing: 2px; font-size: 11px; font-weight: 800; color: #84b8ff; }
    .section-card {
        background: white; border: 1px solid #e5ebf5; border-radius: 16px;
        padding: 18px 20px; margin: 8px 0 16px 0; box-shadow: 0 4px 18px rgba(24,49,88,.04);
    }
    .metric-card {
        background: white; border: 1px solid #e5ebf5; border-radius: 15px;
        padding: 17px 18px; box-shadow: 0 4px 18px rgba(24,49,88,.04);
    }
    .metric-label { color: #73819a; font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: .8px; }
    .metric-value { color: #152747; font-family: Manrope,sans-serif; font-size: 26px; font-weight: 800; margin-top: 4px; }
    .muted { color: #6c7890; font-size: 13px; }
    div.stButton > button, div.stDownloadButton > button {
        border-radius: 10px; min-height: 43px; font-weight: 700; border: 0;
    }
    div.stButton > button[kind="primary"] { background: #245da5; }
    h1,h2,h3 { font-family: Manrope,sans-serif; color: #172744; }
    .stTabs [data-baseweb="tab"] { font-weight: 700; }
    </style>
    """,
    unsafe_allow_html=True,
)


# ----------------------------- Login --------------------------------------
if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False

if not st.session_state["authenticated"]:
    st.markdown(
        """
        <div class="hero">
          <div class="eyebrow">CAREERCRAFT AI · SECURE ACCESS</div>
          <h1>Welcome back.</h1>
          <p>Sign in to access your professional career workspace.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    left, center, right = st.columns([1, 1.15, 1])
    with center:
        st.markdown("### Sign in")
        with st.form("login_form"):
            entered_username = st.text_input("Username")
            entered_password = st.text_input("Password", type="password")
            login_clicked = st.form_submit_button(
                "Sign in", type="primary", use_container_width=True
            )
        if login_clicked:
            if (
                entered_username == APP_USERNAME
                and entered_password == APP_PASSWORD
            ):
                st.session_state["authenticated"] = True
                st.rerun()
            else:
                st.error("Incorrect username or password.")
        st.caption("Authorized users only.")
    st.stop()


# ----------------------------- Helpers ------------------------------------
def get_api_key():
    key = os.getenv("GROQ_API_KEY", "").strip()
    try:
        key = st.secrets.get("GROQ_API_KEY", key).strip()
    except Exception:
        pass
    return key


def call_ai(system_prompt, user_prompt, temperature=0.35, max_tokens=5000):
    """Call the configured Groq model and return its text response."""
    api_key = get_api_key()
    if not api_key:
        raise RuntimeError(
            "Groq API key not found. Add GROQ_API_KEY to your environment or Streamlit Secrets."
        )
    client = Groq(api_key=api_key)
    response = client.chat.completions.create(
        model=MODEL,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        temperature=temperature,
        max_tokens=max_tokens,
    )
    content = response.choices[0].message.content
    if not content or not content.strip():
        raise RuntimeError("The AI returned an empty response. Please try again.")
    return content.strip()


def safe_text(value):
    return str(value or "").strip()


def split_lines(value):
    return [x.strip(" •-\t") for x in (value or "").splitlines() if x.strip(" •-\t")]


def extract_resume(uploaded_file):
    if uploaded_file is None:
        return ""
    if uploaded_file.size > MAX_UPLOAD_MB * 1024 * 1024:
        raise ValueError(f"Please upload a file smaller than {MAX_UPLOAD_MB} MB.")
    raw = uploaded_file.getvalue()
    name = uploaded_file.name.lower()
    if name.endswith(".pdf"):
        doc = fitz.open(stream=raw, filetype="pdf")
        text = "\n".join(page.get_text("text") for page in doc)
        doc.close()
        return text.strip()
    if name.endswith(".docx"):
        doc = Document(io.BytesIO(raw))
        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                parts.append(" | ".join(cell.text for cell in row.cells))
        return "\n".join(parts).strip()
    raise ValueError("Unsupported file. Upload a PDF or DOCX document.")


def make_resume_text(profile, template="Minimal ATS"):
    name = safe_text(profile.get("name"))
    lines = [name.upper()]
    contact = " | ".join(
        x for x in [
            safe_text(profile.get("email")),
            safe_text(profile.get("phone")),
            safe_text(profile.get("location")),
            safe_text(profile.get("linkedin")),
            safe_text(profile.get("portfolio")),
        ] if x
    )
    if contact:
        lines.append(contact)
    sections = [
        ("PROFESSIONAL SUMMARY", profile.get("summary")),
        ("CORE SKILLS", profile.get("skills")),
        ("PROFESSIONAL EXPERIENCE", profile.get("experience")),
        ("EDUCATION", profile.get("education")),
        ("PROJECTS", profile.get("projects")),
        ("CERTIFICATIONS & TRAINING", profile.get("certifications")),
        ("AWARDS & ADDITIONAL INFORMATION", profile.get("additional")),
    ]
    for heading, content in sections:
        if safe_text(content):
            lines.extend(["", heading, safe_text(content)])
    return "\n".join(lines).strip()


def clean_for_pdf(text):
    return (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace("\n", "<br/>"))


def build_docx(content, title="Professional Document"):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.72)
    section.right_margin = Inches(0.72)
    normal = doc.styles["Normal"]
    normal.font.name = "Aptos"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGBColor(40, 51, 70)
    lines = content.splitlines()
    first_nonempty = next((i for i, line in enumerate(lines) if line.strip()), None)
    for i, line in enumerate(lines):
        stripped = line.strip()
        if not stripped:
            doc.add_paragraph("")
            continue
        if i == first_nonempty:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(stripped)
            r.bold = True
            r.font.name = "Aptos Display"
            r.font.size = Pt(20)
            r.font.color.rgb = RGBColor(27, 67, 116)
        elif (stripped.isupper() and len(stripped) < 55) or stripped.endswith(":"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(9)
            p.paragraph_format.space_after = Pt(3)
            r = p.add_run(stripped)
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.color.rgb = RGBColor(35, 91, 151)
        elif stripped.startswith(("-", "•", "▪")):
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(2)
            p.add_run(stripped.lstrip("-•▪ "))
        else:
            p = doc.add_paragraph(stripped)
            p.paragraph_format.space_after = Pt(3)
    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output.getvalue()


def build_pdf(content, title="Professional Document"):
    output = io.BytesIO()
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="ResumeName", parent=styles["Title"], fontName="Helvetica-Bold",
        fontSize=19, leading=23, textColor=colors.HexColor("#1b4374"),
        alignment=TA_CENTER, spaceAfter=8,
    ))
    styles.add(ParagraphStyle(
        name="ResumeSection", parent=styles["Heading2"], fontName="Helvetica-Bold",
        fontSize=10, leading=13, textColor=colors.HexColor("#245d99"),
        spaceBefore=10, spaceAfter=4,
    ))
    styles.add(ParagraphStyle(
        name="ResumeBody", parent=styles["BodyText"], fontName="Helvetica",
        fontSize=8.8, leading=12, textColor=colors.HexColor("#283346"),
        spaceAfter=4,
    ))
    story = []
    lines = content.splitlines()
    first_nonempty = next((i for i, line in enumerate(lines) if line.strip()), None)
    for i, line in enumerate(lines):
        stripped = line.strip()
        if not stripped:
            story.append(Spacer(1, 3))
        elif i == first_nonempty:
            story.append(Paragraph(clean_for_pdf(stripped), styles["ResumeName"]))
        elif (stripped.isupper() and len(stripped) < 55) or stripped.endswith(":"):
            story.append(Paragraph(clean_for_pdf(stripped), styles["ResumeSection"]))
            story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#dce5f0")))
        else:
            if stripped.startswith(("-", "•", "▪")):
                stripped = "&#8226; " + stripped.lstrip("-•▪ ")
            story.append(Paragraph(clean_for_pdf(stripped), styles["ResumeBody"]))
    pdf = SimpleDocTemplate(
        output, pagesize=A4, rightMargin=17*mm, leftMargin=17*mm,
        topMargin=15*mm, bottomMargin=15*mm, title=title,
    )
    pdf.build(story)
    output.seek(0)
    return output.getvalue()


def download_pair(content, filename):
    safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", filename).strip("_") or "document"
    c1, c2 = st.columns(2)
    with c1:
        st.download_button(
            "⬇ Download Word (.docx)", build_docx(content),
            file_name=f"{safe_name}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    with c2:
        st.download_button(
            "⬇ Download PDF", build_pdf(content),
            file_name=f"{safe_name}.pdf", mime="application/pdf",
            use_container_width=True,
        )


def ai_panel(title, system, prompt, filename, temperature=0.35, max_tokens=5000):
    with st.spinner("Creating your professional content..."):
        try:
            result = call_ai(system, prompt, temperature, max_tokens)
            st.session_state["last_output"] = result
            st.session_state["last_output_title"] = title
            st.success(f"{title} is ready.")
        except Exception as exc:
            st.error(str(exc))
            return
    st.markdown("### Your result")
    st.text_area("Review and edit your generated content", value=result, height=430, key=f"output_{filename}")
    download_pair(result, filename)


SYSTEM_BASE = """You are a senior resume strategist, executive career coach, ATS-aware recruiter,
and professional business writer. Produce accurate, polished, natural and specific content.
Use only facts supplied by the user. Never invent employers, dates, degrees, certifications,
skills, metrics, awards, responsibilities or achievements. If a metric is missing, do not
fabricate one; use a clear non-numeric accomplishment or mark a concise [ADD VERIFIED RESULT]
placeholder only when genuinely necessary. Avoid clichés, inflated claims and robotic wording.
Use clear headings and concise bullet points. Make the result easy to copy into a document."""


# ----------------------------- Session state -------------------------------
defaults = {
    "resume_text": "",
    "generated_resume": "",
    "generated_cover": "",
    "activities": [],
    "dark_mode": False,
}
for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value

# ----------------------------- Sidebar ------------------------------------
with st.sidebar:
    st.markdown("## ✦ CareerCraft AI")
    st.caption("Your professional career studio")
    st.markdown("---")
    page = st.radio(
        "WORKSPACE",
        [
            "Dashboard", "Resume Builder", "Resume Analyzer", "ATS Optimizer",
            "Cover Letter", "Writing Assistant", "LinkedIn Optimizer",
            "Job Description", "Interview Prep",
        ],
        label_visibility="collapsed",
    )
    st.markdown("---")
    st.markdown("**AI engine**")
    st.code(MODEL, language="text")
    key_present = bool(get_api_key())
    st.caption("API key configured ✓" if key_present else "API key not configured")
    st.markdown("---")
    if st.button("Log out", use_container_width=True):
        st.session_state["authenticated"] = False
        st.rerun()
    if st.button("Clear session data", use_container_width=True):
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.rerun()
    st.caption("Your resume content stays in this active session only. Download files you want to keep.")

# ----------------------------- Header -------------------------------------
st.markdown(
    """
    <div class="hero">
      <div class="eyebrow">CAREERCRAFT AI · CAREER DOCUMENT STUDIO</div>
      <h1>Make your next move count.</h1>
      <p>Create a compelling resume, tailor every application, and walk into interviews prepared.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ----------------------------- Dashboard ----------------------------------
if page == "Dashboard":
    st.subheader("Your career workspace")
    st.write("Everything you need to present your experience with clarity and confidence.")
    a, b, c = st.columns(3)
    metrics = [
        ("Resume drafts", int(bool(st.session_state.get("generated_resume")))),
        ("Cover letters", int(bool(st.session_state.get("generated_cover")))),
        ("Session activities", len(st.session_state["activities"])),
    ]
    for col, (label, value) in zip([a, b, c], metrics):
        with col:
            st.markdown(
                f'<div class="metric-card"><div class="metric-label">{label}</div>'
                f'<div class="metric-value">{value}</div></div>',
                unsafe_allow_html=True,
            )
    st.markdown("### Explore your tools")
    cards = [
        ("✦ Resume Builder", "Build a polished resume from your career details."),
        ("⌕ Resume Analyzer", "Review an existing resume and identify improvements."),
        ("◎ ATS Optimizer", "Tailor your resume to a specific vacancy."),
        ("✉ Cover Letter", "Create a focused, personalized application letter."),
        ("↗ LinkedIn Optimizer", "Strengthen your headline, About and experience sections."),
        ("◇ Interview Prep", "Prepare role-specific questions and answer frameworks."),
    ]
    cols = st.columns(3)
    for i, (heading, desc) in enumerate(cards):
        with cols[i % 3]:
            st.markdown(f'<div class="section-card"><h3>{heading}</h3><p class="muted">{desc}</p></div>', unsafe_allow_html=True)
    if st.session_state["activities"]:
        st.markdown("### Recent activity")
        for activity in reversed(st.session_state["activities"][-8:]):
            st.write("• " + activity)

# ----------------------------- Resume Builder -----------------------------
elif page == "Resume Builder":
    st.subheader("Build your professional resume")
    st.write("Enter your details. Use one item per line for skills, roles, education or achievements.")
    with st.form("resume_form"):
        st.markdown("#### 01 · Contact details")
        c1, c2 = st.columns(2)
        name = c1.text_input("Full name *")
        email = c2.text_input("Professional email")
        phone = c1.text_input("Phone number")
        location = c2.text_input("City, Country")
        linkedin = c1.text_input("LinkedIn URL")
        portfolio = c2.text_input("Portfolio / Website URL")

        st.markdown("#### 02 · Career direction")
        c1, c2, c3 = st.columns(3)
        target_role = c1.text_input("Target job title *")
        industry = c2.text_input("Industry")
        experience_level = c3.selectbox("Career level", ["Student", "Fresh graduate", "Entry-level", "Mid-career", "Senior", "Manager", "Executive"])
        summary = st.text_area("Professional summary / career highlights", height=95, placeholder="Describe your background, strengths and career focus...")
        st.markdown("#### 03 · Experience & qualifications")
        experience = st.text_area("Work experience (latest first)", height=190, placeholder="Job Title | Company | Dates\n• Responsibilities and verified achievements\n• Tools, scope or outcomes...")
        education = st.text_area("Education", height=105, placeholder="Degree | Institution | Graduation year\nRelevant coursework, honors or GPA (optional)")
        skills = st.text_area("Skills (one per line or comma-separated)", height=90)
        projects = st.text_area("Projects", height=85)
        certifications = st.text_area("Certifications & training", height=75)
        additional = st.text_area("Awards, languages, volunteering or other relevant details", height=75)
        c1, c2 = st.columns(2)
        resume_type = c1.selectbox("Resume structure", ["Chronological", "Combination", "Functional"])
        template = c2.selectbox("Visual template", ["Minimal ATS", "Modern Professional", "Corporate Classic", "Executive Professional", "Fresh Graduate", "Technical Specialist"])
        submitted = st.form_submit_button("✦ Generate my resume", type="primary", use_container_width=True)

    if submitted:
        if not safe_text(name) or not safe_text(target_role):
            st.warning("Please enter your full name and target job title.")
        else:
            profile = {
                "name": name, "email": email, "phone": phone, "location": location,
                "linkedin": linkedin, "portfolio": portfolio, "summary": summary,
                "experience": experience, "education": education, "skills": skills,
                "projects": projects, "certifications": certifications, "additional": additional,
            }
            source = make_resume_text(profile, template)
            prompt = f"""Create a polished {resume_type.lower()} resume for the target role: {target_role}.
Industry: {industry or 'Not specified'}
Career level: {experience_level}
Preferred visual style: {template}
Candidate information (treat as the only source of truth):
{source}

Output a clean, ATS-friendly resume in plain text with strong section headings and concise bullets.
Keep all dates, names and facts accurate. Do not add a photo, age, marital status, national ID,
references or unrelated personal information. Do not invent measurable outcomes."""
            with st.spinner("Building your resume..."):
                try:
                    result = call_ai(SYSTEM_BASE, prompt, max_tokens=5000)
                    st.session_state["generated_resume"] = result
                    st.session_state["resume_text"] = result
                    st.session_state["activities"].append(f"Resume generated for {target_role} · {datetime.now():%d %b %Y %H:%M}")
                    st.success("Your resume draft is ready.")
                except Exception as exc:
                    st.error(str(exc))
    if st.session_state.get("generated_resume"):
        st.markdown("### Resume preview")
        edited = st.text_area("Review and edit your resume", st.session_state["generated_resume"], height=480, key="resume_editor")
        st.session_state["generated_resume"] = edited
        download_pair(edited, "CareerCraft_Resume")

# ----------------------------- Resume Analyzer ----------------------------
elif page == "Resume Analyzer":
    st.subheader("Resume review & analysis")
    st.write("Upload a PDF or DOCX resume. Your file is processed for this session and is not saved as a permanent profile.")
    uploaded = st.file_uploader("Upload your resume", type=["pdf", "docx"], key="analyzer_upload")
    if uploaded:
        try:
            extracted = extract_resume(uploaded)
            if not extracted:
                st.warning("No readable text was found. This may be a scanned PDF. Try a text-based PDF or DOCX.")
            else:
                st.session_state["resume_text"] = extracted
                st.success(f"Extracted approximately {len(extracted.split())} words.")
        except Exception as exc:
            st.error(str(exc))
    resume_input = st.text_area("Resume text (you can also paste it here)", st.session_state.get("resume_text", ""), height=260)
    if st.button("Analyze my resume", type="primary", use_container_width=True):
        if len(resume_input.strip()) < 80:
            st.warning("Please provide more resume content for a meaningful review.")
        else:
            prompt = f"""Review this resume as an experienced recruiter and ATS-aware resume coach.
Return:
1. Overall quality score /100 with a short explanation and a reminder that this is an advisory assessment, not an actual ATS result.
2. Section-by-section assessment (summary, experience, education, skills, formatting/readability, ATS clarity).
3. Strengths.
4. Gaps and risks.
5. Grammar and wording issues with suggested corrections.
6. Ten prioritized, practical improvements.
7. Three examples of improved bullets using only facts already present.
Do not infer missing facts or fabricate a score rationale.

RESUME:
{resume_input}"""
            ai_panel("Resume analysis", SYSTEM_BASE, prompt, "Resume_Analysis", max_tokens=4500)
            st.session_state["activities"].append(f"Resume analyzed · {datetime.now():%d %b %Y %H:%M}")

# ----------------------------- ATS Optimizer -------------------------------
elif page == "ATS Optimizer":
    st.subheader("Tailor your resume to a job")
    c1, c2 = st.columns(2)
    with c1:
        resume = st.text_area("Paste your current resume", st.session_state.get("resume_text", ""), height=300)
    with c2:
        job = st.text_area("Paste the complete job description", height=300)
    if st.button("◎ Optimize for this vacancy", type="primary", use_container_width=True):
        if len(resume.strip()) < 80 or len(job.strip()) < 80:
            st.warning("Please provide both a resume and a detailed job description.")
        else:
            prompt = f"""Compare the candidate resume with the job description.
First provide an explainable match score /100, showing the criteria and weights used
(e.g. skills, experience, education/certifications, responsibilities). Make clear it is
an indicative assessment, not a real ATS system or hiring prediction.
Then provide:
- Role requirements and priority keywords.
- Matching evidence already present in the resume.
- Missing or unclear requirements (do not assume the candidate has them).
- Honest skill gaps.
- Specific recommendations.
- Rewritten professional summary and relevant experience bullets using only verified facts.
- A complete tailored ATS-friendly resume.
Never add keywords, qualifications or experience the candidate has not supplied.

RESUME:
{resume}

JOB DESCRIPTION:
{job}"""
            ai_panel("ATS optimization", SYSTEM_BASE, prompt, "ATS_Optimized_Resume", max_tokens=6500)
            st.session_state["activities"].append(f"ATS optimization completed · {datetime.now():%d %b %Y %H:%M}")

# ----------------------------- Cover Letter -------------------------------
elif page == "Cover Letter":
    st.subheader("Create a tailored cover letter")
    with st.form("cover_form"):
        c1, c2 = st.columns(2)
        candidate = c1.text_input("Candidate name *")
        role = c2.text_input("Position applying for *")
        company = c1.text_input("Company name *")
        hiring_manager = c2.text_input("Hiring manager (optional)")
        tone = st.selectbox("Writing tone", ["Formal and professional", "Corporate and confident", "Concise and direct", "Persuasive but natural", "Executive-level"])
        job_desc = st.text_area("Job description", height=145)
        evidence = st.text_area("Relevant experience, skills and verified achievements", height=145, placeholder="Share only details you want included.")
        cover_submit = st.form_submit_button("✉ Generate cover letter", type="primary", use_container_width=True)
    if cover_submit:
        if not all([candidate.strip(), role.strip(), company.strip()]):
            st.warning("Please provide candidate name, target position and company.")
        else:
            prompt = f"""Write a customized one-page cover letter in a {tone.lower()} tone.
Candidate: {candidate}
Target position: {role}
Company: {company}
Hiring manager: {hiring_manager or 'Hiring Manager'}
Job description:
{job_desc or 'Not provided'}
Candidate evidence:
{evidence or 'Not provided'}

Use a professional letter format, compelling opening, relevant evidence, clear employer fit,
and concise closing. Do not invent company facts or candidate achievements. If evidence is
limited, write honestly without making unsupported claims. Avoid generic filler."""
            with st.spinner("Writing your cover letter..."):
                try:
                    result = call_ai(SYSTEM_BASE, prompt, max_tokens=2500)
                    st.session_state["generated_cover"] = result
                    st.success("Your cover letter is ready.")
                    st.session_state["activities"].append(f"Cover letter generated for {role} at {company} · {datetime.now():%d %b %Y %H:%M}")
                except Exception as exc:
                    st.error(str(exc))
    if st.session_state.get("generated_cover"):
        edited_cover = st.text_area("Review and edit your cover letter", st.session_state["generated_cover"], height=390, key="cover_editor")
        st.session_state["generated_cover"] = edited_cover
        download_pair(edited_cover, "CareerCraft_Cover_Letter")

# ----------------------------- Writing Assistant --------------------------
elif page == "Writing Assistant":
    st.subheader("Professional writing assistant")
    content = st.text_area("Paste the content you want to improve", height=230)
    action = st.selectbox("What would you like to do?", [
        "Rewrite professionally", "Improve grammar and clarity", "Make it concise",
        "Convert into resume bullet points", "Make it achievement-oriented",
        "Improve professional summary", "Improve job responsibilities",
        "Create strong but truthful accomplishment statements",
    ])
    context = st.text_input("Optional context (target role, industry or seniority)")
    if st.button("Improve my content", type="primary", use_container_width=True):
        if len(content.strip()) < 5:
            st.warning("Please paste some content first.")
        else:
            prompt = f"""Task: {action}
Context: {context or 'Not specified'}
Rewrite the following content. Preserve its meaning and facts. Do not create metrics,
outcomes, responsibilities or qualifications. If an achievement needs a missing metric,
suggest what the user could measure rather than inventing a number.

CONTENT:
{content}"""
            ai_panel("Improved professional content", SYSTEM_BASE, prompt, "Professional_Writing", max_tokens=3000)

# ----------------------------- LinkedIn Optimizer --------------------------
elif page == "LinkedIn Optimizer":
    st.subheader("LinkedIn profile optimizer")
    c1, c2 = st.columns(2)
    with c1:
        linkedin_name = st.text_input("Name")
        linkedin_role = st.text_input("Target role / professional identity")
        linkedin_industry = st.text_input("Industry")
    with c2:
        linkedin_years = st.text_input("Years of experience")
        linkedin_skills = st.text_area("Key skills", height=100)
        linkedin_achievements = st.text_area("Verified achievements and career highlights", height=100)
    background = st.text_area("Career background and experience", height=160)
    if st.button("↗ Optimize my LinkedIn profile", type="primary", use_container_width=True):
        if not linkedin_role.strip() or not (background.strip() or linkedin_skills.strip()):
            st.warning("Please enter a target role and some career information.")
        else:
            prompt = f"""Create a LinkedIn profile content pack for {linkedin_name or 'the candidate'}.
Target role: {linkedin_role}
Industry: {linkedin_industry}
Experience: {linkedin_years}
Skills: {linkedin_skills}
Verified achievements: {linkedin_achievements}
Career background: {background}

Provide 5 headline options, a polished About section, experience description guidance,
a prioritized skills list based on supplied evidence, and a short networking introduction.
Use natural first-person language for About. Do not invent claims, metrics or credentials."""
            ai_panel("LinkedIn profile pack", SYSTEM_BASE, prompt, "LinkedIn_Profile", max_tokens=3500)

# ----------------------------- Job Description ----------------------------
elif page == "Job Description":
    st.subheader("Job description analyzer")
    jd_text = st.text_area("Paste a job advertisement or job description", height=300)
    if st.button("Analyze job description", type="primary", use_container_width=True):
        if len(jd_text.strip()) < 50:
            st.warning("Please paste a more complete job description.")
        else:
            prompt = f"""Analyze this job description and organize the findings under:
1. Role overview and likely seniority.
2. Education and experience requirements.
3. Core responsibilities.
4. Essential technical / functional skills.
5. Soft skills and behavioral expectations.
6. Certifications and tools.
7. ATS keywords grouped by priority.
8. Must-have versus nice-to-have requirements.
9. What a strong candidate should demonstrate.
10. Questions a candidate should clarify with the recruiter.
Only report details stated or reasonably signaled by the supplied text. Mark information not provided.

JOB DESCRIPTION:
{jd_text}"""
            ai_panel("Job description analysis", SYSTEM_BASE, prompt, "Job_Description_Analysis", max_tokens=4000)

# ----------------------------- Interview Prep ------------------------------
elif page == "Interview Prep":
    st.subheader("Interview preparation studio")
    c1, c2 = st.columns(2)
    target = c1.text_input("Target job title *")
    industry = c2.text_input("Industry")
    level = c1.selectbox("Experience level", ["Fresh graduate", "Entry-level", "Mid-career", "Senior", "Manager", "Executive"])
    resume_for_interview = st.text_area("Paste resume or career background", height=170)
    jd_for_interview = st.text_area("Paste job description (optional)", height=170)
    if st.button("◇ Build my interview prep pack", type="primary", use_container_width=True):
        if not target.strip():
            st.warning("Please enter the target job title.")
        else:
            prompt = f"""Prepare a practical interview pack for:
Role: {target}
Industry: {industry}
Level: {level}
Resume/background: {resume_for_interview or 'Not provided'}
Job description: {jd_for_interview or 'Not provided'}

Include:
- 8 role-specific technical/functional questions with answer guidance.
- 6 HR and motivation questions.
- 6 behavioral questions with STAR answer frameworks.
- 4 situational questions.
- Resume-based follow-up questions when evidence is available.
- A preparation checklist.
- 5 thoughtful questions to ask the interviewer.
Do not fabricate the candidate's experiences. For sample answers, use clearly labeled
frameworks and placeholders where personal examples are needed."""
            ai_panel("Interview preparation pack", SYSTEM_BASE, prompt, "Interview_Preparation", max_tokens=5000)

# ----------------------------- Footer --------------------------------------
st.markdown("---")
st.markdown(
    '<p class="muted" style="text-align:center;">CareerCraft AI · Powered by Groq · '
    'AI-generated content should be reviewed for accuracy before submitting an application.</p>',
    unsafe_allow_html=True,
)
