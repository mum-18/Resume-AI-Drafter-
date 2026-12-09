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

