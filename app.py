import streamlit as st
from docx import Document
from docx.shared import Pt
from io import BytesIO
import re

st.set_page_config(page_title="ATS Resume Builder", page_icon="📄")
st.title("📄 ATS‑Friendly Resume Builder")
st.markdown("Fill in your details. The resume will be formatted perfectly for any job scanner.")

with st.form("resume_form"):
    st.subheader("Contact Information")
    col1, col2 = st.columns(2)
    with col1:
        first = st.text_input("First Name")
        last = st.text_input("Last Name")
    with col2:
        city = st.text_input("City, State, Country")
        phone = st.text_input("Phone Number")
        email = st.text_input("Email")
        linkedin = st.text_input("LinkedIn URL")

    st.subheader("Professional Summary")
    summary = st.text_area("Write 3‑4 sentences (include keywords from job description)")

    st.subheader("Core Competencies (one per line)")
    skills = st.text_area("List 6 skills, one per line", height=150)

    st.subheader("Work Experience")
    job_titles = st.text_input("Job titles (separate with | )", help="e.g. Project Manager | Junior Dev")
    companies = st.text_input("Companies (separate with | )")
    locations = st.text_input("Locations (separate with | )")
    start_dates = st.text_input("Start dates (MM/YYYY) separated with |")
    end_dates = st.text_input("End dates (or 'Present') separated with |")
    bullets = st.text_area("Bullet points for each job (use JOB1: bullet1; bullet2 | JOB2: bullet1)", height=200,
                           help="Example: JOB1: Increased sales by 20%; Led team of 5 | JOB2: Created reports")

    st.subheader("Education")
    degree = st.text_input("Degree (e.g. Bachelor of Science in Biology)")
    university = st.text_input("University Name")
    uni_location = st.text_input("University Location")
    grad_year = st.text_input("Year of graduation")

    st.subheader("Certifications (one per line)")
    certs = st.text_area("Certification – Issuer, Year (one per line)", height=100)

    submitted = st.form_submit_button("📥 Download ATS Resume")

def sanitize_text(text):
    return re.sub(r'\s+', ' ', text).strip()

def create_docx(data):
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Arial'
    style.font.size = Pt(11)

    # Contact
    doc.add_paragraph(f"{data['first']} {data['last']}")
    doc.add_paragraph(f"{data['city']} | {data['phone']} | {data['email']} | {data['linkedin']}")
    doc.add_paragraph()

    doc.add_heading('PROFESSIONAL SUMMARY', level=1)
    doc.add_paragraph(sanitize_text(data['summary']))

    doc.add_heading('CORE COMPETENCIES', level=1)
    p = doc.add_paragraph()
    for skill in data['skills']:
        if skill.strip():
            p.add_run(f"• {skill.strip()}\n")

    doc.add_heading('WORK EXPERIENCE', level=1)
    for job in data['jobs']:
        doc.add_paragraph(job['title'], style='Heading 2')
        doc.add_paragraph(f"{job['company']} – {job['location']}")
        doc.add_paragraph(f"{job['start']} – {job['end']}")
        for bullet in job['bullets']:
            if bullet.strip():
                doc.add_paragraph(f"• {bullet.strip()}", style='List Bullet')
        doc.add_paragraph()

    doc.add_heading('EDUCATION', level=1)
    doc.add_paragraph(f"{data['degree']}")
    doc.add_paragraph(f"{data['university']} – {data['uni_location']} | {data['grad_year']}")

    if data['certs']:
        doc.add_heading('CERTIFICATIONS', level=1)
        for cert in data['certs']:
            doc.add_paragraph(f"• {cert.strip()}", style='List Bullet')

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

if submitted:
    # Parse inputs
    skills_list = [s.strip() for s in skills.split('\n') if s.strip()][:6]
    while len(skills_list) < 6:
        skills_list.append("")

    # Parse jobs
    titles = [t.strip() for t in job_titles.split('|')] if job_titles else []
    companies_list = [c.strip() for c in companies.split('|')] if companies else []
    locations_list = [l.strip() for l in locations.split('|')] if locations else []
    starts = [s.strip() for s in start_dates.split('|')] if start_dates else []
    ends = [e.strip() for e in end_dates.split('|')] if end_dates else []

    # Parse bullet points
    job_bullets = []
    raw_bullet_sections = [b.strip() for b in bullets.split('|')] if bullets else []
    for sec in raw_bullet_sections:
        if ':' in sec:
            _, bullet_text = sec.split(':', 1)
            bullets_list = [b.strip() for b in bullet_text.split(';') if b.strip()]
        else:
            bullets_list = [sec.strip()] if sec.strip() else []
        job_bullets.append(bullets_list)

    jobs = []
    max_len = max(len(titles), len(companies_list), len(locations_list), len(starts), len(ends))
    for i in range(max_len):
        jobs.append({
            'title': titles[i] if i < len(titles) else "",
            'company': companies_list[i] if i < len(companies_list) else "",
            'location': locations_list[i] if i < len(locations_list) else "",
            'start': starts[i] if i < len(starts) else "",
            'end': ends[i] if i < len(ends) else "",
            'bullets': job_bullets[i] if i < len(job_bullets) else []
        })

    certs_list = [c.strip() for c in certs.split('\n') if c.strip()]

    data = {
        'first': first, 'last': last, 'city': city, 'phone': phone, 'email': email, 'linkedin': linkedin,
        'summary': summary,
        'skills': skills_list,
        'jobs': jobs,
        'degree': degree, 'university': university, 'uni_location': uni_location, 'grad_year': grad_year,
        'certs': certs_list
    }

    docx_buffer = create_docx(data)
    st.success("✅ Resume ready!")
    st.download_button(
        label="📄 Download your ATS‑friendly resume (DOCX)",
        data=docx_buffer,
        file_name="ATS_Resume.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  )
