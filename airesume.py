# app.py
import streamlit as st
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.lib.colors import HexColor
from reportlab.lib.utils import ImageReader
from docx import Document
from PIL import Image
import tempfile
import io
import textwrap
import re

# ------------- App config -------------
st.set_page_config(page_title="Modern Blue Resume Builder — Pro", layout="wide")
st.title("📄 Modern Blue Resume Builder — Pro")
st.markdown("Enhanced features: ATS checks, keyword extraction from JD, section reorder, themes, and downloads (PDF/DOCX/TXT).")

# ------------- Helper utils -------------
STOPWORDS = {
    "and","or","the","a","an","with","to","for","in","on","of","by","from","as","is","are","be",
    "experience","knowledge","skills","must","should","will"
}

def simple_keyword_extract(text, top_n=30):
    """Extract candidate keywords from a job description by frequency ignoring stopwords."""
    text = re.sub(r"[^a-zA-Z0-9\s\-+#]", " ", (text or "").lower())
    tokens = [t.strip() for t in re.split(r"\s+", text) if t.strip()]
    freq = {}
    for t in tokens:
        if t in STOPWORDS or len(t) < 2:
            continue
        freq[t] = freq.get(t, 0) + 1
    sorted_items = sorted(freq.items(), key=lambda x: x[1], reverse=True)
    return [w for w,c in sorted_items[:top_n]]

def percent_match(required, provided):
    """Compute % of required keywords present in provided text."""
    req = set([r.lower() for r in required])
    prov = " ".join(provided).lower()
    found = {r for r in req if r in prov}
    pct = int(len(found) / len(req) * 100) if req else 0
    missing = sorted(list(req - found))
    return pct, sorted(list(found)), missing

def ats_score_advanced(details, extracted_jd_keywords=None):
    """Improved ATS heuristics."""
    score = 0
    suggestions = []

    # contact & header
    if details.get("name") and details.get("email") and details.get("phone"):
        score += 15
    else:
        suggestions.append("Add name, email, and phone number.")

    # title
    if details.get("title"):
        score += 5

    # skills
    skills = [s.strip().lower() for s in details.get("skills","").split(",") if s.strip()]
    if skills:
        score += 20
    else:
        suggestions.append("Add a Skills section (comma separated).")

    # education
    if any(d[0].strip() for d in details.get("education", [])):
        score += 15
    else:
        suggestions.append("Add education entries (10th/Degree etc.).")

    # projects
    if any(p[0].strip() for p in details.get("projects", [])):
        score += 10
    else:
        suggestions.append("Add at least one project highlighting tools/results.")

    # experience
    if any(e[0].strip() for e in details.get("experience", [])):
        score += 15
    else:
        suggestions.append("Add internships or experience where possible.")

    # certifications/achievements
    if details.get("certs","").strip() or details.get("achievements","").strip():
        score += 5

    # avoid images in ATS mode
    if details.get("ats_mode") and details.get("profile_pic") is not None:
        score -= 5
        suggestions.append("Remove photo for strict ATS compatibility.")

    # JD keyword overlap (if JD provided)
    if extracted_jd_keywords:
        content_text = " ".join([
            details.get("objective",""),
            details.get("skills",""),
            " ".join([p[1] for p in details.get("projects", [])]),
            " ".join([e[3] for e in details.get("experience", [])])
        ]).lower()
        found_count = sum(1 for k in extracted_jd_keywords if k.lower() in content_text)
        if extracted_jd_keywords:
            match_pct = int(found_count / max(1, len(extracted_jd_keywords)) * 100)
            if match_pct >= 60:
                score += 10
            elif match_pct >= 30:
                score += 5
            else:
                suggestions.append("Add more job-specific keywords from the JD into Skills/Projects/Experience.")

    # clamp
    score = max(0, min(100, score))
    if score >= 85:
        verdict = "Excellent — ATS-ready"
    elif score >= 65:
        verdict = "Good — minor fixes"
    elif score >= 40:
        verdict = "Fair — improve keywords & formatting"
    else:
        verdict = "Poor — needs significant improvements"
    return {"score": score, "verdict": verdict, "suggestions": suggestions}

# ------------- Sidebar Options -------------
with st.sidebar:
    st.header("Builder Options")
    ats_mode = st.checkbox("ATS-friendly mode (no embedded photos recommended)", value=True, key="ats_mode_main")
    theme_choice = st.selectbox("Color theme", ["Modern Blue", "Black & White", "Teal"], key="theme_choice")
    font_choice = st.selectbox("Font (PDF uses base fonts)", ["Helvetica", "Times-Roman", "Courier"], key="font_choice")
    download_name = st.text_input("Output base filename", value="Resume", key="download_name")

# ------------- Input Form -------------
st.subheader("Personal Information")
col1, col2 = st.columns([2,1])
with col1:
    name = st.text_input("Full name", key="name_pro")
    title = st.text_input("Professional title", key="title_pro")
    email = st.text_input("Email", key="email_pro")
    phone = st.text_input("Phone", key="phone_pro")
    location = st.text_input("Location (City, State)", key="loc_pro")
    linkedin = st.text_input("LinkedIn URL", key="linkedin_pro")
    github = st.text_input("GitHub / Portfolio URL", key="github_pro")
with col2:
    profile_pic = st.file_uploader("Profile photo (optional)", type=["png","jpg","jpeg"], key="photo_pro")
    if ats_mode:
        st.caption("Photo will not be embedded in ATS-friendly mode (recommended).")

st.markdown("---")
st.subheader("Summary / Objective")
objective = st.text_area("Short summary (2-4 lines). Use 'Auto-generate' below to create a starting draft.", key="objective_pro", height=100)
if st.button("Auto-generate summary (use title & top skills)", key="auto_sum_btn"):
    # Simple template-based generator
    s_skills = [s.strip() for s in st.session_state.get("skills_pro","").split(",") if s.strip()]
    sample_skills = ", ".join(s_skills[:5])
    auto = f"{title or 'Aspiring professional'} with experience (or strong knowledge) in {sample_skills or 'relevant technologies'}. Proven ability to learn quickly and contribute to team goals. Seeking an opportunity to apply skills in a practical role."
    objective = auto
    st.session_state["objective_pro"] = auto
    st.success("Auto-summary generated — edit as needed.")

st.markdown("---")
st.subheader("Skills")
skills = st.text_area("Enter skills separated by commas (e.g., Python, SQL, Excel)", key="skills_pro", height=80)

# ------------- Job Description / Keyword extractor -------------
st.markdown("---")
st.subheader("Job Description — Keyword Extractor (optional)")
jd_text = st.text_area("Paste job description here to extract keywords and compute match %", key="jd_text", height=160)
if st.button("Extract keywords from JD", key="extract_jd_btn"):
    jd_keywords = simple_keyword_extract(jd_text, top_n=40)
    st.session_state["jd_keywords"] = jd_keywords
    st.success(f"Extracted {len(jd_keywords)} keywords. Review and adjust.")

jd_keywords = st.session_state.get("jd_keywords", [])
if jd_keywords:
    st.write("Top JD keywords (editable):")
    jd_edit = st.text_area("JD Keywords (comma separated)", value=", ".join(jd_keywords), key="jd_edit")
    jd_keywords = [k.strip() for k in jd_edit.split(",") if k.strip()]
else:
    jd_edit = st.text_area("JD Keywords (comma separated) — paste or extract above", key="jd_edit")
    jd_keywords = [k.strip() for k in jd_edit.split(",") if k.strip()]

# ------------- Education -------------
st.markdown("---")
st.subheader("Education")
num_edu = st.number_input("How many education entries?", min_value=1, max_value=10, value=3, key="num_edu_pro")
education = []
for i in range(num_edu):
    st.markdown(f"**Education #{i+1}**")
    deg = st.text_input(f"Degree (10th/Intermediate/B.Tech/M.Sc) #{i+1}", key=f"deg_{i}")
    inst = st.text_input(f"Institute #{i+1}", key=f"inst_{i}")
    yr = st.text_input(f"Year of passing #{i+1}", key=f"yr_{i}")
    score = st.text_input(f"CGPA/Percentage #{i+1}", key=f"score_{i}")
    education.append((deg, inst, yr, score))

# ------------- Projects -------------
st.markdown("---")
st.subheader("Projects")
num_proj = st.number_input("Number of projects", min_value=1, max_value=10, value=2, key="num_proj_pro")
projects = []
for i in range(num_proj):
    st.markdown(f"**Project #{i+1}**")
    ptitle = st.text_input(f"Project title #{i+1}", key=f"ptitle_{i}")
    ptools = st.text_input(f"Tools / Tech (comma separated) #{i+1}", key=f"ptools_{i}")
    pdesc = st.text_area(f"Short description (what you built, tools, result) #{i+1}", key=f"pdesc_{i}", height=80)
    projects.append((ptitle, f"{pdesc} (Tools: {ptools})"))

# ------------- Experience -------------
st.markdown("---")
st.subheader("Experience / Internships")
num_exp = st.number_input("Number of experience entries", min_value=0, max_value=10, value=1, key="num_exp_pro")
experience = []
for i in range(num_exp):
    st.markdown(f"**Experience #{i+1}**")
    role = st.text_input(f"Role / Position #{i+1}", key=f"erole_{i}")
    comp = st.text_input(f"Company / Organization #{i+1}", key=f"ecomp_{i}")
    dur = st.text_input(f"Duration (e.g., Jun 2023 - Aug 2023) #{i+1}", key=f"edur_{i}")
    edesc = st.text_area(f"Responsibilities / Achievements #{i+1}", key=f"edesc_{i}", height=80)
    experience.append((role, comp, dur, edesc))

# ------------- Certifications & Achievements -------------
st.markdown("---")
st.subheader("Certifications & Achievements")
certs = st.text_area("Certifications (comma separated)", key="certs_pro", height=80)
achievements = st.text_area("Achievements (comma separated)", key="ach_pro", height=80)

# ------------- Section reorder -------------
st.markdown("---")
st.subheader("Section Order (this controls PDF/DOCX/TXT ordering)")
possible_sections = ["Summary", "Skills", "Education", "Projects", "Experience", "Certifications", "Achievements"]
default_order = possible_sections.copy()
order = st.multiselect("Drag/select to set section order (top → bottom). Missing items will be appended.", default_order, default=default_order, key="section_order")
# Ensure any missing appended
for s in possible_sections:
    if s not in order:
        order.append(s)

# ------------- ATS check and JD match -------------
st.markdown("---")
st.header("ATS Check & JD Match")
details = {
    "name": name, "email": email, "phone": phone, "title": title,
    "objective": objective, "skills": skills, "education": education,
    "projects": projects, "experience": experience, "certs": certs,
    "achievements": achievements, "profile_pic": profile_pic, "ats_mode": ats_mode
}
ats = ats_score_advanced(details, extracted_jd_keywords=jd_keywords if jd_keywords else None)
col1, col2 = st.columns([1,2])
with col1:
    st.metric("ATS Score", f"{ats['score']} / 100")
    st.write(ats['verdict'])
with col2:
    st.write("Suggestions:")
    if ats['suggestions']:
        for s in ats['suggestions']:
            st.write("- " + s)
    else:
        st.write("No suggestions — nice work!")

# JD match calculations
if jd_keywords:
    provided_texts = [objective, skills] + [p[1] for p in projects] + [e[3] for e in experience]
    jd_pct, jd_found, jd_missing = percent_match(jd_keywords, provided_texts)
    st.write(f"Keyword match vs job description: **{jd_pct}%**")
    st.write("Matched keywords:", ", ".join(jd_found) if jd_found else "None")
    if jd_missing:
        st.warning(f"Missing keywords from JD (consider adding some): {', '.join(jd_missing[:20])}")

# ------------- PDF creation (Modern Blue layout with theme) -------------
def create_pdf_bytes(info, theme_name, font_name, order_sections, ats_mode_flag):
    buf = io.BytesIO()
    page_w, page_h = A4
    c = canvas.Canvas(buf, pagesize=A4)

    # Theme colors
    theme_map = {
        "Modern Blue": {"primary": "#0B63CE", "text": "#0A2540"},
        "Black & White": {"primary": "#000000", "text": "#000000"},
        "Teal": {"primary": "#008080", "text": "#003333"}
    }
    colors = theme_map.get(theme_name, theme_map["Modern Blue"])
    primary = HexColor(colors["primary"])
    textcolor = HexColor(colors["text"])

    sidebar_w = 65 * mm
    margin = 15 * mm

    # Sidebar background
    c.setFillColor(primary)
    c.rect(0, 0, sidebar_w, page_h, fill=1, stroke=0)

    # Profile image (only if not ATS mode)
    photo_drawn = False
    if (not ats_mode_flag) and info.get("profile_pic"):
        try:
            uploaded = info["profile_pic"]
            uploaded.seek(0)
            pil = Image.open(uploaded).convert("RGB")
            max_dim = 40 * mm
            pil.thumbnail((int(max_dim), int(max_dim)))
            img_io = io.BytesIO()
            pil.save(img_io, format="PNG")
            img_io.seek(0)
            img = ImageReader(img_io)
            x = (sidebar_w - max_dim) / 2
            y = page_h - margin - max_dim
            c.drawImage(img, x, y, width=max_dim, height=max_dim, mask='auto')
            photo_drawn = True
        except Exception:
            photo_drawn = False

    # Left sidebar text
    c.setFillColor("#FFFFFF")
    c.setFont(font_name, 14)
    left_x = margin / 2
    start_y = page_h - margin - (50 if photo_drawn else 10)
    c.drawString(left_x, start_y, info.get("name","").upper())
    c.setFont(font_name, 9)
    c.drawString(left_x, start_y - 16, info.get("title",""))
    cy = start_y - 36
    if info.get("email"):
        c.drawString(left_x, cy, "✉ " + info.get("email"))
        cy -= 12
    if info.get("phone"):
        c.drawString(left_x, cy, "☎ " + info.get("phone"))
        cy -= 12
    if info.get("location"):
        c.drawString(left_x, cy, "📍 " + info.get("location"))
        cy -= 12
    if info.get("linkedin"):
        c.drawString(left_x, cy, "in: " + info.get("linkedin"))
        cy -= 12
    if info.get("github"):
        c.drawString(left_x, cy, "gh: " + info.get("github"))
        cy -= 12

    # Right content start
    content_x = sidebar_w + margin
    max_w = page_w - sidebar_w - 2*margin
    y = page_h - margin

    # Render sections in chosen order
    def draw_section_title(title):
        nonlocal y
        c.setFont(font_name, 12)
        c.setFillColor(textcolor)
        c.drawString(content_x, y, title)
        y -= 14

    def draw_text_block(text, indent=0, leading=12, wrap_width=100):
        nonlocal y
        c.setFont(font_name, 9)
        for line in textwrap.wrap(text, width=wrap_width):
            c.drawString(content_x + indent, y, line)
            y -= leading
        y -= 4

    for sec in order_sections:
        if sec == "Summary":
            draw_section_title("Career Summary")
            draw_text_block(info.get("objective",""), indent=0)
        elif sec == "Skills":
            draw_section_title("Skills")
            skill_line = ", ".join([s.strip() for s in info.get("skills","").split(",") if s.strip()])
            draw_text_block(skill_line)
        elif sec == "Education":
            draw_section_title("Education")
            for deg, inst, yr, sc in info.get("education", []):
                if not deg.strip():
                    continue
                line = f"{deg} — {inst} ({yr})"
                draw_text_block(line)
        elif sec == "Projects":
            draw_section_title("Projects")
            for title, desc in info.get("projects", []):
                if not title.strip():
                    continue
                c.setFont(font_name, 10)
                c.drawString(content_x, y, title)
                y -= 12
                draw_text_block(desc, indent=6)
        elif sec == "Experience":
            if any(e[0].strip() for e in info.get("experience", [])):
                draw_section_title("Experience")
                for role, comp, dur, desc in info.get("experience", []):
                    if not role.strip():
                        continue
                    c.setFont(font_name, 10)
                    c.drawString(content_x, y, f"{role} — {comp}")
                    c.drawRightString(content_x + max_w - 10, y, dur)
                    y -= 12
                    draw_text_block(desc, indent=6)
        elif sec == "Certifications":
            if info.get("certs","").strip():
                draw_section_title("Certifications")
                for c_str in [x.strip() for x in info.get("certs","").split(",") if x.strip()]:
                    draw_text_block("• " + c_str)
        elif sec == "Achievements":
            if info.get("achievements","").strip():
                draw_section_title("Achievements")
                for a in [x.strip() for x in info.get("achievements","").split(",") if x.strip()]:
                    draw_text_block("• " + a)

    # Page-length warning: naive check
    # If y below margin, user likely overflowing page
    if y < margin + 30:
        # Draw small warning footer in left bottom
        c.setFont(font_name, 8)
        c.setFillColor(HexColor("#FF4444"))
        c.drawString(content_x, 20, "⚠ Your resume content may exceed one page. Consider shortening descriptions or reducing sections.")

    c.showPage()
    c.save()
    buf.seek(0)
    return buf.read()

# ------------- DOCX & TXT generation -------------
def create_docx_bytes(info, order_sections):
    doc = Document()
    doc.add_heading(info.get("name",""), level=1)
    if info.get("title",""):
        doc.add_paragraph(info.get("title",""))
    doc.add_paragraph(f"{info.get('email','')} | {info.get('phone','')} | {info.get('location','')}")
    if info.get("linkedin",""):
        doc.add_paragraph("LinkedIn: " + info.get("linkedin",""))
    if info.get("github",""):
        doc.add_paragraph("GitHub: " + info.get("github",""))

    for sec in order_sections:
        if sec == "Summary":
            doc.add_heading("Career Summary", level=2)
            doc.add_paragraph(info.get("objective",""))
        elif sec == "Skills":
            doc.add_heading("Skills", level=2)
            doc.add_paragraph(info.get("skills",""))
        elif sec == "Education":
            doc.add_heading("Education", level=2)
            for deg, inst, yr, sc in info.get("education", []):
                if not deg.strip():
                    continue
                p = doc.add_paragraph()
                p.add_run(deg).bold = True
                p.add_run(f" — {inst} ({yr})")
                if sc.strip():
                    p.add_run(f" | {sc}")
        elif sec == "Projects":
            doc.add_heading("Projects", level=2)
            for title, desc in info.get("projects", []):
                if not title.strip():
                    continue
                p = doc.add_paragraph()
                p.add_run(title).bold = True
                p.add_run("\n" + desc)
        elif sec == "Experience":
            if any(e[0].strip() for e in info.get("experience", [])):
                doc.add_heading("Experience", level=2)
                for role, comp, dur, desc in info.get("experience", []):
                    if not role.strip():
                        continue
                    p = doc.add_paragraph()
                    p.add_run(f"{role} — {comp}").bold = True
                    p.add_run(f" ({dur})\n{desc}")
        elif sec == "Certifications":
            if info.get("certs","").strip():
                doc.add_heading("Certifications", level=2)
                for cstr in [x.strip() for x in info.get("certs","").split(",") if x.strip()]:
                    doc.add_paragraph(cstr, style='List Bullet')
        elif sec == "Achievements":
            if info.get("achievements","").strip():
                doc.add_heading("Achievements", level=2)
                for a in [x.strip() for x in info.get("achievements","").split(",") if x.strip()]:
                    doc.add_paragraph(a, style='List Bullet')

    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio.read()

def create_txt_bytes(info, order_sections):
    lines = []
    lines.append(info.get("name",""))
    lines.append(info.get("title",""))
    lines.append(f"{info.get('email','')} | {info.get('phone','')} | {info.get('location','')}")
    if info.get("linkedin",""):
        lines.append("LinkedIn: " + info.get("linkedin",""))
    if info.get("github",""):
        lines.append("GitHub: " + info.get("github",""))
    for sec in order_sections:
        lines.append("\n" + sec + ":")
        if sec == "Summary":
            lines.append(info.get("objective",""))
        elif sec == "Skills":
            lines.append(info.get("skills",""))
        elif sec == "Education":
            for deg, inst, yr, sc in info.get("education", []):
                if deg.strip():
                    lines.append(f"{deg} — {inst} ({yr}) | {sc}")
        elif sec == "Projects":
            for title, desc in info.get("projects", []):
                if title.strip():
                    lines.append(title)
                    lines.append(desc)
        elif sec == "Experience":
            for role, comp, dur, desc in info.get("experience", []):
                if role.strip():
                    lines.append(f"{role} — {comp} ({dur})")
                    lines.append(desc)
        elif sec == "Certifications":
            if info.get("certs","").strip():
                lines.append(info.get("certs",""))
        elif sec == "Achievements":
            if info.get("achievements","").strip():
                lines.append(info.get("achievements",""))
    return "\n".join(lines).encode("utf-8")

# ------------- Generate & Download -------------
st.markdown("---")
st.header("Generate & Download")
col_pdf, col_docx, col_txt = st.columns(3)

with col_pdf:
    if st.button("Generate PDF", key="gen_pdf_pro"):
        pdf_bytes = create_pdf_bytes(details, theme_choice, font_choice, order, ats_mode)
        st.success("PDF generated — click to download")
        st.download_button("📄 Download PDF", data=pdf_bytes, file_name=f"{download_name}.pdf", mime="application/pdf", key="dl_pdf_pro")

with col_docx:
    if st.button("Generate DOCX", key="gen_docx_pro"):
        docx_bytes = create_docx_bytes(details, order)
        st.success("DOCX generated — click to download")
        st.download_button("📝 Download DOCX", data=docx_bytes, file_name=f"{download_name}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", key="dl_docx_pro")

with col_txt:
    if st.button("Generate TXT", key="gen_txt_pro"):
        txt_bytes = create_txt_bytes(details, order)
        st.success("TXT generated — click to download")
        st.download_button("📘 Download TXT", data=txt_bytes, file_name=f"{download_name}.txt", mime="text/plain", key="dl_txt_pro")

st.markdown("---")
st.info("Tips: For best ATS results enable ATS-friendly mode and: avoid photos, use standard headings (Education, Skills, Experience), include keywords from the job description in your Skills/Projects/Experience sections.")

