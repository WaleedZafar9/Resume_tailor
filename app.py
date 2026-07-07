from flask import Flask,render_template,request,send_file
from dotenv import load_dotenv
import pdfplumber
import os
from openai import OpenAI
from docx import Document

load_dotenv()
app=Flask(__name__)
client=OpenAI(
    api_key=os.getenv("GROQ_API_KEY"),
    base_url="https://api.groq.com/openai/v1"
)
SECTION_HEADERS = {"TITLE", "NAME", "CONTACT", "SUMMARY", "EXPERIENCE", "EDUCATION", "SKILLS", "CERTIFICATIONS"}
def ask_ai(system_prompt,user_prompt):
    response=client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[
            {"role":"system","content":system_prompt},
            {"role":"user","content":user_prompt}
        ]
    )
    return response.choices[0].message.content
def read_pdf(file_path):
    text = ""
    with pdfplumber.open(file_path) as pdf:
        for page in pdf.pages:
            text += page.extract_text() + "\n"
    return text

def parse_resume(ai_text):
    sections = {h: "" for h in SECTION_HEADERS}
    current = None
    for raw_line in ai_text.split("\n"):
        line = raw_line.strip().replace("*", "").replace("#", "")
        if not line:
            continue
        if line.upper() in SECTION_HEADERS:
            current = line.upper()
            continue
        if current:
            if line.startswith("- "):
                line = "• " + line[2:]
            sections[current] = (sections[current] + "\n" + line).strip()
    return sections
def fill_template(template_path, output_path, sections):
    import shutil
    from docx.oxml import OxmlElement
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document()
    
    # Page margins
    section = doc.sections[0]
    section.top_margin = section.bottom_margin = 914400  # 1 inch
    section.left_margin = section.right_margin = 914400

    # Name
    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    name_run = name_para.add_run(sections.get("NAME", ""))
    name_run.bold = True
    name_run.font.size = Pt(24)
    name_run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)

    # Contact line
    contact_para = doc.add_paragraph()
    contact_para.paragraph_format.space_after = Pt(6)
    contact_run = contact_para.add_run(sections.get("CONTACT", ""))
    contact_run.font.size = Pt(10)

    # Divider
    def add_divider():
        p = doc.add_paragraph()
        pPr = p._p.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', 'single')
        bottom.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sz', '4')
        bottom.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}color', '999999')
        pBdr.append(bottom)
        pPr.append(pBdr)

    # Section writer
    def add_section(title, content):
        add_divider()
        # Section heading
        heading = doc.add_paragraph()
        heading.paragraph_format.space_before = Pt(8)
        heading.paragraph_format.space_after = Pt(4)
        h_run = heading.add_run(title)
        h_run.bold = True
        h_run.font.size = Pt(11)
        h_run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)

        # Content — each line gets its own paragraph
        for line in content.split("\n"):
            line = line.strip()
            if not line:
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.left_indent = Pt(12)
            run = p.add_run(line)
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)

    add_section("SUMMARY", sections.get("SUMMARY", ""))
    add_section("EXPERIENCE", sections.get("EXPERIENCE", ""))
    add_section("EDUCATION", sections.get("EDUCATION", ""))
    add_section("SKILLS", sections.get("SKILLS", ""))
    add_section("CERTIFICATIONS", sections.get("CERTIFICATIONS", ""))

    doc.save(output_path)
@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "GET":
        return render_template("index.html")

    resume_file = request.files["resume"]
    job_description = request.form["job_description"]
    resume_file.save("uploaded_resume.pdf")

    resume_text = read_pdf("uploaded_resume.pdf")

    prompt = f"""
Rewrite this resume to match the job description below.
Output STRICT plain text only — no markdown, no **, no #.
Use EXACTLY these section headers, each on its own line, in capital letters:
TITLE must be one short line only — just the job title (e.g. "Python Developer" or "AI Engineer"). Not a full sentence.
NAME
CONTACT
SUMMARY
EXPERIENCE
EDUCATION
SKILLS
CERTIFICATIONS

Pull NAME and CONTACT directly from the resume — never write [Not specified].
Under EXPERIENCE and SKILLS, start each point with a dash "-".

Resume:
{resume_text}

Job Description:
{job_description}
"""

    ai_text = ask_ai("You are a professional resume writer who follows formatting instructions exactly.", prompt)
    sections = parse_resume(ai_text)
    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tailored_resume.docx")
    fill_template("samira_style_template.docx", output_path, sections)
    return send_file(output_path, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True)