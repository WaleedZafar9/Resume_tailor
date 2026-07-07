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
SECTION_HEADERS = {"NAME","CONTACT","SUMMARY","EXPERIENCE","EDUCATION","SKILLS","CERTIFICATIONS"}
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
    shutil.copy(template_path, output_path)
    doc = Document(output_path)
    placeholder_map = {f"{{{{{h}}}}}": sections.get(h, "") for h in SECTION_HEADERS}
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        for placeholder, value in placeholder_map.items():
                            if placeholder in run.text:
                                lines = str(value).split("\n")
                                run.text = lines[0]
                                for line in lines[1:]:
                                    run.add_break()
                                    t = OxmlElement('w:t')
                                    t.text = line
                                    run._r.append(t)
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
    fill_template("modern_resume_template_v2.docx", output_path, sections)
    return send_file(output_path, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True)