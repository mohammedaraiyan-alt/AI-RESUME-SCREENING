from flask import Flask, render_template, request, send_file
import PyPDF2
import re
import pandas as pd
from io import BytesIO
import json

app = Flask(__name__)

skills_database = {
    "Artificial Intelligence Intern": [
        "python", "machine learning", "artificial intelligence", "data science",
        "numpy", "pandas", "matplotlib", "deep learning", "nlp", "tensorflow",
        "scikit-learn", "streamlit", "sql", "problem solving"
    ],
    "Web Developer": [
        "html", "css", "javascript", "react", "node", "bootstrap",
        "mysql", "php", "django", "flask", "ui", "web development"
    ],
    "Data Analyst": [
        "python", "excel", "sql", "power bi", "tableau", "pandas",
        "numpy", "data visualization", "statistics", "matplotlib"
    ],
    "Software Developer": [
        "java", "python", "c", "c++", "sql", "oops", "data structures",
        "algorithms", "git", "software development", "problem solving"
    ]
}


def extract_text_from_pdf(uploaded_file):
    text = ""

    try:
        pdf_reader = PyPDF2.PdfReader(uploaded_file)

        for page in pdf_reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"

    except Exception as error:
        text = "PDF text extraction failed. Please upload a text-based PDF resume."

    return text


def extract_email(text):
    pattern = r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}"
    result = re.findall(pattern, text)
    return result[0] if result else "Not found"


def extract_phone(text):
    pattern = r"(?:\+91[\s-]?)?[6-9]\d{9}"
    result = re.findall(pattern, text)
    return result[0] if result else "Not found"


def extract_skills(text, required_skills):
    text_lower = text.lower()
    found_skills = []

    for skill in required_skills:
        if skill.lower() in text_lower:
            found_skills.append(skill.title())

    return found_skills


def calculate_score(found_skills, required_skills):
    if len(required_skills) == 0:
        return 0

    return int((len(found_skills) / len(required_skills)) * 100)


def recommendation(score):
    if score >= 75:
        return "Highly Recommended"
    elif score >= 50:
        return "Recommended for Review"
    else:
        return "Needs Skill Improvement"


@app.route("/", methods=["GET", "POST"])
def home():
    result = None
    selected_role = "Artificial Intelligence Intern"

    if request.method == "POST":
        candidate_name = request.form.get("candidate_name", "").strip()
        selected_role = request.form.get("role", "Artificial Intelligence Intern")
        resume_file = request.files.get("resume")

        if resume_file and candidate_name:
            resume_text = extract_text_from_pdf(resume_file)
            required_skills = skills_database[selected_role]

            email = extract_email(resume_text)
            phone = extract_phone(resume_text)
            matched_skills = extract_skills(resume_text, required_skills)
            missing_skills = []

            for skill in required_skills:
                if skill.title() not in matched_skills:
                    missing_skills.append(skill.title())

            score = calculate_score(matched_skills, required_skills)
            final_recommendation = recommendation(score)

            result = {
                "Candidate Name": candidate_name.title(),
                "Email": email,
                "Phone": phone,
                "Applied Role": selected_role,
                "Matched Skills": ", ".join(matched_skills),
                "Missing Skills": ", ".join(missing_skills),
                "Resume Score": score,
                "Recommendation": final_recommendation,
                "Resume Text": resume_text
            }

    return render_template(
        "index.html",
        roles=skills_database.keys(),
        selected_role=selected_role,
        required_skills=skills_database[selected_role],
        result=result
    )


@app.route("/download_excel", methods=["POST"])
def download_excel():
    records_json = request.form.get("records_json", "[]")

    try:
        records = json.loads(records_json)
    except Exception:
        records = []

    if len(records) == 0:
        records = [{
            "Candidate Name": "No records",
            "Email": "",
            "Phone": "",
            "Applied Role": "",
            "Matched Skills": "",
            "Missing Skills": "",
            "Resume Score": "",
            "Recommendation": "",
            "Resume Text": ""
        }]

    df = pd.DataFrame(records)

    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="HR Report")

    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="all_candidates_hr_report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


if __name__ == "__main__":
    app.run(debug=True)