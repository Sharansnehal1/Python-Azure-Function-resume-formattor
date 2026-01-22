import os
import json
import re
from docx import Document
from docxtpl import DocxTemplate
from openai import AzureOpenAI
from PyPDF2 import PdfReader

# Load environment variables from local.settings.json
def load_local_settings():
    try:
        with open("local.settings.json", "r") as f:
            settings = json.load(f)
            for key, value in settings["Values"].items():
                os.environ[key] = value
    except Exception as e:
        print(f"Failed to load local.settings.json: {e}")

load_local_settings()

# -------------------------------
# Azure OpenAI Configuration
# -------------------------------
#AZURE_OPENAI_API_KEY = "57177504974f4839b4057827f0046cb3"
#AZURE_OPENAI_ENDPOINT = "https://azureopenaistudio1.openai.azure.com/"
#AZURE_OPENAI_DEPLOYMENT = "gpt-4o"
#AZURE_OPENAI_API_VERSION = "2024-02-01"

AZURE_OPENAI_API_KEY = os.getenv("AZURE_OPENAI_API_KEY")
AZURE_OPENAI_ENDPOINT = os.getenv("AZURE_OPENAI_ENDPOINT")
AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT")
AZURE_OPENAI_API_VERSION = os.getenv("AZURE_OPENAI_API_VERSION")

client = AzureOpenAI(
    api_key=AZURE_OPENAI_API_KEY,
    api_version=AZURE_OPENAI_API_VERSION,
    azure_endpoint=AZURE_OPENAI_ENDPOINT
)

# -------------------------------
# File/Template Functions
# -------------------------------

def extract_text_from_resume(path):
    ext = os.path.splitext(path)[1].lower()

    if ext == ".docx":
        doc = Document(path)
        lines = []

        # Extract paragraphs and inline runs
        for para in doc.paragraphs:
            full_text = ""
            for run in para.runs:
                if run.text.strip():
                    full_text += run.text.strip() + " "
            if full_text.strip():
                lines.append(full_text.strip())

        # Extract tables row by row
        for table in doc.tables:
            for row in table.rows:
                row_text = []
                for cell in row.cells:
                    # Combine all text in cell
                    cell_text = " ".join(p.text.strip() for p in cell.paragraphs if p.text.strip())
                    if cell_text:
                        row_text.append(cell_text)
                if row_text:
                    lines.append(" | ".join(row_text))  # Tabular separator

        return "\n".join(lines)

    elif ext == ".pdf":
        return "\n".join(page.extract_text() or "" for page in PdfReader(path).pages)

    raise ValueError("Unsupported file format")

def extract_placeholders(template_path):
    return DocxTemplate(template_path).get_undeclared_template_variables()

def read_template_text(template_path):
    return "\n".join(p.text for p in Document(template_path).paragraphs)

def fill_docx_template(template_path, context, output_path):
    doc = DocxTemplate(template_path)
    doc.render(context)
    output_path = r"C:\Resumes\output\MohamedAshraff.docx"
    doc.save(output_path)

# -------------------------------
# GPT Helpers
# -------------------------------
def clean_json_text(text):
    if text.startswith("```"):
        return "\n".join(text.split("\n")[1:-1]).strip()
    return text.strip()

def call_gpt(prompt):
    try:
        response = client.chat.completions.create(
            model=AZURE_OPENAI_DEPLOYMENT,
            messages=[
                {"role": "system", "content": "You are a helpful resume parser."},
                {"role": "user", "content": prompt}
            ],
            temperature=0
        )
        return clean_json_text(response.choices[0].message.content.strip())
    except Exception as e:
        print(f"GPT call failed: {e}")
        return ""

# -------------------------------
# Type Detection
# -------------------------------
def detect_format_from_comments(field, template_text):
    lines = template_text.splitlines()
    for i, line in enumerate(lines):
        if field in line:
            for j in range(max(i - 2, 0), i + 1):
                match = re.search(r'{#\s*format:\s*(\w+)\s*#}', lines[j])
                if match:
                    fmt = match.group(1).lower()
                    if fmt in ("scalar", "simple_list", "bulleted_list", "grouped_dict", "structured_list"):
                        return fmt
    return None

def detect_type_from_jinja(field, template_text):
    grouped = re.search(r'{%\s*for\s+[^,]+,\s*[^,]+\s+in\s+' + re.escape(field) + r'\s*%}', template_text)
    simple = re.search(r'{%\s*for\s+[^\s]+\s+in\s+' + re.escape(field) + r'\s*%}', template_text)
    if grouped:
        return "grouped_dict"
    elif simple:
        return "simple_list"
    return "scalar"

def detect_field_type(field, template_text, logger=None):
    hint = detect_format_from_comments(field, template_text)
    if hint:
        msg = f"Comment hint: `{field}`  {hint}"
        print(msg)
        if logger:
            logger.debug(msg)
        if hint == "bulleted_list":
            return "simple_list"
        return hint
    return detect_type_from_jinja(field, template_text)

# -------------------------------
# Field Extractors
# -------------------------------
def extract_scalar_field(field, resume_text, logger=None):
    prompt = f"""
You are a resume parser.

Extract the value of `{field}` from the resume content.

- If `{field}` is a short identifier like name, email, ,phone no, address or title, return it directly as a string.
- If `{field}` is descriptive (like Summary, Education, Profile), then:
  - Summarize and rewrite it in a clear, concise paragraph in your own words.
  - Do not copy raw resume text unless already well-formed.
  - Do **not** return lists or multiple values unless absolutely needed.


Return strictly valid JSON:
{{ "{{ \"{field}\": \"...\" }}" }} or {{ "{{ \"{field}\": [\"...\", \"...\"] }}" }}

Resume:
{resume_text}
"""
    raw = call_gpt(prompt)
    try:
        cleaned = clean_json_text(raw)
        data = json.loads(cleaned)
        value = data.get(field)
        if value is None and isinstance(data, (str, list)):
            return data
        return value
    except Exception as e:
        msg = f"Failed to parse `{field}`  {e}"
        print(msg)
        if logger:
            logger.error(msg)
        return None

def extract_simple_list_field(field, resume_text, logger=None):
    prompt = f"""
Extract `{field}` as a bullet list from the resume.

Return JSON:
{{ "{{ \"{field}\": [\"Item 1\", \"Item 2\"] }}" }}

Resume:
{resume_text}
"""
    try:
        return json.loads(call_gpt(prompt)).get(field, [])
    except Exception as e:
        msg = f"Failed to extract simple list for `{field}`  {e}"
        print(msg)
        if logger:
            logger.error(msg)
        return []

def extract_grouped_dict_field(field, resume_text, logger=None):
    prompt = f"""
Extract `{field}` as a dictionary of categories.
if categories are not provided, smartly decide and categorize it
This is just and Example, if categories are not provided, smartly decide and categorize it:

{{
  "{field}": {{
    "Languages": ["Python", "C++"],
    "Databases": ["MySQL", "MongoDB"]
  }}
}}

Resume:
{resume_text}
"""
    try:
        result = json.loads(call_gpt(prompt)).get(field)
        if isinstance(result, list):
            return {"General": result}
        elif isinstance(result, dict):
            return result
    except Exception as e:
        msg = f"Failed to extract grouped dict for `{field}`  {e}"
        print(msg)
        if logger:
            logger.error(msg)
        return {}
    return {}

def extract_all_assignments(resume_text, logger=None):
    prompt = """
You are a resume parser.

Extract all job assignments or major projects from the resume. For each assignment, include:
- client (or company)
- title
- location
- start_date (month/year if available)
- end_date (month/year or "Present" if available)
- responsibilities (as a bullet list)
- environment (technologies/tools used)

Return strictly valid JSON:
{
  "assignments": [
    {
      "client": "...",
      "title": "...",
      "location": "...",
      "start_date": "...",
      "end_date": "...",
      "responsibilities": ["...", "..."],
      "environment": "..."
    }
  ]
}

Resume:
""" + resume_text

    try:
        result = json.loads(call_gpt(prompt))
        return result.get("assignments", [])
    except Exception as e:
        msg = f"Failed to extract assignments  {e}"
        print(msg)
        if logger:
            logger.error(msg)
        return []

from io import BytesIO

def extract_text_from_bytes(data: bytes, extension: str):
    extension = extension.lower()
    if extension == ".docx":
        doc = Document(BytesIO(data))
        lines = []

        for para in doc.paragraphs:
            text = " ".join(run.text.strip() for run in para.runs if run.text.strip())
            if text:
                lines.append(text)

        for table in doc.tables:
            for row in table.rows:
                row_text = []
                for cell in row.cells:
                    cell_text = " ".join(p.text.strip() for p in cell.paragraphs if p.text.strip())
                    if cell_text:
                        row_text.append(cell_text)
                if row_text:
                    lines.append(" | ".join(row_text))

        return "\n".join(lines)

    elif extension == ".pdf":
        return "\n".join(page.extract_text() or "" for page in PdfReader(BytesIO(data)).pages)

    raise ValueError("Unsupported file format")


def process_resume(resume_bytes, template_bytes, output_path, resume_ext=".docx", template_ext=".docx"):
    resume_text = extract_text_from_bytes(resume_bytes, resume_ext)
    template_doc = Document(BytesIO(template_bytes))
    template_text = "\n".join(p.text for p in template_doc.paragraphs)
    resume_text = re.sub(r'\n{2,}', '\n', resume_text)
    placeholders = DocxTemplate(BytesIO(template_bytes)).get_undeclared_template_variables()

    context = {}
    for field in placeholders:
        print(f"\nProcessing `{field}`")
        field_type = detect_field_type(field, template_text)
        print(f" Detected type: {field_type}")

        if field_type == "structured_list" and field == "assignments":
            summaries = extract_assignment_summaries(resume_text)
            context[field] = []
            for summary in summaries:
                detail = extract_assignment_details(summary, resume_text)
                if detail:
                    context[field].append(detail)
        elif field_type == "grouped_dict":
            context[field] = extract_grouped_dict_field(field, resume_text)
        elif field_type == "simple_list":
            context[field] = extract_simple_list_field(field, resume_text)
        else:
            context[field] = extract_scalar_field(field, resume_text)

    doc = DocxTemplate(BytesIO(template_bytes))
    doc.render(context)
    doc.save(output_path)

# Assignment Two-Step Extractors
# -------------------------------
def extract_assignment_summaries(resume_text, logger=None):
    prompt = """
You are a resume parser.

Extract a list of job assignments **summaries** from the resume. For each assignment, include:

- client (or company)
- title
- location (if available)
- start_date
- end_date

Return JSON:
{{
  "summaries": [
    {{
      "client": "...",
      "title": "...",
      "location": "...",
      "start_date": "...",
      "end_date": "..."
    }}
  ]
}}

Resume:
""" + resume_text

    try:
        result = json.loads(call_gpt(prompt))
        return result.get("summaries", [])
    except Exception as e:
        msg = f"Failed to extract summaries  {e}"
        print(msg)
        if logger:
            logger.error(msg)
        return []

def extract_assignment_details(summary, resume_text, logger=None):
    prompt = f"""
You are a resume parser.

Based on the following summary:
{json.dumps(summary, indent=2)}

Extract the full assignment details from the resume including:
- client
- title
- location
- start_date
- end_date
- responsibilities (as a bullet list)
- environment

Return JSON:
{{
  "assignment": {{
    "client": "...",
    "title": "...",
    "location": "...",
    "start_date": "...",
    "end_date": "...",
    "responsibilities": ["...", "..."],
    "environment": "..."
  }}
}}

Resume:
{resume_text}
"""
    try:
        result = json.loads(call_gpt(prompt))
        return result.get("assignment")
    except Exception as e:
        msg = f"Failed to extract assignment for {summary.get('title', '')}  {e}"
        print(msg)
        if logger:
            logger.error(msg)
        return None
from docx import Document

def clean_empty_paragraphs(docx_path):
    doc = Document(docx_path)
    new_doc = Document()
    consecutive_empty = 0

    for para in doc.paragraphs:
        text = para.text.strip()

        if not text:
            consecutive_empty += 1
        else:
            consecutive_empty = 0

        # Keep up to 2 consecutive empty paragraphs
        if text or consecutive_empty <= 2:
            new_para = new_doc.add_paragraph(text)
            new_para.style = para.style

    new_doc.save(docx_path)



# -------------------------------
# Entry Point
# -------------------------------
if __name__ == "__main__":
    resume_path = r"C:\Resumes\MohamedAshraff - Copy.docx"
    template_path = r"C:\Resumes\AgreeYa_template_jinja - Copy.docx"
    output_path = r"C:\Resumes\output\MohamedAshraff.docx"
    with open(resume_path, "rb") as file:
        resume_bytes = file.read()
    with open(template_path, "rb") as file:
        template_bytes = file.read()
    process_resume(resume_bytes, template_bytes, output_path)
    

